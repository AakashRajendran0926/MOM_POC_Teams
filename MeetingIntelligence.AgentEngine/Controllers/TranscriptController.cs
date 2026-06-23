using System.Net;
using System.Text.Json;
using MeetingIntelligence.AgentEngine.Infrastructure.Entities;
using MeetingIntelligence.AgentEngine.Infrastructure.Repositories;
using MeetingIntelligence.AgentEngine.Services;
using MeetingIntelligence.Shared;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace MeetingIntelligence.AgentEngine.Controllers;

/// <summary>
/// Receives raw transcript payloads, drives the dual-agent pipeline, persists
/// each session to Azure Table Storage, and exposes a retrieval endpoint so
/// the Blazor workspace can restore state after tab navigation.
///
/// Auth is open for local dev — re-add [Authorize] when deploying to production.
/// </summary>
[ApiController]
[Route("api/[controller]")]
[AllowAnonymous]
public sealed class TranscriptController : ControllerBase
{
    private readonly TranscriptProcessingService        _processor;
    private readonly ITranscriptSessionRepository       _sessions;
    private readonly ILogger<TranscriptController>      _logger;
    private static readonly HttpClient _httpClient = new() { Timeout = TimeSpan.FromSeconds(30) };
    private static readonly JsonSerializerOptions _jsonOpts = new() { PropertyNameCaseInsensitive = true };

    public TranscriptController(
        TranscriptProcessingService   processor,
        ITranscriptSessionRepository  sessions,
        ILogger<TranscriptController> logger)
    {
        _processor = processor;
        _sessions  = sessions;
        _logger    = logger;
    }

    // ── POST /api/transcript ──────────────────────────────────────────────────

    /// <summary>
    /// Submits a raw transcript for dual-agent processing.
    /// Creates a session row before processing starts and updates it with the
    /// result (or failure status) when the pipeline finishes.
    /// Returns a <see cref="SessionProcessingResponse"/> containing the session
    /// identifier that the client should persist for later restoration.
    /// </summary>
    [HttpPost]
    [ProducesResponseType(typeof(SessionProcessingResponse), StatusCodes.Status200OK)]
    [ProducesResponseType(StatusCodes.Status400BadRequest)]
    [ProducesResponseType(StatusCodes.Status500InternalServerError)]
    public async Task<IActionResult> ProcessTranscript(
        [FromBody] TranscriptProcessingRequest request,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(request.RawTranscript))
            return BadRequest(new { error = "RawTranscript must not be empty." });

        _logger.LogInformation(
            "Received transcript processing request for meeting: {Subject}",
            request.MeetingSubject);

        // ── 1. Persist the raw input immediately ──────────────────────────────
        var sessionId = Guid.NewGuid().ToString();
        var entity = new TranscriptSessionEntity
        {
            RowKey             = sessionId,
            MeetingSubject     = request.MeetingSubject,
            MeetingDescription = request.MeetingDescription,
            AttendeeList       = request.AttendeeList,
            RawTranscript      = request.RawTranscript,
            Status             = SessionStatus.Pending,
            CreatedAt          = DateTimeOffset.UtcNow
        };

        try
        {
            await _sessions.CreateSessionAsync(entity, cancellationToken);
        }
        catch (Exception ex)
        {
            // Storage failure is non-fatal for processing; log and continue.
            _logger.LogWarning(ex, "Could not persist session to Table Storage; continuing without persistence");
        }

        // ── 2. Run the dual-agent pipeline ────────────────────────────────────
        try
        {
            var result     = await _processor.ProcessAsync(request, cancellationToken);
            var resultJson = JsonSerializer.Serialize(result);

            try
            {
                await _sessions.UpdateResultAsync(sessionId, resultJson, SessionStatus.Processed, cancellationToken);
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Could not update session result in Table Storage");
            }

            return Ok(new SessionProcessingResponse
            {
                SessionId = sessionId,
                CreatedAt = entity.CreatedAt,
                Result    = result
            });
        }
        catch (OperationCanceledException)
        {
            await TryMarkFailedAsync(sessionId, cancellationToken);
            _logger.LogWarning("Transcript processing was cancelled for: {Subject}", request.MeetingSubject);
            return StatusCode((int)HttpStatusCode.ServiceUnavailable,
                new { error = "Processing was cancelled." });
        }
        catch (Exception ex)
        {
            await TryMarkFailedAsync(sessionId, cancellationToken);
            _logger.LogError(ex, "Unhandled error while processing transcript for: {Subject}", request.MeetingSubject);
            return StatusCode((int)HttpStatusCode.InternalServerError,
                new { error = "An unexpected error occurred during transcript processing." });
        }
    }

    // ── GET /api/transcript/sessions ─────────────────────────────────────────

    /// <summary>
    /// Returns a lightweight list of all persisted sessions (newest first)
    /// for the meeting history list view. Full result JSON is not included.
    /// </summary>
    [HttpGet("sessions")]
    [ProducesResponseType(typeof(IEnumerable<TranscriptSessionListItem>), StatusCodes.Status200OK)]
    public async Task<IActionResult> ListSessions(CancellationToken cancellationToken)
    {
        var entities = await _sessions.ListSessionsAsync(50, cancellationToken);
        var items    = new List<TranscriptSessionListItem>(entities.Count);

        foreach (var e in entities)
        {
            var item = new TranscriptSessionListItem
            {
                SessionId      = e.RowKey,
                MeetingSubject = e.MeetingSubject,
                Status         = e.Status,
                CreatedAt      = e.CreatedAt,
                ProcessedAt    = e.ProcessedAt,
                AttendeeCount  = string.IsNullOrWhiteSpace(e.AttendeeList)
                    ? 0
                    : e.AttendeeList.Split(',', StringSplitOptions.RemoveEmptyEntries).Length,
            };

            if (!string.IsNullOrEmpty(e.ProcessedResultJson))
            {
                try
                {
                    var result = JsonSerializer.Deserialize<MeetingAnalysisResult>(
                        e.ProcessedResultJson, _jsonOpts);
                    if (result is not null)
                    {
                        item.DecisionsCount = result.KeyDecisions?.Count ?? 0;
                        item.TasksCount     = result.ActionItems?.Count  ?? 0;
                        var summary         = result.MeetingSummary ?? string.Empty;
                        item.SummarySnippet = summary.Length > 150
                            ? summary[..150].TrimEnd() + "…"
                            : summary;
                    }
                }
                catch (Exception ex)
                {
                    _logger.LogDebug(ex, "Could not deserialise result for session {SessionId}", e.RowKey);
                }
            }

            items.Add(item);
        }

        return Ok(items);
    }

    // ── GET /api/transcript/{sessionId} ──────────────────────────────────────

    /// <summary>
    /// Retrieves a previously processed session so the Blazor workspace can
    /// restore its state after the user navigates away and returns.
    /// </summary>
    [HttpGet("{sessionId}")]
    [ProducesResponseType(typeof(TranscriptSessionDto), StatusCodes.Status200OK)]
    [ProducesResponseType(StatusCodes.Status404NotFound)]
    public async Task<IActionResult> GetSession(string sessionId, CancellationToken cancellationToken)
    {
        var entity = await _sessions.GetSessionAsync(sessionId, cancellationToken);
        if (entity is null)
            return NotFound(new { error = $"Session '{sessionId}' not found." });

        MeetingAnalysisResult? processedResult = null;
        if (!string.IsNullOrEmpty(entity.ProcessedResultJson))
        {
            try
            {
                processedResult = JsonSerializer.Deserialize<MeetingAnalysisResult>(
                    entity.ProcessedResultJson, _jsonOpts);
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Failed to deserialise stored result for session {SessionId}", sessionId);
            }
        }

        return Ok(new TranscriptSessionDto
        {
            SessionId          = entity.RowKey,
            MeetingSubject     = entity.MeetingSubject,
            MeetingDescription = entity.MeetingDescription,
            AttendeeList       = entity.AttendeeList,
            RawTranscript      = entity.RawTranscript,
            ProcessedResult    = processedResult,
            Status             = entity.Status,
            CreatedAt          = entity.CreatedAt,
            ProcessedAt        = entity.ProcessedAt
        });
    }

    // ── POST /api/transcript/fetch-url ────────────────────────────────────────

    /// <summary>
    /// Fetches plain-text content from a URL (e.g. a OneDrive direct-download link)
    /// and returns it as a string. Used by the Blazor UI to load transcripts without Teams.
    /// </summary>
    [HttpPost("fetch-url")]
    [ProducesResponseType(StatusCodes.Status200OK)]
    [ProducesResponseType(StatusCodes.Status400BadRequest)]
    public async Task<IActionResult> FetchTranscriptFromUrl(
        [FromBody] UrlFetchRequest request,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(request.Url))
            return BadRequest(new { error = "Url must not be empty." });

        _logger.LogInformation("Fetching transcript from URL: {Url}", request.Url);

        try
        {
            var text = await _httpClient.GetStringAsync(request.Url, cancellationToken);
            return Ok(new { text });
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to fetch transcript from URL: {Url}", request.Url);
            return BadRequest(new { error = $"Could not fetch content: {ex.Message}" });
        }
    }

    // ── Helpers ───────────────────────────────────────────────────────────────

    private async Task TryMarkFailedAsync(string sessionId, CancellationToken ct)
    {
        try
        {
            await _sessions.UpdateResultAsync(sessionId, string.Empty, SessionStatus.Failed, ct);
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Could not mark session {SessionId} as Failed", sessionId);
        }
    }
}
