using MeetingIntelligence.Shared;
using System.Net.Http.Json;
using System.Text.Json;

namespace MeetingIntelligence.BlazorTab.Services;

public sealed class MeetingApiService
{
    private readonly HttpClient _http;
    private readonly ILogger<MeetingApiService> _logger;
    private static readonly JsonSerializerOptions _jsonOptions = new() { PropertyNameCaseInsensitive = true };

    public MeetingApiService(HttpClient http, ILogger<MeetingApiService> logger)
    {
        _http   = http;
        _logger = logger;
    }

    /// <summary>
    /// Submits a transcript for dual-agent processing.
    /// Returns a <see cref="SessionProcessingResponse"/> that includes a durable
    /// SessionId the workspace should persist for tab-navigation restoration.
    /// </summary>
    public async Task<SessionProcessingResponse?> ProcessTranscriptAsync(
        TranscriptProcessingRequest request,
        CancellationToken cancellationToken = default)
    {
        _logger.LogInformation("Submitting transcript for processing: {Subject}", request.MeetingSubject);
        try
        {
            var response = await _http.PostAsJsonAsync("api/transcript", request, cancellationToken);
            response.EnsureSuccessStatusCode();
            return await response.Content.ReadFromJsonAsync<SessionProcessingResponse>(_jsonOptions, cancellationToken);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to process transcript");
            throw;
        }
    }

    /// <summary>
    /// Retrieves a previously processed session by its SessionId.
    /// Returns null when the session no longer exists in Table Storage.
    /// </summary>
    public async Task<TranscriptSessionDto?> GetSessionAsync(
        string sessionId,
        CancellationToken cancellationToken = default)
    {
        _logger.LogInformation("Restoring session: {SessionId}", sessionId);
        try
        {
            var response = await _http.GetAsync($"api/transcript/{sessionId}", cancellationToken);
            if (response.StatusCode == System.Net.HttpStatusCode.NotFound)
                return null;
            response.EnsureSuccessStatusCode();
            return await response.Content.ReadFromJsonAsync<TranscriptSessionDto>(_jsonOptions, cancellationToken);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to restore session {SessionId}", sessionId);
            return null;
        }
    }

    /// <summary>
    /// Fetches plain-text transcript content from a URL (e.g. OneDrive direct-download link).
    /// The backend proxies the request to avoid CORS issues.
    /// </summary>
    public async Task<string?> FetchTranscriptFromUrlAsync(
        string url,
        CancellationToken cancellationToken = default)
    {
        _logger.LogInformation("Fetching transcript from URL via backend proxy");
        try
        {
            var response = await _http.PostAsJsonAsync(
                "api/transcript/fetch-url",
                new UrlFetchRequest { Url = url },
                cancellationToken);
            response.EnsureSuccessStatusCode();
            var result = await response.Content.ReadFromJsonAsync<JsonElement>(_jsonOptions, cancellationToken);
            return result.GetProperty("text").GetString();
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to fetch transcript from URL");
            throw;
        }
    }

    /// <summary>
    /// Returns a lightweight list of all persisted meeting sessions, newest first.
    /// Used to populate the meeting history list view.
    /// </summary>
    public async Task<List<TranscriptSessionListItem>> ListSessionsAsync(
        CancellationToken cancellationToken = default)
    {
        _logger.LogInformation("Loading meeting session list");
        try
        {
            var response = await _http.GetAsync("api/transcript/sessions", cancellationToken);
            response.EnsureSuccessStatusCode();
            return await response.Content.ReadFromJsonAsync<List<TranscriptSessionListItem>>(
                _jsonOptions, cancellationToken) ?? [];
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to load session list");
            throw;
        }
    }

    /// <summary>
    /// Returns all Planner plans accessible to the signed-in Teams user.
    /// Requires a valid Teams SSO token to be present via <see cref="TeamsSessionService"/>.
    /// </summary>
    public async Task<List<PlannerPlanDto>> GetPlannerPlansAsync(
        CancellationToken cancellationToken = default)
    {
        _logger.LogInformation("Fetching available Planner plans");
        try
        {
            var response = await _http.GetAsync("api/planner/plans", cancellationToken);
            response.EnsureSuccessStatusCode();
            return await response.Content.ReadFromJsonAsync<List<PlannerPlanDto>>(
                _jsonOptions, cancellationToken) ?? [];
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to fetch Planner plans");
            throw;
        }
    }

    public async Task<string?> PublishToPlannerAsync(
        PlannerPublishRequest request,
        CancellationToken cancellationToken = default)
    {
        _logger.LogInformation("Publishing {Count} items to plan {PlanId}",
            request.ApprovedItems.Count, request.PlanId);
        try
        {
            var response = await _http.PostAsJsonAsync("api/planner", request, cancellationToken);
            response.EnsureSuccessStatusCode();
            return await response.Content.ReadAsStringAsync(cancellationToken);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to publish to Planner");
            throw;
        }
    }
}
