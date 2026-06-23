using Azure;
using Azure.Data.Tables;
using MeetingIntelligence.AgentEngine.Infrastructure.Entities;
using Microsoft.Extensions.Options;

namespace MeetingIntelligence.AgentEngine.Infrastructure.Repositories;

public sealed class AzureTableTranscriptSessionRepository : ITranscriptSessionRepository
{
    private readonly TableClient _table;
    private readonly ILogger<AzureTableTranscriptSessionRepository> _logger;
    private int _tableEnsured;   // 0 = not yet, 1 = done; flipped atomically

    public AzureTableTranscriptSessionRepository(
        IOptions<AzureTableStorageOptions> options,
        ILogger<AzureTableTranscriptSessionRepository> logger)
    {
        var opts = options.Value;
        _table  = new TableClient(opts.ConnectionString, opts.TableName);
        _logger = logger;
    }

    // ── Lazy table creation ───────────────────────────────────────────────────

    private async Task EnsureTableAsync(CancellationToken ct)
    {
        if (Interlocked.Exchange(ref _tableEnsured, 1) == 0)
        {
            await _table.CreateIfNotExistsAsync(ct);
            _logger.LogInformation("Azure Table Storage ready: {Table}", _table.Name);
        }
    }

    // ── ITranscriptSessionRepository ─────────────────────────────────────────

    public async Task<string> CreateSessionAsync(TranscriptSessionEntity entity, CancellationToken ct = default)
    {
        await EnsureTableAsync(ct);
        await _table.AddEntityAsync(entity, ct);
        _logger.LogInformation("Session created: {SessionId}", entity.RowKey);
        return entity.RowKey;
    }

    public async Task UpdateResultAsync(string sessionId, string resultJson, string status, CancellationToken ct = default)
    {
        await EnsureTableAsync(ct);

        var entity = await GetSessionAsync(sessionId, ct);
        if (entity is null)
        {
            _logger.LogWarning("UpdateResult: session not found {SessionId}", sessionId);
            return;
        }

        entity.ProcessedResultJson = resultJson;
        entity.Status              = status;
        entity.ProcessedAt         = DateTimeOffset.UtcNow;

        await _table.UpdateEntityAsync(entity, entity.ETag, TableUpdateMode.Replace, ct);
        _logger.LogInformation("Session updated: {SessionId} → {Status}", sessionId, status);
    }

    public async Task<TranscriptSessionEntity?> GetSessionAsync(string sessionId, CancellationToken ct = default)
    {
        await EnsureTableAsync(ct);
        try
        {
            var response = await _table.GetEntityAsync<TranscriptSessionEntity>(
                "sessions", sessionId, cancellationToken: ct);
            return response.Value;
        }
        catch (RequestFailedException ex) when (ex.Status == 404)
        {
            return null;
        }
    }

    public async Task<List<TranscriptSessionEntity>> ListSessionsAsync(int maxItems = 50, CancellationToken ct = default)
    {
        await EnsureTableAsync(ct);

        var results = new List<TranscriptSessionEntity>();

        await foreach (var entity in _table.QueryAsync<TranscriptSessionEntity>(
            e => e.PartitionKey == "sessions",
            cancellationToken: ct))
        {
            results.Add(entity);
            if (results.Count >= maxItems) break;
        }

        return [.. results.OrderByDescending(e => e.CreatedAt)];
    }
}
