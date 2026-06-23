using MeetingIntelligence.AgentEngine.Infrastructure.Entities;

namespace MeetingIntelligence.AgentEngine.Infrastructure.Repositories;

public interface ITranscriptSessionRepository
{
    /// <summary>Inserts a new session row and returns the assigned SessionId.</summary>
    Task<string> CreateSessionAsync(TranscriptSessionEntity entity, CancellationToken ct = default);

    /// <summary>Patches the result JSON and status on an existing row.</summary>
    Task UpdateResultAsync(string sessionId, string resultJson, string status, CancellationToken ct = default);

    /// <summary>Retrieves a session by its SessionId; returns null if not found.</summary>
    Task<TranscriptSessionEntity?> GetSessionAsync(string sessionId, CancellationToken ct = default);

    /// <summary>Returns up to <paramref name="maxItems"/> sessions ordered newest first.</summary>
    Task<List<TranscriptSessionEntity>> ListSessionsAsync(int maxItems = 50, CancellationToken ct = default);
}
