using Azure;
using Azure.Data.Tables;

namespace MeetingIntelligence.AgentEngine.Infrastructure.Entities;

/// <summary>
/// One row in the MeetingSessions table.
/// PartitionKey = "sessions" (fixed for POC — shard by date/tenant in production).
/// RowKey       = SessionId (Guid string).
/// </summary>
public sealed class TranscriptSessionEntity : ITableEntity
{
    public string PartitionKey { get; set; } = "sessions";
    public string RowKey       { get; set; } = string.Empty;   // SessionId
    public DateTimeOffset? Timestamp { get; set; }
    public ETag ETag { get; set; }

    public string  MeetingSubject      { get; set; } = string.Empty;
    public string  MeetingDescription  { get; set; } = string.Empty;
    public string  AttendeeList        { get; set; } = string.Empty;

    /// <summary>Raw verbatim transcript (≤ 32 K UTF-16 chars per Azure Table property limit).</summary>
    public string  RawTranscript       { get; set; } = string.Empty;

    /// <summary>JSON-serialised MeetingAnalysisResult; null until processing completes.</summary>
    public string? ProcessedResultJson { get; set; }

    public string  Status              { get; set; } = SessionStatus.Pending;
    public DateTimeOffset  CreatedAt   { get; set; }
    public DateTimeOffset? ProcessedAt { get; set; }
}

public static class SessionStatus
{
    public const string Pending   = "Pending";
    public const string Processed = "Processed";
    public const string Failed    = "Failed";
}
