using System.Text.Json.Serialization;

namespace MeetingIntelligence.Shared;

// ─── Root contract returned by the dual-agent pipeline ────────────────────────

/// <summary>
/// Top-level output produced by the StructuredExecutor agent and consumed
/// by both the Blazor workspace and the Planner middleware controller.
/// </summary>
public sealed class MeetingAnalysisResult
{
    [JsonPropertyName("meetingSummary")]
    public string MeetingSummary { get; set; } = string.Empty;

    [JsonPropertyName("meetingPulse")]
    public MeetingPulse MeetingPulse { get; set; } = new();

    [JsonPropertyName("keyDecisions")]
    public List<KeyDecision> KeyDecisions { get; set; } = [];

    [JsonPropertyName("actionItems")]
    public List<ActionItem> ActionItems { get; set; } = [];
}

// ─── Meeting Pulse (team health signal) ───────────────────────────────────────

/// <summary>
/// Captures the subjective emotional / alignment tone of the meeting.
/// </summary>
public sealed class MeetingPulse
{
    /// <summary>
    /// Holistic team-alignment score expressed as an integer 0–100.
    /// 0 = fully misaligned / hostile, 100 = unanimous, energised consensus.
    /// </summary>
    [JsonPropertyName("teamAlignmentScore")]
    public int TeamAlignmentScore { get; set; }

    /// <summary>
    /// One- or two-sentence qualitative description of the overall tone
    /// (e.g. "Cautiously optimistic with unresolved tension around timeline.").
    /// </summary>
    [JsonPropertyName("toneDescription")]
    public string ToneDescription { get; set; } = string.Empty;

    /// <summary>
    /// Per-participant engagement signals inferred from the transcript.
    /// </summary>
    [JsonPropertyName("participantEngagement")]
    public List<ParticipantEngagementEntry> ParticipantEngagement { get; set; } = [];
}

/// <summary>
/// AI-inferred engagement profile for a single meeting participant.
/// </summary>
public sealed class ParticipantEngagementEntry
{
    /// <summary>Full display name of the participant.</summary>
    [JsonPropertyName("name")]
    public string Name { get; set; } = string.Empty;

    /// <summary>Inferred role or department (e.g. "Engineering Lead", "Product").</summary>
    [JsonPropertyName("role")]
    public string Role { get; set; } = string.Empty;

    /// <summary>
    /// Engagement level: Engaged | Positive | Neutral | Passive | Disengaged
    /// </summary>
    [JsonPropertyName("engagementLevel")]
    public string EngagementLevel { get; set; } = "Neutral";
}

// ─── Key Decisions ────────────────────────────────────────────────────────────

/// <summary>
/// A concrete decision that was reached during the meeting.
/// </summary>
public sealed class KeyDecision
{
    /// <summary>Topic or agenda item that the decision relates to.</summary>
    [JsonPropertyName("topic")]
    public string Topic { get; set; } = string.Empty;

    /// <summary>The specific decision that was made.</summary>
    [JsonPropertyName("decisionMade")]
    public string DecisionMade { get; set; } = string.Empty;
}

// ─── Action Items ─────────────────────────────────────────────────────────────

/// <summary>Priority tiers for an action item, used for Planner bucket mapping.</summary>
[JsonConverter(typeof(JsonStringEnumConverter))]
public enum ActionPriority { Low, Medium, High, Critical }

/// <summary>
/// A discrete deliverable extracted from the transcript, ready for Planner.
/// </summary>
public sealed class ActionItem
{
    /// <summary>Short, imperative task title suitable for a Planner card.</summary>
    [JsonPropertyName("taskTitle")]
    public string TaskTitle { get; set; } = string.Empty;

    /// <summary>
    /// Name of the person mentioned (or most likely inferred) as the owner.
    /// May be a display name or email alias resolved via the attendee list.
    /// </summary>
    [JsonPropertyName("suggestedOwner")]
    public string SuggestedOwner { get; set; } = string.Empty;

    /// <summary>
    /// Expanded plain-English description derived from the decoded transcript —
    /// free of jargon, metaphors, or ambiguous pronouns.
    /// </summary>
    [JsonPropertyName("contextOrDescription")]
    public string ContextOrDescription { get; set; } = string.Empty;

    [JsonPropertyName("priority")]
    public ActionPriority Priority { get; set; } = ActionPriority.Medium;

    [JsonPropertyName("attachments")]
    public List<PlannerAttachment> Attachments { get; set; } = [];
}

/// <summary>
/// A URL-based attachment to be added as a Planner external reference.
/// </summary>
public sealed class PlannerAttachment
{
    [JsonPropertyName("url")]
    public string Url { get; set; } = string.Empty;

    [JsonPropertyName("alias")]
    public string Alias { get; set; } = string.Empty;
}

// ─── Pipeline input ───────────────────────────────────────────────────────────

/// <summary>
/// Request payload sent to the AgentEngine processing endpoint.
/// Carries the raw transcript and the out-of-band meeting metadata used
/// by the BusinessTranslator agent to resolve ambiguous references.
/// </summary>
public sealed class TranscriptProcessingRequest
{
    /// <summary>Raw, verbatim meeting transcript text.</summary>
    public string RawTranscript { get; set; } = string.Empty;

    /// <summary>Calendar subject / meeting title (e.g. "Q3 Planning – Roadmap Sync").</summary>
    public string MeetingSubject { get; set; } = string.Empty;

    /// <summary>Meeting invite body / agenda description.</summary>
    public string MeetingDescription { get; set; } = string.Empty;

    /// <summary>
    /// Comma-separated or newline-separated list of attendee display names
    /// (and optionally email addresses) to help disambiguate pronouns.
    /// </summary>
    public string AttendeeList { get; set; } = string.Empty;
}

// ─── Planner publish request ──────────────────────────────────────────────────

/// <summary>
/// Payload sent from the Blazor workspace to the Planner middleware controller
/// after the human-in-the-loop review step.
/// </summary>
public sealed class PlannerPublishRequest
{
    public string PlanId { get; set; } = string.Empty;
    public List<ActionItem> ApprovedItems { get; set; } = [];
}

// ─── Planner browse contracts ─────────────────────────────────────────────────

/// <summary>
/// A Microsoft Planner plan surfaced in the plan-picker modal.
/// Returned by GET /api/planner/plans.
/// </summary>
public sealed class PlannerPlanDto
{
    [JsonPropertyName("id")]
    public string Id { get; set; } = string.Empty;

    [JsonPropertyName("title")]
    public string Title { get; set; } = string.Empty;

    /// <summary>Display name of the owning Microsoft 365 group (empty when unresolvable).</summary>
    [JsonPropertyName("groupName")]
    public string GroupName { get; set; } = string.Empty;
}

// ─── Meeting list ─────────────────────────────────────────────────────────────

/// <summary>
/// Lightweight summary of a persisted session — used in the meeting history list.
/// Does not carry the full result JSON (fetched on-demand when a card is opened).
/// </summary>
public sealed class TranscriptSessionListItem
{
    [JsonPropertyName("sessionId")]
    public string SessionId { get; set; } = string.Empty;

    [JsonPropertyName("meetingSubject")]
    public string MeetingSubject { get; set; } = string.Empty;

    [JsonPropertyName("status")]
    public string Status { get; set; } = string.Empty;

    [JsonPropertyName("createdAt")]
    public DateTimeOffset CreatedAt { get; set; }

    [JsonPropertyName("processedAt")]
    public DateTimeOffset? ProcessedAt { get; set; }

    [JsonPropertyName("attendeeCount")]
    public int AttendeeCount { get; set; }

    [JsonPropertyName("decisionsCount")]
    public int DecisionsCount { get; set; }

    [JsonPropertyName("tasksCount")]
    public int TasksCount { get; set; }

    /// <summary>First ~150 chars of the AI-generated meeting summary.</summary>
    [JsonPropertyName("summarySnippet")]
    public string SummarySnippet { get; set; } = string.Empty;
}

// ─── URL fetch request ────────────────────────────────────────────────────────

/// <summary>
/// Request body for the /api/transcript/fetch-url endpoint.
/// Used in dev/test mode to load a transcript from a OneDrive direct-download URL.
/// </summary>
public sealed class UrlFetchRequest
{
    public string Url { get; set; } = string.Empty;
}

// ─── Session persistence contracts ───────────────────────────────────────────

/// <summary>
/// Response returned by POST /api/transcript after a successful dual-agent run.
/// Wraps the analysis result together with the durable session identifier that
/// the Blazor client can store in localStorage for workspace restoration.
/// </summary>
public sealed class SessionProcessingResponse
{
    [JsonPropertyName("sessionId")]
    public string SessionId { get; set; } = string.Empty;

    [JsonPropertyName("createdAt")]
    public DateTimeOffset CreatedAt { get; set; }

    [JsonPropertyName("result")]
    public MeetingAnalysisResult Result { get; set; } = new();
}

/// <summary>
/// Full session snapshot returned by GET /api/transcript/{sessionId}.
/// Contains everything the Blazor workspace needs to restore its state after
/// the user navigates away and returns.
/// </summary>
public sealed class TranscriptSessionDto
{
    [JsonPropertyName("sessionId")]
    public string SessionId { get; set; } = string.Empty;

    [JsonPropertyName("meetingSubject")]
    public string MeetingSubject { get; set; } = string.Empty;

    [JsonPropertyName("meetingDescription")]
    public string MeetingDescription { get; set; } = string.Empty;

    [JsonPropertyName("attendeeList")]
    public string AttendeeList { get; set; } = string.Empty;

    [JsonPropertyName("rawTranscript")]
    public string RawTranscript { get; set; } = string.Empty;

    /// <summary>Null when status is Pending or Failed.</summary>
    [JsonPropertyName("processedResult")]
    public MeetingAnalysisResult? ProcessedResult { get; set; }

    [JsonPropertyName("status")]
    public string Status { get; set; } = string.Empty;

    [JsonPropertyName("createdAt")]
    public DateTimeOffset CreatedAt { get; set; }

    [JsonPropertyName("processedAt")]
    public DateTimeOffset? ProcessedAt { get; set; }
}
