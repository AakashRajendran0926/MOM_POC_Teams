using System.Net;
using MeetingIntelligence.Shared;
using Microsoft.Bot.Builder;
using Microsoft.Bot.Builder.Integration.AspNet.Core;
using Microsoft.Bot.Connector.Authentication;
using Microsoft.Bot.Schema;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;

namespace MeetingIntelligence.AgentEngine.Bot;

/// <summary>
/// Options for the Teams bot channel.
/// </summary>
public sealed class BotOptions
{
    public const string Section = "Bot";
    public string AppId     { get; set; } = string.Empty;
    public string AppSecret { get; set; } = string.Empty;
    public string TenantId  { get; set; } = string.Empty;
}

/// <summary>
/// Core bot activity handler.
/// Handles the standard lifecycle events and provides the
/// <see cref="SendProactiveNotificationAsync"/> helper for the
/// post-processing proactive card delivery.
/// </summary>
public sealed class MeetingIntelligenceBot : ActivityHandler
{
    private readonly ILogger<MeetingIntelligenceBot> _logger;

    public MeetingIntelligenceBot(ILogger<MeetingIntelligenceBot> logger)
    {
        _logger = logger;
    }

    protected override async Task OnMessageActivityAsync(
        ITurnContext<IMessageActivity> turnContext,
        CancellationToken cancellationToken)
    {
        _logger.LogInformation("Received message from {User}", turnContext.Activity.From?.Name);
        var reply = MessageFactory.Text(
            "Hi! I'm the Meeting Intelligence bot. " +
            "Once your transcript is processed, I'll send you an interactive summary card.");
        await turnContext.SendActivityAsync(reply, cancellationToken);
    }

    protected override Task OnMembersAddedAsync(
        IList<ChannelAccount> membersAdded,
        ITurnContext<IConversationUpdateActivity> turnContext,
        CancellationToken cancellationToken)
    {
        _logger.LogInformation("{Count} member(s) added to conversation", membersAdded.Count);
        return Task.CompletedTask;
    }
}

/// <summary>
/// Service responsible for sending the proactive Adaptive Card notification
/// to a Teams conversation after the agent pipeline completes.
/// </summary>
public sealed class ProactiveNotificationService
{
    private readonly IBotFrameworkHttpAdapter _adapter;
    private readonly IOptions<BotOptions> _botOptions;
    private readonly ILogger<ProactiveNotificationService> _logger;

    public ProactiveNotificationService(
        IBotFrameworkHttpAdapter adapter,
        IOptions<BotOptions> botOptions,
        ILogger<ProactiveNotificationService> logger)
    {
        _adapter    = adapter;
        _botOptions = botOptions;
        _logger     = logger;
    }

    /// <summary>
    /// Sends the processing-complete Adaptive Card to a saved conversation reference.
    /// The <paramref name="conversationReference"/> should have been persisted when
    /// the bot was first messaged by the user.
    /// </summary>
    public async Task SendProcessingCompleteCardAsync(
        ConversationReference conversationReference,
        MeetingAnalysisResult result,
        CancellationToken cancellationToken = default)
    {
        _logger.LogInformation(
            "Sending proactive notification to conversation {ConversationId}",
            conversationReference.Conversation?.Id);

        await ((BotAdapter)_adapter).ContinueConversationAsync(
            _botOptions.Value.AppId,
            conversationReference,
            async (turnContext, ct) =>
            {
                var cardActivity = BuildAdaptiveCardActivity(result);
                await turnContext.SendActivityAsync(cardActivity, ct);
            },
            cancellationToken);
    }

    private static IActivity BuildAdaptiveCardActivity(MeetingAnalysisResult result)
    {
        // Build the Adaptive Card payload inline; the full card template is in
        // appPackage/adaptiveCards/processingComplete.json for the Teams manifest.
        var cardJson = System.Text.Json.JsonSerializer.Serialize(new
        {
            type    = "AdaptiveCard",
            version = "1.5",
            body = new object[]
            {
                new { type = "TextBlock", text = "Meeting Intelligence – Processing Complete", size = "Large", weight = "Bolder", wrap = true },
                new { type = "TextBlock", text = result.MeetingSummary, wrap = true },
                new { type = "FactSet", facts = new[]
                    {
                        new { title = "Alignment Score", value = $"{result.MeetingPulse.TeamAlignmentScore}/100" },
                        new { title = "Tone",            value = result.MeetingPulse.ToneDescription },
                        new { title = "Action Items",    value = result.ActionItems.Count.ToString() },
                        new { title = "Key Decisions",   value = result.KeyDecisions.Count.ToString() }
                    }
                }
            },
            actions = new object[]
            {
                new
                {
                    type  = "Action.OpenUrl",
                    title = "Open Workspace",
                    url   = "https://teams.microsoft.com"   // replaced by the actual deep-link at runtime
                }
            }
        });

        var attachment = new Attachment
        {
            ContentType = "application/vnd.microsoft.card.adaptive",
            Content     = System.Text.Json.JsonDocument.Parse(cardJson).RootElement
        };

        return MessageFactory.Attachment(attachment);
    }
}
