using System.Text.Json;
using MeetingIntelligence.Shared;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Microsoft.SemanticKernel;
using Microsoft.SemanticKernel.Connectors.AzureOpenAI;
using Microsoft.SemanticKernel.Connectors.OpenAI;

namespace MeetingIntelligence.AgentEngine.Services;

/// <summary>
/// Configuration bound from appsettings / environment variables.
/// Never hardcode secrets — load them from Azure Key Vault or environment.
/// </summary>
public sealed class AzureOpenAIOptions
{
    public const string Section = "AzureOpenAI";
    public string Endpoint { get; set; } = string.Empty;
    public string ApiKey { get; set; } = string.Empty;
    /// <summary>Deployment name for the BusinessTranslator (temperature 0.7).</summary>
    public string TranslatorDeployment { get; set; } = string.Empty;
    /// <summary>Deployment name for the StructuredExecutor (temperature 0.0).</summary>
    public string ExecutorDeployment { get; set; } = string.Empty;
}

/// <summary>
/// Configuration for direct OpenAI API access (local dev / testing only).
/// Set <see cref="UseOpenAI"/> to <c>true</c> in appsettings.Development.json
/// to bypass Azure OpenAI and hit api.openai.com directly.
/// </summary>
public sealed class OpenAIOptions
{
    public const string Section = "OpenAI";
    /// <summary>
    /// When true the pipeline uses the direct OpenAI API instead of Azure OpenAI.
    /// Intended for local development only — leave false (or omit) in production.
    /// </summary>
    public bool UseOpenAI { get; set; }
    public string ApiKey { get; set; } = string.Empty;
    /// <summary>Model id for both agents, e.g. "gpt-4o" or "gpt-4-turbo".</summary>
    public string ModelId { get; set; } = "gpt-4o";
}

/// <summary>
/// Sequential two-step Semantic Kernel prompt pipeline:
///   Step 1 — BusinessTranslator  : decode jargon → literal prose
///   Step 2 — StructuredExecutor  : literal prose → typed JSON
///
/// Prompts live in Plugins/MeetingIntelligencePlugin/{Function}/skprompt.txt.
/// Execution settings (temperature, max_tokens) are in the companion config.json.
/// ResponseFormat is injected at call-time because it requires a CLR type reference
/// that cannot be expressed in config.json.
/// </summary>
public sealed class TranscriptProcessingService
{
    private readonly IOptions<AzureOpenAIOptions> _azureOptions;
    private readonly IOptions<OpenAIOptions> _openAiOptions;
    private readonly ILogger<TranscriptProcessingService> _logger;

    private static readonly string PluginRoot =
        Path.Combine(AppContext.BaseDirectory, "Plugins");

    public TranscriptProcessingService(
        IOptions<AzureOpenAIOptions> azureOptions,
        IOptions<OpenAIOptions> openAiOptions,
        ILogger<TranscriptProcessingService> logger)
    {
        _azureOptions  = azureOptions;
        _openAiOptions = openAiOptions;
        _logger        = logger;
    }

    public async Task<MeetingAnalysisResult> ProcessAsync(
        TranscriptProcessingRequest request,
        CancellationToken cancellationToken = default)
    {
        _logger.LogInformation(
            "Starting transcript pipeline for meeting: {Subject}", request.MeetingSubject);

        var oaiCfg = _openAiOptions.Value;
        var kernel  = BuildKernel(_azureOptions.Value, oaiCfg);

        var plugin = kernel.ImportPluginFromPromptDirectory(
            Path.Combine(PluginRoot, "MeetingIntelligencePlugin"));

        // ── Step 1: BusinessTranslator ────────────────────────────────────────
        _logger.LogInformation("Invoking BusinessTranslator");

        var translatorResult = await kernel.InvokeAsync(
            plugin["BusinessTranslator"],
            new KernelArguments
            {
                ["rawTranscript"]      = request.RawTranscript,
                ["meetingSubject"]     = request.MeetingSubject,
                ["meetingDescription"] = request.MeetingDescription,
                ["attendeeList"]       = request.AttendeeList
            },
            cancellationToken);

        string decodedProse = translatorResult.GetValue<string>() ?? string.Empty;

        _logger.LogInformation(
            "BusinessTranslator produced {Len} chars of decoded prose", decodedProse.Length);

        // ── Step 2: StructuredExecutor ────────────────────────────────────────
        // ResponseFormat requires a CLR type — override the config.json defaults here.
        _logger.LogInformation("Invoking StructuredExecutor");

        PromptExecutionSettings executorSettings = oaiCfg.UseOpenAI
            ? new OpenAIPromptExecutionSettings
                { Temperature = 0.0, ResponseFormat = typeof(MeetingAnalysisResult) }
            : new AzureOpenAIPromptExecutionSettings
                { Temperature = 0.0, ResponseFormat = typeof(MeetingAnalysisResult) };

        var executorResult = await kernel.InvokeAsync(
            plugin["StructuredExecutor"],
            new KernelArguments(executorSettings)
            {
                ["decodedProse"] = decodedProse
            },
            cancellationToken);

        string json = executorResult.GetValue<string>() ?? string.Empty;

        var result = JsonSerializer.Deserialize<MeetingAnalysisResult>(
            json, new JsonSerializerOptions { PropertyNameCaseInsensitive = true })
            ?? throw new InvalidOperationException(
                "StructuredExecutor returned output that could not be deserialised.");

        _logger.LogInformation(
            "Pipeline complete. Actions={Count}, Alignment={Score}",
            result.ActionItems.Count, result.MeetingPulse.TeamAlignmentScore);

        return result;
    }

    private static Kernel BuildKernel(AzureOpenAIOptions azCfg, OpenAIOptions oaiCfg)
    {
        var builder = Kernel.CreateBuilder();

        if (oaiCfg.UseOpenAI)
            builder.AddOpenAIChatCompletion(oaiCfg.ModelId, oaiCfg.ApiKey);
        else
            builder.AddAzureOpenAIChatCompletion(
                azCfg.TranslatorDeployment, azCfg.Endpoint, azCfg.ApiKey);

        return builder.Build();
    }
}
