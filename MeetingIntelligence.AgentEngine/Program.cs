using MeetingIntelligence.AgentEngine.Bot;
using MeetingIntelligence.AgentEngine.Controllers;
using MeetingIntelligence.AgentEngine.Infrastructure;
using MeetingIntelligence.AgentEngine.Infrastructure.Repositories;
using MeetingIntelligence.AgentEngine.Services;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.Bot.Builder;
using Microsoft.Bot.Builder.Integration.AspNet.Core;
using Microsoft.Bot.Connector.Authentication;
using Microsoft.Graph;
using Microsoft.Identity.Web;

// Load secrets from .env (if present) into the process environment BEFORE the builder
// reads configuration. .NET's environment-variable provider then maps "Section__Key"
// to "Section:Key", transparently overriding the placeholder values in appsettings.json.
DotNetEnv.Env.TraversePath().Load();

var builder = WebApplication.CreateBuilder(args);
var isDev = builder.Environment.IsDevelopment();

// In dev, skip startup DI validation — Bot services aren't registered locally
// and would crash on build even though the Bot endpoint is never called during testing.
builder.Host.UseDefaultServiceProvider(opts =>
{
    opts.ValidateScopes    = true;
    opts.ValidateOnBuild   = !isDev;
});

// ─── App-specific options (always needed) ────────────────────────────────────
builder.Services.Configure<AzureOpenAIOptions>(
    builder.Configuration.GetSection(AzureOpenAIOptions.Section));
builder.Services.Configure<OpenAIOptions>(
    builder.Configuration.GetSection(OpenAIOptions.Section));
builder.Services.Configure<BotOptions>(
    builder.Configuration.GetSection(BotOptions.Section));

// ─── Auth + Graph (OBO) — always needed for PlannerController ───────────────
builder.Services
    .AddMicrosoftIdentityWebApiAuthentication(builder.Configuration)
    .EnableTokenAcquisitionToCallDownstreamApi()
    .AddMicrosoftGraph(builder.Configuration.GetSection("Graph"))
    .AddInMemoryTokenCaches();

builder.Services.AddAuthorization();

// ─── Bot Framework — only in non-dev (needs external Azure Bot connectivity) ─
if (!isDev)
{
    builder.Services.AddHttpClient();   // CloudAdapter needs IHttpClientFactory
    builder.Services.AddSingleton<BotFrameworkAuthentication, ConfigurationBotFrameworkAuthentication>();
    builder.Services.AddSingleton<IBotFrameworkHttpAdapter, CloudAdapter>();
    builder.Services.AddTransient<IBot, MeetingIntelligenceBot>();
    builder.Services.AddSingleton<ProactiveNotificationService>();
}

// ─── Azure Table Storage persistence ─────────────────────────────────────────
builder.Services.Configure<AzureTableStorageOptions>(
    builder.Configuration.GetSection(AzureTableStorageOptions.Section));
builder.Services.AddSingleton<ITranscriptSessionRepository, AzureTableTranscriptSessionRepository>();

// ─── Core AI service ──────────────────────────────────────────────────────────
builder.Services.AddSingleton<TranscriptProcessingService>();

// ─── Controllers / API ───────────────────────────────────────────────────────
builder.Services.AddControllers();

// ─── CORS — allow Blazor WASM origin ─────────────────────────────────────────
builder.Services.AddCors(opts =>
    opts.AddPolicy("BlazorTab", policy =>
    {
        var origins = (builder.Configuration["AllowedOrigins:BlazorTab"] ?? "http://localhost:5200")
            .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        policy.WithOrigins(origins)
              .AllowAnyMethod()
              .AllowAnyHeader()
              // AllowCredentials requires a specific origin (not wildcard)
              .AllowCredentials();
    }));

// ─── Logging ──────────────────────────────────────────────────────────────────
builder.Logging.AddConsole();
if (!isDev)
    builder.Logging.AddApplicationInsights();

// ─── OpenAPI ──────────────────────────────────────────────────────────────────
builder.Services.AddEndpointsApiExplorer();
builder.Services.AddSwaggerGen();

// ─────────────────────────────────────────────────────────────────────────────
var app = builder.Build();

if (isDev)
{
    app.UseSwagger();
    app.UseSwaggerUI();
}

app.UseHttpsRedirection();
app.UseCors("BlazorTab");
app.UseAuthentication();
app.UseAuthorization();

// Bot endpoint — only wired up when Bot Framework is registered (non-dev)
if (!isDev)
{
    app.MapPost("/api/messages", async (HttpContext context, IBotFrameworkHttpAdapter adapter, IBot bot) =>
        await adapter.ProcessAsync(context.Request, context.Response, bot));
}

app.MapControllers();

app.Run();
