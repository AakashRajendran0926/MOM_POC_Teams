using MeetingIntelligence.BlazorTab;
using MeetingIntelligence.BlazorTab.Services;
using Microsoft.AspNetCore.Components.Web;
using Microsoft.AspNetCore.Components.WebAssembly.Hosting;
using Microsoft.FluentUI.AspNetCore.Components;

var builder = WebAssemblyHostBuilder.CreateDefault(args);
builder.RootComponents.Add<App>("#app");
builder.RootComponents.Add<HeadOutlet>("head::after");

// ─── Fluent UI ────────────────────────────────────────────────────────────────
builder.Services.AddFluentUIComponents();

// ─── Teams auth services ──────────────────────────────────────────────────────
builder.Services.AddSingleton<TeamsSessionService>();
builder.Services.AddTransient<TeamsAuthMessageHandler>();

// ─── API HTTP client — pointed at AgentEngine backend ────────────────────────
var agentEngineBaseUrl = builder.Configuration["AgentEngine:BaseUrl"]
    ?? "https://localhost:7061";

builder.Services.AddHttpClient<MeetingApiService>(client =>
    client.BaseAddress = new Uri(agentEngineBaseUrl))
    .AddHttpMessageHandler<TeamsAuthMessageHandler>();

// ─── Logging ──────────────────────────────────────────────────────────────────
builder.Logging.SetMinimumLevel(LogLevel.Information);

await builder.Build().RunAsync();
