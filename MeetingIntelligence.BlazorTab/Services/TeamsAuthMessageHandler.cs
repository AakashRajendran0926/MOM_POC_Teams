using System.Net.Http.Headers;

namespace MeetingIntelligence.BlazorTab.Services;

/// <summary>
/// Delegating handler that attaches the Teams SSO token as a Bearer
/// Authorization header on every outbound request to the AgentEngine API.
/// Falls through silently when no token is present (e.g. plain-browser dev).
/// </summary>
public sealed class TeamsAuthMessageHandler : DelegatingHandler
{
    private readonly TeamsSessionService _session;

    public TeamsAuthMessageHandler(TeamsSessionService session) => _session = session;

    protected override Task<HttpResponseMessage> SendAsync(
        HttpRequestMessage request, CancellationToken cancellationToken)
    {
        if (!string.IsNullOrEmpty(_session.AccessToken))
            request.Headers.Authorization =
                new AuthenticationHeaderValue("Bearer", _session.AccessToken);

        return base.SendAsync(request, cancellationToken);
    }
}
