namespace MeetingIntelligence.BlazorTab.Services;

/// <summary>
/// Holds the Teams SSO access token acquired by teamsTabInterop.js.
/// Registered as Singleton so <see cref="TeamsAuthMessageHandler"/> can read it
/// without needing JS interop on every HTTP request.
/// </summary>
public sealed class TeamsSessionService
{
    public string? AccessToken { get; private set; }
    public bool IsAuthenticated => !string.IsNullOrEmpty(AccessToken);

    public void SetToken(string token) => AccessToken = token;
    public void ClearToken()           => AccessToken = null;
}
