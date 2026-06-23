/**
 * teamsTabInterop.js
 * 
 * Thin JS interop layer between the Blazor WebAssembly tab and the
 * Microsoft Teams JS client SDK (teams-js v2).
 * 
 * Loaded via <script> in wwwroot/index.html.
 * Called by MeetingWorkspace.razor.cs via IJSRuntime.
 */

window.teamsTabInterop = (() => {

    let _teamsInitialised = false;

    /**
     * Initialises the Teams JS SDK, acquires an SSO token via
     * authentication.getAuthToken(), and returns true if successful.
     * Returns false when running outside of a Teams frame.
     */
    async function initAndCheckAuth() {
        // Guard: microsoftTeams may not be available in plain browser dev mode
        if (typeof microsoftTeams === 'undefined') {
            console.warn('[TeamsTabInterop] microsoftTeams SDK not found — running outside Teams.');
            return false;
        }

        if (!_teamsInitialised) {
            await microsoftTeams.app.initialize();
            _teamsInitialised = true;
        }

        try {
            const token = await new Promise((resolve, reject) => {
                microsoftTeams.authentication.getAuthToken({
                    successCallback: resolve,
                    failureCallback: reject
                });
            });

            // The token is an Entra ID access token for the tab's App Registration.
            // Store it so the Blazor HttpClient can attach it as a Bearer header.
            window.__teamsAccessToken = token;
            console.info('[TeamsTabInterop] SSO token acquired successfully.');
            return true;
        } catch (err) {
            console.error('[TeamsTabInterop] SSO token acquisition failed:', err);
            return false;
        }
    }

    /** Returns the cached SSO token (or null). */
    function getAccessToken() {
        return window.__teamsAccessToken ?? null;
    }

    return { initAndCheckAuth, getAccessToken };
})();
