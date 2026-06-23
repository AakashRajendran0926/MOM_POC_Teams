using MeetingIntelligence.BlazorTab.Services;
using MeetingIntelligence.Shared;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Forms;
using Microsoft.JSInterop;

namespace MeetingIntelligence.BlazorTab.Pages;

public partial class MeetingWorkspace : ComponentBase
{
    [Inject] private MeetingApiService         ApiService   { get; set; } = default!;
    [Inject] private TeamsSessionService       TeamsSession { get; set; } = default!;
    [Inject] private ILogger<MeetingWorkspace> Logger       { get; set; } = default!;
    [Inject] private IJSRuntime                JS           { get; set; } = default!;
    [Inject] private NavigationManager         NavManager   { get; set; } = default!;

    private const string SessionStorageKey = "mom_poc_session_id";

    // ── Auth ──────────────────────────────────────────────────────────────────
    private bool _isAuthenticated;

    // ── Session list ──────────────────────────────────────────────────────────
    private bool   _isLoadingSessions;
    private string? _sessionsLoadError;
    private string _sessionSearch = string.Empty;
    private List<TranscriptSessionListItem> _sessions = [];

    // ── New-meeting modal ─────────────────────────────────────────────────────
    private bool _showNewMeetingModal;
    private bool _isProcessing;
    private string _errorMessage = string.Empty;

    // ── Input form (inside modal) ─────────────────────────────────────────────
    private enum InputMode { Paste, FileUpload, OneDriveUrl }
    private InputMode _inputMode = InputMode.Paste;

    private readonly TranscriptProcessingRequest _request = new();
    private string _uploadedFileName = string.Empty;
    private string _oneDriveUrl      = string.Empty;
    private bool   _isFetchingUrl;

    // ─────────────────────────────────────────────────────────────────────────

    protected override async Task OnAfterRenderAsync(bool firstRender)
    {
        if (!firstRender) return;

        try
        {
            _isAuthenticated = await JS.InvokeAsync<bool>("teamsTabInterop.initAndCheckAuth");
            if (_isAuthenticated)
            {
                var token = await JS.InvokeAsync<string?>("teamsTabInterop.getAccessToken");
                if (!string.IsNullOrEmpty(token))
                    TeamsSession.SetToken(token);
            }
        }
        catch (Exception ex)
        {
            Logger.LogWarning(ex, "Teams JS SDK init skipped (not running inside Teams)");
        }

        // If a previous workspace session was saved, jump straight to it
        try
        {
            var savedId = await JS.InvokeAsync<string?>("localStorage.getItem", SessionStorageKey);
            if (!string.IsNullOrEmpty(savedId))
            {
                NavManager.NavigateTo($"/workspace/{savedId}");
                return;
            }
        }
        catch { /* JS not available (pre-render) */ }

        StateHasChanged();
        await LoadSessionsAsync();
    }

    // ── Session list ──────────────────────────────────────────────────────────

    private async Task LoadSessionsAsync()
    {
        _isLoadingSessions = true;
        _sessionsLoadError = null;
        StateHasChanged();
        try
        {
            _sessions = await ApiService.ListSessionsAsync();
        }
        catch (Exception ex)
        {
            Logger.LogWarning(ex, "Could not load session list");
            _sessionsLoadError = "Could not load meeting history. Check your connection and try again.";
        }
        finally
        {
            _isLoadingSessions = false;
            StateHasChanged();
        }
    }

    // ── New-meeting modal ─────────────────────────────────────────────────────

    private void OpenNewMeetingModal()
    {
        _request.MeetingSubject     = string.Empty;
        _request.MeetingDescription = string.Empty;
        _request.AttendeeList       = string.Empty;
        _request.RawTranscript      = string.Empty;
        _uploadedFileName           = string.Empty;
        _oneDriveUrl                = string.Empty;
        _inputMode                  = InputMode.Paste;
        _errorMessage               = string.Empty;
        _showNewMeetingModal        = true;
    }

    private void CloseNewMeetingModal()
    {
        if (_isProcessing) return;   // don't allow close while analysing
        _showNewMeetingModal = false;
    }

    // ── Input mode ────────────────────────────────────────────────────────────

    private void SetInputMode(InputMode mode)
    {
        if (_inputMode == mode) return;
        _inputMode             = mode;
        _request.RawTranscript = string.Empty;
        _uploadedFileName      = string.Empty;
        _oneDriveUrl           = string.Empty;
        _errorMessage          = string.Empty;
    }

    // ── File upload ───────────────────────────────────────────────────────────

    private async Task HandleFileSelected(InputFileChangeEventArgs e)
    {
        var file = e.File;
        if (!file.Name.EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
        {
            _errorMessage = "Only .txt files are supported.";
            return;
        }
        _errorMessage = string.Empty;
        try
        {
            using var stream = file.OpenReadStream(maxAllowedSize: 5 * 1024 * 1024);
            using var reader = new StreamReader(stream);
            _request.RawTranscript = await reader.ReadToEndAsync();
            _uploadedFileName      = file.Name;
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Failed to read transcript file");
            _errorMessage = "Failed to read the file. Make sure it is a valid .txt file under 5 MB.";
        }
        StateHasChanged();
    }

    private void ClearFile()
    {
        _request.RawTranscript = string.Empty;
        _uploadedFileName      = string.Empty;
    }

    // ── OneDrive URL fetch ────────────────────────────────────────────────────

    private async Task HandleFetchUrlAsync()
    {
        if (string.IsNullOrWhiteSpace(_oneDriveUrl)) return;
        _isFetchingUrl = true;
        _errorMessage  = string.Empty;
        StateHasChanged();
        try
        {
            var text = await ApiService.FetchTranscriptFromUrlAsync(_oneDriveUrl);
            if (string.IsNullOrWhiteSpace(text))
                _errorMessage = "The URL returned empty content. Check that it's a direct download link.";
            else
                _request.RawTranscript = text;
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Failed to fetch transcript from URL");
            _errorMessage = $"Could not fetch transcript: {ex.Message}";
        }
        finally
        {
            _isFetchingUrl = false;
            StateHasChanged();
        }
    }

    // ── Process transcript ────────────────────────────────────────────────────

    private async Task HandleProcessTranscriptAsync()
    {
        _errorMessage  = string.Empty;
        _isProcessing  = true;
        StateHasChanged();
        try
        {
            var response = await ApiService.ProcessTranscriptAsync(_request);
            if (response is not null)
            {
                await JS.InvokeVoidAsync("localStorage.setItem", SessionStorageKey, response.SessionId);
                NavManager.NavigateTo($"/workspace/{response.SessionId}");
            }
        }
        catch (HttpRequestException ex)
        {
            Logger.LogError(ex, "HTTP error calling AgentEngine");
            _errorMessage = $"Could not reach the processing service: {ex.Message}";
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Unexpected error during transcript processing");
            _errorMessage = "An unexpected error occurred. Please try again.";
        }
        finally
        {
            _isProcessing = false;
            StateHasChanged();
        }
    }
}
