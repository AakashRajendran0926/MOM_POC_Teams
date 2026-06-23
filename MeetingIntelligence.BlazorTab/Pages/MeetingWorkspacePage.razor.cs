using MeetingIntelligence.BlazorTab.Services;
using MeetingIntelligence.Shared;
using Microsoft.AspNetCore.Components;
using Microsoft.JSInterop;

namespace MeetingIntelligence.BlazorTab.Pages;

public partial class MeetingWorkspacePage : ComponentBase
{
    [Parameter] public string SessionId { get; set; } = string.Empty;

    [Inject] private MeetingApiService             ApiService   { get; set; } = default!;
    [Inject] private TeamsSessionService           TeamsSession { get; set; } = default!;
    [Inject] private ILogger<MeetingWorkspacePage> Logger       { get; set; } = default!;
    [Inject] private IJSRuntime                    JS           { get; set; } = default!;
    [Inject] private NavigationManager             NavManager   { get; set; } = default!;

    private const string SessionStorageKey = "mom_poc_session_id";

    // ── Auth ──────────────────────────────────────────────────────────────────
    private bool _isAuthenticated;

    // ── Session data ──────────────────────────────────────────────────────────
    private bool _isLoading = true;
    private readonly TranscriptProcessingRequest _request = new();
    private DateTimeOffset _sessionCreatedAt;
    private MeetingAnalysisResult? _analysisResult;

    // ── Workspace UI state ────────────────────────────────────────────────────
    private enum MomTab { Overview, DecisionsActions, SharePublish }
    private MomTab _activeTab = MomTab.Overview;
    private readonly Dictionary<int, string> _actionStatus = new();
    private bool   _isPublishing;
    private bool   _publishSuccess;
    private string _errorMessage = string.Empty;

    // ── Task edit modal ───────────────────────────────────────────────────────
    private bool _showTaskEditModal;
    private ActionItem? _editingItem;
    private string _newAttachmentUrl   = string.Empty;
    private string _newAttachmentAlias = string.Empty;

    // ── Planner picker ────────────────────────────────────────────────────────
    private bool _showPlannerPicker;
    private bool _isLoadingPlans;
    private string? _plannerLoadError;
    private string _planSearch = string.Empty;
    private List<PlannerPlanDto> _availablePlans = [];
    private PlannerPlanDto? _selectedPlan;
    private PlannerPlanDto? _connectedPlan;
    private string _planId = string.Empty;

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
            Logger.LogWarning(ex, "Teams JS SDK init skipped");
        }
    }

    protected override async Task OnParametersSetAsync()
    {
        if (string.IsNullOrEmpty(SessionId)) return;

        _isLoading      = true;
        _analysisResult = null;
        _actionStatus.Clear();
        StateHasChanged();

        try
        {
            var session = await ApiService.GetSessionAsync(SessionId);
            if (session?.ProcessedResult is not null)
            {
                _request.MeetingSubject     = session.MeetingSubject;
                _request.MeetingDescription = session.MeetingDescription;
                _request.AttendeeList       = session.AttendeeList;
                _request.RawTranscript      = session.RawTranscript;
                _sessionCreatedAt           = session.CreatedAt;
                _analysisResult             = session.ProcessedResult;
                NormalizeResult(_analysisResult);

                await JS.InvokeVoidAsync("localStorage.setItem", SessionStorageKey, SessionId);
            }
            else
            {
                Logger.LogWarning("Session {SessionId} not found or not processed", SessionId);
            }
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Failed to load session {SessionId}", SessionId);
        }
        finally
        {
            _isLoading = false;
            StateHasChanged();
        }
    }

    // ── Navigation ────────────────────────────────────────────────────────────

    private async Task BackToMeetings()
    {
        await JS.InvokeVoidAsync("localStorage.removeItem", SessionStorageKey);
        NavManager.NavigateTo("/workspace");
    }

    // ── Tab helpers ───────────────────────────────────────────────────────────

    private string GetActionStatus(int idx) =>
        _actionStatus.TryGetValue(idx, out var s) ? s : "To Do";

    private void SetActionStatus(int idx, string status)
    {
        _actionStatus[idx] = status;
        StateHasChanged();
    }

    // ── Task edit modal ───────────────────────────────────────────────────────

    private void OpenTaskEditModal(ActionItem item)
    {
        _editingItem       = item;
        _newAttachmentUrl  = string.Empty;
        _newAttachmentAlias = string.Empty;
        _showTaskEditModal = true;
        StateHasChanged();
    }

    private void CloseTaskEditModal()
    {
        _showTaskEditModal = false;
        _editingItem       = null;
        StateHasChanged();
    }

    private void SaveTaskEdit()
    {
        _showTaskEditModal = false;
        _editingItem       = null;
        StateHasChanged();
    }

    private void AddTaskAttachment()
    {
        if (_editingItem is null || string.IsNullOrWhiteSpace(_newAttachmentUrl)) return;
        _editingItem.Attachments.Add(new PlannerAttachment
        {
            Url   = _newAttachmentUrl.Trim(),
            Alias = _newAttachmentAlias.Trim()
        });
        _newAttachmentUrl   = string.Empty;
        _newAttachmentAlias = string.Empty;
        StateHasChanged();
    }

    private void RemoveTaskAttachment(int idx)
    {
        _editingItem?.Attachments.RemoveAt(idx);
        StateHasChanged();
    }

    // ── Planner picker ────────────────────────────────────────────────────────

    private async Task OpenPlannerPicker()
    {
        _showPlannerPicker = true;
        _planSearch        = string.Empty;
        _plannerLoadError  = null;
        _selectedPlan      = _connectedPlan;

        if (_availablePlans.Count == 0)
        {
            _isLoadingPlans = true;
            StateHasChanged();
            try
            {
                _availablePlans = await ApiService.GetPlannerPlansAsync();
            }
            catch (Exception ex)
            {
                Logger.LogError(ex, "Failed to load Planner plans");
                _plannerLoadError = "Could not load Planner boards. Make sure you are signed in to Teams.";
            }
            finally
            {
                _isLoadingPlans = false;
            }
        }
        StateHasChanged();
    }

    private void ClosePlannerPicker()
    {
        _showPlannerPicker = false;
        StateHasChanged();
    }

    private void SelectPlan(PlannerPlanDto plan)
    {
        _selectedPlan = plan;
        StateHasChanged();
    }

    private void ConfirmPlanSelection()
    {
        _connectedPlan = _selectedPlan;
        _planId        = _connectedPlan?.Id ?? string.Empty;
        ClosePlannerPicker();
    }

    // ── Publish ───────────────────────────────────────────────────────────────

    private async Task HandleApproveAndPublishAsync()
    {
        if (_analysisResult is null || _connectedPlan is null) return;

        _errorMessage   = string.Empty;
        _publishSuccess = false;
        _isPublishing   = true;
        StateHasChanged();
        try
        {
            await ApiService.PublishToPlannerAsync(new PlannerPublishRequest
            {
                PlanId        = _planId,
                ApprovedItems = _analysisResult.ActionItems
            });
            _publishSuccess = true;
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Failed to publish to Planner");
            _errorMessage = $"Could not publish to Planner: {ex.Message}";
        }
        finally
        {
            _isPublishing = false;
            StateHasChanged();
        }
    }

    // ── Helpers ───────────────────────────────────────────────────────────────

    private static void NormalizeResult(MeetingAnalysisResult r)
    {
        r.ActionItems  ??= [];
        r.KeyDecisions ??= [];
        r.MeetingPulse ??= new();
        r.MeetingPulse.ParticipantEngagement ??= [];
    }
}
