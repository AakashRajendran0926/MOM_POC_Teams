using MeetingIntelligence.Shared;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Identity.Web;
using System.Net;
using System.Text.Json;

namespace MeetingIntelligence.AgentEngine.Controllers;

/// <summary>
/// Middleware controller that translates approved <see cref="ActionItem"/>
/// objects into Microsoft Planner tasks via the Microsoft Graph API.
/// Called by the Blazor "Approve & Publish" button after the human-in-the-loop review.
/// Uses On-Behalf-Of (OBO) token flow via Microsoft.Identity.Web.
/// </summary>
[ApiController]
[Route("api/[controller]")]
[Authorize]
public sealed class PlannerController : ControllerBase
{
    private readonly GraphServiceClient _graphClient;
    private readonly ILogger<PlannerController> _logger;

    public PlannerController(
        GraphServiceClient graphClient,
        ILogger<PlannerController> logger)
    {
        _graphClient = graphClient;
        _logger      = logger;
    }

    /// <summary>
    /// GET /api/planner/plans
    /// Returns all Planner plans the signed-in user has access to,
    /// with the owning group display name resolved via OBO token.
    /// </summary>
    [HttpGet("plans")]
    [AuthorizeForScopes(Scopes = ["Tasks.ReadWrite", "Group.Read.All"])]
    [ProducesResponseType(typeof(IEnumerable<PlannerPlanDto>), StatusCodes.Status200OK)]
    [ProducesResponseType(StatusCodes.Status401Unauthorized)]
    public async Task<IActionResult> GetPlans(CancellationToken cancellationToken)
    {
        var plansResponse = await _graphClient.Me.Planner.Plans
            .GetAsync(cancellationToken: cancellationToken);

        if (plansResponse?.Value is null)
            return Ok(Array.Empty<PlannerPlanDto>());

        var result = new List<PlannerPlanDto>();

        foreach (var plan in plansResponse.Value)
        {
            var dto = new PlannerPlanDto
            {
                Id    = plan.Id    ?? string.Empty,
                Title = plan.Title ?? "Untitled Plan"
            };

            // Resolve owning group display name (Container preferred; Owner is legacy fallback)
            var groupId = plan.Container?.ContainerId ?? plan.Owner;
            if (!string.IsNullOrEmpty(groupId))
            {
                try
                {
                    var group = await _graphClient.Groups[groupId]
                        .GetAsync(
                            req => req.QueryParameters.Select = ["displayName"],
                            cancellationToken);
                    dto.GroupName = group?.DisplayName ?? string.Empty;
                }
                catch (Exception ex)
                {
                    _logger.LogDebug(ex, "Could not resolve group name for owner {GroupId}", groupId);
                }
            }

            result.Add(dto);
        }

        _logger.LogInformation("Returning {Count} Planner plans for user", result.Count);
        return Ok(result);
    }

    /// <summary>
    /// POST /api/planner
    /// Creates Planner tasks for each approved action item.
    /// </summary>
    [HttpPost]
    [AuthorizeForScopes(Scopes = ["Tasks.ReadWrite"])]
    [ProducesResponseType(StatusCodes.Status200OK)]
    [ProducesResponseType(StatusCodes.Status400BadRequest)]
    [ProducesResponseType(StatusCodes.Status401Unauthorized)]
    [ProducesResponseType(StatusCodes.Status500InternalServerError)]
    public async Task<IActionResult> PublishTasks(
        [FromBody] PlannerPublishRequest request,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(request.PlanId))
            return BadRequest(new { error = "PlanId must not be empty." });

        if (request.ApprovedItems is null || request.ApprovedItems.Count == 0)
            return BadRequest(new { error = "ApprovedItems must contain at least one item." });

        _logger.LogInformation(
            "Publishing {Count} tasks to Planner plan {PlanId}",
            request.ApprovedItems.Count, request.PlanId);

        var createdIds = new List<string>();
        var errors     = new List<string>();

        foreach (var item in request.ApprovedItems)
        {
            try
            {
                var task = new PlannerTask
                {
                    PlanId  = request.PlanId,
                    Title   = item.TaskTitle,
                    // Planner priority: 0=Urgent,1=Important,5=Medium,9=Low
                    Priority = item.Priority switch
                    {
                        ActionPriority.Critical => 0,
                        ActionPriority.High     => 1,
                        ActionPriority.Medium   => 5,
                        ActionPriority.Low      => 9,
                        _                       => 5
                    }
                };

                var created = await _graphClient.Planner.Tasks
                    .PostAsync(task, cancellationToken: cancellationToken);

                if (created?.Id is not null)
                {
                    createdIds.Add(created.Id);

                    // Attach description and URL references via the task details endpoint
                    var hasDescription  = !string.IsNullOrWhiteSpace(item.ContextOrDescription);
                    var hasAttachments  = item.Attachments?.Count > 0;

                    if (hasDescription || hasAttachments)
                    {
                        // Fetch the current ETag required for PATCH
                        var details = await _graphClient.Planner.Tasks[created.Id].Details
                            .GetAsync(cancellationToken: cancellationToken);

                        if (details?.AdditionalData?.TryGetValue("@odata.etag", out var etag) == true)
                        {
                            var patchDetails = new PlannerTaskDetails
                            {
                                Description = hasDescription
                                    ? $"{item.ContextOrDescription}\n\nSuggested Owner: {item.SuggestedOwner}"
                                    : null
                            };

                            // Add URL-based attachments as Planner external references
                            if (hasAttachments)
                            {
                                var refs = item.Attachments!
                                    .Where(a => !string.IsNullOrWhiteSpace(a.Url))
                                    .ToDictionary(
                                        a => Uri.EscapeDataString(a.Url),
                                        a => (object?)new Dictionary<string, object?>
                                        {
                                            ["@odata.type"] = "#microsoft.graph.plannerExternalReference",
                                            ["alias"]           = string.IsNullOrWhiteSpace(a.Alias) ? a.Url : a.Alias,
                                            ["previewPriority"] = " !",
                                            ["type"]            = "other"
                                        });

                                if (refs.Count > 0)
                                    patchDetails.References = new PlannerExternalReferences
                                    {
                                        AdditionalData = refs
                                    };
                            }

                            await _graphClient.Planner.Tasks[created.Id].Details
                                .PatchAsync(patchDetails,
                                    cfg => cfg.Headers.Add("If-Match", etag?.ToString() ?? "*"),
                                    cancellationToken);
                        }
                    }

                    _logger.LogInformation(
                        "Created Planner task {TaskId} for item: {Title}",
                        created.Id, item.TaskTitle);
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Failed to create Planner task for item: {Title}", item.TaskTitle);
                errors.Add(item.TaskTitle);
            }
        }

        if (errors.Count > 0)
        {
            return StatusCode((int)HttpStatusCode.MultiStatus, new
            {
                created = createdIds,
                failed  = errors,
                message = "Some tasks could not be created. See 'failed' list."
            });
        }

        return Ok(new { created = createdIds, message = "All tasks published successfully." });
    }
}
