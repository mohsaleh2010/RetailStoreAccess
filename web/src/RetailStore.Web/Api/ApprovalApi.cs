using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The multi-level approval workflow (module 18 of docs/69, docs/125): the same service as the page /approvals (modApprovals
/// in Access). The requests are the user's own (frmApprovals opens for every user): those waiting for his decision, his own, or all
/// of them with APPROVALS; a decision is allowed by the role of the level, never by a permission. The levels need APPROVALS. The
/// requests themselves are made by the documents that need them (purchase order approval, a sale discount above the limit, a cash
/// expense voucher), never here.</summary>
public static class ApprovalApi
{
    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) => r.Status switch
    {
        SaveStatus.Saved => ok(),
        SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
        _ => ApiResults.Refused(http, r.Message),
    };

    /// <summary>A decision: the comment (the reason of a rejection is required).</summary>
    public sealed record Decision(string? Comment);

    public static void Map(RouteGroupBuilder secured)
    {
        secured.MapGet("/approvals", async (string? view, HttpContext http, ApprovalService service) =>
            Results.Ok(await service.RequestsAsync(UserInfo.EmployeeId(http.User), (view ?? "TODO").ToUpperInvariant())))
        .WithTags("Approvals").WithName("ApprovalRequests")
        .WithSummary("The approval requests of a view: TODO = waiting for the decision of the user (his role at their current level, not " +
                     "his own), MINE = his own, ALL = all of them (with APPROVALS, else his own); newest first")
        .Produces<List<ApprovalRow>>();

        secured.MapGet("/approvals/{id:int}/steps", async (int id, ApprovalService service) => Results.Ok(await service.StepsAsync(id)))
        .WithTags("Approvals").WithName("ApprovalSteps")
        .WithSummary("The levels of a request, frozen on the day it was made: the role of each level, its decision (PENDING, APPROVED, " +
                     "REJECTED), who decided it, when and the comment")
        .Produces<List<ApprovalStepRow>>();

        secured.MapPost("/approvals/{id:int}/approve", async (int id, Decision body, HttpContext http, ApprovalService service) =>
            Done(http, await service.DecideAsync(UserInfo.Acting(http.User), id, true, body.Comment), Results.NoContent))
        .WithTags("Approvals").WithName("ApproveRequest")
        .WithSummary("Approve the current level of a pending request, by a user of its role who did not ask for it; the next level " +
                     "waits, or the request is APPROVED (modApprovals.DecideApproval)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        secured.MapPost("/approvals/{id:int}/reject", async (int id, Decision body, HttpContext http, ApprovalService service) =>
            Done(http, await service.DecideAsync(UserInfo.Acting(http.User), id, false, body.Comment), Results.NoContent))
        .WithTags("Approvals").WithName("RejectRequest")
        .WithSummary("Reject a pending request at its current level, with the reason (modApprovals.DecideApproval)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        secured.MapPost("/approvals/{id:int}/cancel", async (int id, HttpContext http, ApprovalService service) =>
            Done(http, await service.CancelAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .WithTags("Approvals").WithName("CancelRequest")
        .WithSummary("Cancel a pending request, or an approved one not used yet: its owner, or a user with APPROVALS " +
                     "(modApprovals.CancelApproval)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var rules = secured.MapGroup("/approval-rules").WithTags("Approvals");

        rules.MapGet("", async (ApprovalService service) => Results.Ok(await service.RulesAsync()))
        .Needs("APPROVALS").WithName("ApprovalRules")
        .WithSummary("The levels of each kind (PURCHASE_ORDER, DISCOUNT, EXPENSE): the level number, the amount from which it is needed " +
                     "and the role that decides it")
        .Produces<List<ApprovalRuleRow>>();

        rules.MapPost("", async (ApprovalRuleRequest body, HttpContext http, ApprovalService service) =>
        {
            var r = await service.SaveRuleAsync(UserInfo.Acting(http.User), 0, body);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("APPROVALS").WithName("AddApprovalRule")
        .WithSummary("Add a level: its kind, number 1-9 once per kind, the amount from which it is needed and the role that decides it " +
                     "(modApprovals.SaveApprovalRule)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        rules.MapPut("/{id:int}", async (int id, ApprovalRuleRequest body, HttpContext http, ApprovalService service) =>
            Done(http, await service.SaveRuleAsync(UserInfo.Acting(http.User), id, body), Results.NoContent))
        .Needs("APPROVALS").WithName("ChangeApprovalRule")
        .WithSummary("Change a level; the requests already made keep their levels (modApprovals.SaveApprovalRule)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        rules.MapDelete("/{id:int}", async (int id, HttpContext http, ApprovalService service) =>
            Done(http, await service.DeleteRuleAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("APPROVALS").WithName("DeleteApprovalRule")
        .WithSummary("Delete a level; the requests already made keep their levels (modApprovals.DeleteApprovalRule)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
