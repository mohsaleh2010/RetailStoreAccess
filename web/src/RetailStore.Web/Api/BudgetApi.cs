using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>A new budget: its year and name (empty = «موازنة» and the year).</summary>
public sealed record BudgetRequest(int BudgetYear, string? BudgetName);

/// <summary>The budget created and the lines of every account added.</summary>
public sealed record BudgetCreated(int BudgetID, int Added);

/// <summary>A line: the account, the cost centre (empty = all centres) and the twelve months.</summary>
public sealed record BudgetLineRequest(int? AccountCode, int? CostCenterID, List<decimal> Months);

/// <summary>An annual amount spread over the twelve months.</summary>
public sealed record BudgetSpreadRequest(decimal Annual);

/// <summary>The months from the actual of a year, with a percentage (0.05 = 5 %).</summary>
public sealed record BudgetFillRequest(int FromYear, double Percent);

/// <summary>The budget (plan 8, batch 8G-4, docs/103): the same service as the page /budget (modBudget in Access).</summary>
public static class BudgetApi
{
    private const string Perm = "BUDGET";
    private const string Form = BudgetService.Form;

    public static void Map(RouteGroupBuilder secured)
    {
        var g = secured.MapGroup("/budgets").WithTags("Budget");

        g.MapGet("", async (BudgetService service) => Results.Ok(await service.BudgetsAsync()))
        .Needs(Perm, Form).WithName("ListBudgets")
        .WithSummary("The budgets, the latest year first")
        .Produces<List<BudgetRow>>();

        g.MapGet("/{id:int}", async (int id, HttpContext http, BudgetService service) =>
            await service.ShowAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs(Perm, Form).WithName("GetBudget")
        .WithSummary("A budget with its lines and the revenue, expenses and net profit expected (BudgetShow)")
        .Produces<BudgetView>().ProducesProblem(StatusCodes.Status404NotFound);

        g.MapPost("", async (BudgetRequest body, HttpContext http, BudgetService service) =>
        {
            var (msg, id) = await service.CreateAsync(UserInfo.Acting(http.User), body.BudgetYear, body.BudgetName);
            if (msg.Length > 0)
            {
                return ApiResults.Refused(http, msg);
            }
            var (_, added) = await service.AddAllAccountsAsync(UserInfo.Acting(http.User), id);
            return Results.Ok(new BudgetCreated(id, added));
        })
        .Needs(Perm, Form, ScreenAction.Add).WithName("CreateBudget")
        .WithSummary("Create the budget of a year with a line for every revenue and expense account (BudgetCreate)")
        .Produces<BudgetCreated>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/{id:int}", async (int id, HttpContext http, BudgetService service) =>
            ApiResults.OfMessage(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Delete).WithName("DeleteBudget")
        .WithSummary("Delete a budget with its lines (modBudget.DeleteBudget)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/accounts", async (int id, HttpContext http, BudgetService service) =>
        {
            var (msg, added) = await service.AddAllAccountsAsync(UserInfo.Acting(http.User), id);
            return ApiResults.OfMessage(http, msg, () => Results.Ok(added));
        })
        .Needs(Perm, Form, ScreenAction.Add).WithName("AddAllBudgetAccounts")
        .WithSummary("A line for every active revenue / expense account not in the budget yet (AddAllAccounts); returns the count")
        .Produces<int>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/fill", async (int id, BudgetFillRequest body, HttpContext http, BudgetService service) =>
            ApiResults.OfMessage(http, await service.FillFromActualAsync(UserInfo.Acting(http.User), id, body.FromYear, body.Percent),
                                 () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Edit).WithName("FillBudgetFromActual")
        .WithSummary("Every month of every line from the actual of the same month of a year plus a percentage (FillFromActual)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/lines", async (int id, BudgetLineRequest body, HttpContext http, BudgetService service) =>
            ApiResults.OfMessage(http, await service.SaveLineAsync(UserInfo.Acting(http.User), id, 0, body.AccountCode, body.CostCenterID,
                                                                  body.Months ?? []), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Add).WithName("AddBudgetLine")
        .WithSummary("Add a line: a revenue or expense account, once per cost centre (BudgetLineCheck)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPut("/{id:int}/lines/{lineId:int}", async (int id, int lineId, BudgetLineRequest body, HttpContext http, BudgetService service) =>
            ApiResults.OfMessage(http, await service.SaveLineAsync(UserInfo.Acting(http.User), id, lineId, body.AccountCode, body.CostCenterID,
                                                                  body.Months ?? []), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Edit).WithName("EditBudgetLine")
        .WithSummary("Change a line (BudgetLineCheck)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/lines/{lineId:int}", async (int lineId, HttpContext http, BudgetService service) =>
            ApiResults.OfMessage(http, await service.DeleteLineAsync(UserInfo.Acting(http.User), lineId), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Delete).WithName("DeleteBudgetLine")
        .WithSummary("Delete a line of a budget")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/lines/{lineId:int}/spread", async (int lineId, BudgetSpreadRequest body, HttpContext http, BudgetService service) =>
            ApiResults.OfMessage(http, await service.SpreadAnnualAsync(UserInfo.Acting(http.User), lineId, body.Annual), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Edit).WithName("SpreadBudgetLine")
        .WithSummary("An annual amount in twelve equal months, the rounding in December (SpreadAnnual)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapGet("/compare", async (DateTime? from, DateTime? to, HttpContext http, BudgetService service) =>
        {
            string problem = BudgetService.PeriodProblem(from, to);
            return problem.Length > 0 ? ApiResults.Refused(http, problem)
                                      : Results.Ok(await service.CompareAsync(UserInfo.Acting(http.User), from, to, ApiResults.English(http)));
        })
        .Needs(Perm, Form).WithName("CompareBudget")
        .WithSummary("The budget against the actual of a period within one year: each line, its variance, and the net profit (BudgetCompare)")
        .Produces<BudgetComparison>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
