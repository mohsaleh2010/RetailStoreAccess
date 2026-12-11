using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The month of a new payroll (any day of it).</summary>
public sealed record PayrollRunRequest(DateTime Month);

/// <summary>The payment of a posted payroll: the day, BANK or CASHBOX, and the bank or the box.</summary>
public sealed record PayrollPayRequest(DateTime? PaidDate, string? PaidFrom, int? BankID, int? CashBoxID);

/// <summary>The GOSI rates as fractions (0.0975 = 9.75 %), the maximum GOSI wage (0 = none) and the minimum insured wage (docs/116:
/// 0 = none, left out = kept).</summary>
public sealed record GosiRatesRequest(decimal? EmployeeRate, decimal? EmployerRate, decimal? NonSaudiRate, decimal? MaxWage,
                                      decimal? MinWage = null, decimal? TaxExemption = null);

/// <summary>The monthly payroll (plan 8, batch 8H-2, docs/105): the same service as the page /payroll (modPayroll in Access). The
/// salary data of each employee is the data screen /employee-pay.</summary>
public static class PayrollApi
{
    private const string Perm = "PAYROLL";

    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) =>
        r.Status == SaveStatus.Saved ? ok() : ApiResults.Refused(http, r.Message);

    public static void Map(RouteGroupBuilder secured)
    {
        var g = secured.MapGroup("/payroll-runs").WithTags("Payroll");

        g.MapGet("", async (PayrollService service) => Results.Ok(await service.RunsAsync()))
        .Needs(Perm, PayrollService.Form).WithName("ListPayrollRuns")
        .WithSummary("The monthly payroll runs, newest month first, with their stage (DRAFT, POSTED, PAID) and net")
        .Produces<List<PayrollRunRow>>();

        g.MapGet("/{id:int}", async (int id, HttpContext http, PayrollService service) =>
            await service.RunAsync(id) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs(Perm, PayrollService.Form).WithName("GetPayrollRun")
        .WithSummary("One payroll run with its lines (an employee each) and qryPayrollTotals")
        .Produces<PayrollRunView>().ProducesProblem(StatusCodes.Status404NotFound);

        g.MapPost("", async (PayrollRunRequest body, HttpContext http, PayrollService service) =>
        {
            var r = await service.CreateAsync(UserInfo.Acting(http.User), body.Month);
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/payroll-runs/" + r.Id, new CreatedId(r.Id, r.Number)));
        })
        .Needs(Perm, PayrollService.Form, ScreenAction.Add).WithName("CreatePayrollRun")
        .WithSummary("The draft payroll of a month (modPayroll.CreatePayroll): a line per active employee on payroll with the advance installment")
        .WithDescription("One run per month, a month that has started, outside a closed period. Number PAY-.")
        .Produces<CreatedId>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPut("/{id:int}/lines", async (int id, List<PayrollLineEdit> body, HttpContext http, PayrollService service) =>
            Done(http, await service.SaveLinesAsync(UserInfo.Acting(http.User), id, body), () => Results.NoContent()))
        .Needs(Perm, PayrollService.Form, ScreenAction.Edit).WithName("SavePayrollLines")
        .WithSummary("The overtime, additions, absence, advance and other deductions and notes of the lines of a draft, then GOSI and the net")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/rebuild", async (int id, HttpContext http, PayrollService service) =>
            Done(http, await service.RebuildAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, PayrollService.Form, ScreenAction.Edit).WithName("RebuildPayrollRun")
        .WithSummary("The lines of a draft again from the employees' data (modPayroll.RebuildPayroll); the changes are lost")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/post", async (int id, HttpContext http, PayrollService service) =>
            Done(http, await service.PostAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, PayrollService.Form, ScreenAction.Edit).WithName("PostPayrollRun")
        .WithSummary("Post a draft (modPayroll.PostPayroll): the checks of every line, then the payroll entry of the month end")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/unpost", async (int id, HttpContext http, PayrollService service) =>
            Done(http, await service.UnpostAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, PayrollService.Form, ScreenAction.Edit).WithName("UnpostPayrollRun")
        .WithSummary("A posted run back to a draft (modPayroll.UnpostPayroll): not paid, no posted run after it")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/{id:int}", async (int id, HttpContext http, PayrollService service) =>
            Done(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, PayrollService.Form, ScreenAction.Delete).WithName("DeletePayrollRun")
        .WithSummary("Delete a draft run with its lines (modPayroll.DeletePayroll)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/payment", async (int id, PayrollPayRequest body, HttpContext http, PayrollService service) =>
            Done(http, await service.PayAsync(UserInfo.Acting(http.User), id, body.PaidDate, body.PaidFrom, body.BankID, body.CashBoxID),
                 () => Results.NoContent()))
        .Needs(Perm, PayrollService.Form, ScreenAction.Edit).WithName("PayPayrollRun")
        .WithSummary("Record the payment of a posted run from a bank or a cash box (modPayroll.PayPayroll)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/{id:int}/payment", async (int id, HttpContext http, PayrollService service) =>
            Done(http, await service.UndoPayAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, PayrollService.Form, ScreenAction.Edit).WithName("UndoPayrollPayment")
        .WithSummary("Take back the payment of a run, unless reconciled in a bank reconciliation (modPayroll.UndoPayrollPayment)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapGet("/gosi-rates", async (PayrollService service) => Results.Ok(await service.RatesAsync()))
        .Needs(Perm, PayrollService.Form).WithName("GetGosiRates")
        .WithSummary("The social insurance rates of the coming payrolls (fractions), the minimum and maximum insured wage")
        .Produces<GosiRates>();

        g.MapPut("/gosi-rates", async (GosiRatesRequest body, HttpContext http, PayrollService service) =>
            Done(http, await service.SaveGosiRatesAsync(UserInfo.Acting(http.User), body.EmployeeRate, body.EmployerRate, body.NonSaudiRate,
                                                        body.MaxWage, body.MinWage, body.TaxExemption), () => Results.NoContent()))
        .Needs(Perm, PayrollService.Form, ScreenAction.Edit).WithName("SaveGosiRates")
        .WithSummary("Save the GOSI rates (modPayroll.SaveGosiRates); a posted run keeps its amounts")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
