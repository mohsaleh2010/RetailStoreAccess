using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>A new fiscal period after the last one.</summary>
public sealed record FiscalPeriodRequest(string PeriodName, DateTime? StartDate, DateTime? EndDate, string? Notes);

/// <summary>A closing or a reopening of the period: Through = the last closed day (empty on a reopening = open everything).</summary>
public sealed record PeriodClosingRequest(DateTime? Through, string? Notes);

/// <summary>A closing or a reopening of a fiscal year: the reason.</summary>
public sealed record FiscalYearRequest(string? Notes);

/// <summary>The state of frmPeriodClosing: the last closed day and every fiscal year, the latest first.</summary>
public sealed record PeriodClosingState(DateTime? ClosedThrough, int Pick, List<FiscalYearRow> Years);

/// <summary>The fiscal periods, the closed period and the year closing (plan 8, batch 8G-1, docs/100): the same service as the pages
/// /fiscal-periods and /period-closing (modFiscal and modClosing in Access).</summary>
public static class FiscalApi
{
    public static void Map(RouteGroupBuilder secured)
    {
        var periods = secured.MapGroup("/fiscal-periods").WithTags("Fiscal periods");

        periods.MapGet("", async (FiscalService service) => Results.Ok(await service.PeriodsAsync()))
        .Needs("PERIOD_CLOSE", "frmFiscalPeriods").WithName("ListFiscalPeriods")
        .WithSummary("The fiscal periods in order, each with its state (closed when its year closing exists)")
        .Produces<List<FiscalPeriodRow>>();

        periods.MapGet("/next", async (FiscalService service) => Results.Ok(await service.NextPeriodAsync()))
        .Needs("PERIOD_CLOSE", "frmFiscalPeriods").WithName("NextFiscalPeriod")
        .WithSummary("The period proposed after the last one: the day after its end, a year long (FiscalPeriodsRefresh)")
        .Produces<NextFiscalPeriod>();

        periods.MapPost("", async (FiscalPeriodRequest body, HttpContext http, FiscalService service) =>
            ApiResults.OfMessage(http, await service.AddPeriodAsync(UserInfo.Acting(http.User), body.PeriodName, body.StartDate, body.EndDate, body.Notes),
                                 () => Results.NoContent()))
        .Needs("PERIOD_CLOSE", "frmFiscalPeriods", ScreenAction.Add).WithName("AddFiscalPeriod")
        .WithSummary("Add a period after the last one (modFiscal.AddFiscalPeriod)")
        .WithDescription("No overlap and no gap: it starts the day after the last period, lasts at most 24 months and does not end in the " +
                         "calendar year of the last one. The first period starts on 1 January or before the first entry.")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        periods.MapDelete("/last", async (HttpContext http, FiscalService service) =>
            ApiResults.OfMessage(http, await service.DeleteLastPeriodAsync(UserInfo.Acting(http.User)), () => Results.NoContent()))
        .Needs("PERIOD_CLOSE", "frmFiscalPeriods", ScreenAction.Delete).WithName("DeleteLastFiscalPeriod")
        .WithSummary("Delete the last period while it is not closed (modFiscal.DeleteLastFiscalPeriod)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var closing = secured.MapGroup("/period-closing").WithTags("Fiscal periods");

        closing.MapGet("", async (FiscalService service) =>
        {
            var (years, pick) = await service.YearsAsync();
            return Results.Ok(new PeriodClosingState(await service.ClosedThroughAsync(), pick, years));
        })
        .Needs("PERIOD_CLOSE", "frmPeriodClosing").WithName("PeriodClosingState")
        .WithSummary("The last closed day and every fiscal year with its days, its state and its net profit (PeriodClosingRefresh)")
        .Produces<PeriodClosingState>();

        closing.MapGet("/history", async (FiscalService service) => Results.Ok(await service.HistoryAsync()))
        .Needs("PERIOD_CLOSE", "frmPeriodClosing").WithName("PeriodClosingHistory")
        .WithSummary("The closings and reopenings, the latest first (PeriodClosings)")
        .Produces<List<ClosingHistoryRow>>();

        closing.MapPost("/close", async (PeriodClosingRequest body, HttpContext http, FiscalService service) =>
            body.Through is not { } through
                ? ApiResults.Refused(http, WorkPages.PickClosingDay)
                : ApiResults.OfMessage(http, await service.ClosePeriodAsync(UserInfo.Acting(http.User), through, body.Notes), () => Results.NoContent()))
        .Needs("PERIOD_CLOSE", "frmPeriodClosing").WithName("ClosePeriod")
        .WithSummary("Close every document until a day before today (modClosing.ClosePeriod)")
        .WithDescription("Nothing dated until that day may be added, changed or deleted afterwards. The journal is synced first.")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        closing.MapPost("/reopen", async (PeriodClosingRequest body, HttpContext http, FiscalService service) =>
            ApiResults.OfMessage(http, await service.ReopenPeriodAsync(UserInfo.Acting(http.User), body.Through, body.Notes), () => Results.NoContent()))
        .Needs("PERIOD_CLOSE", "frmPeriodClosing").WithName("ReopenPeriod")
        .WithSummary("Move the last closed day back, or open everything with an empty day (modClosing.ReopenPeriod); a reason is required")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        closing.MapPost("/years/{key:int}/close", async (int key, FiscalYearRequest body, HttpContext http, FiscalService service) =>
            ApiResults.OfMessage(http, await service.CloseYearAsync(UserInfo.Acting(http.User), key, body.Notes), () => Results.NoContent()))
        .Needs("PERIOD_CLOSE", "frmPeriodClosing").WithName("CloseFiscalYear")
        .WithSummary("Close a fiscal year after it ends, in order: revenue and expenses to retained earnings 3300 (modClosing.CloseFiscalYear)")
        .WithDescription("The key is the year the fiscal period ends in (a calendar year before the first period). The year is closed " +
                         "through its last day and the closing entry (YEAR_CLOSE) is made by the journal sync.")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        closing.MapPost("/years/{key:int}/reopen", async (int key, FiscalYearRequest body, HttpContext http, FiscalService service) =>
            ApiResults.OfMessage(http, await service.ReopenYearAsync(UserInfo.Acting(http.User), key, body.Notes), () => Results.NoContent()))
        .Needs("PERIOD_CLOSE", "frmPeriodClosing").WithName("ReopenFiscalYear")
        .WithSummary("Reopen the last closed year with a reason: its closing entry is removed and its period opened (modClosing.ReopenFiscalYear)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
