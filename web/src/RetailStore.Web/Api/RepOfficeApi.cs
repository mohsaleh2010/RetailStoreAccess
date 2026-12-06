using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The reps from the office (plan 8, batch 8E-1, docs/96): the rep days (modVanSales) and the visits of every rep
/// (modRepRoutes), the same services as the pages /rep-day and /rep-visits. The work of a rep day that runs as the rep (the
/// sale, the return, the receipt and the closing of the custody box) is made by the rep app (/rep/sales, /rep/payments) or on
/// the web page; the API has no session to act in.</summary>
public static class RepOfficeApi
{
    /// <summary>A new rep day: the rep and the warehouse the van loads from (default the main one).</summary>
    public sealed record RepDayRequest(int? SalesRepID, int? StoreID);

    /// <summary>A visit outside the route of a rep.</summary>
    public sealed record OfficeVisitRequest(int SalesRepID, int CustomerID, DateTime? Date);

    /// <summary>The plan of a day of a rep from his route.</summary>
    public sealed record OfficePlanRequest(int SalesRepID, DateTime? Date);

    /// <summary>A new commission run: any day of its month.</summary>
    public sealed record CommissionRunRequest(DateTime Month);

    /// <summary>A cash voucher paying the commissions of a rep (category COMMISSION).</summary>
    public sealed record CommissionPayRequest(int? SalesRepID, int CashBoxID, decimal Amount, string? Description);

    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) =>
        r.Status == SaveStatus.Saved ? ok() : ApiResults.Refused(http, r.Message);

    public static void Map(RouteGroupBuilder secured)
    {
        var days = secured.MapGroup("/rep-days").WithTags("Sales reps");

        days.MapGet("", async (HttpContext http, RepDayService service, string? status) =>
            Results.Ok(await service.DaysAsync(ApiResults.English(http), status)))
        .Needs("REP_DAYS", "frmRepDay").WithName("ListRepDays")
        .WithSummary("The rep days, newest first: a status (OPEN, SETTLED)")
        .Produces<List<RepDayRow>>();

        days.MapGet("/{id:int}", async (int id, HttpContext http, RepDayService service) =>
            await service.DayViewAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("REP_DAYS", "frmRepDay").WithName("GetRepDay")
        .WithSummary("One rep day with its settlement: the goods (loaded, sold, returned, unloaded, count difference) and the cash")
        .Produces<RepDayView>().ProducesProblem(StatusCodes.Status404NotFound);

        days.MapPost("", async (RepDayRequest body, HttpContext http, RepDayService service) =>
        {
            var r = await service.OpenAsync(UserInfo.Acting(http.User), body.SalesRepID, body.StoreID ?? 1);
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/rep-days/" + r.Id, new CreatedId(r.Id, r.Number)));
        })
        .Needs("REP_DAYS", "frmRepDay").WithName("OpenRepDay")
        .WithSummary("Opens the day of a rep (modVanSales.OpenRepDay)")
        .WithDescription("The rep needs an active van warehouse (WarehouseType VAN) and an active custody box (BoxType CUSTODY); " +
                         "one open day per rep; the store the van loads from is another active warehouse. Number RD-.")
        .Produces<CreatedId>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        days.MapPost("/{id:int}/load", async (int id, HttpContext http, RepDayService service) =>
        {
            var r = await service.LoadAsync(UserInfo.Acting(http.User), id);
            return Done(http, r, () => Results.Ok(new CreatedId(r.Id, r.Number)));
        })
        .Needs("REP_DAYS", "frmRepDay").WithName("LoadRepDay")
        .WithSummary("A draft transfer store -> van (modVanSales.LoadRepDay); its lines go through PUT /stock-transfers/{id}/lines")
        .Produces<CreatedId>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        days.MapPost("/{id:int}/unload", async (int id, HttpContext http, RepDayService service) =>
        {
            var r = await service.UnloadAsync(UserInfo.Acting(http.User), id);
            return Done(http, r, () => Results.Ok(new CreatedId(r.Id, r.Number)));
        })
        .Needs("REP_DAYS", "frmRepDay").WithName("UnloadRepDay")
        .WithSummary("A draft transfer van -> store with everything left in the van (modVanSales.UnloadRepDay)")
        .Produces<CreatedId>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        days.MapPost("/{id:int}/count", async (int id, HttpContext http, RepDayService service) =>
        {
            var r = await service.CountAsync(UserInfo.Acting(http.User), id);
            return Done(http, r, () => Results.Ok(new CreatedId(r.Id, r.Number)));
        })
        .Needs("REP_DAYS", "frmRepDay").WithName("CountRepDay")
        .WithSummary("The open stock count of the van, else a new one (modVanSales.CountRepDay), completed under /stock-counts")
        .Produces<CreatedId>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        days.MapPost("/{id:int}/settle", async (int id, HttpContext http, RepDayService service) =>
        {
            var r = await service.SettleAsync(UserInfo.Acting(http.User), id);
            return Done(http, r, () => Results.Ok(new CreatedId(r.Id, ApiResults.Text(http, r.Message))));
        })
        .Needs("REP_DAYS", "frmRepDay").WithName("SettleRepDay")
        .WithSummary("Settles the day (modVanSales.SettleRepDay)")
        .WithDescription("Refused while a van transfer is a draft or in transit, while the van count is open, without a van count " +
                         "posted and a closing of the custody box since the day opened. The net goods shortage of the count is an " +
                         "advance on the rep when he has a program user (journal REP_SHORTAGE, docs/66).")
        .Produces<CreatedId>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        days.MapDelete("/{id:int}", async (int id, HttpContext http, RepDayService service) =>
            Done(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("REP_DAYS", "frmRepDay").WithName("DeleteRepDay")
        .WithSummary("Deletes an open day with nothing in it (modVanSales.DeleteRepDay), audited")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var visits = secured.MapGroup("/rep-visits").WithTags("Sales reps");

        visits.MapGet("", async (HttpContext http, RepService reps, int salesRepId, DateTime? date) =>
            Results.Ok(await reps.VisitsAsync(salesRepId, date ?? DateTime.Today, ApiResults.English(http))))
        .Needs("REP_ROUTES", "frmRepVisits").WithName("ListRepVisits")
        .WithSummary("The visits of a rep on a day (default today)")
        .Produces<List<RepVisit>>();

        visits.MapPost("/plan", async (OfficePlanRequest body, HttpContext http, RepService reps) =>
        {
            var (problem, added) = await reps.CreateVisitPlanAsync(UserInfo.Acting(http.User), body.SalesRepID, body.Date ?? DateTime.Today);
            return ApiResults.OfMessage(http, problem, () => Results.Ok(new CreatedId(added, "")));
        })
        .Needs("REP_ROUTES", "frmRepVisits").WithName("PlanVisits")
        .WithSummary("The plan of a day of a rep from the route of its weekday (modRepRoutes.CreateVisitPlan); Id = visits added")
        .Produces<CreatedId>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        visits.MapPost("", async (OfficeVisitRequest body, HttpContext http, RepService reps) =>
        {
            var (problem, id) = await reps.AddVisitAsync(UserInfo.Acting(http.User), body.SalesRepID, body.CustomerID, body.Date ?? DateTime.Today);
            return ApiResults.OfMessage(http, problem, () => Results.Created(ApiEndpoints.Prefix + "/rep-visits/" + id, new CreatedId(id, "")));
        })
        .Needs("REP_ROUTES", "frmRepVisits").WithName("AddVisit")
        .WithSummary("A visit of a rep outside his route (modRepRoutes.AddRepVisit)")
        .Produces<CreatedId>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        visits.MapPut("/{id:int}", async (int id, VisitResultRequest body, HttpContext http, RepService reps) =>
            ApiResults.OfMessage(http, await reps.RecordVisitAsync(UserInfo.Acting(http.User), id, body.Result, body.Notes),
                                 () => Results.Ok(new CreatedId(id, ""))))
        .Needs("REP_ROUTES", "frmRepVisits").WithName("RecordVisit")
        .WithSummary("The result of a visit (modRepRoutes.RecordRepVisit): empty = the suggested one, audited")
        .Produces<CreatedId>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        visits.MapDelete("/{id:int}", async (int id, HttpContext http, RepService reps) =>
            ApiResults.OfMessage(http, await reps.DeleteVisitAsync(UserInfo.Acting(http.User), id), () => Results.Ok(new CreatedId(id, ""))))
        .Needs("REP_ROUTES", "frmRepVisits").WithName("DeleteVisit")
        .WithSummary("Deletes a visit not recorded yet (modRepRoutes.DeleteRepVisit), audited")
        .Produces<CreatedId>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        // ------------------------------------------------------------------ commissions (batch 8E-2, docs/97)
        var runs = secured.MapGroup("/commission-runs").WithTags("Sales reps");

        runs.MapGet("", async (CommissionService service) => Results.Ok(await service.RunsAsync()))
        .Needs("SALES_REPS", "frmCommissions").WithName("ListCommissionRuns")
        .WithSummary("The monthly commission runs, newest month first")
        .Produces<List<CommissionRunRow>>();

        runs.MapGet("/{id:int}", async (int id, HttpContext http, CommissionService service) =>
            await service.RunAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("SALES_REPS", "frmCommissions").WithName("GetCommissionRun")
        .WithSummary("One commission run with its lines (a rep each) and their sums")
        .Produces<CommissionRunView>().ProducesProblem(StatusCodes.Status404NotFound);

        runs.MapPost("", async (CommissionRunRequest body, HttpContext http, CommissionService service) =>
        {
            var r = await service.CreateAsync(UserInfo.Acting(http.User), body.Month);
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/commission-runs/" + r.Id, new CreatedId(r.Id, r.Number)));
        })
        .Needs("SALES_REPS", "frmCommissions", ScreenAction.Add).WithName("CreateCommissionRun")
        .WithSummary("The draft run of a month (modSalesReps.CreateCommissionRun): a line per rep with sales or collections")
        .WithDescription("One run per month, a month that has started, outside a closed period. Number COM-.")
        .Produces<CreatedId>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        runs.MapPut("/{id:int}/lines", async (int id, List<CommissionLineEdit> body, HttpContext http, CommissionService service) =>
        {
            var r = await service.SaveLinesAsync(UserInfo.Acting(http.User), id, body);
            return Done(http, r, () => Results.NoContent());
        })
        .Needs("SALES_REPS", "frmCommissions", ScreenAction.Edit).WithName("SaveCommissionLines")
        .WithSummary("The rate (0.02 = 2 %), adjustment and notes of the lines of a draft, then every commission again")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        runs.MapPost("/{id:int}/rebuild", async (int id, HttpContext http, CommissionService service) =>
        {
            var r = await service.RebuildAsync(UserInfo.Acting(http.User), id);
            return Done(http, r, () => Results.NoContent());
        })
        .Needs("SALES_REPS", "frmCommissions", ScreenAction.Edit).WithName("RebuildCommissionRun")
        .WithSummary("The lines of a draft again from the month (modSalesReps.RebuildCommissionRun); the adjustments are lost")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        runs.MapPost("/{id:int}/post", async (int id, HttpContext http, CommissionService service) =>
        {
            var r = await service.PostAsync(UserInfo.Acting(http.User), id);
            return Done(http, r, () => Results.NoContent());
        })
        .Needs("SALES_REPS", "frmCommissions", ScreenAction.Edit).WithName("PostCommissionRun")
        .WithSummary("Posts a draft run (modSalesReps.PostCommissionRun): its journal entry 5530 / 2330 by SyncJournal")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        runs.MapPost("/{id:int}/unpost", async (int id, HttpContext http, CommissionService service) =>
        {
            var r = await service.UnpostAsync(UserInfo.Acting(http.User), id);
            return Done(http, r, () => Results.NoContent());
        })
        .Needs("SALES_REPS", "frmCommissions", ScreenAction.Edit).WithName("UnpostCommissionRun")
        .WithSummary("A posted run back to a draft (modSalesReps.UnpostCommissionRun), unless a rep was paid from it")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        runs.MapDelete("/{id:int}", async (int id, HttpContext http, CommissionService service) =>
        {
            var r = await service.DeleteAsync(UserInfo.Acting(http.User), id);
            return Done(http, r, () => Results.NoContent());
        })
        .Needs("SALES_REPS", "frmCommissions", ScreenAction.Delete).WithName("DeleteCommissionRun")
        .WithSummary("Deletes a draft run with its lines (modSalesReps.DeleteCommissionRun), audited")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        runs.MapGet("/payables", async (HttpContext http, CommissionService service) =>
            Results.Ok(await service.PayablesAsync(ApiResults.English(http))))
        .Needs("SALES_REPS", "frmCommissions").WithName("ListCommissionPayables")
        .WithSummary("The commissions of every rep: posted, paid and payable (RepCommissionBalanceQuery)")
        .Produces<List<RepPayableRow>>();

        runs.MapPost("/payments", async (CommissionPayRequest body, HttpContext http, CommissionService service, TreasuryService treasury) =>
        {
            string party = body.SalesRepID is { } rep
                ? (await service.PayablesAsync(ApiResults.English(http))).FirstOrDefault(p => p.SalesRepID == rep)?.RepName ?? ""
                : "";
            var r = await treasury.PostCommissionVoucherAsync(UserInfo.Acting(http.User), body.SalesRepID, body.CashBoxID, body.Amount,
                                                              party, body.Description);
            return r.Status == SaveStatus.Saved
                ? Results.Created(ApiEndpoints.Prefix + "/cash-vouchers/" + r.Id, new CreatedId(r.Id, r.Number))
                : ApiResults.Refused(http, r.Message);
        })
        .Needs("CASH_BOX", "frmCashVoucher", ScreenAction.Add).WithName("PayCommission")
        .WithSummary("A cash voucher paying the commissions of a rep (SaveCashVoucher, category COMMISSION)")
        .WithDescription("A payment voucher, the rep, no more than his posted commissions not paid; then the box, its custodians " +
                         "and its balance as every cash voucher. The journal entry (2330 / the box) is made by SyncJournal.")
        .Produces<CreatedId>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
