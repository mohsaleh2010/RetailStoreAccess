using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>Stock issue and receipt vouchers and the stock count (plan 8, batch 8C-1, docs/92): the same service as their web
/// pages (modStockDocs, and the count of modPurchases in Access).</summary>
public static class StockDocsApi
{
    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) => r.Status switch
    {
        SaveStatus.Saved => ok(),
        SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
        _ => ApiResults.Refused(http, r.Message),
    };

    /// <summary>The adjusted lines and the net value of a posted count.</summary>
    public sealed record PostedCount(int Id, string Number, int AdjustedLines, decimal NetValue);

    public static void Map(RouteGroupBuilder secured)
    {
        var docs = secured.MapGroup("/stock-documents").WithTags("Stock");

        docs.MapGet("", async (HttpContext http, StockDocService service, string? docType, string? status) =>
            Results.Ok(await service.DocumentsAsync(docType, status, ApiResults.English(http))))
        .Needs("STOCK_DOCS", "frmStockDocument").WithName("ListStockDocuments")
        .WithSummary("The stock issue and receipt vouchers, newest first: a type (ISSUE, RECEIPT) and a status (DRAFT, POSTED)")
        .Produces<List<StockDocRow>>();

        docs.MapGet("/{id:int}", async (int id, HttpContext http, StockDocService service) =>
            await service.DocumentAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("STOCK_DOCS", "frmStockDocument").WithName("GetStockDocument")
        .WithSummary("One voucher with its lines, their value and the free stock of its warehouse")
        .Produces<StockDocView>().ProducesProblem(StatusCodes.Status404NotFound);

        docs.MapPost("", async (StockDocRequest body, HttpContext http, StockDocService service) =>
        {
            var r = await service.CreateDocumentAsync(UserInfo.Acting(http.User), body with { Lines = body.Lines ?? [] });
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/stock-documents/" + r.Id, new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("STOCK_DOCS", "frmStockDocument").WithName("CreateStockDocument")
        .WithSummary("A draft voucher with its lines (modStockDocs.CreateStockDocument)")
        .WithDescription("DocType ISSUE (out of the warehouse to the party) or RECEIPT (from the party); an active warehouse and " +
                         "stock party; each line a stock product with a quantity over zero (smallest unit). An issue line takes the " +
                         "average cost; a receipt line its UnitCost, 0 = the average cost, else the purchase price. Number SIS- / SRC-.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        docs.MapPut("/{id:int}/lines", async (int id, List<StockDocLineInput> body, HttpContext http, StockDocService service) =>
            Done(http, await service.SaveDocumentLinesAsync(UserInfo.Acting(http.User), id, body ?? []), Results.NoContent))
        .Needs("STOCK_DOCS", "frmStockDocument").WithName("SaveStockDocumentLines")
        .WithSummary("Replaces the lines of a draft voucher")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        docs.MapPost("/{id:int}/post", async (int id, bool? confirm, HttpContext http, StockDocService service) =>
            Done(http, await service.PostDocumentAsync(UserInfo.Acting(http.User), id, confirm == true), Results.NoContent))
        .Needs("STOCK_DOCS", "frmStockDocument").WithName("PostStockDocument")
        .WithSummary("Posts a draft voucher (modStockDocs.PostStockDocument)")
        .WithDescription("An issue leaves the warehouse at the average cost (moves type 11), a receipt enters it at its cost and " +
                         "updates the average (type 12); the journal (party account / stock) is rebuilt by SyncJournal. A closed " +
                         "period is refused. An issue over the free stock with ALLOW_NEGATIVE_STOCK answers 409 (code confirm): post " +
                         "it again with ?confirm=true.")
        .ProducesProblem(StatusCodes.Status409Conflict).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        docs.MapPost("/{id:int}/unpost", async (int id, bool? confirm, HttpContext http, StockDocService service) =>
            Done(http, await service.UnpostDocumentAsync(UserInfo.Acting(http.User), id, confirm == true), Results.NoContent))
        .Needs("STOCK_DOCS", "frmStockDocument").WithName("UnpostStockDocument")
        .WithSummary("A posted voucher goes back to draft (modStockDocs.UnpostStockDocument)")
        .WithDescription("Its moves are deleted; a receipt takes back the average cost it brought, and needs the stock it put in " +
                         "(409 confirm as for posting).")
        .ProducesProblem(StatusCodes.Status409Conflict).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        docs.MapDelete("/{id:int}", async (int id, HttpContext http, StockDocService service) =>
            Done(http, await service.DeleteDocumentAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("STOCK_DOCS", "frmStockDocument").WithName("DeleteStockDocument")
        .WithSummary("Deletes a draft voucher and its lines (modStockDocs.DeleteStockDocument)")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var counts = secured.MapGroup("/stock-counts").WithTags("Stock");

        counts.MapGet("", async (HttpContext http, StockDocService service, string? status) =>
            Results.Ok(await service.CountsAsync(status, ApiResults.English(http))))
        .Needs("STOCK_COUNT", "frmStockCount").WithName("ListStockCounts")
        .WithSummary("The stock counts, newest first: a status (OPEN, POSTED, CANCELLED)")
        .Produces<List<StockCountRow>>();

        counts.MapGet("/{id:int}", async (int id, HttpContext http, StockDocService service, bool? differencesOnly) =>
            await service.CountAsync(id, ApiResults.English(http), differencesOnly == true) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("STOCK_COUNT", "frmStockCount").WithName("GetStockCount")
        .WithSummary("One count with its lines (recorded, counted, difference and its value) and its summary")
        .Produces<StockCountView>().ProducesProblem(StatusCodes.Status404NotFound);

        counts.MapPost("", async (NewCount body, HttpContext http, StockDocService service) =>
        {
            var r = await service.CreateCountAsync(UserInfo.Acting(http.User), body.CategoryID, body.Notes, body.WarehouseID ?? 0);
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/stock-counts/" + r.Id, new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("STOCK_COUNT", "frmStockCount").WithName("CreateStockCount")
        .WithSummary("Opens a count of a warehouse (modPurchases.CreateStockCount)")
        .WithDescription("WarehouseID empty = the user's; CategoryID empty = every active stock product. One open count per warehouse; " +
                         "its lines start from the stock of that warehouse. Number CNT-.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        counts.MapPut("/{id:int}/lines", async (int id, List<StockCountEdit> body, HttpContext http, StockDocService service) =>
            Done(http, await service.SetCountedAsync(UserInfo.Acting(http.User), id, body ?? []), Results.NoContent))
        .Needs("STOCK_COUNT", "frmStockCount").WithName("SetStockCountLines")
        .WithSummary("The counted quantity of lines of an open count (null = not counted)")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        counts.MapPost("/{id:int}/scan", async (int id, ScanBody body, HttpContext http, StockDocService service) =>
            Done(http, await service.ScanCountAsync(UserInfo.Acting(http.User), id, body.Code ?? ""), Results.NoContent))
        .Needs("STOCK_COUNT", "frmStockCount").WithName("ScanStockCount")
        .WithSummary("A scan adds 1 (or n with \"n*code\") to the counted quantity of the product of that barcode or code")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        counts.MapPost("/{id:int}/refresh", async (int id, HttpContext http, StockDocService service) =>
            Done(http, await service.RefreshCountAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("STOCK_COUNT", "frmStockCount").WithName("RefreshStockCount")
        .WithSummary("The recorded quantities and costs again from the stock of the warehouse now, and the differences")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        counts.MapPost("/{id:int}/post", async (int id, bool? uncountedAsZero, HttpContext http, StockDocService service) =>
        {
            var r = await service.PostCountAsync(UserInfo.Acting(http.User), id, uncountedAsZero == true);
            return Done(http, r, () =>
            {
                string[] parts = r.Message.Split('|');
                return Results.Ok(new PostedCount(r.Id, r.Number, int.Parse(parts[0]),
                                                  decimal.Parse(parts[1], System.Globalization.CultureInfo.InvariantCulture)));
            });
        })
        .Needs("STOCK_COUNT", "frmStockCount").WithName("PostStockCount")
        .WithSummary("Posts an open count (modPurchases.PostStockCount)")
        .WithDescription("The differences against the stock of the warehouse at posting time become adjustment moves at the average " +
                         "cost; uncounted lines stay unless uncountedAsZero=true. Cannot be undone.")
        .Produces<PostedCount>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        counts.MapPost("/{id:int}/cancel", async (int id, HttpContext http, StockDocService service) =>
            Done(http, await service.CancelCountAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("STOCK_COUNT", "frmStockCount").WithName("CancelStockCount")
        .WithSummary("Cancels an open count; no stock changes (modPurchases.CancelStockCount)")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }

    public sealed record NewCount(int? WarehouseID, int? CategoryID, string? Notes);

    public sealed record ScanBody(string? Code);
}
