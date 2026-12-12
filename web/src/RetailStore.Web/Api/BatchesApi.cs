using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The body of PUT /batches/products/{id}: the two settings of a product.</summary>
public sealed record BatchSettingsRequest(bool HasExpiry, int AlertDays);

/// <summary>The body of POST /batches/receive: a batch received in a warehouse (the purchase invoice is optional).</summary>
public sealed record BatchReceiveRequest(int ProductID, int WarehouseID, string BatchNo, DateTime? ExpiryDate, decimal Quantity,
                                         DateTime? ProductionDate = null, int? PurchaseInvoiceID = null);

/// <summary>The body of POST /batches/{id}/adjust, /transfer and /write-off.</summary>
public sealed record BatchMoveRequest(decimal Quantity, string? Reason = null, int? ToWarehouseID = null);

/// <summary>Batches and expiry dates (module 5 of docs/69, docs/121): the same service as the page /batches (modBatches in Access).</summary>
public static class BatchesApi
{
    private const string Form = BatchService.BatchesForm;

    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) => r.Status switch
    {
        SaveStatus.Saved => ok(),
        SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
        _ => ApiResults.Refused(http, r.Message),
    };

    public static void Map(RouteGroupBuilder secured)
    {
        var bat = secured.MapGroup("/batches").WithTags("Stock");

        bat.MapGet("/products", async (HttpContext http, BatchService service) =>
        {
            await service.SyncAsync();
            return Results.Ok(await service.ProductsAsync(ApiResults.English(http)));
        })
        .Needs("BATCHES", Form).WithName("BatchProducts")
        .WithSummary("The stock products with their batch settings (tracked, alert days) and the quantities of their batches: all, expired, near expiry")
        .Produces<List<BatchProductRow>>();

        bat.MapGet("/products/{id:int}", async (int id, HttpContext http, BatchService service) =>
        {
            await service.SyncAsync();
            return Results.Ok(await service.BatchesAsync(id, ApiResults.English(http)));
        })
        .Needs("BATCHES", Form).WithName("ProductBatches")
        .WithSummary("The batches of a product, those with a quantity first, the first expiry first, with their state (EMPTY, EXPIRED, NEAR, OK)")
        .Produces<List<BatchRow>>();

        bat.MapPut("/products/{id:int}", async (int id, BatchSettingsRequest body, HttpContext http, BatchService service) =>
            Done(http, await service.SaveSettingsAsync(UserInfo.Acting(http.User), id, body.HasExpiry, body.AlertDays), Results.NoContent))
        .Needs("BATCHES", Form, ScreenAction.Edit).WithName("SaveBatchSettings")
        .WithSummary("Track a product by batch and expiry or not, and the days before the expiry it is reported (modBatches.SaveBatchSettings)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        bat.MapGet("/near-expiry", async (int? warehouseId, HttpContext http, BatchService service) =>
        {
            await service.SyncAsync();
            return Results.Ok(await service.NearExpiryAsync(warehouseId, ApiResults.English(http)));
        })
        .Needs("BATCHES", Form).WithName("NearExpiryBatches")
        .WithSummary("The batches with a quantity that expired or expire within the alert days of their product, the first expiry first")
        .Produces<List<BatchRow>>();

        bat.MapGet("/{id:int}/moves", async (int id, BatchService service) => Results.Ok(await service.MovesAsync(id)))
        .Needs("BATCHES", Form).WithName("BatchMoves")
        .WithSummary("The moves of a batch, newest first: receipts, sales taken first expiry first, returns, write-offs, adjustments, transfers")
        .Produces<List<BatchMoveRow>>();

        bat.MapPost("/receive", async (BatchReceiveRequest body, HttpContext http, BatchService service) =>
        {
            var r = await service.ReceiveAsync(UserInfo.Acting(http.User), body.ProductID, body.WarehouseID, body.BatchNo, body.ExpiryDate,
                                               body.ProductionDate, body.Quantity, body.PurchaseInvoiceID);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("BATCHES", Form, ScreenAction.Add).WithName("ReceiveBatch")
        .WithSummary("Receive a batch of a product in a warehouse, or more of the same batch number with the same expiry (modBatches.ReceiveBatch)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        bat.MapPost("/{id:int}/adjust", async (int id, BatchMoveRequest body, HttpContext http, BatchService service) =>
            Done(http, await service.AdjustAsync(UserInfo.Acting(http.User), id, body.Quantity, body.Reason), Results.NoContent))
        .Needs("BATCHES", Form, ScreenAction.Edit).WithName("AdjustBatch")
        .WithSummary("Adjust the quantity of a batch up or down with a reason, never below zero (modBatches.AdjustBatch)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        bat.MapPost("/{id:int}/transfer", async (int id, BatchMoveRequest body, HttpContext http, BatchService service) =>
        {
            var r = await service.TransferAsync(UserInfo.Acting(http.User), id, body.ToWarehouseID, body.Quantity);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, "", 0, 0)));
        })
        .Needs("BATCHES", Form, ScreenAction.Edit).WithName("TransferBatch")
        .WithSummary("Move a quantity of a batch to the same batch number in another warehouse (modBatches.TransferBatch); Id = the batch there")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        bat.MapPost("/{id:int}/write-off", async (int id, BatchMoveRequest body, bool? confirm, HttpContext http, BatchService service) =>
        {
            var r = await service.WriteOffAsync(UserInfo.Acting(http.User), id, body.Quantity, body.Reason, confirm == true);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("BATCHES", Form, ScreenAction.Edit).WithName("WriteOffBatch")
        .WithSummary("Write a quantity of a batch off by a stock issue voucher to the waste party, posted at once (modBatches.WriteOffBatch); " +
                     "409 confirm over the free stock: send again with ?confirm=true")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        bat.MapPost("/write-off-expired", async (int warehouseId, bool? confirm, HttpContext http, BatchService service) =>
        {
            var r = await service.WriteOffExpiredAsync(UserInfo.Acting(http.User), warehouseId, confirm == true);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("BATCHES", Form, ScreenAction.Edit).WithName("WriteOffExpiredBatches")
        .WithSummary("Write off every expired batch of a warehouse that still has a quantity in one stock issue voucher to the waste party " +
                     "(modBatches.WriteOffExpired)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        bat.MapDelete("/{id:int}", async (int id, HttpContext http, BatchService service) =>
            Done(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("BATCHES", Form, ScreenAction.Delete).WithName("DeleteBatch")
        .WithSummary("Delete a batch typed by mistake that has no move but its receipts (modBatches.DeleteBatch)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
