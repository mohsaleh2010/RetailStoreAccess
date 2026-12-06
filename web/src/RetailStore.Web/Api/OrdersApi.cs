using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>Customer orders, purchase orders and the purchase suggestion (plan 8, batch 8D-1, docs/94) and the customer quotations
/// (batch 8D-2, docs/95): the same services as their web pages (modSalesOrders, modPurchaseOrders and modQuotations in Access).</summary>
public static class OrdersApi
{
    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) => r.Status switch
    {
        SaveStatus.Saved => ok(),
        SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
        _ => ApiResults.Refused(http, r.Message),
    };

    private static IResult NoteCreated(HttpContext http, StockResult r) =>
        Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/stock-notes/" + r.Id, new PostedDocument(r.Id, r.Number, 0, 0)));

    /// <summary>The body of POST /quotations/{id}/copy: the validity of the new draft.</summary>
    public sealed record QuotationCopyRequest(DateTime? ValidUntil);

    /// <summary>The body of POST /quotations/{id}/invoice: CASH or CREDIT.</summary>
    public sealed record QuotationInvoiceRequest(string PaymentType);

    public static void Map(RouteGroupBuilder secured)
    {
        MapQuotations(secured);
        var so = secured.MapGroup("/sales-orders").WithTags("Sales");

        so.MapGet("", async (HttpContext http, SalesOrderService service, string? status) =>
            Results.Ok(await service.OrdersAsync(status, ApiResults.English(http))))
        .Needs("SALES_ORDERS", "frmSalesOrder").WithName("ListSalesOrders")
        .WithSummary("The customer orders, newest first: a status (DRAFT, APPROVED, PREPARING, PARTIAL, DELIVERED, INVOICED, CANCELLED, CLOSED)")
        .Produces<List<SalesOrderRow>>();

        so.MapGet("/{id:int}", async (int id, HttpContext http, SalesOrderService service) =>
            await service.OrderAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("SALES_ORDERS", "frmSalesOrder").WithName("GetSalesOrder")
        .WithSummary("One customer order with its lines (ordered, delivered, invoiced, left) and its delivery notes")
        .Produces<SalesOrderView>().ProducesProblem(StatusCodes.Status404NotFound);

        so.MapPost("", async (SalesOrderRequest body, HttpContext http, SalesOrderService service) =>
        {
            var r = await service.CreateOrderAsync(UserInfo.Acting(http.User), body with { Lines = body.Lines ?? [] });
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/sales-orders/" + r.Id, new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("SALES_ORDERS", "frmSalesOrder", ScreenAction.Add).WithName("CreateSalesOrder")
        .WithSummary("A draft customer order with its lines (modSalesOrders.CreateSalesOrder)")
        .WithDescription("An active customer and warehouse; each line a stock product with a quantity over zero (smallest unit); a price " +
                         "of 0 takes OrderDefaultPrice (the customer's price list, else the rep's price or the selling price). Number SO-.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        so.MapPut("/{id:int}/lines", async (int id, List<SalesOrderLineInput> body, HttpContext http, SalesOrderService service) =>
            Done(http, await service.SaveLinesAsync(UserInfo.Acting(http.User), id, body ?? []), Results.NoContent))
        .Needs("SALES_ORDERS", "frmSalesOrder", ScreenAction.Edit).WithName("SaveSalesOrderLines")
        .WithSummary("Replaces the lines of a draft order (a line sent with its SalesOrderLineID is kept and changed)")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        so.MapPost("/{id:int}/approve", async (int id, bool? confirm, HttpContext http, SalesOrderService service) =>
            Done(http, await service.ApproveAsync(UserInfo.Acting(http.User), id, confirm == true), Results.NoContent))
        .Needs("SALES_ORDERS", "frmSalesOrder", ScreenAction.Edit).WithName("ApproveSalesOrder")
        .WithSummary("Approves a draft order and reserves its quantities (modSalesOrders.ApproveSalesOrder)")
        .WithDescription("The free stock of the warehouse (its stock less the other open orders) must cover the order; over it with " +
                         "ALLOW_NEGATIVE_STOCK answers 409 (code confirm): approve again with ?confirm=true.")
        .ProducesProblem(StatusCodes.Status409Conflict).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        so.MapPost("/{id:int}/prepare", async (int id, HttpContext http, SalesOrderService service) =>
            Done(http, await service.PrepareAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("SALES_ORDERS", "frmSalesOrder", ScreenAction.Edit).WithName("PrepareSalesOrder")
        .WithSummary("An approved order is being picked (PREPARING)")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        so.MapPost("/{id:int}/unapprove", async (int id, HttpContext http, SalesOrderService service) =>
            Done(http, await service.UnapproveAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("SALES_ORDERS", "frmSalesOrder", ScreenAction.Edit).WithName("UnapproveSalesOrder")
        .WithSummary("An approved order goes back to draft while no delivery note was made from it")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        so.MapPost("/{id:int}/cancel", async (int id, HttpContext http, SalesOrderService service) =>
            Done(http, await service.CancelAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("SALES_ORDERS", "frmSalesOrder", ScreenAction.Edit).WithName("CancelSalesOrder")
        .WithSummary("Cancels an order (CLOSED when part of it was delivered): what is left is no longer reserved")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        so.MapPost("/{id:int}/delivery-note", async (int id, HttpContext http, SalesOrderService service) =>
            NoteCreated(http, await service.CreateDeliveryNoteAsync(UserInfo.Acting(http.User), id)))
        .Needs("SALES_ORDERS", "frmSalesOrder", ScreenAction.Edit).WithName("CreateOrderDeliveryNote")
        .WithSummary("A draft delivery note with what is left of each line, at the order price (modSalesOrders.CreateOrderDeliveryNote)")
        .WithDescription("Needs STOCK_NOTES too. Lower the quantities of the note for a partial delivery, then post it (/stock-notes/{id}/post).")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        so.MapDelete("/{id:int}", async (int id, HttpContext http, SalesOrderService service) =>
            Done(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("SALES_ORDERS", "frmSalesOrder", ScreenAction.Delete).WithName("DeleteSalesOrder")
        .WithSummary("Deletes a draft order and its lines; its quotation is issued again")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var po = secured.MapGroup("/purchase-orders").WithTags("Purchases");

        po.MapGet("", async (HttpContext http, PurchaseOrderService service, string? status) =>
            Results.Ok(await service.OrdersAsync(status, ApiResults.English(http))))
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder").WithName("ListPurchaseOrders")
        .WithSummary("The purchase orders, newest first: a status (DRAFT, APPROVED, PARTIAL, RECEIVED, INVOICED, CANCELLED, CLOSED)")
        .Produces<List<PurchaseOrderRow>>();

        po.MapGet("/suggestion", async (HttpContext http, PurchaseOrderService service) =>
            Results.Ok(await service.SuggestionsAsync(ApiResults.English(http))))
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder").WithName("PurchaseSuggestion")
        .WithSummary("The purchase suggestion (PurchaseSuggestQuery): products at or below their reorder level with stock and on order")
        .Produces<List<PurchaseSuggestRow>>();

        po.MapPost("/suggestion", async (int warehouseId, HttpContext http, PurchaseOrderService service) =>
        {
            var r = await service.CreateSuggestedOrdersAsync(UserInfo.Acting(http.User), warehouseId);
            return r.Status == SaveStatus.Saved ? Results.Ok(r) : ApiResults.Refused(http, r.Message);
        })
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder", ScreenAction.Add).WithName("CreateSuggestedPurchaseOrders")
        .WithSummary("One draft purchase order per active supplier from the suggestion (modPurchaseOrders.CreateSuggestedOrders)")
        .WithDescription("?warehouseId = the warehouse that receives. A product already in a draft order is left out; a product without an " +
                         "active supplier is skipped (Skipped).")
        .Produces<SuggestResult>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        po.MapGet("/{id:int}", async (int id, HttpContext http, PurchaseOrderService service) =>
            await service.OrderAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder").WithName("GetPurchaseOrder")
        .WithSummary("One purchase order with its lines (ordered, received, invoiced, left) and its receipt notes")
        .Produces<PurchaseOrderView>().ProducesProblem(StatusCodes.Status404NotFound);

        po.MapPost("", async (PurchaseOrderRequest body, HttpContext http, PurchaseOrderService service) =>
        {
            var r = await service.CreateOrderAsync(UserInfo.Acting(http.User), body with { Lines = body.Lines ?? [] });
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/purchase-orders/" + r.Id, new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder", ScreenAction.Add).WithName("CreatePurchaseOrder")
        .WithSummary("A draft purchase order with its lines (modPurchaseOrders.CreatePurchaseOrder)")
        .WithDescription("An active supplier and the warehouse that receives; each line a stock product with a quantity over zero; a " +
                         "price of 0 takes the purchase price. Number PO-.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        po.MapPut("/{id:int}/lines", async (int id, List<PurchaseOrderLineInput> body, HttpContext http, PurchaseOrderService service) =>
            Done(http, await service.SaveLinesAsync(UserInfo.Acting(http.User), id, body ?? []), Results.NoContent))
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder", ScreenAction.Edit).WithName("SavePurchaseOrderLines")
        .WithSummary("Replaces the lines of a draft purchase order")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        po.MapPost("/{id:int}/approve", async (int id, HttpContext http, PurchaseOrderService service) =>
            Done(http, await service.ApproveAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder", ScreenAction.Edit).WithName("ApprovePurchaseOrder")
        .WithSummary("Approves a draft purchase order: what is left of it is on order")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        po.MapPost("/{id:int}/unapprove", async (int id, HttpContext http, PurchaseOrderService service) =>
            Done(http, await service.UnapproveAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder", ScreenAction.Edit).WithName("UnapprovePurchaseOrder")
        .WithSummary("An approved purchase order goes back to draft while no receipt note was made from it")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        po.MapPost("/{id:int}/cancel", async (int id, HttpContext http, PurchaseOrderService service) =>
            Done(http, await service.CancelAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder", ScreenAction.Edit).WithName("CancelPurchaseOrder")
        .WithSummary("Cancels a purchase order (CLOSED when part of it was received)")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        po.MapPost("/{id:int}/receipt-note", async (int id, HttpContext http, PurchaseOrderService service) =>
            NoteCreated(http, await service.CreateReceiptNoteAsync(UserInfo.Acting(http.User), id)))
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder", ScreenAction.Edit).WithName("CreateOrderReceiptNote")
        .WithSummary("A draft receipt note with what is left of each line, at the order price (modPurchaseOrders.CreateOrderReceiptNote)")
        .WithDescription("Needs STOCK_NOTES too. Lower the quantities of the note for a partial receipt, then post it (/stock-notes/{id}/post).")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        po.MapDelete("/{id:int}", async (int id, HttpContext http, PurchaseOrderService service) =>
            Done(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("PURCHASE_ORDERS", "frmPurchaseOrder", ScreenAction.Delete).WithName("DeletePurchaseOrder")
        .WithSummary("Deletes a draft purchase order and its lines")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }

    private static void MapQuotations(RouteGroupBuilder secured)
    {
        var qt = secured.MapGroup("/quotations").WithTags("Sales");

        qt.MapGet("", async (HttpContext http, QuotationService service, string? state) =>
            Results.Ok(await service.QuotationsAsync(state, ApiResults.English(http))))
        .Needs("QUOTATIONS", "frmQuotation").WithName("ListQuotations")
        .WithSummary("The customer quotations, newest first: a state (DRAFT, ISSUED, EXPIRED, ORDERED, INVOICED, REJECTED)")
        .WithDescription("EXPIRED is computed (an issued quotation past its validity date), never stored. Amount = the total with VAT " +
                         "of an issued quotation, the value of the lines of a draft.")
        .Produces<List<QuotationRow>>();

        qt.MapGet("/{id:int}", async (int id, HttpContext http, QuotationService service) =>
            await service.QuotationAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("QUOTATIONS", "frmQuotation").WithName("GetQuotation")
        .WithSummary("One quotation with its lines, its totals and the order or invoice it was turned into")
        .Produces<QuotationView>().ProducesProblem(StatusCodes.Status404NotFound);

        qt.MapPost("", async (QuotationRequest body, HttpContext http, QuotationService service) =>
        {
            var r = await service.CreateAsync(UserInfo.Acting(http.User), body with { Lines = body.Lines ?? [] });
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/quotations/" + r.Id, new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("QUOTATIONS", "frmQuotation", ScreenAction.Add).WithName("CreateQuotation")
        .WithSummary("A draft quotation with its lines (modQuotations.CreateQuotation)")
        .WithDescription("An active customer and a validity date not past; each line an active product with a quantity over zero " +
                         "(smallest unit); a price of 0 takes QuotationDefaultPrice. Number QT-.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        qt.MapPut("/{id:int}/lines", async (int id, List<QuotationLineInput> body, HttpContext http, QuotationService service) =>
            Done(http, await service.SaveLinesAsync(UserInfo.Acting(http.User), id, body ?? []), Results.NoContent))
        .Needs("QUOTATIONS", "frmQuotation", ScreenAction.Edit).WithName("SaveQuotationLines")
        .WithSummary("Replaces the lines of a draft quotation (a line sent with its QuotationLineID is kept and changed)")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        qt.MapPost("/{id:int}/issue", async (int id, HttpContext http, QuotationService service) =>
            Done(http, await service.IssueAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("QUOTATIONS", "frmQuotation", ScreenAction.Edit).WithName("IssueQuotation")
        .WithSummary("Issues a draft: its lines and totals priced by the invoice engine (modQuotations.IssueQuotation)")
        .WithDescription("A price other than the customer's price needs PRICE_OVERRIDE.")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        qt.MapPost("/{id:int}/unissue", async (int id, HttpContext http, QuotationService service) =>
            Done(http, await service.UnissueAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("QUOTATIONS", "frmQuotation", ScreenAction.Edit).WithName("UnissueQuotation")
        .WithSummary("An issued quotation not turned into anything goes back to draft")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        qt.MapPost("/{id:int}/reject", async (int id, HttpContext http, QuotationService service) =>
            Done(http, await service.RejectAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("QUOTATIONS", "frmQuotation", ScreenAction.Edit).WithName("RejectQuotation")
        .WithSummary("The customer rejected a draft or an issued quotation (REJECTED)")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        qt.MapPost("/{id:int}/copy", async (int id, QuotationCopyRequest body, HttpContext http, QuotationService service) =>
        {
            var r = await service.CopyAsync(UserInfo.Acting(http.User), id, body.ValidUntil);
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/quotations/" + r.Id, new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("QUOTATIONS", "frmQuotation", ScreenAction.Add).WithName("CopyQuotation")
        .WithSummary("A new draft with the customer, lines, prices, terms and notes of a quotation (modQuotations.CopyQuotation)")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        qt.MapPost("/{id:int}/order", async (int id, HttpContext http, QuotationService service) =>
        {
            var r = await service.ToOrderAsync(UserInfo.Acting(http.User), id);
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/sales-orders/" + r.Id, new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("QUOTATIONS", "frmQuotation", ScreenAction.Edit).WithName("QuotationToOrder")
        .WithSummary("A draft customer order in the user's warehouse with the lines of an issued quotation (modQuotations.QuotationToOrder)")
        .WithDescription("Needs SALES_ORDERS too. Approve the order on /sales-orders/{id}/approve (approving reserves the stock).")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        qt.MapPost("/{id:int}/invoice", async (int id, bool? confirm, QuotationInvoiceRequest body, HttpContext http, QuotationService service) =>
            SalesApi.Posted(http, await service.InvoiceAsync(UserInfo.Acting(http.User), id, body.PaymentType, confirm == true), "/sales/"))
        .Needs("QUOTATIONS", "frmQuotation", ScreenAction.Edit).WithName("InvoiceQuotation")
        .WithSummary("The sales invoice of an issued quotation at its prices (modQuotations.InvoiceQuotation)")
        .WithDescription("Needs SALES_POS too; PaymentType CASH or CREDIT, from the user's warehouse. The quotation becomes INVOICED inside " +
                         "the sale transaction. A question on the stock answers 409 (code confirm): invoice again with ?confirm=true.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status409Conflict)
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        qt.MapDelete("/{id:int}", async (int id, HttpContext http, QuotationService service) =>
            Done(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("QUOTATIONS", "frmQuotation", ScreenAction.Delete).WithName("DeleteQuotation")
        .WithSummary("Deletes a draft quotation and its lines")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
