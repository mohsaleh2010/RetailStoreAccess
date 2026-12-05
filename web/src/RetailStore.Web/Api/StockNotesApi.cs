using RetailStore.Data.Services;
using RetailStore.Domain.Printing;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>Delivery and receipt notes and the barcode labels (plan 8, batch 8C-2, docs/93): the same services as their web pages
/// (modStockNotes and modLabels in Access).</summary>
public static class StockNotesApi
{
    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) => r.Status switch
    {
        SaveStatus.Saved => ok(),
        SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
        _ => ApiResults.Refused(http, r.Message),
    };

    /// <summary>One label of the print list: its product, the code its barcode encodes, the bars ("1" = a bar module) and the
    /// copies.</summary>
    public sealed record LabelRow(int ProductID, string ProductCode, string ProductName, string Code, string Pattern, decimal Price, int Copies);

    public sealed record LabelRequest(int ProductID, int? Copies);

    public static void Map(RouteGroupBuilder secured)
    {
        var notes = secured.MapGroup("/stock-notes").WithTags("Stock");

        notes.MapGet("", async (HttpContext http, StockNoteService service, string? noteType, string? status) =>
            Results.Ok(await service.NotesAsync(noteType, status, ApiResults.English(http))))
        .Needs("STOCK_NOTES", "frmStockNote").WithName("ListStockNotes")
        .WithSummary("The delivery and receipt notes, newest first: a type (DELIVERY, RECEIPT) and a status (DRAFT, POSTED, INVOICED)")
        .Produces<List<StockNoteRow>>();

        notes.MapGet("/{id:int}", async (int id, HttpContext http, StockNoteService service) =>
            await service.NoteAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("STOCK_NOTES", "frmStockNote").WithName("GetStockNote")
        .WithSummary("One note with its lines, its order or purchase order and its invoice")
        .Produces<StockNoteView>().ProducesProblem(StatusCodes.Status404NotFound);

        notes.MapPost("", async (StockNoteRequest body, HttpContext http, StockNoteService service) =>
        {
            var r = await service.CreateNoteAsync(UserInfo.Acting(http.User), body with { Lines = body.Lines ?? [] });
            return Done(http, r, () => Results.Created(ApiEndpoints.Prefix + "/stock-notes/" + r.Id, new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("STOCK_NOTES", "frmStockNote").WithName("CreateStockNote")
        .WithSummary("A draft note with its lines (modStockNotes)")
        .WithDescription("NoteType DELIVERY (to a customer, PartyID = CustomerID) or RECEIPT (from a supplier, PartyID = SupplierID); " +
                         "an active warehouse and party; each line a stock product with a quantity over zero (smallest unit) and the " +
                         "price its invoice will take. Number DLV- / GRN-.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        notes.MapPut("/{id:int}/lines", async (int id, List<StockNoteLineInput> body, HttpContext http, StockNoteService service) =>
            Done(http, await service.SaveNoteLinesAsync(UserInfo.Acting(http.User), id, body ?? []), Results.NoContent))
        .Needs("STOCK_NOTES", "frmStockNote").WithName("SaveStockNoteLines")
        .WithSummary("Replaces the lines of a draft note (a line sent with its StockNoteLineID keeps its order line)")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        notes.MapPost("/{id:int}/post", async (int id, bool? confirm, HttpContext http, StockNoteService service) =>
            Done(http, await service.PostNoteAsync(UserInfo.Acting(http.User), id, confirm == true), Results.NoContent))
        .Needs("STOCK_NOTES", "frmStockNote").WithName("PostStockNote")
        .WithSummary("Posts a draft note (modStockNotes.PostStockNote)")
        .WithDescription("A delivery leaves the warehouse at the average cost (moves type 13, entry 1430 / stock), a receipt enters it " +
                         "at its purchase price and updates the average (type 14, entry stock / 2150); the order or purchase order of " +
                         "the note follows. A delivery over the free stock with ALLOW_NEGATIVE_STOCK answers 409 (code confirm): post it " +
                         "again with ?confirm=true.")
        .ProducesProblem(StatusCodes.Status409Conflict).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        notes.MapPost("/{id:int}/unpost", async (int id, bool? confirm, HttpContext http, StockNoteService service) =>
            Done(http, await service.UnpostNoteAsync(UserInfo.Acting(http.User), id, confirm == true), Results.NoContent))
        .Needs("STOCK_NOTES", "frmStockNote").WithName("UnpostStockNote")
        .WithSummary("A posted note goes back to draft, only before its invoice (modStockNotes.UnpostStockNote)")
        .ProducesProblem(StatusCodes.Status409Conflict).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        notes.MapPost("/{id:int}/invoice", async (int id, NoteInvoiceRequest body, HttpContext http, StockNoteService service) =>
        {
            var note = await service.NoteAsync(id, false);
            var r = await service.InvoiceNoteAsync(UserInfo.Acting(http.User), id, body);
            return SalesApi.Posted(http, r, note?.NoteType == "RECEIPT" ? "/purchases/" : "/sales/");
        })
        .Needs("STOCK_NOTES", "frmStockNote").WithName("InvoiceStockNote")
        .WithSummary("The invoice of a posted note at its prices (modStockNotes.InvoiceStockNote)")
        .WithDescription("A delivery note becomes a sales invoice, a receipt note a purchase invoice (SupplierInvoiceNo, ChargeVat); " +
                         "PaymentType CASH or CREDIT. The stock does not move again: each line keeps the cost of the note; the note " +
                         "becomes INVOICED inside the same transaction.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        notes.MapDelete("/{id:int}", async (int id, HttpContext http, StockNoteService service) =>
            Done(http, await service.DeleteNoteAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("STOCK_NOTES", "frmStockNote").WithName("DeleteStockNote")
        .WithSummary("Deletes a draft note and its lines")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var labels = secured.MapGroup("/barcode-labels").WithTags("Stock");

        labels.MapPost("", async (List<LabelRequest> body, HttpContext http, LabelService service) =>
        {
            var rows = new List<LabelRow>();
            foreach (var req in body ?? [])
            {
                var (item, msg) = await service.ItemAsync(req.ProductID, ApiResults.English(http));
                if (item is null)
                {
                    return ApiResults.Refused(http, msg);
                }
                rows.Add(new LabelRow(item.ProductID, item.ProductCode, item.ProductName, item.Code, Barcode.Pattern(item.Code), item.Price,
                                      Barcode.Copies(req.Copies ?? 1)));
            }
            string problem = await service.PrintAsync(UserInfo.Acting(http.User), rows.Sum(r => r.Copies));
            return problem.Length > 0 ? ApiResults.Refused(http, problem) : Results.Ok(rows);
        })
        .Needs("PRODUCTS", "frmBarcodeLabels").WithName("PrintBarcodeLabels")
        .WithSummary("The labels of a print list: the code and the bars of each product (modLabels), audit line PRINT_LABELS")
        .WithDescription("Each product once with its copies (1..500, empty = 1). Pattern is the barcode one character per module " +
                         "(1 = bar, no quiet zone): EAN-13 for 13 digits with a valid check digit, else Code 128; empty when the code " +
                         "cannot be encoded.")
        .Produces<List<LabelRow>>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
