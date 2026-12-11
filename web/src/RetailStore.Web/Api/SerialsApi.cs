using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The body of PUT /serials/products/{id}: the two settings of a product.</summary>
public sealed record SerialSettingsRequest(bool HasSerial, int WarrantyMonths);

/// <summary>The body of POST /serials/receive and /serials/sell: the serials one per line, the purchase or sales invoice.</summary>
public sealed record SerialsRequest(int ProductID, string Serials, int? PurchaseInvoiceID = null, int? SalesInvoiceID = null);

/// <summary>The body of POST /serials/{id}/return and /serials/{id}/repairs, and of /serials/repairs/{id}/finish.</summary>
public sealed record SerialNoteRequest(string? Text, decimal Cost = 0);

/// <summary>Serial numbers, warranty and repairs (module 10 of docs/69, docs/119): the same service as the page /serials
/// (modSerials in Access).</summary>
public static class SerialsApi
{
    private const string Form = SerialService.SerialsForm;

    public static void Map(RouteGroupBuilder secured)
    {
        var ser = secured.MapGroup("/serials").WithTags("Stock");

        ser.MapGet("/products", async (HttpContext http, SerialService service) => Results.Ok(await service.ProductsAsync(ApiResults.English(http))))
        .Needs("SERIALS", Form).WithName("SerialProducts")
        .WithSummary("The stock products with their serial settings (tracked, warranty months) and how many serials are in stock and sold")
        .Produces<List<SerialProductRow>>();

        ser.MapGet("/products/{id:int}", async (int id, HttpContext http, SerialService service) =>
            Results.Ok(await service.SerialsAsync(id, ApiResults.English(http))))
        .Needs("SERIALS", Form).WithName("ProductSerials")
        .WithSummary("The serials of a product, in stock first, with the sales invoice, the customer and the state of the warranty")
        .Produces<List<SerialRow>>();

        ser.MapPut("/products/{id:int}", async (int id, SerialSettingsRequest body, HttpContext http, SerialService service) =>
        {
            var r = await service.SaveSettingsAsync(UserInfo.Acting(http.User), id, body.HasSerial, body.WarrantyMonths);
            return r.Status == SaveStatus.Saved ? Results.NoContent() : ApiResults.Refused(http, r.Message);
        })
        .Needs("SERIALS", Form, ScreenAction.Edit).WithName("SaveSerialSettings")
        .WithSummary("Track a product by serial or not, and its warranty in months from the sale date (modSerials.SaveSerialSettings)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        ser.MapPost("/receive", async (SerialsRequest body, HttpContext http, SerialService service) =>
        {
            var r = await service.ReceiveAsync(UserInfo.Acting(http.User), body.ProductID, body.Serials, body.PurchaseInvoiceID);
            return r.Status == SaveStatus.Saved ? Results.Ok(new PostedDocument(r.Id, "", 0, 0)) : ApiResults.Refused(http, r.Message);
        })
        .Needs("SERIALS", Form, ScreenAction.Add).WithName("ReceiveSerials")
        .WithSummary("Receive serials of a product in stock, one per line, all or nothing (modSerials.ReceiveSerials); Id = how many")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        ser.MapPost("/sell", async (SerialsRequest body, HttpContext http, SerialService service) =>
        {
            var r = await service.SellAsync(UserInfo.Acting(http.User), body.SalesInvoiceID ?? 0, body.ProductID, body.Serials);
            return r.Status == SaveStatus.Saved ? Results.Ok(new PostedDocument(r.Id, "", 0, 0)) : ApiResults.Refused(http, r.Message);
        })
        .Needs("SERIALS", Form, ScreenAction.Edit).WithName("SellSerials")
        .WithSummary("Link serials in stock to a sales invoice that has the product, never more than its pieces: sold, the warranty starts (modSerials.SellSerials)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        ser.MapPost("/{id:int}/return", async (int id, SerialNoteRequest body, HttpContext http, SerialService service) =>
        {
            var r = await service.ReturnAsync(UserInfo.Acting(http.User), id, body.Text);
            return r.Status == SaveStatus.Saved ? Results.NoContent() : ApiResults.Refused(http, r.Message);
        })
        .Needs("SERIALS", Form, ScreenAction.Edit).WithName("ReturnSerial")
        .WithSummary("Put a sold serial back in stock (a return), the invoice it left kept in its note (modSerials.ReturnSerial)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        ser.MapDelete("/{id:int}", async (int id, HttpContext http, SerialService service) =>
        {
            var r = await service.DeleteAsync(UserInfo.Acting(http.User), id);
            return r.Status == SaveStatus.Saved ? Results.NoContent() : ApiResults.Refused(http, r.Message);
        })
        .Needs("SERIALS", Form, ScreenAction.Delete).WithName("DeleteSerial")
        .WithSummary("Delete a serial in stock that has no repair request (modSerials.DeleteSerial)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        ser.MapGet("/find", async (string serial, HttpContext http, SerialService service) =>
        {
            var row = await service.FindAsync(serial, ApiResults.English(http));
            return row is null ? Results.NotFound() : Results.Ok(row);
        })
        .Needs("SERIALS", Form).WithName("FindSerial")
        .WithSummary("Look a serial up: its product, invoice, customer and the state of its warranty")
        .Produces<SerialRow>().Produces(StatusCodes.Status404NotFound);

        ser.MapGet("/repairs", async (int? productId, int? serialId, HttpContext http, SerialService service) =>
            Results.Ok(await service.RepairsAsync(productId, serialId, ApiResults.English(http))))
        .Needs("SERIALS", Form).WithName("SerialRepairs")
        .WithSummary("The repair requests of a serial, else of a product, else all, newest first")
        .Produces<List<SerialRepairRow>>();

        ser.MapPost("/{id:int}/repairs", async (int id, SerialNoteRequest body, HttpContext http, SerialService service) =>
        {
            var r = await service.OpenRepairAsync(UserInfo.Acting(http.User), id, body.Text);
            return r.Status == SaveStatus.Saved ? Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)) : ApiResults.Refused(http, r.Message);
        })
        .Needs("SERIALS", Form, ScreenAction.Add).WithName("OpenSerialRepair")
        .WithSummary("Open a repair request for a serial (RPR-), inside the warranty or not on this day (modSerials.OpenRepair)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        ser.MapPost("/repairs/{id:int}/finish", async (int id, SerialNoteRequest body, HttpContext http, SerialService service) =>
        {
            var r = await service.FinishRepairAsync(UserInfo.Acting(http.User), id, body.Text, body.Cost);
            return r.Status == SaveStatus.Saved ? Results.NoContent() : ApiResults.Refused(http, r.Message);
        })
        .Needs("SERIALS", Form, ScreenAction.Edit).WithName("FinishSerialRepair")
        .WithSummary("Finish an open repair with its result and cost (modSerials.FinishRepair)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        ser.MapPost("/repairs/{id:int}/deliver", async (int id, HttpContext http, SerialService service) =>
        {
            var r = await service.DeliverRepairAsync(UserInfo.Acting(http.User), id);
            return r.Status == SaveStatus.Saved ? Results.NoContent() : ApiResults.Refused(http, r.Message);
        })
        .Needs("SERIALS", Form, ScreenAction.Edit).WithName("DeliverSerialRepair")
        .WithSummary("Deliver a finished repair to the customer (modSerials.DeliverRepair)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        ser.MapDelete("/repairs/{id:int}", async (int id, HttpContext http, SerialService service) =>
        {
            var r = await service.DeleteRepairAsync(UserInfo.Acting(http.User), id);
            return r.Status == SaveStatus.Saved ? Results.NoContent() : ApiResults.Refused(http, r.Message);
        })
        .Needs("SERIALS", Form, ScreenAction.Delete).WithName("DeleteSerialRepair")
        .WithSummary("Delete an open repair request (modSerials.DeleteRepair)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
