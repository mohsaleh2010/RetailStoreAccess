using RetailStore.Data.Services;
using RetailStore.Domain.Common;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The start-up date.</summary>
public sealed record OpeningDateRequest(DateTime? OpeningDate);

/// <summary>A line of a general account: the amount on one side only.</summary>
public sealed record OpeningAccountLineRequest(int? AccountCode, decimal Debit, decimal Credit, string? LineText);

/// <summary>The opening balance of a customer, supplier, cash box or bank.</summary>
public sealed record OpeningPartyRequest(decimal OpeningBalance);

/// <summary>A line of the opening stock (warehouse empty = the main one).</summary>
public sealed record OpeningStockLineRequest(int? ProductID, int? WarehouseID, decimal Quantity, decimal UnitCost);

/// <summary>The opening stock posted: the lines posted and those skipped.</summary>
public sealed record OpeningStockPosted(int Posted, int Skipped);

/// <summary>The rows of an import: the first row = the titles; code (or barcode), quantity, cost, or the template's columns.</summary>
public sealed record OpeningStockImportRequest(List<List<string>> Rows, string? FileName);

/// <summary>The summary of an import.</summary>
public sealed record OpeningStockImported(string Summary);

/// <summary>The opening balances (plan 8, batch 8G-3, docs/102): the same service as the page /opening-balances (modOpening in
/// Access).</summary>
public static class OpeningApi
{
    private const string Perm = "OPENING_BALANCES";
    private const string Form = OpeningService.Form;

    private static string PartOf(string part) => part.ToLowerInvariant() switch
    {
        "customers" => "CUSTOMERS",
        "suppliers" => "SUPPLIERS",
        "cash-boxes" => "BOXES",
        "banks" => "BANKS",
        _ => "",
    };

    public static void Map(RouteGroupBuilder secured)
    {
        var g = secured.MapGroup("/opening-balances").WithTags("Opening balances");

        g.MapGet("", async (HttpContext http, OpeningService service) =>
            Results.Ok(await service.TotalsAsync(UserInfo.Acting(http.User), ApiResults.English(http))))
        .Needs(Perm, Form).WithName("OpeningTotals")
        .WithSummary("The start-up date and the balance of the opening balances account 3900 by source, after SyncJournal (OpeningRefresh)")
        .Produces<OpeningTotals>();

        g.MapPut("/date", async (OpeningDateRequest body, HttpContext http, OpeningService service) =>
            ApiResults.OfMessage(http, await service.SaveDateAsync(UserInfo.Acting(http.User), body.OpeningDate), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Edit).WithName("SaveOpeningDate")
        .WithSummary("Save the start-up date (modOpening.SaveOpeningDate)")
        .WithDescription("Not after the first document nor in a closed period; the cash boxes and banks that had the old date, and the " +
                         "opening stock posted, move with it.")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapGet("/accounts", async (HttpContext http, OpeningService service) =>
            Results.Ok(await service.AccountLinesAsync(ApiResults.English(http))))
        .Needs(Perm, Form).WithName("ListOpeningAccountLines")
        .WithSummary("The opening balances of the general accounts (OpeningBalances)")
        .Produces<List<OpeningAccountRow>>();

        g.MapGet("/accounts/choices", async (HttpContext http, OpeningService service) =>
            Results.Ok(await service.AccountChoicesAsync(ApiResults.English(http))))
        .Needs(Perm, Form).WithName("OpeningAccountChoices")
        .WithSummary("The accounts a line may take: posting accounts without a part of their own")
        .Produces<List<OpeningAccountChoice>>();

        g.MapPost("/accounts", async (OpeningAccountLineRequest body, HttpContext http, OpeningService service) =>
            ApiResults.OfMessage(http, await service.SaveAccountLineAsync(UserInfo.Acting(http.User), 0, body.AccountCode, body.Debit, body.Credit,
                                                                         body.LineText), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Add).WithName("AddOpeningAccountLine")
        .WithSummary("Add the opening balance of a general account (OpeningLineBeforeUpdate)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPut("/accounts/{id:int}", async (int id, OpeningAccountLineRequest body, HttpContext http, OpeningService service) =>
            ApiResults.OfMessage(http, await service.SaveAccountLineAsync(UserInfo.Acting(http.User), id, body.AccountCode, body.Debit, body.Credit,
                                                                         body.LineText), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Edit).WithName("EditOpeningAccountLine")
        .WithSummary("Change the opening balance of a general account (OpeningLineBeforeUpdate)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/accounts/{id:int}", async (int id, HttpContext http, OpeningService service) =>
            ApiResults.OfMessage(http, await service.DeleteAccountLineAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Delete).WithName("DeleteOpeningAccountLine")
        .WithSummary("Delete the opening balance of a general account (OpeningRemoveLine)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapGet("/parties/{part}", async (string part, HttpContext http, OpeningService service) =>
            PartOf(part) is { Length: > 0 } p ? Results.Ok(await service.PartiesAsync(p, ApiResults.English(http))) : ApiResults.NotFound(http))
        .Needs(Perm, Form).WithName("ListOpeningParties")
        .WithSummary("The opening balances of the customers, suppliers, cash-boxes or banks")
        .Produces<List<OpeningPartyRow>>().ProducesProblem(StatusCodes.Status404NotFound);

        g.MapPut("/parties/{part}/{id:int}", async (string part, int id, OpeningPartyRequest body, HttpContext http, OpeningService service) =>
            PartOf(part) is { Length: > 0 } p
                ? ApiResults.OfMessage(http, await service.SavePartyBalanceAsync(UserInfo.Acting(http.User), p, id, body.OpeningBalance),
                                       () => Results.NoContent())
                : ApiResults.NotFound(http))
        .Needs(Perm, Form, ScreenAction.Edit).WithName("SaveOpeningPartyBalance")
        .WithSummary("Change the opening balance of a customer, supplier, cash box or bank (OpeningPartyBeforeUpdate)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapGet("/stock", async (HttpContext http, OpeningService service) => Results.Ok(await service.StockLinesAsync(ApiResults.English(http))))
        .Needs(Perm, Form).WithName("ListOpeningStock")
        .WithSummary("The opening stock lines with their value and whether they are posted (OpeningStock)")
        .Produces<List<OpeningStockRow>>();

        g.MapPost("/stock", async (OpeningStockLineRequest body, HttpContext http, OpeningService service) =>
            ApiResults.OfMessage(http, await service.SaveStockLineAsync(UserInfo.Acting(http.User), 0, body.ProductID, body.WarehouseID, body.Quantity,
                                                                       body.UnitCost), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Add).WithName("AddOpeningStockLine")
        .WithSummary("Add an opening stock line (OpeningStockBeforeUpdate)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPut("/stock/{id:int}", async (int id, OpeningStockLineRequest body, HttpContext http, OpeningService service) =>
            ApiResults.OfMessage(http, await service.SaveStockLineAsync(UserInfo.Acting(http.User), id, body.ProductID, body.WarehouseID, body.Quantity,
                                                                       body.UnitCost), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Edit).WithName("EditOpeningStockLine")
        .WithSummary("Change an opening stock line not posted (OpeningStockBeforeUpdate)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/stock/{id:int}", async (int id, HttpContext http, OpeningService service) =>
            ApiResults.OfMessage(http, await service.DeleteStockLineAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, Form, ScreenAction.Delete).WithName("RemoveOpeningStockLine")
        .WithSummary("Delete an opening stock line, or unpost it when it is posted (OpeningStockRemoveLine)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/stock/fill", async (HttpContext http, OpeningService service) =>
        {
            var (msg, added) = await service.FillStockAsync(UserInfo.Acting(http.User));
            return ApiResults.OfMessage(http, msg, () => Results.Ok(added));
        })
        .Needs(Perm, Form, ScreenAction.Add).WithName("FillOpeningStock")
        .WithSummary("A line with quantity 0 for every active product with no line and no move (OpeningStockFill); returns the count")
        .Produces<int>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/stock/post", async (HttpContext http, OpeningService service) =>
        {
            var (msg, posted, skipped) = await service.PostStockAsync(UserInfo.Acting(http.User));
            return posted == 0 ? ApiResults.OfMessage(http, msg, () => Results.Ok(new OpeningStockPosted(posted, skipped)))
                               : Results.Ok(new OpeningStockPosted(posted, skipped));
        })
        .Needs(Perm, Form, ScreenAction.Add).WithName("PostOpeningStock")
        .WithSummary("Post the opening stock: a move type 8 per line on the start-up date (modOpening.PostOpeningStock)")
        .Produces<OpeningStockPosted>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/stock/import", async (OpeningStockImportRequest body, HttpContext http, OpeningService service) =>
        {
            string summary = await service.ImportStockAsync(UserInfo.Acting(http.User), body.Rows.Select(r => (IReadOnlyList<string>)r).ToList(),
                                                            body.FileName ?? "api");
            return summary.StartsWith("أُضيف", StringComparison.Ordinal)
                ? Results.Ok(new OpeningStockImported(ApiResults.Text(http, summary)))
                : ApiResults.Refused(http, summary);
        })
        .Needs(Perm, Form, ScreenAction.Add).WithName("ImportOpeningStock")
        .WithSummary("Import opening stock rows (modOpening.ImportOpeningStock): added, updated, refused and unknown codes")
        .Produces<OpeningStockImported>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapGet("/stock/template", async (HttpContext http, OpeningService service) =>
        {
            bool english = ApiResults.English(http);
            var titles = OpeningService.TemplateTitles.Select(t => english ? RetailStore.Domain.Localization.Translator.ToEnglish(t) : t).ToList();
            byte[] bytes = XlsxSheet.Write(titles, await service.TemplateRowsAsync(english), !english);
            return Results.File(bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "OpeningStock.xlsx");
        })
        .Needs(Perm, Form).WithName("OpeningStockTemplate")
        .WithSummary("The Excel template: the products still waiting for their opening stock, in the columns the import reads")
        .Produces(StatusCodes.Status200OK, contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    }
}
