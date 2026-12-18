using System.ComponentModel;
using RetailStore.Data.Services;
using RetailStore.Domain.Lists;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

public sealed record SaveViewRequest(string Name, [property: Description("For every user (administrators only)")] bool Shared,
                                     SavedViewContent Content);

public sealed record DraftRequest([property: Description("The document being written, as JSON (at most 200,000 characters)")] string Content);

/// <summary>The common parts of the list pages in the API (docs/93): the user's saved views and drafts (his own, under /me/) and the
/// list of sales invoices with its server paging, tabs, totals and cards.</summary>
public static class ListsApi
{
    public static void Map(RouteGroupBuilder secured)
    {
        var me = secured.MapGroup("").WithTags("RetailStore");

        me.MapGet("/me/views/{screen}", async (string screen, HttpContext http, SavedViewService views) =>
            Results.Ok(await views.ListAsync(UserInfo.EmployeeId(http.User), screen)))
        .WithName("MyViews").WithSummary("The saved views of a list page: the user's own, then those shared by an administrator")
        .Produces<List<SavedViewItem>>();

        me.MapPost("/me/views/{screen}", async (string screen, SaveViewRequest body, HttpContext http, SavedViewService views) =>
        {
            var (message, id) = await views.SaveAsync(UserInfo.Acting(http.User), screen, body.Name ?? "", body.Content ?? new(), body.Shared);
            return id > 0 ? Results.Ok(new { id }) : ApiResults.Refused(http, message);
        })
        .WithName("SaveMyView").WithSummary("Save a view of a list page under its name (the user's view of that name is replaced)")
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        me.MapDelete("/me/views/{id:int}", async (int id, HttpContext http, SavedViewService views) =>
        {
            string message = await views.DeleteAsync(UserInfo.Acting(http.User), id);
            return message == ListRules.MsgViewDeleted ? Results.NoContent() : ApiResults.Refused(http, message);
        })
        .WithName("DeleteMyView").WithSummary("Delete one of the user's views (a shared view of another user: administrators only)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        me.MapGet("/me/drafts", async (HttpContext http, DraftService drafts) =>
            Results.Ok(await drafts.ListAsync(UserInfo.EmployeeId(http.User))))
        .WithName("MyDrafts").WithSummary("The documents the user left unfinished, newest first").Produces<List<DraftItem>>();

        me.MapPut("/me/drafts/{kind}/{key}", async (string kind, string key, DraftRequest body, HttpContext http, DraftService drafts) =>
        {
            string message = await drafts.SaveAsync(UserInfo.EmployeeId(http.User), kind, key, body.Content ?? "");
            return message.Length == 0 ? Results.NoContent() : ApiResults.Refused(http, message);
        })
        .WithName("SaveMyDraft").WithSummary("Keep the draft of a document (kind SALE, PURCHASE ...; key new or the record)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        me.MapDelete("/me/drafts/{kind}/{key}", async (string kind, string key, HttpContext http, DraftService drafts) =>
        {
            await drafts.DeleteAsync(UserInfo.EmployeeId(http.User), kind, key);
            return Results.NoContent();
        })
        .WithName("DeleteMyDraft").WithSummary("Delete a draft (after the document is saved or given up)")
        .Produces(StatusCodes.Status204NoContent);

        secured.MapGet("/sales-invoices/list", async (HttpContext http, SalesListService list, PermissionService permissions,
                                                      ReportService reports, string? period, DateTime? from, DateTime? to, string? tab,
                                                      string? search, string? sort, bool? desc, int? page, int? size, int? customer,
                                                      int? rep, int? warehouse, int? box, int? method, decimal? amountFrom,
                                                      decimal? amountTo, string? product) =>
        {
            var q = new ListQuery
            {
                Period = Periods.IsKnown(period) ? period! : Periods.Month, From = from, To = to, Tab = tab ?? "", Search = search ?? "",
                SortBy = sort ?? "", Descending = desc == true, Page = page ?? 0, PageSize = size ?? 25,
            };
            void Put(string key, object? v)
            {
                if (v is not null)
                {
                    q.Filters[key] = Convert.ToString(v, System.Globalization.CultureInfo.InvariantCulture) ?? "";
                }
            }
            Put("customer", customer); Put("rep", rep); Put("warehouse", warehouse); Put("box", box); Put("method", method);
            Put("amountFrom", amountFrom); Put("amountTo", amountTo); Put("product", product);
            var scope = await permissions.ScopeAsync(UserInfo.EmployeeId(http.User));
            var (fiscal, _) = await reports.FiscalPeriodOfAsync(DateTime.Today);
            return Results.Ok(await list.PageAsync(q, ApiResults.English(http), scope.Warehouse, fiscal));
        })
        .WithTags("Sales").Needs("SALES_VIEW", "frmSalesInvoice").WithName("ListSalesPage")
        .WithSummary("The sales invoices as the list page shows them: a page, the count, the totals, the status tabs and the cards")
        .WithDescription("period = today, yesterday, week, month, quarter, year (the fiscal period), all, custom (from / to). tab = " +
                         "cash, credit, unpaid, einvoice (not accepted). sort = number, date, customer, payment, total, paid, " +
                         "remaining, einvoice, employee, warehouse, rep. A user without ALL_WAREHOUSES sees his warehouse only.")
        .Produces<ListResult<SalesListRow>>();
    }
}
