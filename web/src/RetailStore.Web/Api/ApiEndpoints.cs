using System.ComponentModel;
using System.Text.Json;
using Microsoft.AspNetCore.Authorization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Services;
using RetailStore.Domain;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

public sealed record TokenRequest(
    [property: Description("The user name of the program")] string Username,
    [property: Description("The password; empty only for the first login of admin")] string? Password,
    [property: Description("The name of the device or app (written in the audit trail)")] string? Device);

public sealed record TokenResponse(string AccessToken, string TokenType, DateTime ExpiresAt, int EmployeeID, string EmployeeName,
                                   bool MustChangePassword);

public sealed record PasswordRequest(string? OldPassword, string NewPassword, string ConfirmPassword);

public sealed record MeResponse(int EmployeeID, string EmployeeName, bool MustChangePassword, string[] Permissions,
                                string[] Screens, RepProfile? Rep);

public sealed record PlanRequest(DateTime? Date);

public sealed record VisitRequest(int CustomerID, DateTime? Date);

public sealed record VisitResultRequest(
    [property: Description("ORDER, SALE, PAYMENT, NO_SALE or CLOSED; empty = read from the customer's documents that day")] string? Result,
    string? Notes);

public sealed record OrderRequest(int CustomerID, int? WarehouseID, DateTime? RequiredDate, string? Notes, OrderLineInput[] Lines,
                                  string? ClientRef = null, DateTime? OrderDate = null);

public sealed record CreatedId(int Id, string Message);

/// <summary>The REST API of the system (docs/77), version 1 under /api/v1: tokens, the data screens and the work of the
/// sales rep. Every operation goes through the same services as the web screens, so the same checks, messages,
/// permissions and audit trail as Access.</summary>
public static class ApiEndpoints
{
    public const string Prefix = "/api/v1";

    public static RouteHandlerBuilder Needs(this RouteHandlerBuilder b, string key, string? screen = null, ScreenAction? action = null) =>
        b.WithMetadata(new ApiPermission(key, screen, action));

    private static ActingUser Acting(HttpContext http) => UserInfo.Acting(http.User);

    /// <summary>AuditLog.ComputerName of an API call: "API " + the device the app names + its address.</summary>
    public static string ComputerOf(HttpContext http, string? device)
    {
        string name = new string((device ?? "").Where(c => !char.IsControl(c)).ToArray()).Trim();
        string computer = ("API " + (name.Length > 0 ? name + " " : "") + (http.Connection.RemoteIpAddress?.ToString() ?? "")).Trim();
        return computer.Length <= 50 ? computer : computer[..50];
    }

    public static void MapRetailApi(this WebApplication app)
    {
        var api = app.MapGroup(Prefix).WithTags("RetailStore");

        // ---------------------------------------------------------------- tokens
        api.MapPost("/auth/token", async (TokenRequest body, HttpContext http, SecurityService security,
                                          IDbContextFactory<RetailDbContext> factory, ApiTokens tokens) =>
        {
            string computer = ComputerOf(http, body.Device);
            var r = await security.LoginAsync(body.Username ?? "", body.Password ?? "", computer, channel: "api");
            if (!r.Ok)
            {
                return ApiResults.Problem(http, StatusCodes.Status401Unauthorized, "login_failed", r.Message);
            }
            var (token, expires) = tokens.Create(r.EmployeeID, r.EmployeeName, computer, r.MustChangePassword,
                                                 await StampAsync(factory, r.EmployeeID));
            return Results.Ok(new TokenResponse(token, "Bearer", expires, r.EmployeeID, r.EmployeeName, r.MustChangePassword));
        })
        .AllowAnonymous().RequireRateLimiting(ApiSetup.TokenLimit)
        .WithName("CreateToken").WithSummary("Log in: a token for the other operations")
        .WithDescription("modSecurity.LoginUser: the same users and passwords as Access, 5 wrong passwords lock the account " +
                         "for 15 minutes, every login is in the audit trail with the device. Send the token in the header " +
                         "Authorization: Bearer followed by the token. A user who must change his password can only call /auth/password and /me.")
        .Produces<TokenResponse>().ProducesProblem(StatusCodes.Status401Unauthorized).ProducesProblem(StatusCodes.Status429TooManyRequests);

        var secured = api.MapGroup("").RequireAuthorization(new AuthorizeAttribute { AuthenticationSchemes = ApiTokens.Scheme })
            .AddEndpointFilter<ApiUserFilter>().AddEndpointFilter<PermissionFilter>()
            .ProducesProblem(StatusCodes.Status401Unauthorized).ProducesProblem(StatusCodes.Status403Forbidden);

        secured.MapPost("/auth/password", async (PasswordRequest body, HttpContext http, SecurityService security,
                                                 IDbContextFactory<RetailDbContext> factory, ApiTokens tokens) =>
        {
            var user = Acting(http);
            string problem = await security.ChangeOwnPasswordAsync(user, body.OldPassword ?? "", body.NewPassword ?? "",
                                                                   body.ConfirmPassword ?? "");
            if (problem.Length > 0)
            {
                return ApiResults.Refused(http, problem);
            }
            var (token, expires) = tokens.Create(user.EmployeeID, UserInfo.Name(http.User), user.Computer, false,
                                                 await StampAsync(factory, user.EmployeeID));
            return Results.Ok(new TokenResponse(token, "Bearer", expires, user.EmployeeID, UserInfo.Name(http.User), false));
        })
        .WithMetadata(new AllowWithPasswordChangeAttribute())
        .WithName("ChangePassword").WithSummary("Change the user's own password: a new token")
        .WithDescription("modSecurity.ChangeOwnPassword and the password rules of the program. The tokens given before stop working.")
        .Produces<TokenResponse>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        secured.MapGet("/me", async (HttpContext http, IDbContextFactory<RetailDbContext> factory, PermissionService permissions,
                                     RepService reps) =>
        {
            int id = UserInfo.EmployeeId(http.User);
            await using var db = await factory.CreateDbContextAsync();
            var e = await db.Employees.AsNoTracking().FirstAsync(x => x.EmployeeID == id);
            var keys = new List<string>();
            foreach (var key in await db.Permissions.AsNoTracking().OrderBy(p => p.PermissionKey).Select(p => p.PermissionKey).ToListAsync())
            {
                if (await permissions.HasPermissionAsync(id, key))
                {
                    keys.Add(key);
                }
            }
            var screens = new List<string>();
            foreach (var s in ScreenSpecs.All)
            {
                if (await permissions.CanOpenScreenAsync(id, s.Name))
                {
                    screens.Add(s.Route);
                }
            }
            return Results.Ok(new MeResponse(id, e.EmployeeName, e.MustChangePassword || e.PasswordHash is null, keys.ToArray(),
                                             screens.ToArray(), await reps.ProfileAsync(id, ApiResults.English(http))));
        })
        .WithMetadata(new AllowWithPasswordChangeAttribute())
        .WithName("Me").WithSummary("The user: his permissions, the screens he may open, and his rep")
        .Produces<MeResponse>();

        // ---------------------------------------------------------------- data screens
        MapScreen(secured, ScreenSpecs.Products, "PRODUCTS");
        MapScreen(secured, ScreenSpecs.Customers, "CUSTOMERS");
        MapScreen(secured, ScreenSpecs.Suppliers, "SUPPLIERS");
        MapScreen(secured, ScreenSpecs.Warehouses, "PRODUCTS");
        // batch 8A (docs/90): the simple master data, each with the permission of its Access screen
        MapScreen(secured, ScreenSpecs.Categories, "PRODUCTS");
        MapScreen(secured, ScreenSpecs.Units, "PRODUCTS");
        MapScreen(secured, ScreenSpecs.ExpenseTypes, "EXPENSES");
        MapScreen(secured, ScreenSpecs.CostCenters, "JOURNAL");
        MapScreen(secured, ScreenSpecs.Banks, "BANKS", "bank-accounts");   // /banks = the balances (docs/81)
        MapScreen(secured, ScreenSpecs.StockParties, "STOCK_DOCS");
        MapScreen(secured, ScreenSpecs.Currencies, "CURRENCIES");
        MapScreen(secured, ScreenSpecs.CurrencyRates, "CURRENCIES");
        // batch 8B (docs/91): the master data with rules
        MapScreen(secured, ScreenSpecs.Accounts, "JOURNAL", name: "AccountRecords");   // ListAccounts = the choice list
        MapScreen(secured, ScreenSpecs.CashBoxes, "CASH_BOX", name: "CashBoxRecords");   // ListCashBoxes = the balances
        MapScreen(secured, ScreenSpecs.CashBoxUsers, "CASH_ALL_BOXES");
        MapScreen(secured, ScreenSpecs.SalesReps, "SALES_REPS");
        MapScreen(secured, ScreenSpecs.SalesRepTargets, "SALES_REPS");
        MapScreen(secured, ScreenSpecs.ProductUnits, "PRODUCTS");
        MapScreen(secured, ScreenSpecs.PriceLists, "PRODUCTS");
        MapScreen(secured, ScreenSpecs.Promotions, "PRODUCTS");
        MapScreen(secured, ScreenSpecs.Coupons, "PRODUCTS");
        MapScreen(secured, ScreenSpecs.PriceListItems, "PRODUCTS");
        MapScreen(secured, ScreenSpecs.Expenses, "EXPENSES");
        MapScreen(secured, ScreenSpecs.RecurringExpenses, "EXPENSES");
        MapScreen(secured, ScreenSpecs.RouteStops, "REP_ROUTES");          // batch 8E-1 (docs/96)
        MapScreen(secured, ScreenSpecs.RepPrices, "REP_ROUTES");
        MapScreen(secured, ScreenSpecs.SalaryTaxBrackets, "PAYROLL");                         // docs/117
        MapScreen(secured, ScreenSpecs.Employees, "PAYROLL", name: "EmployeePay");   // batch 8H-2 (docs/105): no add, no delete
        MapScreen(secured, ScreenSpecs.Users, "USERS", name: "Users");               // batch 8I (docs/106): no delete
        MapScreen(secured, ScreenSpecs.Settings, "SETTINGS", name: "Settings");      // one row: list, get, lookups, change
        secured.MapPost("/recurring-expenses/create-due", async (HttpContext http, DataScreenService screens, int? recurringId) =>
        {
            var (created, problems) = await screens.CreateDueExpensesAsync(Acting(http), DateTime.Today, recurringId ?? 0);
            return Results.Ok(new RecurringRun(created, problems.Length == 0 ? [] :
                problems.Split('\n').Select(p => ApiResults.Text(http, p)).ToArray()));
        })
        .Needs("EXPENSES", "frmRecurring").WithTags("recurring-expenses").WithName("CreateDueExpenses")
        .WithSummary("Create the expenses of the recurring expenses due by today (modRecurring.CreateDueExpenses)")
        .Produces<RecurringRun>();

        // ---------------------------------------------------------------- sales and receipts (docs/79)
        SalesApi.Map(secured);
        TouchApi.Map(secured);
        PosApi.Map(secured);
        PurchaseApi.Map(secured);
        StockApi.Map(secured);
        StockDocsApi.Map(secured);
        StockNotesApi.Map(secured);
        OrdersApi.Map(secured);
        RepOfficeApi.Map(secured);
        TreasuryApi.Map(secured);
        AgingApi.Map(secured);
        InstallmentsApi.Map(secured);   // module 12 of docs/69 (docs/115)
        LoyaltyApi.Map(secured);        // module 9 of docs/69 (docs/118)
        SerialsApi.Map(secured);        // module 10 of docs/69 (docs/119)
        BatchesApi.Map(secured);        // module 5 of docs/69 (docs/121)
        LandedCostsApi.Map(secured);    // module 6 of docs/69 (docs/122)
        AssemblyApi.Map(secured);       // module 13 of docs/69 (docs/123)
        HrApi.Map(secured);             // module 14 of docs/69 (docs/124)
        ApprovalApi.Map(secured);       // module 18 of docs/69 (docs/125)
        AttachmentsApi.Map(secured);    // module 17 of docs/69 (docs/126)
        MessagesApi.Map(secured);       // module 16 of docs/69 (docs/127)
        VariantsApi.Map(secured);       // module 11 of docs/69 (docs/120)
        FiscalApi.Map(secured);
        VatApi.Map(secured);
        OpeningApi.Map(secured);
        BudgetApi.Map(secured);
        AssetsApi.Map(secured);
        PayrollApi.Map(secured);
        OfficeApi.Map(secured);
        AdminApi.Map(secured);
        EInvoicingApi.Map(secured);
        EInvoiceSetupApi.Map(secured);   // plan 8, batch 8J-2 (docs/108)
        DatabaseApi.Map(secured);   // plan 8, batch 8K (docs/109)
        ReportsApi.Map(secured);

        // ---------------------------------------------------------------- the sales rep
        RepApi.Map(secured.MapGroup("/rep").AddEndpointFilter<RepFilter>().WithTags("Sales rep")
                          .ProducesProblem(StatusCodes.Status403Forbidden));
    }

    private static async Task<string> StampAsync(IDbContextFactory<RetailDbContext> factory, int id)
    {
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.AsNoTracking().Where(x => x.EmployeeID == id).Select(x => new { x.PasswordHash, x.PasswordSalt }).FirstAsync();
        return SecurityService.PasswordStamp(e.PasswordHash, e.PasswordSalt);
    }

    /// <summary>The operations of a data screen: list (search, inactive, pages), one record, look-ups, add, change,
    /// delete or deactivate. The permission of the screen (SCREEN_PERMISSIONS) and the actions of a user with his own
    /// screens (frmUserScreens) apply to each.</summary>
    private static void MapScreen<T>(RouteGroupBuilder secured, ScreenSpec<T> spec, string permission, string? route = null,
                                     string? name = null) where T : class, new()
    {
        route ??= spec.Route;                                   // another path where the web route is taken by the API
        var g = secured.MapGroup("/" + route).WithTags(route);
        string what = name ?? spec.Table;                       // another name where an operation of the API has it

        g.MapGet("", async (HttpContext http, DataScreenService screens, string? search, bool? includeInactive, int? skip, int? take) =>
        {
            var (total, rows) = await screens.RecordsAsync(spec, search, includeInactive == true, skip ?? 0, take ?? 100);
            return Results.Ok(new RecordPage(total, Math.Max(skip ?? 0, 0), rows.Count, rows.Select(r => RecordJson.ToJson(spec, r)).ToList()));
        })
        .Needs(permission, spec.Name).WithName("List" + what)
        .WithSummary("The records of " + what)
        .WithDescription("The same filter and search as the list of the screen " + spec.Name + " (search in " +
                         string.Join(", ", spec.Search) + "), in its order; take at most " + DataScreenService.MaxListRows + ".")
        .Produces<RecordPage>();

        g.MapGet("/{id}", async (string id, HttpContext http, DataScreenService screens) =>
        {
            var e = spec.ParseKey(id) is { } key ? await screens.LoadAsync(spec, key) : null;
            return e is null ? ApiResults.NotFound(http) : Results.Ok(RecordJson.ToJson(spec, e));
        })
        .Needs(permission, spec.Name).WithName("Get" + what).WithSummary("One record of " + what)
        .Produces<Dictionary<string, object?>>().ProducesProblem(StatusCodes.Status404NotFound);

        g.MapGet("/lookups", async (HttpContext http, DataScreenService screens) =>
        {
            var lists = new Dictionary<string, List<LookupItem>>();
            foreach (var f in spec.Fields.Where(f => f.Lookup is not null))
            {
                lists[f.Name] = await screens.LookupAsync(f.Lookup!, ApiResults.English(http));
            }
            foreach (var f in spec.Fields.Where(f => f.Options is not null))
            {
                lists[f.Name] = f.Options!.Select(o => new LookupItem(o.Value, ApiResults.Text(http, o.Text), true)).ToList();
            }
            return Results.Ok(lists);
        })
        .Needs(permission, spec.Name).WithName("Lookups" + what)
        .WithSummary("The choices of the fields of " + what + " (look-ups and value lists)")
        .Produces<Dictionary<string, List<LookupItem>>>();

        if (spec.AllowAdd && !spec.Single)                    // a single-record screen (frmSettings) has one row, never another
        {
        g.MapPost("", async (Dictionary<string, JsonElement> body, bool? confirm, HttpContext http, DataScreenService screens) =>
        {
            var e = await screens.NewAsync(spec);
            var (message, field) = RecordJson.Apply(spec, e, body);
            if (message.Length > 0)
            {
                return ApiResults.Refused(http, message, field);
            }
            var r = await screens.SaveAsync(spec, e, true, Acting(http), confirm == true);
            return await SavedAsync(http, screens, spec, r, created: true);
        })
        .Needs(permission, spec.Name, ScreenAction.Add).WithName("Add" + what).WithSummary("Add a record to " + what)
        .WithDescription(SaveText(spec)).Produces<SavedRecord>(StatusCodes.Status201Created)
        .ProducesProblem(StatusCodes.Status409Conflict).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
        }

        g.MapPut("/{id}", async (string id, Dictionary<string, JsonElement> body, bool? confirm, HttpContext http, DataScreenService screens) =>
        {
            var e = spec.ParseKey(id) is { } key ? await screens.LoadAsync(spec, key) : null;
            if (e is null)
            {
                return ApiResults.NotFound(http);
            }
            var (message, field) = RecordJson.Apply(spec, e, body);
            if (message.Length > 0)
            {
                return ApiResults.Refused(http, message, field);
            }
            var r = await screens.SaveAsync(spec, e, false, Acting(http), confirm == true);
            return await SavedAsync(http, screens, spec, r, created: false);
        })
        .Needs(permission, spec.Name, ScreenAction.Edit).WithName("Change" + what).WithSummary("Change a record of " + what)
        .WithDescription("Only the fields sent change; the others keep what the database holds. " + SaveText(spec))
        .Produces<SavedRecord>().ProducesProblem(StatusCodes.Status404NotFound)
        .ProducesProblem(StatusCodes.Status409Conflict).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        if (!spec.AllowDelete || spec.Single)
        {
            return;                                             // frmEmployeePay: no delete button
        }
        g.MapDelete("/{id}", async (string id, bool? deactivate, HttpContext http, DataScreenService screens) =>
        {
            if (spec.ParseKey(id) is not { } key || await screens.LoadAsync(spec, key) is null)
            {
                return ApiResults.NotFound(http);
            }
            var r = await screens.DeleteAsync(spec, key, Acting(http), deactivate == true);
            return ApiResults.Of(http, r, () => Results.Ok(new SavedRecord(key, ApiResults.Text(http, r.Message), null)));
        })
        .Needs(permission, spec.Name, ScreenAction.Delete).WithName("Delete" + what).WithSummary("Delete a record of " + what)
        .WithDescription("modForms.DeleteRecord: a system row is never deleted; a record used by operations answers 409 " +
                         "(code confirm): send ?deactivate=true to deactivate it instead.")
        .Produces<SavedRecord>().ProducesProblem(StatusCodes.Status404NotFound)
        .ProducesProblem(StatusCodes.Status409Conflict).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }

    private static string SaveText<T>(ScreenSpec<T> spec) where T : class, new() =>
        "The fields are the data fields of the screen " + spec.Name + " by their database names; the key and the locked " +
        "fields (" + string.Join(", ", spec.Fields.Where(f => f.Locked).Select(f => f.Name)) + ") are ignored. The checks " +
        "and their order are those of modForms.FormBeforeUpdate. A question (409, code confirm) is answered by sending " +
        "the same request with ?confirm=true. Audited (AuditLog / AuditChanges).";

    private static async Task<IResult> SavedAsync<T>(HttpContext http, DataScreenService screens, ScreenSpec<T> spec, SaveResult r,
                                                     bool created) where T : class, new()
    {
        if (r.Status != SaveStatus.Saved)
        {
            return ApiResults.Of(http, r, () => Results.Ok());
        }
        object key = spec.ParseKey(r.KeyText) ?? r.Key;
        var now = await screens.LoadAsync(spec, key);
        var body = new SavedRecord(key, ApiResults.Text(http, r.Message), now is null ? null : RecordJson.ToJson(spec, now));
        return created ? Results.Created(http.Request.Path.Value!.TrimEnd('/') + "/" + Uri.EscapeDataString(r.KeyText), body) : Results.Ok(body);
    }
}
