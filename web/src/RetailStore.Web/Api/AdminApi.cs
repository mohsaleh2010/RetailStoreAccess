using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The permissions given to a role: the keys granted (every other key is taken away).</summary>
public sealed record RolePermissionsRequest(string[] Keys);

/// <summary>A line of frmUserScreenLines: what the user may do on one screen.</summary>
public sealed record UserScreenLine(string ScreenName, bool CanOpen, bool CanAdd, bool CanEdit, bool CanDelete);

/// <summary>The screens of a user: Custom = his own screens (Employees.CustomScreens), else the screens of his role.</summary>
public sealed record UserScreensRequest(bool Custom, UserScreenLine[]? Lines);

/// <summary>The screens of a user as frmUserScreens shows them.</summary>
public sealed record UserScreensState(int EmployeeID, bool Custom, List<UserScreenRow> Lines);

/// <summary>A password set for another user (frmChangePassword opened from frmUsers).</summary>
public sealed record UserPasswordRequest(string NewPassword, string Confirm, bool? MustChange);

/// <summary>The rows of frmAuditLog: at most 1000, the latest first, with the count of every matching row.</summary>
public sealed record AuditLogResponse(int Total, List<AuditLogRow> Rows);

/// <summary>The changed fields and the details of one line of the audit trail.</summary>
public sealed record AuditLogDetail(int LogID, List<AuditChangeRow> Changes, string Details);

/// <summary>The results of frmSearch: the headers of the kind, then a row per document or record (its id first).</summary>
public sealed record SearchResponse(string Kind, string[] Headers, List<SearchRow> Rows);

/// <summary>Users, roles, screen permissions, the audit trail and the advanced search (plan 8, batch 8I, docs/106): the same services
/// as the pages /roles, /user-screens, /audit-log, /search and the password buttons of /users (modSecurity, modSecurityScreens,
/// modAudit and modSearch in Access). The users and the settings themselves are data screens (/users, /settings).</summary>
public static class AdminApi
{
    public static void Map(RouteGroupBuilder secured)
    {
        var roles = secured.MapGroup("/roles").WithTags("Users and permissions");

        roles.MapGet("", async (HttpContext http, UserAdminService service) => Results.Ok(await service.RolesAsync(ApiResults.English(http))))
        .Needs("USERS", UserAdminService.RolesForm).WithName("ListRoles")
        .WithSummary("The roles with the number of users of each (frmRoles)")
        .Produces<List<RoleRow>>();

        roles.MapGet("/{roleId:int}/permissions", async (int roleId, HttpContext http, UserAdminService service) =>
            Results.Ok(await service.RolePermissionsAsync(roleId, ApiResults.English(http))))
        .Needs("USERS", UserAdminService.RolesForm).WithName("RolePermissions")
        .WithSummary("Every permission with whether the role has it (frmRolePermLines)")
        .Produces<List<RolePermissionRow>>();

        roles.MapPut("/{roleId:int}/permissions", async (int roleId, RolePermissionsRequest body, HttpContext http, UserAdminService service) =>
            ApiResults.OfMessage(http, await service.SaveRolePermissionsAsync(UserInfo.Acting(http.User), roleId, body.Keys ?? []),
                                 () => Results.NoContent()))
        .Needs("USERS", UserAdminService.RolesForm, ScreenAction.Edit).WithName("SaveRolePermissions")
        .WithSummary("Give a role exactly these permissions (modSecurity.SaveRolePermissions)")
        .WithDescription("The administrator role always has every permission and is refused. Audited (ROLE_PERMISSIONS).")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var screens = secured.MapGroup("/user-screens").WithTags("Users and permissions");

        screens.MapGet("", async (HttpContext http, UserAdminService service) => Results.Ok(await service.ScreenUsersAsync(ApiResults.English(http))))
        .Needs("USERS", UserAdminService.ScreensForm).WithName("ListScreenUsers")
        .WithSummary("The users (never the programmer) with their role and whether they have their own screens")
        .Produces<List<ScreenUserRow>>();

        screens.MapGet("/{employeeId:int}", async (int employeeId, bool? fromRole, HttpContext http, UserAdminService service) =>
        {
            bool custom = await service.UsesCustomScreensAsync(employeeId);
            var lines = await service.UserScreensAsync(employeeId, fromRole == true || !custom, ApiResults.English(http));
            return Results.Ok(new UserScreensState(employeeId, custom, lines));
        })
        .Needs("USERS", UserAdminService.ScreensForm).WithName("UserScreens")
        .WithSummary("Every screen with what the user may do: his own lines, or those of his role (FillUserScreens)")
        .WithDescription("?fromRole=true gives the screens of his role even when he has his own (the button «from the role»).")
        .Produces<UserScreensState>();

        screens.MapPut("/{employeeId:int}", async (int employeeId, UserScreensRequest body, HttpContext http, UserAdminService service) =>
        {
            var rows = await service.UserScreensAsync(employeeId, false, ApiResults.English(http));
            var sent = (body.Lines ?? []).GroupBy(l => l.ScreenName).ToDictionary(g => g.Key, g => g.Last());
            foreach (var r in rows)
            {
                var l = sent.GetValueOrDefault(r.ScreenName);
                r.CanOpen = l?.CanOpen == true;
                r.CanAdd = l?.CanAdd == true && r.HasAdd;
                r.CanEdit = l?.CanEdit == true && r.HasEdit;
                r.CanDelete = l?.CanDelete == true && r.HasDelete;
            }
            return ApiResults.OfMessage(http, await service.SaveUserScreensAsync(UserInfo.Acting(http.User), employeeId, body.Custom, rows),
                                        () => Results.NoContent());
        })
        .Needs("USERS", UserAdminService.ScreensForm, ScreenAction.Edit).WithName("SaveUserScreens")
        .WithSummary("Give a user his own screens, or put him back on the screens of his role (modSecurityScreens.SaveUserScreensFor)")
        .WithDescription("A screen not sent is closed; an action the screen does not have is ignored. Refused for an administrator and " +
                         "for oneself. Audited (USER_SCREENS).")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var users = secured.MapGroup("/users").WithTags("users");

        users.MapPost("/{employeeId:int}/password", async (int employeeId, UserPasswordRequest body, HttpContext http, UserAdminService service) =>
            ApiResults.OfMessage(http, await service.SetPasswordAsync(UserInfo.Acting(http.User), employeeId, body.NewPassword ?? "",
                                                                      body.Confirm ?? "", body.MustChange != false),
                                 () => Results.NoContent()))
        .Needs("USERS", UserAdminService.UsersForm).WithName("SetUserPassword")
        .WithSummary("Set the password of another user (modSecurity.SetUserPassword)")
        .WithDescription("The password rules of the program; MustChange (default true) makes it temporary: the user changes it at his " +
                         "next login. His tokens stop working. One's own password is changed by /auth/password.")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        users.MapPost("/{employeeId:int}/unlock", async (int employeeId, HttpContext http, UserAdminService service) =>
            ApiResults.OfMessage(http, await service.UnlockAsync(UserInfo.Acting(http.User), employeeId), () => Results.NoContent()))
        .Needs("USERS", UserAdminService.UsersForm).WithName("UnlockUser")
        .WithSummary("Clear the failed logins and the lock of a user (modSecurity.UnlockUser)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var audit = secured.MapGroup("/audit-log").WithTags("Audit trail");

        audit.MapGet("", async (DateTime? from, DateTime? to, int? employeeId, string? action, string? table, string? text,
                                HttpContext http, AuditLogService service) =>
        {
            var (problem, page) = await service.ShowAsync(new AuditFilter(from, to, employeeId, action ?? "", table, text ?? ""));
            return problem.Length > 0 ? ApiResults.Refused(http, problem) : Results.Ok(new AuditLogResponse(page.Total, page.Rows));
        })
        .Needs("AUDIT_LOG", AuditLogService.Form).WithName("AuditLog")
        .WithSummary("The audit trail of a period, the latest first (frmAuditLog)")
        .WithDescription("action = ADD, EDIT, DELETE, LOGIN (the logins and logouts), DOCS (the documents) or an action code; text " +
                         "matches the record, its label or the details. At most " + AuditLogService.MaxRows + " rows; Total counts all.")
        .Produces<AuditLogResponse>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        audit.MapGet("/{logId:int}", async (int logId, AuditLogService service) =>
        {
            var (changes, details) = await service.PickAsync(logId);
            return Results.Ok(new AuditLogDetail(logId, changes, details));
        })
        .Needs("AUDIT_LOG", AuditLogService.Form).WithName("AuditLogLine")
        .WithSummary("The changed fields (old and new value) and the details of one line of the audit trail")
        .Produces<AuditLogDetail>();

        secured.MapGet("/search", async (string? kind, string? text, DateTime? from, DateTime? to, HttpContext http, SearchService service) =>
        {
            var spec = SearchService.KindOf(kind);
            var rows = await service.SearchAsync(spec.Key, text, from, to, ApiResults.English(http));
            return Results.Ok(new SearchResponse(spec.Key, spec.Headers.Select(h => ApiResults.Text(http, h)).ToArray(), rows));
        })
        .Needs("", SearchService.Form).WithTags("Search").WithName("Search")
        .WithSummary("The advanced search of products, customers, suppliers, sales or purchases (frmSearch)")
        .WithDescription("kind = PRODUCT, CUSTOMER, SUPPLIER, SALE or PURCHASE; text is contained in the code, name, phone or number " +
                         "(a number of 1 to 9 digits also matches the id); from / to limit the documents. At most " +
                         SearchService.MaxRows + " rows.")
        .Produces<SearchResponse>();
    }
}
