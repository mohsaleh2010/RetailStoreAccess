using System.ComponentModel;
using RetailStore.Data.Services;
using RetailStore.Domain.Navigation;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

public sealed record SetPasswordRequest(string NewPassword, string ConfirmPassword,
    [property: Description("The user changes it at his next login (default true)")] bool? MustChangePassword);

public sealed record RolePermissionsRequest([property: Description("Every permission key the role has after the save")] string[] Keys);

public sealed record UserScreensRequest(
    [property: Description("The user works with his own screens instead of his role (Employees.CustomScreens)")] bool Custom,
    ScreenLine[] Lines);

public sealed record TwoFactorStateResponse(bool Enabled, bool Required, int RecoveryLeft);

/// <summary>The permissions module and the account security in the API (docs/92): the users (the data screen frmUsers, their
/// password, lock, two-step verification, sessions and logins), the roles and their permissions (frmRoles), the screens of a
/// user (frmUserScreens), the preview of a menu, and the user's own sessions and logins. The same services as the web pages,
/// so the same rules, messages and audit trail as modSecurity / modSecurityScreens.</summary>
public static class UsersApi
{
    private static IResult Empty(HttpContext http, string problem) =>
        problem.Length == 0 ? Results.NoContent() : ApiResults.Refused(http, problem);

    private static IResult Menu(HttpContext http, IReadOnlyList<NavSection> menu) =>
        Results.Ok(menu.Select(s => new NavSection(s.Key, ApiResults.Text(http, s.Caption), s.Icon,
            s.Links.Select(l => l with { Caption = ApiResults.Text(http, l.Caption) }).ToList())).ToList());

    public static void Map(RouteGroupBuilder secured)
    {
        var users = secured.MapGroup("/users").WithTags("users");

        users.MapPost("/{id:int}/password", async (int id, SetPasswordRequest body, HttpContext http, UserAdminService admin) =>
            Empty(http, await admin.SetPasswordAsync(UserInfo.Acting(http.User), id, body.NewPassword ?? "", body.ConfirmPassword ?? "",
                                                     body.MustChangePassword ?? true)))
        .Needs("USERS", UserAdminService.UsersForm, ScreenAction.Edit).WithName("SetUserPassword")
        .WithSummary("Set the password of a user (modSecurity.SetUserPassword): his sessions and tokens end")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        users.MapPost("/{id:int}/unlock", async (int id, HttpContext http, UserAdminService admin) =>
            Empty(http, await admin.UnlockAsync(UserInfo.Acting(http.User), id)))
        .Needs("USERS", UserAdminService.UsersForm, ScreenAction.Edit).WithName("UnlockUser")
        .WithSummary("Unlock a user locked by wrong passwords (modSecurityScreens.UnlockUser)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        users.MapDelete("/{id:int}/two-factor", async (int id, HttpContext http, AccountSecurityService sessions) =>
            Empty(http, await sessions.ResetAsync(UserInfo.Acting(http.User), id)))
        .Needs("USERS", UserAdminService.UsersForm, ScreenAction.Edit).WithName("ResetUserTwoFactor")
        .WithSummary("Reset the two-step verification of a user who lost his phone and his codes: his sessions end")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        users.MapGet("/{id:int}/sessions", async (int id, HttpContext http, AccountSecurityService sessions) =>
            Results.Ok(await sessions.SessionsAsync(id, UserInfo.SessionKey(http.User))))
        .Needs("USERS", UserAdminService.UsersForm).WithName("UserSessions")
        .WithSummary("The open sessions of a user (web and API)").Produces<List<SessionRow>>();

        users.MapGet("/{id:int}/logins", async (int id, AccountSecurityService sessions, int? take) =>
            Results.Ok(await sessions.LoginHistoryAsync(id, Math.Clamp(take ?? 50, 1, 500))))
        .Needs("USERS", UserAdminService.UsersForm).WithName("UserLogins")
        .WithSummary("The logins of a user from the audit trail, newest first").Produces<List<LoginRow>>();

        users.MapGet("/{id:int}/screens", async (int id, HttpContext http, UserAdminService admin) =>
        {
            bool custom = await admin.UsesCustomScreensAsync(id);
            return Results.Ok(new UserScreensRequest(custom, (await admin.UserScreensAsync(id, !custom, ApiResults.English(http))).ToArray()));
        })
        .Needs("USERS", UserAdminService.UserScreensForm).WithName("UserScreens")
        .WithSummary("The screens of a user and what he may do in each (modSecurityScreens.FillUserScreens)")
        .Produces<UserScreensRequest>();

        users.MapPut("/{id:int}/screens", async (int id, UserScreensRequest body, HttpContext http, UserAdminService admin) =>
            Empty(http, await admin.SaveUserScreensAsync(UserInfo.Acting(http.User), id, body.Custom, body.Lines ?? [])))
        .Needs("USERS", UserAdminService.UserScreensForm, ScreenAction.Edit).WithName("SaveUserScreens")
        .WithSummary("Save the screens of a user (modSecurityScreens.SaveUserScreens), audited USER_SCREENS")
        .WithDescription("Custom = false: the user goes back to the permissions of his role. An action is kept only on an open screen " +
                         "that has it; never for an administrator, never for oneself, one screen at least.")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        users.MapGet("/{id:int}/menu-preview", async (int id, HttpContext http, UserAdminService admin) =>
            Menu(http, await admin.PreviewMenuAsync(id)))
        .Needs("USERS", UserAdminService.UsersForm).WithName("UserMenuPreview")
        .WithSummary("The side menu the user sees with his permissions as saved").Produces<List<NavSection>>();

        // ------------------------------------------------------------------ roles
        var roles = secured.MapGroup("/roles").WithTags("users");

        roles.MapGet("", async (HttpContext http, UserAdminService admin) => Results.Ok(await admin.RolesAsync(ApiResults.English(http))))
        .Needs("USERS", UserAdminService.RolesForm).WithName("ListRoles")
        .WithSummary("The roles with their active users").Produces<List<RoleRow>>();

        roles.MapPost("", async (RoleInput body, HttpContext http, UserAdminService admin) =>
        {
            var r = await admin.CreateRoleAsync(UserInfo.Acting(http.User), body);
            return r.Status == SaveStatus.Saved
                ? Results.Created(ApiEndpoints.Prefix + "/roles/" + r.Key, new CreatedId(r.Key, ApiResults.Text(http, r.Message)))
                : ApiResults.Refused(http, r.Message, r.Field);
        })
        .Needs("USERS", UserAdminService.RolesForm, ScreenAction.Edit).WithName("CreateRole")
        .WithSummary("A new role, its permissions copied from another role when CopyFromRoleID is given")
        .Produces<CreatedId>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        roles.MapGet("/{id:int}/permissions", async (int id, HttpContext http, UserAdminService admin) =>
            Results.Ok(await admin.RolePermissionsAsync(id, ApiResults.English(http))))
        .Needs("USERS", UserAdminService.RolesForm).WithName("RolePermissions")
        .WithSummary("Every permission and whether the role has it (modSecurityScreens.RolePicked)").Produces<List<PermissionLine>>();

        roles.MapPut("/{id:int}/permissions", async (int id, RolePermissionsRequest body, HttpContext http, UserAdminService admin) =>
            Empty(http, await admin.SaveRolePermissionsAsync(UserInfo.Acting(http.User), id, body.Keys ?? [])))
        .Needs("USERS", UserAdminService.RolesForm, ScreenAction.Edit).WithName("SaveRolePermissions")
        .WithSummary("Replace the permissions of a role (modSecurityScreens.SaveRolePermissions), audited ROLE_PERMISSIONS")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        roles.MapGet("/{id:int}/menu-preview", async (int id, HttpContext http, UserAdminService admin) =>
            Menu(http, await admin.PreviewMenuAsync(0, roleId: id)))
        .Needs("USERS", UserAdminService.RolesForm).WithName("RoleMenuPreview")
        .WithSummary("The side menu the users of a role see (without screens of their own)").Produces<List<NavSection>>();

        // ------------------------------------------------------------------ sessions of every user
        secured.MapGet("/sessions", async (HttpContext http, AccountSecurityService sessions) =>
            Results.Ok(await sessions.SessionsAsync(0, UserInfo.SessionKey(http.User))))
        .WithTags("users").Needs("USERS", UserAdminService.UsersForm).WithName("ListSessions")
        .WithSummary("Every open session of every user (web and API), newest activity first").Produces<List<SessionRow>>();

        secured.MapDelete("/sessions/{id:int}", async (int id, HttpContext http, AccountSecurityService sessions) =>
            Empty(http, await sessions.EndSessionAsync(UserInfo.Acting(http.User), id)))
        .WithTags("users").Needs("USERS", UserAdminService.UsersForm).WithName("EndSession")
        .WithSummary("End a session of any user: its token or browser stops at once (audited SESSION_END)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        // ------------------------------------------------------------------ the user's own account
        var me = secured.MapGroup("").WithTags("RetailStore");

        me.MapGet("/me/sessions", async (HttpContext http, AccountSecurityService sessions) =>
            Results.Ok(await sessions.SessionsAsync(UserInfo.EmployeeId(http.User), UserInfo.SessionKey(http.User))))
        .WithName("MySessions").WithSummary("The user's own open sessions; Current = the session of this token")
        .Produces<List<SessionRow>>();

        me.MapDelete("/me/sessions/{id:int}", async (int id, HttpContext http, AccountSecurityService sessions) =>
        {
            int self = UserInfo.EmployeeId(http.User);
            var mine = await sessions.SessionsAsync(self, null);
            return mine.Any(s => s.SessionID == id)
                ? Empty(http, await sessions.EndSessionAsync(UserInfo.Acting(http.User), id))
                : ApiResults.Refused(http, AccountSecurityService.SessionGone);
        })
        .WithName("EndMySession").WithSummary("End one of the user's own sessions")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        me.MapGet("/me/logins", async (HttpContext http, AccountSecurityService sessions) =>
            Results.Ok(await sessions.LoginHistoryAsync(UserInfo.EmployeeId(http.User), 50)))
        .WithName("MyLogins").WithSummary("The user's own logins from the audit trail, newest first").Produces<List<LoginRow>>();

        me.MapGet("/me/two-factor", async (HttpContext http, AccountSecurityService sessions) =>
        {
            var s = await sessions.TwoFactorStateAsync(UserInfo.EmployeeId(http.User));
            return Results.Ok(new TwoFactorStateResponse(s.Enabled, s.Required, s.RecoveryLeft));
        })
        .WithName("MyTwoFactor").WithSummary("Whether two-step verification is on for the user (it is set up on the web: /account/security)")
        .Produces<TwoFactorStateResponse>();
    }
}
