using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Text;
using System.Text.Json;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain;
using RetailStore.Domain.Security;

namespace RetailStore.Tests;

/// <summary>A protector for the tests: a visible mark, so a secret kept unprotected would be seen.</summary>
public sealed class TestProtector : ISecretProtector
{
    public string Protect(string plain) => "P:" + Convert.ToBase64String(Encoding.UTF8.GetBytes(plain));

    public string? Unprotect(string stored) =>
        stored.StartsWith("P:") ? Encoding.UTF8.GetString(Convert.FromBase64String(stored[2..])) : null;
}

/// <summary>Phase 8B (docs/92): TOTP and the recovery codes, two-step verification at login, the sessions of the web and the
/// API, the rules of modSecurity / modSecurityScreens in UserAdminService, the preview of the menu, and the hidden costs and
/// data scope.</summary>
public class UserAdminTests
{
    private static readonly DateTimeOffset Now = new(2026, 12, 1, 10, 0, 0, TimeSpan.Zero);

    private static AccountSecurityService Account(TestDb t) => new(t, t.Permissions, new TestProtector());

    private static UserAdminService Admin(TestDb t) => new(t, t.Permissions, t.Screens, t.Security);

    private static async Task AddUserAsync(TestDb t, int id, int role, string password = "Pass@2026", int? warehouse = null)
    {
        await using (var db = t.CreateDbContext())
        {
            db.Employees.Add(new Employees { EmployeeID = id, EmployeeName = "U" + id, Username = "user" + id, RoleID = role, WarehouseID = warehouse });
            await db.SaveChangesAsync();
        }
        Assert.Equal("", await t.Security.SetUserPasswordAsync(id, password, false, TestDb.Admin));
    }

    // ------------------------------------------------------------------ TOTP (RFC 6238 appendix B, SHA-1, 6 digits)

    [Theory]
    [InlineData(59L, "287082")]
    [InlineData(1111111109L, "081804")]
    [InlineData(1111111111L, "050471")]
    [InlineData(1234567890L, "005924")]
    [InlineData(2000000000L, "279037")]
    [InlineData(20000000000L, "353130")]
    public void Totp_gives_the_codes_of_RFC_6238(long seconds, string code)
    {
        string secret = Totp.Base32Encode(Encoding.ASCII.GetBytes("12345678901234567890"));
        Assert.Equal("GEZDGNBVGY3TQOJQGEZDGNBVGY3TQOJQ", secret);
        Assert.Equal(code, Totp.Code(secret, Totp.StepOf(DateTimeOffset.FromUnixTimeSeconds(seconds))));
    }

    [Fact]
    public void A_code_is_accepted_one_step_off_and_never_twice()
    {
        string secret = Totp.NewSecret();
        Assert.Equal(32, secret.Length);
        Assert.Equal(Totp.Base32Decode(secret), Totp.Base32Decode(Totp.Grouped(secret).ToLowerInvariant()));
        long step = Totp.StepOf(Now);
        string code = Totp.Code(secret, step);
        Assert.Equal(step, Totp.Verify(secret, code, Now, 0));
        Assert.Equal(-1, Totp.Verify(secret, code, Now, step));                            // used: never again
        Assert.Equal(step - 1, Totp.Verify(secret, Totp.Code(secret, step - 1), Now, 0));  // a phone 30 seconds late
        Assert.Equal(-1, Totp.Verify(secret, Totp.Code(secret, step - 2), Now, 0));
        Assert.Equal(-1, Totp.Verify(secret, "12345", Now, 0));
        Assert.StartsWith("otpauth://totp/RetailStore:admin?secret=" + secret, Totp.ProvisioningUri("RetailStore", "admin", secret));
    }

    [Fact]
    public void A_recovery_code_works_once_and_only_its_digest_is_kept()
    {
        var codes = RecoveryCodes.New();
        Assert.Equal(10, codes.Distinct().Count());
        Assert.All(codes, c => Assert.Matches("^[A-Z2-9]{5}-[A-Z2-9]{5}$", c));
        string stored = RecoveryCodes.Store(codes);
        Assert.DoesNotContain(codes[0], stored);
        string? left = RecoveryCodes.Use(stored, codes[3].Replace("-", "").ToLowerInvariant());
        Assert.NotNull(left);
        Assert.Equal(9, RecoveryCodes.Left(left));
        Assert.Null(RecoveryCodes.Use(left, codes[3]));
        Assert.Null(RecoveryCodes.Use(left, "AAAAA-AAAAA"));
    }

    // ------------------------------------------------------------------ two-step verification of an account

    [Fact]
    public async Task Two_step_verification_is_turned_on_by_a_code_and_asked_at_every_login()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 5, 2);
        var acc = Account(t);
        var user = new ActingUser(5, "TEST");
        Assert.Equal("", await acc.VerifyLoginAsync(5, null, "TEST", Now));       // not on: nothing asked
        var (begin, setup) = await acc.BeginSetupAsync(5);
        Assert.Equal("", begin);
        Assert.Equal(AccountSecurityService.WrongCode, (await acc.EnableAsync(user, "000000", Now)).Message);
        var (ok, codes) = await acc.EnableAsync(user, Totp.Code(setup!.Secret, Totp.StepOf(Now)), Now);
        Assert.Equal("", ok);
        Assert.Equal(10, codes.Count);
        await using (var db = t.CreateDbContext())
        {
            var e = await db.Employees.SingleAsync(x => x.EmployeeID == 5);
            Assert.StartsWith("P:", e.TwoFactorSecret);                          // kept protected
            Assert.DoesNotContain(codes[0], e.RecoveryCodes);
            Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "TWO_FACTOR_ON"));
        }
        Assert.Equal(AccountSecurityService.AlreadyOn, (await acc.BeginSetupAsync(5)).Message);
        Assert.Equal(AccountSecurityService.CodeNeeded, await acc.VerifyLoginAsync(5, "", "TEST", Now));
        // the code that turned it on was used: the next login needs the next one
        Assert.Equal(AccountSecurityService.WrongCode, await acc.VerifyLoginAsync(5, Totp.Code(setup.Secret, Totp.StepOf(Now)), "TEST", Now));
        Assert.Equal("", await acc.VerifyLoginAsync(5, Totp.Code(setup.Secret, Totp.StepOf(Now) + 1), "TEST", Now.AddSeconds(30)));
        Assert.Equal("", await acc.VerifyLoginAsync(5, codes[0], "TEST", Now));
        Assert.Equal(AccountSecurityService.WrongCode, await acc.VerifyLoginAsync(5, codes[0], "TEST", Now));
        Assert.Equal(9, (await acc.TwoFactorStateAsync(5)).RecoveryLeft);
        // off with the password and a code
        Assert.Equal(AccountSecurityService.WrongPassword, await acc.DisableAsync(user, "bad", codes[1], Now));
        Assert.Equal("", await acc.DisableAsync(user, "Pass@2026", codes[1], Now));
        Assert.False((await acc.TwoFactorStateAsync(5)).Enabled);
    }

    [Fact]
    public async Task Wrong_codes_lock_the_account_like_wrong_passwords()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 5, 2);
        var acc = Account(t);
        var (_, setup) = await acc.BeginSetupAsync(5);
        await acc.EnableAsync(new ActingUser(5, "TEST"), Totp.Code(setup!.Secret, Totp.StepOf(Now)), Now);
        for (int i = 1; i < AppData.MaxFailedLogins; i++)
        {
            Assert.Equal(AccountSecurityService.WrongCode, await acc.VerifyLoginAsync(5, "000000", "TEST", Now));
        }
        Assert.Contains("قفل", await acc.VerifyLoginAsync(5, "000000", "TEST", Now));
        Assert.Contains("مقفل", await acc.VerifyLoginAsync(5, Totp.Code(setup.Secret, Totp.StepOf(Now) + 1), "TEST", Now.AddSeconds(30)));
        await using var db = t.CreateDbContext();
        Assert.Equal(AppData.MaxFailedLogins, await db.AuditLog.CountAsync(a => a.ActionType == "TWO_FACTOR_FAILED"));
    }

    [Fact]
    public async Task The_administrator_must_keep_it_and_a_user_with_USERS_resets_it()
    {
        using var t = new TestDb();
        await t.Security.SetUserPasswordAsync(1, "Store@2026", false, TestDb.Admin);
        var acc = Account(t);
        Assert.True((await acc.TwoFactorStateAsync(1)).Required);
        var (_, setup) = await acc.BeginSetupAsync(1);
        var (_, codes) = await acc.EnableAsync(TestDb.Admin, Totp.Code(setup!.Secret, Totp.StepOf(Now)), Now);
        Assert.Equal(AccountSecurityService.AdminMustKeep, await acc.DisableAsync(TestDb.Admin, "Store@2026", codes[0], Now));
        await AddUserAsync(t, 6, 3);
        Assert.Equal(AccountSecurityService.NoUsersPermission, await acc.ResetAsync(new ActingUser(6, "TEST"), 1));
        string key = await acc.StartSessionAsync(1, "WEB", "TEST", null, null);
        await AddUserAsync(t, 7, 1);
        Assert.Equal("", await acc.ResetAsync(new ActingUser(7, "TEST"), 1));
        Assert.False((await acc.TwoFactorStateAsync(1)).Enabled);
        Assert.False(await acc.SessionAliveAsync(1, key));                          // his sessions ended
    }

    // ------------------------------------------------------------------ sessions

    [Fact]
    public async Task A_session_ends_by_its_owner_an_administrator_a_new_password_or_a_disabled_account()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 5, 3);
        await AddUserAsync(t, 6, 3);
        var acc = Account(t);
        string a = await acc.StartSessionAsync(5, "WEB", "PC1", "agent", null);
        string b = await acc.StartSessionAsync(5, "API", "PHONE", null, DateTime.Now.AddHours(1));
        Assert.True(await acc.SessionAliveAsync(5, a));
        Assert.False(await acc.SessionAliveAsync(6, a));                            // the key of another user
        Assert.False(await acc.SessionAliveAsync(5, null));
        var mine = await acc.SessionsAsync(5, a);
        Assert.Equal(2, mine.Count);
        Assert.True(mine.Single(s => s.Channel == "WEB").Current);
        int idB = mine.Single(s => s.Channel == "API").SessionID;
        Assert.Equal(AccountSecurityService.NoUsersPermission, await acc.EndSessionAsync(new ActingUser(6, "TEST"), idB));
        Assert.Equal("", await acc.EndSessionAsync(TestDb.Admin, idB));
        Assert.False(await acc.SessionAliveAsync(5, b));
        Assert.Equal(AccountSecurityService.SessionGone, await acc.EndSessionAsync(TestDb.Admin, idB));

        string c = await acc.StartSessionAsync(5, "WEB", "PC2", null, null);
        Assert.Equal("", await t.Security.ChangeOwnPasswordAsync(new ActingUser(5, "PC1"), "Pass@2026", "Pass@2027", "Pass@2027", keepSession: a));
        Assert.True(await acc.SessionAliveAsync(5, a));                             // the one that changed it stays
        Assert.False(await acc.SessionAliveAsync(5, c));

        var e = await t.Screens.LoadAsync(ScreenSpecs.Employees, 5);
        e!.IsActive = false;
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(ScreenSpecs.Employees, e, false, TestDb.Admin)).Status);
        Assert.False(await acc.SessionAliveAsync(5, a));
        await using var db = t.CreateDbContext();
        Assert.Equal("DISABLED", (await db.UserSessions.SingleAsync(s => s.SessionKey == a)).EndReason);
        Assert.True(await db.AuditLog.AnyAsync(l => l.ActionType == "SESSION_END"));
    }

    [Fact]
    public async Task An_expired_session_is_not_alive_and_the_login_history_comes_from_the_audit_trail()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 5, 3);
        var acc = Account(t);
        string k = await acc.StartSessionAsync(5, "API", "PHONE", null, DateTime.Now.AddMinutes(-1));
        Assert.False(await acc.SessionAliveAsync(5, k));
        await t.Security.LoginAsync("user5", "bad", "PC1");
        await t.Security.LoginAsync("user5", "Pass@2026", "PC1");
        await acc.LogoutAsync(new ActingUser(5, "PC1"), null);
        var history = await acc.LoginHistoryAsync(5);
        Assert.Equal(["LOGOUT", "LOGIN", "LOGIN_FAILED"], history.Select(h => h.Action));
        Assert.Equal([true, true, false], history.Select(h => h.Ok));
    }

    // ------------------------------------------------------------------ modSecurity.ValidateEmployee and the users

    [Fact]
    public async Task The_users_screen_keeps_the_rules_of_ValidateEmployee()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 5, 3);
        var s = ScreenSpecs.Employees;
        var bad = new Employees { EmployeeName = "جديد", Username = "a b", RoleID = 3 };
        Assert.Equal("اسم المستخدم 3 أحرف على الأقل وبدون مسافات.", (await t.Screens.SaveAsync(s, bad, true, TestDb.Admin)).Message);
        var me = await t.Screens.LoadAsync(s, 1);
        me!.IsActive = false;
        Assert.Equal("لا يمكنك تعطيل حسابك وأنت مسجل الدخول به.", (await t.Screens.SaveAsync(s, me, false, TestDb.Admin)).Message);
        me = await t.Screens.LoadAsync(s, 1);
        me!.RoleID = 2;
        Assert.Equal("لا يمكنك تغيير دورك بنفسك.", (await t.Screens.SaveAsync(s, me, false, TestDb.Admin)).Message);
        await AddUserAsync(t, 7, 1);
        var other = await t.Screens.LoadAsync(s, 1);
        other!.RoleID = 2;
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(s, other, false, new ActingUser(7, "TEST"))).Status);
        await using (var db = t.CreateDbContext())
        {
            db.RolePermissions.Add(new RolePermissions { RoleID = 2, PermissionKey = "USERS" });   // a manager who manages the users
            await db.SaveChangesAsync();
        }
        var last = await t.Screens.LoadAsync(s, 7);
        last!.RoleID = 2;
        Assert.Equal("يجب أن يبقى مدير نظام نشط واحد على الأقل.", (await t.Screens.SaveAsync(s, last, false, TestDb.Admin)).Message);
    }

    [Fact]
    public async Task The_programmer_never_shows_in_the_users_and_a_password_needs_USERS()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 5, 3);
        await using (var db = t.CreateDbContext())
        {
            db.Employees.Add(new Employees { EmployeeID = 9, EmployeeName = "مبرمج", Username = "dev", RoleID = 1, IsDeveloper = true });
            await db.SaveChangesAsync();
        }
        var admin = Admin(t);
        Assert.DoesNotContain(await admin.UsersAsync(1, null, true, false), u => u.EmployeeID == 9);
        Assert.DoesNotContain(await t.Screens.ListAsync(ScreenSpecs.Employees, null, true, false), r => r.Key == 9);
        Assert.Null(await admin.UserAsync(1, 9));
        Assert.Equal(UserAdminService.UserMissing, await admin.SetPasswordAsync(TestDb.Admin, 9, "Pass@2026", "Pass@2026", true));
        Assert.Equal(UserAdminService.ConfirmMismatch, await admin.SetPasswordAsync(TestDb.Admin, 5, "Pass@2026", "Pass@2027", true));
        Assert.Equal(UserAdminService.NoPasswordPermission, await admin.SetPasswordAsync(new ActingUser(5, "T"), 1, "Pass@2026", "Pass@2026", true));
        var row = (await admin.UsersAsync(1, "user5", false, false)).Single();
        Assert.Equal("ACTIVE", row.State);
        Assert.Equal("", await admin.SetPasswordAsync(TestDb.Admin, 5, "Temp@2026", "Temp@2026", true));
        Assert.Equal("TEMPORARY", (await admin.UsersAsync(1, "user5", false, false)).Single().State);
    }

    // ------------------------------------------------------------------ roles and the screens of a user

    [Fact]
    public async Task Role_permissions_follow_SaveRolePermissions_and_are_audited()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 5, 3);
        var admin = Admin(t);
        Assert.Equal(UserAdminService.AdminRoleFixed, await admin.SaveRolePermissionsAsync(TestDb.Admin, 1, []));
        Assert.Equal(UserAdminService.NoRolesPermission, await admin.SaveRolePermissionsAsync(new ActingUser(5, "T"), 3, []));
        Assert.Equal(UserAdminService.ChooseRole, await admin.SaveRolePermissionsAsync(TestDb.Admin, 99, []));
        Assert.Equal("", await admin.SaveRolePermissionsAsync(TestDb.Admin, 3, ["SALES_POS", "PRODUCTS", "NOT_A_KEY"]));
        var lines = await admin.RolePermissionsAsync(3, false);
        Assert.Equal(["PRODUCTS", "SALES_POS"], lines.Where(l => l.Granted).Select(l => l.PermissionKey).Order());
        var menu = await admin.PreviewMenuAsync(5);
        Assert.Contains(menu.SelectMany(s => s.Links), l => l.Route == "products");
        Assert.DoesNotContain(menu.SelectMany(s => s.Links), l => l.Route == "users");
        var preview = await admin.PreviewMenuAsync(0, roleId: 3, roleKeys: new HashSet<string> { "USERS" });
        Assert.Contains(preview.SelectMany(s => s.Links), l => l.Route == "roles");
        await using var db = t.CreateDbContext();
        Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "ROLE_PERMISSIONS" && a.RecordID == "3"));

        var created = await admin.CreateRoleAsync(TestDb.Admin, new RoleInput("STORE_KEEPER", "أمين مخزن", "Store keeper", null, 3));
        Assert.Equal(SaveStatus.Saved, created.Status);
        Assert.Equal(2, (await admin.RolePermissionsAsync(created.Key, false)).Count(l => l.Granted));
        Assert.Equal(UserAdminService.RoleCodeUsed, (await admin.CreateRoleAsync(TestDb.Admin, new RoleInput("STORE_KEEPER", "آخر", null, null))).Message);
        Assert.Equal(UserAdminService.RoleCodeRule, (await admin.CreateRoleAsync(TestDb.Admin, new RoleInput("x", "آخر", null, null))).Message);
    }

    [Fact]
    public async Task The_screens_of_a_user_follow_UserScreenLineChanged_and_SaveUserScreens()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 5, 3);
        await AddUserAsync(t, 6, 2);
        var admin = Admin(t);
        var lines = await admin.UserScreensAsync(5, fromRole: true, false);
        var products = lines.Single(l => l.ScreenName == "frmProducts");
        var (closed, _) = UserAdminService.Change(products with { CanOpen = true, CanEdit = true }, "CanOpen", false);
        Assert.False(closed.CanEdit);
        var noAdd = lines.First(l => !l.HasAdd);
        Assert.StartsWith("هذا الإجراء غير موجود في شاشة", UserAdminService.Change(noAdd, "CanAdd", true).Message);
        var (opened, _) = UserAdminService.Change(products with { CanOpen = false }, "CanEdit", true);
        Assert.True(opened.CanOpen);

        Assert.Equal(UserAdminService.AdminAllScreens, await admin.SaveUserScreensAsync(TestDb.Admin, 1, true, lines));
        Assert.Equal(UserAdminService.NoUsersPermission, await admin.SaveUserScreensAsync(new ActingUser(6, "T"), 5, true, lines));
        await using (var db = t.CreateDbContext())
        {
            db.RolePermissions.Add(new RolePermissions { RoleID = 2, PermissionKey = "USERS" });
            await db.SaveChangesAsync();
        }
        Assert.Equal(UserAdminService.NotOwnPermissions, await admin.SaveUserScreensAsync(new ActingUser(6, "T"), 6, true, lines));
        var none = lines.Select(l => l with { CanOpen = false }).ToList();
        Assert.Equal(UserAdminService.OneScreenAtLeast, await admin.SaveUserScreensAsync(TestDb.Admin, 5, true, none));
        var only = none.Select(l => l.ScreenName == "frmProducts" ? l with { CanOpen = true, CanAdd = true, CanDelete = true } : l).ToList();
        Assert.Equal("", await admin.SaveUserScreensAsync(TestDb.Admin, 5, true, only));
        Assert.True(await admin.UsesCustomScreensAsync(5));
        Assert.Equal(["products"], (await admin.PreviewMenuAsync(5)).SelectMany(s => s.Links).Select(l => l.Route));
        Assert.True(await t.Permissions.CanOpenScreenAsync(5, "frmProducts"));
        Assert.False(await t.Permissions.CanOpenScreenAsync(5, "frmPOS"));
        await using (var db = t.CreateDbContext())
        {
            var row = await db.UserScreens.SingleAsync(u => u.EmployeeID == 5 && u.ScreenName == "frmProducts");
            Assert.Equal(1, await db.UserScreens.CountAsync(u => u.EmployeeID == 5 && u.CanOpen));
            Assert.True(row.CanAdd);
            var audit = await db.AuditLog.SingleAsync(a => a.ActionType == "USER_SCREENS");
            Assert.True(await db.AuditChanges.AnyAsync(c => c.LogID == audit.LogID && c.FieldName == "frmProducts"));
        }
        Assert.Equal("", await admin.SaveUserScreensAsync(TestDb.Admin, 5, false, []));      // back to his role
        Assert.False(await admin.UsesCustomScreensAsync(5));
    }

    // ------------------------------------------------------------------ hidden figures and the data scope

    [Fact]
    public async Task Without_VIEW_COST_the_costs_are_hidden_and_without_ALL_WAREHOUSES_only_his_warehouse_shows()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 5, 3, warehouse: 1);
        Assert.Equal(SensitiveData.Scope.Everything, await t.Permissions.ScopeAsync(1));
        var scope = await t.Permissions.ScopeAsync(5);
        Assert.False(scope.Cost);
        Assert.False(scope.Profit);
        Assert.Equal(1, scope.Warehouse);
        Assert.Equal(1, scope.Clamp(7));
        Assert.True(scope.Hides("C"));
        var hidden = await t.Screens.HiddenFieldsAsync(ScreenSpecs.Products, 5);
        Assert.Contains("PurchasePrice", hidden);
        Assert.Contains("AverageCost", hidden);
        Assert.Empty(await t.Screens.HiddenFieldsAsync(ScreenSpecs.Products, 1));
        var json = RecordJson.ToJson(ScreenSpecs.Products, new Products { ProductName = "x", PurchasePrice = 6 }, hidden);
        Assert.False(json.ContainsKey("PurchasePrice"));
        await using (var db = t.CreateDbContext())
        {
            db.RolePermissions.Add(new RolePermissions { RoleID = 3, PermissionKey = SensitiveData.ViewCost });
            db.RolePermissions.Add(new RolePermissions { RoleID = 3, PermissionKey = SensitiveData.AllWarehouses });
            await db.SaveChangesAsync();
        }
        scope = await t.Permissions.ScopeAsync(5);
        Assert.True(scope.Cost);
        Assert.Null(scope.Warehouse);
    }

    [Fact]
    public void The_new_permissions_are_given_to_the_administrator_and_the_manager_only()
    {
        using var t = new TestDb();
        using var db = t.CreateDbContext();
        foreach (var key in new[] { SensitiveData.ViewCost, SensitiveData.ViewProfit, SensitiveData.AllWarehouses })
        {
            Assert.True(db.Permissions.Any(p => p.PermissionKey == key), key);
            Assert.Equal([1, 2], db.RolePermissions.Where(r => r.PermissionKey == key).Select(r => r.RoleID).OrderBy(x => x).ToList());
        }
    }

    // ------------------------------------------------------------------ the API

    private static async Task<string> CodeOf(HttpResponseMessage r) =>
        (await r.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("code").GetString() ?? "";

    [Fact]
    public async Task A_token_needs_the_code_of_a_user_with_two_step_verification_and_dies_with_its_session()
    {
        using var host = new ApiHost();
        var admin = await host.AdminAsync();
        await AddUserAsync(host.Db, 5, 2);
        var acc = new AccountSecurityService(host.Db, host.Db.Permissions, new TestProtector());
        // turned on directly in the database: the protector of the site is not the one of the tests
        string secret = Totp.NewSecret();
        await using (var db = host.Db.CreateDbContext())
        {
            var e = await db.Employees.SingleAsync(x => x.EmployeeID == 5);
            e.TwoFactorEnabled = true;
            e.RecoveryCodes = RecoveryCodes.Store(["AAAAA-BBBBB"]);
            await db.SaveChangesAsync();
        }
        var anonymous = host.CreateClient();
        var noCode = await anonymous.PostAsJsonAsync("/api/v1/auth/token", new { username = "user5", password = "Pass@2026" });
        Assert.Equal(HttpStatusCode.Unauthorized, noCode.StatusCode);
        Assert.Equal("two_factor_required", await CodeOf(noCode));
        var wrong = await anonymous.PostAsJsonAsync("/api/v1/auth/token", new { username = "user5", password = "Pass@2026", code = "123456" });
        Assert.Equal("two_factor_failed", await CodeOf(wrong));
        var ok = await anonymous.PostAsJsonAsync("/api/v1/auth/token", new { username = "user5", password = "Pass@2026", code = "aaaaabbbbb" });
        Assert.Equal(HttpStatusCode.OK, ok.StatusCode);
        var user = host.CreateClient();
        user.DefaultRequestHeaders.Authorization =
            new AuthenticationHeaderValue("Bearer", (await ok.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("accessToken").GetString());
        var two = await (await user.GetAsync("/api/v1/me/two-factor")).Content.ReadFromJsonAsync<JsonElement>();
        Assert.True(two.GetProperty("enabled").GetBoolean());
        var mine = await (await user.GetAsync("/api/v1/me/sessions")).Content.ReadFromJsonAsync<JsonElement>();
        int id = mine.EnumerateArray().Single(s => s.GetProperty("current").GetBoolean()).GetProperty("sessionID").GetInt32();

        // the administrator sees every session and ends it: the token stops at once
        var all = await (await admin.GetAsync("/api/v1/sessions")).Content.ReadFromJsonAsync<JsonElement>();
        Assert.Contains(all.EnumerateArray(), s => s.GetProperty("sessionID").GetInt32() == id);
        Assert.Equal(HttpStatusCode.NoContent, (await admin.DeleteAsync($"/api/v1/sessions/{id}")).StatusCode);
        Assert.Equal(HttpStatusCode.Unauthorized, (await user.GetAsync("/api/v1/me")).StatusCode);
        Assert.False(await acc.SessionAliveAsync(5, "x"));
    }

    [Fact]
    public async Task The_users_and_roles_of_the_API_need_USERS_and_never_show_a_password()
    {
        using var host = new ApiHost();
        var admin = await host.AdminAsync();
        await AddUserAsync(host.Db, 5, 3);
        var cashier = await host.ClientAsync("user5", "Pass@2026");
        Assert.Equal(HttpStatusCode.Forbidden, (await cashier.GetAsync("/api/v1/users")).StatusCode);
        Assert.Equal(HttpStatusCode.Forbidden, (await cashier.GetAsync("/api/v1/roles")).StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await cashier.GetAsync("/api/v1/me/logins")).StatusCode);    // his own

        var list = await (await admin.GetAsync("/api/v1/users")).Content.ReadAsStringAsync();
        Assert.DoesNotContain("PasswordHash", list);
        Assert.DoesNotContain("TwoFactorSecret", list);
        Assert.Contains("user5", list);
        var put = await admin.PutAsJsonAsync("/api/v1/roles/3/permissions", new { keys = new[] { "SALES_POS", "USERS" } });
        Assert.Equal(HttpStatusCode.NoContent, put.StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await cashier.GetAsync("/api/v1/roles")).StatusCode);         // the new permission works at once
        var fixedRole = await admin.PutAsJsonAsync("/api/v1/roles/1/permissions", new { keys = Array.Empty<string>() });
        Assert.Equal(HttpStatusCode.UnprocessableEntity, fixedRole.StatusCode);
        var preview = await (await admin.GetAsync("/api/v1/roles/3/menu-preview")).Content.ReadAsStringAsync();
        Assert.Contains("\"users\"", preview);
        var pwd = await admin.PostAsJsonAsync("/api/v1/users/5/password", new { newPassword = "Next@2026", confirmPassword = "Next@2026" });
        Assert.Equal(HttpStatusCode.NoContent, pwd.StatusCode);
        Assert.Equal(HttpStatusCode.Unauthorized, (await cashier.GetAsync("/api/v1/me")).StatusCode);  // his token ended
    }
}
