using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>Users, roles, screen permissions, the settings, the audit trail and the search on the web (plan 8, batch 8I, docs/106):
/// the rules of modSecurity, modSecurityScreens, modForms (ValidateEmployee / ValidateSettings), modAudit and modSearch.</summary>
public class UserAdminTests
{
    private static UserAdminService Admin(TestDb t) => new(t, t.Permissions, t.Security);

    /// <summary>A user added through the users screen, as frmUsers adds him.</summary>
    private static async Task<int> AddUserAsync(TestDb t, string username, int roleId)
    {
        var e = await t.Screens.NewAsync(ScreenSpecs.Users);
        e.EmployeeName = "TEST " + username;
        e.Username = username;
        e.RoleID = roleId;
        e.IsActive = true;
        var r = await t.Screens.SaveAsync(ScreenSpecs.Users, e, true, TestDb.Admin);
        Assert.True(r.Status == SaveStatus.Saved, r.Message);
        return r.Key;
    }

    [Fact]
    public async Task A_user_is_refused_as_in_ValidateEmployee()
    {
        using var t = new TestDb();
        var e = await t.Screens.NewAsync(ScreenSpecs.Users);
        (e.EmployeeName, e.Username, e.RoleID) = ("TEST", "a b", 3);
        var r = await t.Screens.SaveAsync(ScreenSpecs.Users, e, true, TestDb.Admin);
        Assert.Equal(("اسم المستخدم 3 أحرف على الأقل وبدون مسافات.", "Username"), (r.Message, r.Field));

        var me = (await t.Screens.LoadAsync(ScreenSpecs.Users, TestDb.Admin.EmployeeID))!;
        me.IsActive = false;
        Assert.Equal("لا يمكنك تعطيل حسابك وأنت مسجل الدخول به.", (await t.Screens.SaveAsync(ScreenSpecs.Users, me, false, TestDb.Admin)).Message);
        me = (await t.Screens.LoadAsync(ScreenSpecs.Users, TestDb.Admin.EmployeeID))!;
        me.RoleID = 2;
        Assert.Equal("لا يمكنك تغيير دورك بنفسك.", (await t.Screens.SaveAsync(ScreenSpecs.Users, me, false, TestDb.Admin)).Message);

        // a manager given USERS takes the only active administrator away: refused (the programmer does not count)
        Assert.Equal("", await Admin(t).SaveRolePermissionsAsync(TestDb.Admin, 2, ["USERS"]));
        int manager = await AddUserAsync(t, "test_manager", 2);
        me = (await t.Screens.LoadAsync(ScreenSpecs.Users, TestDb.Admin.EmployeeID))!;
        me.IsActive = false;
        Assert.Equal("يجب أن يبقى مدير نظام نشط واحد على الأقل.",
                     (await t.Screens.SaveAsync(ScreenSpecs.Users, me, false, new ActingUser(manager, "TEST"))).Message);
        await AddUserAsync(t, "test_admin2", 1);                                // a second administrator: now allowed
        me = (await t.Screens.LoadAsync(ScreenSpecs.Users, TestDb.Admin.EmployeeID))!;
        me.IsActive = false;
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(ScreenSpecs.Users, me, false, new ActingUser(manager, "TEST"))).Status);
    }

    [Fact]
    public async Task The_programmer_is_never_listed_and_a_user_is_never_deleted()
    {
        using var t = new TestDb();
        await using (var db = t.CreateDbContext())
        {
            db.Employees.Add(new Employees { EmployeeName = "TEST DEV", Username = "test_dev", RoleID = 1, IsActive = true, IsDeveloper = true });
            await db.SaveChangesAsync();
        }
        var rows = await t.Screens.ListAsync(ScreenSpecs.Users, "", true, false);
        Assert.DoesNotContain(rows, r => r.Cells.Contains("test_dev"));
        Assert.False(ScreenSpecs.Users.AllowDelete);
        Assert.DoesNotContain(await Admin(t).ScreenUsersAsync(false), u => u.Username == "test_dev");
    }

    [Fact]
    public async Task Role_permissions_are_saved_as_in_SaveRolePermissions()
    {
        using var t = new TestDb();
        var s = Admin(t);
        Assert.Equal("دور مدير النظام يملك كل الصلاحيات دائمًا.", await s.SaveRolePermissionsAsync(TestDb.Admin, 1, ["SALES_POS"]));
        Assert.Equal("اختر الدور.", await s.SaveRolePermissionsAsync(TestDb.Admin, 99, ["SALES_POS"]));
        Assert.Equal("", await s.SaveRolePermissionsAsync(TestDb.Admin, 3, ["SALES_POS", "CUSTOMERS"]));
        var granted = (await s.RolePermissionsAsync(3, false)).Where(p => p.Granted).Select(p => p.PermissionKey).OrderBy(k => k);
        Assert.Equal(["CUSTOMERS", "SALES_POS"], granted);
        await using var db = t.CreateDbContext();
        Assert.Equal(1, await db.AuditLog.CountAsync(l => l.ActionType == "ROLE_PERMISSIONS"));

        // a cashier has no USERS: refused before anything
        int cashier = await AddUserAsync(t, "test_cashier", 3);
        Assert.NotEqual("", await s.SaveRolePermissionsAsync(new ActingUser(cashier, "TEST"), 2, ["SALES_POS"]));
    }

    [Fact]
    public async Task Own_screens_are_saved_as_in_SaveUserScreensFor()
    {
        using var t = new TestDb();
        var s = Admin(t);
        int cashier = await AddUserAsync(t, "test_cashier", 3);
        Assert.Equal("مدير النظام يفتح كل الشاشات بكل الصلاحيات دائمًا.",
                     await s.SaveUserScreensAsync(TestDb.Admin, TestDb.Admin.EmployeeID, true, []));
        Assert.Equal("اختر المستخدم.", await s.SaveUserScreensAsync(TestDb.Admin, 999, true, []));

        var rows = await s.UserScreensAsync(cashier, true, false);          // from his role
        Assert.Contains(rows, r => r.CanOpen);
        UserAdminService.SetAll(rows, false);
        Assert.Equal("اختر شاشة واحدة على الأقل، أو ألغِ «صلاحيات شاشات خاصة».", await s.SaveUserScreensAsync(TestDb.Admin, cashier, true, rows));

        var pos = rows.First(r => r.ScreenName == "frmPOS");
        Assert.Equal("", UserAdminService.LineChanged(pos, "CanOpen", true));
        var search = rows.First(r => r.ScreenName == "frmSearch");
        Assert.Equal("هذا الإجراء غير موجود في شاشة «البحث».", UserAdminService.LineChanged(search, "CanAdd", true));
        Assert.Equal("", await s.SaveUserScreensAsync(TestDb.Admin, cashier, true, rows));
        Assert.True(await s.UsesCustomScreensAsync(cashier));
        Assert.True(await t.Permissions.CanOpenScreenAsync(cashier, "frmPOS"));
        Assert.False(await t.Permissions.CanOpenScreenAsync(cashier, "frmCustomers"));

        Assert.Equal("", await s.SaveUserScreensAsync(TestDb.Admin, cashier, false, rows));      // back on his role
        Assert.False(await s.UsesCustomScreensAsync(cashier));
        await using var db = t.CreateDbContext();
        Assert.Empty(await db.UserScreens.Where(u => u.EmployeeID == cashier).ToListAsync());
        Assert.Equal(2, await db.AuditLog.CountAsync(l => l.ActionType == "USER_SCREENS"));
    }

    [Fact]
    public async Task A_password_is_set_and_a_user_unlocked()
    {
        using var t = new TestDb();
        var s = Admin(t);
        int cashier = await AddUserAsync(t, "test_cashier", 3);
        Assert.Equal("تأكيد كلمة المرور لا يطابق كلمة المرور الجديدة.", await s.SetPasswordAsync(TestDb.Admin, cashier, "Abc12345", "x", true));
        Assert.Equal("المستخدم غير موجود.", await s.SetPasswordAsync(TestDb.Admin, 999, "Abc12345", "Abc12345", true));
        Assert.Equal("", await s.SetPasswordAsync(TestDb.Admin, cashier, "Abc12345", "Abc12345", true));
        await using (var db = t.CreateDbContext())
        {
            var e = await db.Employees.SingleAsync(x => x.EmployeeID == cashier);
            Assert.NotNull(e.PasswordHash);
            Assert.True(e.MustChangePassword);
            Assert.Equal("كلمة مرور مؤقتة: سيُطلب تغييرها عند الدخول.", UserAdminService.PasswordState(e, false, DateTime.Now));
            e.LockedUntil = DateTime.Now.AddMinutes(10);
            e.FailedLoginCount = 5;
            await db.SaveChangesAsync();
        }
        Assert.Equal("لا تملك صلاحية تعيين كلمات المرور.",
                     await s.SetPasswordAsync(new ActingUser(cashier, "TEST"), TestDb.Admin.EmployeeID, "Abc12345", "Abc12345", true));
        Assert.Equal("", await s.UnlockAsync(TestDb.Admin, cashier));
        await using var check = t.CreateDbContext();
        var u = await check.Employees.SingleAsync(x => x.EmployeeID == cashier);
        Assert.Null(u.LockedUntil);
        Assert.Equal(0, u.FailedLoginCount);
        Assert.Equal(1, await check.AuditLog.CountAsync(l => l.ActionType == "USER_UNLOCK"));
    }

    [Fact]
    public async Task The_settings_follow_ValidateSettings()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.Settings;
        // the fields the administrator may not change keep their value (SettingsScreenLoad locks them; Access changes the country)
        var state = await t.Screens.StateAsync(spec, (await t.Screens.LoadAsync(spec, 1))!, false, TestDb.Admin);
        Assert.Superset(new HashSet<string> { "StoreName", "StoreNameEn", "AllowAdminCompanyName", "CountryCode" }, state.LockedFields.ToHashSet());
        var s = (await t.Screens.LoadAsync(spec, 1))!;
        (s.StoreName, s.AllowAdminCompanyName, s.CountryCode, s.VATNumber) = ("TEST", true, "EG", "123");
        var r = await t.Screens.SaveAsync(spec, s, false, TestDb.Admin);
        Assert.Equal(("الرقم الضريبي في السعودية 15 رقمًا ويبدأ وينتهي بالرقم 3.", "VATNumber"), (r.Message, r.Field));

        s = (await t.Screens.LoadAsync(spec, 1))!;
        (s.StoreName, s.VATRate) = ("TEST", 0.1m);
        r = await t.Screens.SaveAsync(spec, s, false, TestDb.Admin);
        Assert.Equal(SaveStatus.NeedsConfirmation, r.Status);
        Assert.Equal("لم يُدخل الرقم الضريبي، ولن تكون الفواتير فواتير ضريبية نظامية.\n" + "هل تريد الحفظ على أي حال؟\n" +
                     "نسبة الضريبة ليست 15% المعمول بها في السعودية. هل أنت متأكد؟", r.Message);
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, s, false, TestDb.Admin, confirmed: true)).Status);
        await using var db = t.CreateDbContext();
        var saved = await db.Settings.SingleAsync();
        Assert.Equal((0.1m, "اسم المحل", "SA"), (saved.VATRate, saved.StoreName, saved.CountryCode));

        // the programmer changes the shop name
        db.Employees.Add(new Employees { EmployeeName = "TEST DEV", Username = "test_dev", RoleID = 1, IsActive = true, IsDeveloper = true });
        await db.SaveChangesAsync();
        int dev = db.Employees.Single(e => e.Username == "test_dev").EmployeeID;
        s = (await t.Screens.LoadAsync(spec, 1))!;
        s.StoreName = "TEST";
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, s, false, new ActingUser(dev, "TEST"), confirmed: true)).Status);
        await using var check = t.CreateDbContext();
        Assert.Equal("TEST", (await check.Settings.SingleAsync()).StoreName);
    }

    [Fact]
    public async Task The_audit_trail_and_the_search_read_as_in_access()
    {
        using var t = new TestDb();
        await AddUserAsync(t, "test_cashier", 3);
        var audit = new AuditLogService(t);
        Assert.Equal("أدخل تاريخ البداية وتاريخ النهاية.", (await audit.ShowAsync(new AuditFilter(null, DateTime.Today))).Problem);
        var (problem, page) = await audit.ShowAsync(new AuditFilter(DateTime.Today, DateTime.Today, Action: "ADD", Table: "Employees"));
        Assert.Equal("", problem);
        Assert.Equal(1, page.Total);
        var (changes, _) = await audit.PickAsync(page.Rows[0].LogID);
        Assert.NotEmpty(changes);
        Assert.Equal("1 عملية", AuditLogService.CountText(1));

        var search = new SearchService(t);
        var rows = await search.SearchAsync("CUSTOMER", "", null, null, false);
        Assert.NotEmpty(rows);
        Assert.Empty(await search.SearchAsync("CUSTOMER", "TEST لا يوجد", null, null, false));
        Assert.Equal("3 نتيجة", SearchService.CountText(3));
    }
}
