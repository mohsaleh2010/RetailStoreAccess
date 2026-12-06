"""Plan 8, batch 8I (docs/106-Web-Users-Settings.md): users, roles, screen permissions, the audit trail, the search and the settings
on the web.
  * UserAdminService answers with the messages of modSecurityScreens / modSecurity, in their order (SaveRolePermissions,
    SaveUserScreensFor, SaveChangedPassword, UnlockUser, UserCurrent, UserScreenLineChanged);
  * DataScreenRules follows modSecurity.ValidateEmployee and modForms.ValidateSettings / SettingsScreenLoad, in their order;
  * AuditLogService and SearchService speak as modAudit and the search screen (forms.SEARCH_KINDS);
  * frmUsers (no delete) and frmSettings (one row) are data screens of the web; the developer is never listed;
  * the pages start with PageHeader, check the Access form, and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/UserAdminTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

from test_currency import proc  # noqa: E402
from test_web_cheques import method  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SERVICES = "web/src/RetailStore.Data/Services/"
ADMIN = SERVICES + "UserAdminService.cs"
RULES = SERVICES + "DataScreenRules.cs"
PAGES = "web/src/RetailStore.UI/Pages/"
SECURITY = "src/vba/modSecurity.bas"
SCREENS = "src/vba/modSecurityScreens.bas"


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_the_modules(self):
        code = read(SECURITY) + read(SCREENS) + read("src/vba/modCommon.bas")
        messages = arabic_literals(read(ADMIN))
        self.assertGreater(len(messages), 15)
        for m in messages:
            with self.subTest(m):
                self.assertIn(m, code)

    def test_the_rules_of_the_users_and_settings_screens(self):
        rules = read(RULES)
        employee = method(rules, "private static async Task<SaveResult?> ValidateEmployeeAsync")
        steps = ["اسم المستخدم 3 أحرف على الأقل وبدون مسافات.", "لا يمكنك تعطيل حسابك وأنت مسجل الدخول به.", "لا يمكنك تغيير دورك بنفسك.",
                 "يجب أن يبقى مدير نظام نشط واحد على الأقل."]
        in_order(self, employee, steps)
        in_order(self, proc(read(SECURITY), "ValidateEmployee"), steps)
        self.assertIn("!x.IsDeveloper", employee)                               # IsDeveloper = 0 in the count
        settings = method(rules, "private async Task<SaveResult?> ValidateSettingsAsync")
        forms = read("src/vba/modForms.bas")
        vba = forms[forms.index("Private Function ValidateSettings"):forms.index("End Function", forms.index("Private Function ValidateSettings"))]
        steps = ["تغيير اسم المحل يتم عن طريق المبرمج.", "هذا الخيار للمبرمج فقط.", "TaxNumberProblem", "لم يُدخل الرقم الضريبي",
                 "هل تريد الحفظ على أي حال؟", "نسبة الضريبة ليست ", "% المعمول بها في ", ". هل أنت متأكد؟"]
        in_order(self, settings, steps[:2] + ["CountryInAccess"] + steps[2:])
        in_order(self, vba, steps[:2] + ["SettingsCountryCheck"] + steps[2:])
        for m in arabic_literals(employee + settings):
            if m in ("مصر", "السعودية") or m.startswith("تغيير دولة التشغيل"):
                continue                    # CountryName, and the web's own message: Access changes the country (docs/106)
            with self.subTest(m):
                self.assertIn(m, read(SECURITY) + forms)
        locked = method(rules, "private async Task SettingsLockedAsync")
        for field in ("StoreName", "StoreNameEn", "AllowAdminCompanyName", "CountryCode"):
            self.assertIn('"' + field + '"', locked)

    def test_the_admin_service_keeps_the_order_of_access(self):
        code = read(ADMIN)
        screens = read(SCREENS)
        in_order(self, method(code, "public async Task<string> SaveRolePermissionsAsync"),
                 ["ScreenAction.Edit", '"USERS"', "لا تملك صلاحية إدارة الصلاحيات.", "دور مدير النظام يملك كل الصلاحيات دائمًا.",
                  "اختر الدور.", '"ROLE_PERMISSIONS"'])
        in_order(self, proc(screens, "SaveRolePermissionSet"),
                 ['"USERS"', "لا تملك صلاحية إدارة الصلاحيات.", "دور مدير النظام يملك كل الصلاحيات دائمًا.", '"ROLE_PERMISSIONS"'])
        steps = ["لا تملك صلاحية إدارة المستخدمين.", "اختر المستخدم.", "مدير النظام يفتح كل الشاشات بكل الصلاحيات دائمًا.",
                 "لا يمكنك تغيير صلاحياتك بنفسك.", "اختر شاشة واحدة على الأقل", '"USER_SCREENS"']
        in_order(self, method(code, "public async Task<string> SaveUserScreensAsync"), ["ScreenAction.Edit"] + steps)
        in_order(self, proc(screens, "SaveUserScreensFor"), steps)
        in_order(self, method(code, "public async Task<string> SetPasswordAsync"),
                 ["ChangeOwnPasswordAsync", "تأكيد كلمة المرور لا يطابق كلمة المرور الجديدة.", "لا تملك صلاحية تعيين كلمات المرور.",
                  "SetUserPasswordAsync"])
        in_order(self, proc(screens, "SaveChangedPassword"),
                 ["تأكيد كلمة المرور لا يطابق كلمة المرور الجديدة.", "لا تملك صلاحية تعيين كلمات المرور.", "SetUserPassword"])
        in_order(self, method(code, "public static string PasswordState"),
                 ["بعد الحفظ عيّن كلمة المرور", "لم تُعيَّن كلمة مرور بعد", "الحساب مقفل حتى ", "كلمة مرور مؤقتة"])
        in_order(self, proc(screens, "UserCurrent"),
                 ["بعد الحفظ عيّن كلمة المرور", "لم تُعيَّن كلمة مرور بعد", "الحساب مقفل حتى ", "كلمة مرور مؤقتة"])
        self.assertIn('"USER_UNLOCK"', method(code, "public async Task<string> UnlockAsync"))
        self.assertIn('"USER_UNLOCK"', proc(screens, "UnlockUser"))
        self.assertIn("هذا الإجراء غير موجود في شاشة «", proc(screens, "UserScreenLineChanged"))

    def test_the_audit_trail_and_the_search(self):
        audit = read(SERVICES + "AuditLogService.cs")
        vba = read("src/vba/modAudit.bas")
        for m in arabic_literals(audit):
            with self.subTest(m):
                self.assertIn(m, vba + read("tools/forms.py") + read("tools/forms_audit.py") + read("tools/schema.py"))
        self.assertIn("أدخل تاريخ البداية وتاريخ النهاية.", audit)
        import forms as F
        search = read(SERVICES + "SearchService.cs")
        for kind in F.SEARCH_KINDS:
            with self.subTest(kind.key):
                self.assertIn('"' + kind.key + '"', search)
                self.assertIn('"' + kind.caption + '"', search)
        self.assertIn('" نتيجة"', search)


class ScreensTests(unittest.TestCase):
    def test_users_and_settings_are_data_screens(self):
        import gen_web
        self.assertIn(("users", "frmUsers"), gen_web.WEB_SCREENS)
        self.assertIn(("settings", "frmSettings"), gen_web.WEB_SCREENS)
        spec = read("web/src/RetailStore.Data/Generated/Screens.g.cs")
        users = spec[spec.index('Name = "frmUsers"'):]
        self.assertIn("AllowAdd = true, AllowDelete = false,", users[:users.index("Fields =")])
        self.assertIn("!e.IsDeveloper", users[:users.index("Fields =")])
        settings = spec[spec.index('Name = "frmSettings"'):]
        self.assertIn("Single = true, SingleKey = 1,", settings[:settings.index("Fields =")])
        self.assertIn("public static readonly ScreenSpec<Employees> Users", spec)
        api = read("web/src/RetailStore.Web/Api/ApiEndpoints.cs")
        self.assertIn('MapScreen(secured, ScreenSpecs.Users, "USERS", name: "Users")', api)
        self.assertIn('MapScreen(secured, ScreenSpecs.Settings, "SETTINGS", name: "Settings")', api)
        self.assertIn("if (!spec.AllowDelete || spec.Single)", api)
        self.assertIn("StateAsync(spec, target, false, user)", read(SERVICES + "DataScreenService.cs"))


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        for route in ("users", "settings", "roles", "user-screens", "audit-log", "search"):
            self.assertIn('("' + route + '", Icons.Material.Outlined.', nav)
        work = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        for route, form in (("roles", "frmRoles"), ("user-screens", "frmUserScreens"), ("audit-log", "frmAuditLog"),
                            ("search", "frmSearch")):
            self.assertIn('new("' + route + '", "' + form + '"', work)
        for page, route, calls in (
                ("Admin/RolesPage.razor", "/roles", ("RolesAsync", "RolePermissionsAsync", "SaveRolePermissionsAsync")),
                ("Admin/UserScreensPage.razor", "/user-screens", ("ScreenUsersAsync", "UserScreensAsync", "SaveUserScreensAsync")),
                ("Admin/AuditLogPage.razor", "/audit-log", ("ShowAsync", "PickAsync")),
                ("Admin/SearchPage.razor", "/search", ("SearchAsync",))):
            with self.subTest(page):
                text = read(PAGES + page)
                self.assertIn('@page "' + route + '"', text)
                self.assertIn("OpenProblemAsync(", text)
                self.assertIn("<PageHeader", text)
                self.assertNotIn("style=", text)
                self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
                for call in calls:
                    self.assertIn(call + "(", text)
        api = read("web/src/RetailStore.Web/Api/AdminApi.cs")
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 11)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 11)
        self.assertIn("AdminApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        services = read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs")
        for s in ("UserAdminService", "AuditLogService", "SearchService"):
            self.assertIn("services.AddScoped<" + s + ">()", services)


if __name__ == "__main__":
    unittest.main()
