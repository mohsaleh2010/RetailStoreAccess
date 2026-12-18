"""Plan 8, phase 8B (docs/92): the permissions module and the account security of the web.
  * UserAdminService keeps the messages of modSecurity / modSecurityScreens and the order of their checks
    (ValidateEmployee, SaveRolePermissionSet, SaveUserScreensFor, UserScreenLineChanged, UserCurrent);
  * the schema: the two-step verification fields of Employees, UserSessions, the permissions VIEW_COST / VIEW_PROFIT /
    ALL_WAREHOUSES given to the administrator and the manager only;
  * TOTP is RFC 6238 (a Python mirror of the C# Totp with the vectors of the RFC);
  * the sessions end the cookie, the open page and the API token; the 2FA secret is protected and never audited;
  * the pages and the API of the module (USERS on every operation but the user's own), the menu and the reports'
    hidden columns."""
import base64
import hashlib
import hmac
import os
import re
import struct
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "tools"))

import relations as R  # noqa: E402
import web_nav  # noqa: E402
from schema import table  # noqa: E402

WEB = os.path.join(ROOT, "web", "src")


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8-sig") as f:
        return f.read()


def consts(code):
    """name -> Arabic text of the `public const string` of a C# file."""
    return dict(re.findall(r'public const string (\w+) = "([^"]*)";', code))


def block(code, start, end):
    i = code.index(start)
    return code[i:code.index(end, i + len(start))]


def ordered(code, texts):
    """The positions of texts in code, each found."""
    pos = []
    for t in texts:
        assert t in code, t
        pos.append(code.index(t))
    return pos


ADMIN = "web/src/RetailStore.Data/Services/UserAdminService.cs"
ACCOUNT = "web/src/RetailStore.Data/Services/AccountSecurityService.cs"
SCREENS = "web/src/RetailStore.Data/Services/DataScreenService.cs"


class MessagesTests(unittest.TestCase):
    """The rules of the web are those of Access: the same Arabic messages, checked in the same order."""

    def setUp(self):
        self.vba = read("src/vba/modSecurity.bas") + read("src/vba/modSecurityScreens.bas")
        self.admin = read(ADMIN)

    def test_every_message_of_access_is_the_vba_text(self):
        c = consts(self.admin)
        for name in ["NoUsersPermission", "NoPasswordPermission", "NoRolesPermission", "AdminRoleFixed", "ChooseRole",
                     "ChooseUser", "AdminAllScreens", "NotOwnPermissions", "OneScreenAtLeast", "ConfirmMismatch"]:
            with self.subTest(name):
                self.assertIn('"' + c[name] + '"', self.vba)
        for text in ["هذا الإجراء غير موجود في شاشة «", "بعد الحفظ عيّن كلمة المرور من زر «كلمة المرور».",
                     "لم تُعيَّن كلمة مرور بعد، ولا يستطيع هذا المستخدم الدخول.", "كلمة مرور مؤقتة: سيُطلب تغييرها عند الدخول.",
                     "كلمة المرور معيّنة.", "الحساب مقفل حتى "]:
            with self.subTest(text):
                self.assertIn(text, self.vba)
                self.assertIn(text, self.admin)

    def test_validate_employee_keeps_its_order(self):
        texts = ["اسم المستخدم 3 أحرف على الأقل وبدون مسافات.", "لا يمكنك تعطيل حسابك وأنت مسجل الدخول به.",
                 "لا يمكنك تغيير دورك بنفسك.", "يجب أن يبقى مدير نظام نشط واحد على الأقل."]
        vba = block(self.vba, "Public Function ValidateEmployee", "End Function")
        cs = block(read(SCREENS), "private static async Task<SaveResult?> ValidateEmployeeAsync", "\n    }\n")
        self.assertEqual(ordered(vba, texts), sorted(ordered(vba, texts)))
        self.assertEqual(ordered(cs, texts), sorted(ordered(cs, texts)))

    def test_role_permissions_keep_their_order(self):
        vba = block(self.vba, "Public Function SaveRolePermissionSet", "End Function")
        self.assertEqual(ordered(vba, ['HasPermission("USERS")', "ADMIN_ROLE_ID", "SELECT RoleID FROM Roles"]),
                         sorted(ordered(vba, ['HasPermission("USERS")', "ADMIN_ROLE_ID", "SELECT RoleID FROM Roles"])))
        cs = block(self.admin, "public async Task<string> SaveRolePermissionsAsync", "\n    }\n")
        steps = ["ActionProblemAsync(user.EmployeeID, RolesForm, ScreenAction.Edit)", 'HasPermissionAsync(user.EmployeeID, "USERS")',
                 "return NoRolesPermission", "return AdminRoleFixed", "return ChooseRole", "BeginTransactionAsync",
                 '"ROLE_PERMISSIONS"']
        self.assertEqual(ordered(cs, steps), sorted(ordered(cs, steps)))

    def test_user_screens_keep_their_order(self):
        vba = block(self.vba, "Public Function SaveUserScreensFor", "End Function")
        texts = ["لا تملك صلاحية إدارة المستخدمين.", "اختر المستخدم.", "مدير النظام يفتح كل الشاشات بكل الصلاحيات دائمًا.",
                 "لا يمكنك تغيير صلاحياتك بنفسك.", "اختر شاشة واحدة على الأقل"]
        self.assertEqual(ordered(vba, texts), sorted(ordered(vba, texts)))
        cs = block(self.admin, "public async Task<string> SaveUserScreensAsync", "\n    }\n")
        steps = ["ActionProblemAsync(user.EmployeeID, UserScreensForm, ScreenAction.Edit)", "return NoUsersPermission",
                 "return ChooseUser", "return AdminAllScreens", "return NotOwnPermissions", "return OneScreenAtLeast",
                 "BeginTransactionAsync", '"USER_SCREENS"']
        self.assertEqual(ordered(cs, steps), sorted(ordered(cs, steps)))
        # what the screen has is read from the table, never from the client
        self.assertIn("HasAdd = s.HasAdd, HasEdit = s.HasEdit, HasDelete = s.HasDelete", cs)

    def test_a_password_of_another_user_checks_the_confirmation_then_users(self):
        cs = block(self.admin, "public async Task<string> SetPasswordAsync", "\n    }\n")
        self.assertEqual(ordered(cs, ["return ConfirmMismatch", "return NoPasswordPermission", "SetUserPasswordAsync"]),
                         sorted(ordered(cs, ["return ConfirmMismatch", "return NoPasswordPermission", "SetUserPasswordAsync"])))


class SchemaTests(unittest.TestCase):

    def test_employees_hold_the_two_step_verification(self):
        fields = {f.name: f for f in table("Employees").fields}
        for name in ["TwoFactorEnabled", "TwoFactorSecret", "RecoveryCodes", "TwoFactorLastStep"]:
            self.assertIn(name, fields)
            self.assertFalse(fields[name].required, name)            # BuildSchema upgrades an existing back-end

    def test_user_sessions(self):
        t = table("UserSessions")
        names = [f.name for f in t.fields]
        for name in ["SessionID", "EmployeeID", "SessionKey", "Channel", "ComputerName", "UserAgent", "CreatedAt",
                     "LastSeenAt", "ExpiresAt", "EndedAt", "EndedByID", "EndReason"]:
            self.assertIn(name, names)
        self.assertIn(("UserSessions", "EmployeeID"), R.UNENFORCED)

    def test_the_new_permissions_go_to_the_administrator_and_the_manager(self):
        keys = {r[0] for r in table("Permissions").seed_rows}
        grants = table("RolePermissions").seed_rows
        for key in ["VIEW_COST", "VIEW_PROFIT", "ALL_WAREHOUSES"]:
            self.assertIn(key, keys)
            self.assertEqual(sorted(role for role, k in grants if k == key), [1, 2])
        sensitive = read("web/src/RetailStore.Domain/Security/SensitiveData.cs")
        for key in ["VIEW_COST", "VIEW_PROFIT", "ALL_WAREHOUSES"]:
            self.assertIn(f'"{key}"', sensitive)


def totp(secret_b32, step, digits=6):
    key = base64.b32decode(secret_b32 + "=" * (-len(secret_b32) % 8))
    h = hmac.new(key, struct.pack(">Q", step), hashlib.sha1).digest()
    o = h[-1] & 0x0F
    return str((struct.unpack(">I", h[o:o + 4])[0] & 0x7FFFFFFF) % 10 ** digits).zfill(digits)


class TotpTests(unittest.TestCase):

    def test_rfc_6238_vectors(self):
        secret = base64.b32encode(b"12345678901234567890").decode().rstrip("=")
        for seconds, code in [(59, "94287082"), (1111111109, "07081804"), (1111111111, "14050471"),
                              (1234567890, "89005924"), (2000000000, "69279037"), (20000000000, "65353130")]:
            self.assertEqual(totp(secret, seconds // 30, 8), code)
            self.assertEqual(totp(secret, seconds // 30), code[-6:])
        tests = read("web/tests/RetailStore.Tests/UserAdminTests.cs")
        for seconds, code in [(59, "287082"), (1111111109, "081804"), (2000000000, "279037")]:
            self.assertIn(f'[InlineData({seconds}L, "{code}")]', tests)

    def test_csharp_totp_is_sha1_30_seconds_6_digits_with_one_step_window(self):
        code = read("web/src/RetailStore.Domain/Security/Totp.cs")
        self.assertIn("HMACSHA1.HashData", code)
        self.assertIn("public const int StepSeconds = 30;", code)
        self.assertIn("public const int Digits = 6;", code)
        self.assertIn("public const int Window = 1;", code)
        self.assertIn("s > lastStep", code)                          # a code is never used twice
        self.assertIn("FixedTimeEquals", code)


class SessionAndSecretTests(unittest.TestCase):

    def test_an_ended_session_ends_the_cookie_the_page_and_the_token(self):
        program = read("web/src/RetailStore.Web/Program.cs")
        self.assertIn("options.Events.OnValidatePrincipal = AccountEndpoints.ValidateSessionAsync;", program)
        self.assertIn("SessionRevalidatingStateProvider", program)
        api = read("web/src/RetailStore.Web/Api/ApiSecurity.cs")
        self.assertIn("SessionAliveAsync(id, UserInfo.SessionKey(http.User))", api)
        self.assertIn("new(UserInfo.SessionClaim, session)", api)

    def test_the_token_asks_the_code_before_it_is_made(self):
        api = read("web/src/RetailStore.Web/Api/ApiEndpoints.cs")
        token = block(api, 'api.MapPost("/auth/token"', ".AllowAnonymous()")
        steps = ["security.LoginAsync", "TwoFactorStateAsync", '"two_factor_required"', "VerifyLoginAsync",
                 '"two_factor_failed"', 'StartSessionAsync(r.EmployeeID, "API"', "tokens.Create("]
        self.assertEqual(ordered(token, steps), sorted(ordered(token, steps)))

    def test_the_web_login_asks_the_code_before_the_cookie(self):
        login = read("web/src/RetailStore.Web/Components/Pages/Account/Login.razor")
        self.assertLess(login.index("TwoFactorStateAsync"), login.index("AccountEndpoints.SignInAsync"))
        self.assertIn("SetPendingLogin", login)
        endpoints = read("web/src/RetailStore.Web/AccountEndpoints.cs")
        self.assertIn("ToTimeLimitedDataProtector()", endpoints)     # the pending login lives five minutes
        page = read("web/src/RetailStore.Web/Components/Pages/Account/TwoFactor.razor")
        self.assertLess(page.index("VerifyLoginAsync"), page.index("SignInAsync"))

    def test_the_secret_is_protected_and_never_audited(self):
        account = read(ACCOUNT)
        self.assertIn("e.TwoFactorSecret = protector.Protect(secret);", account)
        self.assertNotRegex(account, r"TwoFactorSecret = secret\b")
        audit = read("web/src/RetailStore.Data/Services/Audit.cs")
        for f in ["TwoFactorSecret", "RecoveryCodes", "TwoFactorLastStep"]:
            self.assertIn(f'"{f}"', audit)
        self.assertIn("ISecretProtector, DataProtectionSecretProtector", read("web/src/RetailStore.Web/Program.cs"))

    def test_the_administrator_is_sent_to_turn_it_on(self):
        guard = read("web/src/RetailStore.UI/Layout/TwoFactorGuard.razor")
        self.assertIn('SecurityRoute = "account/security"', guard)
        self.assertIn("<TwoFactorGuard />", read("web/src/RetailStore.UI/Layout/MainLayout.razor"))
        self.assertIn("e.RoleID == AppData.AdminRoleId && !e.IsDeveloper", read(ACCOUNT))


class PagesAndApiTests(unittest.TestCase):

    def test_the_three_screens_are_done_in_8b(self):
        for form, route in [("frmUsers", "users"), ("frmRoles", "roles"), ("frmUserScreens", "user-screens")]:
            self.assertEqual(web_nav.DONE[form], "8ب")
            self.assertIn(route, [r for r, _c in web_nav.CONVERSION[form][2]])
        self.assertIn('@page "/users"', read("web/src/RetailStore.UI/Pages/Admin/UsersPage.razor"))
        self.assertIn('@page "/roles"', read("web/src/RetailStore.UI/Pages/Admin/RolesPage.razor"))
        self.assertIn('@page "/user-screens"', read("web/src/RetailStore.UI/Pages/Admin/UserScreensPage.razor"))
        self.assertIn('@page "/account/security"', read("web/src/RetailStore.Web/Components/Pages/Account/Security.razor"))

    def test_the_menu_follows_a_save_at_once(self):
        for page in ["RolesPage", "UserScreensPage"]:
            self.assertIn("await MenuChanges.NotifyAsync();", read(f"web/src/RetailStore.UI/Pages/Admin/{page}.razor"))
        self.assertIn("MenuChanges.Changed += ReloadMenuAsync;", read("web/src/RetailStore.UI/Layout/MainLayout.razor"))

    def test_every_operation_of_the_module_needs_users_but_the_users_own(self):
        code = read("web/src/RetailStore.Web/Api/UsersApi.cs")
        for m in re.finditer(r'\.Map(Get|Post|Put|Delete)\("([^"]*)"', code):
            end = code.find(".Map", m.end())
            body = code[m.end():end if end > 0 else len(code)]
            with self.subTest(m.group(2)):
                self.assertEqual('.Needs("USERS"' in body, not m.group(2).startswith("/me/"))
        self.assertIn('MapScreen(secured, ScreenSpecs.Employees, "USERS");', read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))

    def test_the_programmer_stays_out_of_the_users_screen(self):
        spec = read("web/src/RetailStore.Data/Generated/Screens.g.cs")
        self.assertIn("Query = db => db.Employees.Where(e => !e.IsDeveloper),", spec)

    def test_costs_and_profits_are_marked_in_the_reports(self):
        reports = read("web/src/RetailStore.Data/Generated/Reports.g.cs")
        self.assertGreater(reports.count('"C")'), 10)
        self.assertGreater(reports.count('"P")'), 3)
        self.assertIn("Visible(r, scope)", read("web/src/RetailStore.Data/Services/ReportService.cs"))


if __name__ == "__main__":
    unittest.main()
