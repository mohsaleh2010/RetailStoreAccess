"""Plan 8, phase 8D (docs/94): the dashboard of cards and charts each user arranges, the global search (Ctrl+K) with its
commands, the notification centre (in the program at once and by e-mail, on a schedule, with each user's channels) and the
recent pages.
  * the schema: Notifications, its Employees field unenforced (the 32-index limit of Access), one row per user and cause;
  * the user's own operations live under /me/ and are documented; the worker never runs in the tests;
  * Ctrl+K is a shortcut of every page; the SMTP password is never in the repository;
  * every kind of notification names the Access form whose permission decides who receives it."""
import json
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "tools"))

import forms  # noqa: E402
import relations as R  # noqa: E402
from schema import table  # noqa: E402

SRC = os.path.join(ROOT, "web", "src")


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8-sig") as f:
        return f.read()


class SchemaTests(unittest.TestCase):

    def test_notifications_table(self):
        t = table("Notifications")
        self.assertEqual([f.name for f in t.fields],
                         ["NotificationID", "EmployeeID", "Kind", "SourceKey", "Title", "Link", "CreatedAt", "IsRead",
                          "ReadAt", "Emailed"])
        self.assertTrue(any(i.unique and i.fields == ["EmployeeID", "SourceKey"] for i in t.indexes))
        self.assertIn(("Notifications", "EmployeeID"), R.UNENFORCED)
        self.assertIn("class Notifications", read("web", "src", "RetailStore.Data", "Generated", "Entities.g.cs"))


class RulesTests(unittest.TestCase):

    def test_every_kind_names_a_real_form(self):
        rules = read("web", "src", "RetailStore.Domain", "Notifications", "NotificationRules.cs")
        kinds = re.findall(r'new\(\w+, "[^"]+", "(frm\w+)", "\w+"\)', rules)
        self.assertGreaterEqual(len(kinds), 10)
        known = set(forms.SCREEN_PERMISSIONS) | {s[0] for s in __import__("schema").SCREEN_LIST}
        for form in kinds:
            self.assertIn(form, known, form)

    def test_dashboard_cards_name_real_forms(self):
        widgets = read("web", "src", "RetailStore.Domain", "Dashboard", "DashboardWidgets.cs")
        known = set(forms.SCREEN_PERMISSIONS) | {s[0] for s in __import__("schema").SCREEN_LIST}
        for form in re.findall(r'"(frm\w+)"', widgets):
            self.assertIn(form, known, form)

    def test_ctrl_k_opens_the_search_everywhere(self):
        keys = read("web", "src", "RetailStore.Domain", "Lists", "Shortcuts.cs")
        self.assertIn('new("ctrl+k", Palette', keys)
        self.assertIn("PaletteRequested", read("web", "src", "RetailStore.UI", "Services", "ShortcutHub.cs"))
        layout = read("web", "src", "RetailStore.UI", "Layout", "MainLayout.razor")
        self.assertIn("<GlobalSearch", layout)
        self.assertIn("<NotificationBell", layout)


class ApiAndHostingTests(unittest.TestCase):

    def test_own_operations_under_me(self):
        api = read("web", "src", "RetailStore.Web", "Api", "NotificationsApi.cs")
        routes = re.findall(r'Map(?:Get|Post|Put|Delete)\("([^"]+)"', api)
        self.assertTrue(routes)
        for r in routes:
            self.assertTrue(r.startswith("/me/"), r)
        self.assertNotIn(".Needs(", api)
        self.assertEqual(api.count("WithSummary("), len(routes))

    def test_smtp_password_is_never_committed(self):
        settings = json.loads(read("web", "src", "RetailStore.Web", "appsettings.json"))
        smtp = settings["Notifications"]["Smtp"]
        self.assertEqual(smtp["Password"], "")
        self.assertEqual(smtp["User"], "")
        self.assertIn("AddHostedService<NotificationWorker>", read("web", "src", "RetailStore.Web", "Program.cs"))

    def test_the_worker_never_runs_in_the_api_tests(self):
        self.assertIn('UseSetting("Notifications:Minutes", "0")',
                      read("web", "tests", "RetailStore.Tests", "ApiTests.cs"))

    def test_typed_text_is_never_overwritten(self):
        # a native input with @oninput and value="@x": a render after a slow server answer put back an older text and lost
        # the letters typed since (found in the browser check of 8D)
        for root, _, files in os.walk(SRC):
            for name in files:
                if name.endswith(".razor"):
                    with open(os.path.join(root, name), encoding="utf-8-sig") as f:
                        for tag in re.findall(r"<input\b.*?/>", f.read(), re.S):
                            if "@oninput" in tag:
                                self.assertNotRegex(tag, r'\svalue="@', name)

    def test_nothing_from_a_cdn(self):
        for name in ("NotificationBell.razor", "GlobalSearch.razor", "MainLayout.razor"):
            text = read("web", "src", "RetailStore.UI", "Layout", name)
            self.assertNotRegex(text, r"https?://")


if __name__ == "__main__":
    unittest.main()
