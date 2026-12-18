"""Plan 8, phase 8A (docs/91): the foundation and the frame of the web.
  * the conversion table (docs/89 14.5): each of the 84 Access screens has a kind and a phase, the kinds count as
    docs/89 14.1 says, docs/dev/Web-Conversion.md is the generated one;
  * the side menu (NavTree): every route on the web has its page, its link in its section and its permission, every
    page of RetailStore.UI is reached from the menu (or from a page of the menu), WorkPages agrees with it, every
    section icon exists in RetailStore.Theme;
  * the theme: the values of docs/90 in AppearanceRules (colours, surfaces, states) and the fonts in the package with
    their licences; nothing from the network in the theme, the layout or the pages; the old design is gone;
  * UserPreferences in schema.py (Access, SQL Server and the web) and Settings.UiColor optional."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "tools"))

import relations as R  # noqa: E402
import web_nav  # noqa: E402
from schema import SCREEN_LIST, table  # noqa: E402

WEB = os.path.join(ROOT, "web", "src")
UI = os.path.join(WEB, "RetailStore.UI")
THEME = os.path.join(WEB, "RetailStore.Theme")
DOC90 = os.path.join(ROOT, "docs", "90-Design-System.md")


def read(*parts):
    with open(os.path.join(*parts), encoding="utf-8-sig") as f:
        return f.read()


def ui_pages():
    """route -> file of every @page of RetailStore.UI (the account pages of RetailStore.Web are outside the menu)."""
    out = {}
    for folder, dirs, files in os.walk(UI):
        dirs[:] = [d for d in dirs if d not in ("bin", "obj")]
        for f in files:
            if f.endswith(".razor"):
                for route in re.findall(r'^@page "([^"]*)"', read(folder, f), re.M):
                    out[route.strip("/")] = f
    return out


class ConversionTableTests(unittest.TestCase):
    def test_every_screen_has_a_kind_and_a_phase(self):
        self.assertEqual(len(SCREEN_LIST), 84)
        self.assertEqual(set(web_nav.CONVERSION), {s[0] for s in SCREEN_LIST})
        for form, (kind, phase, routes, service) in web_nav.CONVERSION.items():
            self.assertIn(kind, web_nav.KINDS, form)
            self.assertIn(phase, web_nav.PHASES, form)
            self.assertEqual(bool(routes), bool(service), form)   # a screen on the web names its service

    def test_kinds_count_as_the_plan(self):
        counts = {k: 0 for k in web_nav.KINDS}
        for kind, _p, _r, _s in web_nav.CONVERSION.values():
            counts[kind] += 1
        self.assertEqual([counts[k] for k in web_nav.KINDS], [10, 7, 7, 12, 11, 15, 6, 11, 3, 2])

    def test_the_document_is_generated(self):
        text = read(ROOT, "docs", "dev", "Web-Conversion.md")
        self.assertEqual(text, web_nav.build_conversion_md())
        rows = re.findall(r"^\| (\d+) \| ", text, re.M)
        self.assertEqual([int(n) for n in rows], list(range(1, 85)))
        self.assertIn("| **المجموع** | **84** |", text)


class NavTreeTests(unittest.TestCase):
    def test_every_route_has_its_page_and_permission(self):
        pages = ui_pages()
        permission = {s[0]: s[3] for s in SCREEN_LIST}
        for _section, route, form, caption in web_nav.links():
            self.assertIn(route, pages, route)
            self.assertIsNotNone(permission[form], form)       # a page of the menu is opened by a permission
            self.assertTrue(caption, route)

    def test_every_page_is_reached_from_the_menu(self):
        routes = {r for _s, r, _f, _c in web_nav.links()}
        for route, f in ui_pages().items():
            if route == "":
                continue                                        # the home page
            head = route.split("/")[0]
            self.assertIn(head, routes, f"{f}: /{route} is not in the menu (web_nav.CONVERSION)")

    def test_routes_are_unique(self):
        routes = [r for _s, r, _f, _c in web_nav.links()]
        self.assertEqual(len(routes), len(set(routes)))

    def test_work_pages_agree_with_the_menu(self):
        text = read(UI, "Services", "WorkPages.cs")
        work = re.findall(r'new\("([^"]+)", "(frm\w+)", "([^"]+)", "', text)
        menu = {(r, f, c) for _s, r, f, c in web_nav.links()}
        self.assertTrue(work)
        for row in work:
            self.assertIn(row, menu, row)

    def test_the_generated_tree(self):
        text = read(WEB, "RetailStore.Domain", "Generated", "NavTree.g.cs")
        self.assertEqual(text.rstrip("\n"), web_nav.build_navtree().rstrip("\n"))
        for key, _caption, icon in web_nav.SECTIONS + [web_nav.HOME]:
            self.assertIn(f'["{icon}"] = Icons.Material.Outlined.{icon},', read(THEME, "NavIcons.cs"), icon)

    def test_sections_follow_screen_list(self):
        self.assertEqual({k for k, _c, _i in web_nav.SECTIONS}, {s[2] for s in SCREEN_LIST})

    def test_the_menu_is_filtered_by_permission(self):
        layout = read(UI, "Layout", "MainLayout.razor")
        self.assertIn("Permissions.MenuAsync(employeeId)", layout)
        svc = read(WEB, "RetailStore.Data", "Services", "PreferenceService.cs")
        self.assertIn("NavTree.FilterAsync(form => permissions.CanOpenScreenAsync(employeeId, form))", svc)
        # a link of a section the user may not open never reaches the page: MudNavLink without OnClick stays an <a>
        self.assertNotRegex(layout, r"<MudNavLink[^>]*OnClick")


class ThemeTests(unittest.TestCase):
    def test_the_values_of_docs_90(self):
        doc = read(DOC90)
        cs = read(WEB, "RetailStore.Domain", "Appearance", "Appearance.cs")
        rows = re.findall(r"^\| `(\w+)` \| ([^|]+) \| `(#[0-9A-F]{6})` \| `(#[0-9A-F]{6})` \|", doc, re.M)
        self.assertEqual(len(rows), 6)
        for key, name, light, dark in rows:
            self.assertIn(f'new("{key}", "{name.strip().split(" (")[0]}", "{light}", "{dark}")', cs, key)
        for token, light, dark in re.findall(r"^\| `--([\w-]+)` \| [^|]+ \| `(#[0-9A-F]{6})`[^|]*\| `(#[0-9A-F]{6})`", doc, re.M):
            self.assertIn(light, cs, token)
            self.assertIn(dark, cs, token)
        for light, dark in re.findall(r"^\| (?:نجاح|تحذير|خطأ|معلومة) \| `(#[0-9A-F]{6})` \| `(#[0-9A-F]{6})` \|", doc, re.M):
            self.assertIn(light, cs)
            self.assertIn(dark, cs)

    def test_fonts_in_the_package(self):
        fonts = os.path.join(THEME, "wwwroot", "fonts")
        css = read(THEME, "wwwroot", "retailstore-theme.css")
        for f in os.listdir(os.path.join(ROOT, "docs", "design", "preview", "fonts")):
            self.assertTrue(os.path.exists(os.path.join(fonts, f)), f)
            if f.endswith(".woff2"):
                self.assertIn(f'url("fonts/{f}")', css, f)
        self.assertEqual(css.count("@font-face"), 16)

    def test_mudblazor_pinned_and_rtl(self):
        proj = read(THEME, "RetailStore.Theme.csproj")
        self.assertIn('<PackageReference Include="MudBlazor" Version="9.16.0" />', proj)
        self.assertNotIn("RetailStore.Data.csproj", proj)       # the rep app uses the theme without the database
        root = read(THEME, "ThemeRoot.razor")
        self.assertIn('<MudRTLProvider RightToLeft="Rtl">', root)
        self.assertIn('Rtl="@(!L.English)"', read(UI, "Layout", "MainLayout.razor"))

    def test_nothing_from_the_network(self):
        files = [os.path.join(THEME, "wwwroot", "retailstore-theme.css"),
                 os.path.join(WEB, "RetailStore.Web", "Components", "App.razor")]
        for folder, dirs, names in os.walk(UI):
            dirs[:] = [d for d in dirs if d not in ("bin", "obj")]
            files += [os.path.join(folder, n) for n in names if n.endswith((".razor", ".css"))]
        for path in files:
            with open(path, encoding="utf-8") as f:
                self.assertNotRegex(f.read(), r"(?:src|href|url)\s*[=(]\s*[\"']?(?:https?:)?//", path)

    def test_the_old_design_is_gone(self):
        self.assertFalse(os.path.exists(os.path.join(UI, "Layout", "NavMenu.razor")))
        self.assertFalse(os.path.exists(os.path.join(UI, "wwwroot", "retailstore.css")))
        app = read(WEB, "RetailStore.Web", "Components", "App.razor")
        self.assertIn("_content/RetailStore.Theme/retailstore-theme.css", app)
        self.assertIn("_content/MudBlazor/MudBlazor.min.css", app)
        self.assertNotIn("retailstore.css", app)
        for folder, dirs, names in os.walk(UI):
            dirs[:] = [d for d in dirs if d not in ("bin", "obj")]
            for n in names:
                if n.endswith(".razor"):
                    text = read(folder, n)
                    self.assertNotRegex(text, r'<button[^>]*class="btn', n)    # MudButton
                    self.assertNotIn('<table class="list', text, n)            # MudSimpleTable
                    self.assertNotIn('<div class="message', text, n)           # MudAlert


class SchemaTests(unittest.TestCase):
    def test_user_preferences(self):
        t = table("UserPreferences")
        self.assertEqual(t.pk, ["EmployeeID", "PrefKey"])
        self.assertEqual([f.name for f in t.fields], ["EmployeeID", "PrefKey", "PrefValue", "UpdatedAt"])
        self.assertEqual(t.fields[0].fk, "Employees.EmployeeID")
        self.assertLessEqual(R.index_load("Employees"), 32)
        keys = re.findall(r'Key\w+ = "([\w.]+)"', read(WEB, "RetailStore.Domain", "Appearance", "Appearance.cs"))
        self.assertTrue(all(len(k) <= 50 for k in keys))
        self.assertIn("theme.color", keys)

    def test_settings_ui_color(self):
        f = next(x for x in table("Settings").fields if x.name == "UiColor")
        self.assertEqual((f.kind, f.size, f.required, f.default), ("TEXT", 7, False, None))
        sql = read(ROOT, "dist", "sql", "RetailStore_Schema.sql")
        self.assertIn("UserPreferences", sql)


if __name__ == "__main__":
    unittest.main()
