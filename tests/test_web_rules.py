"""The rules of the web redesign made permanent (docs/ERP-Redesign-Prompt.md phase 5; docs/ui-inventory.md section 9):
the skill .claude/skills/mudblazor-erp-ui names screens and components that exist, AGENTS.md points to it, and every page
marked approved (✅) in docs/ui-inventory.md follows the design rules of the skill, so each batch of phase 6 is checked
as soon as its rows are marked."""
import os
import re
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WEB_SRC = os.path.join(ROOT, "web", "src")
UI = os.path.join(WEB_SRC, "RetailStore.UI")
KIT = os.path.join(WEB_SRC, "RetailStore.UI.Kit")
SHARED = os.path.join(KIT, "Components", "Shared")
SKILL = os.path.join(ROOT, ".claude", "skills", "mudblazor-erp-ui", "SKILL.md")
INVENTORY = os.path.join(ROOT, "docs", "ui-inventory.md")

TEMPLATES = {
    "A": "Components/DataScreen.razor",
    "B": "Pages/Sales/PosPage.razor",
    "C": "Pages/Accounting/LedgerPage.razor",
    "D": "Pages/Home.razor",
    "E": "Components/DataScreenRecord.razor",
    "F": "Pages/Accounting/AccountsPage.razor",
    "G": "Pages/Stock/TransfersPage.razor",
    "P": "Pages/Sales/InvoicePrintPage.razor",
    "T": "Pages/Sales/TouchPage.razor",
}
FIELDS = ("MudTextField", "MudNumericField", "MudSelect", "MudDatePicker", "MudDateRangePicker", "MudAutocomplete")
OLD_MARKUP = ('class="screen"', 'class="btn', 'class="message', "<select", "<table", "dialog-backdrop")


def read(path):
    with open(path, encoding="utf-8-sig") as fh:
        return fh.read()


def ui_path(rel):
    """A path of the inventory or the skill: RetailStore.Web/... is under web/src, any other under RetailStore.UI, else
    under RetailStore.UI.Kit (the shared components, the theme, erp.css: docs/ui-inventory.md section 17)."""
    if rel.startswith("RetailStore."):
        return os.path.join(WEB_SRC, *rel.split("/"))
    path = os.path.join(UI, *rel.split("/"))
    if not os.path.exists(path):
        kit = os.path.join(KIT, *rel.split("/"))
        if os.path.exists(kit):
            return kit
    return path


def open_tags(text, name):
    """The opening tag of each <name ...>: up to the next '<' (lambdas hold '>', never '<')."""
    for m in re.finditer(r"<%s\b" % name, text):
        end = text.find("<", m.end())
        yield text[m.start():end if end > 0 else len(text)]


def approved_pages():
    """The .razor files of the rows marked ✅ in the web table of the inventory (a DataScreen wrapper brings DataScreen)."""
    text = read(INVENTORY)
    table = text[text.index("## 2)"):text.index("## 3)")]
    files = []
    for row in table.splitlines():
        cells = [c.strip() for c in row.strip().strip("|").split("|")]
        if len(cells) < 7 or not cells[6].startswith("✅"):
            continue
        for rel in re.findall(r"`([^`]+\.razor)`", cells[2]):
            files.append(rel)
    return files


POS = os.path.join(WEB_SRC, "RetailStore.PosApp")


def pos_approved_pages():
    """The .razor files of the rows marked ✅ in the POS table of the inventory (section 3, redesign phase 7)."""
    text = read(INVENTORY)
    table = text[text.index("## 3)"):text.index("## 4)")]
    files = []
    for row in table.splitlines():
        cells = [c.strip() for c in row.strip().strip("|").split("|")]
        if len(cells) >= 7 and cells[6].startswith("✅"):
            files += re.findall(r"`([^`]+\.razor)`", cells[2])
    return files


REP = os.path.join(WEB_SRC, "RetailStore.RepApp")


def rep_approved_pages():
    """The .razor files of the rows marked ✅ in the rep app table of the inventory (section 4, redesign phase 7)."""
    text = read(INVENTORY)
    table = text[text.index("## 4)"):text.index("## 5)")]
    files = []
    for row in table.splitlines():
        cells = [c.strip() for c in row.strip().strip("|").split("|")]
        if len(cells) >= 7 and cells[6].startswith("✅"):
            files += re.findall(r"`([^`]+\.razor)`", cells[2])
    return files


def page_problems(rel, text, touch=False):
    problems = []
    wrapper = "<DataScreen T=" in text
    # a print page (template P) starts with PrintSheet: its bar (back, paper, print) stands for the header
    if not wrapper and "<PageHeader " not in text and "<PrintSheet " not in text and not rel.endswith("Dialog.razor"):
        problems.append("does not start with PageHeader")
    for old in OLD_MARKUP:
        if old in text:
            problems.append("old markup " + old)
    if re.search(r"#[0-9A-Fa-f]{6}\b", text):
        problems.append("hex color (colors come from ErpTheme)")
    if "style=" in text.lower():
        problems.append("inline style")
    for kind in set(re.findall(r"Icons\.Material\.(\w+)\.", text)) - {"Outlined"}:
        problems.append("icon set " + kind + " (pages use Icons.Material.Outlined)")
    for word in ("ريال", "جنيه", "\"SAR\"", "\"EGP\""):
        if word in text:
            problems.append("currency written in the page: " + word)
    if re.search(r"Quantity\s*\*\s*\w*\.?Price", text):
        problems.append("an amount computed by the page (InvoiceCalculator)")
    problems += field_problems(text, touch)
    return problems


def field_problems(text, touch=False):
    """Fields Outlined and Dense; on a touch screen (the POS and the rep app, docs/ui-inventory.md section 17) Normal."""
    problems = []
    text = re.sub(r"@\*.*?\*@", "", text, flags=re.S)  # the example comments of the components
    for name in FIELDS:
        for tag in open_tags(text, name):
            if 'Variant="Variant.Outlined"' not in tag:
                problems.append(name + " without Variant.Outlined: " + tag[:60])
            margin = 'Margin="Margin.Normal"' if touch else 'Margin="Margin.Dense"'
            if margin not in tag:
                problems.append(name + " without " + margin[8:-1] + ": " + tag[:60])
    return problems


class PosPagesTests(unittest.TestCase):
    """Redesign phase 7 (docs/ui-inventory.md sections 17-19): the POS pages marked ✅ follow the same rules, with the
    touch exception (Margin.Normal), and once one is marked the frame PosLayout is MudBlazor with the dark mode of the PC."""

    def test_every_approved_pos_page_follows_the_rules(self):
        for rel in pos_approved_pages():
            with self.subTest(rel):
                path = os.path.join(POS, *rel.split("/"))
                self.assertTrue(os.path.isfile(path), rel)
                self.assertEqual(page_problems(rel, read(path), touch=True), [])

    def test_the_frame_of_the_pos(self):
        if not pos_approved_pages():
            self.skipTest("no POS page moved yet")
        layout = read(os.path.join(POS, "Layout", "PosLayout.razor"))
        for part in ("<MudRTLProvider", 'IsDarkMode="@S.Dark"', "ErpTheme.Theme", "<MudAppBar", "<MudDialogProvider"):
            self.assertIn(part, layout)
        self.assertEqual([p for p in page_problems("Layout/PosLayout.razor", layout, touch=True) if "PageHeader" not in p], [])
        self.assertIn('store.Get("Theme") == "dark"', read(os.path.join(POS, "Offline", "PosSession.cs")))
        css = read(os.path.join(POS, "wwwroot", "posapp.css"))
        self.assertNotRegex(css, r"(?m)^\s*(html|body|button|input|label|select)\b", "no plain element rules: every POS page is MudBlazor (batch 7D)")
        self.assertNotRegex(css, r"#[0-9A-Fa-f]{3,6}\b", "colors come from the theme")

    def test_the_touch_rule_is_checked(self):
        tag = '<MudTextField @bind-Value="x" Variant="Variant.Outlined" Margin="Margin.Dense" />'
        self.assertTrue(any("Normal" in p for p in field_problems(tag, touch=True)))
        self.assertEqual(field_problems(tag.replace("Dense", "Normal"), touch=True), [])


class RepPagesTests(unittest.TestCase):
    """Redesign phase 7, batches 7E-7F (docs/ui-inventory.md sections 17 and 22): the rep app pages marked ✅ follow the same
    rules with the touch exception, the frame RepLayout is MudBlazor with a bottom bar and the dark mode of the phone, and
    the plain rules of repapp.css stay inside .rep-legacy until the last page moves."""

    def test_every_approved_rep_page_follows_the_rules(self):
        for rel in rep_approved_pages():
            with self.subTest(rel):
                path = os.path.join(REP, *rel.split("/"))
                self.assertTrue(os.path.isfile(path), rel)
                self.assertEqual(page_problems(rel, read(path), touch=True), [])
                self.assertNotIn("S.T(", read(path), "texts through L.T (UiLanguage), bound to the language of the phone")

    def test_the_frame_of_the_rep_app(self):
        if not rep_approved_pages():
            self.skipTest("no rep page moved yet")
        layout = read(os.path.join(REP, "Layout", "RepLayout.razor"))
        for part in ("<MudRTLProvider", 'IsDarkMode="@S.Dark"', "ErpTheme.Theme", "<MudAppBar", "<MudDialogProvider",
                     "<MudNavMenu", "<MudNavLink"):
            self.assertIn(part, layout)
        self.assertEqual([p for p in page_problems("Layout/RepLayout.razor", layout, touch=True) if "PageHeader" not in p], [])
        self.assertIn('store.Get("Theme") == "dark"', read(os.path.join(REP, "Offline", "RepSession.cs")))
        css = read(os.path.join(REP, "wwwroot", "repapp.css"))
        self.assertNotRegex(css, r"(?m)^\s*(:root|html|body|\*|button|input|label|select|h1|h2)\b",
                            "no plain element rules outside .rep-legacy")
        self.assertNotRegex(css, r"#[0-9A-Fa-f]{3,6}\b", "colors come from the theme")

    def test_the_legacy_pages_are_the_pages_not_moved(self):
        """RepLayout wraps in rep-legacy exactly the routes of the pages not marked ✅ yet."""
        layout = read(os.path.join(REP, "Layout", "RepLayout.razor"))
        moved = {os.path.basename(p) for p in rep_approved_pages()}
        pages = os.path.join(REP, "Pages")
        legacy = set()
        for name in os.listdir(pages):
            if name.endswith(".razor") and name not in moved:
                route = re.search(r'@page "/([^"/]*)', read(os.path.join(pages, name))).group(1)
                legacy.add(route)
        if not legacy:
            self.assertNotIn("rep-legacy", layout)
            self.assertNotIn("rep-legacy", read(os.path.join(REP, "wwwroot", "repapp.css")),
                             "the old look goes with the last page moved (batch 7F)")
            return
        m = re.search(r"Legacy => [^;]*", layout)
        self.assertIsNotNone(m)
        self.assertEqual(set(re.findall(r'"(\w+)"', m.group(0))), legacy)


class SkillTests(unittest.TestCase):

    def setUp(self):
        self.skill = read(SKILL)

    def test_front_matter(self):
        head = self.skill.split("---")[1]
        self.assertIn("name: mudblazor-erp-ui", head)
        self.assertRegex(head, r"description: .*MudBlazor")

    def test_the_templates_exist_and_are_named(self):
        for key, rel in TEMPLATES.items():
            with self.subTest(key):
                self.assertTrue(os.path.isfile(ui_path(rel)), rel)
                self.assertRegex(self.skill, r"\*\*%s\*\*[^\n]*`%s`" % (key, re.escape(rel)))
        self.assertTrue(os.path.isfile(ui_path("Components/DataScreenDialog.razor")))

    def test_every_path_of_the_skill_exists(self):
        for rel in re.findall(r"`((?:Components|Pages|Services|Theme|Layout|wwwroot)/[\w./]+)`", self.skill):
            with self.subTest(rel):
                self.assertTrue(os.path.exists(ui_path(rel)), rel)

    def test_every_shared_component_is_in_the_skill(self):
        components = {f[:-6] for f in os.listdir(SHARED) if f.endswith(".razor")}
        table = self.skill[self.skill.index("## 2)"):self.skill.index("## 3)")]
        named = set(re.findall(r"^\| `(\w+)", table, re.M)) | set(re.findall(r"^\| `\w+` / `(\w+)`", table, re.M))
        self.assertEqual(components, named, "the table of section 2 lists every component of Components/Shared")

    def test_the_rules_of_the_skill(self):
        for rule in ('Variant="Variant.Outlined"', 'Margin="Margin.Dense"', "Spacing=\"3\"", "pa-4", "mb-4", "ErpTheme",
                     "Icons.Material.Outlined", "MoneyText", "InvoiceCalculator", "L.T(", "dotnet build", "1440px", "768px",
                     "Color.Error", "Variant.Filled"):
            with self.subTest(rule):
                self.assertIn(rule, self.skill)

    def test_agents_points_to_the_skill(self):
        agents = read(os.path.join(ROOT, "AGENTS.md"))
        self.assertIn(".claude/skills/mudblazor-erp-ui", agents)
        for rel in TEMPLATES.values():
            self.assertIn(rel.split("/")[-1], agents)
        claude = read(os.path.join(ROOT, "CLAUDE.md"))
        self.assertIn("mudblazor-erp-ui", claude)


class ApprovedPagesTests(unittest.TestCase):

    def test_the_templates_are_approved_in_the_inventory(self):
        pages = approved_pages()
        for rel in ("Pages/Home.razor", "Pages/ProductsPage.razor", "Pages/Sales/PosPage.razor", "Pages/Accounting/LedgerPage.razor"):
            self.assertIn(rel, pages)

    def test_every_approved_page_follows_the_rules(self):
        files = set(approved_pages())
        files |= {"Components/DataScreenDialog.razor"}
        for rel in sorted(files):
            path = ui_path(rel)
            with self.subTest(rel):
                self.assertTrue(os.path.isfile(path), rel)
                self.assertEqual(page_problems(rel, read(path)), [])

    def test_the_shared_fields_are_outlined_and_dense(self):
        for name in sorted(os.listdir(SHARED)):
            if name.endswith(".razor"):
                with self.subTest(name):
                    self.assertEqual(field_problems(read(os.path.join(SHARED, name))), [])

    def test_the_checks_find_a_bad_page(self):
        """The rules really catch what they forbid (a page written the old way)."""
        bad = ('<div class="screen"><MudTextField @bind-Value="x" Label="a" />'
               '<MudIcon Icon="@Icons.Material.Filled.Add" /><span style="color:#FF0000">ريال</span>'
               '@(line.Quantity * line.Price)</div>')
        problems = page_problems("Pages/X.razor", bad)
        for part in ("PageHeader", "old markup", "hex color", "inline style", "icon set Filled", "currency",
                     "InvoiceCalculator", "Variant.Outlined", "Margin.Dense"):
            with self.subTest(part):
                self.assertTrue(any(part in p for p in problems), problems)


if __name__ == "__main__":
    unittest.main()
