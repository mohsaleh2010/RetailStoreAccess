"""Batch 8.0 (docs/89): the layout of the data screens (sections, tabs, page mode) in tools/gen_web.py, the generated
spec, the fix of the required message on opening a dialog, the side menu and the new templates E / F / G / P / T."""
import copy
import os
import re
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))

import gen_web  # noqa: E402

WEB = os.path.join(ROOT, "web", "src")


def read(*parts):
    with open(os.path.join(WEB, *parts), encoding="utf-8-sig") as fh:
        return fh.read()


def screen(name):
    return next(s for _route, s in gen_web.web_screens() if s.name == name)


class FormLayoutTests(unittest.TestCase):

    def test_every_layout_is_of_a_web_screen_and_known_values(self):
        names = {s.name for _route, s in gen_web.web_screens()}
        for name, layout in gen_web.WEB_FORM_LAYOUT.items():
            with self.subTest(name):
                self.assertIn(name, names)
                self.assertIn(layout["mode"], gen_web.FORM_MODES)
                self.assertIn(layout["style"], gen_web.FORM_STYLES)
                self.assertTrue(layout["noun"])
                gen_web.form_sections(screen(name))     # every field in exactly one section

    def test_a_field_in_two_sections_or_in_none_is_refused(self):
        s = screen("frmSuppliers")
        saved = copy.deepcopy(gen_web.WEB_FORM_LAYOUT["frmSuppliers"])
        try:
            sections = gen_web.WEB_FORM_LAYOUT["frmSuppliers"]["sections"]
            sections[1][1].append(sections[0][1][0])
            with self.assertRaisesRegex(ValueError, "two sections"):
                gen_web.form_sections(s)
            sections[1][1].pop()
            sections[0][1].pop(0)
            with self.assertRaisesRegex(ValueError, "no section"):
                gen_web.form_sections(s)
            sections[0][1].append("NoSuchField")
            with self.assertRaisesRegex(ValueError, "not a field"):
                gen_web.form_sections(s)
        finally:
            gen_web.WEB_FORM_LAYOUT["frmSuppliers"] = saved

    def test_the_generated_specs_carry_the_layout(self):
        text = read("RetailStore.Data", "Generated", "Screens.g.cs")
        self.assertIn('RecordNoun = "المنتج", NewTitle = "منتج جديد", FormMode = FormMode.Page, FormStyle = FormStyle.Tabs', text)
        self.assertIn("Single = true, SingleKey = 1", text)
        self.assertIn('Section = "باركود الميزان"', text)


class DialogFocusTests(unittest.TestCase):

    def test_no_autofocus_in_a_dialog_and_the_dialog_gives_the_focus_to_its_first_field(self):
        dialog = read("RetailStore.UI.Kit", "Components", "Shared", "EntityDialog.razor")
        self.assertIn("DefaultFocus=\"DefaultFocus.None\"", dialog)
        self.assertIn("erp.focusFirstField", dialog)
        fields = read("RetailStore.UI", "Components", "DataScreenFields.razor")
        self.assertNotIn("AutoFocus", fields, "a field with AutoFocus lost the focus to the dialog and showed its required message")
        self.assertIn("data-erp-first", fields)
        self.assertIn("focusFirstField", read("RetailStore.UI.Kit", "wwwroot", "erp.js"))


class MenuAndTemplatesTests(unittest.TestCase):

    def test_the_menu_folds_and_remembers(self):
        layout = read("RetailStore.UI", "Layout", "MainLayout.razor")
        self.assertIn("DrawerVariant.Mini", layout)
        state = read("RetailStore.UI", "Layout", "NavState.cs")
        for key in ('"fav"', '"recent"', '"folded"'):
            self.assertIn(key, state)
        self.assertIn('@page "/section/{Key}"', read("RetailStore.UI", "Pages", "SectionPage.razor"))

    def test_the_pilots_use_their_components(self):
        pilots = {
            ("Pages", "Accounting", "AccountsPage.razor"): "<TreeBrowser ",
            ("Pages", "Stock", "TransfersPage.razor"): "<DocLifecycle ",
            ("Pages", "Sales", "InvoicePrintPage.razor"): "<PrintSheet ",
            ("Pages", "Sales", "TouchPage.razor"): "<TouchTile ",
            ("Components", "TouchPayDialog.razor"): "<NumPad ",          # 8L: the number pad is frmTouchPay (docs/110)
            ("Components", "DataScreenRecord.razor"): "<SettingsLayout ",
        }
        for parts, tag in pilots.items():
            with self.subTest(parts[-1]):
                text = read("RetailStore.UI", *parts)
                self.assertIn(tag, text)
                self.assertNotRegex(text, r"#[0-9A-Fa-f]{6}\b")
                self.assertNotIn("style=", text.lower())

    def test_the_print_sheet_has_a_page_per_paper(self):
        css = read("RetailStore.UI.Kit", "wwwroot", "erp.css")
        for paper in ("sheet-a4", "sheet-a5", "sheet-receipt"):
            self.assertRegex(css, r"@page %s\b" % re.escape(paper))

    def test_the_touch_sale_posts_through_the_sales_service(self):
        text = read("RetailStore.UI", "Pages", "Sales", "TouchPage.razor")
        self.assertIn("Sales.PostSaleAsync(", text)
        self.assertIn("InvoiceLines.Calculate(", text)
        # 8L (docs/110): the route chooses the restaurant (frmTouchPOS) or the cafe (frmCafePOS)
        self.assertIn("Touch.OpenProblemAsync(EmployeeId, Cafe)", text)
        service = read("RetailStore.Data", "Services", "TouchService.cs")
        self.assertIn('RestaurantForm = "frmTouchPOS"', service)
        self.assertIn('CafeForm = "frmCafePOS"', service)


if __name__ == "__main__":
    unittest.main()
