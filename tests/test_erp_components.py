"""Plan 8, phase 8C (docs/93): the general components of the web (list, record and form pages, side panel, line editor)
and their application to the sales invoices and the products.
  * the schema: SavedViews and DocumentDrafts, their Employees field unenforced (the 32-index limit of Access);
  * gen_web writes the columns, totals, cell edits and filters of every data screen (ListColumns / FilterFields);
  * the old DataScreen component is gone (one design, docs/89 decision 1) and every data screen page uses ErpDataScreen;
  * the keyboard script is loaded from the package, nothing from a CDN; the user's own API operations live under /me/;
  * the record pages check the permission of their Access form and the warehouse scope (docs/92)."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "tools"))

import relations as R  # noqa: E402
from schema import table  # noqa: E402

WEB = os.path.join(ROOT, "web", "src")


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8-sig") as f:
        return f.read()


def ui(*parts):
    return read("web", "src", "RetailStore.UI", *parts)


class SchemaTests(unittest.TestCase):

    def test_saved_views_and_drafts(self):
        v = table("SavedViews")
        self.assertEqual([f.name for f in v.fields][:5], ["ViewID", "EmployeeID", "ScreenKey", "ViewName", "Content"])
        self.assertTrue(any(i.unique and i.fields == ["EmployeeID", "ScreenKey", "ViewName"] for i in v.indexes))
        d = table("DocumentDrafts")
        self.assertTrue(any(i.unique and i.fields == ["EmployeeID", "DocKind", "DocKey"] for i in d.indexes))
        self.assertIn(("SavedViews", "EmployeeID"), R.UNENFORCED)
        self.assertIn(("DocumentDrafts", "EmployeeID"), R.UNENFORCED)

    def test_the_sql_server_script_and_the_web_model_have_them(self):
        sql = read("dist", "sql", "RetailStore_Schema.sql")
        self.assertIn("SavedViews", sql)
        self.assertIn("DocumentDrafts", sql)
        ents = read("web", "src", "RetailStore.Data", "Generated", "Entities.g.cs")
        self.assertIn("public partial class SavedViews", ents)
        self.assertIn("public partial class DocumentDrafts", ents)


class GeneratedListTests(unittest.TestCase):

    def setUp(self):
        self.code = read("web", "src", "RetailStore.Data", "Generated", "Screens.g.cs")

    def products(self):
        start = self.code.index('Table = "Products"')
        return self.code[start:self.code.index("        Fields =", start)]

    def test_every_screen_has_list_columns_and_filters(self):
        screens = self.code.count("public static readonly ScreenSpec<")
        self.assertGreater(screens, 0)
        self.assertEqual(self.code.count("ListColumns ="), screens)
        self.assertEqual(self.code.count("FilterFields ="), screens)
        self.assertEqual(self.code.count("DefaultColumns ="), screens)

    def test_products_columns_totals_and_cell_edits(self):
        p = self.products()
        self.assertRegex(p, r'new\("SellingPrice", "[^"]+", ColumnKind\.Money, Editable: true\)')
        self.assertRegex(p, r'new\("CurrentQuantity", "[^"]+", ColumnKind\.Quantity, Total: true\)')
        self.assertNotRegex(p, r'new\("MinimumQuantity"[^)]*Total: true')
        self.assertNotRegex(p, r'new\("ProductID"')                       # the key is never a column
        filters = re.search(r"FilterFields = \[([^\]]*)\]", p).group(1)
        for f in ("CategoryID", "UnitID", "SupplierID", "TrackStock"):
            self.assertIn('"%s"' % f, filters)
        self.assertNotIn('"IsActive"', filters)                           # the tabs show it


class ComponentTests(unittest.TestCase):

    def test_one_design_for_the_data_screens(self):
        self.assertFalse(os.path.exists(os.path.join(WEB, "RetailStore.UI", "Components", "DataScreen.razor")))
        for page in ("CustomersPage.razor", "SuppliersPage.razor", "WarehousesPage.razor", "ProductsPage.razor"):
            with self.subTest(page):
                self.assertIn("<ErpDataScreen", ui("Pages", page))
        self.assertIn("<ErpDataScreen", ui("Pages", "Admin", "UsersPage.razor"))
        self.assertIn('FullPageRoute="products"', ui("Pages", "ProductsPage.razor"))

    def test_the_components_exist(self):
        for name in ("ErpListPage", "ErpRecordPage", "ErpFormPage", "ErpDataScreen", "DataForm", "LineEditor", "SidePanel",
                     "ActivityTimeline", "ConfirmDialog", "KeyboardShortcuts"):
            with self.subTest(name):
                self.assertTrue(os.path.exists(os.path.join(WEB, "RetailStore.UI", "Components", "Erp", name + ".razor")))

    def test_sales_and_products_use_them(self):
        self.assertIn("<ErpListPage", ui("Pages", "Sales", "SalesListPage.razor"))
        inv = ui("Pages", "Sales", "InvoicePage.razor")
        self.assertIn("<ErpRecordPage", inv)
        self.assertIn('OpenProblemAsync(employee, "frmSalesInvoice")', inv)
        self.assertIn("VisibleAsync(Id, only)", inv)                     # docs/92: ALL_WAREHOUSES
        self.assertIn('Table="SalesInvoices"', inv)
        rec = ui("Pages", "ProductRecordPage.razor")
        self.assertIn('@page "/products/{Id:int}"', rec)
        self.assertIn("showCost = scope.Cost", rec)
        form = ui("Pages", "ProductFormPage.razor")
        self.assertIn('@page "/products/new"', form)
        self.assertIn('DraftKind="RECORD"', form)
        self.assertIn("NeedsConfirmation", form)

    def test_the_form_page_warns_and_keeps_a_draft(self):
        f = ui("Components", "Erp", "ErpFormPage.razor")
        self.assertIn("<NavigationLock", f)
        self.assertIn("AutosaveSeconds", f)
        self.assertIn("Drafts.DeleteAsync", f)

    def test_the_keys_script_is_in_the_package_and_loaded(self):
        self.assertTrue(os.path.exists(os.path.join(WEB, "RetailStore.Theme", "wwwroot", "retailstore-keys.js")))
        app = read("web", "src", "RetailStore.Web", "Components", "App.razor")
        self.assertIn("retailstore-keys.js", app)
        self.assertNotRegex(app, r"https?://")
        js = read("web", "src", "RetailStore.Theme", "wwwroot", "retailstore-keys.js")
        self.assertNotRegex(js, r"https?://")

    def test_the_css_has_the_new_classes_and_their_print_rules(self):
        css = read("web", "src", "RetailStore.Theme", "wwwroot", "retailstore-theme.css")
        for cls in (".rs-kpis", ".rs-tabs", ".rs-record-head", ".rs-form-bar", ".rs-line-table", ".rs-side-panel", ".rs-bulk"):
            with self.subTest(cls):
                self.assertIn(cls, css)
        self.assertGreaterEqual(css.count("@media print"), 2)

    def test_the_users_own_operations_are_under_me(self):
        api = read("web", "src", "RetailStore.Web", "Api", "ListsApi.cs")
        for route in re.findall(r'Map(?:Get|Post|Put|Delete)\("([^"]+)"', api):
            with self.subTest(route):
                if route.startswith("/me/"):
                    continue
                self.assertEqual(route, "/sales-invoices/list")
        self.assertIn('.Needs("SALES_VIEW", "frmSalesInvoice")', api)


class ConversionTests(unittest.TestCase):

    def test_sales_invoices_and_products_are_finished_in_8c(self):
        import web_nav
        self.assertEqual(web_nav.DONE["frmSalesInvoice"], "8ج")
        self.assertEqual(web_nav.DONE["frmProducts"], "8ج")


if __name__ == "__main__":
    unittest.main()
