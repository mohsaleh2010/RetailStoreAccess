"""Plan 8, phase 8F-1 (docs/96): the master data screens of stock, treasury and accounts on the web.
  * every data screen of phase 8F is a row of gen_web.WEB_SCREENS (label settings come with the barcode labels in 8F-2),
    converted in web_nav.CONVERSION and has its page;
  * the checks of modProductUnits.ProductUnitProblem / modPriceLists.PriceListItemProblem are in DataScreenService with the
    same messages in the same order;
  * the order of the Access lists is translated (a field of a joined table = the field of t that joins it);
  * the child tables are lists of their parent record (ErpDataScreen ParentField), and the API maps the new screens with the
    permission of their Access form, never twice the name of an operation;
  * a text key (Currencies) is generated with TextKeys and its audit keeps the text."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "tools"))

import forms as F  # noqa: E402
import gen_web  # noqa: E402
import web_nav  # noqa: E402

UI = os.path.join(ROOT, "web", "src", "RetailStore.UI")
PHASE_8F1 = ["frmCategories", "frmUnits", "frmProductUnits", "frmPriceLists", "frmPriceListItems", "frmExpenseTypes",
             "frmCashBoxes", "frmCashBoxUsers", "frmStockParties", "frmBanks", "frmCostCenters", "frmCurrencies",
             "frmCurrencyRates"]
CHILDREN = {"CashBoxesPage.razor": ("CashBoxUsers", "CashBoxID"), "CurrenciesPage.razor": ("CurrencyRates", "CurrencyCode"),
            "PriceListRecordPage.razor": ("PriceListItems", "PriceListID")}


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8-sig") as f:
        return f.read()


def pages():
    out = {}
    for base, _, files in os.walk(os.path.join(UI, "Pages")):
        for f in files:
            if f.endswith(".razor"):
                with open(os.path.join(base, f), encoding="utf-8-sig") as h:
                    out[f] = h.read()
    return out


def vba_messages(module, function):
    text = read("src", "vba", module)
    body = re.search(r"Public Function " + function + r"\(.*?End Function", text, re.S).group(0)
    found = re.findall(function + r' = ("(?:[^"\n]|"")+"(?: & \w+ & "(?:[^"\n]|"")+")?)', body)
    out = []
    for m in found:
        text = re.sub(r'" & (\w+) & "', r'" & \1 & "', m)[1:-1].replace('""', '"')
        if re.search("[\u0600-\u06FF]", text):
            out.append(text)
    return out


class ScreensTests(unittest.TestCase):
    def test_every_screen_of_the_phase_is_on_the_web(self):
        web = dict((name, route) for route, name in gen_web.WEB_SCREENS)
        all_pages = pages()
        routes = {m for t in all_pages.values() for m in re.findall(r'@page "/([^"]*)"', t)}
        for name in PHASE_8F1:
            self.assertIn(name, web, name)
            kind, phase, links, service = web_nav.CONVERSION[name]
            self.assertEqual(phase, "8و")
            self.assertEqual([r for r, _c in links], [web[name]], name)
            self.assertEqual(service, "DataScreenService")
            self.assertIn(web[name], routes, name)
        # still for 8F-2: the documents and the barcode labels
        for name in ["frmStockCount", "frmStockDocument", "frmStockNote", "frmBarcodeLabels", "frmLabelSettings"]:
            self.assertEqual(web_nav.CONVERSION[name][1], "8و")

    def test_the_order_of_the_access_lists(self):
        by = {s.name: s for s in F.DATA_SCREENS}
        self.assertEqual(gen_web.order_fields(by["frmCashBoxes"]), [("BoxType", True), ("BoxName", False)])
        self.assertEqual(gen_web.order_fields(by["frmProductUnits"]), [("ProductID", False), ("UnitFactor", False)])
        self.assertEqual(gen_web.order_fields(by["frmCashBoxUsers"]), [("CashBoxID", False), ("EmployeeID", False)])
        self.assertEqual(gen_web.order_fields(by["frmCurrencyRates"]), [("RateDate", True), ("CurrencyCode", False)])
        screens = read("web", "src", "RetailStore.Data", "Generated", "Screens.g.cs")
        self.assertIn("OrderBy = q => q.OrderByDescending(e => e.BoxType).ThenBy(e => e.BoxName),", screens)

    def test_a_text_key_is_generated_with_textkeys(self):
        screens = read("web", "src", "RetailStore.Data", "Generated", "Screens.g.cs")
        self.assertIn("KeyOf = e => TextKeys.Of(e.CurrencyCode),", screens)
        self.assertIn("KeyTextOf = e => e.CurrencyCode,", screens)
        service = read("web", "src", "RetailStore.Data", "Services", "DataScreenService.cs")
        self.assertNotIn("key.ToString()", service)              # the audit writes spec.AuditKey (the text of a text key)
        self.assertEqual(service.count("spec.AuditKey("), 3)


class ChecksTests(unittest.TestCase):
    def check(self, module, function, csharp):
        service = read("web", "src", "RetailStore.Data", "Services", "DataScreenService.cs")
        body = re.search(r"Task<SaveResult\?> " + csharp + r"\(.*?\n    }\n", service, re.S).group(0)
        messages = vba_messages(module, function)
        self.assertTrue(messages)
        places = []
        for m in messages:
            if "\" & code & \"" in m:
                parts = m.split("\" & code & \"")
                self.assertIn(f'"{parts[0]}" + code + "{parts[1]}"', body)
                places.append(body.index(parts[0]))
            else:
                self.assertIn(f'"{m}"', body, m)
                places.append(body.index(f'"{m}"'))
        self.assertEqual(places, sorted(places), "the order of the checks")

    def test_product_unit(self):
        self.check("modProductUnits.bas", "ProductUnitProblem", "ValidateProductUnitAsync")

    def test_price_list_item(self):
        self.check("modPriceLists.bas", "PriceListItemProblem", "ValidatePriceListItemAsync")

    def test_both_run_in_the_save_before_the_unique_check(self):
        service = read("web", "src", "RetailStore.Data", "Services", "DataScreenService.cs")
        save = service[service.index("public async Task<SaveResult> SaveAsync"):]
        self.assertLess(save.index("ValidateProductUnitAsync(db, pu)"), save.index("UniqueAsync(db, spec"))
        self.assertLess(save.index("ValidatePriceListItemAsync(db, pli)"), save.index("UniqueAsync(db, spec"))


class ChildTablesTests(unittest.TestCase):
    def test_children_are_lists_of_their_parent(self):
        all_pages = pages()
        for page, (child, field) in CHILDREN.items():
            text = all_pages[page]
            self.assertRegex(text, rf'<ErpDataScreen T="{child}" Spec="ScreenSpecs.{child}" ParentField="{field}" ParentValue="[^"]+" '
                                   r'Embedded="true"', page)
        self.assertIn('ParentField="ProductID"', all_pages["ProductRecordPage.razor"])
        screen = read("web", "src", "RetailStore.UI", "Components", "Erp", "ErpDataScreen.razor")
        self.assertIn("copy.Filters[ParentField]", screen)        # the list keeps the rows of the parent
        self.assertIn("parent.Set(current, ParentValue)", screen)  # a new row starts on it
        self.assertIn("Append(ParentField)", screen)               # and the field is locked
        self.assertIn("if (Embedded)\n        {\n            return;", read("web", "src", "RetailStore.UI", "Components", "Erp",
                                                                        "ErpListPage.razor"))

    def test_the_api_maps_the_new_screens_with_their_permission(self):
        api = read("web", "src", "RetailStore.Web", "Api", "ApiEndpoints.cs")
        mapped = dict(re.findall(r'MapScreen\(secured, ScreenSpecs\.(\w+), "(\w+)"', api))
        tables = {s.name: s.table for s in F.DATA_SCREENS}
        for name in PHASE_8F1:
            if tables[name] in ("Currencies", "Banks"):          # a text key; GET /banks = the balances (TreasuryApi)
                self.assertNotIn(tables[name], mapped)
                continue
            self.assertEqual(mapped[tables[name]], F.SCREEN_PERMISSIONS[name], name)


if __name__ == "__main__":
    unittest.main()
