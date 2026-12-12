"""Sizes and colours (modVariants, frmProductVariants, docs/120-Sizes-Colours.md, module 11 of docs/69):
  * the product fields HasVariants / ParentProductID / VariantSize / VariantColor, the screen and its permission PRODUCTS;
  * the mirror of the rules (tools/variant_reference.py): the values typed, the pairs, the name, the code, the checks;
  * the saved query VariantStockQuery on the SQLite mirror: only the variants of a model, never a product without variants;
  * the code: the same checks, order and messages in VBA, C# and Python; the variants and the model in one transaction;
    the sale posting untouched; the in-Access test;
  * the web: the page /product-variants, the service and the API (xUnit: VariantTests).
"""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms as F
import variant_reference as R
from access_sqlite import AccessOnSqlite, day
from helpers import VbaModuleChecks
from schema import SCREEN_LIST, table
from sim import Store

ROOT = os.path.join(HERE, "..")


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8") as fh:
        return fh.read()


def proc(text, name):
    m = re.search(rf"^(?:Public |Private )?(?:Function|Sub) {name}\(.*?^End (?:Function|Sub)", text, re.M | re.S)
    assert m, name
    return m.group(0)


VBA = read("src", "vba", "modVariants.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "VariantService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "Stock", "ProductVariantsPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "VariantsApi.cs")
XUNIT = read("web", "tests", "RetailStore.Tests", "VariantTests.cs")


class MirrorTests(unittest.TestCase):

    def test_values_typed(self):
        self.assertEqual(R.value_list("S, M\r\nm، L "), ["S", "M", "L"])
        self.assertEqual(R.value_list(""), [])
        self.assertEqual(R.value_list(" , ,\n"), [])

    def test_pairs(self):
        self.assertEqual(R.combos(["S", "M"], ["أحمر", "أزرق"]),
                         [("S", "أحمر"), ("S", "أزرق"), ("M", "أحمر"), ("M", "أزرق")])
        self.assertEqual(R.combos(["38"], []), [("38", "")])
        self.assertEqual(R.combos([], ["أسود"]), [("", "أسود")])
        self.assertEqual(R.case_pairs("", ""), [])
        self.assertEqual(R.case_pairs(" XL ,xl, XXL ", "Red"), [("XL", "Red"), ("XXL", "Red")])

    def test_name_and_code(self):
        self.assertEqual(R.variant_name("قميص", "M", ""), "قميص - M")
        self.assertEqual(R.variant_name("قميص", "", "أحمر"), "قميص - أحمر")
        self.assertEqual(R.variant_name("قميص", "M", "أحمر"), "قميص - M - أحمر")
        self.assertEqual(len(R.variant_name("x" * 200, "M", "")), 150)
        self.assertEqual(R.variant_code("TS", 3), "TS-03")
        self.assertEqual(R.variant_code("A" * 30, 1), "A" * 27 + "-01")
        self.assertEqual(R.variant_code("TS", 120), "TS-120")
        self.assertEqual(R.next_codes("TS", 3, ["ts-02"]), ["TS-01", "TS-03", "TS-04"])

    def test_the_checks_in_their_order(self):
        self.assertEqual(R.generate_problem(0, False, ["S"], [], False, 0, []), R.MSG_MODEL)
        self.assertEqual(R.generate_problem(5, True, ["S"], [], False, 0, []), R.MSG_IS_VARIANT)
        self.assertEqual(R.generate_problem(5, False, [], [], False, 0, []), R.MSG_NO_LISTS)
        self.assertEqual(R.generate_problem(5, False, ["x" * 21], [], False, 0, []), R.MSG_SIZE_LONG + "x" * 21)
        self.assertEqual(R.generate_problem(5, False, [], ["y" * 31], False, 0, []), R.MSG_COLOR_LONG + "y" * 31)
        self.assertEqual(R.generate_problem(5, False, ["S"], [], False, 3, []), R.MSG_HAS_STOCK)
        # a model already with variants keeps its stock counted on the variants: no stock check
        self.assertEqual(R.generate_problem(5, False, ["S"], [], True, 3, []), "")
        self.assertEqual(R.generate_problem(5, False, ["s"], ["RED"], True, 0, [("S", "red")]), R.MSG_ALL_EXIST)
        self.assertEqual(R.generate_problem(5, False, ["S", "L"], ["red"], True, 0, [("S", "red")]), "")

    def test_the_vectors_reach_xunit(self):
        vectors = read("web", "tests", "RetailStore.Tests", "Generated", "Vectors.g.cs")
        self.assertIn("Variants =", vectors)
        self.assertIn('"S|أحمر"', vectors)
        self.assertIn("Vectors.Variants", XUNIT)


class QueryTests(unittest.TestCase):
    """A model with two variants, and a product without variants."""

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        self.s = Store(self.c, now=day(0, 9))
        common = dict(CategoryID=1, UnitID=1, PurchasePrice=60, AverageCost=0, MinimumQuantity=0, TrackStock=1,
                      VATCategory="S")
        self.model = self.s.insert("Products", ProductCode="TS", ProductName="قميص تجربة", SellingPrice=100,
                                   CurrentQuantity=0, IsActive=0, HasVariants=1, **common)
        self.s.insert("Products", ProductCode="TS-01", ProductName="قميص تجربة - S - أحمر", SellingPrice=100,
                      CurrentQuantity=4, IsActive=1, ParentProductID=self.model, VariantSize="S", VariantColor="أحمر",
                      **common)
        self.s.insert("Products", ProductCode="TS-02", ProductName="قميص تجربة - M - أحمر", SellingPrice=100,
                      CurrentQuantity=6, IsActive=1, ParentProductID=self.model, VariantSize="M", VariantColor="أحمر",
                      **common)
        self.plain = self.s.insert("Products", ProductCode="PLAIN-1", ProductName="صنف بلا مقاسات", SellingPrice=10,
                                   CurrentQuantity=5, IsActive=1, **common)

    def test_only_the_variants_of_a_model(self):
        rows = self.c.execute("SELECT ModelCode, ProductCode, VariantSize, CurrentQuantity FROM VariantStockQuery "
                              "ORDER BY ProductCode").fetchall()
        self.assertEqual(rows, [("TS", "TS-01", "S", 4), ("TS", "TS-02", "M", 6)])
        self.assertEqual(self.c.execute("SELECT Count(*) FROM VariantStockQuery WHERE ProductID = ?",
                                        (self.plain,)).fetchone(), (0,))
        self.assertEqual(self.c.execute("SELECT Sum(CurrentQuantity) FROM VariantStockQuery WHERE ModelID = ?",
                                        (self.model,)).fetchone(), (10,))


class SchemaAndScreenTests(unittest.TestCase):

    def test_product_fields(self):
        products = {f.name: f for f in table("Products").fields}
        self.assertEqual(products["HasVariants"].default, "False")
        self.assertIsNone(products["ParentProductID"].fk)          # no relationship: the 32-index limit of Products
        self.assertEqual((products["VariantSize"].size, products["VariantColor"].size), (20, 30))
        self.assertTrue(any(ix.fields == ["ParentProductID"] for ix in table("Products").indexes))

    def test_screen_permission_and_report(self):
        self.assertIn(("frmProductVariants", "المقاسات والألوان", "المخزون", "PRODUCTS", True, True, False), SCREEN_LIST)
        self.assertEqual(F.SCREEN_PERMISSIONS["frmProductVariants"], "PRODUCTS")
        forms = {m.name: m for m in F.all_forms()}
        self.assertIn("btnVariants", {c.name for c in forms["frmInventory"].controls})
        self.assertIn("cboModel", {c.name for c in forms["frmProductVariants"].controls})
        keys = {r.key: r.query for r in F.REPORTS}
        self.assertEqual(keys["VARIANT_STOCK"], "VariantStockQuery")
        self.assertIn("VARIANT_STOCK", dict(F.REPORT_GROUPS)["المخزون"])

    def test_the_model_list_never_offers_a_variant(self):
        import forms_variants
        self.assertIn("p.ParentProductID Is Null", forms_variants.MODEL_ROWS)


class CodeTests(unittest.TestCase):

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in R.GENERATE_MESSAGES + [R.MSG_NO_VARIANTS, R.MSG_PRICE]:
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)
        for msg in ("لا تملك صلاحية الإضافة في شاشة المقاسات والألوان.",
                    "لا تملك صلاحية التعديل في شاشة المقاسات والألوان."):
            self.assertIn(msg, VBA)
            self.assertIn(msg, SERVICE)

    def test_same_order_of_the_checks(self):
        body = proc(VBA, "GenerateVariantsProblem")
        at = [body.index(m) for m in R.GENERATE_MESSAGES]
        self.assertEqual(at, sorted(at))
        body = SERVICE[SERVICE.index("public async Task<string> GenerateVariantsProblemAsync"):]
        at = [body.index(m) for m in R.GENERATE_MESSAGES]
        self.assertEqual(at, sorted(at))
        body = proc(VBA, "VariantPriceProblem")
        self.assertLess(body.index(R.MSG_MODEL), body.index(R.MSG_NO_VARIANTS))
        self.assertLess(body.index(R.MSG_NO_VARIANTS), body.index(R.MSG_PRICE))

    def test_variants_and_the_model_in_one_transaction(self):
        body = proc(VBA, "GenerateVariants")
        self.assertLess(body.index("GenerateVariantsProblem"), body.index("ws.BeginTrans"))
        self.assertLess(body.index("rs.Update"), body.index("HasVariants = True, IsActive = False"))
        self.assertLess(body.index("HasVariants = True, IsActive = False"), body.index("ws.CommitTrans"))
        self.assertIn("rs!ParentProductID = ModelID", body)
        self.assertIn("rs!CurrentQuantity = 0", body)
        self.assertIn("BeginTransactionAsync", SERVICE)
        self.assertIn("model.IsActive = false", SERVICE)

    def test_the_sale_posting_is_untouched(self):
        for module in ("modSales", "modPOS", "modPurchases"):
            self.assertNotIn("ParentProductID", read("src", "vba", f"{module}.bas"), module)
        self.assertNotIn("ParentProductID", read("web", "src", "RetailStore.Data", "Services", "SalesService.cs"))

    def test_the_in_access_test_is_run(self):
        self.assertIn('"TestVariants"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestVariants"))


class WebTests(unittest.TestCase):

    def test_page_and_api(self):
        self.assertIn('@page "/product-variants"', PAGE)
        self.assertIn("Variants.OpenProblemAsync", PAGE)
        self.assertIn("<PageHeader", PAGE)
        for op in ("VariantModels", "ModelVariants", "GenerateVariants", "ApplyVariantPrice"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count('.Needs("PRODUCTS"'), API.count(".WithSummary("))
        self.assertIn('"product-variants", "frmProductVariants"',
                      read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs"))
        self.assertIn("VariantsApi.Map", read("web", "src", "RetailStore.Web", "Api", "ApiEndpoints.cs"))


class Static_modVariants(VbaModuleChecks, unittest.TestCase):
    module_name = "modVariants"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
