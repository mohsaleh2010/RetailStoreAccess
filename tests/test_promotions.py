"""Promotions and coupons (modPromotions, frmPromotions, frmCoupons, docs/114-Promotions-Coupons.md):
  * the tables: Promotions (PERCENT / BUY_GET, validity), Coupons, SalesInvoices.CouponID,
    SalesInvoiceDetails.PromotionID;
  * the mirror of the rules (tools/promotion_reference.py): the biggest promotion of each line, buy and get on the
    same product or another, the room of a line, the coupon after the promotions, its messages;
  * the code: the POS shows the promotion of each line and the coupon, PostSaleFromCart works them out again, adds them
    to the discounts and leaves them out of the user's limit; the same messages in VBA, Python and C#;
  * the web: the two screens, the sale of the web and of the Windows POS (xUnit: PromotionTests).
"""
import os
import re
import sys
import unittest
from datetime import date
from decimal import Decimal as D

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms as F
import forms_sales as FS
import gen_web
import master_en
import promotion_reference as R
from helpers import VbaModuleChecks
from schema import SCREEN_LIST, table

ROOT = os.path.join(HERE, "..")


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8") as fh:
        return fh.read()


def vba(name):
    return read("src", "vba", name + ".bas")


def proc(text, name):
    m = re.search(rf"^(?:Public |Private )?(?:Function|Sub) {name}\(.*?^End (?:Function|Sub)", text, re.M | re.S)
    assert m, name
    return m.group(0)


VBA = vba("modPromotions")
ENGINE = read("web", "src", "RetailStore.Domain", "Sales", "PromotionEngine.cs")
SALES_CS = read("web", "src", "RetailStore.Data", "Services", "SalesService.cs")
CART_CS = read("web", "src", "RetailStore.PosApp", "Offline", "PosCart.cs")


class MirrorTests(unittest.TestCase):

    def run_case(self, name):
        case = next(c for c in R.CASES if c[0] == name)
        return R.apply_promotions(case[1], case[2], case[3])

    def test_percent_promotions(self):
        self.assertEqual(self.run_case("category 10 %"), [(1, D("2.47")), (0, D(0))])
        self.assertEqual(self.run_case("all products, after the own discount"), [(2, D("4.20"))])   # (29.97 - 2) x 15 %
        self.assertEqual(self.run_case("min quantity in pieces"), [(3, D("20.00")), (0, D(0))])      # a box of 12 counts

    def test_buy_and_get(self):
        self.assertEqual(self.run_case("buy 2 get 1 of the same product"), [(4, D(16)), (0, D(0))])  # 7 pieces = 2 sets
        # 2 bought = 2 free of the other product at 50 %: both from its box of 6, in the order of the lines
        self.assertEqual(self.run_case("buy 1 get another at 50 %"), [(0, D(0)), (5, D(5)), (0, D(0))])
        self.assertEqual(self.run_case("never more than the room"), [(13, D(5))])

    def test_one_promotion_per_line_the_biggest_then_the_smaller_id(self):
        self.assertEqual(self.run_case("the biggest wins, a tie goes to the smaller id"), [(6, D(5)), (8, D(10))])
        self.assertEqual(self.run_case("out of dates and inactive"), [(12, D(2))])

    def test_the_coupon(self):
        got = [(R.coupon_problem(c, code, b, day), c and R.coupon_discount(c, b)) for c, code, b, day in R.COUPONS]
        self.assertEqual(got[0][0], "الكوبون «X1» غير موجود.")
        self.assertEqual(got[1][0], "الكوبون «OLD» غير ساري اليوم.")
        self.assertEqual(got[2][0], "الكوبون «ONCE» استُعمل العدد المسموح به.")
        self.assertEqual(got[3][0], "الكوبون «MIN» يحتاج فاتورة لا تقل عن 1,500.00.")
        self.assertEqual(got[4], ("", D("12.35")))       # 10 % of 123.45, half up
        self.assertEqual(got[5], ("", D(80)))            # never more than the invoice
        lines = [R.Line(1, 5, D(1), D(1), D(23)), R.Line(2, 6, D(3), D(1), D("11.5"), D(1))]
        self.assertEqual(R.coupon_base(lines, [(1, D("2.3")), (0, D(0))]), D("54.20"))   # 20.70 + 33.50

    def test_screen_checks_in_their_order(self):
        p = R.promotion_problem
        self.assertEqual(p("", None, None, 0, 0, 0, 1, None, None), "اختر نوع العرض.")
        self.assertEqual(p("PERCENT", None, None, 0, 0, 0, 1, date(2026, 2, 1), date(2026, 1, 1)), "تاريخ نهاية العرض قبل بدايته.")
        self.assertEqual(p("PERCENT", 1, 2, D("0.1"), 0, 0, 1, None, None), "اختر الصنف أو التصنيف، لا الاثنين.")
        self.assertEqual(p("BUY_GET", 1, None, 0, 2, 0, 1, None, None), "اكتب كمية الشراء وكمية الهدية.")
        self.assertEqual(R.coupon_setup_problem(D("0.1"), D(5), None, None), "اكتب نسبة الخصم أو مبلغه، واحدًا منهما.")
        self.assertEqual(R.coupon_setup_problem(0, D(5), None, None), "")


class SchemaTests(unittest.TestCase):

    def test_tables_and_links(self):
        self.assertEqual(table("Promotions").pk, ["PromotionID"])
        self.assertEqual(table("Coupons").pk, ["CouponID"])
        fields = {f.name: f for f in table("SalesInvoices").fields}
        self.assertEqual(fields["CouponID"].fk, "Coupons.CouponID")
        self.assertFalse(fields["CouponID"].required)
        fields = {f.name: f for f in table("SalesInvoiceDetails").fields}
        self.assertEqual(fields["PromotionID"].fk, "Promotions.PromotionID")
        promo = {f.name: f for f in table("Promotions").fields}
        self.assertEqual(promo["PromoType"].rule, 'In ("PERCENT","BUY_GET")')   # double quotes: the web reads the list

    def test_screens_and_permission(self):
        rows = {r[0]: r for r in SCREEN_LIST}
        self.assertEqual(rows["frmPromotions"][3], "PRODUCTS")
        self.assertEqual(rows["frmCoupons"][3], "PRODUCTS")
        self.assertEqual(F.SCREEN_PERMISSIONS["frmPromotions"], "PRODUCTS")
        self.assertIn("frmPromotions", master_en.SCREEN_NAMES_EN if hasattr(master_en, "SCREEN_NAMES_EN") else read("tools", "master_en.py"))

    def test_the_pos_shows_the_promotion_and_takes_a_coupon(self):
        pos = next(f for f in F.all_forms() if f.name == "frmPOS")
        names = {c.name for c in pos.controls}
        self.assertIn("txtCoupon", names)
        self.assertIn("خصم العرض", FS.POS_COLUMNS_TITLES)
        products = next(f for f in F.all_forms() if f.name == "frmProducts")
        self.assertIn("btnPromotions", {c.name for c in products.controls})


class CodeTests(unittest.TestCase):

    def test_the_sale_works_the_promotions_out_again_and_checks_the_coupon_before_the_totals(self):
        sale = proc(vba("modSales"), "PostSaleFromCart")
        self.assertIn("Optional ByVal CouponCode As String", sale)
        self.assertIn("If StockNoteID = 0 And QuotationID = 0 Then promoN = CartPromotions(", sale)
        self.assertLess(sale.index("CouponProblem(CouponCode"), sale.index("CalcRun(InvoiceDiscount + couponDisc"))
        self.assertIn("CheckDiscountAllowed(InvoiceDiscount, promoTotal, CustomerID)", sale)
        self.assertIn("rs!CouponID = couponID", sale)
        limit = proc(vba("modSales"), "CheckDiscountAllowed")
        self.assertIn("lineDisc - PromoDiscount + InvoiceDiscount", limit)

    def test_the_pos_recalculates_with_the_promotions_and_the_coupon(self):
        recalc = proc(vba("modPOS"), "RecalcPOS")
        self.assertIn("ApplyCartPromotions", recalc)
        self.assertIn("CouponProblem(CtlText(frm, \"txtCoupon\")", recalc)
        self.assertIn('CalcRun(Nz(frm!txtInvoiceDiscount.Value, 0) + couponDisc', recalc)
        self.assertLess(recalc.index("CouponProblem("), recalc.index("CalcRun("))
        save = proc(vba("modPOS"), "SavePOS")
        self.assertEqual(save.count('CouponCode:=CtlText(frm, "txtCoupon")'), 2)
        tables = proc(vba("modPOS"), "EnsureLocalTables")
        self.assertIn("PromoDiscount", tables)
        self.assertIn("PromotionID", tables)

    def test_the_screens_check_their_records(self):
        forms_vba = vba("modForms")
        self.assertIn("ValidatePromotion", forms_vba)
        self.assertIn("ValidateCoupon", forms_vba)

    def test_no_parameter_is_named_base(self):
        # LibreOffice (and VBA) read Base as a keyword (Option Base): CouponProblem once failed to compile
        for name in ("modPromotions", "modPOS", "modSales"):
            self.assertIsNone(re.search(r"\bBy(?:Val|Ref) Base\b", vba(name)), name)

    def test_the_messages_are_the_same_in_vba_python_and_csharp(self):
        messages = ["اختر نوع العرض.", "تاريخ نهاية العرض قبل بدايته.", "اكتب نسبة خصم العرض.", "اختر الصنف أو التصنيف، لا الاثنين.",
                    "اختر الصنف الذي يُشترى في العرض.", "اكتب كمية الشراء وكمية الهدية.", "اكتب نسبة خصم الهدية (100% = مجانًا).",
                    "تاريخ نهاية الكوبون قبل بدايته.", "اكتب نسبة الخصم أو مبلغه، واحدًا منهما.",
                    "» غير موجود.", "» غير ساري اليوم.", "» استُعمل العدد المسموح به.", "» يحتاج فاتورة لا تقل عن "]
        python = read("tools", "promotion_reference.py")
        for m in messages:
            with self.subTest(m):
                self.assertIn(m, VBA)
                self.assertIn(m, python)
                self.assertIn(m, ENGINE)

    def test_the_web_and_the_pc_follow_the_sale_of_access(self):
        self.assertIn("PromotionEngine.Apply(await PromotionsAsync(db), promoLines, saleDay)", SALES_CS)
        self.assertIn("bool promosApply = stockNoteId == 0 && quotationId == 0;", SALES_CS)
        self.assertLess(SALES_CS.index("PromotionEngine.CouponProblem("), SALES_CS.index("InvoiceCalculator.Calc(calcLines, sale.InvoiceDiscount + couponDisc"))
        self.assertIn("promoExempt", SALES_CS)
        check = CART_CS[CART_CS.index("ApplyPromotions();\n        string couponProblem"):]
        self.assertLess(check.index("CouponProblem()"), check.index("Calc"))


class WebTests(unittest.TestCase):

    def test_the_two_screens_are_on_the_web(self):
        screens = dict((form, route) for route, form in gen_web.WEB_SCREENS)
        self.assertEqual(screens["frmPromotions"], "promotions")
        self.assertEqual(screens["frmCoupons"], "coupons")
        nav = read("web", "src", "RetailStore.UI", "Layout", "NavGroups.cs")
        self.assertIn('"promotions"', nav)
        self.assertIn('"coupons"', nav)
        api = read("web", "src", "RetailStore.Web", "Api", "ApiEndpoints.cs")
        self.assertIn('MapScreen(secured, ScreenSpecs.Promotions, "PRODUCTS")', api)
        self.assertIn('MapScreen(secured, ScreenSpecs.Coupons, "PRODUCTS")', api)
        rules = read("web", "src", "RetailStore.Data", "Services", "DataScreenService.cs")
        self.assertIn("Promotions pr => ValidatePromotion(pr)", rules)

    def test_the_pos_page_and_the_pc_show_the_coupon(self):
        page = read("web", "src", "RetailStore.UI", "Pages", "Sales", "PosPage.razor")
        self.assertIn("CouponCode", page)
        self.assertIn("PromoDiscount", page)
        pc = read("web", "src", "RetailStore.PosApp", "Pages", "SalePage.razor")
        self.assertIn("cart.CouponCode", pc)

    def test_the_vectors_of_csharp_are_those_of_python(self):
        vectors = read("web", "tests", "RetailStore.Tests", "Generated", "Vectors.g.cs")
        self.assertEqual(vectors.count("new PromoHit("), sum(len(c[2]) for c in R.CASES))
        self.assertIn('"الكوبون «MIN» يحتاج فاتورة لا تقل عن 1,500.00."', vectors)


class Static_modPromotions(VbaModuleChecks, unittest.TestCase):
    module_name = "modPromotions"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
