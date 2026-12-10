"""Plan 8, batch 8L (docs/110-Web-Touch-POS.md): the restaurant and cafe touch screens on the web.
  * TouchOrder (RetailStore.Domain) speaks as modTouchPOS: the order texts, the delivery checks, the change line, the sizes,
    the cafe notes, the add-on note, the card method, the tables and the quick amounts of the Access forms;
  * PostSaleAsync checks the screen of the order (frmTouchPOS / frmCafePOS) and TouchOrderProblem before the checks of
    PostSaleFromCart, as modPOS.SavePOS does, and writes the order fields PostSaleFromCart writes;
  * the page /touch and /cafe keeps the order of the module (cash through the pay dialog, card at the exact total), the
    pay pad keeps two decimals and nine characters (PayAppend), and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/TouchTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms  # noqa: E402
import forms_touch  # noqa: E402
import schema  # noqa: E402
from test_currency import proc  # noqa: E402
from test_web_cheques import method  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

DOMAIN = "web/src/RetailStore.Domain/Sales/TouchOrder.cs"
SERVICE = "web/src/RetailStore.Data/Services/TouchService.cs"
SALES = "web/src/RetailStore.Data/Services/SalesService.cs"
PAGE = "web/src/RetailStore.UI/Pages/Sales/TouchPage.razor"
PAY = "web/src/RetailStore.UI.Kit/Components/Touch/TouchPayDialog.razor"
ITEM = "web/src/RetailStore.UI.Kit/Components/Touch/CafeItemDialog.razor"
API = "web/src/RetailStore.Web/Api/TouchApi.cs"
WORK = "web/src/RetailStore.UI/Services/WorkPages.cs"
MODULE = "src/vba/modTouchPOS.bas"


def touch(name):
    return proc(read(MODULE), name)


def rule_text(table, field):
    for t in schema.TABLES:
        if t.name == table:
            for f in t.fields:
                if f.name == field:
                    return f.rule_text
    raise KeyError(field)


class MessagesTests(unittest.TestCase):
    def test_every_text_of_the_rules_is_one_of_the_module(self):
        code = read(MODULE)
        texts = arabic_literals(read(DOMAIN))
        self.assertGreater(len(texts), 15)
        for t in texts - {rule_text("SalesInvoices", "OrderType")}:
            with self.subTest(t):
                self.assertIn(t, code)

    def test_the_bad_order_type_is_the_rule_of_the_field(self):
        self.assertIn('BadOrderType = "%s"' % rule_text("SalesInvoices", "OrderType"), read(DOMAIN))

    def test_the_constants_are_those_of_the_module_and_its_forms(self):
        code, domain = read(MODULE), read(DOMAIN)
        notes = re.search(r'CAFE_NOTES As String = "([^"]+)"', code).group(1).split("|")
        self.assertIn("CafeNotes = [%s]" % ", ".join('"%s"' % n for n in notes), domain)
        self.assertIn('DEFAULT_ORDER_TYPE As String = "DINE_IN"', code)
        self.assertIn("RestaurantDefault = DineIn", domain)
        self.assertIn('CAFE_ORDER_TYPE As String = "TAKEAWAY"', code)
        self.assertIn("CafeDefault = Takeaway", domain)
        card = re.search(r"CARD_METHOD_ID As Long = (\d+)", code).group(1)
        self.assertIn("CardMethodId = %s;" % card, domain)
        tiles = re.search(r"ADDON_TILES As Long = (\d+)", code).group(1)
        self.assertIn("AddOnTiles = %s;" % tiles, domain)
        self.assertEqual(forms_touch.TABLES, ";".join(str(n) for n in range(1, 41)))
        self.assertIn("Enumerable.Range(1, 40)", domain)
        self.assertIn("QuickAmounts = [500, 200, 100, 50, 0]", domain)
        self.assertIn('[("500", 500), ("200", 200), ("100", 100), ("50", 50), ("بالضبط", 0)]', read("tools/forms_touch.py"))
        self.assertIn('"إضافة"', touch("ItemConfirm"))
        self.assertIn('AddOnNote = "إضافة"', domain)

    def test_the_delivery_checks_keep_their_order(self):
        steps = ['"DELIVERY"', "طلب التوصيل يحتاج جوال العميل.", "طلب التوصيل يحتاج العنوان."]
        in_order(self, touch("TouchOrderProblem"), steps)
        in_order(self, method(read(DOMAIN), "public static string Problem"), ["Delivery"] + steps[1:])

    def test_the_sale_checks_the_order_first_and_writes_its_fields(self):
        sale = method(read(SALES), "public async Task<SaleResult> PostSaleAsync")
        in_order(self, sale, ['"frmTouchPOS"', "OpenProblemAsync", "TouchOrder.BadOrderType", "TouchOrder.Problem(",
                              "// ---- 1. cart -> calculation engine", "OrderType = sale.Order?.OrderType"])
        in_order(self, read("src/vba/modPOS.bas"), ["msg = TouchOrderProblem(frm)", "msg = PostSaleFromCart("])
        written = proc(read("src/vba/modSales.bas"), "PostSaleFromCart")
        for field in ("OrderType", "TableNo", "DeliveryPhone", "DeliveryAddress", "OrderName"):
            with self.subTest(field):
                self.assertIn("rs!%s = " % field, written)
                self.assertIn("%s = " % field, sale)
        for field, size in (("TableNo", 10), ("DeliveryPhone", 20), ("DeliveryAddress", 255), ("OrderName", 50)):
            self.assertIn("rs!%s = Left$(Trim$(%s), %d)" % (field, field, size), written)
            self.assertRegex(sale, r"%s = Clip\(sale\.Order\?\.%s\?\.Trim\(\), %d\)" % (field, field, size))

    def test_the_tiles_read_as_the_module(self):
        service = read(SERVICE)
        self.assertIn("c.IsAddOn = 0", touch("LoadCategories"))
        self.assertIn("!c.IsAddOn && db.Products.Any(p => p.CategoryID == c.CategoryID && p.IsActive)", service)
        self.assertIn("ORDER BY c.SortOrder, c.CategoryName", touch("LoadCategories"))
        self.assertIn("OrderBy(c => c.SortOrder)", service)
        self.assertIn("ORDER BY c.SortOrder, p.ProductName", touch("ItemLoad"))
        self.assertIn("orderby c.SortOrder, p.ProductName", service)
        self.assertIn("Nz(rs!Mobile, rs!Phone)", touch("DeliveryCustomerChanged"))
        self.assertIn("c.Mobile ?? c.Phone", service)


class PageTests(unittest.TestCase):
    def test_both_routes_and_their_forms(self):
        page = read(PAGE)
        self.assertIn('@page "/touch"', page)
        self.assertIn('@page "/cafe"', page)
        work = read(WORK)
        self.assertIn('new("touch", "frmTouchPOS",', work)
        self.assertIn('new("cafe", "frmCafePOS",', work)
        self.assertEqual(forms.SCREEN_PERMISSIONS["frmCafePOS"], "SALES_POS")

    def test_the_payments_are_those_of_the_module(self):
        page = read(PAGE)
        self.assertIn('frm!cboPaymentMethod.Value = 1', touch("TouchPayCash"))
        self.assertIn("await Save(1, a, false)", page)
        self.assertIn("frm!cboPaymentMethod.Value = CARD_METHOD_ID", touch("TouchPayCard"))
        self.assertIn("Save(TouchOrder.CardMethodId, null, false)", page)
        self.assertIn('new SaleRequest(customerId, "CASH", methodId', page)
        pay = read(PAY)
        self.assertIn('<NumPad @bind-Value="typed" Decimals="2" MaxLength="9" />', pay)
        self.assertIn("Len(Typed) - InStr(Typed, \".\") >= 2", touch("PayAppend"))
        self.assertIn("Len(Typed) >= 9", touch("PayAppend"))
        self.assertIn("If amount < total Then", touch("PayConfirm"))
        self.assertIn("if (!Change.Enough)", pay)

    def test_the_cafe_item_keeps_the_rules_of_frm_cafe_item(self):
        item, page = read(ITEM), read(PAGE)
        self.assertIn("If q > 99 Then q = 99", touch("ItemQty"))
        self.assertIn("Math.Clamp(qty + by, 1, 99)", item)
        confirm = touch("ItemConfirm")
        in_order(self, confirm, ["CafeLineNote(sizeText", 'drink & " (" & note & ")"', '"   + "'])
        in_order(self, method(page, "private void AddChoice"), ["c.Note", '" (" + note + ")"', '"   + "'])
        # the note of the choice is CafeLineNote of the size name (CafeChoice, shared with the Windows POS: docs/112)
        self.assertIn("public string Note => TouchOrder.CafeLineNote(TouchOrder.SizeName(Size), Notes);", read(DOMAIN))
        self.assertIn('ProductName = " & SqlText(Left$(DisplayName, 150))', touch("AddCartLine"))
        self.assertIn("TagOf(l).Note == note && TagOf(l).Name == name", page)
        self.assertIn("ProductHasSizes", touch("ProductTileClick"))
        self.assertIn("Cafe && p.HasSizes", page)


class ApiTests(unittest.TestCase):
    def test_every_operation_names_its_permission_and_summary(self):
        api = read(API)
        operations = re.findall(r"touch\.Map(?:Get|Post)\(", api)
        self.assertEqual(len(operations), 6)
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 6)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 6)
        self.assertIn('.Needs("SALES_POS", "frmCafePOS").WithName("PostCafeSale")', api)
        self.assertIn('.Needs("SALES_POS", "frmTouchPOS").WithName("PostRestaurantSale")', api)


if __name__ == "__main__":
    unittest.main()
