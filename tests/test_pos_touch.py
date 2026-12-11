"""The restaurant and cafe touch screens on the Windows POS (docs/112-Windows-POS-Touch.md), over batch 8L (docs/110):
  * the snapshot of the PC carries what the touch screens read (the categories with their colours and order, the add-on
    categories, the category of each product, the delivery mobile and address of each customer, whether the user may open
    frmTouchPOS / frmCafePOS) as TouchService reads them on the web;
  * PosCart checks a touch sale as SalesService.PostSaleAsync does: the screen of the order (in place of frmPOS), the order
    type, TouchOrderProblem, then the checks of PostSaleFromCart, with the same messages; the request carries the order and
    the line notes, and the receipt prints the order line;
  * the drink and pay dialogs live in the kit, shared by the web and the POS (one copy);
  * the page /touch and /cafe of the POS keeps the order of modTouchPOS (cash through the pay dialog, card at the exact total).
The behaviour is tested in xUnit (web/tests/RetailStore.Tests/PosTouchTests.cs), run by tests/test_web.py."""
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from test_web_cheques import method  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

CART = "web/src/RetailStore.PosApp/Offline/PosCart.cs"
POS = "web/src/RetailStore.Data/Services/PosService.cs"
SALES = "web/src/RetailStore.Data/Services/SalesService.cs"
TOUCH = "web/src/RetailStore.Data/Services/TouchService.cs"
PAGE = "web/src/RetailStore.PosApp/Pages/TouchPage.razor"
WEB_PAGE = "web/src/RetailStore.UI/Pages/Sales/TouchPage.razor"
LAYOUT = "web/src/RetailStore.PosApp/Layout/PosLayout.razor"
SLIP = "web/src/RetailStore.PosApp/Printing/ReceiptSlip.cs"
KIT = "web/src/RetailStore.UI.Kit"
DOMAIN = "web/src/RetailStore.Domain/Sales/TouchOrder.cs"
XUNIT = "web/tests/RetailStore.Tests/PosTouchTests.cs"


class SnapshotTests(unittest.TestCase):
    def test_the_snapshot_carries_the_touch_screens(self):
        pos = read(POS)
        self.assertIn("public sealed record PosCategory(int CategoryID, string Name, string TileColor, int SortOrder, bool IsAddOn);", pos)
        self.assertIn("List<PosCategory>? Categories = null", pos, "a snapshot kept before docs/112 still reads")
        self.assertIn("int CategoryID = 0);", pos)
        self.assertIn('string ClosingProblem = "", string TouchProblem = "", string CafeProblem = "");', pos)
        self.assertIn("permissions.OpenProblemAsync(employeeId, TouchService.RestaurantForm)", pos)
        self.assertIn("permissions.OpenProblemAsync(employeeId, TouchService.CafeForm)", pos)
        # DeliveryCustomerChanged: the mobile else the phone, the address else district and city (as TouchService)
        contact = 'c.Mobile ?? c.Phone, c.Address ?? ((c.District ?? "") + " " + (c.City ?? "")).Trim()'
        self.assertIn(contact, pos)
        self.assertIn(contact.replace(", c.Address", ", c.Address", 1), read(TOUCH))
        self.assertIn(".OrderBy(c => c.SortOrder).ThenBy(c => c.Name, StringComparer.Ordinal)", pos)

    def test_the_device_sale_carries_the_order(self):
        pos = read(POS)
        self.assertIn("string? Notes, CartLine[] Lines, TouchOrderInfo? Order = null, string? CouponCode = null)", pos)   # + the coupon, docs/114
        self.assertIn("Tendered, Notes, Lines ?? [], Order,", pos)


class CartTests(unittest.TestCase):
    def test_the_order_is_checked_first_with_the_messages_of_the_program(self):
        check = method(read(CART), "    public (SaveStatus Status, string Message, CalcResult? Calc, Settlement? Settle) Check(")
        in_order(self, check, ["if (Order is { } order)", "order.Cafe ? user.CafeProblem : user.TouchProblem",
                               "TouchOrder.BadOrderType", "TouchOrder.Problem(order.OrderType, order.DeliveryPhone, order.DeliveryAddress)",
                               "else if (user.SellProblem.Length > 0)", "var calc = Calc();"])
        sales = method(read(SALES), "    public async Task<SaleResult> PostSaleAsync(")
        in_order(self, sales, ['(sale.Order.Cafe ? "frmCafePOS" : "frmTouchPOS")', "TouchOrder.BadOrderType",
                               "TouchOrder.Problem(order.OrderType, order.DeliveryPhone, order.DeliveryAddress)"])

    def test_the_cart_adds_as_modTouchPOS(self):
        cart = read(CART)
        add = method(cart, "    public string AddTouch(")
        self.assertIn("i.LineDiscount == 0 && i.LineNote == note && i.Name == shown", add, "AddCartLine: one line per name and note")
        cafe = method(cart, "    public string AddCafe(")
        in_order(self, cafe, ["choice.Note", '" (" + note + ")"', '"   + " + a.Name', "TouchOrder.AddOnNote"])
        step = method(cart, "    public void Step(")
        self.assertIn("if (item.Quantity <= 0)", step)
        self.assertIn("Order = null;", method(cart, "    public void Clear("))
        self.assertIn(".Take(TouchOrder.AddOnTiles)", method(cart, "    public List<TouchItem> AddOns("))
        self.assertIn("i.UnitID, i.LineNote, i.PromoDiscount)).ToArray(), Order,", cart)   # + the promotion, docs/114
        self.assertIn("new ReceiptLine(i.Name, i.UnitName,", cart)

    def test_every_message_of_the_cart_is_one_of_the_program(self):
        program = read(SALES) + read(DOMAIN) + read("web/src/RetailStore.Data/Services/PosService.cs")
        for t in arabic_literals(read(CART)):
            with self.subTest(t):
                self.assertIn(t, program)


class ScreenTests(unittest.TestCase):
    def test_the_dialogs_are_shared_by_the_web_and_the_pos(self):
        for name in ("TouchPayDialog", "CafeItemDialog"):
            with self.subTest(name):
                self.assertTrue(os.path.isfile(os.path.join(HERE, "..", KIT, "Components", "Touch", name + ".razor")))
                self.assertFalse(os.path.exists(os.path.join(HERE, "..", "web/src/RetailStore.UI/Components", name + ".razor")),
                                 "moved, not copied")
                self.assertIn("<" + name, read(PAGE).replace("ShowAsync<" + name, "<" + name))
        self.assertIn("<NumPad ", read(KIT + "/Components/Touch/TouchPayDialog.razor"))
        self.assertTrue(os.path.isfile(os.path.join(HERE, "..", KIT, "Services", "TouchTexts.cs")))
        for imports in ("web/src/RetailStore.UI/_Imports.razor", "web/src/RetailStore.PosApp/_Imports.razor"):
            self.assertIn("@using RetailStore.UI.Components.Touch", read(imports))

    def test_the_page_keeps_the_order_of_the_module(self):
        page = read(PAGE)
        self.assertIn('@page "/touch"', page)
        self.assertIn('@page "/cafe"', page)
        self.assertIn("<TouchTile ", page)
        self.assertIn("<PageHeader ", page)
        self.assertIn("SaveAsync(SalesService.CashMethodId, a, false)", page)
        self.assertIn("SaveAsync(TouchOrder.CardMethodId, null, false)", page)
        save = method(page, "    private async Task SaveAsync(")
        in_order(self, save, ['cart.PaymentType = "CASH"', "cart.Order = new TouchOrderInfo(", "S.SaveSale(cart, confirmStock)",
                              "S.PrintAsync(sale)", "ResetOrder()", "S.SyncAsync()"])
        self.assertIn("Cafe && TouchOrder.HasSizes(p.SizePriceM, p.SizePriceL)", page)
        self.assertNotIn("style=", page.lower())
        self.assertNotRegex(page, r"#[0-9A-Fa-f]{6}\b")
        # the order types and texts of the web page
        for caption in ('L.T("داخلي")', 'L.T("سفري")', 'L.T("توصيل")', 'L.T("محلي")', 'L.T("اسم العميل على الكوب")'):
            self.assertIn(caption, read(WEB_PAGE))
            self.assertIn(caption, page)

    def test_the_menu_shows_the_screens_the_user_may_open(self):
        layout = read(LAYOUT)
        self.assertIn('if (S.Snapshot?.User.TouchProblem.Length == 0)', layout)
        self.assertIn('yield return new("touch", L.T("نقطة بيع المطعم")', layout)
        self.assertIn('if (S.Snapshot?.User.CafeProblem.Length == 0)', layout)
        self.assertIn('yield return new("cafe", L.T("نقطة بيع الكافيه")', layout)

    def test_the_receipt_prints_the_order(self):
        slip = read(SLIP)
        self.assertIn("TouchTexts.OrderText(T, order.OrderType, order.TableNo, order.OrderName)", slip)
        self.assertIn('T("الجوال")', slip)
        self.assertIn('T("العنوان")', slip)

    def test_xunit_covers_the_feature(self):
        tests = read(XUNIT)
        for name in ("The_snapshot_gives_the_tiles_the_add_ons_and_the_delivery_contact",
                     "The_cart_adds_drinks_add_ons_and_steps_as_modTouchPOS",
                     "A_touch_sale_is_checked_on_the_pc_with_the_messages_of_the_program",
                     "A_touch_sale_made_offline_reaches_the_server_once_with_its_order_and_prints_it"):
            self.assertIn("public async Task " + name + "()", tests)


if __name__ == "__main__":
    unittest.main()
