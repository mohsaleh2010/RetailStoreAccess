"""Loyalty points and gift cards (modLoyalty, frmLoyalty, docs/118-Loyalty-Gift-Cards.md, module 9 of docs/69):
  * the tables LoyaltyMoves / GiftCards, the settings, the sequences, the permission LOYALTY and the screen;
  * the mirror of the rules (tools/loyalty_reference.py): the points of an invoice, the coupon of a redemption, the checks;
  * the saved queries on the SQLite mirror: the EARN rows made as SyncLoyalty makes them (the cash customer and a gift
    card customer left out, a return lowers its invoice), the balances and their value, a gift card and what is left;
  * the code: the same checks, order and messages in VBA, C# and Python; a redemption = a coupon of one use + a REDEEM row
    in one transaction; a gift card = a customer + a receipt voucher without the question; the in-Access test;
  * the web: the page /loyalty, the service and the API (xUnit: LoyaltyTests).
"""
import os
import re
import sys
import unittest
from decimal import Decimal as D

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms as F
import loyalty_reference as R
import schema as S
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


VBA = read("src", "vba", "modLoyalty.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "LoyaltyService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "Sales", "LoyaltyPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "LoyaltyApi.cs")


def sync(c, earn=D(10), default_customer=1):
    """SyncLoyalty on the SQLite mirror: the select of the VBA, then the EARN rows."""
    sql = re.search(r'sql = "(SELECT h\.SalesInvoiceID.*?)"\s*\n', VBA, re.S).group(1)
    sql = re.sub(r'" & _\s*"', "", sql)
    sql = sql.replace('" & Nz(SettingValue("DefaultCustomerID"), 1) & _ "', str(default_customer))
    sql = re.sub(r'" & Nz\(SettingValue\("DefaultCustomerID"\), 1\) &\s*_?\s*"', str(default_customer), sql)
    changed = 0
    for inv, cust, inv_date, total, returned, move, points, move_earn in c.execute(sql).fetchall():
        if move is None:
            pts = R.invoice_points(total, returned or 0, earn)
            if pts > 0:
                c.execute("INSERT INTO LoyaltyMoves (CustomerID, MoveDate, MoveType, SalesInvoiceID, Points, EarnAmount) "
                          "VALUES (?, ?, 'EARN', ?, ?, ?)", (cust, inv_date, inv, pts, float(earn)))
                changed += 1
        else:
            pts = R.invoice_points(total, returned or 0, move_earn if move_earn else earn)
            if pts != points:
                c.execute("UPDATE LoyaltyMoves SET Points = ? WHERE MoveID = ?", (pts, move))
                changed += 1
    return changed


class MirrorTests(unittest.TestCase):

    def test_points_of_an_invoice(self):
        for total, returned, earn, points in R.CASES:
            self.assertEqual(R.invoice_points(total, returned, earn), points, (total, returned, earn))

    def test_coupon_value_half_to_even(self):
        self.assertEqual(R.redeem_value(200, D("0.1")), D("20.00"))
        self.assertEqual(R.redeem_value(25, D("0.001")), D("0.02"))     # 0.025 -> 0.02 as VBA Round

    def test_the_checks_in_their_order(self):
        self.assertEqual(R.redeem_problem(False, 5, False, 100, 200, 100, D("0.1")), R.MSG_DISABLED)
        self.assertEqual(R.redeem_problem(True, 0, False, 100, 200, 100, D("0.1")), R.MSG_CUSTOMER)
        self.assertEqual(R.redeem_problem(True, 5, True, 100, 200, 100, D("0.1")), R.MSG_CASH_CUSTOMER)
        self.assertEqual(R.redeem_problem(True, 5, False, 0, 200, 100, D("0.1")), R.MSG_POINTS)
        self.assertEqual(R.redeem_problem(True, 5, False, 50, 200, 100, D("0.1")), "أقل عدد يُستبدل 100 نقطة.")
        self.assertEqual(R.redeem_problem(True, 5, False, 300, 200, 100, D("0.1")), "النقاط أكبر من رصيد العميل (200 نقطة).")
        self.assertEqual(R.redeem_problem(True, 5, False, 150, 200, 100, D(0)), R.MSG_VALUE)
        self.assertEqual(R.redeem_problem(True, 5, False, 150, 200, 100, D("0.1")), "")
        self.assertEqual(R.adjust_problem(True, 5, False, 10, 0, " "), R.MSG_ADJUST_NOTE)
        self.assertEqual(R.adjust_problem(True, 5, False, -60, 50, "x"), "النقاط أكبر من رصيد العميل (50 نقطة).")
        self.assertEqual(R.adjust_problem(True, 5, False, -50, 50, "x"), "")
        self.assertEqual(R.card_name("GC-000001", " علي "), "بطاقة هدية GC-000001 - علي")


class QueryTests(unittest.TestCase):
    """An invoice of 2505 for a registered customer, one of the cash customer, one of a gift card customer."""

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        self.s = Store(self.c, now=day(0, 9))
        self.cust = self.db.ids["C2"]
        sync(self.c)                                                    # the invoices of the fixture first
        self.base = self.c.execute("SELECT Coalesce(Sum(Points), 0) FROM LoyaltyMoves WHERE CustomerID = ?",
                                   (self.cust,)).fetchone()[0]

        def invoice(cust, total):
            return self.s.insert("SalesInvoices", InvoiceNumber=self.s.next_number("SALES_INVOICE"), InvoiceDate=day(1, 10),
                                 CustomerID=cust, EmployeeID=1, PaymentType="CASH", PaymentMethodID=1, SubTotal=total,
                                 Discount=0, TaxableAmount=total, Tax=0, TotalAmount=total, PaidAmount=total,
                                 RemainingAmount=0, AmountTendered=0, ChangeDue=0)
        self.inv = invoice(self.cust, 2505)
        invoice(1, 900)                                                 # the cash customer
        self.card_cust = self.s.insert("Customers", CustomerName="بطاقة هدية GC-000001", AllowCredit=1, CreditLimit=0.01,
                                       CurrentBalance=-300, OpeningBalance=0, IsActive=1, IsSystem=0)
        pay = self.s.insert("CustomerPayments", PaymentNumber="RCV-T1", PaymentDate=day(0), CustomerID=self.card_cust,
                            Amount=300, PaymentMethodID=1, EmployeeID=1, CurrencyCode="SAR", ExchangeRate=1, ForeignAmount=300)
        self.s.insert("GiftCards", CardCode="GC-000001", CustomerID=self.card_cust, Amount=300, PaymentID=pay, EmployeeID=1)
        invoice(self.card_cust, 120)                                    # spent on the card: no points

    def test_earn_rows_once_per_invoice(self):
        self.assertEqual(sync(self.c), 1)
        self.assertEqual(sync(self.c), 0)
        self.assertEqual(self.c.execute("SELECT Points FROM LoyaltyMoves WHERE SalesInvoiceID = ?", (self.inv,)).fetchone(), (250,))
        row = self.c.execute("SELECT Points, Earned, Redeemed, Adjusted, PointsValue FROM LoyaltyBalanceQuery WHERE CustomerID = ?",
                             (self.cust,)).fetchone()
        b = self.base
        self.assertEqual(row, (b + 250, b + 250, 0, 0, float((b + 250) * D("0.1"))))     # 0.1 a point (the default)
        cash = self.c.execute("SELECT Count(*) FROM LoyaltyMoves WHERE CustomerID In (1, ?)", (self.card_cust,)).fetchone()[0]
        self.assertEqual(cash, 0)

    def test_a_return_lowers_its_invoice_and_moves_add_up(self):
        sync(self.c)
        self.s.insert("SalesReturns", ReturnNumber="TEST-R", SalesInvoiceID=self.inv, CustomerID=self.cust, ReturnDate=day(0),
                      EmployeeID=1, Reason="TEST", RefundType="CASH", SubTotal=1000, Discount=0, TaxableAmount=1000, Tax=0,
                      TotalAmount=1000, RefundedAmount=1000, InvoiceSubType="0200000", InvoiceTypeCode="381",
                      ZatcaStatus="NONE", WarehouseID=1)
        self.assertEqual(sync(self.c), 1)
        self.c.execute("INSERT INTO LoyaltyMoves (CustomerID, MoveDate, MoveType, Points) VALUES (?, ?, 'REDEEM', -100)",
                       (self.cust, day(0)))
        self.c.execute("INSERT INTO LoyaltyMoves (CustomerID, MoveDate, MoveType, Points, Notes) VALUES (?, ?, 'ADJUST', 15, 'x')",
                       (self.cust, day(0)))
        row = self.c.execute("SELECT Points, Earned, Redeemed, Adjusted FROM LoyaltyBalanceQuery WHERE CustomerID = ?",
                             (self.cust,)).fetchone()
        b = self.base
        self.assertEqual(row, (b + 65, b + 150, 100, 15))

    def test_gift_card_balance_and_spent(self):
        self.c.execute("UPDATE Customers SET CurrentBalance = -180 WHERE CustomerID = ?", (self.card_cust,))
        row = self.c.execute("SELECT CardCode, Amount, CardBalance, SpentAmount FROM GiftCardQuery").fetchone()
        self.assertEqual(row, ("GC-000001", 300, 180, 120))


class SchemaAndScreenTests(unittest.TestCase):

    def test_tables_settings_and_sequences(self):
        moves = {f.name: f for f in table("LoyaltyMoves").fields}
        self.assertEqual(moves["SalesInvoiceID"].fk, "SalesInvoices.SalesInvoiceID")
        self.assertEqual(moves["CouponID"].fk, "Coupons.CouponID")
        self.assertIsNone(moves["EmployeeID"].fk)
        cards = {f.name: f for f in table("GiftCards").fields}
        self.assertEqual(cards["PaymentID"].fk, "CustomerPayments.PaymentID")
        self.assertTrue(any(ix.unique and ix.fields == ["CardCode"] for ix in table("GiftCards").indexes))
        settings = {f.name for f in table("Settings").fields}
        self.assertTrue({"LoyaltyEnabled", "LoyaltyEarnAmount", "LoyaltyPointValue", "LoyaltyMinRedeem", "LoyaltyCouponDays",
                         "LoyaltyStartDate"} <= settings)
        seqs = read("tools", "schema.py")
        self.assertIn('("LOYALTY_COUPON", "LP-"', seqs)
        self.assertIn('("GIFT_CARD", "GC-"', seqs)

    def test_screen_permission_hub_and_reports(self):
        self.assertIn(("frmLoyalty", "نقاط الولاء وبطاقات الهدايا", "العملاء", "LOYALTY", True, True, True), SCREEN_LIST)
        self.assertEqual(F.SCREEN_PERMISSIONS["frmLoyalty"], "LOYALTY")
        hub = {m.name: m for m in F.all_forms()}["frmAccounting"]
        self.assertIn("frmLoyalty", {c.props.get("Tag") for c in hub.controls})
        keys = {r.key: r.query for r in F.REPORTS}
        self.assertEqual((keys["LOYALTY_POINTS"], keys["GIFT_CARDS"]), ("LoyaltyBalanceQuery", "GiftCardQuery"))


class CodeTests(unittest.TestCase):

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in R.REDEEM_MESSAGES + R.ADJUST_MESSAGES + [R.MSG_ADJUST_NOTE, R.MSG_COUPON_USED, R.MSG_CARD_AMOUNT]:
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)

    def test_same_order_of_the_checks(self):
        for name, messages in (("RedeemProblem", R.REDEEM_MESSAGES), ("AdjustProblem", R.ADJUST_MESSAGES)):
            body = proc(VBA, name)
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), name)
            body = SERVICE[SERVICE.index(f"public async Task<string> {name}Async"):]
            at = [body.index(m.replace(R.MSG_DISABLED, "Disabled").replace(R.MSG_CASH_CUSTOMER, "Excluded")) for m in messages]
            self.assertEqual(at, sorted(at), name)

    def test_redeem_is_one_transaction_with_a_one_use_coupon(self):
        redeem = proc(VBA, "RedeemPoints")
        self.assertLess(redeem.index("SyncLoyalty"), redeem.index("RedeemProblem"))
        self.assertLess(redeem.index("ws.BeginTrans"), redeem.index('NextNumber("LOYALTY_COUPON")'))
        self.assertIn("rs!MaxUses = 1", redeem)
        self.assertIn("rs!MinInvoice = amount", redeem)
        self.assertIn("MaxUses = 1", SERVICE)
        cancel = proc(VBA, "CancelRedemption")
        self.assertLess(cancel.index("CouponUses("), cancel.index("ws.BeginTrans"))
        self.assertIn('AuditDeleted "LOYALTY_DELETE", "LoyaltyMoves"', cancel)

    def test_gift_card_is_a_customer_and_a_voucher_without_the_question(self):
        create = proc(VBA, "CreateGiftCard")
        self.assertIn("rs!CreditLimit = 0.01", create)
        self.assertLess(create.index("g_AutoAnswer = True"), create.index("PostCustomerPayment("))
        self.assertIn("g_SilentMode = oldSilent", create)
        self.assertIn("confirmOverBalance: true", SERVICE)
        self.assertIn("CreditLimit = 0.01m", SERVICE)

    def test_sync_leaves_out_the_cash_and_card_customers(self):
        body = proc(VBA, "SyncLoyalty")
        self.assertIn('SettingValue("DefaultCustomerID")', body)
        self.assertIn("Not In (SELECT CustomerID FROM GiftCards)", body)
        self.assertIn("If Not LoyaltyOn() Then Exit Function", body)
        self.assertIn("!cards.Contains(h.CustomerID)", SERVICE)

    def test_the_in_access_test_is_run(self):
        self.assertIn('"TestLoyalty"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestLoyalty"))


class WebTests(unittest.TestCase):

    def test_page_and_api(self):
        self.assertIn('@page "/loyalty"', PAGE)
        self.assertIn("Loyalty.OpenProblemAsync", PAGE)
        self.assertIn("RepDay.Apply(UserInfo.Acting(user))", PAGE)       # the receipt of a gift card (docs/96)
        self.assertIn("ConfirmDialog.AskAsync", PAGE)
        for op in ("LoyaltyBalances", "LoyaltyMoves", "LoyaltySettings", "SaveLoyaltySettings", "RedeemLoyaltyPoints",
                   "AdjustLoyaltyPoints", "CancelLoyaltyRedemption", "GiftCards", "SellGiftCard"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count(".Needs(\"LOYALTY\""), API.count(".WithSummary("))
        self.assertIn('"loyalty", "frmLoyalty"', read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs"))


class Static_modLoyalty(VbaModuleChecks, unittest.TestCase):
    module_name = "modLoyalty"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
