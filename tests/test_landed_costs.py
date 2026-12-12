"""Landed costs (modLandedCost, frmLandedCosts, docs/122-Landed-Costs.md, module 6 of docs/69):
  * the tables LandedCosts / LandedCostCharges / LandedCostLines, the permission LANDED_COSTS, the screen and its button on
    the purchase invoice, the journal source, the stock move type and the sequence;
  * the mirror of the rules (tools/landed_cost_reference.py): the share of each line by value or quantity, the stock part and
    the cost of sales part, the new average, the moves that carry the value, the entry;
  * the saved queries on the SQLite mirror: the entry of a posted document (balanced, the stock of each warehouse by its moves),
    the supplier ledger, the currencies of the supplier, the VAT return lines, the party of the moves, the reports;
  * the code: the same checks, order and messages in VBA, C# and Python; the in-Access test;
  * the web: the page /landed-costs, the service and the API (xUnit: LandedCostTests).
"""
import os
import re
import sys
import unittest
from decimal import Decimal

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms as F
import landed_cost_reference as R
import queries as Q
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


VBA = read("src", "vba", "modLandedCost.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "LandedCostService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "Purchases", "LandedCostsPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "LandedCostsApi.cs")
D = Decimal


class MirrorTests(unittest.TestCase):

    def test_share_by_value_and_by_quantity(self):
        lines = [(1, 10, 300), (2, 20, 100), (3, 5, 100)]
        self.assertEqual(R.allocate(lines, 100, "VALUE"), ([D("60.00"), D("20.00"), D("20.00")], ""))
        self.assertEqual(R.allocate(lines, 100, "QTY"), ([D("28.57"), D("57.14"), D("14.29")], ""))
        shares, _ = R.allocate([(1, 1, 1), (2, 1, 1), (3, 1, 1)], 10, "VALUE")
        self.assertEqual(shares, [D("3.33"), D("3.33"), D("3.34")])            # the last line takes the rest
        self.assertEqual(sum(shares), 10)
        self.assertEqual(R.allocate([], 10, "VALUE"), ([], R.MSG_NO_LINES))
        self.assertEqual(R.allocate([(1, 5, 0)], 10, "VALUE"), ([], R.MSG_ZERO_VALUE))
        self.assertEqual(R.allocate([(1, 5, 0)], 10, "QTY"), ([D("10")], ""))

    def test_stock_part_and_average(self):
        self.assertEqual(R.stock_part(40, 20, 25), 40)          # everything still on hand
        self.assertEqual(R.stock_part(40, 20, 10), 20)          # half sold: half to the cost of sales
        self.assertEqual(R.stock_part(40, 20, 0), 0)            # all sold
        self.assertEqual(R.stock_part(10, 3, 1), D("3.33"))
        self.assertEqual(R.new_average(5, 20, 10), 7)
        self.assertEqual(R.new_average(5, D("3.33"), 3), D("6.11"))
        self.assertEqual(R.new_average(5, 0, 10), 5)

    def test_post_line_moves_carry_the_value(self):
        on_hand, after, moves, value, sold = R.post_line(40, 20, [(1, 6), (2, 4), (3, -2)], 5)
        self.assertEqual((on_hand, after), (10, 7))
        self.assertEqual(moves, [(1, -6, 5), (1, 6, 7), (2, -4, 5), (2, 4, 7)])   # a warehouse below zero is left out
        self.assertEqual((value, sold), (20, 20))
        self.assertEqual(R.post_line(40, 20, [(1, 0)], 5)[2:], ([], 0, 40))       # no stock: all to the cost of sales

    def test_the_entry_balances(self):
        lines = R.journal(40, 6, {1: D("12"), 2: D("8")})
        self.assertEqual(lines, [(1400, 12, 0), (140002, 8, 0), (5100, 20, 0), (1500, 6, 0), (2100, 0, 46)])
        self.assertEqual(sum(d for _, d, _ in lines), sum(c for _, _, c in lines))

    def test_the_checks_in_their_order(self):
        self.assertEqual(R.header_problem(False, True, True, "VALUE", 0), R.MSG_PERMISSION)
        self.assertEqual(R.header_problem(True, False, True, "VALUE", 0), R.MSG_PURCHASE)
        self.assertEqual(R.header_problem(True, True, False, "VALUE", 0), R.MSG_SUPPLIER)
        self.assertEqual(R.header_problem(True, True, True, "X", 0), R.MSG_METHOD)
        self.assertEqual(R.header_problem(True, True, True, "QTY", -1), R.MSG_TAX)
        self.assertEqual(R.header_problem(True, True, True, "QTY", 1), "")
        self.assertEqual(R.charge_problem(True, False, "FREIGHT", 1), R.MSG_NOT_DRAFT)
        self.assertEqual(R.charge_problem(True, True, "X", 1), R.MSG_CHARGE_TYPE)
        self.assertEqual(R.charge_problem(True, True, "CUSTOMS", 0), R.MSG_AMOUNT)
        self.assertEqual(R.unpost_problem(True, True, "أرز"), R.MSG_MOVED_1 + "أرز" + R.MSG_MOVED_2)
        self.assertEqual(R.unpost_problem(True, False, None), R.MSG_NOT_POSTED)


class QueryTests(unittest.TestCase):
    """A purchase of 20 pieces at 5 (10 left: 6 in the main warehouse, 4 in another), freight 40 + VAT 6 posted."""

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        self.s = Store(self.c, now=day(0, 9))
        s = self.s
        self.wh2 = s.insert("Warehouses", WarehouseCode="W-LC", WarehouseName="مخزن الميناء", IsActive=1)
        self.prod = s.insert("Products", ProductCode="LC-1", ProductName="صنف مستورد", CategoryID=1, UnitID=1, PurchasePrice=5,
                             SellingPrice=9, CurrentQuantity=10, AverageCost=5, MinimumQuantity=0, IsActive=1, TrackStock=1,
                             VATCategory="S")
        self.sup = self.db.ids["S1"]
        self.carrier = s.insert("Suppliers", SupplierName="شركة الشحن", OpeningBalance=0, CurrentBalance=0, IsActive=1)
        self.inv = s.insert("PurchaseInvoices", InvoiceNumber="PUR-LC", InvoiceDate=day(3), SupplierID=self.sup, EmployeeID=1,
                            PaymentType="CREDIT", SubTotal=100, Discount=0, TaxableAmount=100, Tax=0, TotalAmount=100,
                            PaidAmount=0, RemainingAmount=100, WarehouseID=1, CurrencyCode="SAR", ExchangeRate=1, ForeignAmount=100)
        self.det = s.insert("PurchaseInvoiceDetails", PurchaseInvoiceID=self.inv, LineNumber=1, ProductID=self.prod, Quantity=20,
                            UnitCost=5, Discount=0, NetAmount=100, VATRate=0, Tax=0, LineTotal=100, UnitFactor=1)
        for wh, qty in ((1, 6), (self.wh2, 4)):
            s.insert("InventoryTransactions", TransactionDate=day(3), ProductID=self.prod, TransactionTypeID=1, Quantity=qty,
                     UnitCost=5, QuantityAfter=10, ReferenceType="PURCHASE", ReferenceID=self.inv, WarehouseID=wh)
        self.doc = s.insert("LandedCosts", CostNumber="LC-000001", CostDate=day(0, 10), PurchaseInvoiceID=self.inv,
                            SupplierID=self.carrier, Method="VALUE", Status="POSTED", ChargesAmount=40, Tax=6, TotalAmount=46,
                            CurrencyCode="SAR", ExchangeRate=1, ForeignAmount=46, EmployeeID=1)
        s.insert("LandedCostCharges", LandedCostID=self.doc, ChargeType="FREIGHT", Description="شحن بحري", ForeignAmount=40,
                 Amount=40)
        on_hand, after, moves, value, sold = R.post_line(40, 20, [(1, 6), (self.wh2, 4)], 5)
        for wh, qty, cost in moves:
            s.insert("InventoryTransactions", TransactionDate=day(0, 10), ProductID=self.prod, TransactionTypeID=15,
                     Quantity=float(qty), UnitCost=float(cost), QuantityAfter=10, ReferenceType="LANDED_COST",
                     ReferenceID=self.doc, ReferenceNumber="LC-000001", WarehouseID=wh)
        s.insert("LandedCostLines", LandedCostID=self.doc, LineNumber=1, PurchaseDetailID=self.det, ProductID=self.prod,
                 Pieces=20, LineValue=100, Allocated=40, OnHandQty=float(on_hand), StockPart=float(value),
                 CostPart=float(sold), AvgBefore=5, AvgAfter=float(after))

    def entry(self):
        return self.c.execute("SELECT AccountCode, Debit, Credit FROM qryJournalLandedCost WHERE SourceID = ? "
                              "ORDER BY LineOrder, AccountCode", (self.doc,)).fetchall()

    def test_the_entry(self):
        expected = R.journal(40, 6, {1: D(12), self.wh2: D(8)})
        self.assertEqual([(a, float(d), float(c)) for a, d, c in self.entry()],
                         [(a, float(d), float(c)) for a, d, c in expected])
        self.c.execute("UPDATE LandedCosts SET Status = 'DRAFT' WHERE LandedCostID = ?", (self.doc,))
        self.assertEqual(self.entry(), [])

    def test_stock_value_of_the_moves_is_the_new_average(self):
        self.assertEqual(self.c.execute("SELECT Sum(Quantity * UnitCost) FROM InventoryTransactions WHERE ProductID = ?",
                                        (self.prod,)).fetchone()[0], 70)

    def test_supplier_ledger_currencies_and_vat(self):
        row = self.c.execute("SELECT EntryType, DocNumber, Debit, Credit FROM qrySupplierLedger WHERE SupplierID = ?",
                             (self.carrier,)).fetchall()
        self.assertEqual(row, [("LANDED_COST", "LC-000001", 0, 46)])
        self.assertEqual(self.c.execute("SELECT BaseAmount, FxAmount FROM qrySupplierFxMoves WHERE SupplierID = ?",
                                        (self.carrier,)).fetchall(), [(46, 46)])
        self.assertIn(("P", "S", 40, 6), self.c.execute("SELECT Side, Category, Amount, VAT FROM qryVatReturnLines").fetchall())

    def test_party_of_the_moves_and_reports(self):
        parties = {r[0] for r in self.c.execute(
            "SELECT m.PartyName FROM qryStockMoveParty AS m INNER JOIN InventoryTransactions AS t ON m.TransactionID = "
            "t.TransactionID WHERE t.ReferenceType = 'LANDED_COST'")}
        self.assertEqual(parties, {"شركة الشحن"})
        self.db.params.update({"PeriodStart": day(30), "PeriodEnd": day(-1)})
        self.assertEqual(self.c.execute("SELECT CostNumber, PurchaseNumber, TotalAmount FROM LandedCostReportQuery").fetchall(),
                         [("LC-000001", "PUR-LC", 46)])
        self.assertEqual(self.c.execute("SELECT PerPiece, StockPart, CostPart, AvgAfter FROM LandedCostItemsQuery").fetchall(),
                         [(2, 20, 20, 7)])


class SchemaAndScreenTests(unittest.TestCase):

    def test_tables_seeds_and_screen(self):
        head = {f.name: f for f in table("LandedCosts").fields}
        self.assertEqual(head["PurchaseInvoiceID"].fk, "PurchaseInvoices.PurchaseInvoiceID")
        self.assertEqual(head["SupplierID"].fk, "Suppliers.SupplierID")
        self.assertIn("CurrencyCode", head)
        self.assertEqual({f.name: f for f in table("LandedCostCharges").fields}["LandedCostID"].fk, "LandedCosts.LandedCostID")
        self.assertIsNone({f.name: f for f in table("LandedCostLines").fields}["PurchaseDetailID"].fk)
        self.assertIn((15, "LANDED_COST", "تحميل تكاليف استيراد على التكلفة", 0, False), table("TransactionTypes").seed_rows)
        self.assertIn(("LANDED_COST", "تكاليف استيراد على فاتورة شراء", 39), table("JournalSourceTypes").seed_rows)
        self.assertIn("LANDED_COST", [r[0] for r in table("Sequences").seed_rows])
        self.assertIn(("frmLandedCosts", "تكاليف الاستيراد", "المشتريات", "LANDED_COSTS", True, True, True), SCREEN_LIST)
        self.assertEqual(F.SCREEN_PERMISSIONS["frmLandedCosts"], "LANDED_COSTS")
        view = {m.name: m for m in F.all_forms()}["frmPurchaseView"]
        self.assertIn("btnLandedCosts", {c.name for c in view.controls})
        keys = {r.key: r.query for r in F.REPORTS}
        self.assertEqual((keys["LANDED_COSTS"], keys["LANDED_COST_ITEMS"]), ("LandedCostReportQuery", "LandedCostItemsQuery"))
        self.assertIn("qryJournalLandedCost", Q.JOURNAL_SOURCE_QUERIES)


class CodeTests(unittest.TestCase):

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in set(R.HEADER_MESSAGES + R.CHARGE_MESSAGES + R.POST_MESSAGES + R.UNPOST_MESSAGES) | {R.MSG_MOVED_2,
                                                                                                       R.MSG_DELETE_DRAFT}:
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)

    def test_same_order_of_the_checks(self):
        for vba, cs, messages in (("LandedHeaderProblem", "HeaderProblemAsync", R.HEADER_MESSAGES),
                                  ("LandedChargeProblem", "ChargeProblemAsync", R.CHARGE_MESSAGES),
                                  ("LandedPostProblem", "PostProblemAsync", R.POST_MESSAGES[:4]),
                                  ("LandedAllocProblem", "AllocProblemAsync", R.POST_MESSAGES[4:]),
                                  ("LandedUnpostProblem", "UnpostProblemAsync", R.UNPOST_MESSAGES)):
            body = proc(VBA, vba)
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), vba)
            body = SERVICE[SERVICE.index(f"Task<string> {cs}"):]
            body = body[:body.index("\n    }\n")]
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), cs)

    def test_posting_is_one_transaction_with_its_moves(self):
        body = proc(VBA, "PostLandedCost")
        self.assertLess(body.index("ws.BeginTrans"), body.index("TT_LANDED_COST"))
        self.assertLess(body.index('"Suppliers"'), body.index("ws.CommitTrans"))
        self.assertIn("ws.Rollback", body)
        self.assertIn("ClosedPeriodProblem(Date)", proc(VBA, "LandedPostProblem"))
        self.assertIn('AuditDeleted "LANDED_COST_DELETE"', proc(VBA, "DeleteLandedCost"))
        self.assertIn('AuditEdited "LANDED_COST_UNPOST"', proc(VBA, "UnpostLandedCost"))
        self.assertIn("LANDED_COST|LandedCosts|LandedCostID", read("src", "vba", "modCurrency.bas"))
        self.assertIn('"LANDED_COST"', read("web", "src", "RetailStore.Data", "Journal", "JournalService.cs"))

    def test_the_in_access_test_is_run(self):
        self.assertIn('"TestLandedCost"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestLandedCost"))


class WebTests(unittest.TestCase):

    def test_page_and_api(self):
        self.assertIn('@page "/landed-costs"', PAGE)
        self.assertIn("LandedCosts.OpenProblemAsync", PAGE)
        self.assertIn("ConfirmDialog.AskAsync", PAGE)
        for op in ("LandedCosts", "LandedCost", "SaveLandedCost", "ChangeLandedCost", "AddLandedCharge", "RemoveLandedCharge",
                   "PostLandedCost", "UnpostLandedCost", "DeleteLandedCost"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count('.Needs("LANDED_COSTS"'), API.count(".WithSummary("))
        self.assertIn('"landed-costs", "frmLandedCosts"', read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs"))


class Static_modLandedCost(VbaModuleChecks, unittest.TestCase):
    module_name = "modLandedCost"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
