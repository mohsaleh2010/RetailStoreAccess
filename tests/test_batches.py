"""Batches and expiry dates (modBatches, frmBatches, docs/121-Batches-Expiry.md, module 5 of docs/69):
  * the tables ProductBatches / BatchMoves, the product fields, the permission BATCHES and the screen;
  * the mirror of the rules (tools/batch_reference.py): the state of a batch, first expiry first out (FEFO), the return to the
    batches the sale took, the checks;
  * the saved queries on the SQLite mirror: the quantity and state of each batch, the near expiry, the sales not taken;
  * the code: the same checks, order and messages in VBA, C# and Python; the sale posting is untouched; the write-off is a stock
    issue voucher to the waste party; the in-Access test;
  * the web: the page /batches, the service and the API (xUnit: BatchTests).
"""
import os
import re
import sys
import unittest
from datetime import date, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import batch_reference as R
import forms as F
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


VBA = read("src", "vba", "modBatches.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "BatchService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "Stock", "BatchesPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "BatchesApi.cs")
D = date(2026, 12, 12)


class MirrorTests(unittest.TestCase):

    def test_state_of_a_batch(self):
        for remaining, expiry, today, alert, state in R.CASES:
            self.assertEqual(R.expiry_state(remaining, expiry, today, alert), state, (remaining, expiry, alert))

    def test_first_expiry_first_out(self):
        batches = [(1, D + timedelta(10), D, 5), (2, D + timedelta(100), D, 5), (3, D + timedelta(5), D, 0),
                   (4, D - timedelta(1), D - timedelta(9), 9),          # expired on the day of the sale
                   (5, D + timedelta(3), D + timedelta(1), 9)]          # received after the sale
        self.assertEqual(R.fefo(batches, 7, D), ([(1, 5), (2, 2)], 0))
        self.assertEqual(R.fefo(batches, 12, D), ([(1, 5), (2, 5)], 2))
        self.assertEqual(R.fefo([(2, D, D, 1), (1, D, D, 1)], 1, D), ([(1, 1)], 0))   # a tie: the smaller id
        self.assertEqual(R.fefo([(1, D, D, 3)], 2, D), ([(1, 2)], 0))                  # expiring on the day: still sold

    def test_return_goes_back_latest_expiry_first(self):
        taken = [(1, D + timedelta(10), 5), (2, D + timedelta(100), 2)]
        self.assertEqual(R.return_back(taken, 3), ([(2, 2), (1, 1)], 0))
        self.assertEqual(R.return_back(taken, 9), ([(2, 2), (1, 5)], 2))

    def test_the_checks_in_their_order(self):
        x = D + timedelta(30)
        self.assertEqual(R.receive_problem(0, True, True, "A", x, None, 1), R.MSG_PRODUCT)
        self.assertEqual(R.receive_problem(5, False, True, "A", x, None, 1), R.MSG_NOT_TRACKED)
        self.assertEqual(R.receive_problem(5, True, False, "A", x, None, 1), R.MSG_WAREHOUSE)
        self.assertEqual(R.receive_problem(5, True, True, " ", x, None, 1), R.MSG_BATCH_NO)
        self.assertEqual(R.receive_problem(5, True, True, "x" * 31, x, None, 1), R.MSG_BATCH_LONG)
        self.assertEqual(R.receive_problem(5, True, True, "A", None, None, 1), R.MSG_EXPIRY)
        self.assertEqual(R.receive_problem(5, True, True, "A", x, x + timedelta(1), 1), R.MSG_PRODUCTION)
        self.assertEqual(R.receive_problem(5, True, True, "A", x, None, 0), R.MSG_QTY)
        self.assertEqual(R.receive_problem(5, True, True, "A", x, None, 1, other_expiry=D), R.MSG_OTHER_EXPIRY + "2026/12/12")
        self.assertEqual(R.receive_problem(5, True, True, "A", x, None, 1, on_purchase=False), R.MSG_NOT_ON_PURCHASE)
        self.assertEqual(R.receive_problem(5, True, True, "A", x, None, 1), "")
        self.assertEqual(R.adjust_problem(False, 1, "r", 5), R.MSG_PICK_BATCH)
        self.assertEqual(R.adjust_problem(True, 0, "r", 5), R.MSG_ADJUST_QTY)
        self.assertEqual(R.adjust_problem(True, -1, " ", 5), R.MSG_REASON)
        self.assertEqual(R.adjust_problem(True, -6, "r", 5), "الكمية أكبر من رصيد التشغيلة (5).")
        self.assertEqual(R.adjust_problem(True, -5, "r", 5), "")
        self.assertEqual(R.transfer_problem(True, 1, 1, True, 1, 5), R.MSG_SAME_WAREHOUSE)
        self.assertEqual(R.transfer_problem(True, 1, 2, True, 6, 5), R.over(5))
        self.assertEqual(R.write_off_problem(True, 2, 5, False), R.MSG_NO_WASTE)
        self.assertEqual(R.write_off_problem(True, 2.5, 2, True), "الكمية أكبر من رصيد التشغيلة (2).")


class QueryTests(unittest.TestCase):
    """day(n) = n days ago. A product tracked by batch, three batches in the main warehouse, a sale of 7 pieces taken from two of them."""

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        self.s = Store(self.c, now=day(0, 9))
        self.prod = self.s.insert("Products", ProductCode="BAT-1", ProductName="لبن تجربة", CategoryID=1, UnitID=1,
                                  PurchasePrice=5, SellingPrice=8, CurrentQuantity=12, AverageCost=5, MinimumQuantity=0,
                                  HasExpiry=1, ExpiryAlertDays=30, IsActive=1, TrackStock=1, VATCategory="S")
        self.near = self.s.insert("ProductBatches", ProductID=self.prod, WarehouseID=1, BatchNo="B-NEAR", ExpiryDate=day(-10),
                                  ReceivedDate=day(5))
        self.ok = self.s.insert("ProductBatches", ProductID=self.prod, WarehouseID=1, BatchNo="B-OK", ExpiryDate=day(-100),
                                ReceivedDate=day(5))
        self.old = self.s.insert("ProductBatches", ProductID=self.prod, WarehouseID=1, BatchNo="B-OLD", ExpiryDate=day(2),
                                 ReceivedDate=day(5))
        for bid, qty in ((self.near, 5), (self.ok, 5), (self.old, 2)):
            self.s.insert("BatchMoves", BatchID=bid, MoveType="RECEIVE", MoveDate=day(5), Quantity=qty)
        inv = self.s.insert("SalesInvoices", InvoiceNumber="INV-BAT", InvoiceDate=day(0, 10), CustomerID=self.db.ids["C2"],
                            EmployeeID=1, PaymentType="CASH", PaymentMethodID=1, SubTotal=64, Discount=0, TaxableAmount=64,
                            Tax=0, TotalAmount=64, PaidAmount=64, RemainingAmount=0, AmountTendered=0, ChangeDue=0)
        self.line = self.s.insert("SalesInvoiceDetails", SalesInvoiceID=inv, LineNumber=1, ProductID=self.prod, Quantity=8,
                                  UnitFactor=1, UnitPrice=8, Discount=0, NetAmount=64, Tax=0, LineTotal=64, UnitCost=5)
        for bid, qty in ((self.near, -5), (self.ok, -2)):
            self.s.insert("BatchMoves", BatchID=bid, MoveType="SALE", MoveDate=day(0, 10), Quantity=qty, SalesDetailID=self.line)

    def test_quantity_and_state_of_each_batch(self):
        rows = {r[0]: r[1:] for r in self.c.execute(
            "SELECT BatchNo, Remaining, ExpiryState, StateName FROM BatchListQuery WHERE ProductID = ?", (self.prod,))}
        self.assertEqual(rows, {"B-NEAR": (0, "EMPTY", "نفدت"), "B-OK": (3, "OK", "سارية"), "B-OLD": (2, "EXPIRED", "منتهية")})
        self.assertEqual([r[0] for r in self.c.execute("SELECT BatchNo FROM BatchStockQuery WHERE ProductID = ?", (self.prod,))],
                         ["B-OLD", "B-OK"])

    def test_near_expiry(self):
        self.c.execute("UPDATE Products SET ExpiryAlertDays = 120 WHERE ProductID = ?", (self.prod,))
        rows = self.c.execute("SELECT BatchNo, StateName, StockValue FROM NearExpiryQuery WHERE ProductID = ?",
                              (self.prod,)).fetchall()
        self.assertEqual(rows, [("B-OLD", "منتهية", 10), ("B-OK", "قرب الانتهاء", 15)])

    def test_sales_not_taken_from_a_batch(self):
        row = self.c.execute("SELECT InvoiceNumber, Pieces, TakenQty, MissingQty FROM BatchesMissingQuery").fetchall()
        self.assertEqual(row, [("INV-BAT", 8, 7, 1)])
        self.s.insert("BatchMoves", BatchID=self.ok, MoveType="SALE", MoveDate=day(0, 10), Quantity=-1, SalesDetailID=self.line)
        self.assertEqual(self.c.execute("SELECT Count(*) FROM BatchesMissingQuery").fetchone(), (0,))

    def test_moves_with_their_document(self):
        rows = self.c.execute("SELECT MoveName, Quantity, DocRef FROM BatchMoveQuery WHERE BatchID = ?", (self.ok,)).fetchall()
        self.assertEqual(sorted(rows, key=lambda r: r[1]), [("بيع", -2, "INV-BAT"), ("استلام", 5, None)])


class SchemaAndScreenTests(unittest.TestCase):

    def test_tables_and_fields(self):
        batches = {f.name: f for f in table("ProductBatches").fields}
        self.assertEqual(batches["ProductID"].fk, "Products.ProductID")
        self.assertEqual(batches["PurchaseInvoiceID"].fk, "PurchaseInvoices.PurchaseInvoiceID")
        self.assertIsNone(batches["EmployeeID"].fk)
        self.assertTrue(any(ix.unique and ix.fields == ["ProductID", "WarehouseID", "BatchNo"]
                            for ix in table("ProductBatches").indexes))
        moves = {f.name: f for f in table("BatchMoves").fields}
        self.assertEqual(moves["BatchID"].fk, "ProductBatches.BatchID")
        self.assertIsNone(moves["SalesDetailID"].fk)
        products = {f.name: f for f in table("Products").fields}
        self.assertEqual((products["HasExpiry"].default, products["ExpiryAlertDays"].default), ("False", "30"))

    def test_screen_permission_and_reports(self):
        self.assertIn(("frmBatches", "التشغيلات وتواريخ الانتهاء", "المخزون", "BATCHES", True, True, True), SCREEN_LIST)
        self.assertEqual(F.SCREEN_PERMISSIONS["frmBatches"], "BATCHES")
        stock = {m.name: m for m in F.all_forms()}["frmInventory"]
        self.assertIn("btnBatches", {c.name for c in stock.controls})
        keys = {r.key: r.query for r in F.REPORTS}
        self.assertEqual((keys["BATCH_STOCK"], keys["NEAR_EXPIRY"], keys["BATCHES_MISSING"]),
                         ("BatchStockQuery", "NearExpiryQuery", "BatchesMissingQuery"))


class CodeTests(unittest.TestCase):

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in set(R.RECEIVE_MESSAGES + R.ADJUST_MESSAGES + R.TRANSFER_MESSAGES + R.WRITE_OFF_MESSAGES
                       + R.EXPIRED_MESSAGES) | {R.MSG_ALERT, R.MSG_HAS_MOVES}:
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)

    def test_same_order_of_the_checks(self):
        for vba, cs, messages in (("ReceiveBatchProblem", "ReceiveProblemAsync", R.RECEIVE_MESSAGES),
                                  ("AdjustBatchProblem", "AdjustProblemAsync", R.ADJUST_MESSAGES[:3]),
                                  ("TransferBatchProblem", "TransferProblemAsync", R.TRANSFER_MESSAGES[:4]),
                                  ("WriteOffBatchProblem", "WriteOffProblemAsync", R.WRITE_OFF_MESSAGES[:2] + R.WRITE_OFF_MESSAGES[3:]),
                                  ("WriteOffExpiredProblem", "WriteOffExpiredProblemAsync", R.EXPIRED_MESSAGES)):
            body = proc(VBA, vba)
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), vba)
            body = SERVICE[SERVICE.index(f"public async Task<string> {cs}"):]
            body = body[:body.index("\n    }\n")]
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), cs)

    def test_the_sale_posting_is_untouched(self):
        self.assertNotIn("BatchMoves", read("src", "vba", "modSales.bas"))
        self.assertNotIn("BatchMoves", read("web", "src", "RetailStore.Data", "Services", "SalesService.cs"))

    def test_write_off_is_a_stock_issue_to_the_waste_party(self):
        body = proc(VBA, "WriteOffList")
        self.assertLess(body.index('CreateStockDocument("ISSUE"'), body.index("PostStockDocument"))
        self.assertIn("WastePartyID()", body)
        self.assertIn("'WRITE_OFF'", body)
        self.assertIn("ws.Rollback", body)
        self.assertIn("PostDocumentAsync", SERVICE)
        self.assertIn('AuditDeleted "BATCH_DELETE"', proc(VBA, "DeleteBatch"))

    def test_reports_bring_the_batches_up_to_date(self):
        self.assertIn("If BatchReportSyncs(CStr(r(0))) Then SyncBatches", read("src", "vba", "modScreens.bas"))
        self.assertIn("BatchService.ReportSyncs(r.Key)", read("web", "src", "RetailStore.Data", "Services", "ReportService.cs"))
        for key in ("BATCH_STOCK", "NEAR_EXPIRY", "BATCHES_MISSING"):
            self.assertIn(f'"{key}"', proc(VBA, "BatchReportSyncs"))
            self.assertIn(f'"{key}"', SERVICE)

    def test_the_in_access_test_is_run(self):
        self.assertIn('"TestBatches"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestBatches"))


class WebTests(unittest.TestCase):

    def test_page_and_api(self):
        self.assertIn('@page "/batches"', PAGE)
        self.assertIn("Batches.OpenProblemAsync", PAGE)
        self.assertIn("ConfirmDialog.AskAsync", PAGE)
        for op in ("BatchProducts", "ProductBatches", "SaveBatchSettings", "NearExpiryBatches", "BatchMoves", "ReceiveBatch",
                   "AdjustBatch", "TransferBatch", "WriteOffBatch", "WriteOffExpiredBatches", "DeleteBatch"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count(".Needs(\"BATCHES\""), API.count(".WithSummary("))
        self.assertIn('"batches", "frmBatches"', read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs"))


class Static_modBatches(VbaModuleChecks, unittest.TestCase):
    module_name = "modBatches"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
