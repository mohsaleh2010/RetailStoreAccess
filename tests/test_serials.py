"""Serial numbers, warranty and repairs (modSerials, frmSerials, docs/119-Serial-Numbers-Warranty.md, module 10 of docs/69):
  * the tables ProductSerials / SerialRepairs, the product fields, the sequence, the permission SERIALS and the screen;
  * the mirror of the rules (tools/serial_reference.py): the serials typed, the end of the warranty (DateAdd "m"), the checks;
  * the saved queries on the SQLite mirror: the pieces of an invoice without serials, the list with the warranty state, the repairs;
  * the code: the same checks, order and messages in VBA, C# and Python; a receipt is all or nothing; a sale never passes the
    pieces of the invoice; the in-Access test;
  * the web: the page /serials, the service and the API (xUnit: SerialTests).
"""
import os
import re
import sys
import unittest
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms as F
import serial_reference as R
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


VBA = read("src", "vba", "modSerials.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "SerialService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "Stock", "SerialsPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "SerialsApi.cs")


class MirrorTests(unittest.TestCase):

    def test_serials_typed(self):
        self.assertEqual(R.serial_list("A1\r\n  A2 \r\n\r\n\tA3\rA4\n"), ["A1", "A2", "A3", "A4"])
        self.assertEqual(R.duplicate(["ab1", "x", "AB1"]), "ab1")
        self.assertEqual(R.duplicate(["a", "b"]), "")

    def test_end_of_the_warranty(self):
        for sold, months, until in R.CASES:
            self.assertEqual(R.warranty_end(sold, months), until, (sold, months))
        self.assertTrue(R.in_warranty(date(2026, 5, 1), date(2026, 5, 1)))
        self.assertFalse(R.in_warranty(date(2026, 5, 1), date(2026, 5, 2)))
        self.assertFalse(R.in_warranty(None, date(2026, 5, 2)))

    def test_the_checks_in_their_order(self):
        self.assertEqual(R.receive_problem(0, True, ["a"], []), R.MSG_PRODUCT)
        self.assertEqual(R.receive_problem(5, False, ["a"], []), R.MSG_NOT_TRACKED)
        self.assertEqual(R.receive_problem(5, True, [], []), R.MSG_NO_SERIALS)
        self.assertEqual(R.receive_problem(5, True, ["x" * 51], []), R.MSG_TOO_LONG + "x" * 51)
        self.assertEqual(R.receive_problem(5, True, ["a", "A"], []), R.MSG_DUPLICATE + "a")
        self.assertEqual(R.receive_problem(5, True, ["b", "a"], ["A"]), R.MSG_EXISTS + "a")
        self.assertEqual(R.receive_problem(5, True, ["b"], ["A"], on_purchase=False), R.MSG_NOT_ON_PURCHASE)
        self.assertEqual(R.receive_problem(5, True, ["b"], ["A"]), "")
        st = {"s1": "IN_STOCK", "s2": "SOLD"}
        self.assertEqual(R.sell_problem(5, 0, True, ["s1"], st, 2), R.MSG_INVOICE)
        self.assertEqual(R.sell_problem(5, 9, False, ["s1"], st, 2), R.MSG_NOT_ON_SALE)
        self.assertEqual(R.sell_problem(5, 9, True, ["s9"], st, 2), R.MSG_UNKNOWN + "s9")
        self.assertEqual(R.sell_problem(5, 9, True, ["S2"], st, 2), R.MSG_SOLD + "S2")
        self.assertEqual(R.sell_problem(5, 9, True, ["s1"], st, 0),
                         "عدد الأرقام أكبر من قطع الصنف الباقية بلا أرقام في الفاتورة (0).")
        self.assertEqual(R.sell_problem(5, 9, True, ["s1"], st, 1), "")
        self.assertEqual(R.finish_problem("DONE", "x", 0), R.MSG_NOT_OPEN)
        self.assertEqual(R.finish_problem("OPEN", " ", 0), R.MSG_RESULT)
        self.assertEqual(R.finish_problem("OPEN", "x", -1), R.MSG_COST)


class QueryTests(unittest.TestCase):
    """A product tracked by serial, three serials, an invoice of two pieces with one serial linked."""

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        self.s = Store(self.c, now=day(0, 9))
        self.cust = self.db.ids["C2"]
        self.prod = self.s.insert("Products", ProductCode="SER-1", ProductName="جوال تجربة", CategoryID=1, UnitID=1,
                                  PurchasePrice=800, SellingPrice=1000, CurrentQuantity=3, AverageCost=800, MinimumQuantity=0,
                                  HasSerial=1, WarrantyMonths=12, IsActive=1, TrackStock=1, VATCategory="S")
        self.inv = self.s.insert("SalesInvoices", InvoiceNumber="INV-SER", InvoiceDate=day(0, 10), CustomerID=self.cust,
                                 EmployeeID=1, PaymentType="CASH", PaymentMethodID=1, SubTotal=2000, Discount=0,
                                 TaxableAmount=2000, Tax=0, TotalAmount=2000, PaidAmount=2000, RemainingAmount=0,
                                 AmountTendered=0, ChangeDue=0)
        self.s.insert("SalesInvoiceDetails", SalesInvoiceID=self.inv, LineNumber=1, ProductID=self.prod, Quantity=2,
                      UnitFactor=1, UnitPrice=1000, Discount=0, NetAmount=2000, Tax=0, LineTotal=2000, UnitCost=800)
        until = R.warranty_end(date.today(), 12).isoformat()
        self.sold = self.s.insert("ProductSerials", ProductID=self.prod, SerialNo="S1", Status="SOLD", ReceivedDate=day(-5),
                                  SalesInvoiceID=self.inv, SoldDate=day(0), CustomerID=self.cust, WarrantyUntil=until)
        self.s.insert("ProductSerials", ProductID=self.prod, SerialNo="S2", Status="IN_STOCK", ReceivedDate=day(-5))
        self.s.insert("ProductSerials", ProductID=self.prod, SerialNo="S3", Status="SOLD", ReceivedDate=day(-5),
                      SalesInvoiceID=self.inv, SoldDate=day(-400), CustomerID=self.cust,
                      WarrantyUntil="2001-01-31 00:00:00")                   # long ended

    def test_pieces_without_serials(self):
        self.c.execute("UPDATE ProductSerials SET SalesInvoiceID = Null WHERE SerialNo = 'S3'")
        row = self.c.execute("SELECT InvoiceNumber, Pieces, LinkedCount, MissingCount FROM SerialsMissingQuery").fetchall()
        self.assertEqual(row, [("INV-SER", 2, 1, 1)])
        self.c.execute("UPDATE ProductSerials SET SalesInvoiceID = ? WHERE SerialNo = 'S3'", (self.inv,))
        self.assertEqual(self.c.execute("SELECT Count(*) FROM SerialsMissingQuery").fetchone(), (0,))

    def test_list_with_the_state_of_the_warranty(self):
        rows = dict(self.c.execute("SELECT SerialNo, WarrantyState FROM SerialListQuery WHERE ProductID = ?",
                                   (self.prod,)).fetchall())
        self.assertEqual(rows, {"S1": "داخل الضمان", "S2": "", "S3": "انتهى الضمان"})

    def test_repairs(self):
        self.s.insert("SerialRepairs", RepairNumber="RPR-1", SerialID=self.sold, ReceivedDate=day(0), Problem="شاشة",
                      InWarranty=1, Status="DONE", Result="تغيير", Cost=0)
        row = self.c.execute("SELECT SerialNo, WarrantyText, StatusName FROM SerialRepairQuery").fetchone()
        self.assertEqual(row, ("S1", "داخل الضمان", "تم الإصلاح"))


class SchemaAndScreenTests(unittest.TestCase):

    def test_tables_and_fields(self):
        serials = {f.name: f for f in table("ProductSerials").fields}
        self.assertEqual(serials["SalesInvoiceID"].fk, "SalesInvoices.SalesInvoiceID")
        self.assertEqual(serials["PurchaseInvoiceID"].fk, "PurchaseInvoices.PurchaseInvoiceID")
        self.assertIsNone(serials["EmployeeID"].fk)
        self.assertTrue(any(ix.unique and ix.fields == ["ProductID", "SerialNo"] for ix in table("ProductSerials").indexes))
        self.assertEqual({f.name: f for f in table("SerialRepairs").fields}["SerialID"].fk, "ProductSerials.SerialID")
        products = {f.name: f for f in table("Products").fields}
        self.assertEqual((products["HasSerial"].default, products["WarrantyMonths"].default), ("False", "0"))
        self.assertIn('("SERIAL_REPAIR", "RPR-"', read("tools", "schema.py"))

    def test_screen_permission_and_reports(self):
        self.assertIn(("frmSerials", "الأرقام التسلسلية والضمان", "المخزون", "SERIALS", True, True, True), SCREEN_LIST)
        self.assertEqual(F.SCREEN_PERMISSIONS["frmSerials"], "SERIALS")
        stock = {m.name: m for m in F.all_forms()}["frmInventory"]
        self.assertIn("btnSerials", {c.name for c in stock.controls})
        keys = {r.key: r.query for r in F.REPORTS}
        self.assertEqual((keys["SERIALS"], keys["SERIALS_MISSING"], keys["SERIAL_REPAIRS"]),
                         ("SerialListQuery", "SerialsMissingQuery", "SerialRepairQuery"))


class CodeTests(unittest.TestCase):

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in set(R.RECEIVE_MESSAGES + R.SELL_MESSAGES + R.REPAIR_MESSAGES) | {
                R.MSG_PICK_SERIAL, R.MSG_IN_STOCK, R.MSG_OPEN_REPAIR, R.MSG_DELETE_SOLD, R.MSG_HAS_REPAIRS, R.MSG_PROBLEM,
                R.MSG_DELIVER_AFTER, R.MSG_DELETE_OPEN, R.MSG_WARRANTY}:
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)
        self.assertIn("عدد الأرقام أكبر من قطع الصنف الباقية بلا أرقام في الفاتورة (", VBA)
        self.assertIn("عدد الأرقام أكبر من قطع الصنف الباقية بلا أرقام في الفاتورة (", SERVICE)

    def test_same_order_of_the_checks(self):
        for name, messages in (("ReceiveSerialsProblem", R.RECEIVE_MESSAGES), ("SellSerialsProblem", R.SELL_MESSAGES),
                               ("FinishRepairProblem", R.REPAIR_MESSAGES)):
            body = proc(VBA, name)
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), name)
            body = SERVICE[SERVICE.index(f"public async Task<string> {name}Async"):]
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), name)

    def test_receive_all_or_nothing_and_sale_within_the_pieces(self):
        receive = proc(VBA, "ReceiveSerials")
        self.assertLess(receive.index("ReceiveSerialsProblem"), receive.index("ws.BeginTrans"))
        sell = proc(VBA, "SellSerials")
        self.assertIn("WarrantyEnd(saleDate, months)", sell)
        self.assertIn("AND Status = 'IN_STOCK'", sell)
        self.assertIn("SerialPiecesLeft(InvoiceID, ProductID)", proc(VBA, "SellSerialsProblem"))
        self.assertIn("Quantity * UnitFactor", proc(VBA, "SerialPiecesLeft"))
        self.assertIn("Quantity * d.UnitFactor", SERVICE)
        self.assertIn('AuditDeleted "SERIAL_DELETE"', proc(VBA, "DeleteSerial"))
        self.assertIn('AuditDeleted "SERIAL_REPAIR_DELETE"', proc(VBA, "DeleteRepair"))

    def test_the_sale_posting_is_untouched(self):
        self.assertNotIn("ProductSerials", read("src", "vba", "modSales.bas"))

    def test_the_in_access_test_is_run(self):
        self.assertIn('"TestSerials"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestSerials"))


class WebTests(unittest.TestCase):

    def test_page_and_api(self):
        self.assertIn('@page "/serials"', PAGE)
        self.assertIn("Serials.OpenProblemAsync", PAGE)
        self.assertIn("ConfirmDialog.AskAsync", PAGE)
        for op in ("SerialProducts", "ProductSerials", "SaveSerialSettings", "ReceiveSerials", "SellSerials",
                   "ReturnSerial", "DeleteSerial", "FindSerial", "SerialRepairs", "OpenSerialRepair", "FinishSerialRepair",
                   "DeliverSerialRepair", "DeleteSerialRepair"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count(".Needs(\"SERIALS\""), API.count(".WithSummary("))
        self.assertIn('"serials", "frmSerials"', read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs"))


class Static_modSerials(VbaModuleChecks, unittest.TestCase):
    module_name = "modSerials"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
