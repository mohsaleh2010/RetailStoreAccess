"""Assembly and simple manufacturing (modAssembly, frmAssembly, docs/123-Assembly.md, module 13 of docs/69):
  * the tables ProductComponents / AssemblyOrders / AssemblyLines, the permission ASSEMBLY, the screen and its button on the
    stock screen, the two stock move types and the sequence; no journal source (the value stays in the warehouse);
  * the mirror of the rules (tools/assembly_reference.py): the checks of a component (itself, a loop), the lines and costs of an
    order, the cost of one piece, the moves of posting and unposting, the estimated cost and what the stock can make;
  * the saved queries on the SQLite mirror: the components with their estimated cost, the orders, their lines, the report,
    the party of the moves, the stock value of the moves;
  * the code: the same checks, order and messages in VBA, C# and Python; the in-Access test;
  * the web: the page /assembly, the service and the API (xUnit: AssemblyTests).
"""
import os
import re
import sys
import unittest
from decimal import Decimal

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import assembly_reference as R
import forms as F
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


VBA = read("src", "vba", "modAssembly.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "AssemblyService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "Stock", "AssemblyPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "AssemblyApi.cs")
D = Decimal


class MirrorTests(unittest.TestCase):

    def test_lines_and_the_cost_of_one_piece(self):
        lines, total = R.order_lines([(1, 2, 4), (2, 1, D("1.5")), (3, D("0.25"), D("3.3333"))], 3)
        self.assertEqual(lines, [(1, D("6.0000"), 4, D("24.00")), (2, D("3.0000"), D("1.5"), D("4.50")),
                                 (3, D("0.7500"), D("3.3333"), D("2.50"))])
        self.assertEqual(total, D("31.00"))
        self.assertEqual(R.unit_cost(total, 3), D("10.3333"))
        self.assertEqual(R.unit_cost(10, 0), 0)
        self.assertEqual(R.bom_cost([(2, 4), (1, D("1.5"))]), D("9.50"))

    def test_what_the_stock_can_make(self):
        self.assertEqual(R.buildable([(2, 10), (1, 10)]), 5)
        self.assertEqual(R.buildable([(D("0.3"), 1)]), 3)
        self.assertEqual(R.buildable([(2, 10), (1, -2)]), 0)
        self.assertEqual(R.buildable([]), 0)

    def test_posting_keeps_the_value_and_unposting_takes_it_back(self):
        moves, after, total, cost = R.post((9, 2, 8), 3, [(1, 2, 10, 4), (2, 1, 10, D("1.5"))])
        self.assertEqual((total, cost), (D("28.50"), D("9.5000")))
        self.assertEqual(sum(D(q) * D(c) for _, q, c, _ in moves), 0)          # the value of the warehouse does not move
        self.assertEqual([t for *_, t in moves], [16, 16, 17])
        self.assertEqual(after[9], (5, D("8.9000")))                           # (2 x 8 + 3 x 9.5) / 5
        self.assertEqual(after[1], (4, 4))
        back = R.unpost({9: after[9], 1: after[1], 2: after[2]}, moves)
        self.assertEqual(back[1], (10, 4))
        self.assertEqual(back[2], (10, D("1.5")))
        self.assertEqual(back[9], (2, D("8.0000")))

    def test_loops_in_the_bill_of_materials(self):
        bom = {9: [1, 2], 2: [5]}
        self.assertTrue(R.contains(bom, 9, 5))
        self.assertFalse(R.contains(bom, 2, 9))
        self.assertEqual(R.component_problem(True, True, True, 5, 9, bom, 1), R.MSG_CYCLE)    # 9 is made with 5
        self.assertEqual(R.component_problem(True, True, True, 9, 9, bom, 1), R.MSG_SELF)
        self.assertEqual(R.component_problem(True, True, True, 9, 3, bom, 1), "")

    def test_the_checks_in_their_order(self):
        self.assertEqual(R.component_problem(False, True, True, 1, 2, {}, 1), R.MSG_PERMISSION)
        self.assertEqual(R.component_problem(True, False, True, 1, 2, {}, 1), R.MSG_PRODUCT)
        self.assertEqual(R.component_problem(True, True, False, 1, 2, {}, 1), R.MSG_COMPONENT)
        self.assertEqual(R.component_problem(True, True, True, 1, 2, {}, 0), R.MSG_COMPONENT_QTY)
        self.assertEqual(R.header_problem(True, True, 0, 1, True), R.MSG_NO_BOM)
        self.assertEqual(R.header_problem(True, True, 2, 0, True), R.MSG_QTY)
        self.assertEqual(R.header_problem(True, True, 2, 1, False), R.MSG_WAREHOUSE)
        self.assertEqual(R.header_problem(True, True, 2, 1, True), "")


class QueryTests(unittest.TestCase):
    """A kit made of 2 x A (average 4) and 1 x B (average 1.5): 3 kits posted in the main warehouse."""

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        self.s = Store(self.c, now=day(0, 9))
        s = self.s

        def product(code, name, qty, avg):
            return s.insert("Products", ProductCode=code, ProductName=name, CategoryID=1, UnitID=1, PurchasePrice=avg,
                            SellingPrice=20, CurrentQuantity=qty, AverageCost=avg, MinimumQuantity=0, IsActive=1, TrackStock=1,
                            VATCategory="S")
        self.kit = product("ASM-K", "طقم هدايا", 3, 9.5)
        self.a = product("ASM-A", "علبة", 4, 4)
        self.b = product("ASM-B", "شريط", 7, 1.5)
        s.insert("ProductComponents", ProductID=self.kit, ComponentID=self.a, Quantity=2)
        s.insert("ProductComponents", ProductID=self.kit, ComponentID=self.b, Quantity=1, Notes="أحمر")
        self.doc = s.insert("AssemblyOrders", AssemblyNumber="ASM-000001", AssemblyDate=day(0, 10), ProductID=self.kit, Quantity=3,
                            WarehouseID=1, Status="POSTED", ComponentsCost=28.5, UnitCost=9.5, EmployeeID=1)
        moves, _, _, _ = R.post((self.kit, 0, 0), 3, [(self.a, 2, 10, 4), (self.b, 1, 10, D("1.5"))])
        for n, (pid, q, cost, tt) in enumerate(moves, 1):
            if tt == R.TT_ASSEMBLY_ISSUE:
                s.insert("AssemblyLines", AssemblyID=self.doc, LineNumber=n, ComponentID=pid, QtyPer=2 if pid == self.a else 1,
                         Quantity=float(-q), UnitCost=float(cost), LineCost=float(-q * cost))
            s.insert("InventoryTransactions", TransactionDate=day(0, 10), ProductID=pid, TransactionTypeID=tt, Quantity=float(q),
                     UnitCost=float(cost), QuantityAfter=0, ReferenceType="ASSEMBLY", ReferenceID=self.doc,
                     ReferenceNumber="ASM-000001", WarehouseID=1)

    def test_components_and_their_estimated_cost(self):
        rows = self.c.execute("SELECT ComponentName, Quantity, AverageCost, EstCost, ComponentStock FROM ProductComponentQuery "
                              "WHERE ProductID = ? ORDER BY ComponentLineID", (self.kit,)).fetchall()
        self.assertEqual(rows, [("علبة", 2, 4, 8, 4), ("شريط", 1, 1.5, 1.5, 7)])

    def test_orders_lines_report_and_party(self):
        self.assertEqual(self.c.execute("SELECT AssemblyNumber, ProductName, Quantity, StatusName, ComponentsCost FROM "
                                        "AssemblyListQuery").fetchall(), [("ASM-000001", "طقم هدايا", 3, "مُرحَّل", 28.5)])
        self.assertEqual(self.c.execute("SELECT ComponentName, Quantity, LineCost FROM AssemblyLineQuery ORDER BY LineNumber").fetchall(),
                         [("علبة", 6, 24), ("شريط", 3, 4.5)])
        self.db.params.update({"PeriodStart": day(30), "PeriodEnd": day(-1)})
        self.assertEqual(self.c.execute("SELECT AssemblyNumber, Quantity, UnitCost FROM AssemblyReportQuery").fetchall(),
                         [("ASM-000001", 3, 9.5)])
        parties = self.c.execute(
            "SELECT t.ProductID, m.PartyName FROM qryStockMoveParty AS m INNER JOIN InventoryTransactions AS t ON m.TransactionID = "
            "t.TransactionID WHERE t.ReferenceType = 'ASSEMBLY'").fetchall()
        self.assertEqual(sorted(parties), [(self.a, "طقم هدايا"), (self.b, "طقم هدايا")])   # the components went into the kit

    def test_the_value_of_the_warehouse_does_not_move(self):
        self.assertEqual(self.c.execute("SELECT Sum(Quantity * UnitCost) FROM InventoryTransactions WHERE ReferenceType = "
                                        "'ASSEMBLY'").fetchone()[0], 0)
        self.assertEqual(self.c.execute("SELECT TypeName FROM TransactionTypes WHERE TransactionTypeID = 17").fetchone()[0],
                         "استلام صنف مجمَّع (أمر تجميع)")


class SchemaAndScreenTests(unittest.TestCase):

    def test_tables_seeds_and_screen(self):
        self.assertEqual({f.name: f for f in table("AssemblyLines").fields}["AssemblyID"].fk, "AssemblyOrders.AssemblyID")
        self.assertEqual({f.name: f for f in table("AssemblyOrders").fields}["WarehouseID"].fk, "Warehouses.WarehouseID")
        self.assertIsNone({f.name: f for f in table("ProductComponents").fields}["ComponentID"].fk)   # the 32 indexes of Products
        self.assertIn("UX_ProductID_ComponentID", {i.name for i in table("ProductComponents").indexes})
        self.assertIn((16, "ASSEMBLY_ISSUE", "صرف مكونات لأمر تجميع", -1, False), table("TransactionTypes").seed_rows)
        self.assertIn("ASSEMBLY", [r[0] for r in table("Sequences").seed_rows])
        self.assertIn(("frmAssembly", "التجميع والتصنيع", "المخزون", "ASSEMBLY", True, True, True), SCREEN_LIST)
        self.assertEqual(F.SCREEN_PERMISSIONS["frmAssembly"], "ASSEMBLY")
        inventory = {m.name: m for m in F.all_forms()}["frmInventory"]
        self.assertIn("btnAssembly", {c.name for c in inventory.controls})
        keys = {r.key: r.query for r in F.REPORTS}
        self.assertEqual((keys["ASSEMBLY_ORDERS"], keys["PRODUCT_COMPONENTS"]), ("AssemblyReportQuery", "ProductComponentQuery"))
        self.assertFalse([q for q in Q.JOURNAL_SOURCE_QUERIES if "Assembly" in q])     # no entry: the value stays in the warehouse


class CodeTests(unittest.TestCase):

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in set(R.COMPONENT_MESSAGES + R.HEADER_MESSAGES + R.POST_MESSAGES + R.UNPOST_MESSAGES) | {
                R.MSG_DELETE_DRAFT, R.OPERATION_POST, R.OPERATION_UNPOST}:
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)
        self.assertIn(R.MSG_WAREHOUSE, read("src", "vba", "modWarehouses.bas"))

    def test_same_order_of_the_checks(self):
        for vba, cs, messages in (("ComponentProblem", "ComponentProblemAsync", R.COMPONENT_MESSAGES),
                                  ("AssemblyHeaderProblem", "HeaderProblemAsync", R.HEADER_MESSAGES),
                                  ("AssemblyPostProblem", "PostProblemAsync", R.POST_MESSAGES),
                                  ("AssemblyUnpostProblem", "UnpostProblemAsync", R.UNPOST_MESSAGES)):
            body = proc(VBA, vba)
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), vba)
            body = SERVICE[SERVICE.index(f"Task<string> {cs}"):]
            body = body[:body.index("\n    }\n")]
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), cs)

    def test_posting_is_one_transaction_with_its_moves(self):
        body = proc(VBA, "PostAssembly")
        self.assertLess(body.index("CheckStockAvailable"), body.index("ws.BeginTrans"))
        self.assertLess(body.index("ws.BeginTrans"), body.index("TT_ASSEMBLY_ISSUE"))
        self.assertLess(body.index("TT_ASSEMBLY_ISSUE"), body.index("TT_ASSEMBLY_RECEIPT"))
        self.assertLess(body.index("TT_ASSEMBLY_RECEIPT"), body.index("ws.CommitTrans"))
        self.assertIn("ws.Rollback", body)
        self.assertIn("ClosedPeriodProblem(Date)", proc(VBA, "AssemblyPostProblem"))
        self.assertIn("CheckStockAvailable", proc(VBA, "UnpostAssembly"))
        self.assertIn("WeightedAverage", proc(VBA, "UnpostAssembly"))
        self.assertIn('AuditDeleted "ASSEMBLY_DELETE"', proc(VBA, "DeleteAssembly"))
        self.assertIn('AuditDeleted "BOM_DELETE"', proc(VBA, "RemoveProductComponent"))
        self.assertIn('AuditEdited "ASSEMBLY_UNPOST"', proc(VBA, "UnpostAssembly"))
        self.assertIn("TtAssemblyIssue = 16", SERVICE)
        self.assertIn("TtAssemblyReceipt = 17", SERVICE)

    def test_the_in_access_test_is_run(self):
        self.assertIn('"TestAssembly"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestAssembly"))


class WebTests(unittest.TestCase):

    def test_page_and_api(self):
        self.assertIn('@page "/assembly"', PAGE)
        self.assertIn("Assembly.OpenProblemAsync", PAGE)
        self.assertIn("ConfirmDialog.AskAsync", PAGE)
        for op in ("AssemblyBoms", "ProductComponents", "SetProductComponent", "RemoveProductComponent", "AssemblyOrders",
                   "AssemblyOrder", "SaveAssemblyOrder", "ChangeAssemblyOrder", "PostAssemblyOrder", "UnpostAssemblyOrder",
                   "DeleteAssemblyOrder"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count('.Needs("ASSEMBLY"'), API.count(".WithSummary("))
        self.assertIn('"assembly", "frmAssembly"', read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs"))


class Static_modAssembly(VbaModuleChecks, unittest.TestCase):
    module_name = "modAssembly"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
