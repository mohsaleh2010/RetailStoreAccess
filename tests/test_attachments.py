"""Attachments (modAttachments, frmAttachments, docs/126-Attachments.md, module 17 of docs/69):
  * the table Attachments (no relationship: DocID points to a record of one of many tables), Settings.AttachMaxKB, the
    permission ATTACHMENTS, the screen and its buttons on the purchase view, the cheques and the human resources screen, the
    accounting hub tile, the report; no journal source;
  * the mirror of the rules (tools/attachment_reference.py): the kinds, the file name and extension, the checks in their order,
    the delete, the limit, Base64;
  * the saved queries on the SQLite mirror: the list with the number or the name of the record, the report;
  * the content never in the audit trail, and a long text moved to SQL Server in parts (CopyTable);
  * the code: the same kinds, extensions, checks, order and messages in VBA, C# and Python; the in-Access test;
  * the web: the page /attachments, the file route, the service and the API (xUnit: AttachmentTests).
"""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import attachment_reference as R
import forms as F
import queries as Q
import sql_transfer_reference as T
from access_sqlite import AccessOnSqlite, day
from helpers import VbaModuleChecks
from schema import table
from sim import Store

ROOT = os.path.join(HERE, "..")


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8") as fh:
        return fh.read()


def proc(text, name):
    m = re.search(rf"^(?:Public |Private )?(?:Function|Sub) {name}\(.*?^End (?:Function|Sub)", text, re.M | re.S)
    assert m, name
    return m.group(0)


def cs_method(text, name):
    body = text[text.index(name):]
    return body[:body.index("\n    }\n")]


VBA = read("src", "vba", "modAttachments.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "AttachmentService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "AttachmentsPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "AttachmentsApi.cs")
DOWNLOAD = read("web", "src", "RetailStore.Web", "AttachmentDownload.cs")


class MirrorTests(unittest.TestCase):

    def test_name_extension_and_type(self):
        self.assertEqual(R.file_name(r"C:\docs\x\فاتورة 15.pdf"), "فاتورة 15.pdf")
        self.assertEqual(R.file_name("a/b/c.png"), "c.png")
        self.assertEqual((R.extension("Scan.Invoice.PDF"), R.extension("README"), R.extension(".env"), R.extension("a.")),
                         ("pdf", "", "", ""))
        self.assertTrue(R.extension_ok("a.JPG"))
        for bad in ("setup.exe", "page.html", "x.svg", "macro.xlsm", "a.js", "noext"):
            self.assertFalse(R.extension_ok(bad), bad)
        long_name = "a" * 300 + ".pdf"
        self.assertEqual(len(R.file_name(long_name)), 255)
        self.assertTrue(R.file_name(long_name).endswith(".pdf"))
        self.assertEqual(R.content_type("x.PDF"), "application/pdf")
        self.assertEqual(R.content_type("x"), "application/octet-stream")
        self.assertEqual(set(R.CONTENT_TYPES), set(R.ALLOWED_EXTENSIONS))

    def test_the_checks_in_their_order(self):
        ok = dict(can=True, kind_code="SUPPLIER", doc_id=3, found=True, name="a.pdf", size=10, max_kb=2048)
        self.assertEqual(R.attach_problem(**ok), "")
        for change, msg in [(dict(can=False), R.MSG_PERMISSION), (dict(kind_code="INVOICE"), R.MSG_KIND),
                            (dict(doc_id=0), R.MSG_RECORD), (dict(found=False), R.MSG_NOT_FOUND), (dict(name=" "), R.MSG_FILE),
                            (dict(name="run.exe"), R.MSG_EXTENSION), (dict(size=0), R.MSG_EMPTY),
                            (dict(size=2048 * 1024 + 1), R.size_message(2048))]:
            self.assertEqual(R.attach_problem(**dict(ok, **change)), msg, change)
        self.assertEqual(R.attach_problem(**dict(ok, size=2048 * 1024)), "")
        self.assertEqual(R.size_message(10), "حجم الملف أكبر من الحد المسموح: 10 كيلوبايت.")

    def test_delete_and_limit(self):
        self.assertEqual(R.delete_problem(False, True, 5, 5, True), R.MSG_PERMISSION)
        self.assertEqual(R.delete_problem(True, False, 5, 5, True), R.MSG_NO_ATTACHMENT)
        self.assertEqual(R.delete_problem(True, True, 5, 6, False), R.MSG_DELETE_OWNER)
        self.assertEqual(R.delete_problem(True, True, 5, 6, True), "")
        self.assertEqual(R.delete_problem(True, True, 5, 5, False), "")
        self.assertEqual(R.limit_problem(False, 100), R.MSG_SETTINGS)
        for bad in (None, 5, 10241, 10.5):
            self.assertEqual(R.limit_problem(True, bad), R.MSG_LIMIT, bad)
        self.assertEqual(R.limit_problem(True, 10), "")

    def test_base64_without_line_breaks(self):
        data = bytes(range(256)) * 100
        text = R.encode(data)
        self.assertNotIn("\n", text)
        self.assertEqual(R.decode(text), data)
        self.assertEqual(R.decode("UmV0YWls\r\nU3RvcmU="), b"RetailStore")       # MSXML wraps its lines
        self.assertEqual(R.encode(b"RetailStore"), "UmV0YWlsU3RvcmU=")
        self.assertEqual((R.size_kb(1024), R.size_kb(1536), R.size_kb(11)), (1.0, 1.5, 0.0))


class QueryTests(unittest.TestCase):
    """A purchase invoice with a file, a supplier with a file, the report of a period."""

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        s = Store(self.c, now=day(0, 9))
        self.sup = s.insert("Suppliers", SupplierName="مورد المرفقات")
        s.insert("Attachments", DocType="PURCHASE", DocID=12, DocNumber="PUR-000012", FileName="فاتورة.pdf", FileExt="pdf",
                 FileSize=2048, FileData="AAAA", CreatedBy=1, CreatedAt=day(2, 10))
        s.insert("Attachments", DocType="SUPPLIER", DocID=self.sup, FileName="عقد.docx", FileExt="docx", FileSize=512,
                 FileData="AAAA", Description="عقد التوريد", CreatedBy=1, CreatedAt=day(1, 11))

    def test_the_list(self):
        rows = self.c.execute("SELECT DocTypeName, DocLabel, FileName, SizeKB, CreatorName FROM AttachmentListQuery "
                              "ORDER BY AttachmentID").fetchall()
        creator = self.c.execute("SELECT EmployeeName FROM Employees WHERE EmployeeID = 1").fetchone()[0]
        self.assertEqual(rows, [("فاتورة شراء", "PUR-000012", "فاتورة.pdf", 2.0, creator),
                                ("مورد", "مورد المرفقات", "عقد.docx", 0.5, creator)])
        self.assertNotIn("FileData", [d[0] for d in self.c.execute("SELECT * FROM AttachmentListQuery").description])

    def test_the_report(self):
        self.db.params.update({"PeriodStart": day(1), "PeriodEnd": day(0)})
        rows = self.c.execute("SELECT DocTypeName, DocLabel, Description FROM AttachmentReportQuery").fetchall()
        self.assertEqual(rows, [("مورد", "مورد المرفقات", "عقد التوريد")])

    def test_every_kind_has_its_name(self):
        sql = Q.attachment_kind_name("x")
        for code, caption, *_ in R.KINDS:
            self.assertIn(f"'{caption}'", sql)
        self.assertEqual(sql.count("IIf("), len(R.KINDS) - 1)


class TransferTests(unittest.TestCase):
    """A file longer than LONG_CHUNK goes to SQL Server in parts (CopyTable / AppendLongTexts), and comes out whole."""

    def test_a_long_attachment_is_moved_whole(self):
        db = AccessOnSqlite()
        db.load_fixture()
        s = Store(db.con, now=day(0, 9))
        big = R.encode(os.urandom(70000))                   # about 93,000 characters: four parts
        self.assertGreater(len(big), 3 * T.LONG_CHUNK)
        sup = s.insert("Suppliers", SupplierName="مورد النقل")
        s.insert("Attachments", DocType="SUPPLIER", DocID=sup, FileName="scan.png", FileExt="png", FileSize=70000, FileData=big,
                 CreatedBy=1, CreatedAt=day(0, 10))
        server = T.server_database()
        T.transfer(db.con, server)
        self.assertEqual(server.execute("SELECT FileData FROM Attachments").fetchone()[0], big)
        self.assertTrue(all(ok for _, ok in T.compare(db.con, server)))

    def test_the_vba_sends_the_rest_in_parts(self):
        sql = read("src", "vba", "modSqlServer.bas")
        self.assertIn("Private Const LONG_CHUNK As Long = 30000", sql)
        copy = proc(sql, "CopyTable")
        self.assertIn("If Len(Nz(v, \"\")) > LONG_CHUNK Then", copy)
        self.assertLess(copy.index("InsertBatchSql("), copy.index("AppendLongTexts(Connect, TableName, tails)"))
        self.assertIn("For pos = 1 To Len(t(3)) Step LONG_CHUNK", proc(sql, "AppendLongTexts"))


class SchemaAndScreenTests(unittest.TestCase):

    def test_table_permission_screen_and_report(self):
        fields = {f.name: f for f in table("Attachments").fields}
        self.assertIsNone(fields["DocID"].fk)                                       # many tables
        self.assertIsNone(fields["CreatedBy"].fk)                                   # the 32 indexes of Employees
        self.assertEqual(fields["FileData"].kind, "MEMO")
        kinds = re.findall(r'"(\w+)"', fields["DocType"].rule)
        self.assertEqual(kinds, R.KIND_CODES)
        self.assertIn("IX_DocType_DocID", {i.name for i in table("Attachments").indexes})
        st = {f.name: f for f in table("Settings").fields}["AttachMaxKB"]
        self.assertEqual((st.default, st.rule), ("2048", ">=10 And <=10240"))
        self.assertEqual((R.MIN_KB, R.MAX_KB, R.DEFAULT_KB), (10, 10240, 2048))
        self.assertIn("ATTACHMENTS", [r[0] for r in table("Permissions").seed_rows])
        self.assertIn((2, "ATTACHMENTS"), table("RolePermissions").seed_rows)          # the manager attaches files
        self.assertNotIn((3, "ATTACHMENTS"), table("RolePermissions").seed_rows)
        self.assertEqual(F.SCREEN_PERMISSIONS["frmAttachments"], "ATTACHMENTS")
        self.assertEqual({r.key: r.query for r in F.REPORTS}["ATTACHMENTS"], "AttachmentReportQuery")
        self.assertFalse([q for q in Q.JOURNAL_SOURCE_QUERIES if "Attach" in q])

    def test_reached_from_the_documents(self):
        forms = {m.name: m for m in F.all_forms()}
        for form, button, call in [("frmPurchaseView", "btnAttachments", 'OpenAttachments "PURCHASE", Me!txtInvoiceID.Value'),
                                   ("frmCheques", "btnAttachments", 'OpenAttachments "CHEQUE", Nz(Me!lstCheques.Value, 0)'),
                                   ("frmHR", "btnContractFiles", 'OpenAttachments "CONTRACT", Nz(Me!lstContracts.Value, 0)'),
                                   ("frmHR", "btnEmployeeFiles", 'OpenAttachments "EMPLOYEE", Nz(Me!cboEmployee.Value, 0)'),
                                   ("frmAccounting", "btnTileAttachments", 'OpenScreen "frmAttachments"')]:
            self.assertIn(button, {c.name for c in forms[form].controls}, form)
            self.assertIn(call, "\n".join(forms[form].code), form)
        kinds = {c.name: c for c in forms["frmAttachments"].controls}["cboKind"].props["RowSource"].split(";")
        self.assertEqual(kinds[0::2], R.KIND_CODES)


class CodeTests(unittest.TestCase):

    def test_same_kinds_and_extensions_in_vba_csharp_and_python(self):
        self.assertIn('Private Const ATTACH_KINDS As String = ";' + ";".join(R.KIND_CODES) + ';"', VBA)
        self.assertIn('Private Const ATTACH_EXTENSIONS As String = ";' + ";".join(R.ALLOWED_EXTENSIONS) + ';"', VBA)
        cs_kinds = re.findall(r'\("(\w+)", "([^"]+)", "(\w+)", "(\w+)", (?:"(\w+)"|null)\)', SERVICE)
        self.assertEqual([(a, b, c, d, e or None) for a, b, c, d, e in cs_kinds], R.KINDS)
        self.assertEqual(re.findall(r'"(\w+)"', SERVICE[SERVICE.index("Extensions ="):SERVICE.index("];", SERVICE.index("Extensions ="))]),
                         R.ALLOWED_EXTENSIONS)
        for code, _, tbl, key, number in R.KINDS:
            self.assertIn(f'Case "{code}": AttachKindTable = "{tbl}"', proc(VBA, "AttachKindTable"))
            self.assertIn(f'Case "{code}": AttachKindKey = "{key}"', proc(VBA, "AttachKindKey"))
            if number:
                self.assertIn(f'AttachKindNumber = "{number}"', proc(VBA, "AttachKindNumber"))
        add = proc(VBA, "AttachmentAdd")
        self.assertIn(";".join("*." + e for e in R.ALLOWED_EXTENSIONS), add)
        for code, ctype in R.CONTENT_TYPES.items():
            self.assertIn(f'["{code}"] = "{ctype}"', SERVICE)

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in set(R.ATTACH_MESSAGES + R.DELETE_MESSAGES + R.LIMIT_MESSAGES + [R.MSG_SIZE_B]):
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)

    def test_same_order_of_the_checks(self):
        for vba, cs, messages in (("AttachmentProblem", "Task<string> AttachProblemAsync", R.ATTACH_MESSAGES),
                                  ("AttachDeleteProblem", "Task<string> DeleteProblemAsync", R.DELETE_MESSAGES),
                                  ("AttachLimitProblem", "Task<string> LimitProblemAsync", R.LIMIT_MESSAGES)):
            for body, name in ((proc(VBA, vba), vba), (cs_method(SERVICE, cs), cs)):
                text = body.replace("NoPermission", R.MSG_PERMISSION).replace("NotFound", R.MSG_NO_ATTACHMENT)
                text = text.replace("SizeMessage(", R.MSG_SIZE_A).replace("AttachSizeMessage(", R.MSG_SIZE_A)
                at = [text.index(m) for m in messages]
                self.assertEqual(at, sorted(at), name)

    def test_the_content_never_goes_to_the_audit(self):
        self.assertIn('"FileData"', proc(read("src", "vba", "modAudit.bas"), "SkippedField"))
        self.assertIn('"FileData"', read("web", "src", "RetailStore.Data", "Services", "Audit.cs").split("SkippedFields =")[1].split(";")[0])
        delete = proc(VBA, "DeleteAttachment")
        self.assertIn('Set auditBefore = AuditSnapshot("Attachments", "AttachmentID", AttachmentID)', delete)
        self.assertIn('AuditDeleted "ATTACHMENT_DELETE", "Attachments", AttachmentID, auditBefore', delete)
        self.assertIn('AuditEdited "ATTACH_SETTINGS"', proc(VBA, "SaveAttachLimit"))
        self.assertIn('"ATTACHMENT_DELETE"', SERVICE)
        self.assertNotIn("FileData", proc(VBA, "SaveAttachmentData").split("LogAction")[1])

    def test_the_file_is_base64_without_line_breaks(self):
        enc = proc(VBA, "AttachFileToBase64")
        self.assertIn('el.DataType = "bin.base64"', enc)
        self.assertIn("Replace(Replace(el.Text, vbLf, \"\"), vbCr, \"\")", enc)
        self.assertIn("Convert.ToBase64String(content)", SERVICE)
        self.assertIn("Convert.FromBase64String", SERVICE)

    def test_the_in_access_test(self):
        self.assertIn('"TestAttachments"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestAttachments"))


class WebTests(unittest.TestCase):

    def test_page_file_route_and_api(self):
        self.assertIn('@page "/attachments"', PAGE)
        self.assertIn("Attachments.OpenProblemAsync(me)", PAGE)
        self.assertIn("ConfirmDialog.AskAsync", PAGE)
        self.assertIn("Attachments.AttachProblemAsync(", PAGE)
        self.assertLess(PAGE.index("AttachProblemAsync("), PAGE.index("OpenReadStream("))  # the size before the file is read
        self.assertNotIn("data:", PAGE)                                                  # docs/111: never a whole file in the page
        self.assertIn('"/attachment-files"', PAGE)
        self.assertIn('Route = "/attachment-files"', DOWNLOAD)
        self.assertIn("OpenProblemAsync(user, AttachmentService.Form)", DOWNLOAD)
        self.assertIn('XContentTypeOptions = "nosniff"', DOWNLOAD)
        self.assertIn("app.MapAttachmentDownload();", read("web", "src", "RetailStore.Web", "Program.cs"))
        for op in ("Attachments", "AttachmentRecords", "AttachmentFile", "AddAttachment", "DeleteAttachment", "AttachmentSettings",
                   "ChangeAttachmentSettings"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count('.Needs("ATTACHMENTS", Form'), 6)
        self.assertEqual(API.count('.Needs("SETTINGS")'), 1)
        pages = read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs")
        self.assertIn('"attachments", "frmAttachments"', pages)


class Static_modAttachments(VbaModuleChecks, unittest.TestCase):
    module_name = "modAttachments"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
