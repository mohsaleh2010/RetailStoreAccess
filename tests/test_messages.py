"""Messages SMS / WhatsApp (modMessages, frmMessages, docs/127-Messages.md, module 16 of docs/69):
  * the tables Messages / MessageTemplates, the Settings of the gateways (their keys secret in the audit), the permission
    MESSAGES, the screens and their buttons on the sales invoice and the customer order, the hub tile, the report;
  * the mirror of the rules (tools/message_reference.py): the phone, the template, the checks in their order, the gateway
    request, the WhatsApp link;
  * the saved queries on the SQLite mirror: the list and the report;
  * the code: the same kinds, channels, checks, order and messages in VBA, C# and Python; the in-Access test;
  * the web: the page /messages, the service and the API (xUnit: MessageTests).
"""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms as F
import message_reference as R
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


def cs_method(text, name):
    body = text[text.index(name):]
    return body[:body.index("\n    }\n")]


VBA = read("src", "vba", "modMessages.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "MessageService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "MessagesPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "MessagesApi.cs")


class MirrorTests(unittest.TestCase):

    def test_phone(self):
        self.assertEqual(R.phone("0501234567", "SA"), "966501234567")
        self.assertEqual(R.phone("+966 50 123 4567", "SA"), "966501234567")
        self.assertEqual(R.phone("00201001234567", "SA"), "201001234567")
        self.assertEqual(R.phone("01001234567", "EG"), "201001234567")
        self.assertEqual(R.phone("٠٥٠١٢٣٤٥٦٧", "SA"), "966501234567")
        self.assertEqual(R.phone("966501234567", "SA"), "966501234567")
        self.assertEqual(R.phone("501234567", "SA"), "966501234567")
        for bad in ("", None, "123", "abc", "0" * 20):
            self.assertEqual(R.phone(bad, "SA"), "", bad)

    def test_render_and_amount(self):
        text = R.render("عزيزي {CUSTOMER}، فاتورتك {NUMBER} بمبلغ {AMOUNT} {CURRENCY} من {STORE} {X}",
                        {"CUSTOMER": "أحمد", "NUMBER": "INV-000001", "AMOUNT": "115.00", "CURRENCY": "ريال", "STORE": "المحل"})
        self.assertEqual(text, "عزيزي أحمد، فاتورتك INV-000001 بمبلغ 115.00 ريال من المحل {X}")
        self.assertEqual(R.render("{BALANCE} {DATE}", {}), "")
        self.assertEqual((R.amount(1234.5), R.amount(0.005), R.amount(2)), ("1234.50", "0.01", "2.00"))

    def test_queue_checks_in_their_order(self):
        ok = dict(can=True, kind="INVOICE", channel="SMS", doc_id=4, doc_found=True, phone_number="966501234567")
        self.assertEqual(R.queue_problem(**ok), "")
        for change, msg in [(dict(can=False), R.MSG_PERMISSION), (dict(kind="X"), R.MSG_KIND), (dict(channel="MAIL"), R.MSG_CHANNEL),
                            (dict(doc_id=0), R.MSG_DOC), (dict(doc_found=False), R.MSG_DOC_NOT_FOUND),
                            (dict(kind="ORDER_READY", order_status="DRAFT"), R.MSG_NOT_READY),
                            (dict(kind="ORDER_READY", order_status="DELIVERED"), R.MSG_NOT_READY),
                            (dict(phone_number=""), R.MSG_PHONE), (dict(pending=True), R.MSG_PENDING)]:
            self.assertEqual(R.queue_problem(**dict(ok, **change)), msg, change)
        self.assertEqual(R.queue_problem(**dict(ok, kind="ORDER_READY", order_status="PARTIAL")), "")
        cust = dict(can=True, kind="REMINDER", channel="WHATSAPP", customer_id=3, customer_found=True, balance=10,
                    phone_number="966501234567")
        self.assertEqual(R.queue_problem(**cust), "")
        for change, msg in [(dict(customer_id=0), R.MSG_CUSTOMER), (dict(customer_found=False), R.MSG_CUSTOMER_NOT_FOUND),
                            (dict(balance=0), R.MSG_NO_BALANCE), (dict(kind="CUSTOM"), R.MSG_TEXT),
                            (dict(kind="CUSTOM", text="x" * 501), R.MSG_TEXT_LONG)]:
            self.assertEqual(R.queue_problem(**dict(cust, **change)), msg, change)
        self.assertEqual(R.queue_problem(**dict(cust, kind="CUSTOM", text="مرحبا", pending=True)), "")   # a free text repeats

    def test_send_cancel_settings_template(self):
        self.assertEqual(R.send_problem(False, True, "PENDING", "SMS", "https://x", "LINK", ""), R.MSG_PERMISSION)
        self.assertEqual(R.send_problem(True, False, "", "SMS", "", "LINK", ""), R.MSG_NOT_FOUND)
        self.assertEqual(R.send_problem(True, True, "SENT", "SMS", "https://x", "LINK", ""), R.MSG_DONE)
        self.assertEqual(R.send_problem(True, True, "FAILED", "SMS", " ", "LINK", ""), R.MSG_NO_SMS)
        self.assertEqual(R.send_problem(True, True, "PENDING", "WHATSAPP", "", "API", ""), R.MSG_NO_WA)
        self.assertEqual(R.send_problem(True, True, "PENDING", "WHATSAPP", "", "LINK", ""), "")
        self.assertEqual(R.cancel_problem(True, True, "SENT"), R.MSG_CANCEL_SENT)
        self.assertEqual(R.cancel_problem(True, True, "FAILED"), "")
        self.assertEqual(R.settings_problem(False, "LINK", "", ""), R.MSG_SETTINGS)
        self.assertEqual(R.settings_problem(True, "SMS", "", ""), R.MSG_WA_MODE)
        self.assertEqual(R.settings_problem(True, "API", "http://gw", ""), R.MSG_HTTPS)
        self.assertEqual(R.settings_problem(True, "API", "HTTPS://gw", ""), "")
        self.assertEqual(R.template_problem(True, "CUSTOM", "x"), R.MSG_KIND)
        self.assertEqual(R.template_problem(True, "INVOICE", " "), R.MSG_TEXT)
        self.assertEqual(R.template_problem(True, "INVOICE", "x" * 256), R.MSG_TEMPLATE_LONG)

    def test_gateway_request(self):
        m, url, headers, body = R.gateway_request("https://gw/send?to={PHONE}&msg={TEXT}", "", "abc", "", "966500", "سلام 1")
        self.assertEqual((m, body), ("GET", ""))
        self.assertEqual(url, "https://gw/send?to=966500&msg=%D8%B3%D9%84%D8%A7%D9%85%201")
        self.assertEqual(headers, ["Authorization: Bearer abc"])
        m, url, headers, body = R.gateway_request("https://gw", '{"to":"{PHONE}","text":"{TEXT}","from":"{SENDER}"}',
                                                  "Basic eHk=", "Shop", "966500", 'a"b\nc')
        self.assertEqual(m, "POST")
        self.assertEqual(body, '{"to":"966500","text":"a\\"b\\nc","from":"Shop"}')
        self.assertEqual(headers, ["Authorization: Basic eHk=", "Content-Type: application/json; charset=utf-8"])
        m, url, headers, body = R.gateway_request("https://gw", "to={PHONE}&text={TEXT}", "", "", "966500", "a b")
        self.assertEqual((body, headers), ("to=966500&text=a%20b", ["Content-Type: application/x-www-form-urlencoded"]))
        self.assertTrue(R.sent_ok(201))
        self.assertFalse(R.sent_ok(302))
        self.assertEqual(R.failure_text(400, " bad "), "HTTP 400: bad")
        self.assertEqual(R.failure_text(0, "", "x" * 300), "x" * 255)
        self.assertEqual(R.whatsapp_link("966500", "a b"), "https://wa.me/966500?text=a%20b")


class QueryTests(unittest.TestCase):

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        s = Store(self.c, now=day(0, 9))
        self.cust = s.insert("Customers", CustomerName="عميل الرسائل", Mobile="0501234567")
        s.insert("Messages", MessageKind="INVOICE", Channel="SMS", CustomerID=self.cust, DocID=7, DocNumber="INV-000007",
                 Phone="966501234567", MessageText="نص", Status="SENT", Attempts=1, CreatedBy=1, CreatedAt=day(2, 10))
        s.insert("Messages", MessageKind="REMINDER", Channel="WHATSAPP", CustomerID=self.cust, Phone="966501234567",
                 MessageText="تذكير", Status="PENDING", Attempts=0, CreatedBy=1, CreatedAt=day(1, 11))

    def test_the_list(self):
        rows = self.c.execute("SELECT KindName, ChannelName, CustomerName, DocNumber, StatusName FROM MessageListQuery "
                              "ORDER BY MessageID").fetchall()
        self.assertEqual(rows, [("فاتورة بيع", "رسالة نصية", "عميل الرسائل", "INV-000007", "أُرسلت"),
                                ("تذكير بالسداد", "واتساب", "عميل الرسائل", None, "بانتظار الإرسال")])

    def test_the_report(self):
        self.db.params.update({"PeriodStart": day(1), "PeriodEnd": day(0)})
        rows = self.c.execute("SELECT KindName, StatusName FROM MessageReportQuery").fetchall()
        self.assertEqual(rows, [("تذكير بالسداد", "بانتظار الإرسال")])

    def test_the_templates_are_seeded(self):
        kinds = [r[0] for r in self.c.execute("SELECT MessageKind FROM MessageTemplates ORDER BY MessageKind")]
        self.assertEqual(kinds, sorted(R.TEMPLATE_KINDS))


class SchemaAndScreenTests(unittest.TestCase):

    def test_tables_settings_permission_screen_report(self):
        msg = table("Messages")
        names = [f.name for f in msg.fields]
        for f in ("MessageKind", "Channel", "CustomerID", "DocID", "Phone", "MessageText", "Status", "Attempts", "LastError"):
            self.assertIn(f, names)
        settings = [f.name for f in table("Settings").fields]
        for f in ("MsgSmsUrl", "MsgSmsBody", "MsgSmsToken", "MsgSmsSender", "MsgWaMode", "MsgWaUrl", "MsgWaBody", "MsgWaToken"):
            self.assertIn(f, settings)
        self.assertIn("frmMessages", [s[0] for s in SCREEN_LIST])
        self.assertEqual(F.SCREEN_PERMISSIONS["frmMessages"], "MESSAGES")
        self.assertEqual(F.SCREEN_PERMISSIONS["frmMessageSettings"], "MESSAGES")
        self.assertIn("MESSAGES", [r.key for r in F.REPORTS])

    def test_reached_from_the_documents(self):
        self.assertIn('OpenMessages "INVOICE"', read("tools", "forms_sales.py"))
        self.assertIn('OpenMessages "ORDER_READY"', read("tools", "forms_orders.py"))
        self.assertIn('"frmMessages"', read("tools", "forms_accounting.py"))

    def test_the_keys_are_secret(self):
        self.assertIn('"MsgSmsToken"', proc(read("src", "vba", "modAudit.bas"), "IsSecretField"))
        self.assertIn('"MsgWaToken"', read("web", "src", "RetailStore.Data", "Services", "Audit.cs"))
        self.assertNotIn("MsgSmsToken", PAGE.split("@code")[0].replace("HasSmsToken", ""))


class CodeTests(unittest.TestCase):

    def test_same_kinds_and_channels(self):
        self.assertIn('MSG_KINDS As String = ";' + ";".join(R.KIND_CODES) + ';"', VBA)
        self.assertIn('MSG_CHANNELS As String = ";' + ";".join(R.CHANNEL_CODES) + ';"', VBA)
        self.assertIn('MSG_READY_STATUSES As String = ";' + ";".join(R.READY_STATUSES) + ';"', VBA)
        for code, caption in R.KINDS + R.CHANNELS + R.STATUSES:
            self.assertIn(f'("{code}", "{caption}")', SERVICE)

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in set(R.QUEUE_MESSAGES + R.SEND_MESSAGES + R.CANCEL_MESSAGES + R.SETTINGS_MESSAGES + R.TEMPLATE_MESSAGES):
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)

    def test_same_order_of_the_checks(self):
        for vba, cs, messages in (("MessageQueueProblem", "Task<string> QueueProblemAsync", R.QUEUE_MESSAGES),
                                  ("MessageSendProblem", "Task<string> SendProblemAsync", R.SEND_MESSAGES),
                                  ("MessageCancelProblem", "Task<string> CancelProblemAsync", R.CANCEL_MESSAGES),
                                  ("MessageSettingsProblem", "Task<string> SettingsProblemAsync", R.SETTINGS_MESSAGES),
                                  ("MessageTemplateProblem", "Task<string> TemplateProblemAsync", R.TEMPLATE_MESSAGES)):
            for body, name in ((proc(VBA, vba), vba), (cs_method(SERVICE, cs), cs)):
                text = (body.replace("NoPermission", R.MSG_PERMISSION).replace("NotFound", R.MSG_NOT_FOUND)
                        .replace("NoSettings", R.MSG_SETTINGS))
                at = [text.index(m) for m in messages]
                self.assertEqual(at, sorted(at), name)

    def test_the_customer_name_goes_through_tr(self):
        self.assertIn('Tr("SELECT c.CustomerName FROM [@Customers] AS c', proc(VBA, "MessageTextFor"))

    def test_the_audit(self):
        self.assertIn('AuditEdited "MESSAGE_SETTINGS"', proc(VBA, "SaveMessageSettings"))
        self.assertIn('"MESSAGE_SETTINGS"', SERVICE)

    def test_the_in_access_test(self):
        self.assertIn('"TestMessages"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestMessages"))


class WebTests(unittest.TestCase):

    def test_page_and_api(self):
        self.assertIn('@page "/messages"', PAGE)
        for op in ("Messages", "MessageRecords", "QueueMessage", "QueueReminders", "SendMessage", "SendPendingMessages",
                   "CancelMessage", "MessageSettings", "ChangeMessageSettings", "ChangeMessageTemplate"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count('.Needs("MESSAGES", Form'), 8)
        self.assertEqual(API.count('.Needs("SETTINGS")'), 2)
        self.assertIn('"messages", "frmMessages"', read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs"))


class Static_modMessages(VbaModuleChecks, unittest.TestCase):
    module_name = "modMessages"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
