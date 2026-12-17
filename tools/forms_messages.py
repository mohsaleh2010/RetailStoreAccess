"""Messages (docs/127, module 16 of docs/69): frmMessages - add a message to a customer (his sales invoice, a reminder of his
balance, his order ready, or a free text) by SMS or WhatsApp with a preview of its text, the list of the messages by status,
send the chosen one (WhatsApp by link opens the chat), send all those waiting through the gateways, cancel, and a reminder to
every customer who owes; frmMessageSettings - the SMS and WhatsApp gateways and the three templates, saved with SETTINGS.
Opened from the accounting hub, or from a document with the OpenArgs "KIND|ID" (the sales invoice view, the customer orders).
The logic is in modMessages. Layout as forms.py."""

from typing import List

from forms import Control, FormModel, Sym, button, cm, labelled, title_band
from forms_cash import table_combo
from message_reference import CHANNELS, KINDS, STATUSES

KIND_ROWS = ";".join(f"{code};{caption}" for code, caption in KINDS)
CHANNEL_ROWS = ";".join(f"{code};{caption}" for code, caption in CHANNELS)
STATUS_ROWS = ";".join(f"{code};{caption}" for code, caption in STATUSES)
WA_MODE_ROWS = "LINK;رابط المحادثة (wa.me);API;بوابة"


def _value_combo(m: FormModel, name, caption, rows, x, y, w, events=("AfterUpdate",)):
    c = m.add(Control("combo", name, x, y, w, cm(0.8),
                      {"RowSourceType": "Value List", "RowSource": rows, "ColumnCount": 2, "ColumnWidths": f"0;{w / cm(1) - 0.2:.1f}",
                       "LimitToList": True}, events=list(events)))
    labelled(m, name, caption, c)
    return c


def _text(m: FormModel, name, caption, x, y, w, props=None, events=()):
    c = m.add(Control("text", name, x, y, w, cm(0.8), dict(props or {}), events=list(events)))
    labelled(m, name, caption, c)
    return c


def layout_messages() -> FormModel:
    width, height = cm(27.0), cm(18.0)
    m = FormModel("frmMessages", "الرسائل", width, height, popup=True, allow_add=False)
    title_band(m, "الرسائل SMS وواتساب", "الفاتورة للعميل، والتذكير بالسداد، وجاهزية الطلبية، ورسالة حرة", "customers")
    y = cm(2.3)
    _value_combo(m, "cboKind", "نوع الرسالة *", KIND_ROWS, cm(0.4), y, cm(3.8))
    _value_combo(m, "cboChannel", "القناة *", CHANNEL_ROWS, cm(4.4), y, cm(3.0))
    c = table_combo(m, "cboRecord", cm(7.6), y, cm(8.4))
    c.props["ColumnCount"] = 3
    c.props["ColumnWidths"] = "0;3.4;5"
    labelled(m, "cboRecord", "المستند أو العميل *", c)
    button(m, "btnQueue", "إضافة للإرسال", cm(16.2), y, "primary", w=cm(3.4), h=cm(0.8), call="MessageQueueClick Me")
    button(m, "btnReport", "تقرير الرسائل", cm(19.8), y, "secondary", w=cm(3.2), h=cm(0.8),
           call='OpenScreen "frmReportCenter", 0, "MESSAGES"')
    button(m, "btnSettings", "إعدادات الرسائل", cm(23.2), y, "secondary", w=cm(3.4), h=cm(0.8),
           call='OpenScreen "frmMessageSettings", 0')
    y = cm(3.7)
    _text(m, "txtText", "نص الرسالة الحرة", cm(0.4), y, width - cm(0.8), events=["AfterUpdate"])
    m.add(Control("label", "lblPreview", cm(0.4), cm(4.6), width - cm(0.8), cm(0.9),
                  {"Caption": " ", "FontSize": 10, "ForeColor": Sym("CLR_TEXT")}))
    y = cm(6.3)
    _value_combo(m, "cboStatus", "الحالة", STATUS_ROWS, cm(0.4), y, cm(3.8))
    m.add(Control("label", "lblTotal", cm(4.4), y, cm(12.0), cm(0.8),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    m.add(Control("list", "lstMessages", cm(0.4), cm(7.3), width - cm(0.8), cm(7.2),
                  {"ColumnCount": 9, "ColumnWidths": "0;2.8;2.4;1.8;3.6;2.8;2.4;2.4;7.6", "ColumnHeads": True},
                  events=["DblClick"]))
    y = cm(15.5)
    x = cm(0.4)
    for name, caption, style, w, call in [("btnSend", "إرسال المختارة", "primary", 3.4, "MessageSendClick Me"),
                                          ("btnSendAll", "إرسال كل المعلّقة", "secondary", 3.6, "MessageSendAllClick Me"),
                                          ("btnCancel", "إلغاء الرسالة", "danger", 3.0, "MessageCancelClick Me")]:
        button(m, name, caption, x, y, style, w=cm(w), h=cm(0.8), call=call)
        x += cm(w) + cm(0.2)
    _text(m, "txtMinBalance", "أقل رصيد", cm(11.0), y, cm(2.6), {"Format": "#,##0.00"})
    button(m, "btnRemindAll", "تذكير كل المدينين", cm(13.8), y, "secondary", w=cm(3.8), h=cm(0.8), call="MessageRemindAllClick Me")
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), cm(16.8), "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    MessagesLoad Me", "End Sub",
               "Private Sub cboKind_AfterUpdate()", "    MessagesKindChanged Me", "End Sub",
               "Private Sub cboChannel_AfterUpdate()", "    MessagePreview Me", "End Sub",
               "Private Sub cboRecord_AfterUpdate()", "    MessagePreview Me", "End Sub",
               "Private Sub txtText_AfterUpdate()", "    MessagePreview Me", "End Sub",
               "Private Sub cboStatus_AfterUpdate()", "    MessagesRefresh Me", "End Sub",
               "Private Sub lstMessages_DblClick(Cancel As Integer)", "    MessageSendClick Me", "End Sub"] + m.code)
    return m


def layout_message_settings() -> FormModel:
    width, height = cm(24.0), cm(16.6)
    m = FormModel("frmMessageSettings", "إعدادات الرسائل", width, height, popup=True, allow_add=False)
    title_band(m, "إعدادات الرسائل",
               "الرموز: {PHONE} الجوال، {TEXT} النص، {SENDER} المرسل؛ المحتوى فارغ = GET، ويبدأ بـ { = JSON", "settings")
    y = cm(2.3)
    _text(m, "txtSmsUrl", "عنوان بوابة الرسائل النصية (https://)", cm(0.4), y, cm(15.0))
    _text(m, "txtSmsSender", "اسم المرسل", cm(15.6), y, cm(3.4))
    _text(m, "txtSmsToken", "مفتاح البوابة", cm(19.2), y, cm(4.4), {"InputMask": "Password"})
    y = cm(3.7)
    _text(m, "txtSmsBody", "محتوى طلب الرسائل النصية", cm(0.4), y, width - cm(0.8))
    y = cm(5.3)
    _value_combo(m, "cboWaMode", "طريقة واتساب", WA_MODE_ROWS, cm(0.4), y, cm(4.4), events=())
    _text(m, "txtWaUrl", "عنوان بوابة واتساب (https://)", cm(5.0), y, cm(14.0))
    _text(m, "txtWaToken", "مفتاح البوابة", cm(19.2), y, cm(4.4), {"InputMask": "Password"})
    y = cm(6.7)
    _text(m, "txtWaBody", "محتوى طلب واتساب", cm(0.4), y, width - cm(0.8))
    m.add(Control("label", "lblTemplates", cm(0.4), cm(8.0), width - cm(0.8), cm(0.6),
                  {"Caption": "القوالب: {CUSTOMER} العميل، {STORE} المحل، {NUMBER} الرقم، {DATE} التاريخ، {AMOUNT} المبلغ، "
                              "{BALANCE} الرصيد، {CURRENCY} العملة",
                   "FontSize": 9, "ForeColor": Sym("CLR_MUTED")}))
    y = cm(9.2)
    for name, caption in [("txtTplInvoice", "قالب الفاتورة"), ("txtTplReminder", "قالب التذكير بالسداد"),
                          ("txtTplOrder", "قالب جاهزية الطلبية")]:
        _text(m, name, caption, cm(0.4), y, width - cm(0.8))
        y += cm(1.4)
    button(m, "btnSave", "حفظ", cm(0.4), cm(15.3), "primary", w=cm(2.8), h=cm(0.9), call="MessageSettingsSave Me")
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), cm(15.3), "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = ["Private Sub Form_Load()", "    MessageSettingsLoad Me", "End Sub"] + m.code
    return m


def message_forms() -> List[FormModel]:
    return [layout_messages(), layout_message_settings()]
