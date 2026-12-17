"""Attachments (docs/126, module 17 of docs/69): frmAttachments - the files attached to one record of a kind (a purchase or sale
invoice, a purchase order, an expense, a cash voucher, a cheque, a manual entry, a fixed asset, an employee contract, an
employee, a customer, a supplier): attach a file with its description, open it, save a copy, delete it; and the largest file
allowed (Settings.AttachMaxKB, changed with SETTINGS). Opened from the accounting hub, or from a document with the OpenArgs
"KIND|ID" (the purchase view, the cheques, the human resources screen). The logic is in modAttachments. Layout as forms.py."""

from typing import List

from attachment_reference import KINDS
from forms import Control, FormModel, Sym, button, cm, labelled, title_band
from forms_cash import table_combo

KIND_ROWS = ";".join(f"{code};{caption}" for code, caption, *_ in KINDS)


def _text(m: FormModel, name, caption, x, y, w, fmt=None):
    c = m.add(Control("text", name, x, y, w, cm(0.8), {"Format": fmt} if fmt else {}))
    labelled(m, name, caption, c)
    return c


def layout_attachments() -> FormModel:
    width, height = cm(27.0), cm(17.6)
    m = FormModel("frmAttachments", "المرفقات", width, height, popup=True, allow_add=False)
    title_band(m, "المرفقات", "صورة فاتورة المورد والعقد والشيك وغيرها، محفوظة مع المستند داخل قاعدة البيانات", "category")
    y = cm(2.3)
    c = m.add(Control("combo", "cboKind", cm(0.4), y, cm(4.2), cm(0.8),
                      {"RowSourceType": "Value List", "RowSource": KIND_ROWS, "ColumnCount": 2, "ColumnWidths": "0;4",
                       "LimitToList": True}, events=["AfterUpdate"]))
    labelled(m, "cboKind", "نوع المستند *", c)
    c = table_combo(m, "cboRecord", cm(4.8), y, cm(7.4))
    labelled(m, "cboRecord", "المستند أو السجل *", c)
    m.add(Control("label", "lblInfo", cm(12.4), y, cm(10.2), cm(0.8),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    button(m, "btnReport", "تقرير المرفقات", cm(22.8), y, "secondary", w=cm(3.8), h=cm(0.8),
           call='OpenScreen "frmReportCenter", 0, "ATTACHMENTS"')
    m.add(Control("list", "lstFiles", cm(0.4), cm(3.4), width - cm(0.8), cm(8.6),
                  {"ColumnCount": 7, "ColumnWidths": "0;7.6;1.6;2.2;7;3.4;3.6", "ColumnHeads": True},
                  events=["DblClick"]))
    y = cm(12.6)
    _text(m, "txtDescription", "وصف الملف الجديد", cm(0.4), y, cm(8.8))
    x = cm(9.4)
    for name, caption, style, w, call in [("btnAdd", "إرفاق ملف", "primary", 3.2, "AttachmentAdd Me"),
                                          ("btnOpen", "فتح", "secondary", 2.4, "AttachmentOpen Me"),
                                          ("btnSaveAs", "حفظ نسخة", "secondary", 2.8, "AttachmentSaveAs Me"),
                                          ("btnDelete", "حذف", "danger", 2.2, "AttachmentDelete Me")]:
        button(m, name, caption, x, y, style, w=cm(w), h=cm(0.8), call=call)
        x += cm(w) + cm(0.2)
    y = cm(14.6)
    _text(m, "txtMaxKB", "الحد الأقصى للملف (كيلوبايت)", cm(0.4), y, cm(3.2), "#,##0")
    button(m, "btnSaveLimit", "حفظ الحد", cm(3.8), y, "secondary", w=cm(2.6), h=cm(0.8), call="AttachmentSaveLimit Me")
    m.add(Control("label", "lblTotal", cm(6.6), y, cm(12.0), cm(0.8),
                  {"Caption": " ", "FontSize": 10, "ForeColor": Sym("CLR_MUTED")}))
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), cm(16.3), "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    AttachmentsLoad Me", "End Sub",
               "Private Sub cboKind_AfterUpdate()", "    AttachmentsKindChanged Me", "End Sub",
               "Private Sub cboRecord_AfterUpdate()", "    AttachmentsRefresh Me", "End Sub",
               "Private Sub lstFiles_DblClick(Cancel As Integer)", "    AttachmentOpen Me", "End Sub"] + m.code)
    return m


def attachment_forms() -> List[FormModel]:
    return [layout_attachments()]
