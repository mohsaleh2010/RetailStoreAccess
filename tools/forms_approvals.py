"""The approval workflow (docs/125, module 18 of docs/69): frmApprovals, opened by every user from the dashboard header -
the requests waiting for his decision (his role at their current level), his own requests, or all of them (APPROVALS), the
levels of the chosen request with their decisions, approve / reject with a comment, cancel; and the levels of each kind
(ApprovalRules), changed only with the permission APPROVALS. The logic is in modApprovals. Layout as forms.py."""

from typing import List

from forms import Control, FormModel, Sym, button, cm, labelled, title_band
from forms_cash import table_combo
from forms_security import check_with_label

VIEWS = "TODO;بانتظار قراري;MINE;طلباتي;ALL;كل الطلبات"
DOC_TYPES = "PURCHASE_ORDER;أمر شراء;DISCOUNT;خصم;EXPENSE;مصروف"


def _value_combo(m: FormModel, name, x, y, w, rows, events=()):
    return m.add(Control("combo", name, x, y, w, cm(0.8),
                         {"RowSourceType": "Value List", "RowSource": rows, "ColumnCount": 2, "ColumnWidths": "0;4",
                          "LimitToList": True}, events=list(events)))


def _text(m: FormModel, name, caption, x, y, w, fmt=None):
    c = m.add(Control("text", name, x, y, w, cm(0.8), {"Format": fmt} if fmt else {}))
    labelled(m, name, caption, c)
    return c


def layout_approvals() -> FormModel:
    width, height = cm(28.6), cm(19.4)
    m = FormModel("frmApprovals", "الاعتمادات", width, height, popup=True, allow_add=False)
    title_band(m, "الاعتمادات", "طلبات اعتماد أوامر الشراء والخصم والمصروفات بمستوياتها، ومستويات كل نوع", "settings")
    y = cm(2.3)
    c = _value_combo(m, "cboView", cm(0.4), y, cm(4.4), VIEWS, events=["AfterUpdate"])
    labelled(m, "cboView", "عرض", c)
    m.add(Control("label", "lblInfo", cm(5.0), y, cm(15.0), cm(0.8),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    button(m, "btnReport", "تقرير الطلبات", cm(24.6), y, "secondary", w=cm(3.6), h=cm(0.8),
           call='OpenScreen "frmReportCenter", 0, "APPROVAL_REQUESTS"')
    m.add(Control("list", "lstRequests", cm(0.4), cm(3.3), width - cm(0.8), cm(4.6),
                  {"ColumnCount": 10, "ColumnWidths": "0;2.4;2;2.4;2.4;4;3.2;2;3;6.4", "ColumnHeads": True},
                  events=["AfterUpdate"]))
    m.add(Control("list", "lstSteps", cm(0.4), cm(8.1), cm(17.6), cm(2.6),
                  {"ColumnCount": 6, "ColumnWidths": "1.4;3;2;3.6;3;4.4", "ColumnHeads": True}))
    _text(m, "txtComment", "التعليق (سبب الرفض لازم)", cm(18.2), cm(8.6), width - cm(18.6))
    for name, caption, x, style, call in [
            ("btnApprove", "اعتماد", 18.2, "primary", "ApprovalDecide Me, True"),
            ("btnReject", "رفض", 21.6, "danger", "ApprovalDecide Me, False"),
            ("btnCancel", "إلغاء الطلب", 25.0, "secondary", "ApprovalCancel Me")]:
        button(m, name, caption, cm(x), cm(9.8), style, w=cm(3.2), h=cm(0.9), call=call)
    # the levels of each kind (APPROVALS)
    m.add(Control("label", "lblRulesCap", cm(0.4), cm(11.0), cm(16.0), cm(0.55),
                  {"Caption": "مستويات الاعتماد (بصلاحية سير الاعتماد)", "FontSize": 10, "FontBold": True,
                   "ForeColor": Sym("CLR_TEXT")}))
    y = cm(12.15)
    c = _value_combo(m, "cboRuleType", cm(0.4), y, cm(3.2), DOC_TYPES)
    labelled(m, "cboRuleType", "النوع *", c)
    _text(m, "txtLevel", "المستوى *", cm(3.8), y, cm(1.8), "#,##0")
    _text(m, "txtMinAmount", "يلزم من مبلغ", cm(5.8), y, cm(2.8), "#,##0.00")
    c = table_combo(m, "cboRole", cm(8.8), y, cm(3.6), events=())
    labelled(m, "cboRole", "دور المعتمِد *", c)
    check_with_label(m, "chkActive", "نشط", cm(12.6), y, cm(1.8))
    _text(m, "txtRuleNotes", "ملاحظات", cm(14.6), y, cm(5.0))
    button(m, "btnRuleNew", "جديد", cm(19.8), y, "secondary", w=cm(2.4), h=cm(0.8), call="ApprovalRuleNew Me")
    button(m, "btnRuleSave", "حفظ المستوى", cm(22.4), y, "primary", w=cm(3.0), h=cm(0.8), call="ApprovalRuleSave Me")
    button(m, "btnRuleDelete", "حذف", cm(25.6), y, "danger", w=cm(2.6), h=cm(0.8), call="ApprovalRuleDelete Me")
    m.add(Control("list", "lstRules", cm(0.4), cm(13.2), width - cm(0.8), cm(4.6),
                  {"ColumnCount": 7, "ColumnWidths": "0;3;2;3;4;2;8", "ColumnHeads": True}, events=["AfterUpdate"]))
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), cm(18.2), "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    ApprovalsLoad Me", "End Sub",
               "Private Sub cboView_AfterUpdate()", "    ApprovalsRefresh Me", "End Sub",
               "Private Sub lstRequests_AfterUpdate()", "    ApprovalPick Me", "End Sub",
               "Private Sub lstRules_AfterUpdate()", "    ApprovalRulePick Me", "End Sub"] + m.code)
    return m


def approval_forms() -> List[FormModel]:
    return [layout_approvals()]
