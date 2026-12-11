"""Instalment sales (frmInstallments, docs/115): the instalment plans of credit sales invoices, their schedule,
the collection of an instalment and the late ones. The logic is in modInstallments. Layout as forms.py."""

from typing import List

from forms import Control, FormModel, Sym, button, cm, labelled, title_band
from forms_cash import table_combo

SHOW_CHOICES = "OPEN;الجارية والمتأخرة;LATE;المتأخرة فقط;DONE;المكتملة;ALL;الكل"
CUSTOMER_ROWS = ("SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c WHERE c.CustomerID In "
                 "(SELECT CustomerID FROM InstallmentPlans) ORDER BY c.CustomerName")
METHOD_ROWS = ("SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 "
               "ORDER BY p.SortOrder")


def layout_installments() -> FormModel:
    width, height = cm(27.0), cm(18.6)
    m = FormModel("frmInstallments", "البيع بالتقسيط", width, height, popup=True, allow_add=False)
    title_band(m, "البيع بالتقسيط", "جدول أقساط لكل فاتورة آجلة، وتحصيل القسط بسند قبض مربوط بالفاتورة، "
               "والأقساط المتأخرة", "customers")
    y = cm(2.3)
    c = table_combo(m, "cboCustomer", cm(0.4), y, cm(6.0), rows=CUSTOMER_ROWS)
    labelled(m, "cboCustomer", "العميل (فارغ = الكل)", c)
    c = m.add(Control("combo", "cboShow", cm(6.6), y, cm(4.2), cm(0.8),
                      {"RowSourceType": "Value List", "RowSource": SHOW_CHOICES, "ColumnCount": 2,
                       "ColumnWidths": "0;4", "LimitToList": True}, events=["AfterUpdate"]))
    labelled(m, "cboShow", "عرض الجداول", c)
    button(m, "btnShow", "عرض", cm(11.0), y, "primary", w=cm(2.4), h=cm(0.8), call="InstallmentsRefresh Me")
    m.add(Control("label", "lblTotals", cm(0.4), cm(3.3), width - cm(0.8), cm(0.6),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    m.add(Control("list", "lstPlans", cm(0.4), cm(4.0), width - cm(0.8), cm(5.2),
                  {"ColumnCount": 11, "ColumnWidths": "0;2.4;5;2.2;2.4;1.4;2.4;2.4;2.4;2.2;2", "ColumnHeads": True},
                  events=["AfterUpdate"]))
    m.add(Control("label", "lblLinesCap", cm(0.4), cm(9.35), width - cm(0.8), cm(0.55),
                  {"Caption": "أقساط الجدول المختار", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_TEXT")}))
    m.add(Control("list", "lstLines", cm(0.4), cm(9.95), width - cm(0.8), cm(3.9),
                  {"ColumnCount": 8, "ColumnWidths": "0;1.6;2.6;2.6;2.6;2.6;2;3", "ColumnHeads": True}))
    # a new plan for an invoice
    y = cm(14.6)
    c = m.add(Control("text", "txtInvoiceNo", cm(0.4), y, cm(3.4), cm(0.8)))
    labelled(m, "txtInvoiceNo", "رقم الفاتورة الآجلة", c)
    c = m.add(Control("text", "txtCount", cm(4.0), y, cm(2.0), cm(0.8), {"Format": "0"}))
    labelled(m, "txtCount", "عدد الأقساط", c)
    c = m.add(Control("text", "txtFirstDue", cm(6.2), y, cm(2.8), cm(0.8), {"Format": "yyyy/mm/dd"}))
    labelled(m, "txtFirstDue", "تاريخ أول قسط", c)
    c = m.add(Control("text", "txtInterval", cm(9.2), y, cm(2.2), cm(0.8), {"Format": "0"}))
    labelled(m, "txtInterval", "كل (شهور)", c)
    button(m, "btnCreate", "إنشاء جدول الأقساط", cm(11.6), y, "primary", w=cm(3.8), h=cm(0.8),
           call="InstallmentsCreate Me")
    # the collection of the plan picked
    c = m.add(Control("text", "txtPayAmount", cm(15.8), y, cm(2.8), cm(0.8), {"Format": "#,##0.00"}))
    labelled(m, "txtPayAmount", "مبلغ التحصيل", c)
    c = table_combo(m, "cboMethod", cm(18.8), y, cm(3.4), events=(), rows=METHOD_ROWS)
    labelled(m, "cboMethod", "طريقة الدفع", c)
    button(m, "btnCollect", "تحصيل قسط", cm(22.4), y, "primary", w=cm(4.2), h=cm(0.8), call="InstallmentsCollect Me")
    x, y = cm(0.4), cm(16.0)
    for name, caption, style, w, call in [
            ("btnPrint", "تقرير الأقساط", "secondary", 3.0, "InstallmentsReport Me, False"),
            ("btnLate", "الأقساط المتأخرة", "secondary", 3.2, "InstallmentsReport Me, True"),
            ("btnStatement", "كشف حساب العميل", "secondary", 3.4, "InstallmentsStatement Me"),
            ("btnAllocation", "ربط السداد بالفواتير", "secondary", 3.8, "InstallmentsAllocation Me"),
            ("btnDelete", "حذف الجدول", "danger", 2.8, "InstallmentsDelete Me")]:
        button(m, name, caption, x, y, style, w=cm(w), h=cm(0.9), call=call)
        x += cm(w) + cm(0.2)
    m.add(Control("label", "lblHint", cm(0.4), cm(17.15), width - cm(3.6), cm(0.55),
                  {"Caption": "المسدَّد من الجدول = ما رُبط بالفاتورة من سندات القبض ومرتجعاتها، ويسدد الأقساط بترتيبها",
                   "FontSize": 9, "ForeColor": Sym("CLR_MUTED")}))
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), y, "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    InstallmentsLoad Me", "End Sub",
               "Private Sub cboCustomer_AfterUpdate()", "    InstallmentsRefresh Me", "End Sub",
               "Private Sub cboShow_AfterUpdate()", "    InstallmentsRefresh Me", "End Sub",
               "Private Sub lstPlans_AfterUpdate()", "    InstallmentsPlanPicked Me", "End Sub"] + m.code)
    return m


def installment_forms() -> List[FormModel]:
    return [layout_installments()]
