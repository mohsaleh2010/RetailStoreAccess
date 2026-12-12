"""Landed costs (frmLandedCosts, docs/122): the documents of the service suppliers (freight, customs, clearance) on a purchase
invoice, their charges, the share of each line of the invoice (by value or by quantity) and its effect on the average cost,
posting, unposting and deleting a draft, and the reports. The logic is in modLandedCost. Layout as forms.py."""

from typing import List

from forms import Control, FormModel, Sym, button, cm, currency_pair, labelled, title_band
from forms_cash import table_combo

PURCHASE_ROWS = ("SELECT h.PurchaseInvoiceID, h.InvoiceNumber FROM PurchaseInvoices AS h ORDER BY h.PurchaseInvoiceID DESC")
METHODS = "VALUE;بالقيمة;QTY;بالكمية"
CHARGE_TYPES = "FREIGHT;شحن;CUSTOMS;جمارك;CLEARANCE;تخليص;INSURANCE;تأمين;OTHER;أخرى"


def layout_landed_costs() -> FormModel:
    width, height = cm(27.0), cm(19.4)
    m = FormModel("frmLandedCosts", "تكاليف الاستيراد", width, height, popup=True, allow_add=False)
    title_band(m, "تكاليف الاستيراد", "توزيع الشحن والجمارك والتخليص على أصناف فاتورة الشراء وتحميلها على التكلفة",
               "inventory")
    # the document
    y = cm(2.3)
    c = table_combo(m, "cboPurchase", cm(0.4), y, cm(3.6), events=(), rows=PURCHASE_ROWS)
    labelled(m, "cboPurchase", "فاتورة الشراء *", c)
    c = table_combo(m, "cboSupplier", cm(4.2), y, cm(5.0), events=())
    labelled(m, "cboSupplier", "مورد الخدمة *", c)
    c = m.add(Control("text", "txtSupplierInv", cm(9.4), y, cm(2.8), cm(0.8)))
    labelled(m, "txtSupplierInv", "رقم فاتورته", c)
    c = m.add(Control("combo", "cboMethod", cm(12.4), y, cm(2.4), cm(0.8),
                      {"RowSourceType": "Value List", "RowSource": METHODS, "ColumnCount": 2, "ColumnWidths": "0;3",
                       "LimitToList": True, "DefaultValue": '"VALUE"'}))
    labelled(m, "cboMethod", "التوزيع", c)
    currency_pair(m, cm(15.0), y, cbo_w=cm(2.4), rate_w=cm(2.0))
    c = m.add(Control("text", "txtTax", cm(19.8), y, cm(2.4), cm(0.8), {"Format": "#,##0.00"}))
    labelled(m, "txtTax", "الضريبة (بعملة المستند)", c)
    c = m.add(Control("text", "txtNotes", cm(22.4), y, cm(4.2), cm(0.8)))
    labelled(m, "txtNotes", "ملاحظات", c)
    y = cm(3.4)
    button(m, "btnNew", "مستند جديد", cm(0.4), y, "secondary", w=cm(2.8), h=cm(0.8), call="LandedNew Me")
    button(m, "btnSave", "حفظ المسودة", cm(3.4), y, "primary", w=cm(2.8), h=cm(0.8), call="LandedSave Me")
    m.add(Control("label", "lblDocInfo", cm(6.4), y, width - cm(6.8), cm(0.8),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    # the documents
    m.add(Control("list", "lstDocs", cm(0.4), cm(4.5), width - cm(0.8), cm(3.6),
                  {"ColumnCount": 8, "ColumnWidths": "0;2.6;2.4;2.6;5;2;2.6;2.8", "ColumnHeads": True},
                  events=["AfterUpdate"]))
    # a charge
    y = cm(8.9)
    c = m.add(Control("combo", "cboChargeType", cm(0.4), y, cm(2.8), cm(0.8),
                      {"RowSourceType": "Value List", "RowSource": CHARGE_TYPES, "ColumnCount": 2, "ColumnWidths": "0;3",
                       "LimitToList": True, "DefaultValue": '"FREIGHT"'}))
    labelled(m, "cboChargeType", "نوع التكلفة", c)
    c = m.add(Control("text", "txtChargeDesc", cm(3.4), y, cm(5.6), cm(0.8)))
    labelled(m, "txtChargeDesc", "البيان", c)
    c = m.add(Control("text", "txtChargeAmount", cm(9.2), y, cm(2.6), cm(0.8), {"Format": "#,##0.00"}))
    labelled(m, "txtChargeAmount", "المبلغ (بعملة المستند)", c)
    button(m, "btnAddCharge", "إضافة", cm(12.0), y, "secondary", w=cm(2.0), h=cm(0.8), call="LandedAddCharge Me")
    button(m, "btnRemoveCharge", "حذف البند", cm(14.2), y, "danger", w=cm(2.4), h=cm(0.8), call="LandedRemoveCharge Me")
    # the charges and the share of each line
    m.add(Control("label", "lblChargesCap", cm(0.4), cm(9.9), cm(9.0), cm(0.55),
                  {"Caption": "بنود التكاليف", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_TEXT")}))
    m.add(Control("list", "lstCharges", cm(0.4), cm(10.5), cm(9.0), cm(7.2),
                  {"ColumnCount": 4, "ColumnWidths": "0;2;4;2.6", "ColumnHeads": True}))
    m.add(Control("label", "lblLinesCap", cm(9.6), cm(9.9), width - cm(10.0), cm(0.55),
                  {"Caption": "نصيب أصناف فاتورة الشراء", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_TEXT")}))
    m.add(Control("list", "lstLines", cm(9.6), cm(10.5), width - cm(10.0), cm(7.2),
                  {"ColumnCount": 8, "ColumnWidths": "0;4.2;1.6;2;1.8;1.8;2;2", "ColumnHeads": True}))
    x, y = cm(0.4), cm(18.2)
    for name, caption, w, style, call in [
            ("btnPost", "ترحيل", 2.4, "primary", "LandedPost Me"),
            ("btnUnpost", "إلغاء الترحيل", 2.8, "secondary", "LandedUnpost Me"),
            ("btnDelete", "حذف المسودة", 2.6, "danger", "LandedDelete Me"),
            ("btnDocsReport", "تقرير التكاليف", 3.0, "secondary", 'OpenScreen "frmReportCenter", 0, "LANDED_COSTS"'),
            ("btnItemsReport", "أثرها على الأصناف", 3.4, "secondary", 'OpenScreen "frmReportCenter", 0, "LANDED_COST_ITEMS"')]:
        button(m, name, caption, x, y, style, w=cm(w), h=cm(0.9), call=call)
        x += cm(w) + cm(0.2)
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), y, "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    LandedLoad Me", "End Sub",
               "Private Sub lstDocs_AfterUpdate()", "    LandedShow Me", "End Sub"] + m.code)
    return m


def landed_forms() -> List[FormModel]:
    return [layout_landed_costs()]
