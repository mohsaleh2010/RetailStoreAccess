"""Serial numbers, warranty and repairs (frmSerials, docs/119): the serials of a product received (one per line, with
the purchase invoice), linked to a sales invoice (sold, the warranty starts on the invoice date), put back in stock
after a return, the warranty of a serial looked up, and the repair requests of the serials. The logic is in modSerials.
Layout as forms.py."""

from typing import List

from forms import Control, FormModel, Sym, button, cm, labelled, title_band
from forms_cash import table_combo
from forms_purchases import check_with_label

PRODUCT_ROWS = ("SELECT p.ProductID, p.ProductName FROM Products AS p WHERE p.IsActive <> 0 AND p.TrackStock <> 0 "
                "ORDER BY p.HasSerial, p.ProductName")
PURCHASE_ROWS = "SELECT PurchaseInvoiceID, InvoiceNumber FROM PurchaseInvoices ORDER BY PurchaseInvoiceID DESC"
SALE_ROWS = "SELECT SalesInvoiceID, InvoiceNumber FROM SalesInvoices ORDER BY SalesInvoiceID DESC"


def layout_serials() -> FormModel:
    width, height = cm(27.0), cm(19.4)
    m = FormModel("frmSerials", "الأرقام التسلسلية والضمان", width, height, popup=True, allow_add=False)
    title_band(m, "الأرقام التسلسلية والضمان", "رقم لكل قطعة من الأصناف المتتبعة: استلامها وبيعها وضمانها "
               "وصيانتها", "inventory")
    # the product, the purchase invoice of a receipt and the sales invoice of a sale
    y = cm(2.3)
    c = table_combo(m, "cboProduct", cm(0.4), y, cm(6.2), rows=PRODUCT_ROWS)
    labelled(m, "cboProduct", "الصنف", c)
    c = table_combo(m, "cboPurchase", cm(6.8), y, cm(4.0), events=(), rows=PURCHASE_ROWS)
    labelled(m, "cboPurchase", "فاتورة الشراء (اختياري)", c)
    c = table_combo(m, "cboInvoice", cm(11.0), y, cm(4.0), events=(), rows=SALE_ROWS)
    labelled(m, "cboInvoice", "فاتورة البيع", c)
    check_with_label(m, "chkHasSerial", "يُتتبع بالرقم التسلسلي", cm(15.2), y, cm(4.4), events=[])
    c = m.add(Control("text", "txtWarrantyMonths", cm(19.8), y, cm(2.4), cm(0.8), {"Format": "0"}))
    labelled(m, "txtWarrantyMonths", "الضمان (شهور)", c)
    button(m, "btnSaveProduct", "حفظ للصنف", cm(22.4), y, "secondary", w=cm(2.6), h=cm(0.8),
           call="SerialsSaveProduct Me")
    y = cm(3.8)
    c = m.add(Control("text", "txtSerials", cm(0.4), y, cm(10.4), cm(1.9),
                      {"EnterKeyBehavior": True, "ScrollBars": 2}))
    labelled(m, "txtSerials", "الأرقام التسلسلية: رقم في كل سطر (أو بالماسح)", c)
    button(m, "btnReceive", "استلام الأرقام", cm(11.0), y, "primary", w=cm(3.4), h=cm(0.85),
           call="SerialsReceive Me")
    button(m, "btnSell", "ربط بفاتورة البيع", cm(11.0), y + cm(1.05), "primary", w=cm(3.4), h=cm(0.85),
           call="SerialsSell Me")
    m.add(Control("label", "lblProductInfo", cm(14.6), y, cm(12.0), cm(0.6),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    m.add(Control("label", "lblHint", cm(14.6), y + cm(0.7), cm(12.0), cm(1.2),
                  {"Caption": "الاستلام يضيف الأرقام للصنف في المخزون، والربط يجعلها مباعة لعميل الفاتورة "
                              "ويبدأ ضمانها من تاريخها بمدة ضمان الصنف. عدد الأرقام لا يزيد على قطع الصنف في الفاتورة.",
                   "FontSize": 9, "ForeColor": Sym("CLR_MUTED")}))
    # the serials of the product
    m.add(Control("list", "lstSerials", cm(0.4), cm(6.0), width - cm(0.8), cm(5.0),
                  {"ColumnCount": 8, "ColumnWidths": "0;4;2.2;2.6;4.4;2.2;2.2;2.6", "ColumnHeads": True},
                  events=["AfterUpdate"]))
    y = cm(11.7)
    c = m.add(Control("text", "txtFind", cm(0.4), y, cm(4.2), cm(0.8)))
    labelled(m, "txtFind", "البحث برقم تسلسلي (الضمان)", c)
    button(m, "btnFind", "بحث", cm(4.8), y, "secondary", w=cm(2.0), h=cm(0.8), call="SerialsFind Me")
    c = m.add(Control("text", "txtSerialNote", cm(7.0), y, cm(5.4), cm(0.8)))
    labelled(m, "txtSerialNote", "ملاحظة (سبب الإرجاع)", c)
    button(m, "btnReturnSerial", "إرجاع للمخزون", cm(12.6), y, "secondary", w=cm(3.2), h=cm(0.8),
           call="SerialsReturn Me")
    button(m, "btnDeleteSerial", "حذف الرقم", cm(16.0), y, "danger", w=cm(2.6), h=cm(0.8), call="SerialsDelete Me")
    # the repairs
    m.add(Control("label", "lblRepairsCap", cm(0.4), cm(12.8), width - cm(0.8), cm(0.55),
                  {"Caption": "طلبات الصيانة", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_TEXT")}))
    m.add(Control("list", "lstRepairs", cm(0.4), cm(13.4), width - cm(0.8), cm(2.9),
                  {"ColumnCount": 9, "ColumnWidths": "0;2.2;2.2;3.4;3.6;4.4;2.2;2.2;2", "ColumnHeads": True}))
    y = cm(17.0)
    c = m.add(Control("text", "txtProblem", cm(0.4), y, cm(5.4), cm(0.8)))
    labelled(m, "txtProblem", "العطل (للرقم المختار)", c)
    button(m, "btnOpenRepair", "طلب صيانة", cm(6.0), y, "primary", w=cm(2.8), h=cm(0.8), call="SerialsOpenRepair Me")
    c = m.add(Control("text", "txtResult", cm(9.0), y, cm(5.2), cm(0.8)))
    labelled(m, "txtResult", "نتيجة الإصلاح", c)
    c = m.add(Control("text", "txtCost", cm(14.4), y, cm(2.2), cm(0.8), {"Format": "#,##0.00"}))
    labelled(m, "txtCost", "التكلفة", c)
    button(m, "btnFinishRepair", "تم الإصلاح", cm(16.8), y, "secondary", w=cm(2.6), h=cm(0.8),
           call="SerialsFinishRepair Me")
    button(m, "btnDeliverRepair", "تسليم للعميل", cm(19.6), y, "secondary", w=cm(2.8), h=cm(0.8),
           call="SerialsDeliverRepair Me")
    button(m, "btnDeleteRepair", "حذف الطلب", cm(22.6), y, "danger", w=cm(2.6), h=cm(0.8),
           call="SerialsDeleteRepair Me")
    x, y = cm(0.4), cm(18.2)
    for name, caption, w, call in [
            ("btnSerialsReport", "تقرير الأرقام", 3.0, 'OpenScreen "frmReportCenter", 0, "SERIALS"'),
            ("btnMissingReport", "قطع بلا أرقام", 3.0, 'OpenScreen "frmReportCenter", 0, "SERIALS_MISSING"'),
            ("btnRepairsReport", "تقرير الصيانة", 3.0, 'OpenScreen "frmReportCenter", 0, "SERIAL_REPAIRS"')]:
        button(m, name, caption, x, y, "secondary", w=cm(w), h=cm(0.9), call=call)
        x += cm(w) + cm(0.2)
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), y, "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    SerialsLoad Me", "End Sub",
               "Private Sub cboProduct_AfterUpdate()", "    SerialsProductPicked Me", "End Sub",
               "Private Sub lstSerials_AfterUpdate()", "    SerialsRefreshRepairs Me", "End Sub"] + m.code)
    return m


def serial_forms() -> List[FormModel]:
    return [layout_serials()]
