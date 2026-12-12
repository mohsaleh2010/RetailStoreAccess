"""Batches and expiry dates (frmBatches, docs/121): the batches of a product received in a warehouse (number, expiry and
production dates, quantity, the purchase invoice), listed first expiry first with their quantity and state, the moves of the
batch picked (receipts, sales taken first expiry first, returns, write-offs, adjustments, transfers), an adjustment with its
reason, a move to another warehouse, the write-off of a batch or of every expired batch of the warehouse by a stock issue
voucher to the waste party, and the reports. The logic is in modBatches. Layout as forms.py."""

from typing import List

from forms import Control, FormModel, Sym, button, cm, labelled, title_band
from forms_cash import table_combo
from forms_purchases import check_with_label

PRODUCT_ROWS = ("SELECT p.ProductID, p.ProductName FROM Products AS p WHERE p.IsActive <> 0 AND p.TrackStock <> 0 "
                "ORDER BY p.HasExpiry, p.ProductName")
PURCHASE_ROWS = "SELECT PurchaseInvoiceID, InvoiceNumber FROM PurchaseInvoices ORDER BY PurchaseInvoiceID DESC"


def layout_batches() -> FormModel:
    width, height = cm(27.0), cm(19.4)
    m = FormModel("frmBatches", "التشغيلات وتواريخ الانتهاء", width, height, popup=True, allow_add=False)
    title_band(m, "التشغيلات وتواريخ الانتهاء", "رقم التشغيلة وتاريخ انتهائها عند الاستلام، والبيع من الأقرب انتهاءً، "
               "وإتلاف المنتهي", "inventory")
    # the product, its settings and the warehouse
    y = cm(2.3)
    c = table_combo(m, "cboProduct", cm(0.4), y, cm(6.6), rows=PRODUCT_ROWS)
    labelled(m, "cboProduct", "الصنف", c)
    c = table_combo(m, "cboWarehouse", cm(7.2), y, cm(3.6), events=())
    labelled(m, "cboWarehouse", "المخزن", c)
    check_with_label(m, "chkHasExpiry", "يُتتبع بالتشغيلة وتاريخ الانتهاء", cm(11.0), y, cm(5.6), events=[])
    c = m.add(Control("text", "txtAlertDays", cm(16.8), y, cm(2.6), cm(0.8), {"Format": "0"}))
    labelled(m, "txtAlertDays", "التنبيه قبل (أيام)", c)
    button(m, "btnSaveProduct", "حفظ للصنف", cm(19.6), y, "secondary", w=cm(2.6), h=cm(0.8),
           call="BatchesSaveProduct Me")
    # a receipt
    y = cm(3.8)
    c = m.add(Control("text", "txtBatchNo", cm(0.4), y, cm(3.6), cm(0.8)))
    labelled(m, "txtBatchNo", "رقم التشغيلة", c)
    c = m.add(Control("text", "txtExpiry", cm(4.2), y, cm(2.8), cm(0.8), {"Format": "yyyy/mm/dd"}))
    labelled(m, "txtExpiry", "تاريخ الانتهاء", c)
    c = m.add(Control("text", "txtProduction", cm(7.2), y, cm(2.8), cm(0.8), {"Format": "yyyy/mm/dd"}))
    labelled(m, "txtProduction", "تاريخ الإنتاج (اختياري)", c)
    c = m.add(Control("text", "txtQty", cm(10.2), y, cm(2.2), cm(0.8), {"Format": "#,##0.###"}))
    labelled(m, "txtQty", "الكمية", c)
    c = table_combo(m, "cboPurchase", cm(12.6), y, cm(3.8), events=(), rows=PURCHASE_ROWS)
    labelled(m, "cboPurchase", "فاتورة الشراء (اختياري)", c)
    button(m, "btnReceive", "استلام التشغيلة", cm(16.6), y, "primary", w=cm(3.2), h=cm(0.8), call="BatchesReceive Me")
    m.add(Control("label", "lblProductInfo", cm(20.0), y - cm(0.1), cm(6.6), cm(1.0),
                  {"Caption": " ", "FontSize": 9, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    # the batches of the product, first expiry first
    m.add(Control("list", "lstBatches", cm(0.4), cm(5.1), width - cm(0.8), cm(5.4),
                  {"ColumnCount": 8, "ColumnWidths": "0;3.6;3.2;2.6;2.6;2.4;2.8;3", "ColumnHeads": True},
                  events=["AfterUpdate"]))
    # what is done to the batch picked
    y = cm(11.2)
    c = m.add(Control("text", "txtMoveQty", cm(0.4), y, cm(2.4), cm(0.8), {"Format": "#,##0.###"}))
    labelled(m, "txtMoveQty", "الكمية (+/-)", c)
    c = m.add(Control("text", "txtReason", cm(3.0), y, cm(5.6), cm(0.8)))
    labelled(m, "txtReason", "السبب", c)
    button(m, "btnAdjust", "تسوية", cm(8.8), y, "secondary", w=cm(2.2), h=cm(0.8), call="BatchesAdjust Me")
    c = table_combo(m, "cboToWarehouse", cm(11.2), y, cm(3.4), events=())
    labelled(m, "cboToWarehouse", "إلى مخزن", c)
    button(m, "btnTransfer", "نقل", cm(14.8), y, "secondary", w=cm(2.0), h=cm(0.8), call="BatchesTransfer Me")
    button(m, "btnWriteOff", "إتلاف", cm(17.0), y, "danger", w=cm(2.2), h=cm(0.8), call="BatchesWriteOff Me")
    button(m, "btnDeleteBatch", "حذف التشغيلة", cm(19.4), y, "danger", w=cm(2.8), h=cm(0.8), call="BatchesDelete Me")
    # the moves of the batch picked
    m.add(Control("label", "lblMovesCap", cm(0.4), cm(12.3), width - cm(0.8), cm(0.55),
                  {"Caption": "حركات التشغيلة", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_TEXT")}))
    m.add(Control("list", "lstMoves", cm(0.4), cm(12.9), width - cm(0.8), cm(4.9),
                  {"ColumnCount": 6, "ColumnWidths": "0;2.6;2.8;2.4;3;8", "ColumnHeads": True}))
    x, y = cm(0.4), cm(18.2)
    button(m, "btnWriteOffExpired", "إتلاف كل المنتهي", x, y, "danger", w=cm(3.6), h=cm(0.9),
           call="BatchesWriteOffExpired Me")
    x += cm(3.8)
    for name, caption, w, call in [
            ("btnBatchReport", "تقرير التشغيلات", 3.2, 'OpenScreen "frmReportCenter", 0, "BATCH_STOCK"'),
            ("btnNearReport", "قرب الانتهاء", 3.0, 'OpenScreen "frmReportCenter", 0, "NEAR_EXPIRY"'),
            ("btnMissingReport", "مبيعات بلا تشغيلة", 3.4, 'OpenScreen "frmReportCenter", 0, "BATCHES_MISSING"')]:
        button(m, name, caption, x, y, "secondary", w=cm(w), h=cm(0.9), call=call)
        x += cm(w) + cm(0.2)
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), y, "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    BatchesLoad Me", "End Sub",
               "Private Sub cboProduct_AfterUpdate()", "    BatchesProductPicked Me", "End Sub",
               "Private Sub lstBatches_AfterUpdate()", "    BatchesRefreshMoves Me", "End Sub"] + m.code)
    return m


def batch_forms() -> List[FormModel]:
    return [layout_batches()]
