"""Loyalty points and gift cards (frmLoyalty, docs/118): the settings of the points, the balance of each customer and
his moves, the redemption of points as a one-use coupon, a manual adjustment, and the sale of a gift card. The logic is
in modLoyalty. Layout as forms.py."""

from typing import List

from forms import Control, FormModel, Sym, button, cm, labelled, title_band
from forms_cash import table_combo
from forms_purchases import check_with_label

METHOD_ROWS = ("SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 "
               "ORDER BY p.SortOrder")
CUSTOMER_ROWS = ("SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c WHERE c.IsActive <> 0 AND c.CustomerID Not In "
                 "(SELECT CustomerID FROM GiftCards) ORDER BY c.CustomerName")


def layout_loyalty() -> FormModel:
    width, height = cm(27.0), cm(19.4)
    m = FormModel("frmLoyalty", "نقاط الولاء وبطاقات الهدايا", width, height, popup=True, allow_add=False)
    title_band(m, "نقاط الولاء وبطاقات الهدايا", "نقاط على مشتريات العملاء تُستبدل بكوبون خصم، وبطاقات هدايا "
               "مسبقة الدفع تُصرف في نقطة البيع", "customers")
    # the settings of the points
    y = cm(2.3)
    check_with_label(m, "chkLoyaltyOn", "تفعيل النقاط", cm(0.4), y, cm(3.0), events=[])
    x = cm(3.6)
    for name, caption, w, fmt in [("txtEarnAmount", "مبلغ النقطة", 2.4, "#,##0.00"),
                                  ("txtPointValue", "قيمة النقطة", 2.4, "#,##0.00##"),
                                  ("txtMinRedeem", "أقل استبدال", 2.4, "0"),
                                  ("txtCouponDays", "صلاحية الكوبون (يوم)", 3.4, "0"),
                                  ("txtStartDate", "تُحسب الفواتير من", 3.0, "yyyy/mm/dd")]:
        c = m.add(Control("text", name, x, y, cm(w), cm(0.8), {"Format": fmt}))
        labelled(m, name, caption, c)
        x += cm(w) + cm(0.2)
    button(m, "btnSaveSettings", "حفظ الإعدادات", x, y, "primary", w=cm(3.2), h=cm(0.8),
           call="LoyaltySaveSettings Me")
    m.add(Control("label", "lblTotals", cm(0.4), cm(3.4), width - cm(0.8), cm(0.6),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    # the balances and the moves of the customer picked
    half = (width - cm(1.0)) // 2
    m.add(Control("list", "lstCustomers", cm(0.4), cm(4.1), half, cm(5.4),
                  {"ColumnCount": 5, "ColumnWidths": "0;5;2;2;2", "ColumnHeads": True}, events=["AfterUpdate"]))
    m.add(Control("list", "lstMoves", cm(0.6) + half, cm(4.1), half, cm(5.4),
                  {"ColumnCount": 6, "ColumnWidths": "0;2.2;1.8;1.6;2.2;4", "ColumnHeads": True}))
    y = cm(10.4)
    c = table_combo(m, "cboCustomer", cm(0.4), y, cm(5.6), events=("AfterUpdate",), rows=CUSTOMER_ROWS)
    labelled(m, "cboCustomer", "العميل", c)
    c = m.add(Control("text", "txtPoints", cm(6.2), y, cm(2.0), cm(0.8), {"Format": "0"}))
    labelled(m, "txtPoints", "النقاط", c)
    button(m, "btnRedeem", "استبدال بكوبون", cm(8.4), y, "primary", w=cm(3.2), h=cm(0.8), call="LoyaltyRedeem Me")
    c = m.add(Control("text", "txtAdjustNote", cm(11.8), y, cm(5.6), cm(0.8)))
    labelled(m, "txtAdjustNote", "سبب التعديل (النقاط بالسالب للخصم)", c)
    button(m, "btnAdjust", "تعديل النقاط", cm(17.6), y, "secondary", w=cm(2.8), h=cm(0.8), call="LoyaltyAdjust Me")
    button(m, "btnCancelRedeem", "إلغاء الاستبدال", cm(20.6), y, "danger", w=cm(3.2), h=cm(0.8),
           call="LoyaltyCancelRedeem Me")
    # the gift cards
    m.add(Control("label", "lblCardsCap", cm(0.4), cm(11.5), width - cm(0.8), cm(0.55),
                  {"Caption": "بطاقات الهدايا", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_TEXT")}))
    m.add(Control("list", "lstCards", cm(0.4), cm(12.1), width - cm(0.8), cm(3.6),
                  {"ColumnCount": 6, "ColumnWidths": "0;2.6;6;2.4;2.6;2.6", "ColumnHeads": True}))
    y = cm(16.6)
    c = m.add(Control("text", "txtCardAmount", cm(0.4), y, cm(2.8), cm(0.8), {"Format": "#,##0.00"}))
    labelled(m, "txtCardAmount", "قيمة البطاقة", c)
    c = m.add(Control("text", "txtHolder", cm(3.4), y, cm(5.6), cm(0.8)))
    labelled(m, "txtHolder", "اسم صاحب البطاقة", c)
    c = table_combo(m, "cboMethod", cm(9.2), y, cm(3.4), events=(), rows=METHOD_ROWS)
    labelled(m, "cboMethod", "طريقة الدفع", c)
    button(m, "btnNewCard", "بيع بطاقة هدية", cm(12.8), y, "primary", w=cm(3.4), h=cm(0.8), call="LoyaltyNewCard Me")
    x, y = cm(0.4), cm(18.0)
    for name, caption, w, call in [
            ("btnPointsReport", "تقرير النقاط", 3.0, 'OpenScreen "frmReportCenter", 0, "LOYALTY_POINTS"'),
            ("btnCardsReport", "تقرير البطاقات", 3.0, 'OpenScreen "frmReportCenter", 0, "GIFT_CARDS"')]:
        button(m, name, caption, x, y, "secondary", w=cm(w), h=cm(0.9), call=call)
        x += cm(w) + cm(0.2)
    m.add(Control("label", "lblHint", x + cm(0.2), y + cm(0.15), cm(14.0), cm(0.55),
                  {"Caption": "تُصرف البطاقة ببيع آجل على عميلها في نقطة البيع، والكوبون يُكتب في خانة الكوبون",
                   "FontSize": 9, "ForeColor": Sym("CLR_MUTED")}))
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), y, "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    LoyaltyLoad Me", "End Sub",
               "Private Sub lstCustomers_AfterUpdate()", "    LoyaltyCustomerPicked Me, True", "End Sub",
               "Private Sub cboCustomer_AfterUpdate()", "    LoyaltyCustomerPicked Me, False", "End Sub"] + m.code)
    return m


def loyalty_forms() -> List[FormModel]:
    return [layout_loyalty()]
