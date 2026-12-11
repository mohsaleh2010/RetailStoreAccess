"""Sizes and colours (frmProductVariants, docs/120): a model product, the sizes and the colours typed, one product made per
size x colour (the model then inactive), the list of its variants with their stock, and one selling price for all of
them. The logic is in modVariants. Layout as forms.py."""

from typing import List

from forms import Control, FormModel, Sym, button, cm, labelled, title_band
from forms_cash import table_combo

MODEL_ROWS = ("SELECT p.ProductID, p.ProductName FROM Products AS p WHERE p.ParentProductID Is Null AND "
              "(p.IsActive <> 0 OR p.HasVariants <> 0) ORDER BY p.HasVariants, p.ProductName")


def layout_variants() -> FormModel:
    width, height = cm(24.0), cm(16.4)
    m = FormModel("frmProductVariants", "المقاسات والألوان", width, height, popup=True, allow_add=False)
    title_band(m, "المقاسات والألوان", "صنف بمقاسات وألوان: كل مقاس ولون صنف له كوده وباركوده ورصيده، والموديل "
               "لا يُباع", "products")
    y = cm(2.3)
    c = table_combo(m, "cboModel", cm(0.4), y, cm(7.4), rows=MODEL_ROWS)
    labelled(m, "cboModel", "الموديل (الصنف الأب)", c)
    m.add(Control("label", "lblModelInfo", cm(8.0), y, width - cm(8.4), cm(0.8),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    y = cm(3.8)
    for name, caption, x in [("txtSizes", "المقاسات (فاصلة أو سطر لكل مقاس)", 0.4),
                             ("txtColors", "الألوان (فاصلة أو سطر لكل لون)", 6.6)]:
        c = m.add(Control("text", name, cm(x), y, cm(6.0), cm(2.2), {"EnterKeyBehavior": True, "ScrollBars": 2}))
        labelled(m, name, caption, c)
    button(m, "btnGenerate", "إنشاء المقاسات والألوان", cm(12.8), y, "primary", w=cm(4.6), h=cm(0.85),
           call="VariantsGenerate Me")
    m.add(Control("label", "lblHint", cm(12.8), y + cm(1.0), width - cm(13.2), cm(1.2),
                  {"Caption": "يُنشأ صنف لكل مقاس ولون باسم «الموديل - المقاس - اللون» وكود الموديل -01، -02 ... بسعره "
                              "وتصنيفه ووحدته؛ الموجود من قبل لا يتكرر، والموديل يصير غير نشط.",
                   "FontSize": 9, "ForeColor": Sym("CLR_MUTED")}))
    m.add(Control("list", "lstVariants", cm(0.4), cm(6.5), width - cm(0.8), cm(7.6),
                  {"ColumnCount": 8, "ColumnWidths": "0;2.6;7.4;2.2;2.6;2;2.2;1.6", "ColumnHeads": True}))
    y = cm(15.0)
    c = m.add(Control("text", "txtPrice", cm(0.4), y, cm(3.0), cm(0.8), {"Format": "#,##0.00"}))
    labelled(m, "txtPrice", "سعر البيع لكل المقاسات", c)
    button(m, "btnApplyPrice", "تطبيق السعر", cm(3.6), y, "secondary", w=cm(3.0), h=cm(0.8), call="VariantsApplyPrice Me")
    button(m, "btnVariantReport", "تقرير الأرصدة", cm(6.8), y, "secondary", w=cm(3.0), h=cm(0.8),
           call='OpenScreen "frmReportCenter", 0, "VARIANT_STOCK"')
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), y, "secondary", w=cm(2.6), h=cm(0.8),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    VariantsLoad Me", "End Sub",
               "Private Sub cboModel_AfterUpdate()", "    VariantsModelPicked Me", "End Sub"] + m.code)
    return m


def variant_forms() -> List[FormModel]:
    return [layout_variants()]
