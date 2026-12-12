"""Assembly and simple manufacturing (frmAssembly, docs/123, module 13 of docs/69): the bill of materials of a product (its
components and their quantity for one piece), the assembly orders (a product, a quantity and a warehouse: draft, posted) with the
components they issue, posting, unposting and deleting a draft, and the reports. The logic is in modAssembly. Layout as forms.py."""

from typing import List

from forms import Control, FormModel, Sym, button, cm, labelled, title_band
from forms_cash import table_combo

PRODUCT_ROWS = ("SELECT p.ProductID, p.ProductName FROM Products AS p WHERE p.TrackStock <> 0 AND p.IsActive <> 0 "
                "ORDER BY p.ProductName")


def layout_assembly() -> FormModel:
    width, height = cm(27.0), cm(19.4)
    m = FormModel("frmAssembly", "التجميع والتصنيع", width, height, popup=True, allow_add=False)
    title_band(m, "التجميع والتصنيع", "مكونات الصنف، وأمر تجميع يصرف المكونات ويستلم الصنف بمجموع تكلفتها", "inventory")
    # the bill of materials of the product
    y = cm(2.3)
    c = table_combo(m, "cboProduct", cm(0.4), y, cm(6.0), rows=PRODUCT_ROWS)
    labelled(m, "cboProduct", "الصنف المجمَّع *", c)
    c = table_combo(m, "cboComponent", cm(6.6), y, cm(6.0), events=(), rows=PRODUCT_ROWS)
    labelled(m, "cboComponent", "المكوّن", c)
    c = m.add(Control("text", "txtCompQty", cm(12.8), y, cm(2.4), cm(0.8), {"Format": "#,##0.###"}))
    labelled(m, "txtCompQty", "الكمية لقطعة واحدة", c)
    button(m, "btnAddComponent", "إضافة / تعديل", cm(15.4), y, "secondary", w=cm(3.0), h=cm(0.8),
           call="AssemblySetComponent Me")
    button(m, "btnRemoveComponent", "حذف المكوّن", cm(18.6), y, "danger", w=cm(2.8), h=cm(0.8),
           call="AssemblyRemoveComponent Me")
    button(m, "btnComponentsReport", "تقرير المكونات", cm(21.6), y, "secondary", w=cm(3.0), h=cm(0.8),
           call='OpenScreen "frmReportCenter", 0, "PRODUCT_COMPONENTS"')
    m.add(Control("label", "lblBomInfo", cm(0.4), cm(3.3), width - cm(0.8), cm(0.6),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    m.add(Control("list", "lstComponents", cm(0.4), cm(4.0), width - cm(0.8), cm(4.2),
                  {"ColumnCount": 8, "ColumnWidths": "0;2.4;6;2;2.2;2.4;2.6;2.4", "ColumnHeads": True},
                  events=["AfterUpdate"]))
    # the assembly order
    y = cm(9.1)
    c = table_combo(m, "cboWarehouse", cm(0.4), y, cm(4.2))
    labelled(m, "cboWarehouse", "المخزن *", c)
    c = m.add(Control("text", "txtQty", cm(4.8), y, cm(2.6), cm(0.8), {"Format": "#,##0.###"}))
    labelled(m, "txtQty", "الكمية المطلوب تجميعها *", c)
    c = m.add(Control("text", "txtNotes", cm(7.6), y, cm(6.4), cm(0.8)))
    labelled(m, "txtNotes", "ملاحظات", c)
    button(m, "btnNew", "أمر جديد", cm(14.2), y, "secondary", w=cm(2.6), h=cm(0.8), call="AssemblyNew Me")
    button(m, "btnSave", "حفظ المسودة", cm(17.0), y, "primary", w=cm(2.8), h=cm(0.8), call="AssemblySave Me")
    m.add(Control("label", "lblOrderInfo", cm(20.0), y, width - cm(20.4), cm(0.8),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    m.add(Control("label", "lblOrdersCap", cm(0.4), cm(10.2), cm(13.4), cm(0.55),
                  {"Caption": "أوامر التجميع", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_TEXT")}))
    m.add(Control("list", "lstOrders", cm(0.4), cm(10.8), cm(13.4), cm(7.0),
                  {"ColumnCount": 8, "ColumnWidths": "0;2.4;2.2;4;1.6;2.4;1.6;2.2", "ColumnHeads": True},
                  events=["AfterUpdate"]))
    m.add(Control("label", "lblLinesCap", cm(14.0), cm(10.2), width - cm(14.4), cm(0.55),
                  {"Caption": "المكونات المصروفة", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_TEXT")}))
    m.add(Control("list", "lstLines", cm(14.0), cm(10.8), width - cm(14.4), cm(7.0),
                  {"ColumnCount": 6, "ColumnWidths": "0;4.4;1.8;1.8;1.8;2.2", "ColumnHeads": True}))
    x, y = cm(0.4), cm(18.2)
    for name, caption, w, style, call in [
            ("btnPost", "ترحيل", 2.4, "primary", "AssemblyPost Me"),
            ("btnUnpost", "إلغاء الترحيل", 2.8, "secondary", "AssemblyUnpost Me"),
            ("btnDelete", "حذف المسودة", 2.6, "danger", "AssemblyDelete Me"),
            ("btnOrdersReport", "تقرير أوامر التجميع", 3.6, "secondary", 'OpenScreen "frmReportCenter", 0, "ASSEMBLY_ORDERS"')]:
        button(m, name, caption, x, y, style, w=cm(w), h=cm(0.9), call=call)
        x += cm(w) + cm(0.2)
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), y, "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    AssemblyLoad Me", "End Sub",
               "Private Sub cboProduct_AfterUpdate()", "    AssemblyProductChanged Me", "End Sub",
               "Private Sub cboWarehouse_AfterUpdate()", "    AssemblyRefreshBom Me", "End Sub",
               "Private Sub lstComponents_AfterUpdate()", "    AssemblyPickComponent Me", "End Sub",
               "Private Sub lstOrders_AfterUpdate()", "    AssemblyShow Me", "End Sub"] + m.code)
    return m


def assembly_forms() -> List[FormModel]:
    return [layout_assembly()]
