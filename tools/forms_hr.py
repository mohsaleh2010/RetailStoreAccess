"""Human resources (docs/124, module 14 of docs/69): frmHR (the documents of an employee - iqama, identity, passport, licences -
with their expiry, and his contracts: draft, active, ended), frmAttendance (the days of the employees: present with the check-in
and check-out times, absent, on leave; the working day and the alert days of the settings) and frmMyAttendance (every user
checks himself in and out). The logic is in modHR. Layout as forms.py."""

from typing import List

from forms import Control, FormModel, Sym, button, cm, labelled, title_band
from forms_cash import table_combo
from forms_security import check_with_label

DOC_TYPES = ("IQAMA;إقامة;NATIONAL_ID;هوية وطنية;PASSPORT;جواز سفر;WORK_PERMIT;رخصة عمل;HEALTH_CARD;شهادة صحية;"
             "DRIVING;رخصة قيادة;OTHER;وثيقة أخرى")
CONTRACT_TYPES = "FIXED;محدد المدة;OPEN;غير محدد المدة"
DAY_STATUSES = "PRESENT;حاضر;ABSENT;غائب;LEAVE;إجازة"


def _value_combo(m: FormModel, name, x, y, w, rows, events=()):
    return m.add(Control("combo", name, x, y, w, cm(0.8),
                         {"RowSourceType": "Value List", "RowSource": rows, "ColumnCount": 2, "ColumnWidths": "0;4",
                          "LimitToList": True}, events=list(events)))


def _text(m: FormModel, name, caption, x, y, w, fmt=None):
    c = m.add(Control("text", name, x, y, w, cm(0.8), {"Format": fmt} if fmt else {}))
    labelled(m, name, caption, c)
    return c


def _caption(m: FormModel, name, caption, x, y, w):
    m.add(Control("label", name, x, y, w, cm(0.55),
                  {"Caption": caption, "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_TEXT")}))


def layout_hr() -> FormModel:
    width, height = cm(28.6), cm(19.1)
    m = FormModel("frmHR", "الموارد البشرية", width, height, popup=True, allow_add=False)
    title_band(m, "الموارد البشرية", "وثائق الموظف وتواريخ انتهائها، وعقود العمل وتفعيلها وإنهاؤها", "users")
    y = cm(2.3)
    c = table_combo(m, "cboEmployee", cm(0.4), y, cm(6.0))
    labelled(m, "cboEmployee", "الموظف *", c)
    m.add(Control("label", "lblEmpInfo", cm(6.6), y, cm(14.0), cm(0.8),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    button(m, "btnAttendance", "الحضور والانصراف", cm(20.8), y, "secondary", w=cm(3.6), h=cm(0.8),
           call='OpenScreen "frmAttendance", 0, Nz(Me!cboEmployee.Value, 0)')
    button(m, "btnExpiringReport", "تقرير الانتهاء", cm(24.6), y, "secondary", w=cm(3.6), h=cm(0.8),
           call='OpenScreen "frmReportCenter", 0, "HR_EXPIRING"')
    m.add(Control("label", "lblAlert", cm(0.4), cm(3.3), width - cm(0.8), cm(0.6),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_DANGER")}))
    # the documents of the employee
    _caption(m, "lblDocsCap", "وثائق الموظف", cm(0.4), cm(4.0), cm(12.0))
    y = cm(5.15)
    c = _value_combo(m, "cboDocType", cm(0.4), y, cm(3.4), DOC_TYPES)
    labelled(m, "cboDocType", "نوع الوثيقة *", c)
    _text(m, "txtDocNumber", "رقم الوثيقة *", cm(4.0), y, cm(3.4))
    _text(m, "txtIssueDate", "تاريخ الإصدار", cm(7.6), y, cm(2.6), "yyyy/mm/dd")
    _text(m, "txtExpiryDate", "تاريخ الانتهاء", cm(10.4), y, cm(2.6), "yyyy/mm/dd")
    _text(m, "txtIssuePlace", "جهة الإصدار", cm(13.2), y, cm(3.0))
    _text(m, "txtDocNotes", "ملاحظات", cm(16.4), y, cm(4.6))
    button(m, "btnDocNew", "جديدة", cm(21.2), y, "secondary", w=cm(2.0), h=cm(0.8), call="HrDocNew Me")
    button(m, "btnDocSave", "حفظ الوثيقة", cm(23.4), y, "primary", w=cm(2.4), h=cm(0.8), call="HrDocSave Me")
    button(m, "btnDocDelete", "حذف", cm(26.0), y, "danger", w=cm(2.2), h=cm(0.8), call="HrDocDelete Me")
    m.add(Control("list", "lstDocs", cm(0.4), cm(6.15), width - cm(0.8), cm(3.0),
                  {"ColumnCount": 8, "ColumnWidths": "0;2.8;3.2;2.4;2.4;2.2;2.4;8", "ColumnHeads": True},
                  events=["AfterUpdate"]))
    # the contracts of the employee
    _caption(m, "lblContractsCap", "عقود العمل", cm(0.4), cm(9.4), cm(12.0))
    y = cm(10.5)
    c = _value_combo(m, "cboContractType", cm(0.4), y, cm(3.4), CONTRACT_TYPES)
    labelled(m, "cboContractType", "نوع العقد *", c)
    _text(m, "txtStartDate", "بداية العقد *", cm(4.0), y, cm(2.6), "yyyy/mm/dd")
    _text(m, "txtEndDate", "نهاية العقد", cm(6.8), y, cm(2.6), "yyyy/mm/dd")
    _text(m, "txtProbation", "التجربة (يوم)", cm(9.6), y, cm(2.2), "#,##0")
    _text(m, "txtJobTitle", "المسمى الوظيفي", cm(12.0), y, cm(4.2))
    _text(m, "txtBasic", "الراتب الأساسي", cm(16.4), y, cm(2.8), "#,##0.00")
    _text(m, "txtHousing", "بدل السكن", cm(19.4), y, cm(2.8), "#,##0.00")
    _text(m, "txtTransport", "بدل النقل", cm(22.4), y, cm(2.8), "#,##0.00")
    _text(m, "txtOther", "بدلات أخرى", cm(25.4), y, cm(2.8), "#,##0.00")
    y = cm(11.9)
    _text(m, "txtContractNotes", "ملاحظات العقد", cm(0.4), y, cm(7.4))
    _text(m, "txtEndedOn", "تاريخ الإنهاء", cm(8.0), y, cm(2.6), "yyyy/mm/dd")
    _text(m, "txtEndReason", "سبب الإنهاء", cm(10.8), y, cm(5.0))
    for name, caption, x, w, style, call in [
            ("btnContractNew", "عقد جديد", 16.0, 2.0, "secondary", "HrContractNew Me"),
            ("btnContractSave", "حفظ المسودة", 18.2, 2.4, "primary", "HrContractSave Me"),
            ("btnActivate", "تفعيل العقد", 20.8, 2.4, "primary", "HrContractActivate Me"),
            ("btnEndContract", "إنهاء العقد", 23.4, 2.4, "secondary", "HrContractEnd Me"),
            ("btnContractDelete", "حذف", 26.0, 2.2, "danger", "HrContractDelete Me")]:
        button(m, name, caption, cm(x), y, style, w=cm(w), h=cm(0.8), call=call)
    m.add(Control("list", "lstContracts", cm(0.4), cm(13.0), width - cm(0.8), cm(4.6),
                  {"ColumnCount": 10, "ColumnWidths": "0;2.4;2.8;2.2;2.2;1.6;3.6;2.6;2;6", "ColumnHeads": True},
                  events=["AfterUpdate"]))
    # the attachments of the contract chosen and of the employee (docs/126)
    button(m, "btnContractFiles", "مرفقات العقد", cm(0.4), cm(17.9), "secondary", w=cm(3.2), h=cm(0.9),
           call='OpenAttachments "CONTRACT", Nz(Me!lstContracts.Value, 0)')
    button(m, "btnEmployeeFiles", "مرفقات الموظف", cm(3.8), cm(17.9), "secondary", w=cm(3.2), h=cm(0.9),
           call='OpenAttachments "EMPLOYEE", Nz(Me!cboEmployee.Value, 0)')
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), cm(17.9), "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    HrLoad Me", "End Sub",
               "Private Sub cboEmployee_AfterUpdate()", "    HrEmployeeChanged Me", "End Sub",
               "Private Sub lstDocs_AfterUpdate()", "    HrDocPick Me", "End Sub",
               "Private Sub lstContracts_AfterUpdate()", "    HrContractPick Me", "End Sub"] + m.code)
    return m


def layout_attendance() -> FormModel:
    width, height = cm(27.0), cm(19.2)
    m = FormModel("frmAttendance", "الحضور والانصراف", width, height, popup=True, allow_add=False)
    title_band(m, "الحضور والانصراف", "يوم كل موظف: حاضر بوقتي الحضور والانصراف، أو غائب، أو إجازة", "users")
    y = cm(2.3)
    c = table_combo(m, "cboEmployee", cm(0.4), y, cm(6.0))
    labelled(m, "cboEmployee", "الموظف (فارغ = الكل في القائمة)", c)
    _text(m, "txtFrom", "من", cm(6.6), y, cm(2.6), "yyyy/mm/dd")
    _text(m, "txtTo", "إلى", cm(9.4), y, cm(2.6), "yyyy/mm/dd")
    button(m, "btnShow", "عرض", cm(12.2), y, "primary", w=cm(2.2), h=cm(0.8), call="AttendanceRefresh Me")
    button(m, "btnSummaryReport", "تقرير الحضور", cm(14.6), y, "secondary", w=cm(3.0), h=cm(0.8),
           call='OpenScreen "frmReportCenter", 0, "HR_ATTENDANCE"')
    m.add(Control("label", "lblSummary", cm(0.4), cm(3.3), width - cm(0.8), cm(0.6),
                  {"Caption": " ", "FontSize": 10, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    y = cm(4.5)
    _text(m, "txtWorkDate", "اليوم *", cm(0.4), y, cm(2.6), "yyyy/mm/dd")
    c = _value_combo(m, "cboStatus", cm(3.2), y, cm(2.6), DAY_STATUSES)
    labelled(m, "cboStatus", "الحالة *", c)
    _text(m, "txtCheckIn", "الحضور (08:00)", cm(6.0), y, cm(2.2))
    _text(m, "txtCheckOut", "الانصراف (17:00)", cm(8.4), y, cm(2.2))
    _text(m, "txtNotes", "ملاحظات", cm(10.8), y, cm(6.0))
    button(m, "btnSave", "حفظ اليوم", cm(17.0), y, "primary", w=cm(2.6), h=cm(0.8), call="AttendanceSave Me")
    button(m, "btnDelete", "حذف", cm(19.8), y, "danger", w=cm(2.2), h=cm(0.8), call="AttendanceDelete Me")
    button(m, "btnNew", "جديد", cm(22.2), y, "secondary", w=cm(2.2), h=cm(0.8), call="AttendanceNew Me")
    m.add(Control("list", "lstDays", cm(0.4), cm(5.6), width - cm(0.8), cm(11.2),
                  {"ColumnCount": 11, "ColumnWidths": "0;5;2.4;1.8;1.8;1.8;2;2;2;2;2.4", "ColumnHeads": True},
                  events=["AfterUpdate"]))
    y = cm(17.9)
    _text(m, "txtWorkStart", "بداية الدوام", cm(0.4), y, cm(2.2))
    _text(m, "txtWorkEnd", "نهاية الدوام", cm(2.8), y, cm(2.2))
    _text(m, "txtGrace", "سماح التأخير", cm(5.2), y, cm(2.2), "#,##0")
    _text(m, "txtAlertDays", "أيام التنبيه", cm(7.6), y, cm(2.2), "#,##0")
    check_with_label(m, "chkSelf", "يسجّل الموظف حضوره بنفسه", cm(10.0), y, cm(5.2))
    button(m, "btnSaveSettings", "حفظ الإعدادات", cm(15.4), y, "secondary", w=cm(3.2), h=cm(0.8),
           call="AttendanceSaveSettings Me")
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), y, "secondary", w=cm(2.6), h=cm(0.8),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = (["Private Sub Form_Load()", "    AttendanceLoad Me", "End Sub",
               "Private Sub cboEmployee_AfterUpdate()", "    AttendanceRefresh Me", "End Sub",
               "Private Sub lstDays_AfterUpdate()", "    AttendancePick Me", "End Sub"] + m.code)
    return m


def layout_my_attendance() -> FormModel:
    width, height = cm(16.0), cm(11.6)
    m = FormModel("frmMyAttendance", "حضوري", width, height, popup=True, allow_add=False)
    title_band(m, "حضوري", "سجّل حضورك وانصرافك اليوم", "users")
    m.add(Control("label", "lblToday", cm(0.4), cm(1.9), width - cm(0.8), cm(0.7),
                  {"Caption": " ", "FontSize": 12, "FontBold": True, "ForeColor": Sym("CLR_PRIMARY")}))
    button(m, "btnCheckIn", "تسجيل الحضور", cm(0.4), cm(2.8), "primary", w=cm(7.4), h=cm(1.1), call="MyAttendanceIn Me")
    button(m, "btnCheckOut", "تسجيل الانصراف", cm(8.2), cm(2.8), "secondary", w=cm(7.4), h=cm(1.1), call="MyAttendanceOut Me")
    m.add(Control("list", "lstMyDays", cm(0.4), cm(4.2), width - cm(0.8), cm(5.8),
                  {"ColumnCount": 6, "ColumnWidths": "2.4;1.8;1.8;1.8;2;2", "ColumnHeads": True}))
    button(m, "btnClose", "إغلاق", width - cm(0.4) - cm(2.6), cm(10.3), "secondary", w=cm(2.6), h=cm(0.9),
           call="DoCmd.Close acForm, Me.Name")
    m.form_events = ["Load"]
    m.code = ["Private Sub Form_Load()", "    MyAttendanceLoad Me", "End Sub"] + m.code
    return m


def hr_forms() -> List[FormModel]:
    return [layout_hr(), layout_attendance(), layout_my_attendance()]
