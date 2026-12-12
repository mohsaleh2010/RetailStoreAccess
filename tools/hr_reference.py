"""Human resources (docs/124, module 14 of docs/69): the Python mirror of modHR (VBA) and HrService (C#).

* The documents of an employee (EmployeeDocuments): an iqama, an identity card, a passport, a work permit, a health card, a
  driving licence or another document, its number, its issue and expiry dates. Its state: no expiry, expired (the expiry
  before today), near (within the alert days of the settings, Settings.HrAlertDays) or valid.
* The contracts (EmployeeContracts): fixed term (an end after its start) or open, a probation, the job title, the salary
  and the allowances. A draft is activated: the contract active before it ends the day before the new one starts (never
  before its own start: a renewal), and its salary, allowances, job title (when written) and the hire date (when empty) go to
  the employee (the payroll reads them). An active contract is ended on a date (not before its start) with a reason.
* Attendance: one day of an employee (Attendance): present with the check-in and check-out times, absent or on leave. The
  minutes are counted on whole seconds: worked = check-in to check-out; late = after the start of the working day, only when
  more than the grace minutes; early = the check-out before the end of the working day; overtime = after it.
* Every user checks himself in and out (when Settings.HrSelfAttendance): once a day each.
"""
from datetime import date, datetime, timedelta
from decimal import Decimal
from typing import Optional, Tuple

MSG_PERMISSION = "ليست لديك صلاحية الموارد البشرية."
MSG_EMPLOYEE = "اختر الموظف."
MSG_DOC_TYPE = "اختر نوع الوثيقة."
MSG_DOC_NUMBER = "اكتب رقم الوثيقة."
MSG_DOC_DATES = "تاريخ الانتهاء بعد تاريخ الإصدار."
MSG_DOC_DUPLICATE = "هذه الوثيقة مسجلة للموظف من قبل."
MSG_CONTRACT_TYPE = "اختر نوع العقد (محدد المدة أو غير محدد)."
MSG_START = "اكتب تاريخ بداية العقد."
MSG_FIXED_END = "العقد محدد المدة: اكتب تاريخ نهايته بعد بدايته."
MSG_PROBATION = "فترة التجربة من 0 إلى 365 يومًا."
MSG_AMOUNTS = "مبالغ الراتب والبدلات لا تكون سالبة."
MSG_NOT_DRAFT = "العقد غير موجود أو ليس مسودة."
MSG_EMPLOYEE_INACTIVE = "الموظف غير نشط."
MSG_CONTRACT_OVER = "انتهت مدة العقد، فلا يُفعَّل."
MSG_NOT_ACTIVE = "العقد ليس ساريًا."
MSG_END_DATE = "اكتب تاريخ إنهاء العقد."
MSG_END_BEFORE = "تاريخ الإنهاء لا يكون قبل بداية العقد."
MSG_DELETE_DRAFT = "يُحذف العقد المسودة فقط."
MSG_WORK_DATE = "اكتب اليوم."
MSG_DAY_STATUS = "اختر حالة اليوم (حاضر، غائب، إجازة)."
MSG_CHECK_IN = "اكتب وقت الحضور."
MSG_CHECK_OUT = "وقت الانصراف بعد وقت الحضور، وخلال 24 ساعة منه."
MSG_TIME_FORMAT = "الوقت بالصيغة ساعة:دقيقة، مثل 08:30."
MSG_WORK_END = "نهاية الدوام بعد بدايته."
MSG_GRACE = "سماح التأخير من 0 إلى 240 دقيقة."
MSG_ALERT_DAYS = "أيام التنبيه من 0 إلى 365 يومًا."
MSG_SELF_OFF = "تسجيل الحضور الذاتي غير مفعّل؛ يسجّله مسؤول الموارد البشرية."
MSG_IN_DONE = "سُجِّل حضورك اليوم من قبل."
MSG_NO_IN = "لم يُسجَّل حضورك اليوم."
MSG_OUT_DONE = "سُجِّل انصرافك اليوم من قبل."
RENEWAL = "تجديد بالعقد "

# the checks of each operation, in their order
DOC_MESSAGES = [MSG_PERMISSION, MSG_EMPLOYEE, MSG_DOC_TYPE, MSG_DOC_NUMBER, MSG_DOC_DATES, MSG_DOC_DUPLICATE]
CONTRACT_MESSAGES = [MSG_PERMISSION, MSG_EMPLOYEE, MSG_CONTRACT_TYPE, MSG_START, MSG_FIXED_END, MSG_PROBATION, MSG_AMOUNTS]
ACTIVATE_MESSAGES = [MSG_PERMISSION, MSG_NOT_DRAFT, MSG_EMPLOYEE_INACTIVE, MSG_CONTRACT_OVER]
END_MESSAGES = [MSG_PERMISSION, MSG_NOT_ACTIVE, MSG_END_DATE, MSG_END_BEFORE]
ATTENDANCE_MESSAGES = [MSG_PERMISSION, MSG_EMPLOYEE, MSG_WORK_DATE, MSG_DAY_STATUS, MSG_CHECK_IN, MSG_CHECK_OUT]
CHECK_IN_MESSAGES = [MSG_SELF_OFF, MSG_EMPLOYEE, MSG_IN_DONE]
CHECK_OUT_MESSAGES = [MSG_SELF_OFF, MSG_EMPLOYEE, MSG_NO_IN, MSG_OUT_DONE]
SETTINGS_MESSAGES = [MSG_PERMISSION, MSG_TIME_FORMAT, MSG_WORK_END, MSG_GRACE, MSG_ALERT_DAYS]

DOC_TYPES = ("IQAMA", "NATIONAL_ID", "PASSPORT", "WORK_PERMIT", "HEALTH_CARD", "DRIVING", "OTHER")
CONTRACT_TYPES = ("FIXED", "OPEN")
DAY_STATUSES = ("PRESENT", "ABSENT", "LEAVE")


# ------------------------------------------------------------------ documents
def doc_state(expiry: Optional[date], today: date, alert_days: int) -> str:
    """qryEmployeeDocState.ExpiryState."""
    if expiry is None:
        return "NONE"
    left = (expiry - today).days
    if left < 0:
        return "EXPIRED"
    return "NEAR" if left <= alert_days else "OK"


def doc_problem(allowed: bool, employee_ok: bool, doc_type: str, number: str, issue: Optional[date],
                expiry: Optional[date], duplicate: bool) -> str:
    if not allowed:
        return MSG_PERMISSION
    if not employee_ok:
        return MSG_EMPLOYEE
    if doc_type not in DOC_TYPES:
        return MSG_DOC_TYPE
    if not (number or "").strip():
        return MSG_DOC_NUMBER
    if issue is not None and expiry is not None and expiry <= issue:
        return MSG_DOC_DATES
    return MSG_DOC_DUPLICATE if duplicate else ""


# ------------------------------------------------------------------ contracts
def contract_problem(allowed: bool, employee_ok: bool, kind: str, start: Optional[date], end: Optional[date],
                     probation, amounts) -> str:
    if not allowed:
        return MSG_PERMISSION
    if not employee_ok:
        return MSG_EMPLOYEE
    if kind not in CONTRACT_TYPES:
        return MSG_CONTRACT_TYPE
    if start is None:
        return MSG_START
    if kind == "FIXED" and (end is None or end <= start):
        return MSG_FIXED_END
    if probation is None or not 0 <= int(probation) <= 365:
        return MSG_PROBATION
    if any(Decimal(str(a or 0)) < 0 for a in amounts):
        return MSG_AMOUNTS
    return ""


def activate_problem(allowed: bool, status: str, employee_active: bool, kind: str, end: Optional[date], today: date) -> str:
    if not allowed:
        return MSG_PERMISSION
    if status != "DRAFT":
        return MSG_NOT_DRAFT
    if not employee_active:
        return MSG_EMPLOYEE_INACTIVE
    if kind == "FIXED" and end is not None and end < today:
        return MSG_CONTRACT_OVER
    return ""


def end_problem(allowed: bool, status: str, start: date, ended_on: Optional[date]) -> str:
    if not allowed:
        return MSG_PERMISSION
    if status != "ACTIVE":
        return MSG_NOT_ACTIVE
    if ended_on is None:
        return MSG_END_DATE
    return MSG_END_BEFORE if ended_on < start else ""


def renewal_end(old_start: date, new_start: date) -> date:
    """The day the contract active before a renewal ends: the day before the new start, never before its own start."""
    return max(old_start, new_start - timedelta(days=1))


# ------------------------------------------------------------------ attendance
def time_ok(text: Optional[str]) -> bool:
    """HrTimeOk: hh:mm, 00:00 to 23:59."""
    t = (text or "").strip()
    if len(t) != 5 or t[2] != ":" or not (t[:2] + t[3:]).isdigit():
        return False
    return int(t[:2]) <= 23 and int(t[3:]) <= 59


def time_on(day: date, text: str) -> datetime:
    return datetime(day.year, day.month, day.day, int(text[:2]), int(text[3:]))


def minutes(a: datetime, b: datetime) -> int:
    """HrMinutes: whole minutes from a to b (whole seconds / 60), 0 when b is not after a."""
    return 0 if b <= a else int((b - a).total_seconds()) // 60


def day_figures(work_day: date, check_in: Optional[datetime], check_out: Optional[datetime], start: str, end: str,
                grace: int) -> Tuple[int, int, int, int]:
    """(worked, late, early, overtime) of a present day."""
    if check_in is None:
        return 0, 0, 0, 0
    s, e = time_on(work_day, start), time_on(work_day, end)
    late = minutes(s, check_in)
    if late <= grace:
        late = 0
    if check_out is None:
        return 0, late, 0, 0
    return minutes(check_in, check_out), late, minutes(check_out, e), minutes(e, check_out)


def attendance_problem(allowed: bool, employee_ok: bool, work_day: Optional[date], status: str,
                       check_in: Optional[datetime], check_out: Optional[datetime]) -> str:
    if not allowed:
        return MSG_PERMISSION
    if not employee_ok:
        return MSG_EMPLOYEE
    if work_day is None:
        return MSG_WORK_DATE
    if status not in DAY_STATUSES:
        return MSG_DAY_STATUS
    if status == "PRESENT":
        if check_in is None:
            return MSG_CHECK_IN
        if check_out is not None and (check_out <= check_in or check_out - check_in > timedelta(hours=24)):
            return MSG_CHECK_OUT
    return ""


def check_in_problem(self_on: bool, employee_ok: bool, has_today: bool) -> str:
    if not self_on:
        return MSG_SELF_OFF
    if not employee_ok:
        return MSG_EMPLOYEE
    return MSG_IN_DONE if has_today else ""


def check_out_problem(self_on: bool, employee_ok: bool, checked_in: bool, checked_out: bool) -> str:
    if not self_on:
        return MSG_SELF_OFF
    if not employee_ok:
        return MSG_EMPLOYEE
    if not checked_in:
        return MSG_NO_IN
    return MSG_OUT_DONE if checked_out else ""


def settings_problem(allowed: bool, start: str, end: str, grace, alert) -> str:
    if not allowed:
        return MSG_PERMISSION
    if not time_ok(start) or not time_ok(end):
        return MSG_TIME_FORMAT
    if end <= start:
        return MSG_WORK_END
    if grace is None or not 0 <= int(grace) <= 240:
        return MSG_GRACE
    if alert is None or not 0 <= int(alert) <= 365:
        return MSG_ALERT_DAYS
    return ""
