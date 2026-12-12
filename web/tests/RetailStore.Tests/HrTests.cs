using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modHR (module 14 of docs/69, docs/124): the case of TestHR - an iqama near its expiry, a fixed-term contract that
/// cannot be activated once over, then activated (its pay goes to the employee), renewed by an open contract (the first ends the
/// day before), ended; days of attendance with their minutes, the self check-in and check-out once a day - with the messages of
/// Access in their order.</summary>
public class HrTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public HrService Hr => new(Db, Db.Permissions);
        public int Emp;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var e = new Employees { EmployeeName = "TEST موظف", Username = "test_hr_emp", RoleID = 3, IsActive = true };
            db.Add(e);
            db.SaveChanges();
            Emp = e.EmployeeID;
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_rules_are_those_of_the_python_mirror()
    {
        Assert.True(HrService.TimeOk("08:30") && HrService.TimeOk("23:59"));
        Assert.False(HrService.TimeOk("24:00") || HrService.TimeOk("8:30") || HrService.TimeOk("08:60") || HrService.TimeOk(null));
        var d = new DateTime(2026, 3, 10);
        Assert.Equal(20, HrService.Minutes(d.AddHours(8), d.AddHours(8).AddMinutes(20).AddSeconds(59.9)));
        Assert.Equal(0, HrService.Minutes(d.AddHours(9), d.AddHours(8)));
        Assert.Equal((490, 20, 30, 0), HrService.DayFigures(d, d.AddHours(8).AddMinutes(20), d.AddHours(16.5), "08:00", "17:00", 15));
        Assert.Equal((590, 0, 0, 60), HrService.DayFigures(d, d.AddHours(8).AddMinutes(10), d.AddHours(18), "08:00", "17:00", 15));
        Assert.Equal((0, 16, 0, 0), HrService.DayFigures(d, d.AddHours(8).AddMinutes(16), null, "08:00", "17:00", 15));
        Assert.Equal(new DateTime(2026, 5, 31), HrService.RenewalEnd(new DateTime(2026, 1, 1), new DateTime(2026, 6, 1)));
        Assert.Equal(new DateTime(2026, 6, 1), HrService.RenewalEnd(new DateTime(2026, 6, 1), new DateTime(2026, 6, 1)));
        Assert.Equal("NEAR", HrService.DocState(d.AddDays(30), d, 30));
        Assert.Equal("OK", HrService.DocState(d.AddDays(31), d, 30));
        Assert.Equal("EXPIRED", HrService.DocState(d.AddDays(-1), d, 30));
        Assert.Equal("NONE", HrService.DocState(null, d, 30));
    }

    [Fact]
    public async Task Documents_and_contracts_follow_access()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        var today = DateTime.Today;
        Assert.Equal("اختر الموظف.", (await s.Hr.SaveDocumentAsync(a, 0, new EmployeeDocRequest(0, "IQAMA", "1", null, null))).Message);
        Assert.Equal("اختر نوع الوثيقة.", (await s.Hr.SaveDocumentAsync(a, 0, new EmployeeDocRequest(s.Emp, "VISA", "1", null, null))).Message);
        Assert.Equal("اكتب رقم الوثيقة.", (await s.Hr.SaveDocumentAsync(a, 0, new EmployeeDocRequest(s.Emp, "IQAMA", " ", null, null))).Message);
        Assert.Equal("تاريخ الانتهاء بعد تاريخ الإصدار.",
                     (await s.Hr.SaveDocumentAsync(a, 0, new EmployeeDocRequest(s.Emp, "IQAMA", "2400", today, today.AddDays(-1)))).Message);
        var doc = await s.Hr.SaveDocumentAsync(a, 0, new EmployeeDocRequest(s.Emp, "IQAMA", "2400", today.AddDays(-300), today.AddDays(10), "الرياض"));
        Assert.Equal(SaveStatus.Saved, doc.Status);
        Assert.Equal("هذه الوثيقة مسجلة للموظف من قبل.",
                     (await s.Hr.SaveDocumentAsync(a, 0, new EmployeeDocRequest(s.Emp, "IQAMA", "2400", null, null))).Message);
        Assert.Equal("NEAR", (await s.Hr.DocumentsAsync(s.Emp)).Single().ExpiryState);
        Assert.Contains(await s.Hr.ExpiringAsync(), r => r.ItemKind == "DOC" && r.ItemNumber == "2400" && r.DaysLeft == 10);

        Assert.Equal("العقد محدد المدة: اكتب تاريخ نهايته بعد بدايته.",
                     (await s.Hr.SaveContractAsync(a, 0, new ContractRequest(s.Emp, "FIXED", today, null, 90, null, 1000, 0, 0, 0))).Message);
        Assert.Equal("فترة التجربة من 0 إلى 365 يومًا.",
                     (await s.Hr.SaveContractAsync(a, 0, new ContractRequest(s.Emp, "OPEN", today, null, 400, null, 1000, 0, 0, 0))).Message);
        Assert.Equal("مبالغ الراتب والبدلات لا تكون سالبة.",
                     (await s.Hr.SaveContractAsync(a, 0, new ContractRequest(s.Emp, "OPEN", today, null, 0, null, -1, 0, 0, 0))).Message);
        var c1 = await s.Hr.SaveContractAsync(a, 0, new ContractRequest(s.Emp, "FIXED", today.AddDays(-400), today.AddDays(-40), 90, "بائع",
                                                                        3000, 750, 300, 0));
        Assert.StartsWith("HRC-", c1.Number);
        Assert.Equal("انتهت مدة العقد، فلا يُفعَّل.", (await s.Hr.ActivateAsync(a, c1.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Hr.SaveContractAsync(a, c1.Id, new ContractRequest(s.Emp, "FIXED", today.AddDays(-400),
                                                                                                    today.AddDays(20), 90, "بائع", 3000, 750, 300, 0))).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Hr.ActivateAsync(a, c1.Id)).Status);
        await using (var db = s.Db.CreateDbContext())
        {
            var e = await db.Employees.SingleAsync(x => x.EmployeeID == s.Emp);
            Assert.Equal((3000m, 750m, 300m, "بائع", today.AddDays(-400)), (e.BasicSalary, e.HousingAllowance, e.TransportAllowance, e.JobTitle, e.HireDate!.Value));
        }
        Assert.Equal("العقد غير موجود أو ليس مسودة.", (await s.Hr.ActivateAsync(a, c1.Id)).Message);
        Assert.Contains(await s.Hr.ExpiringAsync(), r => r.ItemKind == "CONTRACT" && r.DaysLeft == 20);

        var c2 = await s.Hr.SaveContractAsync(a, 0, new ContractRequest(s.Emp, "OPEN", today.AddDays(21), null, 0, null, 3500, 875, 300, 0));
        Assert.Equal(SaveStatus.Saved, (await s.Hr.ActivateAsync(a, c2.Id)).Status);
        var list = await s.Hr.ContractsAsync(s.Emp);
        var old = list.Single(c => c.ContractID == c1.Id);
        Assert.Equal(("ENDED", today.AddDays(20), "تجديد بالعقد " + c2.Number), (old.Status, old.EndedOn!.Value, old.EndReason!));
        Assert.Equal("يُحذف العقد المسودة فقط.", (await s.Hr.DeleteContractAsync(a, c2.Id)).Message);
        Assert.Equal("تاريخ الإنهاء لا يكون قبل بداية العقد.", (await s.Hr.EndAsync(a, c2.Id, today, null)).Message);
        Assert.Equal("اكتب تاريخ إنهاء العقد.", (await s.Hr.EndAsync(a, c2.Id, null, null)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Hr.EndAsync(a, c2.Id, today.AddDays(30), "استقالة")).Status);
        Assert.Equal("العقد ليس ساريًا.", (await s.Hr.EndAsync(a, c2.Id, today.AddDays(31), null)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Hr.DeleteDocumentAsync(a, doc.Id)).Status);
        await using var check = s.Db.CreateDbContext();
        Assert.True(await check.AuditLog.AnyAsync(l => l.ActionType == "HR_CONTRACT_END"));
        Assert.True(await check.AuditLog.AnyAsync(l => l.ActionType == "HR_DOC_DELETE"));
    }

    [Fact]
    public async Task Attendance_counts_its_minutes_and_the_self_check_in_happens_once_a_day()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        var d = DateTime.Today.AddDays(-1);
        Assert.Equal("اكتب اليوم.", (await s.Hr.SaveAttendanceAsync(a, new AttendanceRequest(s.Emp, null, "PRESENT", null, null))).Message);
        Assert.Equal("اختر حالة اليوم (حاضر، غائب، إجازة).", (await s.Hr.SaveAttendanceAsync(a, new AttendanceRequest(s.Emp, d, "SICK", null, null))).Message);
        Assert.Equal("اكتب وقت الحضور.", (await s.Hr.SaveAttendanceAsync(a, new AttendanceRequest(s.Emp, d, "PRESENT", null, null))).Message);
        Assert.Equal("وقت الانصراف بعد وقت الحضور، وخلال 24 ساعة منه.",
                     (await s.Hr.SaveAttendanceAsync(a, new AttendanceRequest(s.Emp, d, "PRESENT", d.AddHours(17), d.AddHours(8)))).Message);
        var day = await s.Hr.SaveAttendanceAsync(a, new AttendanceRequest(s.Emp, d, "PRESENT", d.AddHours(8).AddMinutes(20), d.AddHours(16.5)));
        var row = (await s.Hr.AttendanceAsync(s.Emp, d, d)).Single();
        Assert.Equal((490, 20, 30, 0, "MANUAL"), (row.WorkedMinutes, row.LateMinutes, row.EarlyMinutes, row.OvertimeMinutes, row.Source));
        var again = await s.Hr.SaveAttendanceAsync(a, new AttendanceRequest(s.Emp, d, "ABSENT", null, null));
        Assert.Equal(day.Id, again.Id);                                                     // one row per employee and day
        Assert.Equal(0, (await s.Hr.AttendanceAsync(s.Emp, d, d)).Single().WorkedMinutes);

        Assert.Equal("نهاية الدوام بعد بدايته.", (await s.Hr.SaveSettingsAsync(a, new HrSettingsRequest("17:00", "08:00", 15, 30, true))).Message);
        Assert.Equal("الوقت بالصيغة ساعة:دقيقة، مثل 08:30.", (await s.Hr.SaveSettingsAsync(a, new HrSettingsRequest("8:00", "17:00", 15, 30, true))).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Hr.SaveSettingsAsync(a, new HrSettingsRequest("08:00", "17:00", 15, 30, false))).Status);
        var me = new ActingUser(s.Emp, "TEST");
        Assert.Equal("تسجيل الحضور الذاتي غير مفعّل؛ يسجّله مسؤول الموارد البشرية.", (await s.Hr.CheckInAsync(me)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Hr.SaveSettingsAsync(a, new HrSettingsRequest("08:00", "17:00", 15, 30, true))).Status);
        Assert.Equal("لم يُسجَّل حضورك اليوم.", (await s.Hr.CheckOutAsync(me)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Hr.CheckInAsync(me)).Status);
        Assert.Equal("سُجِّل حضورك اليوم من قبل.", (await s.Hr.CheckInAsync(me)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Hr.CheckOutAsync(me)).Status);
        Assert.Equal("سُجِّل انصرافك اليوم من قبل.", (await s.Hr.CheckOutAsync(me)).Message);
        var today = await s.Hr.TodayAsync(s.Emp);
        Assert.Equal(("SELF", true), (today!.Source, today.CheckOut is not null));
        Assert.Equal(SaveStatus.Saved, (await s.Hr.DeleteAttendanceAsync(a, today.AttendanceID)).Status);
        Assert.Equal((1, 0, 0), (HrService.Totals(await s.Hr.AttendanceAsync(s.Emp, null, null)) is var t ? (t.Absent, t.Present, t.Leave) : default));
    }
}
