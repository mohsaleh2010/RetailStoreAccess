using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;

namespace RetailStore.Data.Services;

/// <summary>A document of an employee as typed on the screen.</summary>
public sealed record EmployeeDocRequest(int EmployeeID, string? DocType, string? DocNumber, DateTime? IssueDate, DateTime? ExpiryDate,
                                        string? IssuePlace = null, string? Notes = null);

/// <summary>A contract as typed on the screen (a new draft or a draft changed).</summary>
public sealed record ContractRequest(int EmployeeID, string? ContractType, DateTime? StartDate, DateTime? EndDate, int ProbationDays,
                                     string? JobTitle, decimal BasicSalary, decimal HousingAllowance, decimal TransportAllowance,
                                     decimal OtherAllowance, string? Notes = null);

/// <summary>A day of attendance as typed on the screen (the times are full date and time).</summary>
public sealed record AttendanceRequest(int EmployeeID, DateTime? WorkDate, string? Status, DateTime? CheckIn, DateTime? CheckOut,
                                       string? Notes = null);

/// <summary>The working day and the alert of the settings.</summary>
public sealed record HrSettingsRequest(string? WorkStart, string? WorkEnd, int GraceMinutes, int AlertDays, bool SelfAttendance);

public sealed record HrEmployeeRow(int EmployeeID, string EmployeeName, string? JobTitle, DateTime? HireDate, decimal BasicSalary);

/// <summary>A row of EmployeeDocQuery: ExpiryState NONE / EXPIRED / NEAR / OK.</summary>
public sealed record EmployeeDocRow(int DocumentID, int EmployeeID, string EmployeeName, string DocType, string DocNumber, DateTime? IssueDate,
                                    DateTime? ExpiryDate, string? IssuePlace, string? Notes, int? DaysLeft, string ExpiryState);

/// <summary>A row of ContractListQuery.</summary>
public sealed record ContractRow(int ContractID, string ContractNumber, int EmployeeID, string EmployeeName, string ContractType,
                                 DateTime StartDate, DateTime? EndDate, int ProbationDays, DateTime ProbationEnd, string? JobTitle,
                                 decimal BasicSalary, decimal HousingAllowance, decimal TransportAllowance, decimal OtherAllowance,
                                 decimal TotalSalary, string Status, DateTime? ActivatedAt, DateTime? EndedOn, string? EndReason,
                                 string? Notes, int? DaysLeft);

/// <summary>A row of HrExpiringQuery: ItemKind DOC / CONTRACT / PROBATION, DueState EXPIRED / NEAR.</summary>
public sealed record HrExpiringRow(int EmployeeID, string EmployeeName, string ItemKind, string ItemName, string ItemNumber, DateTime DueDate,
                                   int DaysLeft, string DueState);

/// <summary>A row of AttendanceListQuery.</summary>
public sealed record AttendanceRow(int AttendanceID, int EmployeeID, string EmployeeName, DateTime WorkDate, string Status, DateTime? CheckIn,
                                   DateTime? CheckOut, int WorkedMinutes, int LateMinutes, int EarlyMinutes, int OvertimeMinutes,
                                   string Source, string? Notes);

/// <summary>The figures of a period (the line of frmAttendance).</summary>
public sealed record AttendanceTotals(int Present, int Absent, int Leave, int Late, int Overtime);

/// <summary>Human resources (modHR, docs/124, module 14 of docs/69) on the web: the same checks, their order and their Arabic
/// messages, the same rows. The documents of an employee with their expiry (EmployeeDocQuery, HrExpiringQuery); the contracts:
/// DRAFT -> active (the contract active before ends the day before, its pay goes to Employees) -> ENDED; attendance: one row per
/// employee and day with its minutes counted on whole seconds against the working day of the settings; every user checks
/// himself in and out while Settings.HrSelfAttendance is on.</summary>
public sealed class HrService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string HrForm = "frmHR";
    public const string AttendanceForm = "frmAttendance";
    public const string MyAttendanceForm = "frmMyAttendance";
    public static readonly string[] DocTypes = ["IQAMA", "NATIONAL_ID", "PASSPORT", "WORK_PERMIT", "HEALTH_CARD", "DRIVING", "OTHER"];
    private const string NoPermission = "ليست لديك صلاحية الموارد البشرية.";
    private const string NotDraft = "العقد غير موجود أو ليس مسودة.";

    public Task<string> OpenProblemAsync(int employeeId, string form = HrForm) => permissions.OpenProblemAsync(employeeId, form);

    private Task<bool> AllowedAsync(int employeeId) => permissions.HasPermissionAsync(employeeId, "HR");

    // ------------------------------------------------------------------ the rules

    /// <summary>modHR.HrTimeOk: hh:mm from 00:00 to 23:59.</summary>
    public static bool TimeOk(string? t)
    {
        string s = (t ?? "").Trim();
        return s.Length == 5 && char.IsAsciiDigit(s[0]) && char.IsAsciiDigit(s[1]) && s[2] == ':' && char.IsAsciiDigit(s[3])
               && char.IsAsciiDigit(s[4]) && int.Parse(s[..2], CultureInfo.InvariantCulture) <= 23
               && int.Parse(s[3..], CultureInfo.InvariantCulture) <= 59;
    }

    /// <summary>modHR.HrTimeOn: the time hh:mm on a day.</summary>
    public static DateTime TimeOn(DateTime day, string t)
    {
        string s = t.Trim();
        return day.Date.AddHours(int.Parse(s[..2], CultureInfo.InvariantCulture)).AddMinutes(int.Parse(s[3..], CultureInfo.InvariantCulture));
    }

    /// <summary>modHR.HrMinutes: whole minutes counted on whole seconds; 0 when the second time is not after the first.</summary>
    public static int Minutes(DateTime from, DateTime to)
    {
        if (to <= from)
        {
            return 0;
        }
        long seconds = (long)(TrimSeconds(to) - TrimSeconds(from)).TotalSeconds;
        return (int)(seconds / 60);
    }

    private static DateTime TrimSeconds(DateTime d) => new(d.Ticks - d.Ticks % TimeSpan.TicksPerSecond, d.Kind);

    /// <summary>modHR.HrDayFigures: worked, late (0 within the grace), early leave and overtime minutes of a present day.</summary>
    public static (int Worked, int Late, int Early, int Overtime) DayFigures(DateTime day, DateTime? checkIn, DateTime? checkOut,
                                                                             string workStart, string workEnd, int grace)
    {
        if (checkIn is null)
        {
            return (0, 0, 0, 0);
        }
        DateTime dayStart = TimeOn(day, TimeOk(workStart) ? workStart : "08:00"), dayEnd = TimeOn(day, TimeOk(workEnd) ? workEnd : "17:00");
        int late = Minutes(dayStart, checkIn.Value);
        if (late <= grace)
        {
            late = 0;
        }
        if (checkOut is null)
        {
            return (0, late, 0, 0);
        }
        return (Minutes(checkIn.Value, checkOut.Value), late, Minutes(checkOut.Value, dayEnd), Minutes(dayEnd, checkOut.Value));
    }

    /// <summary>modHR.HrRenewalEnd: the day before the new start, never before the old start.</summary>
    public static DateTime RenewalEnd(DateTime oldStart, DateTime newStart)
    {
        DateTime d = newStart.Date.AddDays(-1);
        return d < oldStart.Date ? oldStart.Date : d;
    }

    /// <summary>The state of a document (qryEmployeeDocState).</summary>
    public static string DocState(DateTime? expiry, DateTime today, int alertDays)
    {
        if (expiry is null)
        {
            return "NONE";
        }
        int left = (expiry.Value.Date - today.Date).Days;
        return left < 0 ? "EXPIRED" : left <= alertDays ? "NEAR" : "OK";
    }

    private static string? Text(string? s, int n)
    {
        string t = (s ?? "").Trim();
        return t.Length == 0 ? null : t.Length > n ? t[..n] : t;
    }

    private static Task<bool> EmployeeOkAsync(RetailDbContext db, int employeeId) => db.Employees.AnyAsync(e => e.EmployeeID == employeeId);

    private static Task<bool> ActiveEmployeeAsync(RetailDbContext db, int employeeId) =>
        db.Employees.AnyAsync(e => e.IsActive && e.EmployeeID == employeeId);

    private static List<AuditChange> Changes(List<(string Field, string Caption, object? Value)> before,
                                             List<(string Field, string Caption, object? Value)> after) =>
        before.Zip(after).Where(x => !Audit.SameValue(x.First.Value, x.Second.Value))
              .Select(x => new AuditChange(x.First.Field, x.First.Caption, Audit.ValueText(x.First.Value), Audit.ValueText(x.Second.Value)))
              .ToList();

    private static async Task DeletedAsync(RetailDbContext db, ActingUser user, string action, string table, int id,
                                           List<(string Field, string Caption, object? Value)> snapshot)
    {
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList();
        await Audit.WriteAsync(db, user, action, table, id.ToString(CultureInfo.InvariantCulture),
                               Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
    }

    // ------------------------------------------------------------------ reading

    /// <summary>The active employees, the programmer aside (the combo of frmHR / frmAttendance).</summary>
    public async Task<List<HrEmployeeRow>> EmployeesAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.Employees.AsNoTracking().Where(e => e.IsActive && !e.IsDeveloper).OrderBy(e => e.EmployeeName)
                       .Select(e => new HrEmployeeRow(e.EmployeeID, e.EmployeeName, e.JobTitle, e.HireDate, e.BasicSalary)).ToListAsync();
    }

    public async Task<Settings> SettingsAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await SettingsReader.ReadAsync(db);
    }

    /// <summary>EmployeeDocQuery (one employee, or all for 0), by expiry.</summary>
    public async Task<List<EmployeeDocRow>> DocumentsAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        int alert = (await SettingsReader.ReadAsync(db)).HrAlertDays;
        var rows = await (from d in db.EmployeeDocuments
                          join e in db.Employees on d.EmployeeID equals e.EmployeeID
                          where employeeId == 0 || d.EmployeeID == employeeId
                          select new { d, e.EmployeeName }).AsNoTracking().ToListAsync();
        DateTime today = DateTime.Today;
        return rows.OrderBy(r => r.d.ExpiryDate ?? DateTime.MaxValue)
                   .Select(r => new EmployeeDocRow(r.d.DocumentID, r.d.EmployeeID, r.EmployeeName, r.d.DocType, r.d.DocNumber, r.d.IssueDate,
                                                   r.d.ExpiryDate, r.d.IssuePlace, r.d.Notes,
                                                   r.d.ExpiryDate is null ? null : (r.d.ExpiryDate.Value.Date - today).Days,
                                                   DocState(r.d.ExpiryDate, today, alert))).ToList();
    }

    /// <summary>ContractListQuery (one employee, or all for 0), the newest first.</summary>
    public async Task<List<ContractRow>> ContractsAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await (from c in db.EmployeeContracts
                          join e in db.Employees on c.EmployeeID equals e.EmployeeID
                          where employeeId == 0 || c.EmployeeID == employeeId
                          orderby c.ContractID descending
                          select new { c, e.EmployeeName }).AsNoTracking().ToListAsync();
        DateTime today = DateTime.Today;
        return rows.Select(r => new ContractRow(r.c.ContractID, r.c.ContractNumber, r.c.EmployeeID, r.EmployeeName, r.c.ContractType,
                                                r.c.StartDate, r.c.EndDate, r.c.ProbationDays, r.c.StartDate.Date.AddDays(r.c.ProbationDays),
                                                r.c.JobTitle, r.c.BasicSalary, r.c.HousingAllowance, r.c.TransportAllowance, r.c.OtherAllowance,
                                                r.c.BasicSalary + r.c.HousingAllowance + r.c.TransportAllowance + r.c.OtherAllowance,
                                                r.c.Status, r.c.ActivatedAt, r.c.EndedOn, r.c.EndReason, r.c.Notes,
                                                r.c.EndDate is null ? null : (r.c.EndDate.Value.Date - today).Days)).ToList();
    }

    /// <summary>HrExpiringQuery: the documents expired or near of the active employees, the active fixed-term contracts that end
    /// within the alert days (or ended) and the probations that end within them; by due date.</summary>
    public async Task<List<HrExpiringRow>> ExpiringAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        int alert = (await SettingsReader.ReadAsync(db)).HrAlertDays;
        DateTime today = DateTime.Today;
        var list = new List<HrExpiringRow>();
        var docs = await (from d in db.EmployeeDocuments
                          join e in db.Employees on d.EmployeeID equals e.EmployeeID
                          where e.IsActive && d.ExpiryDate != null
                          select new { d, e.EmployeeName }).AsNoTracking().ToListAsync();
        foreach (var r in docs)
        {
            string state = DocState(r.d.ExpiryDate, today, alert);
            if (state is "EXPIRED" or "NEAR")
            {
                list.Add(new HrExpiringRow(r.d.EmployeeID, r.EmployeeName, "DOC", r.d.DocType, r.d.DocNumber, r.d.ExpiryDate!.Value.Date,
                                           (r.d.ExpiryDate.Value.Date - today).Days, state));
            }
        }
        var contracts = await (from c in db.EmployeeContracts
                               join e in db.Employees on c.EmployeeID equals e.EmployeeID
                               where c.Status == "ACTIVE" && e.IsActive
                               select new { c, e.EmployeeName }).AsNoTracking().ToListAsync();
        foreach (var r in contracts)
        {
            if (r.c.ContractType == "FIXED" && r.c.EndDate is not null && (r.c.EndDate.Value.Date - today).Days <= alert)
            {
                int left = (r.c.EndDate.Value.Date - today).Days;
                list.Add(new HrExpiringRow(r.c.EmployeeID, r.EmployeeName, "CONTRACT", r.c.ContractType, r.c.ContractNumber, r.c.EndDate.Value.Date,
                                           left, left < 0 ? "EXPIRED" : "NEAR"));
            }
            DateTime probation = r.c.StartDate.Date.AddDays(r.c.ProbationDays);
            int pLeft = (probation - today).Days;
            if (r.c.ProbationDays > 0 && pLeft >= 0 && pLeft <= alert)
            {
                list.Add(new HrExpiringRow(r.c.EmployeeID, r.EmployeeName, "PROBATION", r.c.ContractType, r.c.ContractNumber, probation,
                                           pLeft, "NEAR"));
            }
        }
        return list.OrderBy(r => r.DueDate).ThenBy(r => r.EmployeeName, StringComparer.Ordinal).ToList();
    }

    /// <summary>AttendanceListQuery: one employee (0 = all), a period (each end optional), the newest day first.</summary>
    public async Task<List<AttendanceRow>> AttendanceAsync(int employeeId, DateTime? from, DateTime? to)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = from a in db.Attendance
                join e in db.Employees on a.EmployeeID equals e.EmployeeID
                select new { a, e.EmployeeName };
        if (employeeId > 0)
        {
            q = q.Where(x => x.a.EmployeeID == employeeId);
        }
        if (from is not null)
        {
            DateTime f = from.Value.Date;
            q = q.Where(x => x.a.WorkDate >= f);
        }
        if (to is not null)
        {
            DateTime t = to.Value.Date;
            q = q.Where(x => x.a.WorkDate <= t);
        }
        var rows = await q.AsNoTracking().ToListAsync();
        return rows.OrderByDescending(r => r.a.WorkDate).ThenBy(r => r.EmployeeName, StringComparer.Ordinal)
                   .Select(r => new AttendanceRow(r.a.AttendanceID, r.a.EmployeeID, r.EmployeeName, r.a.WorkDate, r.a.Status, r.a.CheckIn,
                                                  r.a.CheckOut, r.a.WorkedMinutes, r.a.LateMinutes, r.a.EarlyMinutes, r.a.OvertimeMinutes,
                                                  r.a.Source, r.a.Notes)).ToList();
    }

    /// <summary>The line under the list of frmAttendance (AttendanceRefresh).</summary>
    public static AttendanceTotals Totals(IReadOnlyCollection<AttendanceRow> rows) =>
        new(rows.Count(r => r.Status == "PRESENT"), rows.Count(r => r.Status == "ABSENT"), rows.Count(r => r.Status == "LEAVE"),
            rows.Sum(r => r.LateMinutes), rows.Sum(r => r.OvertimeMinutes));

    // ------------------------------------------------------------------ documents

    /// <summary>modHR.DocumentProblem.</summary>
    public async Task<string> DocumentProblemAsync(int employeeId, int documentId, EmployeeDocRequest req)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية الموارد البشرية.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await EmployeeOkAsync(db, req.EmployeeID))
        {
            return "اختر الموظف.";
        }
        if (!DocTypes.Contains(req.DocType ?? ""))
        {
            return "اختر نوع الوثيقة.";
        }
        string number = (req.DocNumber ?? "").Trim();
        if (number.Length == 0)
        {
            return "اكتب رقم الوثيقة.";
        }
        if (req.IssueDate is not null && req.ExpiryDate is not null && req.ExpiryDate.Value.Date <= req.IssueDate.Value.Date)
        {
            return "تاريخ الانتهاء بعد تاريخ الإصدار.";
        }
        if (await db.EmployeeDocuments.AnyAsync(d => d.EmployeeID == req.EmployeeID && d.DocType == req.DocType && d.DocNumber == number
                                                     && d.DocumentID != documentId))
        {
            return "هذه الوثيقة مسجلة للموظف من قبل.";
        }
        return "";
    }

    /// <summary>modHR.SaveEmployeeDocument: a new document (id 0) or one changed.</summary>
    public async Task<StockResult> SaveDocumentAsync(ActingUser user, int documentId, EmployeeDocRequest req)
    {
        string msg = await DocumentProblemAsync(user.EmployeeID, documentId, req);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = documentId > 0 ? await db.EmployeeDocuments.FirstOrDefaultAsync(x => x.DocumentID == documentId) : null;
        var before = d is null ? null : Audit.Snapshot("EmployeeDocuments", d);
        if (d is null)
        {
            d = new EmployeeDocuments();
            db.EmployeeDocuments.Add(d);
        }
        d.EmployeeID = req.EmployeeID;
        d.DocType = req.DocType!;
        d.DocNumber = Text(req.DocNumber, 30)!;
        d.IssueDate = req.IssueDate?.Date;
        d.ExpiryDate = req.ExpiryDate?.Date;
        d.IssuePlace = Text(req.IssuePlace, 50);
        d.Notes = Text(req.Notes, 255);
        await using var tx = await db.Database.BeginTransactionAsync();
        await db.SaveChangesAsync();
        if (before is null)
        {
            Audit.LogAction(db, user, "HR_DOC_ADD", "EmployeeDocuments", d.DocumentID.ToString(CultureInfo.InvariantCulture),
                            "Employee=" + req.EmployeeID + " " + req.DocType);
            await db.SaveChangesAsync();
        }
        else
        {
            await Audit.WriteAsync(db, user, "HR_DOC_EDIT", "EmployeeDocuments", d.DocumentID.ToString(CultureInfo.InvariantCulture),
                                   Audit.Label(Audit.Snapshot("EmployeeDocuments", d).Select(s => (s.Field, s.Value))),
                                   Changes(before, Audit.Snapshot("EmployeeDocuments", d)));
        }
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", d.DocumentID);
    }

    /// <summary>modHR.DeleteEmployeeDocument.</summary>
    public async Task<StockResult> DeleteDocumentAsync(ActingUser user, int documentId)
    {
        if (!await AllowedAsync(user.EmployeeID))
        {
            return StockResult.Refused(NoPermission);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.EmployeeDocuments.FirstOrDefaultAsync(x => x.DocumentID == documentId);
        if (d is null)
        {
            return new StockResult(SaveStatus.Saved, "", documentId);
        }
        var snapshot = Audit.Snapshot("EmployeeDocuments", d);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.EmployeeDocuments.Remove(d);
        await db.SaveChangesAsync();
        await DeletedAsync(db, user, "HR_DOC_DELETE", "EmployeeDocuments", documentId, snapshot);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", documentId);
    }

    // ------------------------------------------------------------------ contracts

    /// <summary>modHR.ContractProblem (+ NotDraft for a draft changed, as SaveContract).</summary>
    public async Task<string> ContractProblemAsync(int employeeId, ContractRequest req)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية الموارد البشرية.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await EmployeeOkAsync(db, req.EmployeeID))
        {
            return "اختر الموظف.";
        }
        if (req.ContractType is not ("FIXED" or "OPEN"))
        {
            return "اختر نوع العقد (محدد المدة أو غير محدد).";
        }
        if (req.StartDate is null)
        {
            return "اكتب تاريخ بداية العقد.";
        }
        if (req.ContractType == "FIXED" && (req.EndDate is null || req.EndDate.Value.Date <= req.StartDate.Value.Date))
        {
            return "العقد محدد المدة: اكتب تاريخ نهايته بعد بدايته.";
        }
        if (req.ProbationDays is < 0 or > 365)
        {
            return "فترة التجربة من 0 إلى 365 يومًا.";
        }
        if (req.BasicSalary < 0 || req.HousingAllowance < 0 || req.TransportAllowance < 0 || req.OtherAllowance < 0)
        {
            return "مبالغ الراتب والبدلات لا تكون سالبة.";
        }
        return "";
    }

    /// <summary>modHR.SaveContract: a new draft (id 0, HRC-) or a draft changed.</summary>
    public async Task<StockResult> SaveContractAsync(ActingUser user, int contractId, ContractRequest req)
    {
        string msg = await ContractProblemAsync(user.EmployeeID, req);
        await using var db = await factory.CreateDbContextAsync();
        EmployeeContracts? c = null;
        if (msg.Length == 0 && contractId > 0)
        {
            c = await db.EmployeeContracts.FirstOrDefaultAsync(x => x.ContractID == contractId);
            if (c is null || c.Status != "DRAFT")
            {
                msg = NotDraft;
            }
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        if (c is null)
        {
            c = new EmployeeContracts
            {
                ContractNumber = await NumberSequences.NextNumberAsync(db, "HR_CONTRACT"), Status = "DRAFT", RecordedBy = user.EmployeeID,
            };
            db.EmployeeContracts.Add(c);
        }
        c.EmployeeID = req.EmployeeID;
        c.ContractType = req.ContractType!;
        c.StartDate = req.StartDate!.Value.Date;
        c.EndDate = req.ContractType == "FIXED" ? req.EndDate?.Date : null;
        c.ProbationDays = (short)req.ProbationDays;
        c.JobTitle = Text(req.JobTitle, 50);
        c.BasicSalary = req.BasicSalary;
        c.HousingAllowance = req.HousingAllowance;
        c.TransportAllowance = req.TransportAllowance;
        c.OtherAllowance = req.OtherAllowance;
        c.Notes = Text(req.Notes, 255);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, contractId == 0 ? "HR_CONTRACT_NEW" : "HR_CONTRACT_EDIT", "EmployeeContracts",
                        c.ContractID.ToString(CultureInfo.InvariantCulture), "Employee=" + req.EmployeeID);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", c.ContractID, c.ContractNumber);
    }

    /// <summary>modHR.ActivateProblem.</summary>
    public async Task<string> ActivateProblemAsync(int employeeId, int contractId)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية الموارد البشرية.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.EmployeeContracts.AsNoTracking().FirstOrDefaultAsync(x => x.ContractID == contractId);
        if (c is null || c.Status != "DRAFT")
        {
            return "العقد غير موجود أو ليس مسودة.";
        }
        if (!await ActiveEmployeeAsync(db, c.EmployeeID))
        {
            return "الموظف غير نشط.";
        }
        if (c.ContractType == "FIXED" && c.EndDate is not null && c.EndDate.Value.Date < DateTime.Today)
        {
            return "انتهت مدة العقد، فلا يُفعَّل.";
        }
        return "";
    }

    /// <summary>modHR.ActivateContract: in one transaction the contract active before ends (a renewal) and the pay of this one
    /// goes to the employee (the job title when written, the hire date when empty).</summary>
    public async Task<StockResult> ActivateAsync(ActingUser user, int contractId)
    {
        string msg = await ActivateProblemAsync(user.EmployeeID, contractId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        await using var tx = await db.Database.BeginTransactionAsync();
        var c = await db.EmployeeContracts.FirstAsync(x => x.ContractID == contractId);
        foreach (var old in await db.EmployeeContracts.Where(x => x.Status == "ACTIVE" && x.EmployeeID == c.EmployeeID).ToListAsync())
        {
            old.Status = "ENDED";
            old.EndedOn = RenewalEnd(old.StartDate, c.StartDate);
            old.EndReason = Text("تجديد بالعقد " + c.ContractNumber, 100);
        }
        c.Status = "ACTIVE";
        c.ActivatedAt = DateTime.Now;
        var e = await db.Employees.FirstAsync(x => x.EmployeeID == c.EmployeeID);
        e.BasicSalary = c.BasicSalary;
        e.HousingAllowance = c.HousingAllowance;
        e.TransportAllowance = c.TransportAllowance;
        e.OtherAllowance = c.OtherAllowance;
        if (!string.IsNullOrEmpty(c.JobTitle))
        {
            e.JobTitle = c.JobTitle;
        }
        e.HireDate ??= c.StartDate;
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "HR_CONTRACT_ACTIVATE", "EmployeeContracts", c.ContractNumber, "Employee=" + c.EmployeeID);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", contractId, c.ContractNumber);
    }

    /// <summary>modHR.EndProblem.</summary>
    public async Task<string> EndProblemAsync(int employeeId, int contractId, DateTime? endedOn)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية الموارد البشرية.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.EmployeeContracts.AsNoTracking().FirstOrDefaultAsync(x => x.ContractID == contractId);
        if (c is null || c.Status != "ACTIVE")
        {
            return "العقد ليس ساريًا.";
        }
        if (endedOn is null)
        {
            return "اكتب تاريخ إنهاء العقد.";
        }
        if (endedOn.Value.Date < c.StartDate.Date)
        {
            return "تاريخ الإنهاء لا يكون قبل بداية العقد.";
        }
        return "";
    }

    /// <summary>modHR.EndContract (HR_CONTRACT_END with the fields that changed).</summary>
    public async Task<StockResult> EndAsync(ActingUser user, int contractId, DateTime? endedOn, string? reason)
    {
        string msg = await EndProblemAsync(user.EmployeeID, contractId, endedOn);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.EmployeeContracts.FirstAsync(x => x.ContractID == contractId);
        var before = Audit.Snapshot("EmployeeContracts", c);
        await using var tx = await db.Database.BeginTransactionAsync();
        c.Status = "ENDED";
        c.EndedOn = endedOn!.Value.Date;
        c.EndReason = Text(reason, 100);
        await db.SaveChangesAsync();
        var after = Audit.Snapshot("EmployeeContracts", c);
        await Audit.WriteAsync(db, user, "HR_CONTRACT_END", "EmployeeContracts", contractId.ToString(CultureInfo.InvariantCulture),
                               Audit.Label(after.Select(a => (a.Field, a.Value))), Changes(before, after));
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", contractId, c.ContractNumber);
    }

    /// <summary>modHR.DeleteContract: a draft only.</summary>
    public async Task<StockResult> DeleteContractAsync(ActingUser user, int contractId)
    {
        if (!await AllowedAsync(user.EmployeeID))
        {
            return StockResult.Refused("ليست لديك صلاحية الموارد البشرية.");
        }
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.EmployeeContracts.FirstOrDefaultAsync(x => x.ContractID == contractId);
        if (c is null || c.Status != "DRAFT")
        {
            return StockResult.Refused("يُحذف العقد المسودة فقط.");
        }
        var snapshot = Audit.Snapshot("EmployeeContracts", c);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.EmployeeContracts.Remove(c);
        await db.SaveChangesAsync();
        await DeletedAsync(db, user, "HR_CONTRACT_DELETE", "EmployeeContracts", contractId, snapshot);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", contractId);
    }

    // ------------------------------------------------------------------ attendance

    /// <summary>modHR.AttendanceProblem (with HrTimesProblem).</summary>
    public async Task<string> AttendanceProblemAsync(int employeeId, AttendanceRequest req)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية الموارد البشرية.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await EmployeeOkAsync(db, req.EmployeeID))
        {
            return "اختر الموظف.";
        }
        if (req.WorkDate is null)
        {
            return "اكتب اليوم.";
        }
        if (req.Status is not ("PRESENT" or "ABSENT" or "LEAVE"))
        {
            return "اختر حالة اليوم (حاضر، غائب، إجازة).";
        }
        if (req.Status == "PRESENT")
        {
            if (req.CheckIn is null)
            {
                return "اكتب وقت الحضور.";
            }
            if (req.CheckOut is not null && (req.CheckOut <= req.CheckIn || (req.CheckOut.Value - req.CheckIn.Value).TotalSeconds > 86400))
            {
                return "وقت الانصراف بعد وقت الحضور، وخلال 24 ساعة منه.";
            }
        }
        return "";
    }

    /// <summary>WriteAttendance: the day of the employee added or replaced, its minutes counted again.</summary>
    private static async Task<Attendance> WriteAsync(RetailDbContext db, int recordedBy, int employeeId, DateTime day, string status,
                                                     DateTime? checkIn, DateTime? checkOut, string? notes, string source)
    {
        var s = await SettingsReader.ReadAsync(db);
        DateTime d = day.Date;
        var a = await db.Attendance.FirstOrDefaultAsync(x => x.EmployeeID == employeeId && x.WorkDate == d);
        if (a is null)
        {
            a = new Attendance { EmployeeID = employeeId, WorkDate = d };
            db.Attendance.Add(a);
        }
        a.Status = status;
        var f = status == "PRESENT" ? DayFigures(d, checkIn, checkOut, s.HrWorkStart, s.HrWorkEnd, s.HrGraceMinutes) : (0, 0, 0, 0);
        a.CheckIn = status == "PRESENT" ? checkIn : null;
        a.CheckOut = status == "PRESENT" ? checkOut : null;
        a.WorkedMinutes = (short)f.Item1;
        a.LateMinutes = (short)f.Item2;
        a.EarlyMinutes = (short)f.Item3;
        a.OvertimeMinutes = (short)f.Item4;
        a.Source = source;
        a.Notes = Text(notes, 100);
        a.RecordedBy = recordedBy;
        await db.SaveChangesAsync();
        return a;
    }

    /// <summary>modHR.SaveAttendance (MANUAL).</summary>
    public async Task<StockResult> SaveAttendanceAsync(ActingUser user, AttendanceRequest req)
    {
        string msg = await AttendanceProblemAsync(user.EmployeeID, req);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        await using var tx = await db.Database.BeginTransactionAsync();
        var a = await WriteAsync(db, user.EmployeeID, req.EmployeeID, req.WorkDate!.Value, req.Status!, req.CheckIn, req.CheckOut, req.Notes, "MANUAL");
        Audit.LogAction(db, user, "HR_ATTENDANCE", "Attendance", a.AttendanceID.ToString(CultureInfo.InvariantCulture),
                        "Employee=" + req.EmployeeID + " " + req.Status);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", a.AttendanceID);
    }

    /// <summary>modHR.DeleteAttendance.</summary>
    public async Task<StockResult> DeleteAttendanceAsync(ActingUser user, int attendanceId)
    {
        if (!await AllowedAsync(user.EmployeeID))
        {
            return StockResult.Refused(NoPermission);
        }
        await using var db = await factory.CreateDbContextAsync();
        var a = await db.Attendance.FirstOrDefaultAsync(x => x.AttendanceID == attendanceId);
        if (a is null)
        {
            return new StockResult(SaveStatus.Saved, "", attendanceId);
        }
        var snapshot = Audit.Snapshot("Attendance", a);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.Attendance.Remove(a);
        await db.SaveChangesAsync();
        await DeletedAsync(db, user, "HR_ATTENDANCE_DELETE", "Attendance", attendanceId, snapshot);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", attendanceId);
    }

    /// <summary>The day of an employee today (frmMyAttendance).</summary>
    public async Task<Attendance?> TodayAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        DateTime today = DateTime.Today;
        return await db.Attendance.AsNoTracking().FirstOrDefaultAsync(x => x.EmployeeID == employeeId && x.WorkDate == today);
    }

    /// <summary>modHR.CheckInProblem.</summary>
    public async Task<string> CheckInProblemAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (!(await SettingsReader.ReadAsync(db)).HrSelfAttendance)
        {
            return "تسجيل الحضور الذاتي غير مفعّل؛ يسجّله مسؤول الموارد البشرية.";
        }
        if (!await ActiveEmployeeAsync(db, employeeId))
        {
            return "اختر الموظف.";
        }
        DateTime today = DateTime.Today;
        if (await db.Attendance.AnyAsync(x => x.EmployeeID == employeeId && x.WorkDate == today))
        {
            return "سُجِّل حضورك اليوم من قبل.";
        }
        return "";
    }

    /// <summary>modHR.CheckInNow: the user himself, now (SELF).</summary>
    public async Task<StockResult> CheckInAsync(ActingUser user)
    {
        string msg = await CheckInProblemAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var a = await WriteAsync(db, user.EmployeeID, user.EmployeeID, DateTime.Today, "PRESENT", DateTime.Now, null, null, "SELF");
        Audit.LogAction(db, user, "HR_CHECK_IN", "Attendance", a.AttendanceID.ToString(CultureInfo.InvariantCulture), "Employee=" + user.EmployeeID);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", a.AttendanceID);
    }

    /// <summary>modHR.CheckOutProblem.</summary>
    public async Task<string> CheckOutProblemAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (!(await SettingsReader.ReadAsync(db)).HrSelfAttendance)
        {
            return "تسجيل الحضور الذاتي غير مفعّل؛ يسجّله مسؤول الموارد البشرية.";
        }
        if (!await ActiveEmployeeAsync(db, employeeId))
        {
            return "اختر الموظف.";
        }
        DateTime today = DateTime.Today;
        var a = await db.Attendance.AsNoTracking().FirstOrDefaultAsync(x => x.EmployeeID == employeeId && x.WorkDate == today);
        if (a?.CheckIn is null)
        {
            return "لم يُسجَّل حضورك اليوم.";
        }
        if (a.CheckOut is not null)
        {
            return "سُجِّل انصرافك اليوم من قبل.";
        }
        return "";
    }

    /// <summary>modHR.CheckOutNow: the minutes of the day counted again.</summary>
    public async Task<StockResult> CheckOutAsync(ActingUser user)
    {
        string msg = await CheckOutProblemAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        DateTime today = DateTime.Today;
        var old = await db.Attendance.AsNoTracking().FirstAsync(x => x.EmployeeID == user.EmployeeID && x.WorkDate == today);
        var a = await WriteAsync(db, user.EmployeeID, user.EmployeeID, today, "PRESENT", old.CheckIn, DateTime.Now, old.Notes, old.Source);
        Audit.LogAction(db, user, "HR_CHECK_OUT", "Attendance", a.AttendanceID.ToString(CultureInfo.InvariantCulture), "Employee=" + user.EmployeeID);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", a.AttendanceID);
    }

    // ------------------------------------------------------------------ settings

    /// <summary>modHR.HrSettingsProblem.</summary>
    public async Task<string> SettingsProblemAsync(int employeeId, HrSettingsRequest req)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية الموارد البشرية.";
        }
        if (!TimeOk(req.WorkStart) || !TimeOk(req.WorkEnd))
        {
            return "الوقت بالصيغة ساعة:دقيقة، مثل 08:30.";
        }
        if (string.CompareOrdinal(req.WorkEnd!.Trim(), req.WorkStart!.Trim()) <= 0)
        {
            return "نهاية الدوام بعد بدايته.";
        }
        if (req.GraceMinutes is < 0 or > 240)
        {
            return "سماح التأخير من 0 إلى 240 دقيقة.";
        }
        if (req.AlertDays is < 0 or > 365)
        {
            return "أيام التنبيه من 0 إلى 365 يومًا.";
        }
        return "";
    }

    /// <summary>modHR.SaveHrSettings (HR_SETTINGS with the fields that changed).</summary>
    public async Task<StockResult> SaveSettingsAsync(ActingUser user, HrSettingsRequest req)
    {
        string msg = await SettingsProblemAsync(user.EmployeeID, req);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.FirstAsync(x => x.SettingID == 1);
        var before = Audit.Snapshot("Settings", s);
        await using var tx = await db.Database.BeginTransactionAsync();
        s.HrWorkStart = req.WorkStart!.Trim();
        s.HrWorkEnd = req.WorkEnd!.Trim();
        s.HrGraceMinutes = (short)req.GraceMinutes;
        s.HrAlertDays = (short)req.AlertDays;
        s.HrSelfAttendance = req.SelfAttendance;
        await db.SaveChangesAsync();
        var after = Audit.Snapshot("Settings", s);
        await Audit.WriteAsync(db, user, "HR_SETTINGS", "Settings", "1", Audit.Label(after.Select(a => (a.Field, a.Value))), Changes(before, after));
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", 1);
    }
}
