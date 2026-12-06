using System.Globalization;
using Microsoft.EntityFrameworkCore;

namespace RetailStore.Data.Services;

/// <summary>The choices of frmAuditLog: the period, the user (null = all), the kind of operation (cboAction: "" = all, ADD, EDIT,
/// DELETE, DOCS = the operations of the documents, LOGIN = login and logout), the table (null = all) and a number or name of the record.</summary>
public sealed record AuditFilter(DateTime? From, DateTime? To, int? EmployeeID = null, string Action = "", string? Table = null,
                                 string Text = "");

/// <summary>A line of lstLog: the operation, who, when, the table, the record and the computer.</summary>
public sealed record AuditLogRow(int LogID, DateTime LogDate, string EmployeeName, string ActionType, string ObjectName, string RecordID,
                                 string RecordLabel, string ComputerName);

/// <summary>A line of lstChanges: the field and its value before and after.</summary>
public sealed record AuditChangeRow(int LineNo, string FieldCaption, string OldValue, string NewValue);

/// <summary>The operations of a period: the lines shown (the latest first, at most MaxRows) and how many there are.</summary>
public sealed record AuditLogResult(List<AuditLogRow> Rows, int Total);

/// <summary>The audit trail screen of modAudit (plan 8, batch 8I, docs/106): AuditScreenLoad (the last 7 days, the tables of the log),
/// AuditScreenShow (the filter of the screen, the latest first), AuditScreenPick (the fields of an operation and its details) and
/// ActionName. The rows are those Access and the web write (Audit, modAudit).</summary>
public sealed class AuditLogService(IDbContextFactory<RetailDbContext> factory)
{
    public const string Form = "frmAuditLog";
    public const int MaxRows = 1000;
    public static readonly string[] LoginActions = ["LOGIN", "LOGOUT", "LOGIN_FAILED"];
    public static readonly string[] NotDocActions = ["ADD", "EDIT", "DELETE", "LOGIN", "LOGOUT", "LOGIN_FAILED", "REPORT"];

    /// <summary>The choices of cboAction (ACTIONS of forms_audit).</summary>
    public static readonly (string Key, string Name)[] Actions =
        [("ADD", "إضافة"), ("EDIT", "تعديل"), ("DELETE", "حذف"), ("DOCS", "عمليات المستندات"), ("LOGIN", "الدخول والخروج")];

    /// <summary>The tables of cboTable: the objects named in the log.</summary>
    public async Task<List<string>> TablesAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.AuditLog.AsNoTracking().Where(a => a.ObjectName != null && a.ObjectName != "")
            .Select(a => a.ObjectName!).Distinct().OrderBy(n => n).ToListAsync();
    }

    /// <summary>The users of cboUser (USER_ROWS of forms_audit: every employee by name).</summary>
    public async Task<List<(int Id, string Name)>> UsersAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Employees.AsNoTracking().OrderBy(e => e.EmployeeName).Select(e => new { e.EmployeeID, e.EmployeeName }).ToListAsync())
            .Select(e => (e.EmployeeID, e.EmployeeName)).ToList();
    }

    /// <summary>AuditScreenShow: "" and the lines, or the message of the screen.</summary>
    public async Task<(string Problem, AuditLogResult Page)> ShowAsync(AuditFilter f)
    {
        if (f.From is not { } from || f.To is not { } to)
        {
            return ("أدخل تاريخ البداية وتاريخ النهاية.", new AuditLogResult([], 0));
        }
        await using var db = await factory.CreateDbContextAsync();
        DateTime end = to.Date.AddDays(1);
        var q = db.AuditLog.AsNoTracking().Where(a => a.LogDate >= from.Date && a.LogDate < end);
        if (f.EmployeeID is { } who)
        {
            q = q.Where(a => a.EmployeeID == who);
        }
        if (!string.IsNullOrEmpty(f.Table))
        {
            q = q.Where(a => a.ObjectName == f.Table);
        }
        switch (f.Action ?? "")
        {
            case "ADD":
            case "EDIT":
            case "DELETE":
                q = q.Where(a => a.ActionType == f.Action);
                break;
            case "LOGIN":
                q = q.Where(a => LoginActions.Contains(a.ActionType));
                break;
            case "DOCS":
                q = q.Where(a => !NotDocActions.Contains(a.ActionType));
                break;
        }
        string txt = (f.Text ?? "").Trim();
        if (txt.Length > 0)
        {
            q = q.Where(a => a.RecordID == txt || (a.RecordLabel != null && a.RecordLabel.Contains(txt)) ||
                             (a.Details != null && a.Details.Contains(txt)));
        }
        int total = await q.CountAsync();
        var rows = await (from a in q.OrderByDescending(a => a.LogID).Take(MaxRows)
                          join e in db.Employees.AsNoTracking() on a.EmployeeID equals e.EmployeeID into users
                          from e in users.DefaultIfEmpty()
                          select new AuditLogRow(a.LogID, a.LogDate, e == null ? "-" : e.EmployeeName, a.ActionType, a.ObjectName ?? "",
                                                 a.RecordID ?? "", a.RecordLabel ?? "", a.ComputerName ?? "")).ToListAsync();
        return ("", new AuditLogResult(rows.OrderByDescending(r => r.LogID).ToList(), total));
    }

    /// <summary>AuditScreenPick: the fields of the operation in their order and its details (the first 250 characters).</summary>
    public async Task<(List<AuditChangeRow> Changes, string Details)> PickAsync(int logId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var changes = await db.AuditChanges.AsNoTracking().Where(c => c.LogID == logId).OrderBy(c => c.LineNo)
            .Select(c => new AuditChangeRow(c.LineNo, c.FieldCaption ?? c.FieldName, c.OldValue ?? "-", c.NewValue ?? "-")).ToListAsync();
        string details = await db.AuditLog.AsNoTracking().Where(a => a.LogID == logId).Select(a => a.Details).FirstOrDefaultAsync() ?? "";
        return (changes, details.Length > 250 ? details[..250] : details);
    }

    /// <summary>modAudit.ActionName: the Arabic name of an action of the log.</summary>
    public static string ActionName(string? actionType)
    {
        var (word, code) = ActionParts(actionType);
        return code.Length > 0 ? word + " (" + code + ")" : word;
    }

    /// <summary>ActionName in two parts, so the page translates the word and keeps the code: ("حذف", "SALE_DELETE").</summary>
    public static (string Word, string Code) ActionParts(string? actionType)
    {
        string a = actionType ?? "";
        switch (a)
        {
            case "ADD": return ("إضافة", "");
            case "EDIT": return ("تعديل", "");
            case "DELETE": return ("حذف", "");
            case "LOGIN": return ("دخول", "");
            case "LOGOUT": return ("خروج", "");
            case "LOGIN_FAILED": return ("دخول خاطئ", "");
            case "REPORT": return ("تقرير", "");
        }
        if (a.EndsWith("_DELETE", StringComparison.Ordinal))
        {
            return ("حذف", a);
        }
        if (a.EndsWith("_EDIT", StringComparison.Ordinal))
        {
            return ("تعديل", a);
        }
        return (a, "");
    }

    /// <summary>The count line lblCount: "n عملية".</summary>
    public static string CountText(int n) => n.ToString(CultureInfo.InvariantCulture) + " عملية";
}
