using Microsoft.EntityFrameworkCore;

namespace RetailStore.Data.Services;

public sealed record ActivityChange(string FieldCaption, string? OldValue, string? NewValue);

/// <summary>An event of the history of a record: when, who, the action, its details and the fields it changed.</summary>
public sealed record ActivityEvent(int LogID, DateTime When, string Who, string Action, string? Details, string? Computer,
                                   IReadOnlyList<ActivityChange> Changes);

/// <summary>The history of a record (docs/89 4.3 "سجل التغييرات", docs/93): the rows of AuditLog of its table with its key (the
/// data screens write the record id) or its number (the documents write their number), newest first, each with its
/// AuditChanges. The values of the secret fields never reach AuditChanges (Audit.SecretFields).</summary>
public sealed class ActivityService(IDbContextFactory<RetailDbContext> factory)
{
    public const int MaxEvents = 200;

    public async Task<List<ActivityEvent>> TimelineAsync(string table, int key, string? number = null)
    {
        string id = key.ToString(System.Globalization.CultureInfo.InvariantCulture);
        string num = (number ?? "").Trim();
        await using var db = await factory.CreateDbContextAsync();
        var logs = await (from l in db.AuditLog.AsNoTracking()
                          join e in db.Employees on l.EmployeeID equals e.EmployeeID into emp
                          from e in emp.DefaultIfEmpty()
                          where l.ObjectName == table && (l.RecordID == id || (num.Length > 0 && l.RecordID == num))
                          orderby l.LogDate descending, l.LogID descending
                          select new { l.LogID, l.LogDate, l.ActionType, l.Details, l.ComputerName, Who = e == null ? "" : e.EmployeeName })
                         .Take(MaxEvents).ToListAsync();
        var ids = logs.Select(l => l.LogID).ToList();
        var changes = await db.AuditChanges.AsNoTracking().Where(c => ids.Contains(c.LogID)).OrderBy(c => c.LineNo).ToListAsync();
        var byLog = changes.ToLookup(c => c.LogID);
        return logs.Select(l => new ActivityEvent(l.LogID, l.LogDate, l.Who, l.ActionType, l.Details, l.ComputerName,
                                                  byLog[l.LogID].Select(c => new ActivityChange(c.FieldCaption ?? c.FieldName, c.OldValue, c.NewValue)).ToList()))
                   .ToList();
    }

    /// <summary>The Arabic name of an action of the audit trail (shown through Tr).</summary>
    public static string ActionName(string action) => action switch
    {
        "ADD" => "إضافة",
        "EDIT" => "تعديل",
        "DELETE" => "حذف",
        "DEACTIVATE" => "إيقاف",
        "SALE" => "فاتورة بيع",
        "SALES_RETURN" => "مرتجع بيع",
        "CUSTOMER_PAYMENT" => "سند قبض",
        "PRICE_CHANGE" => "تغيير سعر",
        "PURCHASE" => "فاتورة شراء",
        _ => action,
    };
}
