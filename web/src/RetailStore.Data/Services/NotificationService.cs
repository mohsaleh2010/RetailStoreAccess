using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain;
using RetailStore.Domain.Notifications;

namespace RetailStore.Data.Services;

/// <summary>A notification as the centre shows it.</summary>
public sealed record NotificationRow(int Id, string Kind, string Title, string? Link, DateTime CreatedAt, bool IsRead);

/// <summary>The notification preferences of a user: the channel of each kind, his e-mail address and whether the program can
/// send e-mail at all (Notifications:Smtp of the site).</summary>
public sealed record NotificationPrefs(IReadOnlyDictionary<string, string> Channels, string Email, bool MailReady);

/// <summary>Tells the open pages of a user (his Blazor circuits, SignalR) that he has new notifications: the bell is updated
/// without reloading the page (docs/89 4.7 item 1). One for the site.</summary>
public sealed class NotificationBus
{
    public event Action<int>? Arrived;

    public void Publish(int employeeId) => Arrived?.Invoke(employeeId);
}

/// <summary>Sends a notification by e-mail. The site gives the SMTP one when Notifications:Smtp:Host is set; otherwise none is
/// sent and the e-mail choice is not offered.</summary>
public interface INotificationMailer
{
    bool Ready { get; }

    Task SendAsync(string to, string subject, string body, CancellationToken cancel = default);
}

public sealed class NoMailer : INotificationMailer
{
    public bool Ready => false;

    public Task SendAsync(string to, string subject, string body, CancellationToken cancel = default) => Task.CompletedTask;
}

/// <summary>The notification centre (docs/94; docs/89 4.6 and 4.7 item 1): what each user should know, computed from the data
/// and given only to who may open the screen of its subject; kept in Notifications (read and unread), sent at once to his open
/// pages (NotificationBus) and by e-mail when he chose it. The scheduled task (NotificationWorker of the site) runs
/// RefreshAllAsync; a page runs RefreshAsync for its user when it opens.</summary>
public sealed class NotificationService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, StockService stock,
                                        TreasuryService treasury, DashboardService dashboard, NotificationBus bus, INotificationMailer mailer)
{
    // ------------------------------------------------------------------ the candidates of each kind

    /// <summary>What a user should be told now: every kind whose screen he may open and that he did not turn off.</summary>
    public async Task<List<NotificationCandidate>> CandidatesAsync(int employeeId, DateTime now)
    {
        await using var db = await factory.CreateDbContextAsync();
        var prefs = await db.UserPreferences.AsNoTracking().Where(p => p.EmployeeID == employeeId && p.PrefValue != null)
            .ToDictionaryAsync(p => p.PrefKey, p => p.PrefValue!);
        var result = new List<NotificationCandidate>();
        foreach (var kind in NotificationRules.Kinds)
        {
            if (NotificationRules.Channel(prefs, kind.Key) == NotificationRules.ChannelOff
                || !await permissions.CanOpenScreenAsync(employeeId, kind.FormName))
            {
                continue;
            }
            result.AddRange(await KindAsync(db, employeeId, kind.Key, now));
        }
        return result;
    }

    private async Task<IReadOnlyList<NotificationCandidate>> KindAsync(RetailDbContext db, int employeeId, string kind, DateTime now)
    {
        var today = now.Date;
        switch (kind)
        {
            case NotificationRules.LowStock:
            {
                // LowStockQuery
                var items = await db.Products.AsNoTracking()
                    .Where(p => p.IsActive && p.TrackStock && p.CurrentQuantity <= p.MinimumQuantity)
                    .OrderBy(p => p.ProductName).Select(p => new { p.ProductID, p.ProductName, p.CurrentQuantity }).ToListAsync();
                return NotificationRules.Limit(kind, items.Select(p => new NotificationCandidate(kind, kind + ":" + p.ProductID,
                        NotificationRules.Title("الصنف «{0}» تحت حد الطلب: الرصيد {1}", p.ProductName, Qty(p.CurrentQuantity)),
                        "products/" + p.ProductID)).ToList(),
                    "{0} أصناف تحت حد الطلب", "stock");
            }
            case NotificationRules.EInvoiceRejected:
            {
                string[] bad = ["REJECTED", "INVALID"];
                var sales = await db.SalesInvoices.AsNoTracking().Where(h => bad.Contains(h.ZatcaStatus))
                    .OrderBy(h => h.SalesInvoiceID).Select(h => new { h.SalesInvoiceID, h.InvoiceNumber }).ToListAsync();
                var returns = await db.SalesReturns.AsNoTracking().Where(r => bad.Contains(r.ZatcaStatus))
                    .OrderBy(r => r.SalesReturnID).Select(r => new { r.SalesReturnID, r.ReturnNumber }).ToListAsync();
                var list = sales.Select(h => new NotificationCandidate(kind, kind + ":S" + h.SalesInvoiceID,
                        NotificationRules.Title("رُفضت الفاتورة الإلكترونية {0}", h.InvoiceNumber), "sales/" + h.SalesInvoiceID))
                    .Concat(returns.Select(r => new NotificationCandidate(kind, kind + ":R" + r.SalesReturnID,
                        NotificationRules.Title("رُفض الإشعار الدائن الإلكتروني {0}", r.ReturnNumber), "sales-returns"))).ToList();
                return NotificationRules.Limit(kind, list, "{0} فواتير إلكترونية مرفوضة", "sales");
            }
            case NotificationRules.OfficeSync:
            {
                var o = await dashboard.OfficeSyncAsync(now);
                if (!o.NeedsAttention)
                {
                    return [];
                }
                string when = o.LastAt is { } t ? t.ToString("yyyyMMddHHmm", CultureInfo.InvariantCulture) : "never";
                return [new NotificationCandidate(kind, kind + ":" + when, NotificationRules.Title("تحتاج مهام المكتب في Access إلى مراجعة"), "")];
            }
            case NotificationRules.StockTransferIn:
            {
                var waiting = await db.StockTransfers.AsNoTracking().Where(t => t.Status == "SENT" && t.InTransit)
                    .OrderBy(t => t.StockTransferID).Select(t => new { t.StockTransferID, t.TransferNumber, t.ToWarehouseID }).ToListAsync();
                var list = new List<NotificationCandidate>();
                foreach (var t in waiting)
                {
                    if (await stock.CanReceiveInAsync(db, employeeId, t.ToWarehouseID))
                    {
                        list.Add(new NotificationCandidate(kind, kind + ":" + t.StockTransferID,
                            NotificationRules.Title("التحويل {0} بانتظار استلامك", t.TransferNumber), "transfers"));
                    }
                }
                return NotificationRules.Limit(kind, list, "{0} تحويلات مخزنية بانتظار استلامك", "transfers");
            }
            case NotificationRules.CashTransferIn:
            {
                if (!await permissions.HasPermissionAsync(employeeId, "CASH_CLOSING") && !await permissions.HasPermissionAsync(employeeId, "CASH_BOX"))
                {
                    return [];
                }
                var waiting = await db.CashVouchers.AsNoTracking()
                    .Where(v => v.VoucherType == "TRANSFER" && v.InTransit && v.ReceivedAt == null && v.ToCashBoxID != null)
                    .OrderBy(v => v.CashVoucherID).Select(v => new { v.CashVoucherID, v.VoucherNumber, v.Amount, Box = v.ToCashBoxID!.Value })
                    .ToListAsync();
                var list = new List<NotificationCandidate>();
                foreach (var v in waiting)
                {
                    if (await treasury.CanUseBoxAsync(db, employeeId, v.Box))
                    {
                        list.Add(new NotificationCandidate(kind, kind + ":" + v.CashVoucherID,
                            NotificationRules.Title("تحويل نقدي {0} بمبلغ {1} بانتظار استلامك", v.VoucherNumber, Money(v.Amount)), "treasury"));
                    }
                }
                return NotificationRules.Limit(kind, list, "{0} تحويلات نقدية بانتظار استلامك", "treasury");
            }
            case NotificationRules.SalesOrderApproval:
            {
                var list = await (from o in db.SalesOrders.AsNoTracking()
                                  join c in db.Customers on o.CustomerID equals c.CustomerID
                                  where o.Status == "DRAFT"
                                  orderby o.SalesOrderID
                                  select new { o.SalesOrderID, o.OrderNumber, c.CustomerName }).ToListAsync();
                return NotificationRules.Limit(kind, list.Select(o => new NotificationCandidate(kind, kind + ":" + o.SalesOrderID,
                    NotificationRules.Title("الطلبية {0} للعميل {1} بانتظار الاعتماد", o.OrderNumber, o.CustomerName), null)).ToList(),
                    "{0} طلبيات بانتظار الاعتماد", null);
            }
            case NotificationRules.PurchaseOrderApproval:
            {
                var list = await (from o in db.PurchaseOrders.AsNoTracking()
                                  join s in db.Suppliers on o.SupplierID equals s.SupplierID
                                  where o.Status == "DRAFT"
                                  orderby o.PurchaseOrderID
                                  select new { o.PurchaseOrderID, o.OrderNumber, s.SupplierName }).ToListAsync();
                return NotificationRules.Limit(kind, list.Select(o => new NotificationCandidate(kind, kind + ":" + o.PurchaseOrderID,
                    NotificationRules.Title("أمر الشراء {0} للمورد {1} بانتظار الاعتماد", o.OrderNumber, o.SupplierName), null)).ToList(),
                    "{0} أوامر شراء بانتظار الاعتماد", null);
            }
            case NotificationRules.ChequeDue:
            {
                var until = today.AddDays(2);              // due today or tomorrow, or already due
                var list = await db.Cheques.AsNoTracking().Where(q => q.Status == "PENDING" && q.DueDate < until)
                    .OrderBy(q => q.DueDate).ThenBy(q => q.ChequeID)
                    .Select(q => new { q.ChequeID, q.ChequeNo, q.Direction, q.DueDate, q.Amount }).ToListAsync();
                return NotificationRules.Limit(kind, list.Select(q => new NotificationCandidate(kind, kind + ":" + q.ChequeID,
                    NotificationRules.Title(q.Direction == "IN" ? "شيك وارد رقم {0} بمبلغ {1} يستحق في {2}" : "شيك صادر رقم {0} بمبلغ {1} يستحق في {2}",
                        q.ChequeNo, Money(q.Amount), q.DueDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)), null)).ToList(),
                    "{0} شيكات مستحقة اليوم أو غدًا", null);
            }
            case NotificationRules.CreditLimit:
            {
                var list = await db.Customers.AsNoTracking().Where(c => c.IsActive && c.CreditLimit > 0 && c.CurrentBalance > c.CreditLimit)
                    .OrderBy(c => c.CustomerName).Select(c => new { c.CustomerID, c.CustomerName, c.CurrentBalance, c.CreditLimit }).ToListAsync();
                return NotificationRules.Limit(kind, list.Select(c => new NotificationCandidate(kind, kind + ":" + c.CustomerID,
                    NotificationRules.Title("العميل «{0}» تجاوز حد الائتمان: الرصيد {1} والحد {2}", c.CustomerName, Money(c.CurrentBalance),
                        Money(c.CreditLimit)), "customers")).ToList(),
                    "{0} عملاء تجاوزوا حد الائتمان", "customers");
            }
            case NotificationRules.OpenPeriod:
            {
                var settings = await SettingsReader.ReadAsync(db);
                DateTime? first = await db.SalesInvoices.AsNoTracking().OrderBy(h => h.InvoiceDate).Select(h => (DateTime?)h.InvoiceDate).FirstOrDefaultAsync();
                if (NotificationRules.OldOpenPeriod(today, settings.ClosedThrough, first) is not { } end)
                {
                    return [];
                }
                string d = end.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                return [new NotificationCandidate(kind, kind + ":" + d, NotificationRules.Title("الفترة حتى {0} لم تُقفل بعد", d), null)];
            }
        }
        return [];
    }

    private static string Qty(decimal v) => v.ToString("0.###", CultureInfo.InvariantCulture);

    private static string Money(decimal v) => v.ToString("#,0.00", CultureInfo.InvariantCulture);

    // ------------------------------------------------------------------ keeping them

    /// <summary>Brings the notifications of a user up to date: a new cause is added (and e-mailed when he chose it), the title of
    /// a summary is refreshed, a cause that ended is kept as read history under a retired key. The number of new ones.</summary>
    public async Task<int> RefreshAsync(int employeeId, DateTime now)
    {
        if (employeeId <= 0)
        {
            return 0;
        }
        var candidates = await CandidatesAsync(employeeId, now);
        await using var db = await factory.CreateDbContextAsync();
        var current = await db.Notifications.Where(n => n.EmployeeID == employeeId).ToListAsync();
        var live = current.Where(n => !NotificationRules.IsRetired(n.SourceKey)).ToDictionary(n => n.SourceKey);
        var added = new List<Notifications>();
        foreach (var c in candidates.GroupBy(c => c.SourceKey).Select(g => g.First()))
        {
            if (live.Remove(c.SourceKey, out var row))
            {
                if (row.Title != c.Title || row.Link != c.Link)
                {
                    row.Title = c.Title;                 // a summary counts again: same notification, new count
                    row.Link = c.Link;
                }
                continue;
            }
            var n = new Notifications
            {
                EmployeeID = employeeId, Kind = c.Kind, SourceKey = c.SourceKey, Title = c.Title, Link = c.Link, CreatedAt = now,
                IsRead = false, Emailed = false,
            };
            db.Notifications.Add(n);
            added.Add(n);
        }
        foreach (var gone in live.Values)
        {
            gone.SourceKey = NotificationRules.Retired(gone.SourceKey, gone.NotificationID);
            if (!gone.IsRead)
            {
                gone.IsRead = true;                       // its cause ended: nothing left to do
                gone.ReadAt = now;
            }
        }
        await db.SaveChangesAsync();
        if (added.Count > 0)
        {
            await MailAsync(db, employeeId, added);
            bus.Publish(employeeId);
        }
        return added.Count;
    }

    /// <summary>The scheduled task: every active user who signs in, then the read notifications older than KeepDays go.</summary>
    public async Task<int> RefreshAllAsync(DateTime now, CancellationToken cancel = default)
    {
        List<int> users;
        await using (var db = await factory.CreateDbContextAsync(cancel))
        {
            users = await db.Employees.AsNoTracking().Where(e => e.IsActive && e.Username != null && e.Username != "")
                .Select(e => e.EmployeeID).ToListAsync(cancel);
            var old = now.AddDays(-NotificationRules.KeepDays);
            await db.Notifications.Where(n => n.IsRead && n.ReadAt != null && n.ReadAt < old).ExecuteDeleteAsync(cancel);
        }
        int total = 0;
        foreach (int id in users)
        {
            cancel.ThrowIfCancellationRequested();
            total += await RefreshAsync(id, now);
        }
        return total;
    }

    private async Task MailAsync(RetailDbContext db, int employeeId, List<Notifications> added)
    {
        if (!mailer.Ready)
        {
            return;
        }
        var prefs = await db.UserPreferences.AsNoTracking().Where(p => p.EmployeeID == employeeId && p.PrefValue != null)
            .ToDictionaryAsync(p => p.PrefKey, p => p.PrefValue!);
        if (!prefs.TryGetValue(NotificationRules.KeyEmail, out var to) || !NotificationRules.IsEmail(to))
        {
            return;
        }
        var send = added.Where(n => NotificationRules.Channel(prefs, n.Kind) == NotificationRules.ChannelBoth).ToList();
        if (send.Count == 0)
        {
            return;
        }
        var lines = send.Select(n => "- " + NotificationRules.Show(n.Title, t => t));     // in Arabic, the language of the program
        try
        {
            await mailer.SendAsync(to, MailSubject, string.Join("\n", lines));
            foreach (var n in send)
            {
                n.Emailed = true;
            }
            await db.SaveChangesAsync();
        }
        catch (Exception e) when (e is System.Net.Mail.SmtpException or InvalidOperationException or IOException)
        {
            // the notification is in the centre; the mail is tried with the next new one
        }
    }

    public const string MailSubject = "إشعارات جديدة من البرنامج";

    // ------------------------------------------------------------------ the centre

    public async Task<int> UnreadCountAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.Notifications.CountAsync(n => n.EmployeeID == employeeId && !n.IsRead);
    }

    public async Task<List<NotificationRow>> ListAsync(int employeeId, bool unreadOnly, int skip = 0, int take = 50)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = db.Notifications.AsNoTracking().Where(n => n.EmployeeID == employeeId);
        if (unreadOnly)
        {
            q = q.Where(n => !n.IsRead);
        }
        return await q.OrderByDescending(n => n.NotificationID).Skip(Math.Max(0, skip))
            .Take(Math.Clamp(take, 1, 200))
            .Select(n => new NotificationRow(n.NotificationID, n.Kind, n.Title, n.Link, n.CreatedAt ?? DateTime.MinValue, n.IsRead)).ToListAsync();
    }

    /// <summary>Marks one notification of the user read (another user's is not touched); false when it is not his.</summary>
    public async Task<bool> MarkReadAsync(int employeeId, int id, bool read = true)
    {
        await using var db = await factory.CreateDbContextAsync();
        var n = await db.Notifications.FirstOrDefaultAsync(x => x.NotificationID == id && x.EmployeeID == employeeId);
        if (n is null)
        {
            return false;
        }
        n.IsRead = read;
        n.ReadAt = read ? DateTime.Now : null;
        await db.SaveChangesAsync();
        bus.Publish(employeeId);
        return true;
    }

    public async Task<int> MarkAllReadAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var now = DateTime.Now;
        int count = await db.Notifications.Where(n => n.EmployeeID == employeeId && !n.IsRead)
            .ExecuteUpdateAsync(u => u.SetProperty(n => n.IsRead, true).SetProperty(n => n.ReadAt, now));
        if (count > 0)
        {
            bus.Publish(employeeId);
        }
        return count;
    }

    /// <summary>The preferences page: the kinds the user may receive (the screen of their subject is open to him) and his
    /// choices.</summary>
    public async Task<(List<NotificationKind> Kinds, NotificationPrefs Prefs)> PrefsAsync(int employeeId)
    {
        var kinds = new List<NotificationKind>();
        foreach (var k in NotificationRules.Kinds)
        {
            if (await permissions.CanOpenScreenAsync(employeeId, k.FormName))
            {
                kinds.Add(k);
            }
        }
        await using var db = await factory.CreateDbContextAsync();
        var prefs = await db.UserPreferences.AsNoTracking().Where(p => p.EmployeeID == employeeId && p.PrefValue != null)
            .ToDictionaryAsync(p => p.PrefKey, p => p.PrefValue!);
        var channels = kinds.ToDictionary(k => k.Key, k => NotificationRules.Channel(prefs, k.Key));
        prefs.TryGetValue(NotificationRules.KeyEmail, out var email);
        return (kinds, new NotificationPrefs(channels, email ?? "", mailer.Ready));
    }
}
