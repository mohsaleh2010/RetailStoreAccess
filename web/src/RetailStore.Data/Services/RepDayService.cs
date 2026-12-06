using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Data.Reports;

namespace RetailStore.Data.Services;

/// <summary>A rep day in the list of frmRepDay (cboDay).</summary>
public sealed record RepDayRow(int RepDayID, string DayNumber, DateTime DayDate, int SalesRepID, string RepName, string VanName,
                               string BoxName, string Status, DateTime OpenedAt, DateTime? SettledAt);

/// <summary>A rep who can open a day (an active rep with an active van warehouse, the cboRep of frmRepDay).</summary>
public sealed record RepDayRep(int SalesRepID, string RepName, bool HasBox);

/// <summary>One line of the summary of a day (modVanSales.RepDaySummaryRows): a heading (Amount null) or an amount.</summary>
public sealed record RepDaySummaryLine(string Caption, decimal? Amount, string Group);

/// <summary>A day with its summary (RepDaySummaryQuery, the van now, the custody box now, the advances of the day).</summary>
public sealed record RepDayView(RepDayRow Day, string StoreName, List<RepDaySummaryLine> Lines, decimal VanValue, decimal BoxBalance,
                                decimal SalesTotal, decimal Collections, int InvoiceCount, decimal? CashDifference, decimal CountDiffValue,
                                int? StockCountID, int? ClosingID);

/// <summary>The rep day from the office (plan 8, batch 8E-1, docs/96) = modVanSales: open a day for a rep with a van and a custody
/// box, load and unload the van (draft transfers completed in /transfers), count the van, act as the rep (the POS, returns,
/// receipts and the closing of the custody box run as the rep: RepDayContext = StartActingAsRep), settle (the transfers done,
/// the van count posted and the box closed since the day opened; the net goods shortage is an advance on the rep, docs/66) and
/// delete a day opened by mistake. The same checks, order, messages, rows and audit as Access.</summary>
public sealed class RepDayService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string Form = "frmRepDay";
    public const string NoPermission = "ليست لديك صلاحية يوم المندوب.";
    public const string NotOpen = "يوم المندوب غير مفتوح.";

    private StockService Stock => new(factory, permissions);
    private StockDocService StockDocs => new(factory, permissions, journal);

    private static string Name(string arabic, string? english, bool inEnglish) => SalesService.Name(arabic, english, inEnglish);

    /// <summary>The screen opens, then the action of its button (modSecurity.CanScreenAction), "" when allowed.</summary>
    private async Task<string> ScreenProblemAsync(int employeeId, ScreenAction action)
    {
        string open = await permissions.OpenProblemAsync(employeeId, Form);
        return open.Length > 0 ? open : await permissions.ActionProblemAsync(employeeId, Form, action);
    }

    private static async Task<RepDays?> DayAsync(RetailDbContext db, int dayId) =>
        await db.RepDays.AsNoTracking().FirstOrDefaultAsync(d => d.RepDayID == dayId);

    // ------------------------------------------------------------------ lists

    /// <summary>RepDayLoad: the active reps that have an active van warehouse.</summary>
    public async Task<List<RepDayRep>> RepsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var vans = await db.Warehouses.AsNoTracking().Where(w => w.WarehouseType == "VAN" && w.IsActive && w.SalesRepID != null)
            .Select(w => w.SalesRepID!.Value).Distinct().ToListAsync();
        var boxes = await db.CashBoxes.AsNoTracking().Where(b => b.BoxType == "CUSTODY" && b.IsActive && b.SalesRepID != null)
            .Select(b => b.SalesRepID!.Value).Distinct().ToListAsync();
        var reps = await db.SalesReps.AsNoTracking().Where(r => r.IsActive && vans.Contains(r.SalesRepID)).ToListAsync();
        return reps.Select(r => new RepDayRep(r.SalesRepID, Name(r.RepName, r.RepNameEn, english), boxes.Contains(r.SalesRepID)))
            .OrderBy(r => r.RepName, StringComparer.Ordinal).ToList();
    }

    /// <summary>RepDayListRefresh: the days, the latest first.</summary>
    public async Task<List<RepDayRow>> DaysAsync(bool english, string? status = null, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = from d in db.RepDays.AsNoTracking()
                join r in db.SalesReps on d.SalesRepID equals r.SalesRepID
                join w in db.Warehouses on d.WarehouseID equals w.WarehouseID
                join b in db.CashBoxes on d.CashBoxID equals b.CashBoxID
                select new { d, r.RepName, r.RepNameEn, w.WarehouseName, w.WarehouseNameEn, b.BoxName, b.BoxNameEn };
        if (!string.IsNullOrEmpty(status))
        {
            q = q.Where(x => x.d.Status == status);
        }
        var rows = await q.OrderByDescending(x => x.d.RepDayID).Take(Math.Clamp(take, 1, 1000)).ToListAsync();
        return rows.Select(x => Row(x.d, Name(x.RepName, x.RepNameEn, english), Name(x.WarehouseName, x.WarehouseNameEn, english),
                                    Name(x.BoxName, x.BoxNameEn, english))).ToList();
    }

    private static RepDayRow Row(RepDays d, string rep, string van, string box) =>
        new(d.RepDayID, d.DayNumber, d.DayDate, d.SalesRepID, rep, van, box, d.Status, d.OpenedAt, d.SettledAt);

    /// <summary>The summary of the day (RepDaySummaryQuery) and its lines as RepDaySummaryRows writes them.</summary>
    public async Task<RepDayView?> DayViewAsync(int dayId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var d = await DayAsync(db, dayId);
        if (d is null)
        {
            return null;
        }
        var row = (await SavedQueryRunner.RunAsync(db, "RepDaySummaryQuery", new Dictionary<string, object?>(),
                                                   [new QueryFilter("RepDayID", "=", dayId)], english)).FirstOrDefault();
        if (row is null)
        {
            return null;
        }
        var stock = await RepService.WarehouseStockAsync(db, d.WarehouseID);
        var costs = await db.Products.AsNoTracking().Where(p => stock.Keys.Contains(p.ProductID))
            .ToDictionaryAsync(p => p.ProductID, p => p.AverageCost);
        decimal vanValue = stock.Sum(s => s.Value * costs.GetValueOrDefault(s.Key));
        decimal box = await TreasuryService.CashBoxBalanceAsync(db, d.CashBoxID);
        var lines = new List<RepDaySummaryLine>
        {
            new("البضاعة (بالتكلفة)", null, "goods"),
            new("المحمَّل للسيارة", row.Num("LoadedValue"), "goods"),
            new("المباع", row.Num("SoldCost"), "goods"),
            new("المرتجع من العملاء", row.Num("ReturnedCost"), "goods"),
            new("المفرَّغ", row.Num("UnloadedValue"), "goods"),
            new("فرق جرد السيارة (عجز بالسالب)", row.Num("CountDiffValue"), "goods"),
            new("الباقي في السيارة الآن", vanValue, "goods"),
            new("النقدية", null, "cash"),
            new("فواتير البيع (" + (int)row.Num("InvoiceCount") + ")", row.Num("SalesTotal"), "cash"),
            new("المقبوض نقدًا من الفواتير", row.Num("CashSales"), "cash"),
            new("التحصيل من العملاء", row.Num("Collections"), "cash"),
            new("المرتجعات", row.Num("ReturnsTotal"), "cash"),
            new("المردود نقدًا", row.Num("CashRefunds"), "cash"),
            new("رصيد صندوق العهدة الآن", box, "cash"),
        };
        decimal? difference = null;
        if (row.Value("CashCounted") is not null)
        {
            difference = row.Num("CashDifference");
            lines.Add(new("التصفية: المتوقع", row.Num("CashExpected"), "cash"));
            lines.Add(new("التصفية: الفعلي", row.Num("CashCounted"), "cash"));
            lines.Add(new("التصفية: الفرق (عجز بالسالب)", difference, "cash"));
            lines.Add(new("المسلَّم للخزينة", row.Num("CashHandedOver"), "cash"));
            int closing = (int)row.Num("ClosingID");
            decimal advance = await db.CashVouchers.Where(v => v.Category == "ADVANCE" && v.ClosingID == closing)
                .SumAsync(v => (decimal?)v.Amount) ?? 0;
            if (advance != 0)
            {
                lines.Add(new("عجز النقدية: سلفة على المندوب", advance, "cash"));
            }
        }
        if (d.GoodsShortage != 0)
        {
            lines.Add(new("عجز البضاعة: سلفة على المندوب", d.GoodsShortage, "cash"));
        }
        var store = await db.Warehouses.AsNoTracking().FirstOrDefaultAsync(w => w.WarehouseID == d.StoreID);
        var day = Row(d, row.Text("RepName"), row.Text("WarehouseName"), row.Text("BoxName"));
        return new RepDayView(day, store is null ? "" : Name(store.WarehouseName, store.WarehouseNameEn, english), lines, vanValue, box,
                              row.Num("SalesTotal"), row.Num("Collections"), (int)row.Num("InvoiceCount"), difference,
                              row.Num("CountDiffValue"), d.StockCountID, d.ClosingID);
    }

    // ------------------------------------------------------------------ the day

    /// <summary>modVanSales.RepVanID: the active van warehouse of the rep (0 = none).</summary>
    public static async Task<int> RepVanIdAsync(RetailDbContext db, int repId) =>
        await db.Warehouses.Where(w => w.WarehouseType == "VAN" && w.IsActive && w.SalesRepID == repId)
            .MinAsync(w => (int?)w.WarehouseID) ?? 0;

    /// <summary>modVanSales.RepCustodyBoxID: the active custody box of the rep (0 = none).</summary>
    public static async Task<int> RepCustodyBoxIdAsync(RetailDbContext db, int repId) =>
        await db.CashBoxes.Where(b => b.BoxType == "CUSTODY" && b.IsActive && b.SalesRepID == repId)
            .MinAsync(b => (int?)b.CashBoxID) ?? 0;

    /// <summary>modVanSales.OpenRepDay.</summary>
    public async Task<StockResult> OpenAsync(ActingUser user, int? repId, int? storeId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "REP_DAYS"))
        {
            return StockResult.Refused(NoPermission);
        }
        if (repId is null)
        {
            return StockResult.Refused("اختر المندوب.");
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.SalesReps.AnyAsync(r => r.SalesRepID == repId && r.IsActive))
        {
            return StockResult.Refused("المندوب غير موجود أو غير نشط.");
        }
        int van = await RepVanIdAsync(db, repId.Value);
        int box = await RepCustodyBoxIdAsync(db, repId.Value);
        if (van == 0)
        {
            msg = "ليس للمندوب مخزن سيارة نشط. أنشئه في «المخازن» بنوع «سيارة مندوب» واختر المندوب.";
        }
        else if (box == 0)
        {
            msg = "ليس للمندوب صندوق عهدة نشط. أنشئه في «الصناديق» بنوع «عهدة مندوب» واختر المندوب.";
        }
        else if (storeId is null || !await db.Warehouses.AnyAsync(w => w.WarehouseID == storeId && w.IsActive))
        {
            msg = "اختر المخزن الذي تُحمَّل منه السيارة.";
        }
        else if (storeId == van)
        {
            msg = "المخزن الذي تُحمَّل منه السيارة غير مخزن السيارة.";
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        string? openNo = await db.RepDays.Where(d => d.Status == "OPEN" && d.SalesRepID == repId).Select(d => d.DayNumber).FirstOrDefaultAsync();
        if (openNo is not null)
        {
            return StockResult.Refused("للمندوب يوم مفتوح (" + openNo + "). سوِّه أولًا.");
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var day = new RepDays
        {
            DayNumber = await NumberSequences.NextNumberAsync(db, "REP_DAY"), DayDate = DateTime.Today, SalesRepID = repId.Value,
            WarehouseID = van, CashBoxID = box, StoreID = storeId!.Value, Status = "OPEN", OpenedAt = DateTime.Now,
            EmployeeID = user.EmployeeID,
        };
        db.RepDays.Add(day);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "REP_DAY_OPEN", "RepDays", day.RepDayID.ToString(), "Rep=" + repId);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", day.RepDayID, day.DayNumber);
    }

    /// <summary>modVanSales.DayHasActivity: loaded, sold, returned, unloaded, counted or collected.</summary>
    private static async Task<bool> HasActivityAsync(RetailDbContext db, int dayId)
    {
        var r = (await SavedQueryRunner.RunAsync(db, "RepDaySummaryQuery", new Dictionary<string, object?>(),
                                                 [new QueryFilter("RepDayID", "=", dayId)], false)).FirstOrDefault();
        if (r is null)
        {
            return false;
        }
        decimal moved = r.Num("LoadedValue") + r.Num("SoldCost") + r.Num("ReturnedCost") + r.Num("UnloadedValue") + Math.Abs(r.Num("CountDiffValue"));
        return moved != 0 || r.Num("InvoiceCount") > 0 || r.Num("ReturnsTotal") != 0 || r.Num("Collections") != 0;
    }

    /// <summary>modVanSales.DeleteRepDay: a day opened by mistake (open, nothing in it), audited.</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int dayId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.RepDays.FirstOrDefaultAsync(x => x.RepDayID == dayId);
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "REP_DAYS"))
        {
            msg = NoPermission;
        }
        else if (d is null || d.Status != "OPEN")
        {
            msg = "يُحذف اليوم المفتوح فقط.";
        }
        else if (await HasActivityAsync(db, dayId))
        {
            msg = "في هذا اليوم حركة (تحميل أو بيع أو تحصيل). سوِّه بدل حذفه.";
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        var snapshot = Audit.Snapshot("RepDays", d!);
        db.RepDays.Remove(d!);
        await db.SaveChangesAsync();
        await Audit.WriteAsync(db, user, "REP_DAY_DELETE", "RepDays", dayId.ToString(), Audit.Label(snapshot.Select(s => (s.Field, s.Value))),
                               snapshot.Where(s => !Audit.IsEmpty(s.Value))
                                       .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList());
        return new StockResult(SaveStatus.Saved, "", dayId, d!.DayNumber);
    }

    /// <summary>modVanSales.LoadRepDay: a draft transfer store -> van; its lines are entered on /transfers, then it is sent.</summary>
    public async Task<StockResult> LoadAsync(ActingUser user, int dayId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        RepDays? d;
        await using (var db = await factory.CreateDbContextAsync())
        {
            d = await DayAsync(db, dayId);
        }
        if (d is null || d.Status != "OPEN")
        {
            return StockResult.Refused(NotOpen);
        }
        return await Stock.CreateTransferAsync(user, new TransferRequest(d.StoreID, d.WarehouseID, "تحميل " + d.DayNumber, []));
    }

    /// <summary>modVanSales.UnloadRepDay: a draft transfer van -> store with everything left in the van.</summary>
    public async Task<StockResult> UnloadAsync(ActingUser user, int dayId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        List<TransferLineInput> lines;
        RepDays? d;
        await using (var db = await factory.CreateDbContextAsync())
        {
            d = await DayAsync(db, dayId);
            if (d is null || d.Status != "OPEN")
            {
                return StockResult.Refused(NotOpen);
            }
            int van = d.WarehouseID;
            if (await db.StockTransfers.AnyAsync(t => t.Status == "DRAFT" && t.FromWarehouseID == van))
            {
                return StockResult.Refused("للسيارة تحويل مسودة لم يُرسَل. أرسله أو احذفه أولًا.");
            }
            lines = (await db.InventoryTransactions.AsNoTracking().Where(t => t.WarehouseID == van)
                    .GroupBy(t => t.ProductID).Select(g => new { g.Key, Qty = g.Sum(t => t.Quantity) }).ToListAsync())
                .Where(x => x.Qty > 0).OrderBy(x => x.Key).Select(x => new TransferLineInput(x.Key, x.Qty)).ToList();
            if (lines.Count == 0)
            {
                return StockResult.Refused("السيارة فارغة: لا شيء يُفرَّغ.");
            }
        }
        return await Stock.CreateTransferAsync(user, new TransferRequest(d.WarehouseID, d.StoreID, "تفريغ " + d.DayNumber, lines));
    }

    /// <summary>modVanSales.CountRepDay: the open count of the van, else a new one (completed and posted on /stock-count).</summary>
    public async Task<StockResult> CountAsync(ActingUser user, int dayId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        RepDays? d;
        await using (var db = await factory.CreateDbContextAsync())
        {
            d = await DayAsync(db, dayId);
            if (d is null || d.Status != "OPEN")
            {
                return StockResult.Refused(NotOpen);
            }
            var open = await db.StockCounts.Where(c => c.Status == "OPEN" && c.WarehouseID == d.WarehouseID)
                .OrderByDescending(c => c.StockCountID).FirstOrDefaultAsync();
            if (open is not null)
            {
                return new StockResult(SaveStatus.Saved, "", open.StockCountID, open.CountNumber);
            }
        }
        return await StockDocs.CreateCountAsync(user with { RepDay = Context(d) }, null, "جرد سيارة " + d.DayNumber, d.WarehouseID);
    }

    private static RepDayContext Context(RepDays d) => new(d.RepDayID, d.SalesRepID, d.WarehouseID, d.CashBoxID);

    /// <summary>modVanSales.StartActingAsRep: the open day the office works for (the van, the custody box and the rep of the
    /// POS, returns, receipts and the closing), or the reason it cannot.</summary>
    public async Task<(string Problem, RepDayContext? Day)> ActAsync(ActingUser user, int dayId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return (msg, null);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await DayAsync(db, dayId);
        return d is null || d.Status != "OPEN" ? (NotOpen, null) : ("", Context(d));
    }

    /// <summary>The day a user acts for, read again: still open (else null: a day settled or deleted elsewhere ends it).</summary>
    public async Task<RepDayContext?> StillOpenAsync(int dayId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var d = await DayAsync(db, dayId);
        return d is null || d.Status != "OPEN" ? null : Context(d);
    }

    /// <summary>modVanSales.SettleRepDay: the van transfers complete, its count posted and the custody box closed since the day
    /// opened; the net goods shortage of the day is an advance on the rep when he has a program user (docs/66).</summary>
    public async Task<StockResult> SettleAsync(ActingUser user, int dayId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "REP_DAYS"))
        {
            return StockResult.Refused(NoPermission);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.RepDays.FirstOrDefaultAsync(x => x.RepDayID == dayId);
        if (d is null || d.Status != "OPEN")
        {
            return StockResult.Refused(NotOpen);
        }
        int van = d.WarehouseID, box = d.CashBoxID;
        var since = d.OpenedAt;
        if (await db.StockTransfers.AnyAsync(t => (t.Status == "DRAFT" || t.Status == "SENT") && (t.FromWarehouseID == van || t.ToWarehouseID == van)))
        {
            return StockResult.Refused("للسيارة تحويلات لم تكتمل (مسودة أو بالطريق). أرسلها واستلمها أو احذفها أولًا.");
        }
        if (await db.StockCounts.AnyAsync(c => c.Status == "OPEN" && c.WarehouseID == van))
        {
            return StockResult.Refused("جرد السيارة مفتوح. أدخل الكميات الفعلية ورحّله أولًا.");
        }
        int? countId = await db.StockCounts.Where(c => c.Status == "POSTED" && c.WarehouseID == van && c.PostedAt >= since)
            .MaxAsync(c => (int?)c.StockCountID);
        if (countId is null)
        {
            return StockResult.Refused("اجرد السيارة ورحّل الجرد قبل إغلاق اليوم (زر «جرد السيارة»).");
        }
        int? closingId = await db.CashClosings.Where(c => c.CashBoxID == box && c.ClosingDate >= since).MaxAsync(c => (int?)c.ClosingID);
        if (closingId is null)
        {
            return StockResult.Refused("صفِّ صندوق العهدة قبل إغلاق اليوم (زر «تصفية الصندوق»).");
        }
        int? advanceTo = await db.SalesReps.Where(r => r.SalesRepID == d.SalesRepID).Select(r => r.EmployeeID).FirstOrDefaultAsync();
        var summary = (await SavedQueryRunner.RunAsync(db, "RepDaySummaryQuery", new Dictionary<string, object?>(),
                                                       [new QueryFilter("RepDayID", "=", dayId)], false)).FirstOrDefault();
        decimal shortage = -RepService.RoundMoney(summary?.Num("CountDiffValue") ?? 0);
        if (shortage < 0 || advanceTo is null)
        {
            shortage = 0;
        }
        d.Status = "SETTLED";
        d.SettledAt = DateTime.Now;
        d.StockCountID = countId;
        d.ClosingID = closingId;
        d.GoodsShortage = shortage;
        d.AdvanceEmployeeID = shortage > 0 ? advanceTo : null;
        Audit.LogAction(db, user, "REP_DAY_SETTLE", "RepDays", dayId.ToString(),
                        "Count=" + countId + " Closing=" + closingId + " Shortage=" +
                        shortage.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        string journalMessage = shortage > 0 && journal is not null ? (await journal.SyncAsync(user)).Message : "";
        return new StockResult(SaveStatus.Saved, journalMessage, dayId, d.DayNumber);
    }
}
