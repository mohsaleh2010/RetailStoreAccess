using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;

namespace RetailStore.Data.Services;

/// <summary>An asset of lstAssets (FixedAssetsQuery): its value, depreciation and book value, the instalment of the month.</summary>
public sealed record AssetRow(int AssetID, string AssetCode, string AssetName, int AssetAccount, string AssetGroup, DateTime PurchaseDate,
                              decimal Cost, decimal SalvageValue, int UsefulLifeMonths, string Status, string DepMethod, decimal RevalTotal,
                              decimal AccumDep, decimal BookValue, decimal MonthlyDep, int DepMonths, DateTime? DisposalDate,
                              decimal DisposalProceeds, int? CostCenterID, string CenterName);

/// <summary>The fields of frmAssets (SaveAsset; CostCenterID = cboCenter, written after the save as AssetSave does).</summary>
public sealed record AssetRequest(string? AssetName, int? AccountCode, DateTime? PurchaseDate, decimal Cost, decimal InputVAT, decimal Salvage,
                                  int LifeMonths, DateTime? DepStart, string? SourceType, int? BankID, int? CashBoxID, int? CounterAccount,
                                  decimal OpeningAccum, string? Notes, string? DepMethod = "SL", double DepRate = 0, int? CostCenterID = null);

/// <summary>The sale or scrapping of an asset (DisposeAsset): DisposalTo NONE / BANK / CASHBOX; WithVAT = output VAT on the price.</summary>
public sealed record DisposalRequest(DateTime? DisposalDate, decimal Proceeds, string? DisposalTo, int? BankID, int? CashBoxID, bool WithVAT);

/// <summary>A choice of the combos of frmAssets (accounts, banks, boxes, cost centres).</summary>
public sealed record AssetChoice(int ID, string Name);

/// <summary>An asset shown (AssetShow) with the record and its line of FixedAssetsQuery.</summary>
public sealed record AssetView(FixedAssets Asset, AssetRow Row);

/// <summary>A line of lstPreview of frmDepreciation: what the next month will record.</summary>
public sealed record DepreciationPreviewRow(int AssetID, string AssetName, decimal Amount);

/// <summary>DepreciationRefresh: the next month (null = no asset), its lines and total, the last month recorded.</summary>
public sealed record DepreciationPreview(DateTime? NextMonth, DateTime? LastMonth, List<DepreciationPreviewRow> Lines, decimal Total);

/// <summary>A line of lstRuns: a month recorded.</summary>
public sealed record DepreciationRunRow(int RunID, string RunNumber, DateTime RunMonth, decimal TotalAmount, int Assets, string EmployeeName);

/// <summary>A line of lstRevals of frmAssetChanges.</summary>
public sealed record RevaluationRow(int RevaluationID, string RevalNumber, DateTime RevalDate, decimal BookValueBefore, decimal NewValue,
                                    decimal ValueChange, decimal SurplusPart, decimal LossPart, int MonthsLeft, string? Notes);

/// <summary>A line of lstTransfers of frmAssetChanges.</summary>
public sealed record AssetTransferRow(int TransferID, string TransferNumber, DateTime TransferDate, string FromCenter, string ToCenter,
                                      decimal AssetValue, decimal AccumDep, string? Notes);

/// <summary>AssetChangesRefresh: the asset, its centre, the months left of a revaluation today, the revaluations and the transfers.</summary>
public sealed record AssetChangesView(AssetRow Asset, int MonthsLeft, List<RevaluationRow> Revaluations, List<AssetTransferRow> Transfers);

/// <summary>modAssets (plan 8, batch 8H-1, docs/104): fixed assets bought or owned before the program (frmAssets), sold or scrapped
/// with the output VAT; the monthly depreciation (frmDepreciation: straight line or declining balance, months in order, the last one
/// deleted first); the revaluations and the transfers between cost centres (frmAssetChanges), taken back from the last one. Same checks,
/// order and Arabic messages as the module; the entries are left to SyncJournal.</summary>
public sealed class AssetService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string AssetsForm = "frmAssets";
    public const string DepreciationForm = "frmDepreciation";
    public const string ChangesForm = "frmAssetChanges";
    public const int AccumDepreciation = 1790;

    private static string GDate(DateTime d) => StockService.GDate(d);

    private static string Money(decimal v) => v.ToString("#,##0.00", CultureInfo.InvariantCulture);

    private static string Month(DateTime d) => d.ToString("yyyy/MM", CultureInfo.InvariantCulture);

    private static string N(long v) => v.ToString(CultureInfo.InvariantCulture);

    private static string Name(string arabic, string? english, bool inEnglish) => SalesService.Name(arabic, english, inEnglish);

    /// <summary>modAssets.MonthEnd.</summary>
    public static DateTime MonthEnd(DateTime anyDay) => new DateTime(anyDay.Year, anyDay.Month, 1).AddMonths(1).AddDays(-1);

    private static DateTime MonthStart(DateTime anyDay) => new(anyDay.Year, anyDay.Month, 1);

    /// <summary>modAssets.MonthlyDepreciation (VBA Round = to even).</summary>
    public static decimal MonthlyDepreciation(decimal cost, decimal salvage, int months) =>
        months > 0 ? Math.Round((cost - salvage) / months, 2, MidpointRounding.ToEven) : 0;

    /// <summary>modAssets.FirstMonthDepreciation: what a new asset will depreciate in its first month (the hint of the screen).</summary>
    public static decimal FirstMonthDepreciation(string depMethod, double depRate, decimal cost, decimal salvage, int months)
    {
        if (months <= 0 || cost <= salvage)
        {
            return 0;
        }
        if (depMethod == "DB")
        {
            double yearRate = depRate;
            if (yearRate <= 0)
            {
                yearRate = 24.0 / months;
            }
            decimal monthly = (decimal)Math.Round((double)cost * yearRate / 12, 2, MidpointRounding.ToEven);
            return monthly > cost - salvage ? cost - salvage : monthly;
        }
        return MonthlyDepreciation(cost, salvage, months);
    }

    private async Task<string> SyncAsync(ActingUser user) => journal is null ? "" : (await journal.SyncAsync(user)).Message;

    private static async Task<DateTime?> ClosedThroughAsync(RetailDbContext db) => (await SettingsReader.ReadAsync(db)).ClosedThrough;

    private static async Task<string> ClosedAsync(RetailDbContext db, DateTime when) =>
        StockService.ClosedPeriodProblem(when, await ClosedThroughAsync(db));

    // ------------------------------------------------------------------ the figures of an asset

    /// <summary>modAssets.CanAssets.</summary>
    public async Task<string> CanAssetsAsync(int employeeId, string screen, ScreenAction action)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "FIXED_ASSETS"))
        {
            return "لا تملك صلاحية الأصول الثابتة.";
        }
        if ((await permissions.ActionProblemAsync(employeeId, screen, action)).Length > 0)
        {
            return "لا تملك هذه الصلاحية في شاشة " + (screen == AssetsForm ? "الأصول الثابتة." : "الإهلاك الشهري.");
        }
        return "";
    }

    /// <summary>AssetDepreciated: the depreciation before the program and the monthly entries.</summary>
    public static async Task<decimal> DepreciatedAsync(RetailDbContext db, FixedAssets a) =>
        a.OpeningAccumDep + (await db.AssetDepreciations.Where(d => d.AssetID == a.AssetID).SumAsync(d => (decimal?)d.Amount) ?? 0);

    /// <summary>AssetValue: the cost and the revaluations.</summary>
    public static async Task<decimal> ValueAsync(RetailDbContext db, FixedAssets a) =>
        a.Cost + (await db.AssetRevaluations.Where(r => r.AssetID == a.AssetID).SumAsync(r => (decimal?)r.ValueChange) ?? 0);

    /// <summary>AssetBookValue.</summary>
    public static async Task<decimal> BookValueAsync(RetailDbContext db, FixedAssets a) => await ValueAsync(db, a) - await DepreciatedAsync(db, a);

    /// <summary>LastAssetEvent: the date of the last revaluation or transfer (null = none).</summary>
    public static async Task<DateTime?> LastEventAsync(RetailDbContext db, int assetId)
    {
        var a = await db.AssetRevaluations.Where(r => r.AssetID == assetId).MaxAsync(r => (DateTime?)r.RevalDate);
        var b = await db.AssetTransfers.Where(t => t.AssetID == assetId).MaxAsync(t => (DateTime?)t.TransferDate);
        if (a is null)
        {
            return b;
        }
        if (b is null)
        {
            return a;
        }
        return b > a ? b : a;
    }

    /// <summary>DepreciatedFrom: the last month with depreciation of the asset from the month of a day (null = none).</summary>
    private static async Task<DateTime?> DepreciatedFromAsync(RetailDbContext db, int assetId, DateTime anyDay)
    {
        var start = MonthStart(anyDay);
        return await (from d in db.AssetDepreciations
                      join r in db.DepreciationRuns on d.RunID equals r.RunID
                      where d.AssetID == assetId && r.RunMonth >= start
                      select (DateTime?)r.RunMonth).MaxAsync();
    }

    // ------------------------------------------------------------------ the assets

    /// <summary>AssetAccountProblem.</summary>
    public static async Task<string> AccountProblemAsync(RetailDbContext db, int? accountCode)
    {
        if (accountCode is not { } code)
        {
            return "اختر حساب الأصل.";
        }
        bool ok = await db.Accounts.AnyAsync(a => a.AccountCode == code && a.IsPosting && a.IsActive && a.AccountType == "ASSET" &&
                                                  a.Level2Code == 12 && a.AccountCode != AccumDepreciation);
        return ok ? "" : "حساب الأصل حساب فرعي من الأصول غير المتداولة (12)، غير مجمع الإهلاك.";
    }

    /// <summary>modAssets.AssetProblem.</summary>
    public static async Task<string> AssetProblemAsync(RetailDbContext db, int assetId, AssetRequest r, DateTime today)
    {
        string method = r.DepMethod ?? "SL";
        string source = r.SourceType ?? "";
        string p = await AccountProblemAsync(db, r.AccountCode);
        if (p.Length > 0)
        {
        }
        else if (method != "SL" && method != "DB")
        {
            p = "اختر طريقة الإهلاك.";
        }
        else if (r.DepRate < 0 || r.DepRate > 1)
        {
            p = "نسبة القسط المتناقص بين 0% و100%.";
        }
        else if (method == "SL" && r.DepRate != 0)
        {
            p = "نسبة القسط المتناقص للطريقة المتناقصة فقط.";
        }
        else if (r.PurchaseDate is null || r.DepStart is null)
        {
            p = "اكتب تاريخ الشراء وبداية الإهلاك.";
        }
        else if (r.PurchaseDate.Value.Date > today.Date)
        {
            p = "تاريخ الشراء بعد اليوم.";
        }
        else if (r.DepStart.Value.Date < MonthStart(r.PurchaseDate.Value))
        {
            p = "بداية الإهلاك قبل شهر الشراء.";
        }
        else if (r.Cost <= 0)
        {
            p = "التكلفة أكبر من صفر.";
        }
        else if (r.InputVAT < 0 || r.Salvage < 0 || r.OpeningAccum < 0)
        {
            p = "الضريبة والقيمة المتبقية والإهلاك السابق لا تكون سالبة.";
        }
        else if (r.Salvage + r.OpeningAccum > r.Cost)
        {
            p = "القيمة المتبقية والإهلاك السابق لا يتجاوزان التكلفة.";
        }
        else if (r.LifeMonths <= 0)
        {
            p = "العمر الإنتاجي شهر على الأقل.";
        }
        else
        {
            switch (source)
            {
                case "OPENING":
                    if (r.InputVAT != 0)
                    {
                        p = "الأصل الموجود قبل البرنامج بلا ضريبة مدخلات (سُجِّلت وقت شرائه).";
                    }
                    break;
                case "BANK":
                    if (r.BankID is null)
                    {
                        p = "اختر البنك الذي دُفع منه.";
                    }
                    else if (!await db.Banks.AnyAsync(b => b.IsActive && b.BankID == r.BankID))
                    {
                        p = "البنك غير نشط.";
                    }
                    break;
                case "CASHBOX":
                    if (r.CashBoxID is null)
                    {
                        p = "اختر الصندوق الذي دُفع منه.";
                    }
                    else if (!await db.CashBoxes.AnyAsync(b => b.IsActive && b.CashBoxID == r.CashBoxID))
                    {
                        p = "الصندوق غير نشط.";
                    }
                    else
                    {
                        decimal own = 0;
                        if (assetId > 0)
                        {
                            own = await db.FixedAssets.Where(a => a.AssetID == assetId && a.SourceType == "CASHBOX")
                                                      .Select(a => (decimal?)(a.Cost + a.InputVAT)).FirstOrDefaultAsync() ?? 0;
                        }
                        if (await TreasuryService.CashBoxBalanceAsync(db, r.CashBoxID.Value, r.PurchaseDate.Value.Date.AddDays(1)) + own <
                            r.Cost + r.InputVAT)
                        {
                            p = "رصيد الصندوق في " + GDate(r.PurchaseDate.Value) + " أقل من المبلغ.";
                        }
                    }
                    break;
                case "ACCOUNT":
                    p = await TreasuryService.CounterAccountProblemAsync(db, r.CounterAccount);
                    break;
                default:
                    p = "اختر مصدر الشراء.";
                    break;
            }
        }
        if (p.Length == 0 && source != "OPENING" && r.OpeningAccum != 0)
        {
            p = "الإهلاك السابق للأصول الموجودة قبل البرنامج فقط (مصدر الشراء: رصيد افتتاحي).";
        }
        if (p.Length == 0)
        {
            p = await ClosedAsync(db, r.PurchaseDate!.Value);
        }
        return p;
    }

    /// <summary>AssetLocked: an asset with monthly depreciation, a revaluation or a transfer, or disposed keeps its data.</summary>
    private static async Task<string> LockedAsync(RetailDbContext db, FixedAssets a)
    {
        if (a.Status == "DISPOSED")
        {
            return "الأصل مستبعد: ألغِ الاستبعاد أولًا.";
        }
        if (await LastEventAsync(db, a.AssetID) is not null)
        {
            return "على الأصل إعادة تقييم أو نقل: لا تتغير بياناته المالية ولا يُحذف.\n" +
                   "للتصحيح احذفها من شاشة إعادة التقييم والنقل بدءًا من الأخيرة.";
        }
        if (await db.AssetDepreciations.AnyAsync(d => d.AssetID == a.AssetID))
        {
            return "على الأصل قيود إهلاك: لا تتغير بياناته المالية ولا يُحذف.\n" +
                   "للتصحيح احذف قيود الإهلاك بدءًا من الأخير.";
        }
        return await ClosedAsync(db, a.PurchaseDate);
    }

    /// <summary>SaveAsset (a new asset when assetId = 0, or the changes of one without depreciation), then the cost centre of the
    /// screen (AssetSave) and SyncJournal.</summary>
    public async Task<(string Message, int AssetID)> SaveAsync(ActingUser user, int assetId, AssetRequest r, DateTime? today = null)
    {
        string msg = await CanAssetsAsync(user.EmployeeID, AssetsForm, assetId == 0 ? ScreenAction.Add : ScreenAction.Edit);
        if (msg.Length == 0 && (r.AssetName ?? "").Trim().Length == 0)
        {
            msg = "اكتب اسم الأصل.";
        }
        await using var db = await factory.CreateDbContextAsync();
        FixedAssets? a = null;
        if (msg.Length == 0 && assetId > 0)
        {
            a = await db.FixedAssets.FirstOrDefaultAsync(x => x.AssetID == assetId);
            msg = a is null ? "السجل غير موجود." : await LockedAsync(db, a);
        }
        if (msg.Length == 0)
        {
            msg = await AssetProblemAsync(db, assetId, r, (today ?? DateTime.Today).Date);
        }
        if (msg.Length > 0)
        {
            return (msg, assetId);
        }
        List<(string Field, string Caption, object? Value)>? before = null;
        if (a is null)
        {
            a = new FixedAssets { AssetCode = await NumberSequences.NextNumberAsync(db, "FIXED_ASSET"), Status = "ACTIVE" };
            db.FixedAssets.Add(a);
        }
        else
        {
            before = Audit.Snapshot("FixedAssets", a);
        }
        string source = r.SourceType!;
        a.AssetName = SalesService.Clip(r.AssetName!.Trim(), 150)!;
        a.AssetAccount = r.AccountCode!.Value;
        a.PurchaseDate = r.PurchaseDate!.Value.Date;
        a.Cost = r.Cost;
        a.InputVAT = r.InputVAT;
        a.SalvageValue = r.Salvage;
        a.UsefulLifeMonths = (short)r.LifeMonths;
        a.DepStartDate = r.DepStart!.Value.Date;
        a.DepMethod = r.DepMethod ?? "SL";
        a.DepRate = (decimal)r.DepRate;
        a.SourceType = source;
        a.BankID = source == "BANK" ? r.BankID : null;
        a.CashBoxID = source == "CASHBOX" ? r.CashBoxID : null;
        a.CounterAccount = source == "ACCOUNT" ? r.CounterAccount : null;
        a.OpeningAccumDep = r.OpeningAccum;
        a.Notes = string.IsNullOrWhiteSpace(r.Notes) ? null : SalesService.Clip(r.Notes.Trim(), 255);
        a.EmployeeID = user.EmployeeID;
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "FIXED_ASSET", "FixedAssets", N(a.AssetID), a.AssetName);
        if (before is not null)
        {
            await LineAudit.EditedAsync(db, user, "FIXED_ASSET_EDIT", "FixedAssets", a.AssetID, before, a);
        }
        // the cost centre of the asset (modCostCenters): its depreciation and its sale go there
        a.CostCenterID = r.CostCenterID;
        await db.SaveChangesAsync();
        await SyncAsync(user);                       // the purchase entry
        return ("", a.AssetID);
    }

    /// <summary>DeleteAsset.</summary>
    public async Task<string> DeleteAsync(ActingUser user, int assetId)
    {
        string msg = await CanAssetsAsync(user.EmployeeID, AssetsForm, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var a = await db.FixedAssets.FirstOrDefaultAsync(x => x.AssetID == assetId);
        if (a is null)
        {
            return "السجل غير موجود.";
        }
        msg = await LockedAsync(db, a);
        if (msg.Length > 0)
        {
            return msg;
        }
        var before = Audit.Snapshot("FixedAssets", a);         // the record as it was (modAudit)
        db.FixedAssets.Remove(a);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "FIXED_ASSET_DELETE", "FixedAssets", assetId, before);
        await db.SaveChangesAsync();
        return await SyncAsync(user);
    }

    /// <summary>DisposeAsset: sold or scrapped, no depreciation from the month of the disposal; WithVAT = the price is before the output
    /// VAT, which the buyer pays on top and goes to 2200.</summary>
    public async Task<string> DisposeAsync(ActingUser user, int assetId, DisposalRequest r, DateTime? today = null)
    {
        string msg = await CanAssetsAsync(user.EmployeeID, AssetsForm, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        var day = (today ?? DateTime.Today).Date;
        await using var db = await factory.CreateDbContextAsync();
        var a = await db.FixedAssets.FirstOrDefaultAsync(x => x.AssetID == assetId);
        string to = r.DisposalTo ?? "";
        if (a is null || a.Status != "ACTIVE")
        {
            msg = "الأصل غير موجود أو مستبعد.";
        }
        else if (r.DisposalDate is null)
        {
            msg = "اكتب تاريخ البيع أو الاستبعاد.";
        }
        else if (r.DisposalDate.Value.Date > day)
        {
            msg = "التاريخ بعد اليوم.";
        }
        else if (r.DisposalDate.Value.Date < a.PurchaseDate.Date)
        {
            msg = "التاريخ قبل تاريخ الشراء.";
        }
        else if (r.Proceeds < 0)
        {
            msg = "ثمن البيع لا يكون سالبًا.";
        }
        else if (to == "NONE" && r.Proceeds != 0)
        {
            msg = "اختر أين استُلم ثمن البيع (بنك أو صندوق).";
        }
        else if (to == "BANK" && r.BankID is null)
        {
            msg = "اختر البنك.";
        }
        else if (to == "CASHBOX" && r.CashBoxID is null)
        {
            msg = "اختر الصندوق.";
        }
        else if (to != "NONE" && to != "BANK" && to != "CASHBOX")
        {
            msg = "اختر طريقة الاستبعاد.";
        }
        else if (to != "NONE" && r.Proceeds == 0)
        {
            msg = "اكتب ثمن البيع، أو اختر «استبعاد بدون ثمن».";
        }
        else if (r.WithVAT && r.Proceeds == 0)
        {
            msg = "الضريبة على ثمن البيع فقط.";
        }
        if (msg.Length == 0)
        {
            if (await DepreciatedFromAsync(db, assetId, r.DisposalDate!.Value) is { } later)
            {
                msg = "للأصل إهلاك مسجل حتى " + GDate(later) + ": احذف قيود الإهلاك من شهر الاستبعاد أولًا.";
            }
        }
        if (msg.Length == 0)
        {
            if (await LastEventAsync(db, assetId) is { } later && r.DisposalDate!.Value.Date < later)
            {
                msg = "للأصل إعادة تقييم أو نقل في " + GDate(later) + ": التاريخ لا يكون قبله.";
            }
        }
        if (msg.Length == 0)
        {
            msg = await ClosedAsync(db, r.DisposalDate!.Value);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        decimal vat = r.WithVAT ? RepService.RoundMoney(r.Proceeds * (await SettingsReader.ReadAsync(db)).VATRate) : 0;
        a!.Status = "DISPOSED";
        a.DisposalDate = r.DisposalDate!.Value.Date;
        a.DisposalProceeds = r.Proceeds;
        a.DisposalVAT = vat;
        a.DisposalTo = to;
        a.DisposalBankID = to == "BANK" ? r.BankID ?? 0 : null;
        a.DisposalCashBoxID = to == "CASHBOX" ? r.CashBoxID ?? 0 : null;
        a.DisposalAccumDep = await DepreciatedAsync(db, a);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "FIXED_ASSET_DISPOSE", "FixedAssets", N(assetId), r.Proceeds.ToString("0.00", CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return await SyncAsync(user);
    }

    /// <summary>UndoDisposal.</summary>
    public async Task<string> UndoDisposalAsync(ActingUser user, int assetId)
    {
        string msg = await CanAssetsAsync(user.EmployeeID, AssetsForm, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var a = await db.FixedAssets.FirstOrDefaultAsync(x => x.AssetID == assetId);
        if (a is null || a.Status != "DISPOSED")
        {
            return "الأصل غير مستبعد.";
        }
        msg = await ClosedAsync(db, a.DisposalDate ?? a.PurchaseDate);
        if (msg.Length > 0)
        {
            return msg;
        }
        a.Status = "ACTIVE";
        a.DisposalDate = null;
        a.DisposalProceeds = 0;
        a.DisposalTo = null;
        a.DisposalBankID = null;
        a.DisposalCashBoxID = null;
        a.DisposalAccumDep = 0;
        a.DisposalVAT = 0;
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "FIXED_ASSET_UNDISPOSE", "FixedAssets", N(assetId));
        await db.SaveChangesAsync();
        return await SyncAsync(user);
    }

    // ------------------------------------------------------------------ reading the assets

    /// <summary>FixedAssetsQuery: every asset with its figures (the instalment as the query computes it), newest first.</summary>
    public async Task<List<AssetRow>> AssetsAsync(bool english, string? search = null, bool activeOnly = false)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await RowsAsync(db, english, null, search, activeOnly);
    }

    private static async Task<List<AssetRow>> RowsAsync(RetailDbContext db, bool english, int? assetId, string? search, bool activeOnly)
    {
        var q = db.FixedAssets.AsNoTracking().AsQueryable();
        if (assetId is { } id)
        {
            q = q.Where(a => a.AssetID == id);
        }
        if (activeOnly)
        {
            q = q.Where(a => a.Status == "ACTIVE");
        }
        string s = (search ?? "").Trim();
        if (s.Length > 0)
        {
            q = q.Where(a => a.AssetName.Contains(s) || a.AssetCode.Contains(s));
        }
        var assets = await q.OrderByDescending(a => a.AssetID).Take(1000).ToListAsync();
        var ids = assets.Select(a => a.AssetID).ToList();
        var deps = (await db.AssetDepreciations.AsNoTracking().Where(d => ids.Contains(d.AssetID)).Select(d => new { d.AssetID, d.Amount })
                                                .ToListAsync())
            .GroupBy(d => d.AssetID).ToDictionary(g => g.Key, g => (Sum: g.Sum(d => d.Amount), Count: g.Count()));
        var revals = await db.AssetRevaluations.AsNoTracking().Where(r => ids.Contains(r.AssetID)).ToListAsync();
        var accounts = await db.Accounts.AsNoTracking().Where(a => a.Level2Code == 12)
                                        .ToDictionaryAsync(a => a.AccountCode, a => Name(a.AccountName, a.AccountNameEn, english));
        var centers = await db.CostCenters.AsNoTracking().ToDictionaryAsync(c => c.CostCenterID, c => Name(c.CenterName, c.CenterNameEn, english));
        var rows = new List<AssetRow>();
        foreach (var a in assets)
        {
            var (sumDep, depCount) = deps.TryGetValue(a.AssetID, out var d) ? d : (0m, 0);
            var mine = revals.Where(r => r.AssetID == a.AssetID).ToList();
            decimal reval = mine.Sum(r => r.ValueChange);
            decimal book = a.Cost + reval - a.OpeningAccumDep - sumDep;
            var last = mine.OrderByDescending(r => r.RevalDate).ThenByDescending(r => r.RevaluationID).FirstOrDefault();
            decimal monthly;
            if (a.DepMethod == "DB")
            {
                double rate = a.DepRate > 0 ? (double)a.DepRate : 24.0 / a.UsefulLifeMonths;
                monthly = (decimal)Math.Round((double)book * rate / 12, 2, MidpointRounding.ToEven);
            }
            else
            {
                monthly = last is null ? MonthlyDepreciation(a.Cost, a.SalvageValue, a.UsefulLifeMonths)
                                       : MonthlyDepreciation(last.NewValue, a.SalvageValue, last.MonthsLeft);
            }
            rows.Add(new AssetRow(a.AssetID, a.AssetCode, a.AssetName, a.AssetAccount, accounts.GetValueOrDefault(a.AssetAccount, ""), a.PurchaseDate,
                                  a.Cost, a.SalvageValue, a.UsefulLifeMonths, a.Status, a.DepMethod, reval, a.OpeningAccumDep + sumDep, book, monthly,
                                  depCount, a.DisposalDate, a.DisposalProceeds, a.CostCenterID,
                                  a.CostCenterID is { } c && centers.TryGetValue(c, out var cn) ? cn : ""));
        }
        return rows;
    }

    /// <summary>AssetShow: the record and its line.</summary>
    public async Task<AssetView?> ShowAsync(int assetId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var a = await db.FixedAssets.AsNoTracking().FirstOrDefaultAsync(x => x.AssetID == assetId);
        if (a is null)
        {
            return null;
        }
        return new AssetView(a, (await RowsAsync(db, english, assetId, null, false)).Single());
    }

    /// <summary>The asset accounts (cboAssetAccount: the active posting sub-accounts of 12 except 1790).</summary>
    public async Task<List<AssetChoice>> AssetAccountsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Accounts.AsNoTracking().Where(a => a.IsPosting && a.IsActive && a.AccountType == "ASSET" && a.Level2Code == 12 &&
                                                            a.AccountCode != AccumDepreciation).OrderBy(a => a.AccountCode).ToListAsync())
            .Select(a => new AssetChoice(a.AccountCode, N(a.AccountCode) + " " + Name(a.AccountName, a.AccountNameEn, english))).ToList();
    }

    /// <summary>The counter accounts (cboCounter: active posting accounts; CounterAccountProblem decides).</summary>
    public async Task<List<AssetChoice>> CounterAccountsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Accounts.AsNoTracking().Where(a => a.IsPosting && a.IsActive).OrderBy(a => a.AccountCode).ToListAsync())
            .Select(a => new AssetChoice(a.AccountCode, N(a.AccountCode) + " " + Name(a.AccountName, a.AccountNameEn, english))).ToList();
    }

    /// <summary>The active banks, boxes and cost centres of the combos.</summary>
    public async Task<(List<AssetChoice> Banks, List<AssetChoice> Boxes, List<AssetChoice> Centers)> ChoicesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var banks = (await db.Banks.AsNoTracking().Where(b => b.IsActive).ToListAsync())
            .Select(b => new AssetChoice(b.BankID, Name(b.BankName, b.BankNameEn, english))).OrderBy(b => b.Name).ToList();
        var boxes = (await db.CashBoxes.AsNoTracking().Where(b => b.IsActive).ToListAsync())
            .Select(b => new AssetChoice(b.CashBoxID, Name(b.BoxName, b.BoxNameEn, english))).OrderBy(b => b.Name).ToList();
        var centers = (await db.CostCenters.AsNoTracking().Where(c => c.IsActive).ToListAsync())
            .Select(c => new AssetChoice(c.CostCenterID, Name(c.CenterName, c.CenterNameEn, english))).OrderBy(c => c.Name).ToList();
        return (banks, boxes, centers);
    }

    /// <summary>AssetNew: the bank and the cost centre a new asset starts with (DefaultBankID, CostCenterFor).</summary>
    public async Task<(int? BankID, int? CostCenterID)> NewDefaultsAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return ((await SettingsReader.ReadAsync(db)).DefaultBankID, await SalesService.CostCenterForAsync(db, employeeId));
    }

    // ------------------------------------------------------------------ the monthly depreciation

    /// <summary>LastRunMonth.</summary>
    public static Task<DateTime?> LastRunMonthAsync(RetailDbContext db) => db.DepreciationRuns.MaxAsync(r => (DateTime?)r.RunMonth);

    /// <summary>NextRunMonth: after the last one, else the first month an asset starts (null = none).</summary>
    public static async Task<DateTime?> NextRunMonthAsync(RetailDbContext db)
    {
        if (await LastRunMonthAsync(db) is { } last)
        {
            return MonthEnd(MonthStart(last).AddMonths(1));
        }
        return await db.FixedAssets.MinAsync(a => (DateTime?)a.DepStartDate) is { } first ? MonthEnd(first) : null;
    }

    /// <summary>DepreciationFor: the depreciation of the asset in the month that ends on runMonth; after a revaluation from its new
    /// value over the months left, starting in its month.</summary>
    public static async Task<decimal> DepreciationForAsync(RetailDbContext db, int assetId, DateTime runMonth)
    {
        var a = await db.FixedAssets.AsNoTracking().FirstOrDefaultAsync(x => x.AssetID == assetId);
        if (a is null)
        {
            return 0;
        }
        if (!(a.DepStartDate.Date <= runMonth && a.PurchaseDate.Date <= runMonth && (a.Status == "ACTIVE" || (a.DisposalDate ?? DateTime.MinValue) > runMonth)))
        {
            return 0;
        }
        decimal remaining = await ValueAsync(db, a) - a.SalvageValue - await DepreciatedAsync(db, a);
        var lr = await db.AssetRevaluations.AsNoTracking().Where(r => r.AssetID == assetId && r.RevalDate <= runMonth)
                         .OrderByDescending(r => r.RevalDate).ThenByDescending(r => r.RevaluationID).FirstOrDefaultAsync();
        DateTime startMonth;
        int months;
        decimal baseValue;
        if (lr is null)
        {
            startMonth = MonthStart(a.DepStartDate);
            months = a.UsefulLifeMonths;
            baseValue = a.Cost;
        }
        else
        {
            startMonth = MonthStart(lr.RevalDate);
            months = lr.MonthsLeft;
            baseValue = lr.NewValue;
        }
        decimal monthly;
        if (a.DepMethod == "DB")
        {
            double yearRate = (double)a.DepRate;
            if (yearRate <= 0)
            {
                yearRate = 24.0 / a.UsefulLifeMonths;          // twice the straight line rate
            }
            monthly = (decimal)Math.Round((double)(remaining + a.SalvageValue) * yearRate / 12, 2, MidpointRounding.ToEven);
            if (runMonth >= MonthEnd(startMonth.AddMonths(months - 1)))
            {
                monthly = remaining;                           // its last month
            }
        }
        else
        {
            monthly = MonthlyDepreciation(baseValue, a.SalvageValue, months);
        }
        if (monthly > remaining)
        {
            monthly = remaining;
        }
        if (remaining - monthly < 1)
        {
            monthly = remaining;                               // the rounding cents in the last month
        }
        return monthly > 0 ? monthly : 0;
    }

    /// <summary>DepreciationRefresh: what the next month will record.</summary>
    public async Task<DepreciationPreview> PreviewAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var next = await NextRunMonthAsync(db);
        var lines = new List<DepreciationPreviewRow>();
        if (next is { } m)
        {
            foreach (var a in await db.FixedAssets.AsNoTracking().OrderBy(a => a.AssetID).Select(a => new { a.AssetID, a.AssetName }).ToListAsync())
            {
                decimal amount = await DepreciationForAsync(db, a.AssetID, m);
                if (amount > 0)
                {
                    lines.Add(new DepreciationPreviewRow(a.AssetID, a.AssetName, amount));
                }
            }
        }
        return new DepreciationPreview(next, await LastRunMonthAsync(db), lines, lines.Sum(l => l.Amount));
    }

    /// <summary>lstRuns: the months recorded, the latest first.</summary>
    public async Task<List<DepreciationRunRow>> RunsAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var counts = (await db.AssetDepreciations.AsNoTracking().Select(d => d.RunID).ToListAsync()).GroupBy(x => x).ToDictionary(g => g.Key, g => g.Count());
        var runs = await (from r in db.DepreciationRuns.AsNoTracking()
                          join e in db.Employees on r.EmployeeID equals e.EmployeeID into ee
                          from e in ee.DefaultIfEmpty()
                          orderby r.RunMonth descending
                          select new { r.RunID, r.RunNumber, r.RunMonth, r.TotalAmount, Name = e == null ? "" : e.EmployeeName }).ToListAsync();
        return runs.Select(r => new DepreciationRunRow(r.RunID, r.RunNumber, r.RunMonth, r.TotalAmount, counts.GetValueOrDefault(r.RunID), r.Name))
                   .ToList();
    }

    /// <summary>RecordDepreciation: the entry of one month (the next one to record).</summary>
    public async Task<(string Message, int RunID)> RecordAsync(ActingUser user, DateTime runMonth, DateTime? today = null)
    {
        string msg = await CanAssetsAsync(user.EmployeeID, DepreciationForm, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return (msg, 0);
        }
        runMonth = MonthEnd(runMonth);
        await using var db = await factory.CreateDbContextAsync();
        var next = await NextRunMonthAsync(db);
        if (next is null)
        {
            msg = "لا توجد أصول ثابتة.";
        }
        else if (runMonth != next)
        {
            msg = "الشهر التالي للإهلاك هو " + Month(next.Value) + ": الأشهر تُسجَّل بالترتيب.";
        }
        else if (runMonth > (today ?? DateTime.Today).Date)
        {
            msg = "يُسجَّل إهلاك الشهر في آخر يوم منه أو بعده.";
        }
        else
        {
            msg = await ClosedAsync(db, runMonth);
        }
        if (msg.Length > 0)
        {
            return (msg, 0);
        }
        var run = new DepreciationRuns
        {
            RunNumber = await NumberSequences.NextNumberAsync(db, "DEPRECIATION"),
            RunMonth = runMonth,
            TotalAmount = 0,
            EmployeeID = user.EmployeeID,
        };
        db.DepreciationRuns.Add(run);
        await db.SaveChangesAsync();
        decimal total = 0;
        short n = 0;
        foreach (var a in await db.FixedAssets.AsNoTracking().OrderBy(a => a.AssetID).Select(a => new { a.AssetID, a.CostCenterID }).ToListAsync())
        {
            decimal amount = await DepreciationForAsync(db, a.AssetID, runMonth);
            if (amount > 0)
            {
                n++;
                db.AssetDepreciations.Add(new AssetDepreciations
                {
                    RunID = run.RunID, LineNo = n, AssetID = a.AssetID, Amount = amount,
                    DepCenter = a.CostCenterID ?? 0,             // stays there after a transfer
                });
                total += amount;
            }
        }
        run.TotalAmount = total;
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "DEPRECIATION", "DepreciationRuns", runMonth.ToString("yyyy-MM", CultureInfo.InvariantCulture),
                        total.ToString("0.00", CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return (await SyncAsync(user), run.RunID);
    }

    /// <summary>RecordDepreciationThrough: every month not recorded yet until lastMonth.</summary>
    public async Task<(string Message, int Months)> RecordThroughAsync(ActingUser user, DateTime lastMonth, DateTime? today = null)
    {
        int months = 0;
        DateTime? m;
        await using (var db = await factory.CreateDbContextAsync())
        {
            m = await NextRunMonthAsync(db);
        }
        while (m is { } month)
        {
            if (month > MonthEnd(lastMonth))
            {
                break;
            }
            var (msg, id) = await RecordAsync(user, month, today);
            if (id == 0)
            {
                return (msg, months);
            }
            months++;
            await using var db = await factory.CreateDbContextAsync();
            m = await NextRunMonthAsync(db);
        }
        return (months == 0 ? "لا توجد أشهر لم تُسجَّل حتى " + Month(lastMonth) + "." : "", months);
    }

    /// <summary>DeleteLastRun.</summary>
    public async Task<string> DeleteLastRunAsync(ActingUser user)
    {
        string msg = await CanAssetsAsync(user.EmployeeID, DepreciationForm, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var last = await db.DepreciationRuns.OrderByDescending(r => r.RunMonth).FirstOrDefaultAsync();
        if (last is null)
        {
            return "لا توجد قيود إهلاك.";
        }
        var assetIds = await db.AssetDepreciations.Where(d => d.RunID == last.RunID).Select(d => d.AssetID).ToListAsync();
        if (await db.FixedAssets.AnyAsync(a => assetIds.Contains(a.AssetID) && a.Status == "DISPOSED"))
        {
            return "في القيد أصل مستبعد بعده: ألغِ الاستبعاد أولًا.";
        }
        if (await db.AssetRevaluations.AnyAsync(v => assetIds.Contains(v.AssetID) && v.RevalDate > last.RunMonth) ||
            await db.AssetTransfers.AnyAsync(v => assetIds.Contains(v.AssetID) && v.TransferDate > last.RunMonth))
        {
            return "لأصل في القيد إعادة تقييم أو نقل بعده: احذفها أولًا.";
        }
        msg = await ClosedAsync(db, last.RunMonth);
        if (msg.Length > 0)
        {
            return msg;
        }
        var before = Audit.Snapshot("DepreciationRuns", last);            // the record as it was (modAudit)
        db.AssetDepreciations.RemoveRange(await db.AssetDepreciations.Where(d => d.RunID == last.RunID).ToListAsync());   // lines cascade
        db.DepreciationRuns.Remove(last);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "DEPRECIATION_DELETE", "DepreciationRuns", last.RunID, before);
        await db.SaveChangesAsync();
        return await SyncAsync(user);
    }

    // ------------------------------------------------------------------ revaluation and transfer between cost centres (docs/65)

    /// <summary>AssetEventProblem: an asset in use, a day it owned it, no depreciation from that month on, not before its last
    /// revaluation or transfer, in an open period.</summary>
    private static async Task<string> EventProblemAsync(RetailDbContext db, FixedAssets? a, DateTime? eventDate, DateTime today)
    {
        string p = "";
        if (a is null || a.Status != "ACTIVE")
        {
            p = "اختر أصلًا قائمًا (غير مستبعد).";
        }
        else if (eventDate is null)
        {
            p = "اكتب التاريخ.";
        }
        else if (eventDate.Value.Date > today)
        {
            p = "التاريخ بعد اليوم.";
        }
        else if (eventDate.Value.Date < a.PurchaseDate.Date)
        {
            p = "التاريخ قبل تاريخ الشراء.";
        }
        if (p.Length == 0 && await DepreciatedFromAsync(db, a!.AssetID, eventDate!.Value) is { } later)
        {
            p = "للأصل إهلاك مسجل حتى " + GDate(later) + ": احذف قيود الإهلاك من شهر هذا التاريخ أولًا.";
        }
        if (p.Length == 0 && await LastEventAsync(db, a!.AssetID) is { } last && eventDate!.Value.Date < last)
        {
            p = "للأصل إعادة تقييم أو نقل في " + GDate(last) + ": التاريخ لا يكون قبله.";
        }
        if (p.Length == 0)
        {
            p = await ClosedAsync(db, eventDate!.Value);
        }
        return p;
    }

    private static int MonthsBetween(DateTime from, DateTime to) => (to.Year - from.Year) * 12 + to.Month - from.Month;

    /// <summary>RevalMonthsLeft: the months of life left from the month of a day (at least 1).</summary>
    public static async Task<int> RevalMonthsLeftAsync(RetailDbContext db, int assetId, DateTime onDay)
    {
        var last = await db.AssetRevaluations.AsNoTracking().Where(r => r.AssetID == assetId)
                           .OrderByDescending(r => r.RevalDate).ThenByDescending(r => r.RevaluationID).FirstOrDefaultAsync();
        int n;
        if (last is null)
        {
            var a = await db.FixedAssets.AsNoTracking().FirstOrDefaultAsync(x => x.AssetID == assetId);
            n = a is null ? 0 : a.UsefulLifeMonths - MonthsBetween(a.DepStartDate, onDay);
        }
        else
        {
            n = last.MonthsLeft - MonthsBetween(last.RevalDate, onDay);
        }
        return n < 1 ? 1 : n;
    }

    /// <summary>RevalueAsset: a rise first takes back the impairment losses of the asset (5660), the rest goes to the surplus (3500);
    /// a fall first uses the surplus of the asset, the rest is a loss (5660).</summary>
    public async Task<(string Message, int RevaluationID)> RevalueAsync(ActingUser user, int assetId, DateTime? revalDate, decimal newValue,
                                                                        int monthsLeft, string? notes, DateTime? today = null)
    {
        string p = await CanAssetsAsync(user.EmployeeID, ChangesForm, ScreenAction.Add);
        await using var db = await factory.CreateDbContextAsync();
        var a = await db.FixedAssets.FirstOrDefaultAsync(x => x.AssetID == assetId);
        if (p.Length == 0)
        {
            p = await EventProblemAsync(db, a, revalDate, (today ?? DateTime.Today).Date);
        }
        decimal before = 0;
        if (p.Length == 0)
        {
            before = await BookValueAsync(db, a!);
            if (newValue < a!.SalvageValue)
            {
                p = "القيمة الجديدة أقل من القيمة المتبقية للأصل.";
            }
            else if (newValue == before)
            {
                p = "القيمة الجديدة تساوي القيمة الدفترية " + Money(before) + ".";
            }
            else if (monthsLeft <= 0)
            {
                p = "العمر الباقي شهر على الأقل.";
            }
        }
        if (p.Length > 0)
        {
            return (p, 0);
        }
        decimal amount = newValue - before, part, surplus, loss;
        if (amount > 0)
        {
            part = await db.AssetRevaluations.Where(r => r.AssetID == assetId).SumAsync(r => (decimal?)r.LossPart) ?? 0;
            if (part > amount)
            {
                part = amount;
            }
            if (part < 0)
            {
                part = 0;
            }
            loss = -part;
            surplus = amount - part;
        }
        else
        {
            part = await db.AssetRevaluations.Where(r => r.AssetID == assetId).SumAsync(r => (decimal?)r.SurplusPart) ?? 0;
            if (part > -amount)
            {
                part = -amount;
            }
            if (part < 0)
            {
                part = 0;
            }
            surplus = -part;
            loss = -amount - part;
        }
        var v = new AssetRevaluations
        {
            RevalNumber = await NumberSequences.NextNumberAsync(db, "ASSET_REVAL"),
            AssetID = assetId,
            RevalDate = revalDate!.Value.Date,
            BookValueBefore = before,
            NewValue = newValue,
            ValueChange = amount,
            SurplusPart = surplus,
            LossPart = loss,
            MonthsLeft = (short)monthsLeft,
            RevalCenter = a!.CostCenterID ?? 0,
            Notes = string.IsNullOrWhiteSpace(notes) ? null : SalesService.Clip(notes.Trim(), 255),
            EmployeeID = user.EmployeeID,
        };
        db.AssetRevaluations.Add(v);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "ASSET_REVAL", "AssetRevaluations", N(v.RevaluationID), amount.ToString("0.00", CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return (await SyncAsync(user), v.RevaluationID);
    }

    /// <summary>DeleteLastRevaluation.</summary>
    public async Task<string> DeleteLastRevaluationAsync(ActingUser user, int assetId)
    {
        string p = await CanAssetsAsync(user.EmployeeID, ChangesForm, ScreenAction.Delete);
        await using var db = await factory.CreateDbContextAsync();
        if (p.Length == 0 && !await db.FixedAssets.AnyAsync(a => a.AssetID == assetId && a.Status == "ACTIVE"))
        {
            p = "الأصل مستبعد: ألغِ الاستبعاد أولًا.";
        }
        AssetRevaluations? last = null;
        if (p.Length == 0)
        {
            last = await db.AssetRevaluations.Where(r => r.AssetID == assetId).OrderByDescending(r => r.RevalDate)
                           .ThenByDescending(r => r.RevaluationID).FirstOrDefaultAsync();
            if (last is null)
            {
                p = "لا توجد إعادة تقييم للأصل.";
            }
        }
        if (p.Length == 0)
        {
            if (await DepreciatedFromAsync(db, assetId, last!.RevalDate) is { } later)
            {
                p = "للأصل إهلاك مسجل حتى " + GDate(later) + ": احذف قيود الإهلاك من شهر إعادة التقييم أولًا.";
            }
            else if (await db.AssetTransfers.AnyAsync(t => t.AssetID == assetId && t.TransferDate >= last.RevalDate))
            {
                p = "للأصل نقل في يوم إعادة التقييم أو بعده: احذف النقل أولًا.";
            }
            else
            {
                p = await ClosedAsync(db, last.RevalDate);
            }
        }
        if (p.Length > 0)
        {
            return p;
        }
        var before = Audit.Snapshot("AssetRevaluations", last!);
        db.AssetRevaluations.Remove(last!);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "ASSET_REVAL_DELETE", "AssetRevaluations", last!.RevaluationID, before);
        await db.SaveChangesAsync();
        return await SyncAsync(user);
    }

    /// <summary>TransferAsset: the asset goes to another cost centre (null = none): its value and accumulated depreciation move with an
    /// entry, its depreciation from the month of the transfer goes to the new centre.</summary>
    public async Task<(string Message, int TransferID)> TransferAsync(ActingUser user, int assetId, DateTime? transferDate, int? toCenter,
                                                                      string? notes, DateTime? today = null)
    {
        string p = await CanAssetsAsync(user.EmployeeID, ChangesForm, ScreenAction.Add);
        await using var db = await factory.CreateDbContextAsync();
        var a = await db.FixedAssets.FirstOrDefaultAsync(x => x.AssetID == assetId);
        if (p.Length == 0)
        {
            p = await EventProblemAsync(db, a, transferDate, (today ?? DateTime.Today).Date);
        }
        int? fromCenter = a?.CostCenterID;
        if (p.Length == 0)
        {
            if ((fromCenter ?? 0) == (toCenter ?? 0))
            {
                p = "الأصل على هذا المركز.";
            }
            else if (toCenter is { } c && !await db.CostCenters.AnyAsync(x => x.IsActive && x.CostCenterID == c))
            {
                p = "مركز التكلفة غير نشط.";
            }
        }
        if (p.Length > 0)
        {
            return (p, 0);
        }
        // the depreciation recorded before stays on the centre it was on
        foreach (var d in await db.AssetDepreciations.Where(d => d.AssetID == assetId && d.DepCenter == null).ToListAsync())
        {
            d.DepCenter = fromCenter ?? 0;
        }
        var t = new AssetTransfers
        {
            TransferNumber = await NumberSequences.NextNumberAsync(db, "ASSET_TRANSFER"),
            AssetID = assetId,
            TransferDate = transferDate!.Value.Date,
            FromCenterID = fromCenter,
            ToCenterID = toCenter,
            AssetValue = await ValueAsync(db, a!),
            AccumDep = await DepreciatedAsync(db, a!),
            Notes = string.IsNullOrWhiteSpace(notes) ? null : SalesService.Clip(notes.Trim(), 255),
            EmployeeID = user.EmployeeID,
        };
        db.AssetTransfers.Add(t);
        await db.SaveChangesAsync();
        a!.CostCenterID = toCenter;
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "ASSET_TRANSFER", "AssetTransfers", N(t.TransferID), N(toCenter ?? 0));
        await db.SaveChangesAsync();
        return (await SyncAsync(user), t.TransferID);
    }

    /// <summary>DeleteLastTransfer: the asset goes back to the centre it came from.</summary>
    public async Task<string> DeleteLastTransferAsync(ActingUser user, int assetId)
    {
        string p = await CanAssetsAsync(user.EmployeeID, ChangesForm, ScreenAction.Delete);
        await using var db = await factory.CreateDbContextAsync();
        var a = await db.FixedAssets.FirstOrDefaultAsync(x => x.AssetID == assetId);
        if (p.Length == 0 && (a is null || a.Status != "ACTIVE"))
        {
            p = "الأصل مستبعد: ألغِ الاستبعاد أولًا.";
        }
        AssetTransfers? last = null;
        if (p.Length == 0)
        {
            last = await db.AssetTransfers.Where(t => t.AssetID == assetId).OrderByDescending(t => t.TransferDate)
                           .ThenByDescending(t => t.TransferID).FirstOrDefaultAsync();
            if (last is null)
            {
                p = "لا يوجد نقل للأصل.";
            }
        }
        if (p.Length == 0)
        {
            if (await DepreciatedFromAsync(db, assetId, last!.TransferDate) is { } later)
            {
                p = "للأصل إهلاك مسجل حتى " + GDate(later) + ": احذف قيود الإهلاك من شهر النقل أولًا.";
            }
            else if (await db.AssetRevaluations.AnyAsync(r => r.AssetID == assetId && r.RevalDate > last.TransferDate))
            {
                p = "للأصل إعادة تقييم بعد النقل: احذفها أولًا.";
            }
            else
            {
                p = await ClosedAsync(db, last.TransferDate);
            }
        }
        if (p.Length > 0)
        {
            return p;
        }
        var before = Audit.Snapshot("AssetTransfers", last!);
        db.AssetTransfers.Remove(last!);
        a!.CostCenterID = last!.FromCenterID;
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "ASSET_TRANSFER_DELETE", "AssetTransfers", last.TransferID, before);
        await db.SaveChangesAsync();
        return await SyncAsync(user);
    }

    /// <summary>AssetChangesRefresh: the asset, the months left of a revaluation on a day, its revaluations and transfers.</summary>
    public async Task<AssetChangesView?> ChangesAsync(int assetId, DateTime onDay, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var row = (await RowsAsync(db, english, assetId, null, false)).SingleOrDefault();
        if (row is null)
        {
            return null;
        }
        var centers = await db.CostCenters.AsNoTracking().ToDictionaryAsync(c => c.CostCenterID, c => Name(c.CenterName, c.CenterNameEn, english));
        string CenterOf(int? id) => id is { } c && centers.TryGetValue(c, out var n) ? n : "-";
        var revals = await db.AssetRevaluations.AsNoTracking().Where(r => r.AssetID == assetId)
                             .OrderByDescending(r => r.RevalDate).ThenByDescending(r => r.RevaluationID).ToListAsync();
        var transfers = await db.AssetTransfers.AsNoTracking().Where(t => t.AssetID == assetId)
                                .OrderByDescending(t => t.TransferDate).ThenByDescending(t => t.TransferID).ToListAsync();
        return new AssetChangesView(row, await RevalMonthsLeftAsync(db, assetId, onDay),
            revals.Select(r => new RevaluationRow(r.RevaluationID, r.RevalNumber, r.RevalDate, r.BookValueBefore, r.NewValue, r.ValueChange,
                                                  r.SurplusPart, r.LossPart, r.MonthsLeft, r.Notes)).ToList(),
            transfers.Select(t => new AssetTransferRow(t.TransferID, t.TransferNumber, t.TransferDate, CenterOf(t.FromCenterID),
                                                       CenterOf(t.ToCenterID), t.AssetValue, t.AccumDep, t.Notes)).ToList());
    }
}
