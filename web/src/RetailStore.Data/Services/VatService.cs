using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Data.Reports;

namespace RetailStore.Data.Services;

/// <summary>The figures of a return (the dictionary of VatPeriodTotals / VatReturnFigures): the twelve totals of the documents,
/// the corrections and the carried credit typed on the screen, and NetDue.</summary>
public sealed record VatFigures(decimal SalesStdAmount, decimal SalesStdAdjust, decimal SalesStdVAT, decimal SalesZeroAmount,
                                decimal SalesZeroAdjust, decimal SalesExemptAmount, decimal SalesExemptAdjust, decimal PurchStdAmount,
                                decimal PurchStdAdjust, decimal PurchStdVAT, decimal PurchZeroAmount, decimal PurchZeroAdjust,
                                decimal Corrections = 0, decimal CarriedCredit = 0, decimal NetDue = 0)
{
    /// <summary>modVat.VatNetDue: output VAT - input VAT + corrections - the credit carried from the last return.</summary>
    public decimal Net => SalesStdVAT - PurchStdVAT + Corrections - CarriedCredit;

    public static readonly VatFigures Zero = new(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0);
}

/// <summary>A line of lstBoxes (VatBoxRows): the box, its caption, the amount, the adjustments and the VAT (null = an empty cell);
/// Kind = the key of the box (SS, SZ, SE, ST, PS, PZ, PT, DUE, COR, CAR, NET, 0).</summary>
public sealed record VatBoxRow(int Box, string Caption, decimal? Amount, decimal? Adjust, decimal? Vat, string Kind);

/// <summary>A line of lstReturns (VAT_HISTORY), latest period first.</summary>
public sealed record VatHistoryRow(int VatReturnID, string ReturnNumber, DateTime PeriodFrom, DateTime PeriodTo, string Status,
                                   decimal NetDue, decimal PaidAmount, DateTime? FiledDate);

/// <summary>What frmVatReturn shows (VatCalculate / VatShowReturn): the return shown (VatReturnID null = not saved, the figures of
/// the documents now), its boxes, the state line (Info, Kind = primary / success / danger), and the fields of filing and payment as
/// the screen fills them.</summary>
public sealed record VatView(int? VatReturnID, string ReturnNumber, string Status, DateTime PeriodFrom, DateTime PeriodTo, VatFigures Figures,
                             IReadOnlyList<VatBoxRow> Boxes, string Info, string InfoKind, DateTime FiledDate, string FilingRef,
                             DateTime PaidDate, decimal? PaidAmount, int PayAccount, decimal PaidSoFar, int? EntryID, int? PaymentEntryID);

/// <summary>An account cboPayAccount offers (VatReturnLoad).</summary>
public sealed record VatPayAccount(int AccountCode, string AccountName);

/// <summary>modVat (plan 8, batch 8G-2, docs/101): the VAT return of a period from the documents (qryVatReturnTotals), the draft
/// (SaveVatDraft / DeleteVatDraft), the filing with its settlement entry (FileVatReturn / UnfileVatReturn, journal VAT_RETURN) and the
/// payment (PayVatReturn / CancelVatPayment, journal VAT_PAYMENT); the boxes of the Saudi return (16) or of the Egyptian form 10 (14).
/// Same checks, order and Arabic messages as the module.</summary>
public sealed class VatService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string Form = "frmVatReturn";
    public const int Settlement = 2250;

    /// <summary>VAT_KEYS_SA / VAT_KEYS_EG.</summary>
    public static readonly string[] KeysSA = ["SS", "0", "SZ", "0", "SE", "ST", "PS", "0", "0", "PZ", "0", "PT", "DUE", "COR", "CAR", "NET"];
    public static readonly string[] KeysEG = ["SS", "0", "SZ", "SE", "ST", "PS", "0", "0", "PZ", "PT", "DUE", "COR", "CAR", "NET"];

    /// <summary>VatBoxCaption: the boxes of the return of the Zakat, Tax and Customs Authority.</summary>
    public static readonly string[] CaptionsSA =
    [
        "المبيعات الخاضعة للنسبة الأساسية (15%)",
        "المبيعات للمواطنين (الخدمات الصحية الخاصة والتعليم الأهلي والمسكن الأول)",
        "المبيعات المحلية الخاضعة للنسبة الصفرية",
        "الصادرات",
        "المبيعات المعفاة",
        "إجمالي المبيعات",
        "المشتريات الخاضعة للنسبة الأساسية (مع المصروفات بفاتورة ضريبية)",
        "الاستيرادات الخاضعة للنسبة الأساسية والمدفوعة ضريبتها في الجمارك",
        "الاستيرادات الخاضعة للضريبة بآلية الاحتساب العكسي",
        "المشتريات الخاضعة للنسبة الصفرية",
        "المشتريات المعفاة",
        "إجمالي المشتريات",
        "إجمالي ضريبة القيمة المضافة المستحقة عن الفترة الحالية",
        "تصحيحات من الفترات السابقة",
        "ضريبة القيمة المضافة المرحَّلة من الفترات السابقة (رصيد دائن)",
        "صافي الضريبة المستحقة (سالب = مستردة)",
    ];

    /// <summary>VatBoxCaptionEG: the Egyptian monthly return (form 10).</summary>
    public static readonly string[] CaptionsEG =
    [
        "المبيعات المحلية الخاضعة للضريبة بالسعر العام",
        "مبيعات سلع وخدمات الجدول",
        "الصادرات (بسعر صفر)",
        "المبيعات المعفاة",
        "إجمالي المبيعات",
        "المشتريات المحلية الخاضعة للضريبة بالسعر العام (مع المصروفات بفاتورة ضريبية)",
        "الواردات من السلع (المسددة ضريبتها في الجمارك)",
        "الخدمات المستوردة من الخارج",
        "المشتريات المعفاة وغير الخاضعة",
        "إجمالي المشتريات",
        "ضريبة المبيعات ناقص الضريبة القابلة للخصم عن الشهر",
        "تسويات وتصحيحات من الفترات السابقة",
        "الرصيد الدائن المرحَّل من الشهر السابق",
        "صافي الضريبة المستحقة (سالب = رصيد دائن يُرحَّل للشهر التالي)",
    ];

    private static readonly int[] NotPayAccounts = [1300, 1400, 1410, 1420, 1430, 1500, 1600];

    private static string GDate(DateTime d) => StockService.GDate(d);

    private static string Money(decimal v) => v.ToString("#,##0.00", System.Globalization.CultureInfo.InvariantCulture);

    // ------------------------------------------------------------------ the figures

    /// <summary>VatBoxRows: the boxes of the country from the figures.</summary>
    public static List<VatBoxRow> BoxRows(string country, VatFigures d)
    {
        var keys = country == "EG" ? KeysEG : KeysSA;
        var captions = country == "EG" ? CaptionsEG : CaptionsSA;
        var rows = new List<VatBoxRow>();
        for (int i = 0; i < keys.Length; i++)
        {
            decimal? amount = 0, adjust = 0, vat = 0;
            switch (keys[i])
            {
                case "SS": amount = d.SalesStdAmount; adjust = d.SalesStdAdjust; vat = d.SalesStdVAT; break;
                case "SZ": amount = d.SalesZeroAmount; adjust = d.SalesZeroAdjust; break;
                case "SE": amount = d.SalesExemptAmount; adjust = d.SalesExemptAdjust; break;
                case "ST":
                    amount = d.SalesStdAmount + d.SalesZeroAmount + d.SalesExemptAmount;
                    adjust = d.SalesStdAdjust + d.SalesZeroAdjust + d.SalesExemptAdjust;
                    vat = d.SalesStdVAT;
                    break;
                case "PS": amount = d.PurchStdAmount; adjust = d.PurchStdAdjust; vat = d.PurchStdVAT; break;
                case "PZ": amount = d.PurchZeroAmount; adjust = d.PurchZeroAdjust; break;
                case "PT":
                    amount = d.PurchStdAmount + d.PurchZeroAmount;
                    adjust = d.PurchStdAdjust + d.PurchZeroAdjust;
                    vat = d.PurchStdVAT;
                    break;
                case "DUE": amount = null; adjust = null; vat = d.SalesStdVAT - d.PurchStdVAT; break;
                case "COR": amount = null; adjust = null; vat = d.Corrections; break;
                case "CAR": amount = null; adjust = null; vat = d.CarriedCredit; break;
                case "NET": amount = null; adjust = null; vat = d.Net; break;
            }
            rows.Add(new VatBoxRow(i + 1, captions[i], amount, adjust, vat, keys[i]));
        }
        return rows;
    }

    /// <summary>VatPeriodTotals: qryVatReturnTotals of the period (SetPeriod), the corrections and carried credit 0.</summary>
    public static async Task<VatFigures> PeriodTotalsAsync(RetailDbContext db, DateTime from, DateTime to)
    {
        var p = new Dictionary<string, object?> { ["PeriodStart"] = from.Date, ["PeriodEnd"] = to.Date.AddDays(1) };
        var r = (await SavedQueryRunner.RunAsync(db, "qryVatReturnTotals", p, [], false)).FirstOrDefault();
        if (r is null)
        {
            return VatFigures.Zero;
        }
        return new VatFigures(r.Num("SalesStdAmount"), r.Num("SalesStdAdjust"), r.Num("SalesStdVAT"), r.Num("SalesZeroAmount"),
                              r.Num("SalesZeroAdjust"), r.Num("SalesExemptAmount"), r.Num("SalesExemptAdjust"), r.Num("PurchStdAmount"),
                              r.Num("PurchStdAdjust"), r.Num("PurchStdVAT"), r.Num("PurchZeroAmount"), r.Num("PurchZeroAdjust"));
    }

    /// <summary>VatReturnFigures: the figures saved on the return.</summary>
    public static VatFigures FiguresOf(VatReturns v) =>
        new(v.SalesStdAmount, v.SalesStdAdjust, v.SalesStdVAT, v.SalesZeroAmount, v.SalesZeroAdjust, v.SalesExemptAmount,
            v.SalesExemptAdjust, v.PurchStdAmount, v.PurchStdAdjust, v.PurchStdVAT, v.PurchZeroAmount, v.PurchZeroAdjust,
            v.Corrections, v.CarriedCredit, v.NetDue);

    /// <summary>SuggestedCarriedCredit: the credit (negative net) of the last filed return before the period.</summary>
    public static async Task<decimal> SuggestedCarriedCreditAsync(RetailDbContext db, DateTime from, int exceptId = 0)
    {
        var net = await db.VatReturns.AsNoTracking()
            .Where(v => v.Status == "FILED" && v.PeriodTo < from.Date && v.VatReturnID != exceptId)
            .OrderByDescending(v => v.PeriodTo).Select(v => (decimal?)v.NetDue).FirstOrDefaultAsync();
        return (net ?? 0) < 0 ? -net!.Value : 0;
    }

    /// <summary>VatOverlap: the number of another return whose period meets this one, else "".</summary>
    public static async Task<string> OverlapAsync(RetailDbContext db, DateTime from, DateTime to, int exceptId) =>
        await db.VatReturns.AsNoTracking()
            .Where(v => v.PeriodFrom <= to.Date && v.PeriodTo >= from.Date && v.VatReturnID != exceptId)
            .OrderBy(v => v.PeriodFrom).Select(v => v.ReturnNumber).FirstOrDefaultAsync() ?? "";

    /// <summary>VatDrift: how much the VAT of the documents of a filed period changed since the filing.</summary>
    public static async Task<decimal> DriftAsync(RetailDbContext db, VatReturns saved)
    {
        var live = await PeriodTotalsAsync(db, saved.PeriodFrom, saved.PeriodTo);
        return (live.SalesStdVAT - live.PurchStdVAT) - (saved.SalesStdVAT - saved.PurchStdVAT);
    }

    /// <summary>modEInvoice.EInvoiceOpenCount: the sales documents of the period the platform has not accepted.</summary>
    public static async Task<int> EInvoiceOpenCountAsync(RetailDbContext db, DateTime from, DateTime to)
    {
        var rows = await SavedQueryRunner.RunAsync(db, "qryEInvoiceDocs", new Dictionary<string, object?>(),
            [new QueryFilter("DocDate", ">=", from.Date), new QueryFilter("DocDate", "<", to.Date.AddDays(1))], false);
        return rows.Count(r => r.Text("EStatus") is "PENDING" or "SUBMITTED" or "REJECTED" or "INVALID");
    }

    private static async Task<string> StatusAsync(RetailDbContext db, int id) =>
        await db.VatReturns.AsNoTracking().Where(v => v.VatReturnID == id).Select(v => v.Status).FirstOrDefaultAsync() ?? "";

    private static Task<int?> EntryOfAsync(RetailDbContext db, string sourceType, int id) =>
        db.JournalEntries.AsNoTracking().Where(e => e.SourceType == sourceType && e.SourceID == id)
            .Select(e => (int?)e.EntryID).FirstOrDefaultAsync();

    /// <summary>The later filed return (FileVatReturn / UnfileVatReturn), else "".</summary>
    private static async Task<string> LaterFiledAsync(RetailDbContext db, DateTime periodTo) =>
        await db.VatReturns.AsNoTracking().Where(v => v.Status == "FILED" && v.PeriodFrom > periodTo)
            .OrderBy(v => v.PeriodFrom).Select(v => v.ReturnNumber).FirstOrDefaultAsync() ?? "";

    // ------------------------------------------------------------------ the permissions

    /// <summary>modVat.CanVat: the permission VAT_RETURN, then the action of the screen (ADD = save and file, EDIT = the payment,
    /// DELETE = delete and unfile).</summary>
    public async Task<string> CanVatAsync(int employeeId, ScreenAction action)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "VAT_RETURN"))
        {
            return "لا تملك صلاحية الإقرار الضريبي.";
        }
        if ((await permissions.ActionProblemAsync(employeeId, Form, action)).Length > 0)
        {
            return "لا تملك صلاحية " + (action == ScreenAction.Add ? "الحفظ والاعتماد"
                                       : action == ScreenAction.Edit ? "تسجيل السداد" : "الحذف وإلغاء الاعتماد")
                   + " في شاشة الإقرار الضريبي.";
        }
        return "";
    }

    // ------------------------------------------------------------------ the draft

    /// <summary>SaveVatDraft: a new draft (id 0) or the draft id with the figures of the documents now; carried null = the credit
    /// of the last filed return. Returns the message and the id of the draft.</summary>
    public async Task<(string Message, int Id)> SaveDraftAsync(ActingUser user, DateTime from, DateTime to, decimal corrections,
                                                                decimal? carried, int id = 0)
    {
        string msg = await CanVatAsync(user.EmployeeID, id == 0 ? ScreenAction.Add : ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return (msg, id);
        }
        await using var db = await factory.CreateDbContextAsync();
        return await WriteDraftAsync(db, user, from, to, corrections, carried, id);
    }

    /// <summary>WriteVatDraft.</summary>
    private static async Task<(string Message, int Id)> WriteDraftAsync(RetailDbContext db, ActingUser user, DateTime from, DateTime to,
                                                                        decimal corrections, decimal? carried, int id)
    {
        from = from.Date;
        to = to.Date;
        if (to < from)
        {
            return ("نهاية الفترة قبل بدايتها.", id);
        }
        if (id > 0 && await StatusAsync(db, id) != "DRAFT")
        {
            return ("الإقرار معتمد: لا تتغير قيمه. ألغِ الاعتماد أولًا إن كان التغيير مقصودًا.", id);
        }
        string other = await OverlapAsync(db, from, to, id);
        if (other.Length > 0)
        {
            return ("الفترة تتداخل مع الإقرار " + other + ".\n" + "لكل فترة ضريبية إقرار واحد.", id);
        }
        decimal credit = carried ?? await SuggestedCarriedCreditAsync(db, from, id);
        if (credit < 0)
        {
            return ("الرصيد الدائن المرحَّل لا يكون سالبًا.", id);
        }
        var d = (await PeriodTotalsAsync(db, from, to)) with { Corrections = corrections, CarriedCredit = credit };
        d = d with { NetDue = d.Net };

        VatReturns v;
        List<(string Field, string Caption, object? Value)>? before = null;
        if (id == 0)
        {
            v = new VatReturns { Status = "DRAFT" };
            db.VatReturns.Add(v);
        }
        else
        {
            v = await db.VatReturns.FirstAsync(x => x.VatReturnID == id);
            before = Audit.Snapshot("VatReturns", v);
        }
        string number = "VAT-" + to.ToString("yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture);
        v.ReturnNumber = number;
        v.PeriodFrom = from;
        v.PeriodTo = to;
        v.SalesStdAmount = d.SalesStdAmount;
        v.SalesStdAdjust = d.SalesStdAdjust;
        v.SalesStdVAT = d.SalesStdVAT;
        v.SalesZeroAmount = d.SalesZeroAmount;
        v.SalesZeroAdjust = d.SalesZeroAdjust;
        v.SalesExemptAmount = d.SalesExemptAmount;
        v.SalesExemptAdjust = d.SalesExemptAdjust;
        v.PurchStdAmount = d.PurchStdAmount;
        v.PurchStdAdjust = d.PurchStdAdjust;
        v.PurchStdVAT = d.PurchStdVAT;
        v.PurchZeroAmount = d.PurchZeroAmount;
        v.PurchZeroAdjust = d.PurchZeroAdjust;
        v.Corrections = d.Corrections;
        v.CarriedCredit = d.CarriedCredit;
        v.NetDue = d.NetDue;
        v.EmployeeID = user.EmployeeID;
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "VAT_DRAFT", "VatReturns", number);
        if (before is not null)
        {
            await LineAudit.EditedAsync(db, user, "VAT_EDIT", "VatReturns", v.VatReturnID, before, v);
        }
        await db.SaveChangesAsync();
        return ("", v.VatReturnID);
    }

    /// <summary>DeleteVatDraft.</summary>
    public async Task<string> DeleteDraftAsync(ActingUser user, int id)
    {
        string msg = await CanVatAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var v = await db.VatReturns.FirstOrDefaultAsync(x => x.VatReturnID == id);
        if (v is null || v.Status != "DRAFT")
        {
            return "تُحذف المسودة فقط. لإقرار معتمد استخدم «إلغاء الاعتماد» أولًا.";
        }
        var before = Audit.Snapshot("VatReturns", v);
        db.VatReturns.Remove(v);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "VAT_DELETE", "VatReturns", id, before);
        await db.SaveChangesAsync();
        return "";
    }

    // ------------------------------------------------------------------ the filing

    /// <summary>FileVatReturn: the draft rewritten from the documents, FILED on the day, then SyncJournal; back to a draft when the
    /// settlement entry could not be made.</summary>
    public async Task<string> FileAsync(ActingUser user, int id, DateTime filedDate, string? filingRef, DateTime? today = null)
    {
        var now = (today ?? DateTime.Today).Date;
        string msg = await CanVatAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        if (await StatusAsync(db, id) != "DRAFT")
        {
            return "الإقرار غير موجود أو معتمد بالفعل.";
        }
        var v = await db.VatReturns.AsNoTracking().FirstAsync(x => x.VatReturnID == id);
        filedDate = filedDate.Date;
        if (filedDate <= v.PeriodTo.Date)
        {
            msg = "يُعتمد الإقرار بعد انتهاء فترته: اختر تاريخًا بعد " + GDate(v.PeriodTo) + ".";
        }
        else if (filedDate > now)
        {
            msg = "تاريخ الاعتماد بعد اليوم.";
        }
        else
        {
            msg = StockService.ClosedPeriodProblem(filedDate, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        string later = await LaterFiledAsync(db, v.PeriodTo);
        if (later.Length > 0)
        {
            return "يوجد إقرار معتمد بعد هذه الفترة (" + later + "): الإقرارات تُعتمد بالترتيب.";
        }
        (msg, _) = await WriteDraftAsync(db, user, v.PeriodFrom, v.PeriodTo, v.Corrections, v.CarriedCredit, id);
        if (msg.Length > 0)
        {
            return msg;
        }
        string reference = (filingRef ?? "").Trim();
        var row = await db.VatReturns.FirstAsync(x => x.VatReturnID == id);
        row.Status = "FILED";
        row.FiledDate = filedDate;
        row.FilingRef = reference.Length > 0 ? reference[..Math.Min(30, reference.Length)] : null;
        row.EmployeeID = user.EmployeeID;
        await db.SaveChangesAsync();
        string sync = journal is null ? "" : (await journal.SyncAsync(user)).Message;
        await db.Entry(row).ReloadAsync();
        if (await EntryOfAsync(db, "VAT_RETURN", id) is null && row.SalesStdVAT - row.PurchStdVAT + row.Corrections != 0)
        {
            row.Status = "DRAFT";
            row.FiledDate = null;
            await db.SaveChangesAsync();
            return "تعذر إنشاء قيد التسوية:\n" + sync;
        }
        Audit.LogAction(db, user, "VAT_FILE", "VatReturns", row.ReturnNumber, filingRef ?? "");
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>UnfileVatReturn: back to a draft with the reason in the notes, the settlement entry removed by SyncJournal.</summary>
    public async Task<string> UnfileAsync(ActingUser user, int id, string? reason)
    {
        string msg = await CanVatAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var v = await db.VatReturns.FirstOrDefaultAsync(x => x.VatReturnID == id);
        if (v is null || v.Status != "FILED")
        {
            return "الإقرار غير معتمد.";
        }
        reason = (reason ?? "").Trim();
        if (reason.Length == 0)
        {
            return "اكتب سبب إلغاء الاعتماد في الملاحظات.";
        }
        if (v.PaidAmount != 0)
        {
            return "الإقرار مسدد: ألغِ السداد أولًا.";
        }
        string later = await LaterFiledAsync(db, v.PeriodTo);
        if (later.Length > 0)
        {
            return "ألغِ اعتماد الإقرار اللاحق (" + later + ") أولًا: رصيده المرحَّل قد يعتمد على هذا الإقرار.";
        }
        if (v.FiledDate is { } filed)
        {
            msg = StockService.ClosedPeriodProblem(filed, (await SettingsReader.ReadAsync(db)).ClosedThrough);
            if (msg.Length > 0)
            {
                return msg;
            }
        }
        v.Status = "DRAFT";
        v.FiledDate = null;
        v.Notes = reason[..Math.Min(255, reason.Length)];
        await db.SaveChangesAsync();
        if (journal is not null)
        {
            await journal.SyncAsync(user);
        }
        Audit.LogAction(db, user, "VAT_UNFILE", "VatReturns", id.ToString(System.Globalization.CultureInfo.InvariantCulture), reason);
        await db.SaveChangesAsync();
        return "";
    }

    // ------------------------------------------------------------------ the payment

    private static IQueryable<Accounts> PayAccountsOf(RetailDbContext db) =>
        db.Accounts.AsNoTracking().Where(a => a.IsPosting && a.AccountType == "ASSET" && a.Level2Code == 11 && (a.Level3Code ?? 0) != 1100
                                              && !NotPayAccounts.Contains(a.AccountCode)
                                              && !(a.AccountCode >= 140001 && a.AccountCode <= 149999));

    /// <summary>The accounts of cboPayAccount (VatReturnLoad), in the order of the tree.</summary>
    public async Task<List<VatPayAccount>> PayAccountsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await PayAccountsOf(db).OrderBy(a => a.TreeKey).Select(a => new { a.AccountCode, a.AccountName, a.AccountNameEn }).ToListAsync())
            .Select(a => new VatPayAccount(a.AccountCode, english && !string.IsNullOrWhiteSpace(a.AccountNameEn) ? a.AccountNameEn! : a.AccountName))
            .ToList();
    }

    /// <summary>VatPaymentAccountProblem.</summary>
    public static async Task<string> PaymentAccountProblemAsync(RetailDbContext db, int accountCode) =>
        await PayAccountsOf(db).AnyAsync(a => a.AccountCode == accountCode) ? "" : "اختر حساب البنك الذي سُدِّدت منه الضريبة.";

    /// <summary>PayVatReturn: the payment of a filed return (journal VAT_PAYMENT: settlement 2250 / the bank).</summary>
    public async Task<string> PayAsync(ActingUser user, int id, DateTime paidDate, decimal amount, int accountCode, DateTime? today = null)
    {
        var now = (today ?? DateTime.Today).Date;
        string msg = await CanVatAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var v = await db.VatReturns.FirstOrDefaultAsync(x => x.VatReturnID == id);
        if (v is null || v.Status != "FILED")
        {
            return "اعتمد الإقرار أولًا، ثم سجّل السداد.";
        }
        decimal due = v.NetDue;
        paidDate = paidDate.Date;
        if (due <= 0)
        {
            msg = "لا توجد ضريبة مستحقة للسداد في هذا الإقرار (الرصيد الدائن يُرحَّل للإقرار التالي).";
        }
        else if (amount <= 0 || amount > due)
        {
            msg = "المبلغ المسدد بين 0.01 و " + Money(due) + ".";
        }
        else if (v.FiledDate is { } filed && paidDate < filed.Date)
        {
            msg = "تاريخ السداد قبل تاريخ اعتماد الإقرار (" + GDate(filed) + ").";
        }
        else if (paidDate > now)
        {
            msg = "تاريخ السداد بعد اليوم.";
        }
        else
        {
            msg = await PaymentAccountProblemAsync(db, accountCode);
        }
        var closed = (await SettingsReader.ReadAsync(db)).ClosedThrough;
        if (msg.Length == 0)
        {
            msg = StockService.ClosedPeriodProblem(paidDate, closed);
        }
        if (msg.Length == 0 && v.PaidDate is { } old)
        {
            msg = StockService.ClosedPeriodProblem(old, closed);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        v.PaidDate = paidDate;
        v.PaidAmount = amount;
        v.PaidAccount = accountCode;
        await db.SaveChangesAsync();
        if (journal is not null)
        {
            await journal.SyncAsync(user);
        }
        Audit.LogAction(db, user, "VAT_PAY", "VatReturns", id.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        amount.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>CancelVatPayment.</summary>
    public async Task<string> CancelPaymentAsync(ActingUser user, int id)
    {
        string msg = await CanVatAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var v = await db.VatReturns.FirstOrDefaultAsync(x => x.VatReturnID == id && x.PaidAmount != 0);
        if (v?.PaidDate is not { } paid)
        {
            return "لا يوجد سداد مسجل لهذا الإقرار.";
        }
        msg = StockService.ClosedPeriodProblem(paid, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        if (msg.Length > 0)
        {
            return msg;
        }
        v.PaidDate = null;
        v.PaidAmount = 0;
        v.PaidAccount = null;
        await db.SaveChangesAsync();
        if (journal is not null)
        {
            await journal.SyncAsync(user);
        }
        Audit.LogAction(db, user, "VAT_UNPAY", "VatReturns", id.ToString(System.Globalization.CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return "";
    }

    // ------------------------------------------------------------------ the screen

    /// <summary>The quick periods of the screen: LASTMONTH (SetQuickPeriod) and LASTQUARTER (VatQuickPeriod).</summary>
    public static (DateTime From, DateTime To) QuickPeriod(string which, DateTime today)
    {
        if (which == "LASTQUARTER")
        {
            int q = (today.Month - 1) / 3;
            var start = new DateTime(today.Year, 1, 1).AddMonths(3 * q - 3);
            return (start, start.AddMonths(3).AddDays(-1));
        }
        var first = new DateTime(today.Year, today.Month, 1).AddMonths(-1);
        return (first, first.AddMonths(1).AddDays(-1));
    }

    private static string EInvoiceNote(int n) =>
        n > 0 ? "\n" + "تنبيه: " + n.ToString(System.Globalization.CultureInfo.InvariantCulture) + " فاتورة أو مرتجع في الفترة لم تقبلها منظومة "
                + "الفاتورة الإلكترونية بعد (شاشة الفاتورة الإلكترونية)." : "";

    private async Task<int> DefaultPayAccountAsync(RetailDbContext db, VatReturns? v)
    {
        if (v?.PaidAccount is { } a)
        {
            return a;
        }
        var bank = (await SettingsReader.ReadAsync(db)).DefaultBankID;
        return bank is { } b ? 120000 + b : 1200;
    }

    /// <summary>VatCalculate: the return of the period when one exists (a draft follows the documents: SaveVatDraft first), else the
    /// figures of the documents now with the suggested carried credit (not saved).</summary>
    public async Task<(string Message, VatView? View)> CalculateAsync(ActingUser user, DateTime? from, DateTime? to, DateTime? today = null)
    {
        if (from is null || to is null)
        {
            return ("أدخل بداية الفترة الضريبية ونهايتها.", null);
        }
        if (to.Value.Date < from.Value.Date)
        {
            return ("نهاية الفترة قبل بدايتها.", null);
        }
        await using var db = await factory.CreateDbContextAsync();
        var found = await db.VatReturns.AsNoTracking().FirstOrDefaultAsync(v => v.PeriodFrom == from.Value.Date && v.PeriodTo == to.Value.Date);
        if (found is not null)
        {
            if (found.Status == "DRAFT")
            {
                await SaveDraftAsync(user, found.PeriodFrom, found.PeriodTo, found.Corrections, found.CarriedCredit, found.VatReturnID);
            }
            return await ShowAsync(found.VatReturnID, today);
        }
        string country = await SettingsReader.CountryAsync(db);
        var d = await PeriodTotalsAsync(db, from.Value, to.Value);
        d = d with { CarriedCredit = await SuggestedCarriedCreditAsync(db, from.Value) };
        d = d with { NetDue = d.Net };
        string other = await OverlapAsync(db, from.Value, to.Value, 0);
        string info, kind;
        if (other.Length > 0)
        {
            info = "الفترة تتداخل مع الإقرار " + other + ": اختر فترة لا إقرار لها.";
            kind = "danger";
        }
        else
        {
            info = "إقرار غير محفوظ: الأرقام من المستندات الآن. احفظه مسودة أو اعتمده."
                   + EInvoiceNote(await EInvoiceOpenCountAsync(db, from.Value, to.Value));
            kind = "primary";
        }
        var now = (today ?? DateTime.Today).Date;
        return ("", new VatView(null, "", "", from.Value.Date, to.Value.Date, d, BoxRows(country, d), info, kind, now, "", now,
                                d.Net > 0 ? d.Net : null, await DefaultPayAccountAsync(db, null), 0, null, null));
    }

    /// <summary>VatShowReturn: a saved return with its state line (filed, paid, the drift since the filing, the e-invoices not
    /// accepted).</summary>
    public async Task<(string Message, VatView? View)> ShowAsync(int id, DateTime? today = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var v = await db.VatReturns.AsNoTracking().FirstOrDefaultAsync(x => x.VatReturnID == id);
        if (v is null)
        {
            return ("الإقرار غير موجود.", null);
        }
        var now = (today ?? DateTime.Today).Date;
        string country = await SettingsReader.CountryAsync(db);
        string info;
        if (v.Status == "FILED")
        {
            info = "الإقرار " + v.ReturnNumber + " معتمد في " + GDate(v.FiledDate ?? now);
            if (v.PaidAmount != 0)
            {
                info += "، مسدد " + Money(v.PaidAmount) + " في " + GDate(v.PaidDate ?? now);
            }
            else if (v.NetDue > 0)
            {
                info += "، غير مسدد";
            }
            decimal drift = await DriftAsync(db, v);
            if (drift != 0)
            {
                info += "\n" + "تغيرت ضريبة مستندات الفترة بعد الاعتماد بمقدار " + Money(drift) + ": أضفه في تصحيحات الإقرار التالي.";
            }
        }
        else
        {
            info = "مسودة الإقرار " + v.ReturnNumber + " (الأرقام من المستندات الآن)";
        }
        info += EInvoiceNote(await EInvoiceOpenCountAsync(db, v.PeriodFrom, v.PeriodTo));
        var d = FiguresOf(v);
        decimal? paidAmount = v.PaidAmount != 0 ? v.PaidAmount : v.NetDue > 0 ? v.NetDue : null;
        return ("", new VatView(v.VatReturnID, v.ReturnNumber, v.Status, v.PeriodFrom.Date, v.PeriodTo.Date, d, BoxRows(country, d), info,
                                v.Status == "FILED" ? "success" : "primary", v.FiledDate ?? now, v.FilingRef ?? "", v.PaidDate ?? now,
                                paidAmount, await DefaultPayAccountAsync(db, v), v.PaidAmount,
                                await EntryOfAsync(db, "VAT_RETURN", id), await EntryOfAsync(db, "VAT_PAYMENT", id)));
    }

    /// <summary>The boxes with the corrections and carried credit typed on the screen (VatShowNet of a return not filed).</summary>
    public static VatView Retyped(VatView view, string country, decimal corrections, decimal carried)
    {
        if (view.Status == "FILED")
        {
            return view;
        }
        var d = view.Figures with { Corrections = corrections, CarriedCredit = carried };
        d = d with { NetDue = d.Net };
        return view with { Figures = d, Boxes = BoxRows(country, d) };
    }

    /// <summary>lstReturns (VAT_HISTORY).</summary>
    public async Task<List<VatHistoryRow>> HistoryAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.VatReturns.AsNoTracking().OrderByDescending(v => v.PeriodFrom)
            .Select(v => new VatHistoryRow(v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.NetDue, v.PaidAmount, v.FiledDate))
            .ToListAsync();
    }

    /// <summary>modCountry.AppCountry.</summary>
    public async Task<string> CountryAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await SettingsReader.CountryAsync(db);
    }

    /// <summary>PrintVatReturn: the saved return (REPORT audit line VAT_RETURN) for the print page.</summary>
    public async Task<VatView?> PrintAsync(ActingUser user, int id)
    {
        var (_, view) = await ShowAsync(id);
        if (view is null)
        {
            return null;
        }
        await using var db = await factory.CreateDbContextAsync();
        Audit.LogAction(db, user, "REPORT", "VAT_RETURN", id.ToString(System.Globalization.CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return view;
    }
}
