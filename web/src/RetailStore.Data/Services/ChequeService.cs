using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;

namespace RetailStore.Data.Services;

/// <summary>A cheque entered on the page (frmCheques): Direction IN (from a customer) / OUT (to a supplier); PartyID = the customer or
/// the supplier; BankID = the bank it is drawn on (OUT, required) or none (IN).</summary>
public sealed record ChequeRequest(string Direction, int? PartyID, string? ChequeNo, string? DrawerBank, int? BankID, DateTime? IssueDate,
                                   DateTime? DueDate, decimal Amount, string? Notes);

/// <summary>A row of the list of frmCheques (ChequesQuery).</summary>
public sealed record ChequeRow(int ChequeID, string ChequeRef, string Direction, string PartyName, string ChequeNo, string? DrawerBank,
                               string? BankName, DateTime IssueDate, DateTime DueDate, decimal Amount, string Status, DateTime? StatusDate,
                               string? Notes);

/// <summary>The totals under the list (ChequesRefresh): under collection, due within 7 days, past due.</summary>
public sealed record ChequeTotals(decimal Pending, decimal DueSoon, decimal Late);

/// <summary>modCheque (plan 8, batch 8F-1, docs/98): received cheques (IN, from a customer: they pay his balance at once and wait in
/// 1250 until collected in a bank or bounced) and issued cheques (OUT, to a supplier: they pay his balance and wait in 2110 until the
/// bank pays them or they bounce). Journal sources CHEQUE / CHEQUE_STATUS through SyncJournal. Same checks, order and Arabic
/// messages as the module.</summary>
public sealed class ChequeService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string Form = "frmCheques";
    public static readonly string[] Shows = ["PENDING", "DUE", "COLLECTED", "BOUNCED", "ALL"];

    private async Task<string> SyncJournalAsync(ActingUser user) => journal is null ? "" : (await journal.SyncAsync(user)).Message;

    private static string Money(decimal v) => v.ToString("#,##0.00", System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>modCheque.CanCheques: the permission CHEQUES, then the action of the screen.</summary>
    private async Task<string> CanChequesAsync(int employeeId, ScreenAction action)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "CHEQUES"))
        {
            return "لا تملك صلاحية الشيكات.";
        }
        if ((await permissions.ActionProblemAsync(employeeId, Form, action)).Length > 0)
        {
            return "لا تملك صلاحية " + (action == ScreenAction.Add ? "تسجيل الشيكات" : action == ScreenAction.Edit ? "تحصيل الشيكات وارتدادها"
                                                                                                                  : "حذف الشيكات") + ".";
        }
        return "";
    }

    /// <summary>modCheque.MoveBalance: delta &gt; 0 = the customer owes more / the supplier is owed more (modSales.AdjustBalance).</summary>
    private static async Task MoveBalanceAsync(RetailDbContext db, string direction, int partyId, decimal delta)
    {
        if (direction == "IN")
        {
            var c = await db.Customers.FirstAsync(x => x.CustomerID == partyId);
            c.CurrentBalance += delta;
        }
        else
        {
            var s = await db.Suppliers.FirstAsync(x => x.SupplierID == partyId);
            s.CurrentBalance += delta;
        }
        await db.SaveChangesAsync();
    }

    private static StockResult Refused(string message) => new(SaveStatus.Refused, message);

    private static int PartyOf(Cheques q) => (q.Direction == "IN" ? q.CustomerID : q.SupplierID) ?? 0;

    private static Task<bool> ActiveBankAsync(RetailDbContext db, int bankId) => db.Banks.AnyAsync(b => b.IsActive && b.BankID == bankId);

    // ------------------------------------------------------------------ receive / issue

    /// <summary>modCheque.ChequeProblem ("" = fine); today = Date.</summary>
    public static async Task<string> ChequeProblemAsync(RetailDbContext db, ChequeRequest c, DateTime today)
    {
        string p = "";
        string word = c.Direction == "IN" ? "الاستلام" : "الإصدار";
        if (c.Direction != "IN" && c.Direction != "OUT")
        {
            p = "اختر نوع الشيك: وارد أو صادر.";
        }
        else if (c.PartyID is null)
        {
            p = c.Direction == "IN" ? "اختر العميل." : "اختر المورد.";
        }
        else if (c.Direction == "IN" && c.PartyID.Value == (await SettingsReader.ReadAsync(db)).DefaultCustomerID)
        {
            p = "لا يُسجَّل شيك على العميل النقدي.";
        }
        else if ((c.ChequeNo ?? "").Trim().Length == 0)
        {
            p = "اكتب رقم الشيك.";
        }
        else if (c.Amount <= 0)
        {
            p = "المبلغ يجب أن يكون أكبر من صفر.";
        }
        else if (c.IssueDate is null || c.DueDate is null)
        {
            p = "اكتب تاريخ " + word + " وتاريخ الاستحقاق.";
        }
        else if (c.IssueDate.Value.Date > today.Date)
        {
            p = "تاريخ " + word + " بعد اليوم.";
        }
        else if (c.DueDate.Value.Date < c.IssueDate.Value.Date)
        {
            p = "تاريخ الاستحقاق قبل تاريخ " + word + ".";
        }
        else if (c.Direction == "OUT" && c.BankID is null)
        {
            p = "اختر البنك المسحوب عليه الشيك.";
        }
        else if (c.BankID is { } bank && !await ActiveBankAsync(db, bank))
        {
            p = "البنك غير نشط.";
        }
        if (p.Length == 0 && c.Direction == "IN")
        {
            string no = (c.ChequeNo ?? "").Trim();
            if (await db.Cheques.AnyAsync(q => q.Direction == "IN" && q.CustomerID == c.PartyID && q.ChequeNo == no))
            {
                p = "هذا الشيك مسجل من قبل لنفس العميل.";
            }
        }
        if (p.Length == 0)
        {
            p = StockService.ClosedPeriodProblem(c.IssueDate!.Value, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        return p;
    }

    /// <summary>modCheque.PostCheque: CanCheques ADD, ChequeProblem, then in one transaction the number CHEQUE, the cheque PENDING and
    /// the balance of the party (the cheque pays it), then the audit row CHEQUE_IN / CHEQUE_OUT and SyncJournal.</summary>
    public async Task<StockResult> PostAsync(ActingUser user, ChequeRequest c, DateTime? today = null)
    {
        string msg = await CanChequesAsync(user.EmployeeID, ScreenAction.Add);
        await using var db = await factory.CreateDbContextAsync();
        if (msg.Length == 0)
        {
            msg = await ChequeProblemAsync(db, c, today ?? DateTime.Today);
        }
        if (msg.Length > 0)
        {
            return new StockResult(SaveStatus.Refused, msg);
        }
        var cheque = new Cheques();
        await using (var tx = await db.Database.BeginTransactionAsync())
        {
            cheque.ChequeRef = await NumberSequences.NextNumberAsync(db, "CHEQUE");
            cheque.Direction = c.Direction;
            if (c.Direction == "IN")
            {
                cheque.CustomerID = c.PartyID!.Value;
            }
            else
            {
                cheque.SupplierID = c.PartyID!.Value;
            }
            cheque.ChequeNo = SalesService.Clip(c.ChequeNo, 30)!;
            cheque.DrawerBank = SalesService.Clip(c.DrawerBank, 100);
            cheque.BankID = c.BankID;
            cheque.IssueDate = c.IssueDate!.Value.Date;
            cheque.DueDate = c.DueDate!.Value.Date;
            cheque.Amount = c.Amount;
            cheque.Status = "PENDING";
            cheque.Notes = SalesService.Clip(c.Notes, 255);
            cheque.EmployeeID = user.EmployeeID;
            db.Cheques.Add(cheque);
            await db.SaveChangesAsync();
            await MoveBalanceAsync(db, c.Direction, c.PartyID.Value, -c.Amount);          // the cheque pays the balance
            await tx.CommitAsync();
        }
        Audit.LogAction(db, user, "CHEQUE_" + c.Direction, "Cheques", cheque.ChequeRef,
                        cheque.ChequeNo + " " + c.Amount.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), cheque.ChequeID, cheque.ChequeRef);
    }

    /// <summary>modCheque.DeleteCheque: a cheque still under collection, recorded in an open period; its amount goes back on the
    /// balance of the party, then CHEQUE_DELETE with every field and SyncJournal.</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int chequeId)
    {
        string msg = await CanChequesAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var q = await db.Cheques.FirstOrDefaultAsync(x => x.ChequeID == chequeId);
        if (q is null)
        {
            return Refused("الشيك غير موجود.");
        }
        if (q.Status != "PENDING")
        {
            return Refused("يُحذف الشيك تحت التحصيل فقط: ألغِ تحصيله أو ارتداده أولًا.");
        }
        msg = StockService.ClosedPeriodProblem(q.IssueDate, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        if (msg.Length > 0)
        {
            return Refused(msg);
        }
        await MoveBalanceAsync(db, q.Direction, PartyOf(q), q.Amount);
        var before = Audit.Snapshot("Cheques", q);
        db.Cheques.Remove(q);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "CHEQUE_DELETE", "Cheques", chequeId, before);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), chequeId);
    }

    // ------------------------------------------------------------------ collect / bounce / undo

    /// <summary>modCheque.SetChequeStatus: newStatus COLLECTED (the bank collected / paid it, in bankId) or BOUNCED (back on the balance
    /// of the party); then CHEQUE_COLLECTED / CHEQUE_BOUNCED and SyncJournal.</summary>
    public async Task<StockResult> SetStatusAsync(ActingUser user, int chequeId, string newStatus, DateTime? statusDate, int? bankId,
                                             DateTime? today = null)
    {
        string msg = await CanChequesAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var q = await db.Cheques.FirstOrDefaultAsync(x => x.ChequeID == chequeId);
        if (q is null)
        {
            return Refused("اختر الشيك.");
        }
        if (q.Status != "PENDING")
        {
            return Refused("الشيك ليس تحت التحصيل.");
        }
        if (newStatus != "COLLECTED" && newStatus != "BOUNCED")
        {
            return Refused("");
        }
        if (statusDate is null)
        {
            return Refused("اكتب تاريخ " + (newStatus == "BOUNCED" ? "الارتداد." : q.Direction == "IN" ? "التحصيل." : "الصرف."));
        }
        var d = statusDate.Value.Date;
        if (d > (today ?? DateTime.Today).Date)
        {
            msg = "التاريخ بعد اليوم.";
        }
        else if (d < q.IssueDate.Date)
        {
            msg = "التاريخ قبل تاريخ الشيك.";
        }
        else if (newStatus == "COLLECTED" && d < q.DueDate.Date)
        {
            msg = "الشيك مستحق في " + StockService.GDate(q.DueDate) + ": لا يُحصَّل قبل استحقاقه.";
        }
        else if (newStatus == "COLLECTED" && bankId is null)
        {
            msg = "اختر البنك.";
        }
        if (msg.Length == 0 && newStatus == "COLLECTED" && !await ActiveBankAsync(db, bankId!.Value))
        {
            msg = "البنك غير نشط.";
        }
        if (msg.Length == 0)
        {
            msg = StockService.ClosedPeriodProblem(d, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        if (msg.Length > 0)
        {
            return Refused(msg);
        }
        q.Status = newStatus;
        q.StatusDate = d;
        if (newStatus == "COLLECTED")
        {
            q.BankID = bankId;
        }
        await db.SaveChangesAsync();
        if (newStatus == "BOUNCED")
        {
            await MoveBalanceAsync(db, q.Direction, PartyOf(q), q.Amount);              // owed again
        }
        Audit.LogAction(db, user, "CHEQUE_" + newStatus, "Cheques", chequeId.ToString());
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), chequeId);
    }

    /// <summary>modCheque.UndoChequeStatus: back under collection (a mistake), not when its bank movement was reconciled.</summary>
    public async Task<StockResult> UndoStatusAsync(ActingUser user, int chequeId)
    {
        string msg = await CanChequesAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var q = await db.Cheques.FirstOrDefaultAsync(x => x.ChequeID == chequeId);
        string status = q?.Status ?? "";
        if (status != "COLLECTED" && status != "BOUNCED")
        {
            return Refused("الشيك تحت التحصيل.");
        }
        if (await db.BankClearings.AnyAsync(b => b.SourceType == "CHEQUE_STATUS" && b.SourceID == chequeId))
        {
            return Refused("حركة الشيك مطابقة في تسوية بنكية: ألغِ مطابقتها أولًا.");
        }
        msg = StockService.ClosedPeriodProblem(q!.StatusDate ?? q.IssueDate, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        if (msg.Length > 0)
        {
            return Refused(msg);
        }
        if (status == "BOUNCED")
        {
            await MoveBalanceAsync(db, q.Direction, PartyOf(q), -q.Amount);
        }
        q.Status = "PENDING";
        q.StatusDate = null;
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "CHEQUE_UNDO", "Cheques", chequeId.ToString());
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), chequeId);
    }

    // ------------------------------------------------------------------ the list (ChequesRefresh)

    /// <summary>The cheques of one direction by the choice cboShow: PENDING, DUE (pending and due within 7 days), COLLECTED,
    /// BOUNCED or ALL; ordered by due date.</summary>
    public async Task<List<ChequeRow>> ListAsync(string direction, string show, bool english, DateTime? today = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var day = (today ?? DateTime.Today).Date;
        var q = db.Cheques.AsNoTracking().Where(c => c.Direction == direction);
        q = show switch
        {
            "PENDING" => q.Where(c => c.Status == "PENDING"),
            "DUE" => q.Where(c => c.Status == "PENDING" && c.DueDate <= day.AddDays(7)),
            "COLLECTED" => q.Where(c => c.Status == "COLLECTED"),
            "BOUNCED" => q.Where(c => c.Status == "BOUNCED"),
            _ => q,
        };
        var rows = await q.OrderBy(c => c.DueDate).ThenBy(c => c.ChequeID).Take(1000).ToListAsync();
        var customers = await db.Customers.AsNoTracking().ToDictionaryAsync(c => c.CustomerID, c => SalesService.Name(c.CustomerName, c.CustomerNameEn, english));
        var suppliers = await db.Suppliers.AsNoTracking().ToDictionaryAsync(s => s.SupplierID, s => SalesService.Name(s.SupplierName, s.SupplierNameEn, english));
        var banks = await db.Banks.AsNoTracking().ToDictionaryAsync(b => b.BankID, b => SalesService.Name(b.BankName, b.BankNameEn, english));
        return rows.Select(c => new ChequeRow(c.ChequeID, c.ChequeRef, c.Direction,
            c.Direction == "IN" ? (c.CustomerID is { } ci && customers.TryGetValue(ci, out var cn) ? cn : "")
                                : (c.SupplierID is { } si && suppliers.TryGetValue(si, out var sn) ? sn : ""),
            c.ChequeNo, c.DrawerBank, c.BankID is { } b && banks.TryGetValue(b, out var bn) ? bn : null, c.IssueDate, c.DueDate, c.Amount,
            c.Status, c.StatusDate, c.Notes)).ToList();
    }

    /// <summary>The figures of lblTotals: pending, due within 7 days, past due.</summary>
    public async Task<ChequeTotals> TotalsAsync(string direction, DateTime? today = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var day = (today ?? DateTime.Today).Date;
        var pending = await db.Cheques.AsNoTracking().Where(c => c.Status == "PENDING" && c.Direction == direction)
                              .Select(c => new { c.DueDate, c.Amount }).ToListAsync();
        return new ChequeTotals(pending.Sum(c => c.Amount), pending.Where(c => c.DueDate <= day.AddDays(7)).Sum(c => c.Amount),
                                pending.Where(c => c.DueDate < day).Sum(c => c.Amount));
    }

    /// <summary>The parties of cboParty: active customers but the cash customer (IN), active suppliers (OUT).</summary>
    public async Task<List<(int Id, string Name)>> PartiesAsync(string direction, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (direction == "IN")
        {
            int cash = (await SettingsReader.ReadAsync(db)).DefaultCustomerID;
            var c = await db.Customers.AsNoTracking().Where(x => x.IsActive && x.CustomerID != cash).ToListAsync();
            return c.Select(x => (x.CustomerID, SalesService.Name(x.CustomerName, x.CustomerNameEn, english))).OrderBy(x => x.Item2).ToList();
        }
        var s = await db.Suppliers.AsNoTracking().Where(x => x.IsActive).ToListAsync();
        return s.Select(x => (x.SupplierID, SalesService.Name(x.SupplierName, x.SupplierNameEn, english))).OrderBy(x => x.Item2).ToList();
    }

    /// <summary>The active banks and Settings.DefaultBankID (cboActionBank).</summary>
    public async Task<(List<(int Id, string Name)> Banks, int? Default)> BanksAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var banks = await db.Banks.AsNoTracking().Where(b => b.IsActive).ToListAsync();
        return (banks.Select(b => (b.BankID, SalesService.Name(b.BankName, b.BankNameEn, english))).OrderBy(b => b.Item2).ToList(),
                (await SettingsReader.ReadAsync(db)).DefaultBankID);
    }

    public static string MoneyText(decimal v) => Money(v);
}
