using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Data.Reports;

namespace RetailStore.Data.Services;

/// <summary>A line of lstSources: the balance of account 3900 that came from one source of opening balances.</summary>
public sealed record OpeningSourceRow(string SourceType, string TypeName, decimal Debit, decimal Credit);

/// <summary>The state of frmOpeningBalances: the start-up date, the balance of 3900 by source, its total and its text (lblTotal).</summary>
public sealed record OpeningTotals(DateTime? OpeningDate, List<OpeningSourceRow> Sources, decimal Total, string Text, string SyncMessage);

/// <summary>A line of frmOpeningAccountLines.</summary>
public sealed record OpeningAccountRow(int OpeningLineID, int AccountCode, string AccountName, decimal Debit, decimal Credit, string LineText);

/// <summary>An account cboAccount offers (OPENING_ACCOUNTS): the general accounts only.</summary>
public sealed record OpeningAccountChoice(int AccountCode, string AccountName);

/// <summary>A line of the grid of a party (frmOpeningCustomers / Suppliers / Boxes / Banks): its opening balance, the side (txtSide)
/// and the last column (the current balance of a customer or supplier, the day of the balance of a cash box or bank).</summary>
public sealed record OpeningPartyRow(int Id, string Name, decimal OpeningBalance, string Side, decimal? CurrentBalance, DateTime? OpeningDate);

/// <summary>A line of frmOpeningStock: the product and warehouse, the quantity, the unit cost, the value and whether it is posted.</summary>
public sealed record OpeningStockRow(int OpeningStockID, int ProductID, string ProductCode, string ProductName, int WarehouseID, string WarehouseName,
                                     decimal Quantity, decimal UnitCost, decimal Value, bool Posted);

/// <summary>A warehouse cboWarehouse offers (STOCK_WAREHOUSES).</summary>
public sealed record OpeningWarehouseChoice(int WarehouseID, string WarehouseName);

/// <summary>A product cboProduct offers (STOCK_PRODUCTS: the products that track stock).</summary>
public sealed record OpeningProductChoice(int ProductID, string ProductCode, string ProductName, decimal Cost);

/// <summary>modOpening (plan 8, batch 8G-3, docs/102): the start-up date (Settings.OpeningDate, SaveOpeningDate), the general
/// accounts (OpeningBalances, journal ACCOUNT_OPENING against 3900), the opening balance of each customer, supplier, cash box and bank,
/// the balance of the opening balances account 3900 by source (qryOpeningTotals), and the opening stock (OpeningStock: the lines, fill,
/// post as moves type 8 on the start-up date, unpost, delete, the Excel import and its template). Same checks, order and Arabic
/// messages as the module.</summary>
public sealed class OpeningService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string Form = "frmOpeningBalances";
    public const int OpeningAccount = 3900;
    public const int TtOpening = 8;
    public const int MainWarehouse = 1;

    /// <summary>The parts of the screen (PARTS).</summary>
    public static readonly string[] Parts = ["ACCOUNTS", "CUSTOMERS", "SUPPLIERS", "BOXES", "BANKS", "STOCK"];

    private static readonly string[] OpeningSources = ["BOX_OPENING", "CUSTOMER_OPENING", "SUPPLIER_OPENING", "BANK_OPENING", "ACCOUNT_OPENING"];

    private static string GDate(DateTime d) => StockService.GDate(d);

    private static string Money(decimal v) => v.ToString("#,##0.00", System.Globalization.CultureInfo.InvariantCulture);

    private static string N(long v) => v.ToString(System.Globalization.CultureInfo.InvariantCulture);

    // ------------------------------------------------------------------ the rules

    /// <summary>OpeningDateValue: the start-up date, null when it was never set.</summary>
    public static async Task<DateTime?> OpeningDateAsync(RetailDbContext db) => (await SettingsReader.ReadAsync(db)).OpeningDate?.Date;

    /// <summary>CanOpening.</summary>
    public async Task<string> CanOpeningAsync(int employeeId, ScreenAction action)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "OPENING_BALANCES"))
        {
            return "لا تملك صلاحية أرصدة بداية التشغيل.";
        }
        if ((await permissions.ActionProblemAsync(employeeId, Form, action)).Length > 0)
        {
            return "لا تملك صلاحية " + (action == ScreenAction.Add ? "الإضافة" : action == ScreenAction.Edit ? "التعديل" : "الحذف")
                   + " في شاشة أرصدة بداية التشغيل.";
        }
        return "";
    }

    /// <summary>FirstDocumentDate: the day of the first entry that is not an opening balance (an opening stock move is one).</summary>
    public static async Task<DateTime?> FirstDocumentDateAsync(RetailDbContext db)
    {
        var openingMoves = db.InventoryTransactions.Where(t => t.TransactionTypeID == TtOpening).Select(t => t.TransactionID);
        return await db.JournalEntries.AsNoTracking()
            .Where(e => !OpeningSources.Contains(e.SourceType) && !(e.SourceType == "STOCK_MOVE" && openingMoves.Contains(e.SourceID)))
            .MinAsync(e => (DateTime?)e.EntryDate);
    }

    private static string Closed(DateTime? day, DateTime? closedThrough) =>
        day is { } d ? StockService.ClosedPeriodProblem(d, closedThrough) : "";

    /// <summary>OpeningDateProblem: "" when the start-up date can be the day.</summary>
    public static async Task<string> OpeningDateProblemAsync(RetailDbContext db, DateTime? newDate)
    {
        if (newDate is not { } day)
        {
            return "أدخل تاريخ بدء التشغيل.";
        }
        if (await FirstDocumentDateAsync(db) is { } first && day.Date > first.Date)
        {
            return "تاريخ بدء التشغيل لا يكون بعد أول مستند (" + GDate(first) + ").";
        }
        var closed = (await SettingsReader.ReadAsync(db)).ClosedThrough;
        string msg = Closed(day, closed);
        if (msg.Length > 0)
        {
            return msg;
        }
        return Closed(await OpeningDateAsync(db), closed);
    }

    /// <summary>OpeningAccountProblem: the general accounts only.</summary>
    public static async Task<string> AccountProblemAsync(RetailDbContext db, int? accountCode)
    {
        if (accountCode is not { } code)
        {
            return "اختر الحساب.";
        }
        if (code == 1300)
        {
            return "رصيد العملاء يُدخل في قسم «العملاء»: رصيد لكل عميل.";
        }
        if (code == 2100)
        {
            return "رصيد الموردين يُدخل في قسم «الموردون»: رصيد لكل مورد.";
        }
        if (code == 1400 || code is >= 140001 and <= 149999)
        {
            return "رصيد المخزون يُدخل في قسم «المخزون»: كمية وتكلفة لكل صنف.";
        }
        if (code == OpeningAccount)
        {
            return "حساب إجمالي الأرصدة الافتتاحية هو مقابل كل الأرصدة، ولا يُدخل له رصيد.";
        }
        if (code is >= 110001 and <= 119999)
        {
            return "رصيد الصندوق يُدخل في قسم «الصناديق».";
        }
        if (code is >= 120001 and <= 129999)
        {
            return "رصيد البنك يُدخل في قسم «البنوك».";
        }
        return await db.Accounts.AnyAsync(a => a.AccountCode == code && a.IsPosting) ? "" : "اختر حسابًا فرعيًا (حساب تُسجَّل عليه قيود).";
    }

    /// <summary>OpeningTotalText: the balance of 3900 (debit - credit) and what it means.</summary>
    public static string TotalText(decimal total)
    {
        string acc = "حساب إجمالي الأرصدة الافتتاحية (" + N(OpeningAccount) + ")";
        if (total == 0)
        {
            return acc + ": الرصيد صفر، الأرصدة الافتتاحية متوازنة.";
        }
        if (total > 0)
        {
            return acc + ": رصيده " + Money(total) + " مدين." + "\n" + "الأرصدة الدائنة (رأس المال والالتزامات) أكبر من المدينة بهذا المبلغ.";
        }
        return acc + ": رصيده " + Money(-total) + " دائن." + "\n"
               + "الأرصدة المدينة (الأصول) أكبر من الدائنة بهذا المبلغ: أكمل رأس المال أو الالتزامات.";
    }

    private async Task<string> SyncAsync(ActingUser user) => journal is null ? "" : (await journal.SyncAsync(user)).Message;

    // ------------------------------------------------------------------ the start-up date and the totals

    /// <summary>SaveOpeningDate: the start-up date; the cash boxes and banks that had the old date move with it, and so does the
    /// opening stock posted.</summary>
    public async Task<string> SaveDateAsync(ActingUser user, DateTime? newDate)
    {
        string msg = await CanOpeningAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        msg = await SyncAsync(user);                       // the first document must be known
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        msg = await OpeningDateProblemAsync(db, newDate);
        if (msg.Length > 0)
        {
            return msg;
        }
        var day = newDate!.Value.Date;
        var old = await OpeningDateAsync(db);
        var s = await db.Settings.FirstAsync(x => x.SettingID == 1);
        var before = Audit.Snapshot("Settings", s);
        s.OpeningDate = day;
        foreach (var b in await db.CashBoxes.Where(b => old != null && b.OpeningDate == old).ToListAsync())
        {
            b.OpeningDate = day;
        }
        foreach (var b in await db.Banks.Where(b => old != null && b.OpeningDate == old).ToListAsync())
        {
            b.OpeningDate = day;
        }
        var moves = db.OpeningStock.Where(o => o.TransactionID != null).Select(o => o.TransactionID!.Value);
        foreach (var t in await db.InventoryTransactions.Where(t => moves.Contains(t.TransactionID)).ToListAsync())
        {
            t.TransactionDate = day;
        }
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "OPENING_DATE", "Settings", 1, before, s);
        await db.SaveChangesAsync();
        return await SyncAsync(user);
    }

    /// <summary>OpeningRefresh: the balance of 3900 by source after bringing the entries up to date.</summary>
    public async Task<OpeningTotals> TotalsAsync(ActingUser user, bool english)
    {
        string sync = await SyncAsync(user);
        await using var db = await factory.CreateDbContextAsync();
        var rows = await SavedQueryRunner.RunAsync(db, "qryOpeningTotals", new Dictionary<string, object?>(), [], english);
        var sources = rows.Select(r => new OpeningSourceRow(r.Text("SourceType"), r.Text("TypeName"), r.Num("SumDebit"), r.Num("SumCredit")))
                          .OrderBy(r => r.SourceType, StringComparer.Ordinal).ToList();
        decimal total = sources.Sum(r => r.Debit - r.Credit);
        return new OpeningTotals(await OpeningDateAsync(db), sources, total, TotalText(total), sync);
    }

    // ------------------------------------------------------------------ the general accounts

    /// <summary>OPENING_ACCOUNTS: posting accounts that have no opening balance of their own elsewhere.</summary>
    public async Task<List<OpeningAccountChoice>> AccountChoicesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var list = await db.Accounts.AsNoTracking()
            .Where(a => a.IsPosting && a.IsActive && a.AccountCode != 1300 && a.AccountCode != 2100 && a.AccountCode != 1400
                        && a.AccountCode != OpeningAccount && !(a.AccountCode >= 110001 && a.AccountCode <= 119999)
                        && !(a.AccountCode >= 120001 && a.AccountCode <= 129999) && !(a.AccountCode >= 140001 && a.AccountCode <= 149999))
            .OrderBy(a => a.TreeKey).Select(a => new { a.AccountCode, a.AccountName, a.AccountNameEn }).ToListAsync();
        return list.Select(a => new OpeningAccountChoice(a.AccountCode, N(a.AccountCode) + "  " + Pick(english, a.AccountName, a.AccountNameEn))).ToList();
    }

    private static string Pick(bool english, string arabic, string? en) => english && !string.IsNullOrWhiteSpace(en) ? en! : arabic;

    public async Task<List<OpeningAccountRow>> AccountLinesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var list = await (from o in db.OpeningBalances.AsNoTracking()
                          join a in db.Accounts.AsNoTracking() on o.AccountCode equals a.AccountCode
                          orderby o.OpeningLineID
                          select new { o.OpeningLineID, o.AccountCode, a.AccountName, a.AccountNameEn, o.Debit, o.Credit, o.LineText }).ToListAsync();
        return list.Select(o => new OpeningAccountRow(o.OpeningLineID, o.AccountCode, Pick(english, o.AccountName, o.AccountNameEn), o.Debit, o.Credit,
                                                      o.LineText ?? "")).ToList();
    }

    /// <summary>OpeningLineBeforeUpdate: a new line (id 0) or a line changed.</summary>
    public async Task<string> SaveAccountLineAsync(ActingUser user, int id, int? accountCode, decimal debit, decimal credit, string? lineText)
    {
        string msg = await CanOpeningAsync(user.EmployeeID, id == 0 ? ScreenAction.Add : ScreenAction.Edit);
        await using var db = await factory.CreateDbContextAsync();
        var day = await OpeningDateAsync(db);
        if (msg.Length == 0 && day is null)
        {
            msg = "احفظ تاريخ بدء التشغيل أولًا.";
        }
        if (msg.Length == 0)
        {
            msg = Closed(day, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        if (msg.Length == 0)
        {
            msg = await AccountProblemAsync(db, accountCode);
        }
        if (msg.Length == 0 && (debit < 0 || credit < 0 || (debit != 0 && credit != 0) || debit + credit == 0))
        {
            msg = "اكتب المبلغ في المدين أو في الدائن فقط.";
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        string? text = SalesService.Clip(lineText, 255);
        if (id == 0)
        {
            var line = new OpeningBalances { AccountCode = accountCode!.Value, Debit = debit, Credit = credit, LineText = text };
            db.OpeningBalances.Add(line);
            await db.SaveChangesAsync();
            await LineAudit.AddedAsync(db, user, "OpeningBalances", line.OpeningLineID, line);
        }
        else
        {
            var line = await db.OpeningBalances.FirstOrDefaultAsync(o => o.OpeningLineID == id);
            if (line is null)
            {
                return "السجل غير موجود.";
            }
            var before = Audit.Snapshot("OpeningBalances", line);
            line.AccountCode = accountCode!.Value;
            line.Debit = debit;
            line.Credit = credit;
            line.LineText = text;
            await db.SaveChangesAsync();
            await LineAudit.EditedAsync(db, user, "EDIT", "OpeningBalances", id, before, line);
        }
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>OpeningRemoveLine.</summary>
    public async Task<string> DeleteAccountLineAsync(ActingUser user, int id)
    {
        string msg = await CanOpeningAsync(user.EmployeeID, ScreenAction.Delete);
        await using var db = await factory.CreateDbContextAsync();
        if (msg.Length == 0)
        {
            msg = Closed(await OpeningDateAsync(db), (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        var line = await db.OpeningBalances.FirstOrDefaultAsync(o => o.OpeningLineID == id);
        if (line is null)
        {
            return "";
        }
        var before = Audit.Snapshot("OpeningBalances", line);
        db.OpeningBalances.Remove(line);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "OPENING_DELETE", "OpeningBalances", id, before);
        await db.SaveChangesAsync();
        return "";
    }

    // ------------------------------------------------------------------ the customers, suppliers, cash boxes and banks

    /// <summary>The side of a balance (txtSide of PARTY_GRIDS).</summary>
    public static string SideOf(string part, decimal balance) => (part, Math.Sign(balance)) switch
    {
        ("CUSTOMERS", 1) => "عليه (مدين)",
        ("CUSTOMERS", -1) => "له (دائن)",
        ("SUPPLIERS", 1) => "له (دائن)",
        ("SUPPLIERS", -1) => "عليه (مدين)",
        ("BOXES", 1) => "مدين",
        ("BOXES", -1) => "دائن",
        ("BANKS", 1) => "مدين (لنا)",
        ("BANKS", -1) => "دائن (سحب على المكشوف)",
        _ => "",
    };

    /// <summary>The caption of a part (the buttons of frmOpeningBalances).</summary>
    public static string PartTitle(string part) => part switch
    {
        "CUSTOMERS" => "العملاء",
        "SUPPLIERS" => "الموردون",
        "BOXES" => "الصناديق",
        "BANKS" => "البنوك",
        "STOCK" => "المخزون",
        _ => "الحسابات العامة",
    };

    /// <summary>The hint of a part (OpeningShowPart).</summary>
    public static string HintOf(string part) => part switch
    {
        "CUSTOMERS" => "رصيد كل عميل يوم بدء التشغيل: موجب = العميل مدين للمحل (عليه)، سالب = دائن (له).",
        "SUPPLIERS" => "رصيد كل مورد يوم بدء التشغيل: موجب = المحل مدين للمورد (له)، سالب = دائن (عليه).",
        "BOXES" => "النقدية في كل صندوق يوم بدء التشغيل.",
        "BANKS" => "رصيد كل حساب بنكي يوم بدء التشغيل: موجب = لنا في البنك، سالب = سحب على المكشوف.",
        "STOCK" => "كمية كل صنف وتكلفة وحدته يوم بدء التشغيل، ثم «ترحيل الرصيد». «كل الأصناف» يضيف الأصناف "
                   + "التي ليس لها حركات، و«قالب Excel» يصدّرها لتملأها ثم تستوردها.",
        _ => "رصيد كل حساب عام يوم بدء التشغيل: رأس المال، والقروض، والمستحقات، والأصول الأخرى. "
             + "العملاء والموردون والصناديق والبنوك والمخزون في أقسامها.",
    };

    /// <summary>The grid of a party: the customers (not the system ones), the suppliers, the cash boxes or the banks.</summary>
    public async Task<List<OpeningPartyRow>> PartiesAsync(string part, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        switch (part)
        {
            case "CUSTOMERS":
                return (await db.Customers.AsNoTracking().Where(c => !c.IsSystem).OrderBy(c => c.CustomerID)
                        .Select(c => new { c.CustomerID, c.CustomerName, c.CustomerNameEn, c.OpeningBalance, c.CurrentBalance }).ToListAsync())
                    .Select(c => new OpeningPartyRow(c.CustomerID, Pick(english, c.CustomerName, c.CustomerNameEn), c.OpeningBalance,
                                                     SideOf(part, c.OpeningBalance), c.CurrentBalance, null)).ToList();
            case "SUPPLIERS":
                return (await db.Suppliers.AsNoTracking().OrderBy(s => s.SupplierID)
                        .Select(s => new { s.SupplierID, s.SupplierName, s.SupplierNameEn, s.OpeningBalance, s.CurrentBalance }).ToListAsync())
                    .Select(s => new OpeningPartyRow(s.SupplierID, Pick(english, s.SupplierName, s.SupplierNameEn), s.OpeningBalance,
                                                     SideOf(part, s.OpeningBalance), s.CurrentBalance, null)).ToList();
            case "BOXES":
                return (await db.CashBoxes.AsNoTracking().OrderBy(b => b.CashBoxID)
                        .Select(b => new { b.CashBoxID, b.BoxName, b.BoxNameEn, b.OpeningBalance, b.OpeningDate }).ToListAsync())
                    .Select(b => new OpeningPartyRow(b.CashBoxID, Pick(english, b.BoxName, b.BoxNameEn), b.OpeningBalance,
                                                     SideOf(part, b.OpeningBalance), null, b.OpeningDate)).ToList();
            case "BANKS":
                return (await db.Banks.AsNoTracking().OrderBy(b => b.BankID)
                        .Select(b => new { b.BankID, b.BankName, b.BankNameEn, b.OpeningBalance, b.OpeningDate }).ToListAsync())
                    .Select(b => new OpeningPartyRow(b.BankID, Pick(english, b.BankName, b.BankNameEn), b.OpeningBalance,
                                                     SideOf(part, b.OpeningBalance), null, b.OpeningDate)).ToList();
            default:
                return [];
        }
    }

    /// <summary>OpeningPartyBeforeUpdate: the opening balance of a customer, supplier, cash box or bank; the stored current balance of a
    /// customer or supplier follows.</summary>
    public async Task<string> SavePartyBalanceAsync(ActingUser user, string part, int id, decimal balance)
    {
        string msg = await CanOpeningAsync(user.EmployeeID, ScreenAction.Edit);
        await using var db = await factory.CreateDbContextAsync();
        var day = await OpeningDateAsync(db);
        if (msg.Length == 0 && day is null)
        {
            msg = "احفظ تاريخ بدء التشغيل أولًا.";
        }
        object? row = part switch
        {
            "CUSTOMERS" => await db.Customers.FirstOrDefaultAsync(c => c.CustomerID == id && !c.IsSystem),
            "SUPPLIERS" => await db.Suppliers.FirstOrDefaultAsync(s => s.SupplierID == id),
            "BOXES" => await db.CashBoxes.FirstOrDefaultAsync(b => b.CashBoxID == id),
            "BANKS" => await db.Banks.FirstOrDefaultAsync(b => b.BankID == id),
            _ => null,
        };
        if (msg.Length == 0 && row is null)
        {
            msg = "السجل غير موجود.";
        }
        if (msg.Length == 0)
        {
            DateTime? oldDay = row switch
            {
                CashBoxes b => b.OpeningDate,
                Banks b => b.OpeningDate,
                _ => day,                                   // OpeningEntryDate: the start-up date
            };
            var closed = (await SettingsReader.ReadAsync(db)).ClosedThrough;
            msg = Closed(oldDay, closed);
            if (msg.Length == 0)
            {
                msg = Closed(day, closed);
            }
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        string table = part switch { "CUSTOMERS" => "Customers", "SUPPLIERS" => "Suppliers", "BOXES" => "CashBoxes", _ => "Banks" };
        var before = Audit.Snapshot(table, row!);
        switch (row)
        {
            case Customers c:
                c.CurrentBalance += balance - c.OpeningBalance;
                c.OpeningBalance = balance;
                break;
            case Suppliers s:
                s.CurrentBalance += balance - s.OpeningBalance;
                s.OpeningBalance = balance;
                break;
            case CashBoxes b:
                b.OpeningBalance = balance;
                break;
            case Banks b:
                b.OpeningBalance = balance;
                break;
        }
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "EDIT", table, id, before, row!);
        await db.SaveChangesAsync();
        return "";
    }

    // ------------------------------------------------------------------ the opening stock

    /// <summary>ProductHasMoves: moves of the product in a warehouse (0 = in any).</summary>
    public static Task<bool> ProductHasMovesAsync(RetailDbContext db, int productId, int warehouseId = 0) =>
        db.InventoryTransactions.AnyAsync(t => t.ProductID == productId && (warehouseId == 0 || t.WarehouseID == warehouseId));

    /// <summary>OpeningStockReady: the permission, the start-up date, its period open.</summary>
    public async Task<string> StockReadyAsync(RetailDbContext db, int employeeId, ScreenAction action)
    {
        string msg = await CanOpeningAsync(employeeId, action);
        var day = await OpeningDateAsync(db);
        if (msg.Length == 0 && day is null)
        {
            msg = "احفظ تاريخ بدء التشغيل أولًا.";
        }
        if (msg.Length == 0)
        {
            msg = Closed(day, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        return msg;
    }

    /// <summary>OpeningStockLineProblem: "" when a line not posted can hold this product, quantity and cost in this warehouse.</summary>
    public static async Task<string> StockLineProblemAsync(RetailDbContext db, int lineId, int? productId, decimal quantity, decimal unitCost,
                                                           int warehouseId = MainWarehouse)
    {
        if (productId is not { } pid)
        {
            return "اختر الصنف.";
        }
        if (!await db.Products.AnyAsync(p => p.ProductID == pid && p.TrackStock))
        {
            return "هذا الصنف لا يتابع المخزون، فليس له رصيد.";
        }
        string wh = await PurchaseService.WarehouseProblemAsync(db, warehouseId);
        if (wh.Length > 0)
        {
            return wh;
        }
        if (await ProductHasMovesAsync(db, pid, warehouseId))
        {
            return "للصنف حركات في هذا المخزن: الرصيد الافتتاحي يكون قبل أي حركة. صحّح الكمية بالجرد.";
        }
        if (quantity < 0 || unitCost < 0)
        {
            return "الكمية والتكلفة لا تكونان سالبتين.";
        }
        return await db.OpeningStock.AnyAsync(o => o.ProductID == pid && o.WarehouseID == warehouseId && o.OpeningStockID != lineId)
            ? "الصنف موجود في سطر آخر لنفس المخزن." : "";
    }

    public async Task<List<OpeningStockRow>> StockLinesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var list = await (from o in db.OpeningStock.AsNoTracking()
                          join p in db.Products.AsNoTracking() on o.ProductID equals p.ProductID
                          join w in db.Warehouses.AsNoTracking() on o.WarehouseID equals w.WarehouseID
                          orderby o.OpeningStockID
                          select new { o.OpeningStockID, o.ProductID, p.ProductCode, p.ProductName, p.ProductNameEn, o.WarehouseID, w.WarehouseName,
                                       w.WarehouseNameEn, o.Quantity, o.UnitCost, o.TransactionID }).ToListAsync();
        return list.Select(o => new OpeningStockRow(o.OpeningStockID, o.ProductID, o.ProductCode, Pick(english, o.ProductName, o.ProductNameEn),
                                                    o.WarehouseID, Pick(english, o.WarehouseName, o.WarehouseNameEn), o.Quantity, o.UnitCost,
                                                    o.Quantity * o.UnitCost, o.TransactionID is not null)).ToList();
    }

    /// <summary>STOCK_PRODUCTS: the products that track stock, with the cost FillOpeningStock gives them.</summary>
    public async Task<List<OpeningProductChoice>> ProductChoicesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Products.AsNoTracking().Where(p => p.TrackStock).OrderBy(p => p.ProductName)
                .Select(p => new { p.ProductID, p.ProductCode, p.ProductName, p.ProductNameEn, p.AverageCost, p.PurchasePrice }).ToListAsync())
            .Select(p => new OpeningProductChoice(p.ProductID, p.ProductCode, Pick(english, p.ProductName, p.ProductNameEn),
                                                  p.AverageCost > 0 ? p.AverageCost : p.PurchasePrice)).ToList();
    }

    /// <summary>OpeningStockBeforeUpdate: a new line (id 0) or a line not posted, changed.</summary>
    public async Task<string> SaveStockLineAsync(ActingUser user, int id, int? productId, int? warehouseId, decimal quantity, decimal unitCost)
    {
        await using var db = await factory.CreateDbContextAsync();
        string msg = await StockReadyAsync(db, user.EmployeeID, id == 0 ? ScreenAction.Add : ScreenAction.Edit);
        OpeningStock? line = null;
        if (id > 0)
        {
            line = await db.OpeningStock.FirstOrDefaultAsync(o => o.OpeningStockID == id);
            if (msg.Length == 0 && line is null)
            {
                msg = "السجل غير موجود.";
            }
        }
        if (msg.Length == 0 && line?.TransactionID is not null)
        {
            msg = "هذا الرصيد مرحّل. لتعديله ألغِ ترحيله بزر الحذف في سطره، ثم عدّله ورحّله من جديد.";
        }
        int wh = warehouseId ?? MainWarehouse;
        if (msg.Length == 0)
        {
            msg = await StockLineProblemAsync(db, id, productId, quantity, unitCost, wh);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        if (line is null)
        {
            line = new OpeningStock { ProductID = productId!.Value, WarehouseID = wh, Quantity = quantity, UnitCost = unitCost };
            db.OpeningStock.Add(line);
            await db.SaveChangesAsync();
            await LineAudit.AddedAsync(db, user, "OpeningStock", line.OpeningStockID, line);
        }
        else
        {
            var before = Audit.Snapshot("OpeningStock", line);
            line.ProductID = productId!.Value;
            line.WarehouseID = wh;
            line.Quantity = quantity;
            line.UnitCost = unitCost;
            await db.SaveChangesAsync();
            await LineAudit.EditedAsync(db, user, "EDIT", "OpeningStock", id, before, line);
        }
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>OpeningStockFill + FillOpeningStock: a line (quantity 0, the known cost) for every active product that tracks stock and
    /// has no line and no move in the warehouse. Returns the message and the count added.</summary>
    public async Task<(string Message, int Added)> FillStockAsync(ActingUser user, int warehouseId = MainWarehouse)
    {
        await using var db = await factory.CreateDbContextAsync();
        string msg = await StockReadyAsync(db, user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return (msg, 0);
        }
        var have = db.OpeningStock.Where(o => o.WarehouseID == warehouseId).Select(o => o.ProductID);
        var moved = db.InventoryTransactions.Where(t => t.WarehouseID == warehouseId).Select(t => t.ProductID);
        var products = await db.Products.AsNoTracking().Where(p => p.TrackStock && p.IsActive && !have.Contains(p.ProductID) && !moved.Contains(p.ProductID))
            .OrderBy(p => p.ProductID).Select(p => new { p.ProductID, p.AverageCost, p.PurchasePrice }).ToListAsync();
        foreach (var p in products)
        {
            db.OpeningStock.Add(new OpeningStock { ProductID = p.ProductID, WarehouseID = warehouseId, Quantity = 0,
                                                   UnitCost = p.AverageCost > 0 ? p.AverageCost : p.PurchasePrice });
        }
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "OPENING_STOCK_FILL", "OpeningStock", "", "Added=" + N(products.Count));
        await db.SaveChangesAsync();
        return ("", products.Count);
    }

    /// <summary>PostOpeningStock: one stock move "opening" per line not posted with a quantity, on the start-up date, in one
    /// transaction; then SyncJournal. Returns the message, the lines posted and those skipped (moves, or no stock).</summary>
    public async Task<(string Message, int Posted, int Skipped)> PostStockAsync(ActingUser user)
    {
        await using var db = await factory.CreateDbContextAsync();
        string msg = await StockReadyAsync(db, user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return (msg, 0, 0);
        }
        if (!await db.OpeningStock.AnyAsync(o => o.TransactionID == null && o.Quantity > 0))
        {
            return ("لا توجد أسطر بكمية لم تُرحَّل.", 0, 0);
        }
        var startDay = (await OpeningDateAsync(db))!.Value;
        int posted = 0, skipped = 0;
        string refNo;
        await using (var tx = await db.Database.BeginTransactionAsync())
        {
            try
            {
                refNo = await NumberSequences.NextNumberAsync(db, "STOCK_ADJUST");
                var lines = await db.OpeningStock.Where(o => o.TransactionID == null && o.Quantity > 0).OrderBy(o => o.OpeningStockID).ToListAsync();
                foreach (var line in lines)
                {
                    bool tracks = await db.Products.AnyAsync(p => p.ProductID == line.ProductID && p.TrackStock);
                    if (tracks && !await ProductHasMovesAsync(db, line.ProductID, line.WarehouseID))
                    {
                        await SalesService.ApplyStockMovementAsync(db, user, line.ProductID, line.Quantity, TtOpening, line.UnitCost, "MANUAL", 0, refNo,
                                                                   line.WarehouseID, recalcAverage: true, when: startDay);
                        line.TransactionID = await db.InventoryTransactions.Where(t => t.ProductID == line.ProductID && t.WarehouseID == line.WarehouseID)
                            .MaxAsync(t => t.TransactionID);
                        await db.SaveChangesAsync();
                        posted++;
                    }
                    else
                    {
                        skipped++;
                    }
                }
                await tx.CommitAsync();
            }
            catch (Exception ex) when (ex is DbUpdateException or InvalidOperationException)
            {
                await tx.RollbackAsync();
                return ("تعذر ترحيل الرصيد: " + ex.Message, 0, 0);
            }
        }
        Audit.LogAction(db, user, "OPENING_STOCK_POST", "OpeningStock", refNo, "Posted=" + N(posted) + " Skipped=" + N(skipped));
        await db.SaveChangesAsync();
        return (await SyncAsync(user), posted, skipped);
    }

    /// <summary>UnpostOpeningStock: takes back the move of a posted line while it is the only move of its product in the warehouse;
    /// the line stays to edit.</summary>
    public async Task<string> UnpostStockAsync(ActingUser user, int lineId)
    {
        await using var db = await factory.CreateDbContextAsync();
        string msg = await StockReadyAsync(db, user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        var line = await db.OpeningStock.FirstOrDefaultAsync(o => o.OpeningStockID == lineId);
        if (line?.TransactionID is not { } tid)
        {
            return "";
        }
        var move = await db.InventoryTransactions.FirstOrDefaultAsync(t => t.TransactionID == tid);
        int wh = move?.WarehouseID ?? MainWarehouse;
        decimal qty = move?.Quantity ?? 0;
        if (await db.InventoryTransactions.AnyAsync(t => t.ProductID == line.ProductID && t.WarehouseID == wh && t.TransactionID != tid))
        {
            return "للصنف حركات بعد رصيده الافتتاحي، فلا يُلغى ترحيله. صحّح الكمية بالجرد.";
        }
        var before = move is null ? null : Audit.Snapshot("InventoryTransactions", move);
        await using (var tx = await db.Database.BeginTransactionAsync())
        {
            try
            {
                if (move is not null)
                {
                    db.InventoryTransactions.Remove(move);
                }
                var p = await db.Products.FirstAsync(x => x.ProductID == line.ProductID);
                decimal remain = p.CurrentQuantity - qty;            // the quantity of the other warehouses stays
                p.CurrentQuantity = remain;
                if (remain == 0)
                {
                    p.AverageCost = 0;                               // with nothing left the average cost starts again
                }
                p.UpdatedAt = DateTime.Now;
                line.TransactionID = null;
                await db.SaveChangesAsync();
                await tx.CommitAsync();
            }
            catch (DbUpdateException ex)
            {
                await tx.RollbackAsync();
                return "تعذر إلغاء الترحيل: " + ex.Message;
            }
        }
        if (before is not null)
        {
            await LineAudit.DeletedAsync(db, user, "OPENING_STOCK_UNPOST", "InventoryTransactions", tid, before);
            await db.SaveChangesAsync();
        }
        return await SyncAsync(user);
    }

    /// <summary>OpeningStockRemoveLine for a line not posted: deleted.</summary>
    public async Task<string> DeleteStockLineAsync(ActingUser user, int lineId)
    {
        await using var db = await factory.CreateDbContextAsync();
        string msg = await StockReadyAsync(db, user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        var line = await db.OpeningStock.FirstOrDefaultAsync(o => o.OpeningStockID == lineId);
        if (line is null)
        {
            return "";
        }
        if (line.TransactionID is not null)
        {
            return await UnpostStockAsync(user, lineId);
        }
        var before = Audit.Snapshot("OpeningStock", line);
        db.OpeningStock.Remove(line);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "OPENING_STOCK_DELETE", "OpeningStock", lineId, before);
        await db.SaveChangesAsync();
        return "";
    }

    // ------------------------------------------------------------------ the Excel import and its template

    /// <summary>ImportOpeningStockRow: "ADDED", "UPDATED", or why the row was not taken (EMPTY, BAD, UNKNOWN, POSTED, MOVES).
    /// warehouseCode = the code or name of the warehouse (empty = the main one).</summary>
    public static async Task<string> ImportRowAsync(RetailDbContext db, string code, string? qty, string? unitCost, string warehouseCode = "")
    {
        code = (code ?? "").Trim();
        if (code.Length == 0)
        {
            return "EMPTY";
        }
        if (!TryNumber(qty, out decimal quantity) || quantity < 0)
        {
            return "BAD";
        }
        string upper = code.ToUpperInvariant();
        var p = await db.Products.AsNoTracking()
            .Where(x => x.ProductCode == code || x.Barcode == code || x.ProductCode == upper || x.Barcode == upper)
            .Select(x => new { x.ProductID, x.AverageCost, x.PurchasePrice }).FirstOrDefaultAsync();
        if (p is null)
        {
            return "UNKNOWN";
        }
        decimal cost = TryNumber(unitCost, out decimal c) ? c : (p.AverageCost > 0 ? p.AverageCost : p.PurchasePrice);
        if (cost < 0)
        {
            return "BAD";
        }
        int wh = MainWarehouse;
        string w = (warehouseCode ?? "").Trim();
        if (w.Length > 0)
        {
            int? found = await db.Warehouses.AsNoTracking().Where(x => x.WarehouseCode == w || x.WarehouseName == w)
                .Select(x => (int?)x.WarehouseID).FirstOrDefaultAsync();
            if (found is null)
            {
                return "UNKNOWN";
            }
            wh = found.Value;
        }
        var line = await db.OpeningStock.FirstOrDefaultAsync(o => o.ProductID == p.ProductID && o.WarehouseID == wh);
        if (line?.TransactionID is not null)
        {
            return "POSTED";
        }
        if ((await StockLineProblemAsync(db, line?.OpeningStockID ?? 0, p.ProductID, quantity, cost, wh)).Length > 0)
        {
            return "MOVES";
        }
        if (line is null)
        {
            db.OpeningStock.Add(new OpeningStock { ProductID = p.ProductID, WarehouseID = wh, Quantity = quantity, UnitCost = cost });
            await db.SaveChangesAsync();
            return "ADDED";
        }
        line.Quantity = quantity;
        line.UnitCost = cost;
        await db.SaveChangesAsync();
        return "UPDATED";
    }

    /// <summary>IsNumeric of VBA on a cell (invariant, or the culture of the sheet).</summary>
    public static bool TryNumber(string? text, out decimal value)
    {
        string t = (text ?? "").Trim();
        if (decimal.TryParse(t, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out value))
        {
            return true;
        }
        if (double.TryParse(t, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double d)
            && !double.IsNaN(d) && !double.IsInfinity(d))
        {
            value = (decimal)d;
            return true;
        }
        value = 0;
        return false;
    }

    /// <summary>ImportOpeningStock over the rows of the first sheet (the first row = the titles): code (or barcode), quantity, cost;
    /// or the template's code, name, quantity, cost, warehouse. Returns the summary.</summary>
    public async Task<string> ImportStockAsync(ActingUser user, IReadOnlyList<IReadOnlyList<string>> rows, string fileName)
    {
        await using var db = await factory.CreateDbContextAsync();
        string msg = await StockReadyAsync(db, user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return msg;
        }
        int fields = rows.Count == 0 ? 0 : rows[0].Count;
        if (fields < 2)
        {
            return "الملف يحتاج عمودين على الأقل: الكود والكمية، ثم التكلفة.";
        }
        int qCol = fields >= 4 ? 2 : 1, cCol = fields >= 4 ? 3 : 2;
        int added = 0, updated = 0, unknown = 0, refused = 0;
        string codes = "";
        foreach (var row in rows.Skip(1))
        {
            string Cell(int i) => i < row.Count ? row[i] : "";
            string result;
            if (fields > 4 && qCol == 2)                         // the template: code, name, quantity, cost, warehouse
            {
                result = await ImportRowAsync(db, Cell(0), Cell(qCol), Cell(cCol), Cell(4));
            }
            else if (fields > cCol)
            {
                result = await ImportRowAsync(db, Cell(0), Cell(qCol), Cell(cCol));
            }
            else
            {
                result = await ImportRowAsync(db, Cell(0), Cell(qCol), null);
            }
            switch (result)
            {
                case "ADDED": added++; break;
                case "UPDATED": updated++; break;
                case "UNKNOWN":
                    unknown++;
                    if (unknown <= 10)
                    {
                        codes += "  " + Cell(0);
                    }
                    break;
                case "EMPTY": break;
                default: refused++; break;
            }
        }
        Audit.LogAction(db, user, "OPENING_STOCK_IMPORT", "OpeningStock", "",
                        "Added=" + N(added) + " Updated=" + N(updated) + " Unknown=" + N(unknown) + " Refused=" + N(refused) + " File=" + fileName);
        await db.SaveChangesAsync();
        string summary = "أُضيف " + N(added) + " صنفًا، وعُدّل " + N(updated) + ".";
        if (refused > 0)
        {
            summary += "\n" + "لم يُؤخذ " + N(refused) + " سطرًا: كمية غير صحيحة، أو صنف له حركات، أو رصيده مرحّل.";
        }
        if (unknown > 0)
        {
            summary += "\n" + N(unknown) + " كودًا غير موجود:" + codes;
        }
        return summary;
    }

    /// <summary>The titles of the template (OpeningStockTemplateSql).</summary>
    public static readonly string[] TemplateTitles = ["كود الصنف", "اسم الصنف", "الكمية الافتتاحية", "تكلفة الوحدة الافتتاحية", "كود المخزن"];

    /// <summary>OpeningStockTemplateSql: the products of the main warehouse still waiting for their opening stock, in the columns the
    /// import reads.</summary>
    public async Task<List<object?[]>> TemplateRowsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        string whCode = await db.Warehouses.AsNoTracking().Where(w => w.WarehouseID == MainWarehouse).Select(w => w.WarehouseCode).FirstOrDefaultAsync() ?? "";
        var lines = await db.OpeningStock.AsNoTracking().Where(o => o.WarehouseID == MainWarehouse).ToListAsync();
        var moved = db.InventoryTransactions.Where(t => t.WarehouseID == MainWarehouse).Select(t => t.ProductID);
        var products = await db.Products.AsNoTracking().Where(p => p.TrackStock && p.IsActive && !moved.Contains(p.ProductID))
            .OrderBy(p => p.ProductName).Select(p => new { p.ProductID, p.ProductCode, p.ProductName, p.ProductNameEn, p.AverageCost, p.PurchasePrice })
            .ToListAsync();
        var rows = new List<object?[]>();
        foreach (var p in products)
        {
            var o = lines.FirstOrDefault(l => l.ProductID == p.ProductID);
            if (o?.TransactionID is not null)
            {
                continue;
            }
            rows.Add([p.ProductCode, Pick(english, p.ProductName, p.ProductNameEn), o?.Quantity ?? 0m,
                      o?.UnitCost ?? (p.AverageCost > 0 ? p.AverageCost : p.PurchasePrice), whCode]);
        }
        return rows;
    }

    /// <summary>The warehouses a line may be in (STOCK_WAREHOUSES).</summary>
    public async Task<List<OpeningWarehouseChoice>> WarehousesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Warehouses.AsNoTracking().Where(w => w.IsActive).OrderBy(w => w.WarehouseID)
                .Select(w => new { w.WarehouseID, w.WarehouseName, w.WarehouseNameEn }).ToListAsync())
            .Select(w => new OpeningWarehouseChoice(w.WarehouseID, Pick(english, w.WarehouseName, w.WarehouseNameEn))).ToList();
    }

    /// <summary>The start-up date alone (OpeningLoad).</summary>
    public async Task<DateTime?> OpeningDateAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await OpeningDateAsync(db);
    }
}
