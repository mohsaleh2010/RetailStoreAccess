using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Data.Reports;
using RetailStore.Domain;
using RetailStore.Domain.Common;
using RetailStore.Domain.Sales;

namespace RetailStore.Data.Services;

/// <summary>The table handlers of plan 8, batch 8B (docs/91) that modForms calls for its data screens: the accounts tree
/// (modAccounts.ValidateAccount / AccountDeleteProblem / RebuildAccountTree / AccountParentChanged), the expenses
/// (modForms.ValidateExpense, modCurrency.ExpenseCurrencyOK / ExpenseCurrencyChanged, CalcExpenseVat), the recurring
/// expenses (modRecurring: ValidateRecurring, RecurringCurrent, CreateDueExpenses), the units of a product
/// (modProductUnits.ValidateProductUnit) and the prices of a price list (modPriceLists.ValidatePriceListItem), and the
/// information line of the reps (modSalesReps.SalesRepCurrent). Same checks, order and Arabic messages as the VBA.</summary>
public sealed partial class DataScreenService
{
    private const int MaxAccountLevels = 5;
    private const int MaxRecurringPerRun = 36;   // one run never creates more than 3 years of one expense

    // ------------------------------------------------------------------ accounts (modAccounts)

    /// <summary>modAccounts.ValidateAccount. before = the account in the database (null for a new one).</summary>
    private static async Task<SaveResult?> ValidateAccountAsync(RetailDbContext db, Accounts a, Accounts? before)
    {
        int code = a.AccountCode;
        if (before is not null && code != before.AccountCode)
        {
            return SaveResult.Refuse("لا يتغير رقم حساب محفوظ. أنشئ حسابًا جديدًا وعطّل القديم.", "AccountCode");
        }
        string ownKey = before is null ? "" : await db.Accounts.AsNoTracking().Where(x => x.AccountCode == code)
                                                   .Select(x => x.TreeKey).FirstOrDefaultAsync() ?? "";
        if (a.ParentCode is not { } parent)
        {
            if (code >= 10)
            {
                return SaveResult.Refuse("اختر الحساب الرئيسي الذي يتبعه هذا الحساب.", "ParentCode");
            }
        }
        else
        {
            if (parent == code)
            {
                return SaveResult.Refuse("لا يتبع الحساب نفسه.", "ParentCode");
            }
            var main = await db.Accounts.AsNoTracking().FirstOrDefaultAsync(x => x.AccountCode == parent);
            if (main is null)
            {
                return SaveResult.Refuse("الحساب الرئيسي غير موجود.", "ParentCode");
            }
            if (main.IsPosting)
            {
                return SaveResult.Refuse("الحساب الرئيسي يجب أن يكون حسابًا تجميعيًا (لا يقبل القيود).\n" +
                                         "إذا لم تكن عليه قيود ألغِ «حساب فرعي» فيه أولًا.", "ParentCode");
            }
            string parentKey = main.TreeKey ?? "";
            if (ownKey.Length > 0 && parentKey.StartsWith(ownKey, StringComparison.Ordinal))
            {
                return SaveResult.Refuse("لا يتبع الحساب حسابًا من الحسابات التابعة له.", "ParentCode");
            }
            // the account and everything under it must stay within the levels of the tree
            int depth = 1;
            if (ownKey.Length > 0)
            {
                var keys = await db.Accounts.AsNoTracking().Where(x => x.TreeKey != null).Select(x => new { x.TreeKey, x.AccountLevel }).ToListAsync();
                int deepest = keys.Where(x => x.TreeKey!.StartsWith(ownKey, StringComparison.Ordinal))
                                  .Select(x => (int)x.AccountLevel).DefaultIfEmpty(0).Max();
                depth = Math.Max(1, deepest - ownKey.Length / 10 + 1);
            }
            if (main.AccountLevel + depth > MaxAccountLevels)
            {
                return SaveResult.Refuse("شجرة الحسابات " + MaxAccountLevels + " مستويات على الأكثر.", "ParentCode");
            }
            a.AccountType = main.AccountType;                     // AccountParentChanged
        }
        if (a.IsSystem && before is not null && (a.IsPosting != before.IsPosting || a.AccountType != before.AccountType))
        {
            return SaveResult.Refuse("هذا حساب أساسي تستخدمه القيود الآلية: لا يتغير نوعه، ولا يتحول بين رئيسي وفرعي.");
        }
        if (before is not null)
        {
            if (!a.IsPosting && await AccountHasEntriesAsync(db, code))
            {
                return SaveResult.Refuse("على هذا الحساب قيود، فيبقى حسابًا فرعيًا.", "IsPosting");
            }
            if (a.IsPosting && await db.Accounts.AnyAsync(x => x.ParentCode == code))
            {
                return SaveResult.Refuse("لهذا الحساب حسابات تابعة، فيبقى حسابًا رئيسيًا.", "IsPosting");
            }
        }
        return null;
    }

    private static async Task<bool> AccountHasEntriesAsync(RetailDbContext db, int code) =>
        await db.JournalLines.AnyAsync(l => l.AccountCode == code) || await db.ManualEntryLines.AnyAsync(l => l.AccountCode == code);

    /// <summary>modAccounts.AccountDeleteProblem: "" = it can be deleted (an account with entries is refused by its
    /// relationships, and the screen offers to deactivate it).</summary>
    public static async Task<string> AccountDeleteProblemAsync(RetailDbContext db, int code) =>
        await db.Accounts.AnyAsync(x => x.ParentCode == code) ? "لهذا الحساب حسابات تابعة. احذفها أو انقلها أولًا." : "";

    // ------------------------------------------------------------------ expenses (modForms.ValidateExpense, modCurrency)

    /// <summary>modForms.ValidateExpense: an expense of a cash voucher is not changed here; the currency (ExpenseCurrencyOK),
    /// the total, the user and cost centre, the box of a cash expense, the bank of a transfer; a date in the future is asked.</summary>
    private async Task<SaveResult?> ValidateExpenseAsync(RetailDbContext db, Expenses x, Expenses? before, ActingUser user, bool confirmed)
    {
        if (before is not null && await db.CashVouchers.AnyAsync(v => v.ExpenseID == x.ExpenseID))
        {
            return SaveResult.Refuse("هذا المصروف مسجل من سند صرف نقدية في الخزينة ولا يُعدَّل من هنا.\n" +
                                     "للتصحيح سجّل سند قبض نقدية بالمبلغ ثم سند صرف جديد.");
        }
        var settings = await SettingsReader.ReadAsync(db);
        string baseCurrency = string.IsNullOrWhiteSpace(settings.CurrencyCode) ? "SAR" : settings.CurrencyCode;
        if (string.IsNullOrWhiteSpace(x.CurrencyCode))
        {
            x.CurrencyCode = baseCurrency;
        }
        if (string.Equals(x.CurrencyCode.Trim(), baseCurrency, StringComparison.OrdinalIgnoreCase))
        {
            x.ExchangeRate = 1;
            x.ForeignAmount = x.Amount;
            x.ForeignTax = x.Tax;
        }
        else
        {
            string msg = await SalesService.CurrencyProblemAsync(db, x.CurrencyCode.Trim(), x.ExchangeRate, baseCurrency);
            if (msg.Length == 0 && x.ForeignAmount <= 0)
            {
                msg = "اكتب المبلغ بعملة المصروف (" + x.CurrencyCode + ").";
            }
            if (msg.Length > 0)
            {
                return SaveResult.Refuse(msg, msg.StartsWith("اكتب المبلغ", StringComparison.Ordinal) ? "ForeignAmount" : "ExchangeRate");
            }
            x.Amount = ToBase(x.ForeignAmount, x.ExchangeRate);
            x.Tax = ToBase(x.ForeignTax, x.ExchangeRate);
        }
        x.TotalAmount = x.Amount + x.Tax;
        if (x.EmployeeID == 0)
        {
            x.EmployeeID = user.EmployeeID;
        }
        if (before is null && x.CostCenterID is null)
        {
            x.CostCenterID = await SalesService.CostCenterForAsync(db, user.EmployeeID);   // modCostCenters.CostCenterFor
        }
        // a cash expense leaves a cash box (modCash); other payment methods do not
        if ((x.PaymentMethodID ?? 0) == SalesService.CashMethodId)
        {
            x.CashBoxID ??= await CurrentCashBoxAsync(db, user);
        }
        else
        {
            x.CashBoxID = null;
        }
        // a bank transfer leaves the default bank (modBank)
        if ((x.PaymentMethodID ?? 0) != SalesService.BankTransferMethodId)
        {
            x.BankID = null;
        }
        else
        {
            x.BankID ??= await SalesService.BankForAsync(db, settings, x.PaymentMethodID, x.TotalAmount);
        }
        if (!confirmed && x.ExpenseDate.Date > DateTime.Today)
        {
            return SaveResult.Ask("تاريخ المصروف في المستقبل. هل تريد الحفظ على أي حال؟", "ExpenseDate");
        }
        return null;
    }

    /// <summary>modCurrency.ToBase: an amount in the document currency -> the program currency (2 decimals).</summary>
    private static decimal ToBase(decimal amount, decimal rate) => MoneyMath.RoundMoney(amount * rate);

    /// <summary>modCash.CurrentCashBoxID: the custody box of the rep day, else the user's box (null = none).</summary>
    private async Task<int?> CurrentCashBoxAsync(RetailDbContext db, ActingUser user)
    {
        if (user.RepDay is { } day)
        {
            return day.CashBoxID;
        }
        int box = await new SalesService(factory, permissions).CurrentCashBoxAsync(db, user.EmployeeID);
        return box > 0 ? box : null;
    }

    /// <summary>modCurrency.RateOn: the rate of the currency on a day, the last one on or before it (1 for the program
    /// currency, 0 when none).</summary>
    private static async Task<decimal> RateOnAsync(RetailDbContext db, string? code, DateTime when, string baseCurrency)
    {
        if (string.IsNullOrWhiteSpace(code) || string.Equals(code.Trim(), baseCurrency, StringComparison.OrdinalIgnoreCase))
        {
            return 1;
        }
        var day = when.Date;
        return await db.CurrencyRates.AsNoTracking().Where(r => r.CurrencyCode == code && r.RateDate <= day)
            .OrderByDescending(r => r.RateDate).Select(r => (decimal?)r.Rate).FirstOrDefaultAsync() ?? 0;
    }

    // ------------------------------------------------------------------ recurring expenses (modRecurring)

    /// <summary>modRecurring.ValidateRecurring: the amount, the end after the start, the box / bank kept only for their
    /// method, and the next due date computed again when the schedule changed.</summary>
    private static SaveResult? ValidateRecurring(RecurringExpenses r, RecurringExpenses? before)
    {
        if (r.Amount <= 0)
        {
            return SaveResult.Refuse("اكتب المبلغ.", "Amount");
        }
        if (r.EndDate is { } end && end < r.StartDate)
        {
            return SaveResult.Refuse("تاريخ النهاية قبل تاريخ البداية.", "EndDate");
        }
        if (r.PaymentMethodID != SalesService.CashMethodId)
        {
            r.CashBoxID = null;
        }
        if (r.PaymentMethodID != SalesService.BankTransferMethodId)
        {
            r.BankID = null;
        }
        bool scheduleChanged = before is null || before.StartDate != r.StartDate || before.DueDay != r.DueDay ||
                               before.Frequency != r.Frequency;
        if (scheduleChanged || r.NextDueDate is null)
        {
            r.NextDueDate = r.LastCreatedDate is { } last
                ? DueAfter(new DateTime(last.Year, last.Month, 1), r.Frequency, r.DueDay)
                : FirstDueDate(r.StartDate, r.DueDay);
        }
        return null;
    }

    public static int MonthsOf(string frequency) => frequency switch { "QUARTERLY" => 3, "YEARLY" => 12, _ => 1 };

    /// <summary>modRecurring.FirstDueDate: the first due day on or after the start date.</summary>
    public static DateTime FirstDueDate(DateTime start, int dueDay)
    {
        var d = new DateTime(start.Year, start.Month, 1).AddDays(dueDay - 1);
        return d < start.Date ? new DateTime(start.Year, start.Month, 1).AddMonths(1).AddDays(dueDay - 1) : d;
    }

    /// <summary>modRecurring.DueAfter (DateSerial(y, m + months, day)).</summary>
    public static DateTime DueAfter(DateTime due, string frequency, int dueDay) =>
        new DateTime(due.Year, due.Month, 1).AddMonths(MonthsOf(frequency)).AddDays(dueDay - 1);

    /// <summary>modRecurring.DuePeriodText: "2026/10" for a month, "2026/10 - 2026/12" for a quarter, "2026" for a year.</summary>
    public static string DuePeriodText(DateTime due, string frequency) => frequency switch
    {
        "QUARTERLY" => due.ToString("yyyy/MM", CultureInfo.InvariantCulture) + " - " +
                       new DateTime(due.Year, due.Month, 1).AddMonths(2).ToString("yyyy/MM", CultureInfo.InvariantCulture),
        "YEARLY" => due.ToString("yyyy", CultureInfo.InvariantCulture),
        _ => due.ToString("yyyy/MM", CultureInfo.InvariantCulture),
    };

    /// <summary>modRecurring.DueRecurringCount: the active recurring expenses due by a day.</summary>
    public async Task<int> DueRecurringCountAsync(DateTime asOf)
    {
        await using var db = await factory.CreateDbContextAsync();
        var day = asOf.Date;
        return await db.RecurringExpenses.CountAsync(r => r.IsActive && r.NextDueDate <= day &&
                                                          (r.EndDate == null || r.NextDueDate <= r.EndDate));
    }

    /// <summary>modRecurring.CreateDueExpenses: one ordinary expense per due date up to asOf for every active recurring
    /// expense (or only onlyId), once per date, moving NextDueDate on; a date in a closed period stops that one. Then the
    /// journal (SyncJournal). Returns how many were made and the reasons some were not (one line each).</summary>
    public async Task<(int Created, string Problems)> CreateDueExpensesAsync(ActingUser user, DateTime asOf, int onlyId = 0)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "EXPENSES"))
        {
            return (0, "ليست لديك صلاحية المصروفات.");
        }
        await using var db = await factory.CreateDbContextAsync();
        var settings = await SettingsReader.ReadAsync(db);
        var day = asOf.Date;
        var due = await db.RecurringExpenses.Where(r => r.IsActive && r.NextDueDate <= day && (onlyId == 0 || r.RecurringID == onlyId))
            .OrderBy(r => r.NextDueDate).ThenBy(r => r.RecurringID).ToListAsync();
        int created = 0;
        var problems = new List<string>();
        foreach (var r in due)
        {
            await using var tx = await db.Database.BeginTransactionAsync();
            int n = 0;
            string msg = "";
            var next = r.NextDueDate!.Value.Date;
            while (next <= day && n < MaxRecurringPerRun)
            {
                if (r.EndDate is { } end && next > end)
                {
                    break;
                }
                if (StockService.ClosedPeriodProblem(next, settings.ClosedThrough).Length > 0)
                {
                    msg = "استحقاق " + next.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture) + " في فترة مقفلة، لم يُنشأ.";
                    break;
                }
                // never twice for one date (a second user, or a run that stopped half way)
                if (!await db.Expenses.AnyAsync(e => e.RecurringID == r.RecurringID && e.ExpenseDate == next))
                {
                    db.Expenses.Add(await RecurringExpenseAsync(db, settings, r, next, user));
                    await db.SaveChangesAsync();
                    n++;
                }
                r.LastCreatedDate = next;
                next = DueAfter(next, r.Frequency, r.DueDay);
                r.NextDueDate = next;
                await db.SaveChangesAsync();
            }
            if (n > 0)
            {
                Audit.LogAction(db, user, "RECURRING_CREATE", "RecurringExpenses", r.RecurringID.ToString(CultureInfo.InvariantCulture),
                                n + " expense(s)");
                await db.SaveChangesAsync();
            }
            await tx.CommitAsync();
            created += n;
            if (msg.Length > 0)
            {
                problems.Add(r.RecurringName + ": " + msg);
            }
        }
        if (created > 0 && journal is not null)
        {
            await journal.SyncAsync(user);
        }
        return (created, string.Join("\n", problems));
    }

    /// <summary>modRecurring.AddRecurringExpense: an ordinary expense, as the expense screen saves it.</summary>
    private async Task<Expenses> RecurringExpenseAsync(RetailDbContext db, Settings settings, RecurringExpenses r, DateTime due, ActingUser user)
    {
        decimal total = r.Amount + r.Tax;
        string number;
        int tries = 0;
        do
        {
            number = await NumberSequences.NextNumberAsync(db, "EXPENSE");
            tries++;
        }
        while (tries < 1000 && await db.Expenses.AnyAsync(e => e.ExpenseNumber == number));
        string description = r.RecurringName + " - " + DuePeriodText(due, r.Frequency) +
                             (string.IsNullOrEmpty(r.Description) ? "" : " - " + r.Description);
        string baseCurrency = string.IsNullOrWhiteSpace(settings.CurrencyCode) ? "SAR" : settings.CurrencyCode;
        return new Expenses
        {
            ExpenseNumber = number, ExpenseDate = due, ExpenseTypeID = r.ExpenseTypeID, Amount = r.Amount, Tax = r.Tax,
            TotalAmount = total, PaymentMethodID = r.PaymentMethodID,
            CashBoxID = r.PaymentMethodID == SalesService.CashMethodId ? r.CashBoxID ?? await CurrentCashBoxAsync(db, user) : null,
            BankID = r.PaymentMethodID == SalesService.BankTransferMethodId
                ? r.BankID ?? await SalesService.BankForAsync(db, settings, r.PaymentMethodID, total) : null,
            CostCenterID = r.CostCenterID ?? await SalesService.CostCenterForAsync(db, user.EmployeeID),
            Description = description.Length > 255 ? description[..255] : description,
            EmployeeID = user.EmployeeID, RecurringID = r.RecurringID,
            CurrencyCode = baseCurrency, ExchangeRate = 1, ForeignAmount = r.Amount, ForeignTax = r.Tax,
        };
    }

    // ------------------------------------------------------------------ units of a product, prices of a list

    /// <summary>modProductUnits.ValidateProductUnit (ProductUnitProblem); an empty barcode is kept as Null.</summary>
    private static async Task<SaveResult?> ValidateProductUnitAsync(RetailDbContext db, ProductUnits u)
    {
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == u.ProductID);
        if (p is null || u.UnitID == 0)
        {
            return SaveResult.Refuse("اختر الصنف والوحدة.", p is null ? "ProductID" : "UnitID");
        }
        if (SalesService.IsBaseUnit(p, u.UnitID))
        {
            return SaveResult.Refuse("هذه هي الوحدة الصغرى للصنف نفسه (من شاشة المنتجات): اختر وحدة أكبر مثل الكرتونة.", "UnitID");
        }
        if (u.UnitFactor <= 0 || u.UnitFactor == 1)
        {
            return SaveResult.Refuse("عدد الوحدات الصغرى في الوحدة يجب أن يكون أكبر من صفر وغير 1.", "UnitFactor");
        }
        string code = (u.Barcode ?? "").Trim();
        if (code.Length > 0 && await db.Products.AnyAsync(x => x.Barcode == code || x.ProductCode == code))
        {
            return SaveResult.Refuse("الباركود " + code + " مستخدم باركودًا أو كودًا لصنف.", "Barcode");
        }
        if (code.Length == 0)
        {
            u.Barcode = null;
        }
        return null;
    }

    /// <summary>modPriceLists.ValidatePriceListItem (PriceListItemProblem); the smallest unit is kept as Null.</summary>
    private static async Task<SaveResult?> ValidatePriceListItemAsync(RetailDbContext db, PriceListItems i)
    {
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == i.ProductID);
        if (i.PriceListID == 0 || p is null)
        {
            return SaveResult.Refuse("اختر القائمة والصنف.", i.PriceListID == 0 ? "PriceListID" : "ProductID");
        }
        if (i.UnitPrice <= 0)
        {
            return SaveResult.Refuse("السعر يجب أن يكون أكبر من صفر.", "UnitPrice");
        }
        if (await SalesService.UnitFactorOfAsync(db, p, i.UnitID) <= 0)
        {
            return SaveResult.Refuse("هذه الوحدة ليست من وحدات الصنف. عرّفها من «وحدات الصنف» في شاشة المنتجات.", "UnitID");
        }
        if (i.ValidFrom is { } from && i.ValidTo is { } to && to.Date < from.Date)
        {
            return SaveResult.Refuse("تاريخ «ساري حتى» قبل «ساري من».", "ValidTo");
        }
        int? unit = SalesService.IsBaseUnit(p, i.UnitID) ? null : i.UnitID;
        DateTime? start = i.ValidFrom?.Date;
        bool same = await db.PriceListItems.AnyAsync(x => x.PriceListID == i.PriceListID && x.ProductID == i.ProductID &&
                                                         x.UnitID == unit && x.ValidFrom == start && x.PriceListItemID != i.PriceListItemID);
        if (same)
        {
            return SaveResult.Refuse("للصنف بهذه الوحدة سعر في القائمة يبدأ في التاريخ نفسه. عدّله بدل إضافة سعر آخر.");
        }
        i.UnitID = unit;                                          // LineUnitID
        return null;
    }

    // ------------------------------------------------------------------ promotions and coupons (modPromotions, docs/114)

    /// <summary>modPromotions.ValidatePromotion (PromotionProblem).</summary>
    private static SaveResult? ValidatePromotion(Promotions p)
    {
        string msg = PromotionEngine.PromotionProblem(p.PromoType, p.ProductID, p.CategoryID, p.DiscountPercent, p.BuyQty, p.GetQty,
                                                      p.GetPercent, p.ValidFrom, p.ValidTo);
        return msg.Length > 0 ? SaveResult.Refuse(msg) : null;
    }

    /// <summary>modPromotions.ValidateCoupon (the code trimmed, CouponSetupProblem).</summary>
    private static SaveResult? ValidateCoupon(Coupons c)
    {
        c.CouponCode = (c.CouponCode ?? "").Trim();
        string msg = PromotionEngine.CouponSetupProblem(c.DiscountPercent, c.DiscountAmount, c.ValidFrom, c.ValidTo);
        return msg.Length > 0 ? SaveResult.Refuse(msg) : null;
    }

    // ------------------------------------------------------------------ after a change, field hooks, information lines

    /// <summary>A saved or deleted expense gets its journal entry at once (SyncJournal), as the bank transactions do.</summary>
    private async Task AfterChangeAsync(object e, ActingUser user)
    {
        if (e is Expenses && journal is not null)
        {
            await journal.SyncAsync(user);
        }
    }

    /// <summary>modForms.FieldChanged on the web: what the Access screen fills when a field changes (the type of a main
    /// account, the amounts of an expense in another currency, its total and its box). Returns true when it changed the
    /// record (the screen shows it again).</summary>
    public async Task<bool> FieldChangedAsync<T>(ScreenSpec<T> spec, T record, string field, ActingUser user) where T : class, new()
    {
        await using var db = await factory.CreateDbContextAsync();
        switch (record)
        {
            case Accounts a when field == "ParentCode" && a.ParentCode is { } parent:
                string? kind = await db.Accounts.AsNoTracking().Where(x => x.AccountCode == parent).Select(x => x.AccountType).FirstOrDefaultAsync();
                if (kind is not null)
                {
                    a.AccountType = kind;                         // AccountParentChanged
                    return true;
                }
                return false;
            case Expenses x:
                var settings = await SettingsReader.ReadAsync(db);
                string baseCurrency = string.IsNullOrWhiteSpace(settings.CurrencyCode) ? "SAR" : settings.CurrencyCode;
                bool isBase = string.IsNullOrWhiteSpace(x.CurrencyCode) ||
                              string.Equals(x.CurrencyCode.Trim(), baseCurrency, StringComparison.OrdinalIgnoreCase);
                if (field is "CurrencyCode" or "ExpenseDate")      // modCurrency.ExpenseCurrencyChanged
                {
                    if (isBase)
                    {
                        x.ExchangeRate = 1;
                    }
                    else if (field == "CurrencyCode" || x.ExchangeRate == 1)
                    {
                        decimal rate = await RateOnAsync(db, x.CurrencyCode, x.ExpenseDate, baseCurrency);
                        if (rate > 0)
                        {
                            x.ExchangeRate = rate;
                        }
                    }
                }
                if (!isBase && field is "CurrencyCode" or "ExpenseDate" or "ExchangeRate" or "ForeignAmount" or "ForeignTax")
                {
                    x.Amount = ToBase(x.ForeignAmount, x.ExchangeRate);
                    x.Tax = ToBase(x.ForeignTax, x.ExchangeRate);
                }
                x.TotalAmount = x.Amount + x.Tax;
                if (field == "PaymentMethodID")
                {
                    x.CashBoxID = (x.PaymentMethodID ?? 0) == SalesService.CashMethodId ? x.CashBoxID ?? await CurrentCashBoxAsync(db, user) : null;
                }
                return true;
            default:
                return false;
        }
    }

    /// <summary>The fields a hook of FieldChangedAsync watches on a screen (the web calls it only for them).</summary>
    public static bool HasFieldHook(string table, string field) => (table, field) switch
    {
        ("Accounts", "ParentCode") => true,
        ("Expenses", "CurrencyCode" or "ExpenseDate" or "ExchangeRate" or "ForeignAmount" or "ForeignTax" or "Amount" or "Tax"
                     or "PaymentMethodID") => true,
        _ => false,
    };

    /// <summary>modForms.CalcExpenseVat (the button beside the tax of an expense and a recurring expense): the tax at the
    /// VAT rate of the settings, then the hooks of the tax.</summary>
    public async Task CalcVatAsync<T>(ScreenSpec<T> spec, T record, ActingUser user) where T : class, new()
    {
        await using var db = await factory.CreateDbContextAsync();
        decimal rate = (await SettingsReader.ReadAsync(db)).VATRate;
        switch (record)
        {
            case Expenses x:
                x.Tax = MoneyMath.RoundMoney(x.Amount * rate);
                await FieldChangedAsync(spec, record, "Tax", user);
                break;
            case RecurringExpenses r:
                r.Tax = MoneyMath.RoundMoney(r.Amount * rate);
                break;
        }
    }

    /// <summary>The information lines the Access screen writes for its record (an Info field without a text):
    /// modRecurring.RecurringCurrent and modSalesReps.SalesRepCurrent. Name of the field -> its text ("" = none).</summary>
    public async Task<Dictionary<string, string>> InfoAsync<T>(ScreenSpec<T> spec, T record, bool isNew, bool english, ActingUser? user = null)
        where T : class, new()
    {
        var info = new Dictionary<string, string>();
        await using var db = await factory.CreateDbContextAsync();
        switch (record)
        {
            case Employees emp when spec.Name == "frmUsers":
                info["lblPasswordState"] = UserAdminService.PasswordState(emp, isNew, DateTime.Now);    // modSecurityScreens.UserCurrent
                break;
            case Settings:
                info["lblStoreNameNote"] = await permissions.CanChangeStoreNameAsync((user ?? ActingUser.Nobody).EmployeeID)
                    ? "" : "تغيير اسم المحل يتم عن طريق المبرمج.";                                   // modForms.SettingsScreenLoad
                break;
            case RecurringExpenses r:
                if (isNew)
                {
                    info["lblRecurringInfo"] = "يُنشأ المصروف في يوم الاستحقاق من كل فترة، بدءًا من تاريخ البداية.";
                    break;
                }
                int n = await db.Expenses.CountAsync(e => e.RecurringID == r.RecurringID);
                decimal total = await db.Expenses.Where(e => e.RecurringID == r.RecurringID).SumAsync(e => (decimal?)e.TotalAmount) ?? 0;
                string text = "أُنشئ منه " + n + " مصروف بإجمالي " + total.ToString("#,##0.00", CultureInfo.InvariantCulture);
                if (!r.IsActive)
                {
                    text += "   (متوقف)";
                }
                else if (r.NextDueDate is { } next && next.Date <= DateTime.Today)
                {
                    text += "   - مستحق الآن: اضغط «إنشاء المستحق الآن»";
                }
                info["lblRecurringInfo"] = text;
                break;
            case SalesReps rep when !isNew && rep.SalesRepID > 0:
                var today = DateTime.Today;
                var period = new Dictionary<string, object?> { ["PeriodStart"] = new DateTime(today.Year, today.Month, 1), ["PeriodEnd"] = today };
                var line = "";
                var perf = await SavedQueryRunner.RunAsync(db, "RepPerformanceQuery", period,
                                                           [new QueryFilter("SalesRepID", "=", rep.SalesRepID)], english);
                if (perf.FirstOrDefault() is { } row)
                {
                    line = "هذا الشهر: صافي المبيعات " + row.Num("NetSales").ToString("#,##0.00", CultureInfo.InvariantCulture) +
                           "   التحصيل " + row.Num("Collections").ToString("#,##0.00", CultureInfo.InvariantCulture);
                    if (row.Value("Achievement") is not null)
                    {
                        line += "   الإنجاز " + row.Num("Achievement").ToString("0%", CultureInfo.InvariantCulture);
                    }
                }
                var payable = await SavedQueryRunner.RunAsync(db, "RepCommissionBalanceQuery", new Dictionary<string, object?>(),
                                                              [new QueryFilter("SalesRepID", "=", rep.SalesRepID)], english);
                decimal owed = payable.FirstOrDefault()?.Num("Payable") ?? 0;
                int customers = await db.Customers.CountAsync(c => c.SalesRepID == rep.SalesRepID);
                line += "   العمولات المستحقة " + owed.ToString("#,##0.00", CultureInfo.InvariantCulture) + "   العملاء " + customers;
                info["lblRepInfo"] = line.Trim();
                break;
        }
        return info;
    }

    // ------------------------------------------------------------------ users and settings (plan 8, batch 8I, docs/106)

    /// <summary>modSecurity.ValidateEmployee (frmUsers): the user name (3 characters at least, no spaces, trimmed); one's own account
    /// stays active and keeps its role; an active administrator stays. before = the user in the database (null for a new one).</summary>
    private static async Task<SaveResult?> ValidateEmployeeAsync(RetailDbContext db, Employees e, Employees? before, ActingUser user)
    {
        string name = (e.Username ?? "").Trim();
        if (name.Length < 3 || name.Contains(' '))
        {
            return SaveResult.Refuse("اسم المستخدم 3 أحرف على الأقل وبدون مسافات.", "Username");
        }
        e.Username = name;
        if (before is null)
        {
            return null;
        }
        if (e.EmployeeID == user.EmployeeID)
        {
            if (!e.IsActive)
            {
                return SaveResult.Refuse("لا يمكنك تعطيل حسابك وأنت مسجل الدخول به.", "IsActive");
            }
            if (e.RoleID != before.RoleID)
            {
                return SaveResult.Refuse("لا يمكنك تغيير دورك بنفسك.", "RoleID");
            }
        }
        bool wasAdmin = before.RoleID == AppData.AdminRoleId && before.IsActive;
        bool staysAdmin = e.RoleID == AppData.AdminRoleId && e.IsActive;
        if (wasAdmin && !staysAdmin &&
            !await db.Employees.AnyAsync(x => x.RoleID == AppData.AdminRoleId && x.IsActive && !x.IsDeveloper && x.EmployeeID != e.EmployeeID))
        {
            return SaveResult.Refuse("يجب أن يبقى مدير نظام نشط واحد على الأقل.");
        }
        return null;
    }

    /// <summary>modForms.SettingsScreenLoad: the shop name is changed by the programmer, or an administrator he allows; the permission
    /// itself (AllowAdminCompanyName) by the programmer only; the operating country only in Access (modCountry.SettingsAfterSave
    /// changes the defaults of the data file, which the web cannot do).</summary>
    private async Task SettingsLockedAsync(HashSet<string> locked, ActingUser user)
    {
        if (!await permissions.CanChangeStoreNameAsync(user.EmployeeID))
        {
            locked.Add("StoreName");
            locked.Add("StoreNameEn");
        }
        if (!await permissions.IsDeveloperAsync(user.EmployeeID))
        {
            locked.Add("AllowAdminCompanyName");
        }
        locked.Add("CountryCode");
    }

    /// <summary>The message of the web when the operating country is changed (Access changes it: modCountry.SettingsCountryCheck).</summary>
    public const string CountryInAccess = "تغيير دولة التشغيل يتم من شاشة الإعدادات في Access.";

    /// <summary>modForms.ValidateSettings: the shop name, the programmer's option, the country, the tax number of the country, then the
    /// questions of an empty tax number and of a rate other than the country's (asked together; "yes" saves).</summary>
    private async Task<SaveResult?> ValidateSettingsAsync(RetailDbContext db, Settings s, Settings? before, ActingUser user, bool confirmed)
    {
        before ??= await SettingsReader.ReadAsync(db);
        if (!await permissions.CanChangeStoreNameAsync(user.EmployeeID) &&
            ((s.StoreName ?? "") != (before.StoreName ?? "") || (s.StoreNameEn ?? "") != (before.StoreNameEn ?? "")))
        {
            return SaveResult.Refuse("تغيير اسم المحل يتم عن طريق المبرمج.", "StoreName");
        }
        if (!await permissions.IsDeveloperAsync(user.EmployeeID) && s.AllowAdminCompanyName != before.AllowAdminCompanyName)
        {
            return SaveResult.Refuse("هذا الخيار للمبرمج فقط.", "AllowAdminCompanyName");
        }
        string country = CountryRules.Normalize(s.CountryCode);
        if (country != CountryRules.Normalize(before.CountryCode))
        {
            return SaveResult.Refuse(CountryInAccess, "CountryCode");                       // SettingsCountryCheck
        }
        string taxProblem = CountryRules.TaxNumberProblem(s.VATNumber, country);
        if (taxProblem.Length > 0)
        {
            return SaveResult.Refuse(taxProblem, "VATNumber");
        }
        if (confirmed)
        {
            return null;
        }
        var questions = new List<string>();
        if (string.IsNullOrWhiteSpace(s.VATNumber))
        {
            questions.Add("لم يُدخل الرقم الضريبي، ولن تكون الفواتير فواتير ضريبية نظامية.\n" + "هل تريد الحفظ على أي حال؟");
        }
        decimal rate = country == "EG" ? 0.14m : 0.15m;                                      // modCountry.CountryVatRate
        if (s.VATRate != rate)
        {
            questions.Add("نسبة الضريبة ليست " + (rate * 100).ToString("0", CultureInfo.InvariantCulture) + "% المعمول بها في " +
                          (country == "EG" ? "مصر" : "السعودية") + ". هل أنت متأكد؟");          // modCountry.CountryName
        }
        return questions.Count > 0 ? SaveResult.Ask(string.Join("\n", questions), questions.Count == 1 && string.IsNullOrWhiteSpace(s.VATNumber)
                                                                                  ? "VATNumber" : "VATRate") : null;
    }
}
