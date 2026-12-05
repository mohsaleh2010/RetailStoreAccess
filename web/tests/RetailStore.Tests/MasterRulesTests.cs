using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>Plan 8, batch 8B (docs/91): the master data with rules moved to the web - the accounts tree (modAccounts),
/// the units of a product (modProductUnits), the prices of a list (modPriceLists), the expenses (modForms.ValidateExpense)
/// and the recurring expenses (modRecurring), with the joined columns of their lists.</summary>
public class MasterRulesTests
{
    private static async Task<Products> ProductAsync(TestDb t, string code = "T-1")
    {
        await using var db = t.CreateDbContext();
        var p = new Products { ProductCode = code, ProductName = "TEST صنف " + code, UnitID = 1, SellingPrice = 10, IsActive = true, TrackStock = true };
        db.Products.Add(p);
        await db.SaveChangesAsync();
        return p;
    }

    [Fact]
    public async Task An_account_follows_a_main_account_takes_its_type_and_its_level_and_keeps_its_number()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.Accounts;
        Assert.True(spec.TypedKey);

        var a = await t.Screens.NewAsync(spec);
        a.AccountCode = 1188;
        a.AccountName = "TEST حساب";
        a.IsPosting = true;
        a.AccountType = "EXPENSE";
        var noParent = await t.Screens.SaveAsync(spec, a, true, TestDb.Admin);
        Assert.Equal("اختر الحساب الرئيسي الذي يتبعه هذا الحساب.", noParent.Message);
        Assert.Equal("ParentCode", noParent.Field);

        int posting;
        await using (var db = t.CreateDbContext())
        {
            posting = await db.Accounts.Where(x => x.IsPosting).Select(x => x.AccountCode).FirstAsync();
        }
        a.ParentCode = posting;
        var underPosting = await t.Screens.SaveAsync(spec, a, true, TestDb.Admin);
        Assert.StartsWith("الحساب الرئيسي يجب أن يكون حسابًا تجميعيًا", underPosting.Message);

        a.ParentCode = 1100;                                      // النقدية بالخزينة والصناديق (main, under 11)
        var saved = await t.Screens.SaveAsync(spec, a, true, TestDb.Admin);
        Assert.True(saved.Status == SaveStatus.Saved, saved.Message);
        await using (var db = t.CreateDbContext())
        {
            var row = await db.Accounts.SingleAsync(x => x.AccountCode == 1188);
            var main = await db.Accounts.SingleAsync(x => x.AccountCode == 1100);
            Assert.Equal("ASSET", row.AccountType);               // the type of its main account
            Assert.Equal(main.AccountLevel + 1, row.AccountLevel);  // placed in the tree after the save
            Assert.StartsWith(main.TreeKey!, row.TreeKey!);
        }

        var loaded = (await t.Screens.LoadAsync(spec, 1188))!;
        Assert.Contains("AccountCode", (await t.Screens.StateAsync(spec, loaded, false)).LockedFields);
        var parentDelete = await t.Screens.DeleteAsync(spec, 1100, TestDb.Admin);
        Assert.Equal("لهذا الحساب حسابات تابعة. احذفها أو انقلها أولًا.", parentDelete.Message);
        Assert.Equal(SaveStatus.Saved, (await t.Screens.DeleteAsync(spec, 1188, TestDb.Admin)).Status);
    }

    [Fact]
    public async Task A_record_that_names_a_missing_row_is_refused_with_the_message_of_access()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.SalesRepTargets;
        var target = await t.Screens.NewAsync(spec);
        target.SalesRepID = 999;                                  // no such rep (an id sent through the API)
        target.TargetYear = 2026;
        target.TargetMonth = 12;
        target.TargetAmount = 1000;
        var r = await t.Screens.SaveAsync(spec, target, true, TestDb.Admin);
        Assert.Equal(SaveStatus.Refused, r.Status);
        Assert.Equal(DataScreenService.NoSuchChoice, r.Message);   // modForms.FormError 3201, not an error 500
    }

    [Fact]
    public async Task The_parent_of_an_account_gives_its_type_on_the_screen()
    {
        using var t = new TestDb();
        var a = await t.Screens.NewAsync(ScreenSpecs.Accounts);
        a.ParentCode = 1100;
        Assert.True(DataScreenService.HasFieldHook("Accounts", "ParentCode"));
        Assert.True(await t.Screens.FieldChangedAsync(ScreenSpecs.Accounts, a, "ParentCode", TestDb.Admin));
        Assert.Equal("ASSET", a.AccountType);
    }

    [Fact]
    public async Task A_product_unit_is_a_bigger_unit_with_a_factor_and_a_free_barcode()
    {
        using var t = new TestDb();
        var p = await ProductAsync(t);
        var spec = ScreenSpecs.ProductUnits;
        var u = await t.Screens.NewAsync(spec);
        u.ProductID = p.ProductID;
        u.UnitID = 1;                                             // the smallest unit of the product
        u.UnitFactor = 12;
        Assert.Equal("UnitID", (await t.Screens.SaveAsync(spec, u, true, TestDb.Admin)).Field);

        u.UnitID = 3;
        u.UnitFactor = 1;
        Assert.Equal("عدد الوحدات الصغرى في الوحدة يجب أن يكون أكبر من صفر وغير 1.", (await t.Screens.SaveAsync(spec, u, true, TestDb.Admin)).Message);

        u.UnitFactor = 12;
        u.Barcode = "T-1";                                        // the code of a product
        Assert.Equal("الباركود T-1 مستخدم باركودًا أو كودًا لصنف.", (await t.Screens.SaveAsync(spec, u, true, TestDb.Admin)).Message);

        u.Barcode = " ";
        var saved = await t.Screens.SaveAsync(spec, u, true, TestDb.Admin);
        Assert.True(saved.Status == SaveStatus.Saved, saved.Message);
        var row = Assert.Single(await t.Screens.ListAsync(spec, "", false, false));
        Assert.Contains("TEST صنف T-1", row.Cells);              // the product of the unit by its name (a joined column)
        await using var db = t.CreateDbContext();
        Assert.Null((await db.ProductUnits.SingleAsync()).Barcode);
    }

    [Fact]
    public async Task A_list_price_is_above_zero_in_a_unit_of_the_product_and_once_per_start_date()
    {
        using var t = new TestDb();
        var p = await ProductAsync(t);
        int listId;
        await using (var db = t.CreateDbContext())
        {
            var list = new PriceLists { ListName = "TEST جملة", IsActive = true };
            db.PriceLists.Add(list);
            await db.SaveChangesAsync();
            listId = list.PriceListID;
        }
        var spec = ScreenSpecs.PriceListItems;
        var i = await t.Screens.NewAsync(spec);
        i.PriceListID = listId;
        i.ProductID = p.ProductID;
        i.UnitID = 1;
        i.UnitPrice = 0;
        // the rule of the table (Access: > 0) speaks before the check of the screen, as in Access
        Assert.Equal("UnitPrice", (await t.Screens.SaveAsync(spec, i, true, TestDb.Admin)).Field);

        i.UnitPrice = 9;
        i.UnitID = 3;                                             // not a unit of the product
        Assert.Equal("UnitID", (await t.Screens.SaveAsync(spec, i, true, TestDb.Admin)).Field);

        i.UnitID = 1;
        i.ValidFrom = new DateTime(2026, 5, 1);
        i.ValidTo = new DateTime(2026, 4, 1);
        Assert.Equal("تاريخ «ساري حتى» قبل «ساري من».", (await t.Screens.SaveAsync(spec, i, true, TestDb.Admin)).Message);

        i.ValidTo = null;
        var saved = await t.Screens.SaveAsync(spec, i, true, TestDb.Admin);
        Assert.True(saved.Status == SaveStatus.Saved, saved.Message);
        await using (var db = t.CreateDbContext())
        {
            Assert.Null((await db.PriceListItems.SingleAsync()).UnitID);   // the smallest unit is kept as Null
        }

        var again = await t.Screens.NewAsync(spec);
        again.PriceListID = listId;
        again.ProductID = p.ProductID;
        again.UnitID = 1;
        again.UnitPrice = 8;
        again.ValidFrom = new DateTime(2026, 5, 1);
        Assert.StartsWith("للصنف بهذه الوحدة سعر في القائمة يبدأ في التاريخ نفسه.", (await t.Screens.SaveAsync(spec, again, true, TestDb.Admin)).Message);

        Assert.Single(await t.Screens.ListAsync(spec, "جملة", false, false));    // the search reads the joined list name
    }

    [Fact]
    public async Task An_expense_asks_about_a_future_date_and_fills_its_total()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.Expenses;
        var e = await t.Screens.NewAsync(spec);
        e.ExpenseTypeID = 1;
        e.PaymentMethodID = 1;
        e.Amount = 100;
        await t.Screens.FieldChangedAsync(spec, e, "Amount", TestDb.Admin);
        e.Tax = 15;
        await t.Screens.FieldChangedAsync(spec, e, "Tax", TestDb.Admin);
        Assert.Equal(115, e.TotalAmount);
        e.ExpenseDate = DateTime.Today.AddDays(3);
        var ask = await t.Screens.SaveAsync(spec, e, true, TestDb.Admin);
        Assert.Equal(SaveStatus.NeedsConfirmation, ask.Status);
        Assert.Equal("تاريخ المصروف في المستقبل. هل تريد الحفظ على أي حال؟", ask.Message);
        var saved = await t.Screens.SaveAsync(spec, e, true, TestDb.Admin, true);
        Assert.True(saved.Status == SaveStatus.Saved, saved.Message);
        await using var db = t.CreateDbContext();
        var row = await db.Expenses.SingleAsync();
        Assert.False(string.IsNullOrEmpty(row.ExpenseNumber));
        Assert.Equal(1, row.EmployeeID);
        Assert.NotNull(row.CashBoxID);                            // a cash expense leaves a box
    }

    [Fact]
    public async Task A_recurring_expense_creates_each_due_month_once()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.RecurringExpenses;
        var r = await t.Screens.NewAsync(spec);
        r.RecurringName = "TEST إيجار";
        r.ExpenseTypeID = 1;
        r.PaymentMethodID = 1;
        r.Frequency = "MONTHLY";
        r.DueDay = 5;
        r.StartDate = DateTime.Today.AddMonths(-2);
        r.Amount = 0;
        Assert.Equal("Amount", (await t.Screens.SaveAsync(spec, r, true, TestDb.Admin)).Field);   // the rule of the table first
        r.Amount = 1000;
        r.EndDate = r.StartDate.AddDays(-1);
        Assert.Equal("تاريخ النهاية قبل تاريخ البداية.", (await t.Screens.SaveAsync(spec, r, true, TestDb.Admin)).Message);
        r.EndDate = null;
        var saved = await t.Screens.SaveAsync(spec, r, true, TestDb.Admin);
        Assert.True(saved.Status == SaveStatus.Saved, saved.Message);
        Assert.Equal(DataScreenService.FirstDueDate(r.StartDate, 5), r.NextDueDate);

        var first = r.NextDueDate!.Value;
        int expected = 0;
        for (var d = first; d <= DateTime.Today; d = DataScreenService.DueAfter(d, "MONTHLY", 5))
        {
            expected++;
        }
        Assert.Equal(1, await t.Screens.DueRecurringCountAsync(DateTime.Today));
        var (created, problems) = await t.Screens.CreateDueExpensesAsync(TestDb.Admin, DateTime.Today);
        Assert.Equal("", problems);
        Assert.Equal(expected, created);
        Assert.Equal((0, ""), await t.Screens.CreateDueExpensesAsync(TestDb.Admin, DateTime.Today));   // never twice
        Assert.Equal(0, await t.Screens.DueRecurringCountAsync(DateTime.Today));

        await using var db = t.CreateDbContext();
        var expenses = await db.Expenses.OrderBy(e => e.ExpenseDate).ToListAsync();
        Assert.Equal(expected, expenses.Count);
        Assert.All(expenses, e => Assert.Equal(1000, e.TotalAmount));
        Assert.StartsWith("TEST إيجار - " + first.ToString("yyyy/MM", System.Globalization.CultureInfo.InvariantCulture), expenses[0].Description);
        Assert.Contains(await db.AuditLog.ToListAsync(), l => l.ActionType == "RECURRING_CREATE");

        var info = await t.Screens.InfoAsync(spec, (await t.Screens.LoadAsync(spec, r.RecurringID))!, false, false);
        Assert.StartsWith("أُنشئ منه " + expected + " مصروف بإجمالي ", info["lblRecurringInfo"]);
    }
}
