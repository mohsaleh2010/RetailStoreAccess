using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain;

namespace RetailStore.Tests;

/// <summary>Plan 8, batch 8A (docs/90): the simple master data screens moved to the web - the text key of the
/// currencies, the rule texts and unique indexes of Access, the closed period of a bank's opening balance, the filtered
/// account list of a stock party, the links of the extra buttons and the accounting hub.</summary>
public class MasterDataTests
{
    [Fact]
    public async Task A_currency_is_keyed_by_its_code_which_is_locked_once_saved()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.Currencies;
        Assert.True(spec.TextKey);
        Assert.Equal("USD", spec.ParseKey("USD"));

        var e = await t.Screens.NewAsync(spec);
        e.CurrencyCode = "CH";
        e.CurrencyName = "TEST فرنك سويسري";
        var shortCode = await t.Screens.SaveAsync(spec, e, true, TestDb.Admin);
        Assert.Equal(SaveStatus.Refused, shortCode.Status);
        Assert.Equal("رمز العملة 3 أحرف (ISO 4217) مثل USD", shortCode.Message);    // the rule text of Access
        Assert.Equal("CurrencyCode", shortCode.Field);

        e.CurrencyCode = "USD";                                                  // a seed currency
        var taken = await t.Screens.SaveAsync(spec, e, true, TestDb.Admin);
        Assert.Equal(DataScreenService.DuplicateValue, taken.Message);

        e.CurrencyCode = "CHF";
        var saved = await t.Screens.SaveAsync(spec, e, true, TestDb.Admin);
        Assert.True(saved.Status == SaveStatus.Saved, saved.Message);
        Assert.Equal("CHF", saved.KeyText);
        Assert.Equal(0, saved.Key);

        var loaded = (await t.Screens.LoadAsync(spec, "CHF"))!;
        var state = await t.Screens.StateAsync(spec, loaded, false);
        Assert.Contains("CurrencyCode", state.LockedFields);
        loaded.CurrencyName = "TEST فرنك";
        var edit = await t.Screens.SaveAsync(spec, loaded, false, TestDb.Admin);
        Assert.True(edit.Status == SaveStatus.Saved, edit.Message);

        var list = await t.Screens.ListAsync(spec, "CHF", false, false);
        Assert.Equal("CHF", Assert.Single(list).Key);
        await using var db = t.CreateDbContext();
        Assert.Contains(await db.AuditLog.ToListAsync(), l => l.ObjectName == "Currencies" && l.RecordID == "CHF" && l.ActionType == "EDIT");

        Assert.Equal(SaveStatus.Saved, (await t.Screens.DeleteAsync(spec, "CHF", TestDb.Admin)).Status);
        Assert.Null(await t.Screens.LoadAsync(spec, "CHF"));
    }

    [Fact]
    public async Task One_rate_per_currency_and_day_and_the_rate_above_zero()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.CurrencyRates;
        var day = new DateTime(2026, 3, 1);
        var first = new CurrencyRates { CurrencyCode = "USD", RateDate = day, Rate = 3.75m };
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, first, true, TestDb.Admin)).Status);

        var zero = new CurrencyRates { CurrencyCode = "USD", RateDate = day.AddDays(1), Rate = 0 };
        var refused = await t.Screens.SaveAsync(spec, zero, true, TestDb.Admin);
        Assert.Equal(SaveStatus.Refused, refused.Status);
        Assert.Equal("Rate", refused.Field);

        var again = new CurrencyRates { CurrencyCode = "USD", RateDate = day, Rate = 3.8m };
        var twice = await t.Screens.SaveAsync(spec, again, true, TestDb.Admin);
        Assert.Equal(SaveStatus.Refused, twice.Status);
        Assert.Equal(DataScreenService.DuplicateValue, twice.Message);           // the unique index CurrencyCode + RateDate
    }

    [Fact]
    public async Task The_opening_balance_of_a_bank_follows_the_closed_period()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.Banks;
        var closed = new DateTime(2026, 1, 31);
        var bank = new Banks { BankName = "TEST بنك", OpeningBalance = 0, OpeningDate = closed.AddDays(-10) };
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, bank, true, TestDb.Admin)).Status);
        await using (var db = t.CreateDbContext())
        {
            db.Settings.First().ClosedThrough = closed;
            await db.SaveChangesAsync();
        }
        var e = (await t.Screens.LoadAsync(spec, bank.BankID))!;
        e.AccountNo = "123";                                       // no opening balance: nothing in the closed period
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, e, false, TestDb.Admin)).Status);

        e.OpeningBalance = 500;                                    // a balance dated in the closed period
        var refused = await t.Screens.SaveAsync(spec, e, false, TestDb.Admin);
        Assert.Equal(SaveStatus.Refused, refused.Status);
        Assert.Equal(StockService.ClosedPeriodProblem(e.OpeningDate, closed), refused.Message);

        e.OpeningDate = closed.AddDays(1);                         // the old date is closed too
        Assert.Equal(SaveStatus.Refused, (await t.Screens.SaveAsync(spec, e, false, TestDb.Admin)).Status);

        var fresh = new Banks { BankName = "TEST بنك 2", OpeningBalance = 100, OpeningDate = closed.AddDays(1) };
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, fresh, true, TestDb.Admin)).Status);
        var del = await t.Screens.DeleteAsync(spec, bank.BankID, TestDb.Admin);   // deleting: its old date is closed
        Assert.Equal(SaveStatus.Refused, del.Status);
        Assert.StartsWith("التاريخ ", del.Message);
    }

    [Fact]
    public async Task A_stock_party_chooses_an_expense_account_or_work_in_progress()
    {
        using var t = new TestDb();
        var field = ScreenSpecs.StockParties.Field("AccountCode")!;
        Assert.Equal("Accounts:StockParty", field.Lookup!.Table);
        var items = await t.Screens.LookupAsync(field.Lookup, false);
        Assert.NotEmpty(items);
        Assert.Contains(items, i => (int)i.Key == 1420);
        Assert.Contains(items, i => (int)i.Key == 5640);
        Assert.DoesNotContain(items, i => (int)i.Key == 1300);    // customers: not an expense account
        Assert.StartsWith("1420  ", items.First(i => (int)i.Key == 1420).Text);
        Assert.Equal(["DEPARTMENT", "PRODUCTION", "WASTE", "OTHER"], ScreenSpecs.StockParties.Field("PartyType")!.Options!.Select(o => o.Value));
    }

    [Fact]
    public async Task A_screen_without_a_permission_opens_for_every_user()
    {
        using var t = new TestDb();
        await using (var db = t.CreateDbContext())
        {
            db.Employees.Add(new Employees { EmployeeName = "TEST كاشير", Username = "testcashier", RoleID = 3, IsActive = true });
            await db.SaveChangesAsync();
        }
        await using var check = t.CreateDbContext();
        int cashier = check.Employees.Single(e => e.Username == "testcashier").EmployeeID;
        Assert.Equal("", AppData.ScreenPermissions["frmAccounting"]);
        Assert.Equal("", await t.Permissions.OpenProblemAsync(cashier, "frmAccounting"));     // modSecurity.CanOpenScreen
        Assert.NotEqual("", await t.Permissions.OpenProblemAsync(cashier, "frmBanks"));
    }

    [Fact]
    public void The_extra_buttons_of_Access_are_links_and_the_hub_is_the_one_of_Access()
    {
        Assert.Equal([new ScreenLink("أسعار العملات", "frmCurrencyRates")], ScreenSpecs.Currencies.Links);
        Assert.Contains(new ScreenLink("الحركات البنكية", "frmBankTx"), ScreenSpecs.Banks.Links);
        Assert.Equal(29, AppData.AccountingHub.Count);   // + the instalments (docs/115), the loyalty points (docs/118), HR (docs/124), the attachments (docs/126), the messages (docs/127)
        Assert.Equal("frmJournal", AppData.AccountingHub[0].FormName);
        Assert.Contains(AppData.AccountingHub, h => h.FormName == "frmCostCenters");
    }
}
