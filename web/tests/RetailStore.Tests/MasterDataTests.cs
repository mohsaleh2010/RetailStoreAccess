using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Lists;

namespace RetailStore.Tests;

/// <summary>Plan 8F-1 (docs/96): the master data screens on the web: the checks of modProductUnits / modPriceLists in the save of
/// the data screen, the text key of the currencies, the child tables of a parent record and the order of the Access lists.</summary>
public class MasterDataTests
{
    private static async Task<int> ProductAsync(TestDb t, string name, string? code = null)
    {
        var r = await t.Screens.SaveAsync(ScreenSpecs.Products,
            new Products { ProductName = name, ProductCode = code, SellingPrice = 10, PurchasePrice = 6 }, true, TestDb.Admin);
        Assert.Equal(SaveStatus.Saved, r.Status);
        return r.Key;
    }

    [Fact]
    public async Task A_product_unit_follows_ValidateProductUnit()
    {
        using var t = new TestDb();
        int pid = await ProductAsync(t, "TEST عصير", "J100");
        var spec = ScreenSpecs.ProductUnits;
        var baseUnit = await t.Screens.SaveAsync(spec, new ProductUnits { ProductID = pid, UnitID = 1, UnitFactor = 12 }, true, TestDb.Admin);
        Assert.Equal("هذه هي الوحدة الصغرى للصنف نفسه (من شاشة المنتجات): اختر وحدة أكبر مثل الكرتونة.", baseUnit.Message);
        var one = await t.Screens.SaveAsync(spec, new ProductUnits { ProductID = pid, UnitID = 3, UnitFactor = 1 }, true, TestDb.Admin);
        Assert.Equal("عدد الوحدات الصغرى في الوحدة يجب أن يكون أكبر من صفر وغير 1.", one.Message);
        var code = await t.Screens.SaveAsync(spec, new ProductUnits { ProductID = pid, UnitID = 3, UnitFactor = 12, Barcode = "J100" },
                                             true, TestDb.Admin);
        Assert.Equal("الباركود J100 مستخدم باركودًا أو كودًا لصنف.", code.Message);
        var ok = await t.Screens.SaveAsync(spec, new ProductUnits { ProductID = pid, UnitID = 3, UnitFactor = 12, Barcode = "  " },
                                           true, TestDb.Admin);
        Assert.Equal(SaveStatus.Saved, ok.Status);
        Assert.Null((await t.Screens.LoadAsync(spec, ok.Key))!.Barcode);         // an empty barcode is kept as Null
    }

    [Fact]
    public async Task A_price_list_item_follows_ValidatePriceListItem()
    {
        using var t = new TestDb();
        int pid = await ProductAsync(t, "TEST شاي");
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(ScreenSpecs.ProductUnits,
            new ProductUnits { ProductID = pid, UnitID = 3, UnitFactor = 24 }, true, TestDb.Admin)).Status);
        var list = await t.Screens.SaveAsync(ScreenSpecs.PriceLists, new PriceLists { ListName = "TEST جملة" }, true, TestDb.Admin);
        Assert.Equal(SaveStatus.Saved, list.Status);
        var spec = ScreenSpecs.PriceListItems;
        PriceListItems Item(int? unit, decimal price, DateTime? from = null, DateTime? to = null) =>
            new() { PriceListID = list.Key, ProductID = pid, UnitID = unit, UnitPrice = price, ValidFrom = from, ValidTo = to };
        Assert.Equal("UnitPrice", (await t.Screens.SaveAsync(spec, Item(null, 0), true, TestDb.Admin)).Field);   // the field rule > 0 first
        Assert.Equal("هذه الوحدة ليست من وحدات الصنف. عرّفها من «وحدات الصنف» في شاشة المنتجات.",
                     (await t.Screens.SaveAsync(spec, Item(2, 5), true, TestDb.Admin)).Message);
        Assert.Equal("تاريخ «ساري حتى» قبل «ساري من».",
                     (await t.Screens.SaveAsync(spec, Item(null, 5, new DateTime(2026, 5, 2), new DateTime(2026, 5, 1)), true, TestDb.Admin)).Message);
        var piece = await t.Screens.SaveAsync(spec, Item(1, 9), true, TestDb.Admin);
        Assert.Equal(SaveStatus.Saved, piece.Status);
        Assert.Null((await t.Screens.LoadAsync(spec, piece.Key))!.UnitID);        // the smallest unit is kept as Null (LineUnitID)
        Assert.Equal("للصنف بهذه الوحدة سعر في القائمة يبدأ في التاريخ نفسه. عدّله بدل إضافة سعر آخر.",
                     (await t.Screens.SaveAsync(spec, Item(null, 8), true, TestDb.Admin)).Message);
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, Item(3, 200), true, TestDb.Admin)).Status);
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, Item(null, 8, new DateTime(2026, 6, 1)), true, TestDb.Admin)).Status);
    }

    [Fact]
    public void A_text_key_gets_one_int_per_text()
    {
        Assert.Equal(TextKeys.Of("SAR"), TextKeys.Of("SAR"));
        string[] codes = ["SAR", "USD", "EUR", "EGP", "AED", "A", " A", "AA", "ZZZ", "~~~~", "", "ريال", "جنيه"];
        Assert.Equal(codes.Length, codes.Select(TextKeys.Of).Distinct().Count());
        Assert.All(codes, c => Assert.True(TextKeys.Of(c) >= 0));
    }

    [Fact]
    public async Task A_currency_is_found_by_its_text_key_and_audited_with_it()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.Currencies;
        var r = await t.Screens.SaveAsync(spec, new Currencies { CurrencyCode = "TST", CurrencyName = "TEST عملة" }, true, TestDb.Admin);
        Assert.Equal(SaveStatus.Saved, r.Status);
        Assert.Equal(TextKeys.Of("TST"), r.Key);
        var e = (await t.Screens.LoadAsync(spec, r.Key))!;
        Assert.Equal("TEST عملة", e.CurrencyName);
        Assert.Contains("CurrencyCode", (await t.Screens.StateAsync(spec, e, false)).LockedFields);
        e.CurrencyName = "TEST عملة 2";
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, e, false, TestDb.Admin)).Status);
        var twin = await t.Screens.SaveAsync(spec, new Currencies { CurrencyCode = "TST", CurrencyName = "TEST أخرى" }, true, TestDb.Admin);
        Assert.Equal(SaveStatus.Refused, twin.Status);
        Assert.Equal("CurrencyCode", twin.Field);
        var sameName = await t.Screens.SaveAsync(spec, new Currencies { CurrencyCode = "TSU", CurrencyName = "TEST عملة 2" }, true, TestDb.Admin);
        Assert.Equal("CurrencyName", sameName.Field);
        await using var db = t.CreateDbContext();
        Assert.Equal(["TST", "TST"], await db.AuditLog.Where(l => l.ObjectName == "Currencies").OrderBy(l => l.LogID).Select(l => l.RecordID).ToListAsync());
    }

    [Fact]
    public async Task A_child_table_lists_the_rows_of_its_parent()
    {
        using var t = new TestDb();
        int a = await ProductAsync(t, "TEST أ"), b = await ProductAsync(t, "TEST ب");
        foreach (var (pid, unit) in new[] { (a, 2), (a, 3), (b, 3) })
        {
            Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(ScreenSpecs.ProductUnits,
                new ProductUnits { ProductID = pid, UnitID = unit, UnitFactor = 6 }, true, TestDb.Admin)).Status);
        }
        var lists = new DataScreenListService(t, t.Screens, t.Permissions);
        var q = new ListQuery { Filters = { ["ProductID"] = a.ToString() } };
        var page = await lists.PageAsync(ScreenSpecs.ProductUnits, q, 1, false);
        Assert.Equal(2, page.Total);
        Assert.All(page.Rows, r => Assert.Equal(a, r.Values["ProductID"]));
    }

    [Fact]
    public async Task A_lookup_left_at_zero_is_a_required_field_left_empty()
    {
        using var t = new TestDb();
        var r = await t.Screens.SaveAsync(ScreenSpecs.CashBoxUsers, new CashBoxUsers { CashBoxID = 1 }, true, TestDb.Admin);
        Assert.Equal(SaveStatus.Refused, r.Status);                 // Access: the field is Null -> CheckRequired, never a key error
        Assert.Equal("EmployeeID", r.Field);
        Assert.Equal("الحقل «" + ScreenSpecs.CashBoxUsers.Field("EmployeeID")!.Label + "» مطلوب.", r.Message);
        Assert.Null(DataScreenService.LookupValue(0));
        Assert.Equal(3, DataScreenService.LookupValue(3));
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(ScreenSpecs.CashBoxUsers,
            new CashBoxUsers { CashBoxID = 1, EmployeeID = 1 }, true, TestDb.Admin)).Status);
    }

    [Fact]
    public async Task The_lists_keep_the_order_of_Access()
    {
        using var t = new TestDb();
        await using var db = t.CreateDbContext();
        var boxes = await ScreenSpecs.CashBoxes.OrderBy(db.CashBoxes).Select(b => b.BoxType).ToListAsync();
        Assert.Equal(boxes.OrderByDescending(x => x).ToList(), boxes);          // t.BoxType DESC, t.BoxName
        var currencies = await ScreenSpecs.Currencies.OrderBy(db.Currencies).Select(c => c.SortOrder).ToListAsync();
        Assert.Equal(currencies.Order().ToList(), currencies);
    }
}
