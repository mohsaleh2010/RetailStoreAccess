using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Sales;
using RetailStore.UI.Components.Shared;

namespace RetailStore.Tests;

/// <summary>modTouchPOS (plan 8, batch 8L, docs/110): the rules of the restaurant and cafe screens and their sale - the cases of
/// TestTouchPOS (order text, pages, number pad, the cafe line note) and the order saved on the invoice.</summary>
public class TouchTests
{
    [Fact]
    public void The_rules_are_those_of_modTouchPOS()
    {
        Assert.Equal("طلب داخلي - طاولة 5", TouchOrder.OrderTypeText("DINE_IN", "5"));
        Assert.Equal("طلب داخلي", TouchOrder.OrderTypeText("DINE_IN", ""));
        Assert.Equal("طلب توصيل", TouchOrder.OrderTypeText("DELIVERY", null));
        Assert.Equal("طلب سفري  -  الاسم: سارة", TouchOrder.OrderTypeText("TAKEAWAY", null, "سارة"));
        Assert.Equal((1, 1, 2), (TouchOrder.PageCount(0, 16), TouchOrder.PageCount(16, 16), TouchOrder.PageCount(17, 16)));
        Assert.Equal("طلب التوصيل يحتاج جوال العميل.", TouchOrder.Problem("DELIVERY", " ", "شارع"));
        Assert.Equal("طلب التوصيل يحتاج العنوان.", TouchOrder.Problem("DELIVERY", "0500", null));
        Assert.Equal("", TouchOrder.Problem("DINE_IN", null, null));
        Assert.Equal(50m, TouchOrder.PayAmountOf("", 50));
        Assert.Equal(50m, TouchOrder.PayAmountOf(".", 50));
        Assert.Equal(5.5m, TouchOrder.PayAmountOf("5.5", 50));
        Assert.Equal(("الباقي للعميل: 50.00", true), TouchOrder.PayChange(100, 50));
        Assert.Equal(("المبلغ أقل من الإجمالي بـ 10.00", false), TouchOrder.PayChange(40, 50));
        Assert.Equal("كبير، بدون سكر", TouchOrder.CafeLineNote("كبير", [1]));
        Assert.Equal("وسط، بدون سكر، ثلج قليل", TouchOrder.CafeLineNote(TouchOrder.SizeName("M"), [3, 1]));
        Assert.Equal("صغير", TouchOrder.SizeName("S"));
        Assert.Null(TouchOrder.SizePrice("M", 10, null, 14));
        Assert.Equal(12m, TouchOrder.SizePrice("L", 10, 11, 12));
        Assert.Equal(10m, TouchOrder.SizePrice("S", 10, 11, 12));
        Assert.False(TouchOrder.HasSizes(null, null));
        Assert.Equal(40, TouchOrder.Tables.Count);
        // the pay pad of frmTouchPay (PayAppend): two decimals, nine characters
        Assert.Equal("5.5", NumPad.Apply(NumPad.Apply(NumPad.Apply("", "5", 2, 9), ".", 2, 9), "5", 2, 9));
        Assert.Equal("12.34", NumPad.Apply("12.34", "9", 2, 9));
        Assert.Equal("123456789", NumPad.Apply("123456789", "1", 2, 9));
        Assert.Equal("12.345", NumPad.Apply("12.34", "5"));                             // the pad of a quantity keeps 3 decimals
    }

    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public SalesService Sales => new(Db, Db.Permissions);
        public TouchService Touch => new(Db, Db.Permissions);
        public int Drinks, AddOnCat, Empty, Latte, Croissant, Oat, Ali;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var drinks = new Categories { CategoryName = "مشروبات", TileColor = "BROWN", SortOrder = 1 };
            var addOns = new Categories { CategoryName = "إضافات", IsAddOn = true };
            var empty = new Categories { CategoryName = "فارغة" };
            db.AddRange(drinks, addOns, empty);
            db.SaveChanges();
            var latte = new Products { ProductCode = "LAT", ProductName = "لاتيه", CategoryID = drinks.CategoryID, SellingPrice = 12,
                                       SizePriceM = 15, SizePriceL = 18, TrackStock = false };
            var croissant = new Products { ProductCode = "CRO", ProductName = "كرواسون", CategoryID = drinks.CategoryID, SellingPrice = 8,
                                           TrackStock = false };
            var oat = new Products { ProductCode = "OAT", ProductName = "حليب شوفان", CategoryID = addOns.CategoryID, SellingPrice = 3,
                                     TrackStock = false };
            var ali = new Customers { CustomerName = "علي", Mobile = "0501234567", District = "العليا", City = "الرياض" };
            db.AddRange(latte, croissant, oat, ali);
            db.SaveChanges();
            (Drinks, AddOnCat, Empty, Latte, Croissant, Oat, Ali) =
                (drinks.CategoryID, addOns.CategoryID, empty.CategoryID, latte.ProductID, croissant.ProductID, oat.ProductID, ali.CustomerID);
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public async Task The_tiles_are_the_categories_with_products_and_the_add_ons_apart()
    {
        using var s = new Store();
        var cats = await s.Touch.CategoriesAsync(false);
        Assert.Contains(cats, c => c.CategoryID == s.Drinks && c.TileColor == "BROWN");
        Assert.DoesNotContain(cats, c => c.CategoryID == s.AddOnCat || c.CategoryID == s.Empty);
        var items = await s.Touch.ProductsAsync(1, s.Drinks, 1, false);
        Assert.Equal(["كرواسون", "لاتيه"], items.Select(p => p.Product.ProductName));
        var latte = items.Single(p => p.Product.ProductID == s.Latte);
        Assert.True(latte.HasSizes);
        Assert.Equal((12m, (decimal?)15, (decimal?)18), (latte.Product.Price, latte.SizePrice("M"), latte.SizePrice("L")));
        Assert.False(items.Single(p => p.Product.ProductID == s.Croissant).HasSizes);
        Assert.Equal([s.Oat], (await s.Touch.AddOnsAsync(false)).Select(a => a.Product.ProductID));
        Assert.Equal(new DeliveryContact("0501234567", "العليا الرياض"), await s.Touch.DeliveryContactAsync(s.Ali));
        Assert.Null(await s.Touch.DeliveryContactAsync(1));
    }

    [Fact]
    public async Task A_delivery_needs_its_phone_then_its_address_and_the_invoice_keeps_the_order()
    {
        using var s = new Store();
        var lines = new List<CartLine> { new(s.Croissant, 2, 8) };
        var r = await s.Sales.PostSaleAsync(TestDb.Admin,
            new SaleRequest(s.Ali, "CASH", 1, 0, null, null, lines, new TouchOrderInfo("DELIVERY", null, "", "شارع")));
        Assert.Equal("طلب التوصيل يحتاج جوال العميل.", r.Message);
        r = await s.Sales.PostSaleAsync(TestDb.Admin,
            new SaleRequest(s.Ali, "CASH", 1, 0, null, null, lines, new TouchOrderInfo("DELIVERY", null, "0501234567", " ")));
        Assert.Equal("طلب التوصيل يحتاج العنوان.", r.Message);
        r = await s.Sales.PostSaleAsync(TestDb.Admin,
            new SaleRequest(s.Ali, "CASH", 1, 0, null, null, lines, new TouchOrderInfo("PICKUP")));
        Assert.Equal(TouchOrder.BadOrderType, r.Message);
        r = await s.Sales.PostSaleAsync(TestDb.Admin,
            new SaleRequest(s.Ali, "CASH", TouchOrder.CardMethodId, 0, null, null, lines,
                            new TouchOrderInfo("DELIVERY", "7", "0501234567", "العليا الرياض")));
        Assert.Equal(SaveStatus.Saved, r.Status);
        var v = (await s.Sales.InvoiceAsync(r.InvoiceID, false))!;
        Assert.Equal(new TouchOrderInfo("DELIVERY", "7", "0501234567", "العليا الرياض"), v.Order);
        r = await s.Sales.PostSaleAsync(TestDb.Admin,
            new SaleRequest(1, "CASH", 1, 0, 50, null, lines, new TouchOrderInfo("DINE_IN", "12")));
        Assert.Equal((SaveStatus.Saved, 34m), (r.Status, r.Change));
        v = (await s.Sales.InvoiceAsync(r.InvoiceID, false))!;
        Assert.Equal(("DINE_IN", "12", (string?)null), (v.Order!.OrderType, v.Order.TableNo, v.Order.OrderName));
        r = await s.Sales.PostSaleAsync(TestDb.Admin, new SaleRequest(1, "CASH", 1, 0, null, null, lines));
        Assert.Null((await s.Sales.InvoiceAsync(r.InvoiceID, false))!.Order);
    }

    [Fact]
    public async Task A_cafe_size_price_is_no_price_change_and_the_lines_keep_their_notes()
    {
        using var s = new Store();
        int cashier;
        await using (var db = s.Db.CreateDbContext())
        {
            var e = new Employees { EmployeeName = "كاشير", Username = "c1", RoleID = 3 };
            db.Employees.Add(e);
            await db.SaveChangesAsync();
            cashier = e.EmployeeID;
        }
        var user = new ActingUser(cashier, "TEST");
        string note = TouchOrder.CafeLineNote(TouchOrder.SizeName("L"), [1]);
        var cart = new List<CartLine> { new(s.Latte, 2, 18, 0, null, note), new(s.Oat, 2, 3, 0, null, TouchOrder.AddOnNote) };
        var r = await s.Sales.PostSaleAsync(user, new SaleRequest(1, "CASH", 1, 0, null, null, cart,
                                                                  new TouchOrderInfo("TAKEAWAY", OrderName: "سارة", Cafe: true)));
        Assert.Equal(SaveStatus.Saved, r.Status);
        Assert.Equal(42m, r.Total);
        var v = (await s.Sales.InvoiceAsync(r.InvoiceID, false))!;
        Assert.Equal(("TAKEAWAY", "سارة"), (v.Order!.OrderType, v.Order.OrderName));
        Assert.Equal(["كبير، بدون سكر", "إضافة"], v.Lines.Select(l => l.LineNote));
        r = await s.Sales.PostSaleAsync(user, new SaleRequest(1, "CASH", 1, 0, null, null, [new CartLine(s.Latte, 1, 16)],
                                                              new TouchOrderInfo("TAKEAWAY", Cafe: true)));
        Assert.Equal("لا تملك صلاحية تعديل سعر البيع.", r.Message);
    }
}
