using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Sales;
using RetailStore.PosApp.Connection;
using RetailStore.PosApp.Offline;
using RetailStore.PosApp.Printing;

namespace RetailStore.Tests;

/// <summary>The restaurant and cafe touch screens on the Windows POS (docs/112): the tiles, add-ons and delivery contacts of the
/// snapshot, the cart of modTouchPOS (AddLine / ItemConfirm / TouchQtyStep), the order checked first on the PC with the
/// messages of the program, the sale kept offline and sent once with its order and line notes, and the order on the receipt.</summary>
public class PosTouchTests
{
    private const string Password = "Cash@2026x";

    /// <summary>A cafe: drinks (latte with sizes, croissant), add-ons (oat milk), an empty category, Ali (mobile, district
    /// and city), a cashier (role 3, no PRICE_OVERRIDE) and a waiter with his own screens: the POS (the program opens on frmPOS,
/// as the API asks) and the restaurant, not the cafe.</summary>
    private sealed record Cafe(int Cashier, int Waiter, int Drinks, int AddOnCat, int Empty, int Latte, int Croissant, int Oat, int Ali);

    private static async Task<Cafe> MakeCafeAsync(TestDb t)
    {
        await using var db = t.CreateDbContext();
        var drinks = new Categories { CategoryName = "مشروبات", TileColor = "BROWN", SortOrder = 1 };
        var addOns = new Categories { CategoryName = "إضافات", IsAddOn = true };
        var empty = new Categories { CategoryName = "فارغة" };
        var cashier = new Employees { EmployeeName = "كاشير", Username = "c1", RoleID = 3 };
        var waiter = new Employees { EmployeeName = "نادل", Username = "w1", RoleID = 3, CustomScreens = true };
        db.AddRange(drinks, addOns, empty, cashier, waiter);
        await db.SaveChangesAsync();
        var latte = new Products { ProductCode = "LAT", ProductName = "لاتيه", CategoryID = drinks.CategoryID, SellingPrice = 12,
                                   SizePriceM = 15, SizePriceL = 18, TrackStock = false };
        var croissant = new Products { ProductCode = "CRO", ProductName = "كرواسون", CategoryID = drinks.CategoryID, SellingPrice = 8,
                                       TrackStock = false };
        var oat = new Products { ProductCode = "OAT", ProductName = "حليب شوفان", CategoryID = addOns.CategoryID, SellingPrice = 3,
                                 TrackStock = false };
        var ali = new Customers { CustomerName = "علي", Mobile = "0501234567", District = "العليا", City = "الرياض" };
        db.AddRange(latte, croissant, oat, ali);
        db.UserScreens.AddRange(new UserScreens { EmployeeID = waiter.EmployeeID, ScreenName = "frmPOS", CanOpen = true, CanAdd = true },
                                new UserScreens { EmployeeID = waiter.EmployeeID, ScreenName = "frmTouchPOS", CanOpen = true, CanAdd = true });
        await db.SaveChangesAsync();
        var security = new SecurityService(t);
        await security.SetUserPasswordAsync(cashier.EmployeeID, Password, false, TestDb.Admin);
        await security.SetUserPasswordAsync(waiter.EmployeeID, Password, false, TestDb.Admin);
        return new Cafe(cashier.EmployeeID, waiter.EmployeeID, drinks.CategoryID, addOns.CategoryID, empty.CategoryID, latte.ProductID,
                        croissant.ProductID, oat.ProductID, ali.CustomerID);
    }

    private static readonly PosConnection Local = PosConnection.Empty with { DeviceCode = "POS1" };

    private static readonly PosConnection Remote = PosConnection.Empty with { Mode = PosConnection.Remote, ServerUrl = "http://localhost",
                                                                              DeviceCode = "POS1" };

    private static async Task<PosPc> ReadyAsync(IPosBackend data, PosConnection connection, string user = "c1")
    {
        var pc = new PosPc(data);
        await pc.Session.LoadAsync();
        Assert.Equal("", await pc.Session.SaveConnectionAsync(connection, "x"));
        Assert.Equal("", await pc.Session.LoginAsync(user, Password));
        return pc;
    }

    [Fact]
    public async Task The_snapshot_gives_the_tiles_the_add_ons_and_the_delivery_contact()
    {
        using var t = new TestDb();
        var c = await MakeCafeAsync(t);
        using var pc = await ReadyAsync(new DirectBackend(t), Local);
        var cart = pc.Session.NewCart()!;
        var touch = new TouchService(t, t.Permissions);
        // the same tiles as the web (TouchService)
        Assert.Equal((await touch.CategoriesAsync(false)).Select(x => (x.CategoryID, x.Name, x.TileColor)),
                     cart.TouchCategories().Select(x => (x.CategoryID, x.Name, x.TileColor)));
        Assert.DoesNotContain(cart.TouchCategories(), x => x.CategoryID == c.AddOnCat || x.CategoryID == c.Empty);
        Assert.Equal(["كرواسون", "لاتيه"], cart.TouchProducts(c.Drinks).Select(p => p.ProductName));
        Assert.Equal((await touch.AddOnsAsync(false)).Select(a => a.Item), cart.AddOns());
        var latte = cart.TouchProducts(c.Drinks).Single(p => p.ProductID == c.Latte);
        Assert.Equal(new TouchItem(c.Latte, "لاتيه", 12, 15, 18), PosCart.Tile(latte));
        var contact = await touch.DeliveryContactAsync(c.Ali);
        Assert.Equal((contact!.Phone, contact.Address), cart.DeliveryContact(c.Ali));
        Assert.Null(cart.DeliveryContact(pc.Session.Snapshot!.Settings.DefaultCustomerID));
        // the screens of the user: the cashier opens both, the waiter only the restaurant
        Assert.Equal(("", ""), (pc.Session.Snapshot.User.TouchProblem, pc.Session.Snapshot.User.CafeProblem));
        using var waiter = await ReadyAsync(new DirectBackend(t), Local, "w1");
        var w = waiter.Session.Snapshot!.User;
        Assert.Equal("", w.TouchProblem);
        Assert.Equal(await t.Permissions.OpenProblemAsync(c.Waiter, "frmCafePOS"), w.CafeProblem);
        Assert.NotEqual("", w.CafeProblem);
        Assert.Equal("", w.SellProblem);
    }

    [Fact]
    public async Task The_cart_adds_drinks_add_ons_and_steps_as_modTouchPOS()
    {
        using var t = new TestDb();
        var c = await MakeCafeAsync(t);
        using var pc = await ReadyAsync(new DirectBackend(t), Local);
        var cart = pc.Session.NewCart()!;
        var oat = cart.AddOns().Single();
        var choice = new CafeChoice("L", 18, [oat], [1], 2);
        Assert.Equal("كبير، بدون سكر", choice.Note);
        Assert.Equal("", cart.AddCafe(c.Latte, choice));
        Assert.Equal("", cart.AddCafe(c.Latte, choice));                 // the same drink, size and notes: one line
        Assert.Equal("", cart.AddTile(c.Croissant));
        Assert.Equal("", cart.AddTile(c.Croissant));
        Assert.Equal([("لاتيه (كبير، بدون سكر)", "كبير، بدون سكر", 4m, 18m), ("   + حليب شوفان", "إضافة", 4m, 3m), ("كرواسون", null, 2m, 8m)],
                     cart.Items.Select(i => (i.Name, i.LineNote, i.Quantity, i.UnitPrice)));
        cart.Step(cart.Items[2], -1);
        cart.Step(cart.Items[2], -1);                                     // zero: the line goes
        Assert.Equal(2, cart.Items.Count);
        Assert.Equal(84m, cart.Totals().Total);
        cart.Clear();
        Assert.Empty(cart.Items);
        Assert.Null(cart.Order);
    }

    [Fact]
    public async Task A_touch_sale_is_checked_on_the_pc_with_the_messages_of_the_program()
    {
        using var t = new TestDb();
        var c = await MakeCafeAsync(t);
        using var pc = await ReadyAsync(new DirectBackend(t), Local);
        using var waiterPc = await ReadyAsync(new DirectBackend(t), Local, "w1");
        var sales = new SalesService(t, t.Permissions);

        async Task Same(PosPc on, int employeeId, Action<PosCart> fill, string expected)
        {
            var cart = on.Session.NewCart()!;
            fill(cart);
            var (_, message, sale) = on.Session.SaveSale(cart);
            Assert.Null(sale);
            Assert.Equal(expected, message);
            var server = await sales.PostSaleAsync(new ActingUser(employeeId, "TEST"),
                new SaleRequest(cart.CustomerID, cart.PaymentType, cart.PaymentMethodID, cart.InvoiceDiscount, cart.Tendered, null,
                                cart.Items.Select(i => new CartLine(i.Product.ProductID, i.Quantity, i.UnitPrice, 0, null, i.LineNote)).ToList(),
                                cart.Order));
            Assert.Equal(expected, server.Message);
        }

        await Same(pc, c.Cashier, x => { x.AddTile(c.Croissant); x.Order = new TouchOrderInfo("DELIVERY", null, " ", "شارع"); },
                   "طلب التوصيل يحتاج جوال العميل.");
        await Same(pc, c.Cashier, x => { x.AddTile(c.Croissant); x.Order = new TouchOrderInfo("DELIVERY", null, "0501", ""); },
                   "طلب التوصيل يحتاج العنوان.");
        await Same(pc, c.Cashier, x => { x.AddTile(c.Croissant); x.Order = new TouchOrderInfo("PICKUP"); }, TouchOrder.BadOrderType);
        // a price other than the sizes needs PRICE_OVERRIDE (the cashier has not)
        await Same(pc, c.Cashier, x => { x.AddTouch(c.Latte, 1, 16); x.Order = new TouchOrderInfo("TAKEAWAY", Cafe: true); },
                   "لا تملك صلاحية تعديل سعر البيع.");
        // the screen of the order, before its checks: the waiter may not open the cafe
        string denied = await t.Permissions.OpenProblemAsync(c.Waiter, "frmCafePOS");
        await Same(waiterPc, c.Waiter, x => { x.AddTile(c.Croissant); x.Order = new TouchOrderInfo("DELIVERY", Cafe: true); }, denied);
        // ... and he sells on the restaurant screen
        var cart = waiterPc.Session.NewCart()!;
        cart.AddTile(c.Croissant);
        cart.Order = new TouchOrderInfo("DINE_IN", "5");
        Assert.Equal(SaveStatus.Saved, waiterPc.Session.SaveSale(cart).Status);
    }

    [Fact]
    public async Task A_touch_sale_made_offline_reaches_the_server_once_with_its_order_and_prints_it()
    {
        using var host = new ApiHost();
        var c = await MakeCafeAsync(host.Db);
        using var pc = await ReadyAsync(new ApiBackend(host.CreateClient(), ""), Remote);
        var s = pc.Session;
        pc.Data.Down = true;

        // the cafe: a large latte with oat milk, the name on the cup, cash 50
        var cafe = s.NewCart()!;
        cafe.AddCafe(c.Latte, new CafeChoice("L", 18, [cafe.AddOns().Single()], [1], 2));
        cafe.Tendered = 50;
        cafe.Order = new TouchOrderInfo(TouchOrder.CafeDefault, OrderName: "سارة", Cafe: true);
        var (status, message, sale) = s.SaveSale(cafe);
        Assert.Equal((SaveStatus.Saved, ""), (status, message));
        Assert.Equal((42m, 8m), (sale!.Receipt.Total, sale.Receipt.Change));
        var slip = ReceiptSlip.Build(sale.Receipt, false, x => x);
        Assert.Contains(slip, l => l.Text == "طلب سفري  -  الاسم: سارة");
        Assert.Contains(slip, l => l.Text.StartsWith("لاتيه (كبير، بدون سكر)", StringComparison.Ordinal));

        // the restaurant: a delivery to Ali by card, his mobile and address from the snapshot
        var delivery = s.NewCart()!;
        delivery.ChangeCustomer(c.Ali);
        delivery.AddTile(c.Croissant);
        var (phone, address) = delivery.DeliveryContact(c.Ali)!.Value;
        delivery.PaymentMethodID = TouchOrder.CardMethodId;
        delivery.Order = new TouchOrderInfo(TouchOrder.Delivery, null, phone, address);
        var (_, _, second) = s.SaveSale(delivery);
        var lines = ReceiptSlip.Build(second!.Receipt, false, x => x);
        Assert.Contains(lines, l => l.Text == "طلب توصيل");
        Assert.Contains(lines, l => l.Text == "الجوال: 0501234567");
        Assert.Contains(lines, l => l.Text == "العنوان: العليا الرياض");
        Assert.Equal(2, s.Waiting);

        pc.Data.Down = false;
        var report = await s.SyncAsync(refresh: true);
        Assert.Equal((true, 2, 0), (report.Reached, report.Sent, report.Rejected));
        Assert.Equal((0, 0, 0), ((await s.SyncAsync()).Sent, (await s.SyncAsync()).Rejected, s.Waiting));
        await using var db = host.Db.CreateDbContext();
        var invoices = await db.SalesInvoices.OrderBy(i => i.SalesInvoiceID).ToListAsync();
        Assert.Equal(2, invoices.Count);
        Assert.Equal(("POS1-000001", "TAKEAWAY", "سارة", (string?)null), (invoices[0].InvoiceNumber, invoices[0].OrderType, invoices[0].OrderName,
                                                                         invoices[0].TableNo));
        Assert.Equal(("DELIVERY", "0501234567", "العليا الرياض", TouchOrder.CardMethodId),
                     (invoices[1].OrderType, invoices[1].DeliveryPhone, invoices[1].DeliveryAddress, invoices[1].PaymentMethodID));
        var notes = await db.SalesInvoiceDetails.Where(l => l.SalesInvoiceID == invoices[0].SalesInvoiceID)
            .OrderBy(l => l.SalesDetailID).Select(l => l.LineNote).ToListAsync();
        Assert.Equal(["كبير، بدون سكر", "إضافة"], notes);
    }
}
