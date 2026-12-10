using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Sales;

namespace RetailStore.Data.Services;

/// <summary>A category tile of a touch screen: its name and colour (Categories.TileColor).</summary>
public sealed record TouchCategory(int CategoryID, string Name, string TileColor);

/// <summary>A product tile: the product priced as a new line (SaleProduct) and, in the cafe, the prices of its sizes (S = the
/// selling price, M / L = SizePriceM / SizePriceL; null = no such size).</summary>
public sealed record TouchProduct(SaleProduct Product, decimal SellingPrice, decimal? SizePriceM, decimal? SizePriceL)
{
    public bool HasSizes => TouchOrder.HasSizes(SizePriceM, SizePriceL);

    public decimal? SizePrice(string size) => TouchOrder.SizePrice(size, SellingPrice, SizePriceM, SizePriceL);

    /// <summary>The tile as the shared drink dialog of the kit sees it (CafeItemDialog, also on the Windows POS).</summary>
    public TouchItem Item => new(Product.ProductID, Product.ProductName, SellingPrice, SizePriceM, SizePriceL);
}

/// <summary>The mobile and the address a registered customer brings to a delivery order (DeliveryCustomerChanged).</summary>
public sealed record DeliveryContact(string? Phone, string? Address);

/// <summary>What the restaurant and cafe touch screens read (modTouchPOS, plan 8 batch 8L, docs/110): the category tiles
/// (LoadCategories), the product tiles (LoadProducts), the add-ons of a drink (ItemLoad), the contact of a delivery customer and
/// the prices of the cart for another customer (CustomerChanged -> RepriceCart). The sale is SalesService.PostSaleAsync with a
/// TouchOrderInfo (SavePOS: TouchOrderProblem, then PostSaleFromCart with the order fields).</summary>
public sealed class TouchService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string RestaurantForm = "frmTouchPOS";
    public const string CafeForm = "frmCafePOS";

    public Task<string> OpenProblemAsync(int employeeId, bool cafe) => permissions.OpenProblemAsync(employeeId, cafe ? CafeForm : RestaurantForm);

    /// <summary>LoadCategories: the active categories that are not add-ons and have an active product, by SortOrder then name.</summary>
    public async Task<List<TouchCategory>> CategoriesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.Categories.AsNoTracking()
            .Where(c => c.IsActive && !c.IsAddOn && db.Products.Any(p => p.CategoryID == c.CategoryID && p.IsActive))
            .ToListAsync();
        return rows.OrderBy(c => c.SortOrder).ThenBy(c => SalesService.Name(c.CategoryName, c.CategoryNameEn, english), StringComparer.Ordinal)
                   .Select(c => new TouchCategory(c.CategoryID, SalesService.Name(c.CategoryName, c.CategoryNameEn, english), c.TileColor))
                   .ToList();
    }

    /// <summary>LoadProducts: the active products of the category by name, priced for the customer as AddLine prices a new line.</summary>
    public async Task<List<TouchProduct>> ProductsAsync(int employeeId, int categoryId, int customerId, bool english, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.Products.AsNoTracking().Where(p => p.IsActive && p.CategoryID == categoryId)
            .OrderBy(p => p.ProductName).Take(take).ToListAsync();
        return await PricedAsync(db, employeeId, rows, customerId, english);
    }

    /// <summary>ItemLoad: the add-ons (active products of an active add-on category) by the order of their category then name, at
    /// their selling price, ADDON_TILES at most.</summary>
    public async Task<List<TouchProduct>> AddOnsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await (from p in db.Products.AsNoTracking()
                          join c in db.Categories.AsNoTracking() on p.CategoryID equals c.CategoryID
                          where c.IsAddOn && c.IsActive && p.IsActive
                          orderby c.SortOrder, p.ProductName
                          select p).Take(TouchOrder.AddOnTiles).ToListAsync();
        var units = await db.Units.AsNoTracking().ToDictionaryAsync(u => u.UnitID);
        return rows.Select(p => new TouchProduct(Sale(p, units, english, p.SellingPrice, 0), p.SellingPrice, null, null)).ToList();
    }

    /// <summary>The products of the cart priced again for another customer (CustomerChanged -> RepriceCart).</summary>
    public async Task<Dictionary<int, decimal>> PricesAsync(int employeeId, IEnumerable<int> productIds, int customerId)
    {
        var ids = productIds.Distinct().ToList();
        await using var db = await factory.CreateDbContextAsync();
        int repId = await RepService.RepIdOfAsync(db, employeeId);
        var rows = await db.Products.AsNoTracking().Where(p => ids.Contains(p.ProductID)).ToListAsync();
        var prices = new Dictionary<int, decimal>();
        foreach (var p in rows)
        {
            prices[p.ProductID] = await SalesService.UnitSalePriceAsync(db, p, null, customerId, repId);
        }
        return prices;
    }

    /// <summary>DeliveryCustomerChanged: the mobile (else the phone) and the address (else district and city) of a registered
    /// customer; nothing for the cash customer.</summary>
    public async Task<DeliveryContact?> DeliveryContactAsync(int customerId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var settings = await SettingsReader.ReadAsync(db);
        if (customerId == settings.DefaultCustomerID)
        {
            return null;
        }
        var c = await db.Customers.AsNoTracking().FirstOrDefaultAsync(x => x.CustomerID == customerId);
        if (c is null)
        {
            return null;
        }
        return new DeliveryContact(c.Mobile ?? c.Phone, c.Address ?? ((c.District ?? "") + " " + (c.City ?? "")).Trim());
    }

    private static async Task<List<TouchProduct>> PricedAsync(RetailDbContext db, int employeeId, List<Products> rows, int customerId, bool english)
    {
        int repId = await RepService.RepIdOfAsync(db, employeeId);
        int warehouse = await RepService.UserWarehouseAsync(db, employeeId);
        var units = await db.Units.AsNoTracking().ToDictionaryAsync(u => u.UnitID);
        var list = new List<TouchProduct>();
        foreach (var p in rows)
        {
            decimal price = await SalesService.UnitSalePriceAsync(db, p, null, customerId, repId);
            decimal available = await SalesService.AvailableQtyAsync(db, p.ProductID, warehouse);
            list.Add(new TouchProduct(Sale(p, units, english, price, available), p.SellingPrice, p.SizePriceM, p.SizePriceL));
        }
        return list;
    }

    private static SaleProduct Sale(Products p, Dictionary<int, Units> units, bool english, decimal price, decimal available) =>
        new(p.ProductID, p.ProductCode, p.Barcode, SalesService.Name(p.ProductName, p.ProductNameEn, english), null,
            units.TryGetValue(p.UnitID, out var un) ? SalesService.Name(un.UnitName, un.UnitNameEn, english) : "", price, available,
            p.TrackStock, p.VATCategory);
}
