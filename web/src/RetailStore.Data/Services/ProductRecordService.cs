using Microsoft.EntityFrameworkCore;
using RetailStore.Domain.Common;

namespace RetailStore.Data.Services;

public sealed record ProductHeader(int ProductID, string ProductCode, string ProductName, string? Barcode, string CategoryName, string UnitName,
                                   decimal SellingPrice, decimal CurrentQuantity, decimal MinimumQuantity, bool IsActive, bool TrackStock);

/// <summary>A unit of the product (ProductUnits) with its prices (0 = the piece price x the factor, docs/72).</summary>
public sealed record ProductUnitRow(string UnitName, decimal UnitFactor, string? Barcode, decimal SellingPrice, decimal? PurchasePrice, bool IsActive);

/// <summary>A price of the product in a price list (PriceListItems, docs/73).</summary>
public sealed record ProductListPrice(string ListName, string UnitName, decimal UnitPrice, DateTime? ValidFrom, DateTime? ValidTo);

/// <summary>The stock of the product in one warehouse: quantity, reserved by open orders, available, on order (purchase orders).</summary>
public sealed record ProductWarehouseStock(int WarehouseID, string WarehouseName, decimal Quantity, decimal Reserved, decimal Available,
                                           decimal OnOrder);

/// <summary>The sales and purchases of the product in one month (pieces and amounts before VAT).</summary>
public sealed record ProductMonth(int Year, int Month, decimal SoldQty, decimal SalesNet, decimal BoughtQty, decimal PurchasesNet);

/// <summary>The tabs of the record page of a product (docs/89 4.3, docs/93): the units and prices and price lists, the stock in
/// every warehouse (available, reserved, on order), the sales and purchases of the last months; the item card comes from
/// StockService.ItemCardAsync and the history from ActivityService. The warehouses are those the user may see (docs/92).</summary>
public sealed class ProductRecordService(IDbContextFactory<RetailDbContext> factory)
{
    public async Task<ProductHeader?> HeaderAsync(int productId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == productId);
        if (p is null)
        {
            return null;
        }
        var c = await db.Categories.AsNoTracking().FirstOrDefaultAsync(x => x.CategoryID == p.CategoryID);
        var u = await db.Units.AsNoTracking().FirstOrDefaultAsync(x => x.UnitID == p.UnitID);
        return new ProductHeader(p.ProductID, p.ProductCode, SalesService.Name(p.ProductName, p.ProductNameEn, english), p.Barcode,
                                 c is null ? "" : SalesService.Name(c.CategoryName, c.CategoryNameEn, english),
                                 u is null ? "" : SalesService.Name(u.UnitName, u.UnitNameEn, english),
                                 p.SellingPrice, p.CurrentQuantity, p.MinimumQuantity, p.IsActive, p.TrackStock);
    }

    public async Task<(List<ProductUnitRow> Units, List<ProductListPrice> Prices)> PricesAsync(int productId, bool english, bool showCost)
    {
        await using var db = await factory.CreateDbContextAsync();
        var units = await db.Units.AsNoTracking().ToDictionaryAsync(u => u.UnitID);
        string UnitName(int? id) => id is { } k && units.TryGetValue(k, out var u) ? SalesService.Name(u.UnitName, u.UnitNameEn, english) : "";
        var p = await db.Products.AsNoTracking().FirstAsync(x => x.ProductID == productId);
        var rows = await db.ProductUnits.AsNoTracking().Where(x => x.ProductID == productId).OrderBy(x => x.ProductUnitID).ToListAsync();
        var list = new List<ProductUnitRow> { new(UnitName(p.UnitID), 1m, p.Barcode, p.SellingPrice, showCost ? p.PurchasePrice : null, p.IsActive) };
        list.AddRange(rows.Select(x => new ProductUnitRow(UnitName(x.UnitID), x.UnitFactor, x.Barcode,
                                                          x.SellingPrice > 0 ? x.SellingPrice : MoneyMath.RoundMoney(p.SellingPrice * x.UnitFactor),
                                                          showCost ? (x.PurchasePrice > 0 ? x.PurchasePrice : MoneyMath.RoundMoney(p.PurchasePrice * x.UnitFactor)) : null,
                                                          x.IsActive)));
        var lists = await db.PriceLists.AsNoTracking().ToDictionaryAsync(l => l.PriceListID);
        var items = await db.PriceListItems.AsNoTracking().Where(x => x.ProductID == productId).ToListAsync();
        var prices = items.OrderBy(i => lists.TryGetValue(i.PriceListID, out var l) ? l.ListName : "").ThenBy(i => i.ValidFrom)
            .Select(i => new ProductListPrice(lists.TryGetValue(i.PriceListID, out var l) ? SalesService.Name(l.ListName, l.ListNameEn, english) : "",
                                              UnitName(i.UnitID ?? p.UnitID), i.UnitPrice, i.ValidFrom, i.ValidTo)).ToList();
        return (list, prices);
    }

    /// <summary>The stock in each warehouse (only the user's warehouse without ALL_WAREHOUSES): the moves there, what open orders
    /// reserve (SalesService.ReservedQtyAsync), what approved purchase orders still bring (qryOnOrderStock, per warehouse).</summary>
    public async Task<List<ProductWarehouseStock>> StockAsync(int productId, bool english, int? onlyWarehouse)
    {
        await using var db = await factory.CreateDbContextAsync();
        var houses = await db.Warehouses.AsNoTracking().Where(w => onlyWarehouse == null || w.WarehouseID == onlyWarehouse)
            .OrderBy(w => w.WarehouseID).ToListAsync();
        var p = await db.Products.AsNoTracking().FirstAsync(x => x.ProductID == productId);
        bool onlyMain = !await db.InventoryTransactions.AnyAsync(t => t.WarehouseID != RepService.MainWarehouseId);
        var moved = (await db.InventoryTransactions.AsNoTracking().Where(t => t.ProductID == productId)
            .Select(t => new { t.WarehouseID, t.Quantity }).ToListAsync())
            .GroupBy(t => t.WarehouseID).ToDictionary(g => g.Key, g => g.Sum(t => t.Quantity));
        // qryPurchaseOrderLineNotes / qryPurchaseOrderLineStatus / qryOnOrderStock, by warehouse
        var lines = await (from l in db.PurchaseOrderLines.AsNoTracking()
                           join o in db.PurchaseOrders on l.PurchaseOrderID equals o.PurchaseOrderID
                           where l.ProductID == productId && (o.Status == "APPROVED" || o.Status == "PARTIAL")
                           select new { l.PurchaseOrderLineID, o.WarehouseID, l.Quantity }).ToListAsync();
        var lineIds = lines.Select(l => l.PurchaseOrderLineID).ToList();
        var received = (await (from nl in db.StockNoteLines.AsNoTracking()
                               join n in db.StockNotes on nl.StockNoteID equals n.StockNoteID
                               where n.Status != "DRAFT" && nl.PurchaseOrderLineID != null && lineIds.Contains(nl.PurchaseOrderLineID!.Value)
                               select new { Line = nl.PurchaseOrderLineID!.Value, nl.Quantity }).ToListAsync())
            .GroupBy(x => x.Line).ToDictionary(g => g.Key, g => g.Sum(x => x.Quantity));
        var onOrder = lines.Select(l => new { l.WarehouseID, Left = Math.Max(l.Quantity - received.GetValueOrDefault(l.PurchaseOrderLineID), 0) })
            .GroupBy(x => x.WarehouseID).ToDictionary(g => g.Key, g => g.Sum(x => x.Left));
        var list = new List<ProductWarehouseStock>();
        foreach (var w in houses)
        {
            decimal qty = w.WarehouseID == RepService.MainWarehouseId && onlyMain ? p.CurrentQuantity : moved.GetValueOrDefault(w.WarehouseID);
            decimal reserved = await SalesService.ReservedQtyAsync(db, productId, w.WarehouseID);
            decimal open = onOrder.GetValueOrDefault(w.WarehouseID);
            if (qty == 0 && reserved == 0 && open == 0 && w.WarehouseID != RepService.MainWarehouseId)
            {
                continue;
            }
            list.Add(new ProductWarehouseStock(w.WarehouseID, SalesService.Name(w.WarehouseName, w.WarehouseNameEn, english), qty, reserved,
                                               qty - reserved, open));
        }
        return list;
    }

    /// <summary>The sales (less returns) and the purchases of the product by month over the last months, in pieces
    /// (qrySalesLineItems: Quantity x UnitFactor) and amounts before VAT; only the user's warehouse without ALL_WAREHOUSES.</summary>
    public async Task<List<ProductMonth>> MonthsAsync(int productId, int months, int? onlyWarehouse, DateTime? today = null)
    {
        var d = (today ?? DateTime.Today).Date;
        var start = new DateTime(d.Year, d.Month, 1).AddMonths(-(Math.Clamp(months, 1, 36) - 1));
        await using var db = await factory.CreateDbContextAsync();
        var sales = await (from x in db.SalesInvoiceDetails.AsNoTracking()
                           join h in db.SalesInvoices on x.SalesInvoiceID equals h.SalesInvoiceID
                           where x.ProductID == productId && h.InvoiceDate >= start && (onlyWarehouse == null || h.WarehouseID == onlyWarehouse)
                           select new { h.InvoiceDate, x.Quantity, x.UnitFactor, x.NetAmount }).ToListAsync();
        var returns = await (from x in db.SalesReturnDetails.AsNoTracking()
                             join h in db.SalesReturns on x.SalesReturnID equals h.SalesReturnID
                             where x.ProductID == productId && h.ReturnDate >= start && (onlyWarehouse == null || h.WarehouseID == onlyWarehouse)
                             select new { h.ReturnDate, x.Quantity, x.UnitFactor, x.NetAmount }).ToListAsync();
        var buys = await (from x in db.PurchaseInvoiceDetails.AsNoTracking()
                          join h in db.PurchaseInvoices on x.PurchaseInvoiceID equals h.PurchaseInvoiceID
                          where x.ProductID == productId && h.InvoiceDate >= start && (onlyWarehouse == null || h.WarehouseID == onlyWarehouse)
                          select new { h.InvoiceDate, x.Quantity, x.UnitFactor, x.NetAmount }).ToListAsync();
        var list = new List<ProductMonth>();
        for (var m = start; m <= d; m = m.AddMonths(1))
        {
            bool In(DateTime t) => t.Year == m.Year && t.Month == m.Month;
            list.Add(new ProductMonth(m.Year, m.Month,
                sales.Where(s => In(s.InvoiceDate)).Sum(s => s.Quantity * s.UnitFactor) - returns.Where(r => In(r.ReturnDate)).Sum(r => r.Quantity * r.UnitFactor),
                sales.Where(s => In(s.InvoiceDate)).Sum(s => s.NetAmount) - returns.Where(r => In(r.ReturnDate)).Sum(r => r.NetAmount),
                buys.Where(b => In(b.InvoiceDate)).Sum(b => b.Quantity * b.UnitFactor),
                buys.Where(b => In(b.InvoiceDate)).Sum(b => b.NetAmount)));
        }
        return list;
    }
}
