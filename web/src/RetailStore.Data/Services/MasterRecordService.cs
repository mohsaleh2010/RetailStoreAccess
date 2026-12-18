using Microsoft.EntityFrameworkCore;

namespace RetailStore.Data.Services;

/// <summary>The head of the page of a price list (docs/96): name, discount for the products it does not price, active, how many
/// prices and customers it has.</summary>
public sealed record PriceListHeader(int PriceListID, string ListName, decimal DiscountPercent, bool IsActive, int Prices, int Customers);

/// <summary>A customer given the list (Customers.PriceListID = his price group, docs/73).</summary>
public sealed record PriceListCustomer(int CustomerID, string CustomerName, string? Mobile, bool IsActive);

/// <summary>The record pages of the master data of plan 8F (docs/96) beyond their generated data screens: the price list.</summary>
public sealed class MasterRecordService(IDbContextFactory<RetailDbContext> factory)
{
    public async Task<PriceListHeader?> PriceListAsync(int id, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var l = await db.PriceLists.AsNoTracking().FirstOrDefaultAsync(x => x.PriceListID == id);
        if (l is null)
        {
            return null;
        }
        string name = english && (l.ListNameEn ?? "").Trim().Length > 0 ? l.ListNameEn! : l.ListName;
        return new PriceListHeader(l.PriceListID, name, l.DiscountPercent, l.IsActive,
                                   await db.PriceListItems.CountAsync(x => x.PriceListID == id),
                                   await db.Customers.CountAsync(x => x.PriceListID == id));
    }

    public async Task<List<PriceListCustomer>> PriceListCustomersAsync(int id, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.Customers.AsNoTracking().Where(x => x.PriceListID == id).OrderBy(x => x.CustomerName)
            .Select(x => new { x.CustomerID, x.CustomerName, x.CustomerNameEn, x.Mobile, x.IsActive }).ToListAsync();
        return rows.Select(x => new PriceListCustomer(x.CustomerID,
            english && (x.CustomerNameEn ?? "").Trim().Length > 0 ? x.CustomerNameEn! : x.CustomerName, x.Mobile, x.IsActive)).ToList();
    }
}
