using RetailStore.Data.Services;
using RetailStore.Domain.Common;

namespace RetailStore.UI.Services;

/// <summary>A line of LineEditor (docs/93): the product, its unit (and factor), quantity, price and discount in that unit, the stock
/// it had when it was chosen. Total = quantity x price - discount, rounded as money.</summary>
public sealed class EditorLine
{
    public int ProductID { get; set; }
    public string ProductCode { get; set; } = "";
    public string ProductName { get; set; } = "";
    public int UnitID { get; set; }
    public decimal Factor { get; set; } = 1;
    public IReadOnlyList<UnitChoice> Units { get; set; } = [];
    public decimal Quantity { get; set; } = 1;
    public decimal UnitPrice { get; set; }
    public decimal Discount { get; set; }
    public decimal Available { get; set; }
    public bool TrackStock { get; set; }

    public decimal Total => MoneyMath.RoundMoney(Quantity * UnitPrice - Discount);
}
