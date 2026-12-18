namespace RetailStore.Domain.Security;

/// <summary>The account-security permissions of docs/92 (docs/89 4.7 item 10): VIEW_COST hides costs, purchase prices and
/// the value of the stock; VIEW_PROFIT hides profit and margin; without ALL_WAREHOUSES a user sees the documents of his own
/// warehouse only (like CASH_ALL_BOXES for the cash boxes). They apply to the web pages, the reports and the API.</summary>
public static class SensitiveData
{
    public const string ViewCost = "VIEW_COST";
    public const string ViewProfit = "VIEW_PROFIT";
    public const string AllWarehouses = "ALL_WAREHOUSES";

    /// <summary>The fields of the data screens that only VIEW_COST shows (and that a user without it never changes).</summary>
    public static readonly IReadOnlyDictionary<string, string[]> CostFields = new Dictionary<string, string[]>
    {
        ["Products"] = ["PurchasePrice", "AverageCost"],
    };

    public static bool IsCostField(string table, string field) =>
        CostFields.TryGetValue(table, out var f) && f.Contains(field);

    /// <summary>What a user may see: Cost = VIEW_COST, Profit = VIEW_PROFIT, Warehouse = the only warehouse whose
    /// documents he sees (null = every warehouse: ALL_WAREHOUSES).</summary>
    public sealed record Scope(bool Cost, bool Profit, int? Warehouse)
    {
        public static readonly Scope Everything = new(true, true, null);

        /// <summary>A warehouse asked for (0 = all) as the user may see it: his own warehouse when he is limited.</summary>
        public int Clamp(int warehouseId) => Warehouse ?? warehouseId;

        public bool Sees(int? warehouseId) => Warehouse is null || warehouseId == Warehouse;

        /// <summary>A report figure marked "C" (cost) or "P" (profit) by tools/gen_web_reports.py that the user may not see.</summary>
        public bool Hides(string mark) => (!Cost && mark == "C") || (!Profit && mark == "P");
    }
}
