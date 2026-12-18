using System.Globalization;
using RetailStore.Domain.Lists;

namespace RetailStore.UI.Services;

/// <summary>The numbers of the list and record pages (docs/90: tabular figures): money #,##0.00, quantities up to 3 decimals.</summary>
public static class ErpFormat
{
    public static string Number(decimal v, ColumnKind kind) => kind switch
    {
        ColumnKind.Money => v.ToString("#,##0.00", CultureInfo.InvariantCulture),
        ColumnKind.Quantity => v.ToString("#,##0.###", CultureInfo.InvariantCulture),
        _ => v.ToString("#,##0.##", CultureInfo.InvariantCulture),
    };
}
