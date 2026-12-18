namespace RetailStore.Domain.Dashboard;

/// <summary>A card of the dashboard (docs/89 4.5, docs/94): its key, Arabic caption, the Access form whose permission shows it
/// (null = everyone: the figures follow DASHBOARD_FINANCIAL themselves) and its width on a wide screen (1 = a third, 2 = two
/// thirds, 3 = the whole row).</summary>
public sealed record DashboardWidget(string Key, string Caption, string? FormName, int Span);

/// <summary>The cards a user may put on his dashboard and their order (decision 3 of docs/89 9: chosen and ordered from a list,
/// no drag-and-drop library), kept in UserPreferences "dash.widgets" as "a|b|c".</summary>
public static class DashboardWidgets
{
    public const string PrefKey = "dash.widgets";

    public const string Figures = "figures", Indicators = "indicators", SalesChart = "chart.sales", PaymentChart = "chart.payment",
        TopProducts = "chart.top", AgingChart = "chart.aging", LowStock = "list.low", LastInvoices = "list.invoices",
        PendingOrders = "list.orders", TransfersIn = "list.transfers", EInvoices = "list.einvoices", Shortcuts = "shortcuts";

    public static readonly IReadOnlyList<DashboardWidget> All =
    [
        new(Figures, "أرقام اليوم والشهر", null, 3),
        new(Indicators, "المؤشرات المالية", null, 3),
        new(SalesChart, "المبيعات في آخر 30 يومًا", "frmSalesInvoice", 2),
        new(PaymentChart, "مبيعات الشهر حسب طريقة الدفع", "frmSalesInvoice", 1),
        new(TopProducts, "أعلى الأصناف مبيعًا هذا الشهر", "frmSalesInvoice", 2),
        new(AgingChart, "المستحق على العملاء حسب أعمار الديون", "frmAging", 1),
        new(LowStock, "أصناف تحت حد الطلب", "frmInventory", 1),
        new(LastInvoices, "آخر الفواتير", "frmSalesInvoice", 2),
        new(PendingOrders, "الطلبيات المعلقة", "frmSalesOrder", 1),
        new(TransfersIn, "تحويلات بانتظار الاستلام", "frmStockTransfer", 1),
        new(EInvoices, "فواتير إلكترونية مرفوضة", "frmEInvoices", 1),
        new(Shortcuts, "الشاشات", null, 3),
    ];

    /// <summary>What a user who never chose sees.</summary>
    public static readonly IReadOnlyList<string> Default =
        [Figures, SalesChart, PaymentChart, TopProducts, AgingChart, LastInvoices, LowStock, PendingOrders, TransfersIn, EInvoices, Indicators];

    public static DashboardWidget? Find(string key) => All.FirstOrDefault(w => w.Key == key);

    /// <summary>The cards stored for a user, in his order: known keys, no repeat; nothing stored = the default.</summary>
    public static IReadOnlyList<string> Read(string? value) =>
        value is null ? Default : Split(value);

    private static List<string> Split(string value) =>
        value.Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Where(k => Find(k) is not null).Distinct().ToList();

    /// <summary>The value to store, null when it names an unknown card or one twice; "-" = no card at all (an empty choice
    /// is kept, unlike removing the preference which brings the default back).</summary>
    public static string? Validate(string value)
    {
        if (value == "-")
        {
            return value;
        }
        var raw = value.Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        var keys = Split(value);
        return keys.Count == raw.Length && keys.Count > 0 ? string.Join('|', keys) : null;
    }

    /// <summary>Moves a card one place up (-1) or down (+1) in the list.</summary>
    public static List<string> Move(IReadOnlyList<string> keys, string key, int step)
    {
        var list = keys.ToList();
        int i = list.IndexOf(key);
        int j = i + step;
        if (i >= 0 && j >= 0 && j < list.Count)
        {
            (list[i], list[j]) = (list[j], list[i]);
        }
        return list;
    }

    /// <summary>The ages of the customer debts (modAging, ComputeAging): the buckets of the chart.</summary>
    public static readonly IReadOnlyList<(int From, int To, string Caption)> AgeBuckets =
    [
        (0, 30, "حتى 30 يومًا"), (31, 60, "31 - 60 يومًا"), (61, 90, "61 - 90 يومًا"), (91, int.MaxValue, "أكثر من 90 يومًا"),
    ];
}
