using System.Globalization;
using System.Text.RegularExpressions;

namespace RetailStore.Domain.Notifications;

/// <summary>A kind of notification (docs/89 4.6 and 4.7 item 1, docs/94): its key, its Arabic caption, the Access form whose
/// permission (modSecurity.CanOpenScreen) the user needs to receive it, and whether it is checked by the scheduled task.</summary>
public sealed record NotificationKind(string Key, string Caption, string FormName, string Icon);

/// <summary>One notification to give a user: its kind, the source that makes it unique (kind + record), the title (an Arabic
/// template and its values, see <see cref="NotificationRules.Title"/>) and the web page that opens what is behind it.</summary>
public sealed record NotificationCandidate(string Kind, string SourceKey, string Title, string? Link);

/// <summary>The rules of the notification centre (docs/94): the kinds and who receives each, the channels a user chooses
/// (in the program, in the program and by e-mail, or off), the many-items summary, and the titles kept as an Arabic template
/// with its values so the user reads them in his language.</summary>
public static class NotificationRules
{
    public const string LowStock = "LOW_STOCK";
    public const string EInvoiceRejected = "EINVOICE_REJECTED";
    public const string OfficeSync = "OFFICE_SYNC";
    public const string StockTransferIn = "STOCK_TRANSFER_IN";
    public const string CashTransferIn = "CASH_TRANSFER_IN";
    public const string SalesOrderApproval = "SALES_ORDER_APPROVAL";
    public const string PurchaseOrderApproval = "PURCHASE_ORDER_APPROVAL";
    public const string ChequeDue = "CHEQUE_DUE";
    public const string CreditLimit = "CREDIT_LIMIT";
    public const string OpenPeriod = "OPEN_PERIOD";

    /// <summary>The kinds in the order of the preferences page.</summary>
    public static readonly IReadOnlyList<NotificationKind> Kinds =
    [
        new(LowStock, "أصناف تحت حد الطلب", "frmInventory", "inventory"),
        new(EInvoiceRejected, "فواتير إلكترونية مرفوضة", "frmEInvoices", "receipt"),
        new(OfficeSync, "توقف مهام المكتب", "frmOfficeSync", "sync"),
        new(StockTransferIn, "تحويلات مخزنية بانتظار استلامك", "frmStockTransfer", "transfer"),
        new(CashTransferIn, "تحويلات نقدية بانتظار استلامك", "frmTreasury", "cash"),
        new(SalesOrderApproval, "طلبيات العملاء بانتظار الاعتماد", "frmSalesOrder", "order"),
        new(PurchaseOrderApproval, "أوامر الشراء بانتظار الاعتماد", "frmPurchaseOrder", "order"),
        new(ChequeDue, "شيكات مستحقة", "frmCheques", "cheque"),
        new(CreditLimit, "عملاء تجاوزوا حد الائتمان", "frmCustomers", "customer"),
        new(OpenPeriod, "فترة مالية قديمة لم تُقفل", "frmPeriodClosing", "period"),
    ];

    public static NotificationKind? Kind(string? key) => Kinds.FirstOrDefault(k => k.Key == key);

    // the channel of each kind, UserPreferences "notify.<KIND>"; the address in "notify.email"
    public const string KeyPrefix = "notify.";
    public const string KeyEmail = "notify.email";
    public const string ChannelApp = "APP", ChannelBoth = "BOTH", ChannelOff = "OFF";

    public static string KeyOf(string kind) => KeyPrefix + kind;

    /// <summary>The channel of a kind for a user: in the program unless he chose otherwise.</summary>
    public static string Channel(IReadOnlyDictionary<string, string> prefs, string kind) =>
        prefs.TryGetValue(KeyOf(kind), out var v) && v is ChannelBoth or ChannelOff ? v : ChannelApp;

    /// <summary>The value to store for a notification preference, null when the key or the value is not one of them, ""
    /// = remove (back to the default).</summary>
    public static string? Validate(string key, string v)
    {
        if (key == KeyEmail)
        {
            return IsEmail(v) && v.Length <= 255 ? v : null;
        }
        if (key.StartsWith(KeyPrefix, StringComparison.Ordinal) && Kind(key[KeyPrefix.Length..]) is not null)
        {
            return v switch { ChannelApp => "", ChannelBoth or ChannelOff => v, _ => null };
        }
        return null;
    }

    private static readonly Regex EmailPattern = new(@"^[^@\s""'<>]+@[^@\s""'<>]+\.[^@\s""'<>]{2,}$", RegexOptions.CultureInvariant);

    public static bool IsEmail(string? value) => value is { Length: > 0 } v && EmailPattern.IsMatch(v);

    /// <summary>More items of one kind than this become one summary notification (500 products under their minimum are one
    /// notification, not 500).</summary>
    public const int MaxItems = 5;

    /// <summary>Read notifications are kept this many days.</summary>
    public const int KeepDays = 60;

    /// <summary>A notification of the past whose cause ended keeps its row (the user still sees it) under this key, so the
    /// same cause can notify again later: the source key + "#" + its number.</summary>
    public static string Retired(string sourceKey, int id) => (sourceKey + "#" + id.ToString(CultureInfo.InvariantCulture)) is var k && k.Length <= 100
        ? k : k[^100..];

    public static bool IsRetired(string sourceKey) => sourceKey.Contains('#');

    /// <summary>The candidates of one kind, or its one summary when they are more than MaxItems.</summary>
    public static IReadOnlyList<NotificationCandidate> Limit(string kind, IReadOnlyList<NotificationCandidate> items, string summaryTemplate,
                                                            string? summaryLink) =>
        items.Count <= MaxItems
            ? items
            : [new NotificationCandidate(kind, kind + ":*", Title(summaryTemplate, items.Count), summaryLink)];

    /// <summary>A period left open too long (docs/94): the last month end at least OpenPeriodDays ago, when the books are not
    /// closed through it (Settings.ClosedThrough) and the program has documents on or before it; null when there is none.</summary>
    public static DateTime? OldOpenPeriod(DateTime today, DateTime? closedThrough, DateTime? firstDocument)
    {
        var limit = today.Date.AddDays(-OpenPeriodDays);
        var monthStart = new DateTime(limit.Year, limit.Month, 1);
        var end = monthStart.AddMonths(1).AddDays(-1) == limit ? limit : monthStart.AddDays(-1);
        if (firstDocument is not { } first || first.Date > end || (closedThrough is { } c && c.Date >= end))
        {
            return null;
        }
        return end;
    }

    public const int OpenPeriodDays = 45;

    /// <summary>A title kept as the Arabic template and its values, separated by a tab: "{0} أصناف ...\t12".</summary>
    public static string Title(string template, params object[] values)
    {
        string t = template + string.Concat(values.Select(v => "\t" + Clean(Convert.ToString(v, CultureInfo.InvariantCulture))));
        return t.Length <= 255 ? t : t[..255];
    }

    private static string Clean(string? v) => (v ?? "").Replace('\t', ' ').Replace('\n', ' ').Replace('\r', ' ');

    /// <summary>The title in the user's language: the template translated (translate = UiLanguage.T, Translator.Tr), then its
    /// values put in.</summary>
    public static string Show(string? title, Func<string, string> translate)
    {
        var parts = (title ?? "").Split('\t');
        string template = translate(parts[0]);
        if (parts.Length == 1)
        {
            return template;
        }
        try
        {
            return string.Format(CultureInfo.InvariantCulture, template, parts[1..].Cast<object>().ToArray());
        }
        catch (FormatException)
        {
            return template + " " + string.Join(" ", parts[1..]);
        }
    }
}
