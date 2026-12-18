using System.Text;

namespace RetailStore.Domain.Search;

/// <summary>A command of the global search (docs/89 4.7 item 5, docs/94): its Arabic caption, the web page it opens and the
/// Access form whose permission it needs; Adds = it creates a record (the add permission of that form, modSecurity.CanScreenAction).</summary>
public sealed record SearchCommand(string Caption, string Route, string FormName, bool Adds);

/// <summary>One result of the global search: its group, title, a line under it and the page it opens.</summary>
public sealed record SearchHit(string Group, string Title, string Sub, string Route);

/// <summary>The rules of the global search (Ctrl+K): the commands, the groups and their order, how many of each are shown,
/// and the comparison of Arabic texts that ignores the forms of alef, taa marbuta and alef maqsura, the diacritics and the
/// tatweel (a search without hamza finds the name written with it).</summary>
public static class SearchRules
{
    public const int MinLength = 2;
    public const int PerGroup = 5;

    public const string Commands = "أوامر", Screens = "الشاشات", Customers = "العملاء", Suppliers = "الموردون", Products = "الأصناف",
        SalesInvoices = "فواتير المبيعات", PurchaseInvoices = "فواتير المشتريات", Vouchers = "السندات", Recent = "آخر ما فُتح";

    public static readonly IReadOnlyList<string> GroupOrder =
        [Recent, Commands, Screens, Products, Customers, Suppliers, SalesInvoices, PurchaseInvoices, Vouchers];

    public static readonly IReadOnlyList<SearchCommand> AllCommands =
    [
        new("فاتورة بيع جديدة", "pos", "frmPOS", false),
        new("سند قبض من عميل", "payments", "frmCustomerPayment", false),
        new("مرتجع مبيعات", "sales-returns", "frmSalesReturn", false),
        new("فاتورة شراء جديدة", "purchase", "frmPurchaseInvoice", false),
        new("سند صرف لمورد", "supplier-payments", "frmSupplierPayment", false),
        new("مرتجع مشتريات", "purchase-returns", "frmPurchaseReturn", false),
        new("صنف جديد", "products/new", "frmProducts", true),
        new("عميل جديد", "customers?new=1", "frmCustomers", true),
        new("مورد جديد", "suppliers?new=1", "frmSuppliers", true),
        new("تحويل بين المخازن", "transfers", "frmStockTransfer", false),
        new("سند نقدية أو تحويل بين الصناديق", "cash-vouchers", "frmCashVoucher", false),
        new("تصفية يومية الكاشير", "cash-closing", "frmCashClosing", false),
        new("قيد يدوي جديد", "manual-entries", "frmManualEntry", false),
        new("كشف حساب", "ledger", "frmLedger", false),
        new("مركز التقارير", "reports", "frmReportCenter", false),
    ];

    /// <summary>The text as it is compared: lower case, without diacritics and tatweel, one form of alef, haa for taa marbuta,
    /// yaa for alef maqsura, Arabic-Indic digits as Latin ones.</summary>
    public static string Normalize(string? text)
    {
        var sb = new StringBuilder();
        foreach (char ch in (text ?? "").Trim().ToLowerInvariant())
        {
            switch (ch)
            {
                case 'أ' or 'إ' or 'آ' or 'ٱ':
                    sb.Append('ا');
                    break;
                case 'ة':
                    sb.Append('ه');
                    break;
                case 'ى':
                    sb.Append('ي');
                    break;
                case 'ـ':
                    break;
                case >= '\u064B' and <= '\u0652':
                    break;
                case >= '\u0660' and <= '\u0669':
                    sb.Append((char)('0' + (ch - '\u0660')));
                    break;
                default:
                    sb.Append(ch);
                    break;
            }
        }
        return sb.ToString();
    }

    /// <summary>Every word of the search is in the text (in any order).</summary>
    public static bool Matches(string? text, string search)
    {
        string t = Normalize(text);
        return Normalize(search).Split(' ', StringSplitOptions.RemoveEmptyEntries).All(w => t.Contains(w, StringComparison.Ordinal));
    }

    /// <summary>The search with Arabic-Indic digits made Latin (a number or barcode typed on an Arabic keyboard).</summary>
    public static string Digits(string search) => new(search.Trim().Select(c => c is >= '\u0660' and <= '\u0669' ? (char)('0' + (c - '\u0660')) : c).ToArray());

    /// <summary>The LIKE pattern that finds a word in the database before Matches compares it exactly: the characters that have
    /// several forms become "_" (any one character), the special ones are escaped with "\\".</summary>
    public static string LikePattern(string word)
    {
        var sb = new StringBuilder("%");
        foreach (char ch in Digits(word))
        {
            if (ch is '\\' or '%' or '_' or '[')
            {
                sb.Append('\\').Append(ch);
            }
            else if (ch is 'ا' or 'أ' or 'إ' or 'آ' or 'ٱ' or 'ة' or 'ه' or 'ى' or 'ي')
            {
                sb.Append('_');
            }
            else
            {
                sb.Append(ch);
            }
        }
        return sb.Append('%').ToString();
    }

    /// <summary>The longest word of the search: the one the database looks for first.</summary>
    public static string FirstWord(string search) =>
        search.Split(' ', StringSplitOptions.RemoveEmptyEntries).OrderByDescending(w => w.Length).FirstOrDefault() ?? "";
}
