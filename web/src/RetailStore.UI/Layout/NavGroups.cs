using MudBlazor;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.UI.Layout;

/// <summary>One entry of the side menu: a data screen (ScreenSpecs) or a work page (WorkPages), with the Access form whose
/// permission opens it.</summary>
public sealed record NavItem(string Route, string FormName, string Caption, string Icon, string Subtitle = "");

/// <summary>A module of the side menu and its entries, in menu order.</summary>
public sealed record NavGroup(string Key, string Caption, string Icon, IReadOnlyList<NavItem> Items)
{
    /// <summary>The page of the section: every screen of the group as a tile (SectionPage, /section/{key}).</summary>
    public string Href => "section/" + Key;
}

/// <summary>The side menu grouped by module (sales, purchases, stock, treasury, accounting, reports). The screens and
/// their permissions stay those of ScreenSpecs and WorkPages: this class only places each route in a group and gives it
/// a Material icon. A route not placed here goes to the last group, so a new page is never hidden.</summary>
public static class NavGroups
{
    private static readonly (string Key, string Caption, string Icon, (string Route, string Icon)[] Items)[] Layout =
    [
        ("sales", "المبيعات", Icons.Material.Outlined.PointOfSale,
        [
            ("pos", Icons.Material.Outlined.ShoppingCart),
            ("touch", Icons.Material.Outlined.TouchApp),
            ("cafe", Icons.Material.Outlined.LocalCafe),
            ("sales", Icons.Material.Outlined.ReceiptLong),
            ("quotations", Icons.Material.Outlined.RequestQuote),
            ("loyalty", Icons.Material.Outlined.Loyalty),
            ("sales-orders", Icons.Material.Outlined.Assignment),
            ("payments", Icons.Material.Outlined.Payments),
            ("sales-returns", Icons.Material.Outlined.AssignmentReturn),
            ("einvoices", Icons.Material.Outlined.CloudUpload),
            ("customers", Icons.Material.Outlined.People),
            ("sales-reps", Icons.Material.Outlined.Badge),
            ("rep-targets", Icons.Material.Outlined.TrackChanges),
            ("rep-day", Icons.Material.Outlined.LocalShipping),
            ("rep-visits", Icons.Material.Outlined.Route),
            ("commissions", Icons.Material.Outlined.Percent),
            ("route-stops", Icons.Material.Outlined.Signpost),
            ("rep-prices", Icons.Material.Outlined.Sell),
        ]),
        ("purchases", "المشتريات", Icons.Material.Outlined.LocalShipping,
        [
            ("purchase", Icons.Material.Outlined.AddShoppingCart),
            ("purchases", Icons.Material.Outlined.Receipt),
            ("purchase-orders", Icons.Material.Outlined.PlaylistAddCheck),
            ("supplier-payments", Icons.Material.Outlined.RequestQuote),
            ("purchase-returns", Icons.Material.Outlined.KeyboardReturn),
            ("landed-costs", Icons.Material.Outlined.DirectionsBoat),
            ("suppliers", Icons.Material.Outlined.Storefront),
        ]),
        ("stock", "المخازن", Icons.Material.Outlined.Warehouse,
        [
            ("products", Icons.Material.Outlined.Inventory2),
            ("categories", Icons.Material.Outlined.Category),
            ("units", Icons.Material.Outlined.Straighten),
            ("serials", Icons.Material.Outlined.QrCode2),
            ("batches", Icons.Material.Outlined.EventBusy),
            ("product-variants", Icons.Material.Outlined.Palette),
            ("product-units", Icons.Material.Outlined.ViewInAr),
            ("price-lists", Icons.Material.Outlined.PriceChange),
            ("price-list-items", Icons.Material.Outlined.Sell),
            ("promotions", Icons.Material.Outlined.LocalOffer),
            ("coupons", Icons.Material.Outlined.ConfirmationNumber),
            ("warehouses", Icons.Material.Outlined.Store),
            ("stock", Icons.Material.Outlined.Inventory),
            ("transfers", Icons.Material.Outlined.SyncAlt),
            ("stock-documents", Icons.Material.Outlined.MoveUp),
            ("assembly", Icons.Material.Outlined.Handyman),
            ("stock-notes", Icons.Material.Outlined.LocalShipping),
            ("barcode-labels", Icons.Material.Outlined.QrCode),
            ("stock-count", Icons.Material.Outlined.Checklist),
            ("stock-parties", Icons.Material.Outlined.Groups),
        ]),
        ("treasury", "الخزينة والبنوك", Icons.Material.Outlined.AccountBalanceWallet,
        [
            ("treasury", Icons.Material.Outlined.Savings),
            ("cash-boxes", Icons.Material.Outlined.Inbox),
            ("cash-box-users", Icons.Material.Outlined.ManageAccounts),
            ("cash-vouchers", Icons.Material.Outlined.Toll),
            ("cash-transfers", Icons.Material.Outlined.LocalShipping),
            ("cheques", Icons.Material.Outlined.Receipt),
            ("cash-closing", Icons.Material.Outlined.LockClock),
            ("bank-transactions", Icons.Material.Outlined.AccountBalance),
            ("bank-reconciliation", Icons.Material.Outlined.FactCheck),
            ("banks", Icons.Material.Outlined.CreditCard),
            ("expenses", Icons.Material.Outlined.ReceiptLong),
            ("recurring-expenses", Icons.Material.Outlined.EventRepeat),
            ("expense-types", Icons.Material.Outlined.Category),
            ("currencies", Icons.Material.Outlined.CurrencyExchange),
            ("currency-rates", Icons.Material.Outlined.ShowChart),
        ]),
        ("accounting", "الحسابات", Icons.Material.Outlined.Calculate,
        [
            ("accounting", Icons.Material.Outlined.Dashboard),
            ("accounts", Icons.Material.Outlined.AccountTree),
            ("journal", Icons.Material.Outlined.MenuBook),
            ("manual-entries", Icons.Material.Outlined.EditNote),
            ("ledger", Icons.Material.Outlined.ListAlt),
            ("trial-balance", Icons.Material.Outlined.Balance),
            ("financials", Icons.Material.Outlined.QueryStats),
            ("aging", Icons.Material.Outlined.HourglassBottom),
            ("allocation", Icons.Material.Outlined.Link),
            ("installments", Icons.Material.Outlined.CalendarMonth),
            ("fiscal-periods", Icons.Material.Outlined.DateRange),
            ("period-closing", Icons.Material.Outlined.Lock),
            ("vat-return", Icons.Material.Outlined.Percent),
            ("opening-balances", Icons.Material.Outlined.Flag),
            ("budget", Icons.Material.Outlined.QueryStats),
            ("fixed-assets", Icons.Material.Outlined.Business),
            ("depreciation", Icons.Material.Outlined.TrendingDown),
            ("asset-changes", Icons.Material.Outlined.PublishedWithChanges),
            ("payroll", Icons.Material.Outlined.Payments),
            ("employee-pay", Icons.Material.Outlined.Badge),
            ("hr", Icons.Material.Outlined.Groups),
            ("attendance", Icons.Material.Outlined.HowToReg),
            ("my-attendance", Icons.Material.Outlined.Fingerprint),
            ("approvals", Icons.Material.Outlined.Approval),
            ("attachments", Icons.Material.Outlined.AttachFile),
            ("messages", Icons.Material.Outlined.Sms),
            ("salary-tax-brackets", Icons.Material.Outlined.Percent),
            ("cost-centers", Icons.Material.Outlined.Hub),
        ]),
        ("reports", "التقارير", Icons.Material.Outlined.Assessment,
        [
            ("reports", Icons.Material.Outlined.Summarize),
            ("search", Icons.Material.Outlined.ManageSearch),
        ]),
        ("settings", "الإعدادات", Icons.Material.Outlined.Settings,
        [
            ("settings", Icons.Material.Outlined.Tune),
            ("users", Icons.Material.Outlined.People),
            ("roles", Icons.Material.Outlined.AdminPanelSettings),
            ("user-screens", Icons.Material.Outlined.Rule),
            ("audit-log", Icons.Material.Outlined.History),
            ("office-sync", Icons.Material.Outlined.Sync),
            ("english-names", Icons.Material.Outlined.Translate),
            ("zatca-setup", Icons.Material.Outlined.VerifiedUser),
            ("eta-setup", Icons.Material.Outlined.Key),
            ("backup", Icons.Material.Outlined.Backup),
            ("database", Icons.Material.Outlined.Storage),
            ("activation", Icons.Material.Outlined.AppRegistration),
            ("label-settings", Icons.Material.Outlined.QrCode2),
        ]),
    ];

    /// <summary>Every screen of the web: the data screens, then the work pages.</summary>
    public static IEnumerable<NavItem> AllItems() =>
        ScreenSpecs.All.Where(s => WorkPages.All.All(w => w.Route != s.Route))   // the accounts: a tree page, not a list
            .Select(s => new NavItem(s.Route, s.Name, s.Caption, IconOf(s.Route), s.Subtitle))
            .Concat(WorkPages.All.Select(w => new NavItem(w.Route, w.FormName, w.Caption, IconOf(w.Route), w.Subtitle)));

    /// <summary>The groups with the screens this user may open (PermissionService.OpenableFormsAsync = CanOpenScreenAsync of
    /// every form, read once: docs/111), empty groups left out.</summary>
    public static async Task<List<NavGroup>> ForUserAsync(PermissionService permissions, int employeeId)
    {
        var allowed = new List<NavItem>();
        if (employeeId > 0)
        {
            var items = AllItems().ToList();
            var open = await permissions.OpenableFormsAsync(employeeId, items.Select(i => i.FormName));
            allowed.AddRange(items.Where(i => open.Contains(i.FormName)));
        }
        return Group(allowed);
    }

    /// <summary>Places the screens in their groups, in the order of Layout; a screen of no group goes to the last one.</summary>
    public static List<NavGroup> Group(IReadOnlyList<NavItem> items)
    {
        var byRoute = items.ToDictionary(i => i.Route);
        var placed = new HashSet<string>();
        var groups = new List<NavGroup>();
        for (int g = 0; g < Layout.Length; g++)
        {
            var (key, caption, icon, entries) = Layout[g];
            var list = new List<NavItem>();
            foreach (var (route, _) in entries)
            {
                if (byRoute.TryGetValue(route, out var item))
                {
                    list.Add(item);
                    placed.Add(route);
                }
            }
            if (g == Layout.Length - 1)
            {
                list.AddRange(items.Where(i => !placed.Contains(i.Route)));
            }
            if (list.Count > 0)
            {
                groups.Add(new NavGroup(key, caption, icon, list));
            }
        }
        return groups;
    }

    /// <summary>The route of the web page of an Access form (its first page), null while that form is only in Access.</summary>
    public static string? RouteOf(string formName) => AllItems().FirstOrDefault(i => i.FormName == formName)?.Route;

    /// <summary>The group of the menu a screen is in (Arabic, through L.T), "" for none: the path of its PageHeader.</summary>
    public static string GroupOf(string route)
    {
        foreach (var (_, caption, _, entries) in Layout)
        {
            if (entries.Any(e => e.Route == route))
            {
                return caption;
            }
        }
        return "";
    }

    /// <summary>The section page of a group of the menu (its Arabic caption), null for none.</summary>
    public static string? SectionHref(string groupCaption) =>
        Layout.FirstOrDefault(g => g.Caption == groupCaption).Key is { } key ? "section/" + key : null;

    /// <summary>The key, caption and icon of every group, in menu order (the section pages).</summary>
    public static IEnumerable<(string Key, string Caption, string Icon)> Sections() =>
        Layout.Select(g => (g.Key, g.Caption, g.Icon));

    /// <summary>The icon of a screen in the menu (the same on its PageHeader).</summary>
    public static string IconOf(string route)
    {
        foreach (var (_, _, _, entries) in Layout)
        {
            foreach (var (r, icon) in entries)
            {
                if (r == route)
                {
                    return icon;
                }
            }
        }
        return Icons.Material.Outlined.Article;
    }
}
