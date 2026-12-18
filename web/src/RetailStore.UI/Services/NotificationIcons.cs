using MudBlazor;
using RetailStore.Domain.Notifications;

namespace RetailStore.UI.Services;

/// <summary>The icon of each kind of notification (docs/94; Material outlined, docs/90 8).</summary>
public static class NotificationIcons
{
    public static string For(string kind) => kind switch
    {
        NotificationRules.LowStock => Icons.Material.Outlined.Inventory2,
        NotificationRules.EInvoiceRejected => Icons.Material.Outlined.ReceiptLong,
        NotificationRules.OfficeSync => Icons.Material.Outlined.SyncProblem,
        NotificationRules.StockTransferIn => Icons.Material.Outlined.LocalShipping,
        NotificationRules.CashTransferIn => Icons.Material.Outlined.Payments,
        NotificationRules.SalesOrderApproval or NotificationRules.PurchaseOrderApproval => Icons.Material.Outlined.Assignment,
        NotificationRules.ChequeDue => Icons.Material.Outlined.EventNote,
        NotificationRules.CreditLimit => Icons.Material.Outlined.CreditCardOff,
        NotificationRules.OpenPeriod => Icons.Material.Outlined.LockClock,
        _ => Icons.Material.Outlined.Notifications,
    };
}
