using MudBlazor;
using RetailStore.Data.Services;

namespace RetailStore.UI.Services;

/// <summary>The colour of a status chip (docs/90 3.3): accepted green, waiting amber, refused red, not sent neutral.</summary>
public static class StatusColors
{
    public static Color EInvoice(string status) => status switch
    {
        "REPORTED" or "CLEARED" or "VALID" => Color.Success,
        "WARNING" or "PENDING" or "SUBMITTED" => Color.Warning,
        "REJECTED" or "INVALID" => Color.Error,
        "CANCELLED" => Color.Dark,
        _ => Color.Default,
    };

    /// <summary>The colour of the kind or status chip of a document of phase 8E (docs/95).</summary>
    public static Color Doc(string kind, string column, string code) => (kind, column, code) switch
    {
        (DocumentKinds.SalesReturns, "status", _) => EInvoice(code),
        (_, "status", "DRAFT") => Color.Default,
        (_, "status", "OPEN") => Color.Warning,
        (_, "status", "POSTED") => Color.Success,
        (_, "status", "INVOICED") => Color.Info,
        (_, "status", "CANCELLED") => Color.Dark,
        (_, "status", "SENT" or "IN_TRANSIT" or "UNPAID" or "PARTIAL" or "UNBALANCED" or "SHORT") => Color.Warning,
        (_, "status", "RECEIVED" or "PAID" or "BALANCED") => Color.Success,
        (_, "status", "REVERSAL" or "OVER") => Color.Info,
        (_, "kind", "CREDIT") => Color.Warning,
        (_, "kind", "IN" or "DEPOSIT" or "OTHER_IN" or "SETTLEMENT") => Color.Success,
        (_, "kind", "OUT" or "WITHDRAW" or "OTHER_OUT") => Color.Error,
        (_, "kind", "TRANSFER") => Color.Info,
        (DocumentKinds.StockDocs or DocumentKinds.StockNotes, "kind", "ISSUE" or "DELIVERY") => Color.Error,
        (DocumentKinds.StockDocs or DocumentKinds.StockNotes, "kind", "RECEIPT") => Color.Success,
        _ => Color.Default,
    };
}
