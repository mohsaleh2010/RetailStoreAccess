using MudBlazor;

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
}
