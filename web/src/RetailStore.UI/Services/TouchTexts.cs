using RetailStore.Domain.Sales;

namespace RetailStore.UI.Services;

/// <summary>The order line of the touch screens and of the printed invoice (modTouchPOS.OrderTypeText) in the language of the
/// page: each Arabic part is its own translation key, the table and the name stay as typed.</summary>
public static class TouchTexts
{
    public static string OrderText(UiLanguage l, string? orderType, string? tableNo, string? orderName = null)
    {
        string s = l.T(TouchOrder.OrderTypeText(orderType, null));
        if (orderType == TouchOrder.DineIn && !string.IsNullOrWhiteSpace(tableNo))
        {
            s += " - " + l.T("طاولة") + " " + tableNo.Trim();
        }
        if (!string.IsNullOrWhiteSpace(orderName))
        {
            s += (s.Length > 0 ? "  -  " : "") + l.T("الاسم:") + " " + orderName.Trim();
        }
        return s;
    }
}
