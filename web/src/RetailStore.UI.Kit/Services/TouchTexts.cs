using RetailStore.Domain.Sales;

namespace RetailStore.UI.Services;

/// <summary>The order line of the touch screens and of the printed invoice (modTouchPOS.OrderTypeText) in the language of the
/// page: each Arabic part is its own translation key, the table and the name stay as typed.</summary>
public static class TouchTexts
{
    public static string OrderText(UiLanguage l, string? orderType, string? tableNo, string? orderName = null) =>
        OrderText(l.T, orderType, tableNo, orderName);

    /// <summary>The same with any translation (the receipt of the Windows POS prints it with PosSession.T, docs/112).</summary>
    public static string OrderText(Func<string, string> t, string? orderType, string? tableNo, string? orderName = null)
    {
        string s = t(TouchOrder.OrderTypeText(orderType, null));
        if (orderType == TouchOrder.DineIn && !string.IsNullOrWhiteSpace(tableNo))
        {
            s += " - " + t("طاولة") + " " + tableNo.Trim();
        }
        if (!string.IsNullOrWhiteSpace(orderName))
        {
            s += (s.Length > 0 ? "  -  " : "") + t("الاسم:") + " " + orderName.Trim();
        }
        return s;
    }
}
