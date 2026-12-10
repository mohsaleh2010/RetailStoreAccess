using System.Globalization;

namespace RetailStore.Domain.Sales;

/// <summary>The rules of the restaurant and cafe touch screens (modTouchPOS, plan 8 batch 8L, docs/110): the order type and its
/// text, the checks of a delivery order (TouchOrderProblem), the amount paid on the number pad (frmTouchPay: PayAmountOf,
/// PayAppend), the cafe sizes, add-ons and notes (frmCafeItem: SizeName, SizePrice, CafeLineNote). Same texts as the module.</summary>
public static class TouchOrder
{
    public const string DineIn = "DINE_IN";
    public const string Takeaway = "TAKEAWAY";
    public const string Delivery = "DELIVERY";

    /// <summary>DEFAULT_ORDER_TYPE of the restaurant, CAFE_ORDER_TYPE of the cafe.</summary>
    public const string RestaurantDefault = DineIn;
    public const string CafeDefault = Takeaway;

    /// <summary>The rule text of SalesInvoices.OrderType (schema.py), for an order type the API was sent wrong.</summary>
    public const string BadOrderType = "نوع الطلب: داخلي أو سفري أو توصيل";

    /// <summary>CARD_METHOD_ID: the payment method of the card button (PaymentMethods: مدى / بطاقة).</summary>
    public const int CardMethodId = 2;

    /// <summary>The tables of cboTable (forms_touch.TABLES): 1 to 40.</summary>
    public static readonly IReadOnlyList<string> Tables = Enumerable.Range(1, 40).Select(n => n.ToString(CultureInfo.InvariantCulture)).ToList();

    /// <summary>The quick amounts of frmTouchPay (0 = the exact total, «بالضبط»).</summary>
    public static readonly IReadOnlyList<decimal> QuickAmounts = [500, 200, 100, 50, 0];

    /// <summary>CAFE_NOTES: the notes of a drink, in their order.</summary>
    public static readonly IReadOnlyList<string> CafeNotes = ["بدون سكر", "سكر قليل", "ثلج قليل", "ساخن جدًا"];

    /// <summary>The note of each add-on line (ItemConfirm).</summary>
    public const string AddOnNote = "إضافة";

    /// <summary>ADDON_TILES: the add-ons frmCafeItem shows.</summary>
    public const int AddOnTiles = 8;

    /// <summary>The sizes of a drink: S = the selling price, M and L = SizePriceM / SizePriceL.</summary>
    public static readonly IReadOnlyList<string> Sizes = ["S", "M", "L"];

    /// <summary>OrderKindText + OrderTypeText: «طلب داخلي - طاولة 5», «طلب سفري  -  الاسم: سارة».</summary>
    public static string OrderTypeText(string? orderType, string? tableNo, string? orderName = null)
    {
        string table = tableNo ?? "";
        string s = orderType switch
        {
            DineIn => "طلب داخلي" + (table.Length > 0 ? " - طاولة " + table : ""),
            Takeaway => "طلب سفري",
            Delivery => "طلب توصيل",
            _ => "",
        };
        if (!string.IsNullOrEmpty(orderName))
        {
            s += (s.Length > 0 ? "  -  " : "") + "الاسم: " + orderName;
        }
        return s;
    }

    /// <summary>TouchOrderProblem: checked before the sale is saved.</summary>
    public static string Problem(string? orderType, string? deliveryPhone, string? deliveryAddress)
    {
        if (orderType == Delivery)
        {
            if (string.IsNullOrWhiteSpace(deliveryPhone))
            {
                return "طلب التوصيل يحتاج جوال العميل.";
            }
            if (string.IsNullOrWhiteSpace(deliveryAddress))
            {
                return "طلب التوصيل يحتاج العنوان.";
            }
        }
        return "";
    }

    /// <summary>PayAmountOf: nothing typed = the exact total.</summary>
    public static decimal PayAmountOf(string? typed, decimal total)
    {
        typed ??= "";
        if (typed.Length == 0 || typed == ".")
        {
            return total;
        }
        return decimal.TryParse(typed, NumberStyles.Number, CultureInfo.InvariantCulture, out var v) ? v : 0;
    }

    /// <summary>PayShow: the line under the amount, and whether the amount covers the total (PayConfirm refuses less).</summary>
    public static (string Text, bool Enough) PayChange(decimal amount, decimal total) =>
        amount >= total
            ? ("الباقي للعميل: " + InvoiceCalculator.Money(amount - total), true)
            : ("المبلغ أقل من الإجمالي بـ " + InvoiceCalculator.Money(total - amount), false);

    /// <summary>SizeName.</summary>
    public static string SizeName(string? sizeCode) => sizeCode switch
    {
        "M" => "وسط",
        "L" => "كبير",
        _ => "صغير",
    };

    /// <summary>SizePrice: null when the product has no such size.</summary>
    public static decimal? SizePrice(string? sizeCode, decimal? small, decimal? medium, decimal? large) => sizeCode switch
    {
        "M" => medium,
        "L" => large,
        _ => small,
    };

    /// <summary>ProductHasSizes: a medium or a large price.</summary>
    public static bool HasSizes(decimal? medium, decimal? large) => medium is not null || large is not null;

    /// <summary>CafeLineNote: «كبير، بدون سكر، ثلج قليل» (the size first, then the chosen notes in their order; notes are 1-based).</summary>
    public static string CafeLineNote(string sizeText, IEnumerable<int> notes)
    {
        var chosen = new HashSet<int>(notes);
        string s = sizeText;
        for (int i = 1; i <= CafeNotes.Count; i++)
        {
            if (chosen.Contains(i))
            {
                s += (s.Length > 0 ? "، " : "") + CafeNotes[i - 1];
            }
        }
        return s;
    }

    /// <summary>PageCount of the tiles.</summary>
    public static int PageCount(int items, int perPage)
    {
        int n = (items + perPage - 1) / perPage;
        return n < 1 ? 1 : n;
    }
}

/// <summary>A product tile of a touch screen as the shared dialogs see it (the web's TouchProduct, the Windows POS's PosProduct):
/// the selling price is the small size, SizePriceM / SizePriceL the medium and large ones (null = no such size).</summary>
public sealed record TouchItem(int ProductID, string Name, decimal SellingPrice, decimal? SizePriceM = null, decimal? SizePriceL = null)
{
    public bool HasSizes => TouchOrder.HasSizes(SizePriceM, SizePriceL);

    public decimal? SizePrice(string size) => TouchOrder.SizePrice(size, SellingPrice, SizePriceM, SizePriceL);
}

/// <summary>What the drink dialog (frmCafeItem) chose: the size, its price, the add-ons, the notes (1-based) and the quantity.</summary>
public sealed record CafeChoice(string Size, decimal SizePrice, IReadOnlyList<TouchItem> AddOns, IReadOnlyList<int> Notes, int Quantity)
{
    /// <summary>ItemConfirm: the note of the drink line (its size, then its notes).</summary>
    public string Note => TouchOrder.CafeLineNote(TouchOrder.SizeName(Size), Notes);
}
