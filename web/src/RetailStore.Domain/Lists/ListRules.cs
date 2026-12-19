namespace RetailStore.Domain.Lists;

/// <summary>The rules of the saved views, the drafts and the undo of docs/93, with their Arabic messages.</summary>
public static class ListRules
{
    public const int ViewNameMax = 50;
    public const int MaxViewsPerScreen = 30;
    public const int DraftMaxChars = 200_000;
    public const int UndoSeconds = 10;
    public const string NewDocKey = "new";

    public const string MsgViewName = "اكتب اسم العرض.";
    public const string MsgViewNameLong = "اسم العرض أطول من 50 حرفًا.";
    public const string MsgViewShared = "العرض للجميع للمدير فقط.";
    public const string MsgViewTooMany = "وصلت إلى أكبر عدد من العروض لهذه الشاشة (30). احذف عرضًا لا تحتاجه.";
    public const string MsgViewNotYours = "لا يمكنك تعديل عرض غيرك أو حذفه.";
    public const string MsgViewSaved = "حُفظ العرض.";
    public const string MsgViewDeleted = "حُذف العرض.";
    public const string MsgDraftTooLarge = "المسودة أكبر من المسموح، فلم تُحفظ.";
    public const string MsgDraftKind = "نوع المستند غير معروف.";

    /// <summary>The kinds of document whose drafts are kept (DocumentDrafts.DocKind) and the Arabic name of each.</summary>
    public static readonly IReadOnlyDictionary<string, string> DraftKinds = new Dictionary<string, string>
    {
        ["SALE"] = "فاتورة مبيعات",
        ["PURCHASE"] = "فاتورة مشتريات",
        ["SALES_RETURN"] = "مرتجع مبيعات",
        ["PURCHASE_RETURN"] = "مرتجع مشتريات",
        ["CASH_VOUCHER"] = "سند نقدية",
        ["MANUAL_ENTRY"] = "قيد يدوي",
        ["CUSTOMER_PAYMENT"] = "سند قبض",
        ["SUPPLIER_PAYMENT"] = "سند صرف",
        ["BANK_TX"] = "حركة بنكية",
        ["STOCK_TRANSFER"] = "تحويل مخزني",
        ["STOCK_DOC"] = "سند مخزني",
        ["STOCK_NOTE"] = "إذن مخزني",
        ["RECORD"] = "سجل بيانات أساسية",
    };

    /// <summary>The problem of a view name: empty, too long, else "".</summary>
    public static string ViewNameProblem(string? name)
    {
        string n = (name ?? "").Trim();
        if (n.Length == 0)
        {
            return MsgViewName;
        }
        return n.Length > ViewNameMax ? MsgViewNameLong : "";
    }

    /// <summary>docs/89 4.7 item 2: an undo is offered only for master data and drafts (a product stopped, a draft deleted),
    /// never for a posted document.</summary>
    public static bool CanUndo(UndoKind kind) => kind is UndoKind.MasterDeactivate or UndoKind.DraftDelete;

    public static bool WithinUndo(DateTime done, DateTime now) => now >= done && (now - done).TotalSeconds <= UndoSeconds;
}

public enum UndoKind { MasterDeactivate, DraftDelete, PostedDocument }
