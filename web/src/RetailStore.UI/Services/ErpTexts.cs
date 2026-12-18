namespace RetailStore.UI.Services;

/// <summary>The Arabic texts of the general components and the pages of plan 8C (docs/93) that are written in code, not in a
/// T("...") call of the markup: each is shown through UiLanguage.T and has its English text in tools/i18n_web.py.</summary>
public static class ErpTexts
{
    public const string Required = "هذا الحقل مطلوب.";
    public const string TooLong = "النص أطول من المسموح.";
    public const string TooSmall = "القيمة أقل من المسموح.";
    public const string TooLarge = "القيمة أكبر من المسموح.";
    public const string NoRecords = "لا توجد سجلات";
    public const string NotFound = "السجل غير موجود";
    public const string RecordNotFound = "السجل غير موجود.";
    public const string AskDelete = "هل تريد حذف هذا السجل نهائيًا؟";
    public const string Delete = "حذف";
    public const string Cancel = "إلغاء";
    public const string DraftDeleted = "حُذفت المسودة.";
    public const string AskLeave = "لديك تغييرات لم تُحفظ. هل تريد مغادرة الصفحة؟ (تبقى مسودتها محفوظة)";
    public const string Leave = "مغادرة";
    public const string Stay = "البقاء";
    public const string NoResults = "لا توجد نتائج لهذه الفلاتر";
    public const string New = "جديد";
    public const string Customer = "العميل";
    public const string Total = "الإجمالي";
    public const string List = "القائمة";
    public const string Save = "حفظ";
    public const string SaveDraft = "حفظ مسودة";

    public const string Product = "صنف";
    public const string NewProduct = "صنف جديد";
    public const string EditProduct = "تعديل صنف";
    public const string ProductName = "المنتج";
    public const string Products = "المنتجات";
    public const string SellingPrice = "سعر البيع";
    public const string Active = "نشط";
    public const string Inactive = "غير نشط";

    public const string PriceList = "قائمة أسعار";
    public const string PriceLists = "قوائم الأسعار";
    public const string ListName = "القائمة";
    public const string ListDiscount = "خصم القائمة";
    public const string Units = "الوحدات";

    public const string Invoice = "فاتورة";
    public const string SalesInvoices = "فواتير المبيعات";
    public const string SalesSubtitle = "الفواتير بتاريخها وطباعتها مع رمز الفاتورة الإلكترونية";
    public const string NewInvoice = "فاتورة جديدة";
    public const string NoInvoices = "لا توجد فواتير في هذه الفترة";
    public const string Paid = "مدفوعة";
    public const string PartlyPaid = "مدفوعة جزئياً";
    public const string Unpaid = "غير مدفوعة";

    // docs/94: the dashboard and the notification centre
    public const string NoShortage = "لا توجد نواقص";
    public const string NoInvoicesYet = "لا توجد فواتير";
    public const string NoPendingOrders = "لا توجد طلبيات معلقة";
    public const string NoTransfersIn = "لا توجد تحويلات بانتظارك";
    public const string NoRejected = "لا توجد فواتير مرفوضة";
    public const string LayoutSaved = "حُفظت لوحتك.";
    public const string LayoutReset = "رجعت اللوحة إلى ترتيبها الافتراضي.";
    public const string NothingNew = "لا جديد.";
    public const string PrefSaved = "حُفظ التفضيل.";
    public const string BadEmail = "البريد الإلكتروني غير صحيح.";
}
