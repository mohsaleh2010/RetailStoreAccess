using System.Linq.Expressions;
using Microsoft.EntityFrameworkCore;
using RetailStore.Domain.Lists;

namespace RetailStore.Data.Services;

/// <summary>A row of a document list (docs/95): the document, its party, its kind and status codes, its amounts, its warehouses, box
/// and reference. Kind and status are codes; the page shows their names (DocumentKinds.KindName / StatusName), or KindText when the
/// kind is master data with its own name (a payment method, a journal source type), already in the user's language.</summary>
public sealed record DocListRow(int Id, string Number, DateTime Date, string Party, string Kind, string? KindText, string Status, decimal Amount,
                                decimal Paid, decimal Remaining, string? Warehouse, string? ToWarehouse, string? Box, string? Ref,
                                string? Text, string Employee);

/// <summary>A status tab of a document list: its key, Arabic caption and the documents it holds.</summary>
public sealed record DocTabSpec(string Key, string Caption, Expression<Func<DocFlat, bool>>? Where);

/// <summary>A card of the indicator bar of a document list: its value from the documents of the period and filters.</summary>
public sealed record DocKpiSpec(string Key, string Caption, Func<IReadOnlyList<DocFlat>, decimal> Value, ColumnKind Kind, string? Tab);

/// <summary>A kind of document shown on the list pattern of docs/89 4.2 (docs/95): the Access form whose permission opens it, its
/// page and record routes, the screen key of its saved views, its columns (the generic keys of DocListRow), the status tabs, the
/// cards, the party (customer, supplier, bank or none) and whether the warehouse scope of docs/92 applies to it.</summary>
public sealed record DocKindSpec(string Key, string Form, string Title, string Subtitle, string ListRoute, string RecordRoute,
                                 string? NewRoute, string NewText, string EmptyText, string PartyKind, IReadOnlyList<ListColumn> Columns,
                                 string[] DefaultColumns, IReadOnlyList<DocTabSpec> Tabs, IReadOnlyList<DocKpiSpec> Kpis, bool Scoped,
                                 string AuditTable, string? JournalSource, bool ShowPeriod = true);

/// <summary>The documents of every kind flattened to one shape, so that one engine filters, counts, sorts and pages them.</summary>
public sealed class DocFlat
{
    public int Id { get; init; }
    public string Number { get; init; } = "";
    public DateTime Date { get; init; }
    public int? PartyID { get; init; }
    public string Party { get; init; } = "";
    public string? PartyEn { get; init; }
    public string Kind { get; init; } = "";
    public string? KindText { get; init; }
    public string? KindTextEn { get; init; }
    public string Status { get; init; } = "";
    public decimal Amount { get; init; }
    public decimal Paid { get; init; }
    public decimal Remaining { get; init; }
    public int? WarehouseID { get; init; }
    public string? Warehouse { get; init; }
    public string? WarehouseEn { get; init; }
    public int? ToWarehouseID { get; init; }
    public string? ToWarehouse { get; init; }
    public string? ToWarehouseEn { get; init; }
    public int? BoxID { get; init; }
    public string? Box { get; init; }
    public string? BoxEn { get; init; }
    public int? MethodID { get; init; }
    public string? Ref { get; init; }
    public string? Text { get; init; }
    public string Employee { get; init; } = "";
}

/// <summary>The kinds of documents of phase 8E (docs/95) and the names of their kind and status codes.</summary>
public static class DocumentKinds
{
    public const string Purchases = "purchases", SalesReturns = "sales-returns", PurchaseReturns = "purchase-returns",
        Payments = "payments", SupplierPayments = "supplier-payments", CashVouchers = "cash-vouchers", CashTransfers = "cash-transfers",
        BankTx = "bank-transactions", Transfers = "transfers", Journal = "journal", ManualEntries = "manual-entries",
        CashClosings = "cash-closings", StockCounts = "stock-counts", StockDocs = "stock-documents", StockNotes = "stock-notes";

    private static readonly string[] OpenEInvoice = ["PENDING", "REJECTED", "INVALID"];

    private static ListColumn Num(string header) => new("number", header, Hideable: false);
    private static ListColumn Date() => new("date", "التاريخ", ColumnKind.DateTime);
    private static ListColumn Money(string key, string header) => new(key, header, ColumnKind.Money, Total: true);

    public static readonly IReadOnlyList<DocKindSpec> All =
    [
        new(Purchases, "frmPurchaseView", "فواتير المشتريات", "فواتير الموردين بتاريخها وأسطرها", "purchases", "purchases/", "purchase",
            "فاتورة شراء جديدة", "لا توجد فواتير مشتريات في هذه الفترة", "supplier",
            [Num("رقم الفاتورة"), new("ref", "رقم فاتورة المورد"), Date(), new("party", "المورد"), new("kind", "نوع الدفع", ColumnKind.Status),
             Money("amount", "الإجمالي"), Money("paid", "المدفوع"), Money("remaining", "المتبقي"), new("warehouse", "المخزن"),
             new("box", "الصندوق"), new("employee", "المستخدم")],
            ["number", "ref", "date", "party", "kind", "amount", "remaining", "warehouse"],
            [new("", "الكل", null), new("cash", "نقدي", d => d.Kind == "CASH"), new("credit", "آجل", d => d.Kind == "CREDIT"),
             new("unpaid", "عليها متبقٍ", d => (double)d.Remaining > 0)],
            [new("total", "إجمالي المشتريات", d => d.Sum(x => x.Amount), ColumnKind.Money, ""),
             new("count", "عدد الفواتير", d => d.Count, ColumnKind.Number, ""),
             new("remaining", "المتبقي للموردين", d => d.Sum(x => x.Remaining), ColumnKind.Money, "unpaid")],
            true, "PurchaseInvoices", "PURCHASE"),

        new(SalesReturns, "frmSalesReturn", "مرتجعات المبيعات", "إشعارات دائنة من فواتير البيع: الرد نقدًا أو الخصم من الرصيد", "sales-returns",
            "sales-returns/", "sales-returns/new", "مرتجع جديد", "لا توجد مرتجعات مبيعات في هذه الفترة", "customer",
            [Num("رقم المرتجع"), Date(), new("party", "العميل"), new("ref", "رقم الفاتورة"), new("kind", "طريقة رد المبلغ", ColumnKind.Status),
             Money("amount", "الإجمالي"), Money("paid", "المردود"), new("status", "الفاتورة الإلكترونية", ColumnKind.Status),
             new("warehouse", "المخزن"), new("text", "السبب"), new("employee", "المستخدم")],
            ["number", "date", "party", "ref", "kind", "amount", "status"],
            [new("", "الكل", null), new("cash", "رد نقدي", d => d.Kind == "CASH"), new("credit", "من الرصيد", d => d.Kind == "CREDIT"),
             new("einvoice", "إلكترونية غير مقبولة", d => OpenEInvoice.Contains(d.Status))],
            [new("total", "إجمالي المرتجعات", d => d.Sum(x => x.Amount), ColumnKind.Money, ""),
             new("count", "عدد المرتجعات", d => d.Count, ColumnKind.Number, ""),
             new("refunded", "المردود نقدًا", d => d.Sum(x => x.Paid), ColumnKind.Money, "cash")],
            true, "SalesReturns", "SALES_RETURN"),

        new(PurchaseReturns, "frmPurchaseReturn", "مرتجعات المشتريات", "إرجاع أصناف فواتير الشراء للموردين", "purchase-returns",
            "purchase-returns/", "purchase-returns/new", "مرتجع جديد", "لا توجد مرتجعات مشتريات في هذه الفترة", "supplier",
            [Num("رقم المرتجع"), Date(), new("party", "المورد"), new("ref", "رقم الفاتورة"), new("kind", "طريقة الاسترداد", ColumnKind.Status),
             Money("amount", "الإجمالي"), Money("paid", "المسترد"), new("warehouse", "المخزن"), new("text", "السبب"), new("employee", "المستخدم")],
            ["number", "date", "party", "ref", "kind", "amount", "paid"],
            [new("", "الكل", null), new("cash", "استرداد نقدي", d => d.Kind == "CASH"), new("credit", "من المستحق", d => d.Kind == "CREDIT")],
            [new("total", "إجمالي المرتجعات", d => d.Sum(x => x.Amount), ColumnKind.Money, ""),
             new("count", "عدد المرتجعات", d => d.Count, ColumnKind.Number, "")],
            true, "PurchaseReturns", "PURCHASE_RETURN"),

        new(Payments, "frmCustomerPayment", "سندات القبض", "تحصيل من العملاء نقدًا أو بالبطاقة أو التحويل", "payments", "payments/", "payments/new",
            "سند قبض جديد", "لا توجد سندات قبض في هذه الفترة", "customer",
            [Num("رقم السند"), Date(), new("party", "العميل"), Money("amount", "المبلغ"), new("kind", "طريقة الدفع", ColumnKind.Status),
             new("ref", "رقم الفاتورة"), new("box", "الصندوق"), new("text", "ملاحظات"), new("employee", "المستخدم")],
            ["number", "date", "party", "amount", "kind", "ref", "box"],
            [new("", "الكل", null), new("invoice", "على فاتورة", d => d.Ref != null), new("account", "على الحساب", d => d.Ref == null)],
            [new("total", "إجمالي التحصيل", d => d.Sum(x => x.Amount), ColumnKind.Money, ""),
             new("count", "عدد السندات", d => d.Count, ColumnKind.Number, "")],
            false, "CustomerPayments", "CUSTOMER_PAYMENT"),

        new(SupplierPayments, "frmSupplierPayment", "سندات الصرف", "الدفع للموردين نقدًا أو بالتحويل", "supplier-payments", "supplier-payments/",
            "supplier-payments/new", "سند صرف جديد", "لا توجد سندات صرف في هذه الفترة", "supplier",
            [Num("رقم السند"), Date(), new("party", "المورد"), Money("amount", "المبلغ"), new("kind", "طريقة الدفع", ColumnKind.Status),
             new("ref", "رقم الفاتورة"), new("box", "الصندوق"), new("text", "ملاحظات"), new("employee", "المستخدم")],
            ["number", "date", "party", "amount", "kind", "ref", "box"],
            [new("", "الكل", null), new("invoice", "على فاتورة", d => d.Ref != null), new("account", "على الحساب", d => d.Ref == null)],
            [new("total", "إجمالي المدفوع", d => d.Sum(x => x.Amount), ColumnKind.Money, ""),
             new("count", "عدد السندات", d => d.Count, ColumnKind.Number, "")],
            false, "SupplierPayments", "SUPPLIER_PAYMENT"),

        new(CashVouchers, "frmCashVoucher", "سندات النقدية والتحويل", "قبض وصرف نقدية من الصناديق، والتحويل بينها", "cash-vouchers",
            "cash-vouchers/", "cash-vouchers/new", "سند جديد", "لا توجد سندات نقدية في هذه الفترة", "",
            [Num("رقم السند"), Date(), new("kind", "نوع السند", ColumnKind.Status), new("box", "الصندوق"), new("to", "إلى صندوق"),
             Money("amount", "المبلغ"), new("party", "الطرف"), new("text", "البيان"), new("status", "الحالة", ColumnKind.Status),
             new("employee", "المستخدم")],
            ["number", "date", "kind", "box", "to", "amount", "party", "status"],
            [new("", "الكل", null), new("IN", "قبض", d => d.Kind == "IN"), new("OUT", "صرف", d => d.Kind == "OUT"),
             new("TRANSFER", "تحويل", d => d.Kind == "TRANSFER"), new("transit", "بالطريق", d => d.Status == "IN_TRANSIT")],
            [new("in", "المقبوض", d => d.Where(x => x.Kind == "IN").Sum(x => x.Amount), ColumnKind.Money, "IN"),
             new("out", "المصروف", d => d.Where(x => x.Kind == "OUT").Sum(x => x.Amount), ColumnKind.Money, "OUT"),
             new("transit", "تحويلات بالطريق", d => d.Count(x => x.Status == "IN_TRANSIT"), ColumnKind.Number, "transit")],
            false, "CashVouchers", "CASH_VOUCHER"),

        new(CashTransfers, "frmCashTransfers", "استلام التحويلات بين الصناديق", "التحويلات المرسلة إلى صناديق تستلم بتأكيد: استلامها أو إلغاؤها",
            "cash-transfers", "cash-vouchers/", null, "", "لا توجد تحويلات بالطريق", "",
            [Num("رقم السند"), Date(), new("box", "من صندوق"), new("to", "إلى صندوق"), Money("amount", "المبلغ"), new("text", "البيان"),
             new("status", "الحالة", ColumnKind.Status), new("employee", "المرسل")],
            ["number", "date", "box", "to", "amount", "text", "status"],
            [new("", "بالطريق", d => d.Status == "IN_TRANSIT"), new("received", "مستلمة", d => d.Status == "RECEIVED"),
             new("all", "الكل", null)],
            [new("transit", "بالطريق", d => d.Where(x => x.Status == "IN_TRANSIT").Sum(x => x.Amount), ColumnKind.Money, ""),
             new("count", "عدد التحويلات بالطريق", d => d.Count(x => x.Status == "IN_TRANSIT"), ColumnKind.Number, "")],
            false, "CashVouchers", "CASH_VOUCHER", ShowPeriod: false),

        new(BankTx, "frmBankTx", "الحركات البنكية", "الإيداع والسحب والتحويل وتسوية مدى", "bank-transactions", "bank-transactions/",
            "bank-transactions/new", "حركة جديدة", "لا توجد حركات بنكية في هذه الفترة", "bank",
            [Num("رقم الحركة"), Date(), new("kind", "النوع", ColumnKind.Status), new("party", "البنك"), Money("amount", "المبلغ"),
             new("box", "الصندوق"), new("ref", "المرجع"), new("text", "البيان"), new("employee", "المستخدم")],
            ["number", "date", "kind", "party", "amount", "ref", "text"],
            [new("", "الكل", null), new("in", "إيداع ووارد", d => d.Kind == "DEPOSIT" || d.Kind == "OTHER_IN" || d.Kind == "SETTLEMENT"),
             new("out", "سحب وصادر", d => d.Kind == "WITHDRAW" || d.Kind == "OTHER_OUT"), new("TRANSFER", "تحويل", d => d.Kind == "TRANSFER")],
            [new("count", "عدد الحركات", d => d.Count, ColumnKind.Number, ""),
             new("in", "الوارد", d => d.Where(x => x.Kind == "DEPOSIT" || x.Kind == "OTHER_IN" || x.Kind == "SETTLEMENT").Sum(x => x.Amount), ColumnKind.Money, "in"),
             new("out", "الصادر", d => d.Where(x => x.Kind == "WITHDRAW" || x.Kind == "OTHER_OUT").Sum(x => x.Amount), ColumnKind.Money, "out")],
            false, "BankTransactions", "BANK_TX"),

        new(Transfers, "frmStockTransfer", "التحويل بين المخازن", "إرسال الأصناف من مخزن إلى آخر واستلامها", "transfers", "transfers/",
            "transfers/new", "تحويل جديد", "لا توجد تحويلات في هذه الفترة", "",
            [Num("رقم التحويل"), Date(), new("warehouse", "من مخزن"), new("to", "إلى مخزن"), new("status", "الحالة", ColumnKind.Status),
             new("text", "ملاحظات"), new("employee", "المستخدم")],
            ["number", "date", "warehouse", "to", "status", "text"],
            [new("", "الكل", null), new("DRAFT", "مسودة", d => d.Status == "DRAFT"), new("SENT", "بالطريق", d => d.Status == "SENT"),
             new("RECEIVED", "مستلم", d => d.Status == "RECEIVED")],
            [new("draft", "مسودات", d => d.Count(x => x.Status == "DRAFT"), ColumnKind.Number, "DRAFT"),
             new("sent", "بالطريق", d => d.Count(x => x.Status == "SENT"), ColumnKind.Number, "SENT"),
             new("count", "عدد التحويلات", d => d.Count, ColumnKind.Number, "")],
            true, "StockTransfers", "STOCK_TRANSFER"),

        new(StockCounts, "frmStockCount", "الجرد", "جرد مخزن كامل أو تصنيف منه: العدّ بالباركود، والفروقات، ثم الترحيل تسويات", "stock-counts",
            "stock-counts/", "stock-counts/new", "جرد جديد", "لا توجد جرود في هذه الفترة", "",
            [Num("رقم الجرد"), Date(), new("warehouse", "المخزن"), new("kind", "التصنيف"), new("status", "الحالة", ColumnKind.Status),
             new("text", "ملاحظات"), new("employee", "المستخدم")],
            ["number", "date", "warehouse", "kind", "status", "employee"],
            [new("", "الكل", null), new("OPEN", "مفتوح", d => d.Status == "OPEN"), new("POSTED", "مُرحّل", d => d.Status == "POSTED"),
             new("CANCELLED", "ملغى", d => d.Status == "CANCELLED")],
            [new("open", "جرود مفتوحة", d => d.Count(x => x.Status == "OPEN"), ColumnKind.Number, "OPEN"),
             new("count", "عدد الجرود", d => d.Count, ColumnKind.Number, "")],
            true, "StockCounts", "STOCK_COUNT"),

        new(StockDocs, "frmStockDocument", "سندات الصرف والاستلام المخزني", "صرف الأصناف لجهة واستلامها منها: قسم، أو صالة إنتاج، أو الهالك",
            "stock-documents", "stock-documents/", "stock-documents/new", "سند جديد", "لا توجد سندات في هذه الفترة", "stockparty",
            [Num("رقم السند"), Date(), new("kind", "النوع", ColumnKind.Status), new("party", "الجهة"), new("warehouse", "المخزن"),
             new("status", "الحالة", ColumnKind.Status), new("text", "ملاحظات"), new("employee", "المستخدم")],
            ["number", "date", "kind", "party", "warehouse", "status"],
            [new("", "الكل", null), new("ISSUE", "صرف", d => d.Kind == "ISSUE"), new("RECEIPT", "استلام", d => d.Kind == "RECEIPT"),
             new("DRAFT", "مسودة", d => d.Status == "DRAFT")],
            [new("draft", "مسودات", d => d.Count(x => x.Status == "DRAFT"), ColumnKind.Number, "DRAFT"),
             new("issue", "سندات الصرف", d => d.Count(x => x.Kind == "ISSUE"), ColumnKind.Number, "ISSUE"),
             new("receipt", "سندات الاستلام", d => d.Count(x => x.Kind == "RECEIPT"), ColumnKind.Number, "RECEIPT")],
            true, "StockDocuments", "STOCK_ISSUE"),

        new(StockNotes, "frmStockNote", "أذونات التسليم والاستلام", "تسليم الأصناف للعميل واستلامها من المورد قبل الفاتورة", "stock-notes",
            "stock-notes/", "stock-notes/new", "إذن جديد", "لا توجد أذونات في هذه الفترة", "",
            [Num("رقم الإذن"), Date(), new("kind", "النوع", ColumnKind.Status), new("party", "العميل أو المورد"), new("warehouse", "المخزن"),
             new("ref", "الطلبية أو أمر الشراء"), new("status", "الحالة", ColumnKind.Status), new("text", "ملاحظات"), new("employee", "المستخدم")],
            ["number", "date", "kind", "party", "warehouse", "ref", "status"],
            [new("", "الكل", null), new("DELIVERY", "تسليم", d => d.Kind == "DELIVERY"), new("RECEIPT", "استلام", d => d.Kind == "RECEIPT"),
             new("DRAFT", "مسودة", d => d.Status == "DRAFT"), new("POSTED", "لم تصدر فاتورته", d => d.Status == "POSTED")],
            [new("draft", "مسودات", d => d.Count(x => x.Status == "DRAFT"), ColumnKind.Number, "DRAFT"),
             new("posted", "بانتظار الفاتورة", d => d.Count(x => x.Status == "POSTED"), ColumnKind.Number, "POSTED"),
             new("count", "عدد الأذونات", d => d.Count, ColumnKind.Number, "")],
            true, "StockNotes", "DELIVERY_NOTE"),

        new(Journal, "frmJournal", "قيود اليومية", "القيود المبنية من العمليات، وسطور كل قيد", "journal", "journal/", null, "",
            "لا توجد قيود في هذه الفترة", "",
            [Num("رقم القيد"), Date(), new("kind", "نوع العملية", ColumnKind.Status), new("ref", "رقم المستند"), new("text", "البيان"),
             Money("amount", "المدين"), Money("paid", "الدائن")],
            ["number", "date", "kind", "ref", "text", "amount", "paid"],
            [new("", "الكل", null), new("MANUAL", "يدوية", d => d.Kind == "MANUAL"),
             new("sales", "المبيعات", d => d.Kind == "SALE" || d.Kind == "SALES_RETURN" || d.Kind == "CUSTOMER_PAYMENT"),
             new("purchases", "المشتريات", d => d.Kind == "PURCHASE" || d.Kind == "PURCHASE_RETURN" || d.Kind == "SUPPLIER_PAYMENT"),
             new("cash", "الخزينة والبنوك", d => d.Kind == "CASH_VOUCHER" || d.Kind == "BANK_TX" || d.Kind == "EXPENSE" || d.Kind == "CASH_RECEIVE")],
            [new("count", "عدد القيود", d => d.Count, ColumnKind.Number, ""),
             new("debit", "إجمالي المدين", d => d.Sum(x => x.Amount), ColumnKind.Money, "")],
            false, "JournalEntries", null),

        new(ManualEntries, "frmManualEntry", "القيود اليدوية", "قيد يومية يدوي بأسطره المدينة والدائنة، وتعديله وحذفه وعكسه", "manual-entries",
            "manual-entries/", "manual-entries/new", "قيد جديد", "لا توجد قيود يدوية في هذه الفترة", "",
            [Num("رقم القيد"), Date(), new("text", "البيان"), new("ref", "المرجع"), Money("amount", "المبلغ"),
             new("status", "النوع", ColumnKind.Status), new("employee", "المستخدم")],
            ["number", "date", "text", "ref", "amount", "status"],
            [new("", "الكل", null), new("REVERSAL", "قيود عكسية", d => d.Status == "REVERSAL")],
            [new("count", "عدد القيود", d => d.Count, ColumnKind.Number, ""),
             new("total", "إجمالي المبالغ", d => d.Sum(x => x.Amount), ColumnKind.Money, "")],
            false, "ManualEntries", "MANUAL"),

        new(CashClosings, "frmCashClosing", "تصفيات الكاشير", "التصفيات السابقة: الرصيد الدفتري والفعلي والعجز أو الزيادة", "cash-closings",
            "cash-closings/", "cash-closing", "تصفية جديدة", "لا توجد تصفيات في هذه الفترة", "",
            [Num("رقم التصفية"), Date(), new("box", "الصندوق"), new("paid", "الرصيد الدفتري", ColumnKind.Money),
             Money("amount", "النقدية الفعلية"), Money("remaining", "الفرق"), new("kind", "الترحيل إلى", ColumnKind.Status),
             new("employee", "المستخدم")],
            ["number", "date", "box", "paid", "amount", "remaining", "kind", "employee"],
            [new("", "الكل", null), new("short", "عجز", d => (double)d.Remaining < 0), new("over", "زيادة", d => (double)d.Remaining > 0)],
            [new("count", "عدد التصفيات", d => d.Count, ColumnKind.Number, ""),
             new("diff", "صافي الفروق", d => d.Sum(x => x.Remaining), ColumnKind.Money, "")],
            false, "CashClosings", null),
    ];

    public static DocKindSpec Of(string key) => All.First(k => k.Key == key);

    /// <summary>The title of one document of a kind (the record page).</summary>
    public static string Singular(string kind) => kind switch
    {
        Purchases => "فاتورة شراء", SalesReturns => "مرتجع مبيعات", PurchaseReturns => "مرتجع مشتريات", Payments => "سند قبض",
        SupplierPayments => "سند صرف", CashVouchers or CashTransfers => "سند نقدية", BankTx => "حركة بنكية", Transfers => "تحويل مخزني",
        Journal => "قيد يومية", ManualEntries => "قيد يدوي", CashClosings => "تصفية كاشير", StockCounts => "جرد", StockDocs => "سند مخزني",
        StockNotes => "إذن مخزني", _ => kind,
    };

    /// <summary>The caption of the party of a document in its head.</summary>
    public static string PartyCaption(string kind) => kind switch
    {
        SalesReturns or Payments => "العميل",
        Purchases or PurchaseReturns or SupplierPayments => "المورد",
        BankTx => "البنك",
        StockDocs => "الجهة",
        StockNotes => "العميل أو المورد",
        ManualEntries => "البيان",
        _ => "الطرف",
    };

    /// <summary>The name of a kind code of a document (payment type, refund type, voucher type, bank transaction type ...).</summary>
    public static string KindName(string kind, string code) => kind switch
    {
        Purchases or SalesReturns or PurchaseReturns => code == "CREDIT"
            ? (kind == SalesReturns ? "من الرصيد" : kind == PurchaseReturns ? "من المستحق" : "آجل")
            : (kind == Purchases ? "نقدي" : kind == SalesReturns ? "رد نقدي" : "استرداد نقدي"),
        CashVouchers or CashTransfers => code switch { "IN" => "قبض", "OUT" => "صرف", _ => "تحويل" },
        BankTx => TreasuryService.BankTxTypeName(code),
        CashClosings => code switch { "MAIN" => "الخزينة الرئيسية", "BOX" => "صندوق آخر", "KEEP" => "تبقى في الصندوق", _ => code },
        StockDocs => code == "ISSUE" ? "صرف" : "استلام",
        StockNotes => code == "DELIVERY" ? "تسليم لعميل" : "استلام من مورد",
        _ => code,
    };

    /// <summary>The name of a status code of a document.</summary>
    public static string StatusName(string kind, string code) => kind switch
    {
        SalesReturns => code switch
        {
            "PENDING" => "بانتظار الإرسال", "REPORTED" => "مُبلَّغ", "CLEARED" => "معتمد", "WARNING" => "مقبول مع تحذير",
            "REJECTED" => "مرفوض", "SUBMITTED" => "مُرسل", "VALID" => "صالح", "INVALID" => "غير صالح", "CANCELLED" => "ملغى",
            _ => "لا يُرسل",
        },
        Transfers => code switch { "DRAFT" => "مسودة", "SENT" => "بالطريق", _ => "مستلم" },
        CashVouchers or CashTransfers => code switch { "IN_TRANSIT" => "بالطريق", "RECEIVED" => "مستلم", _ => "" },
        ManualEntries => code == "REVERSAL" ? "قيد عكسي" : "",
        StockCounts => code switch { "OPEN" => "مفتوح", "POSTED" => "مُرحّل", _ => "ملغى" },
        StockDocs => code == "DRAFT" ? "مسودة" : "مُرحَّل",
        StockNotes => code switch { "DRAFT" => "مسودة", "POSTED" => "مُرحَّل", _ => "صدرت فاتورته" },
        _ => code,
    };
}

/// <summary>Every document list of phase 8E (docs/95) on the pattern of docs/89 4.2: the period, the status tabs with their counts,
/// the cards, the advanced filters (party, warehouse, box, payment method, kind, amount), the search, the sort and the pages are
/// computed by the server; the warehouse of a user without ALL_WAREHOUSES is applied to the kinds of a warehouse (docs/92). Also
/// the previous and next document in the list as the user left it.</summary>
public sealed class DocumentListService(IDbContextFactory<RetailDbContext> factory)
{
    // ------------------------------------------------------------------ the documents of each kind

    private static IQueryable<DocFlat> Base(RetailDbContext db, string kind) => kind switch
    {
        DocumentKinds.Purchases =>
            from h in db.PurchaseInvoices.AsNoTracking()
            join s in db.Suppliers on h.SupplierID equals s.SupplierID
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join w in db.Warehouses on h.WarehouseID equals w.WarehouseID into ww
            from w in ww.DefaultIfEmpty()
            join b in db.CashBoxes on h.CashBoxID equals b.CashBoxID into bb
            from b in bb.DefaultIfEmpty()
            select new DocFlat
            {
                Id = h.PurchaseInvoiceID, Number = h.InvoiceNumber, Date = h.InvoiceDate, PartyID = h.SupplierID, Party = s.SupplierName,
                PartyEn = s.SupplierNameEn, Kind = h.PaymentType, Amount = h.TotalAmount, Paid = h.PaidAmount, Remaining = h.RemainingAmount,
                WarehouseID = h.WarehouseID, Warehouse = w == null ? null : w.WarehouseName, WarehouseEn = w == null ? null : w.WarehouseNameEn,
                BoxID = h.CashBoxID, Box = b == null ? null : b.BoxName, BoxEn = b == null ? null : b.BoxNameEn, MethodID = h.PaymentMethodID,
                Ref = h.SupplierInvoiceNo, Text = h.Notes, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                KindText = null, KindTextEn = null, Status = "", ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null,
            },
        DocumentKinds.SalesReturns =>
            from h in db.SalesReturns.AsNoTracking()
            join c in db.Customers on h.CustomerID equals c.CustomerID
            join i in db.SalesInvoices on h.SalesInvoiceID equals i.SalesInvoiceID
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join w in db.Warehouses on h.WarehouseID equals w.WarehouseID into ww
            from w in ww.DefaultIfEmpty()
            join b in db.CashBoxes on h.CashBoxID equals b.CashBoxID into bb
            from b in bb.DefaultIfEmpty()
            select new DocFlat
            {
                Id = h.SalesReturnID, Number = h.ReturnNumber, Date = h.ReturnDate, PartyID = h.CustomerID, Party = c.CustomerName,
                PartyEn = c.CustomerNameEn, Kind = h.RefundType, Status = h.ZatcaStatus, Amount = h.TotalAmount, Paid = h.RefundedAmount,
                WarehouseID = h.WarehouseID, Warehouse = w == null ? null : w.WarehouseName, WarehouseEn = w == null ? null : w.WarehouseNameEn,
                BoxID = h.CashBoxID, Box = b == null ? null : b.BoxName, BoxEn = b == null ? null : b.BoxNameEn, MethodID = h.PaymentMethodID,
                Ref = i.InvoiceNumber, Text = h.Reason, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                KindText = null, KindTextEn = null, Remaining = 0, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null,
            },
        DocumentKinds.PurchaseReturns =>
            from h in db.PurchaseReturns.AsNoTracking()
            join s in db.Suppliers on h.SupplierID equals s.SupplierID
            join i in db.PurchaseInvoices on h.PurchaseInvoiceID equals i.PurchaseInvoiceID
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join w in db.Warehouses on h.WarehouseID equals w.WarehouseID into ww
            from w in ww.DefaultIfEmpty()
            join b in db.CashBoxes on h.CashBoxID equals b.CashBoxID into bb
            from b in bb.DefaultIfEmpty()
            select new DocFlat
            {
                Id = h.PurchaseReturnID, Number = h.ReturnNumber, Date = h.ReturnDate, PartyID = h.SupplierID, Party = s.SupplierName,
                PartyEn = s.SupplierNameEn, Kind = h.RefundType, Amount = h.TotalAmount, Paid = h.RefundedAmount,
                WarehouseID = h.WarehouseID, Warehouse = w == null ? null : w.WarehouseName, WarehouseEn = w == null ? null : w.WarehouseNameEn,
                BoxID = h.CashBoxID, Box = b == null ? null : b.BoxName, BoxEn = b == null ? null : b.BoxNameEn, MethodID = h.PaymentMethodID,
                Ref = i.InvoiceNumber, Text = h.Reason, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                KindText = null, KindTextEn = null, Status = "", Remaining = 0, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null,
            },
        DocumentKinds.Payments =>
            from h in db.CustomerPayments.AsNoTracking()
            join c in db.Customers on h.CustomerID equals c.CustomerID
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join m in db.PaymentMethods on h.PaymentMethodID equals m.PaymentMethodID
            join i in db.SalesInvoices on h.SalesInvoiceID equals i.SalesInvoiceID into ii
            from i in ii.DefaultIfEmpty()
            join b in db.CashBoxes on h.CashBoxID equals b.CashBoxID into bb
            from b in bb.DefaultIfEmpty()
            select new DocFlat
            {
                Id = h.PaymentID, Number = h.PaymentNumber, Date = h.PaymentDate, PartyID = h.CustomerID, Party = c.CustomerName,
                PartyEn = c.CustomerNameEn, Kind = m.PaymentMethodID.ToString(), KindText = m.MethodName, KindTextEn = m.MethodNameEn, Amount = h.Amount, BoxID = h.CashBoxID,
                Box = b == null ? null : b.BoxName, BoxEn = b == null ? null : b.BoxNameEn, MethodID = h.PaymentMethodID,
                Ref = i == null ? null : i.InvoiceNumber, Text = h.Notes, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                Status = "", Paid = 0, Remaining = 0, WarehouseID = null, Warehouse = null, WarehouseEn = null, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null,
            },
        DocumentKinds.SupplierPayments =>
            from h in db.SupplierPayments.AsNoTracking()
            join s in db.Suppliers on h.SupplierID equals s.SupplierID
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join m in db.PaymentMethods on h.PaymentMethodID equals m.PaymentMethodID
            join i in db.PurchaseInvoices on h.PurchaseInvoiceID equals i.PurchaseInvoiceID into ii
            from i in ii.DefaultIfEmpty()
            join b in db.CashBoxes on h.CashBoxID equals b.CashBoxID into bb
            from b in bb.DefaultIfEmpty()
            select new DocFlat
            {
                Id = h.PaymentID, Number = h.PaymentNumber, Date = h.PaymentDate, PartyID = h.SupplierID, Party = s.SupplierName,
                PartyEn = s.SupplierNameEn, Kind = m.PaymentMethodID.ToString(), KindText = m.MethodName, KindTextEn = m.MethodNameEn, Amount = h.Amount, BoxID = h.CashBoxID,
                Box = b == null ? null : b.BoxName, BoxEn = b == null ? null : b.BoxNameEn, MethodID = h.PaymentMethodID,
                Ref = i == null ? null : i.InvoiceNumber, Text = h.Notes, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                Status = "", Paid = 0, Remaining = 0, WarehouseID = null, Warehouse = null, WarehouseEn = null, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null,
            },
        DocumentKinds.CashVouchers or DocumentKinds.CashTransfers =>
            from h in db.CashVouchers.AsNoTracking()
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join b in db.CashBoxes on h.CashBoxID equals b.CashBoxID
            join t in db.CashBoxes on h.ToCashBoxID equals t.CashBoxID into tt
            from t in tt.DefaultIfEmpty()
            where kind == DocumentKinds.CashVouchers || (h.VoucherType == "TRANSFER" && (h.InTransit || h.ReceivedAt != null))
            select new DocFlat
            {
                Id = h.CashVoucherID, Number = h.VoucherNumber, Date = h.VoucherDate, Party = h.PartyName ?? "", Kind = h.VoucherType,
                Status = h.InTransit ? "IN_TRANSIT" : h.ReceivedAt != null ? "RECEIVED" : "", Amount = h.Amount, BoxID = h.CashBoxID,
                Box = b.BoxName, BoxEn = b.BoxNameEn, ToWarehouseID = h.ToCashBoxID, ToWarehouse = t == null ? null : t.BoxName,
                ToWarehouseEn = t == null ? null : t.BoxNameEn, Text = h.Description, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                PartyID = null, PartyEn = null, KindText = null, KindTextEn = null, Paid = 0, Remaining = 0, WarehouseID = null, Warehouse = null, WarehouseEn = null, MethodID = null, Ref = null,
            },
        DocumentKinds.BankTx =>
            from h in db.BankTransactions.AsNoTracking()
            join k in db.Banks on h.BankID equals k.BankID
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join b in db.CashBoxes on h.CashBoxID equals b.CashBoxID into bb
            from b in bb.DefaultIfEmpty()
            select new DocFlat
            {
                Id = h.BankTxID, Number = h.TxNumber, Date = h.TxDate, PartyID = h.BankID, Party = k.BankName, PartyEn = k.BankNameEn,
                Kind = h.TxType, Amount = h.Amount, BoxID = h.CashBoxID, Box = b == null ? null : b.BoxName, BoxEn = b == null ? null : b.BoxNameEn,
                Ref = h.Reference, Text = h.Description, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                KindText = null, KindTextEn = null, Status = "", Paid = 0, Remaining = 0, WarehouseID = null, Warehouse = null, WarehouseEn = null, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null, MethodID = null,
            },
        DocumentKinds.Transfers =>
            from h in db.StockTransfers.AsNoTracking()
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join f in db.Warehouses on h.FromWarehouseID equals f.WarehouseID
            join t in db.Warehouses on h.ToWarehouseID equals t.WarehouseID
            select new DocFlat
            {
                Id = h.StockTransferID, Number = h.TransferNumber, Date = h.TransferDate, Status = h.Status, WarehouseID = h.FromWarehouseID,
                Warehouse = f.WarehouseName, WarehouseEn = f.WarehouseNameEn, ToWarehouseID = h.ToWarehouseID, ToWarehouse = t.WarehouseName,
                ToWarehouseEn = t.WarehouseNameEn, Text = h.Notes, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                PartyID = null, Party = "", PartyEn = null, Kind = "", KindText = null, KindTextEn = null, Amount = 0, Paid = 0, Remaining = 0, BoxID = null, Box = null, BoxEn = null, MethodID = null, Ref = null,
            },
        DocumentKinds.StockCounts =>
            from h in db.StockCounts.AsNoTracking()
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join w in db.Warehouses on h.WarehouseID equals w.WarehouseID
            join g in db.Categories on h.CategoryID equals g.CategoryID into gg
            from g in gg.DefaultIfEmpty()
            select new DocFlat
            {
                Id = h.StockCountID, Number = h.CountNumber, Date = h.CountDate, Status = h.Status, WarehouseID = h.WarehouseID,
                Warehouse = w.WarehouseName, WarehouseEn = w.WarehouseNameEn, KindText = g != null ? g.CategoryName : "كل الأصناف",
                KindTextEn = g != null ? g.CategoryNameEn : "All products", Text = h.Notes, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                PartyID = null, Party = "", PartyEn = null, Kind = "", Amount = 0, Paid = 0, Remaining = 0, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null, BoxID = null, Box = null, BoxEn = null, MethodID = null, Ref = null,
            },
        DocumentKinds.StockDocs =>
            from h in db.StockDocuments.AsNoTracking()
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join w in db.Warehouses on h.WarehouseID equals w.WarehouseID
            join p in db.StockParties on h.StockPartyID equals p.StockPartyID
            select new DocFlat
            {
                Id = h.StockDocumentID, Number = h.DocNumber, Date = h.DocDate, PartyID = h.StockPartyID, Party = p.PartyName, PartyEn = p.PartyNameEn,
                Kind = h.DocType, Status = h.Status, WarehouseID = h.WarehouseID, Warehouse = w.WarehouseName, WarehouseEn = w.WarehouseNameEn,
                Text = h.Notes, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                KindText = null, KindTextEn = null, Amount = 0, Paid = 0, Remaining = 0, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null, BoxID = null, Box = null, BoxEn = null, MethodID = null, Ref = null,
            },
        DocumentKinds.StockNotes =>
            from h in db.StockNotes.AsNoTracking()
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join w in db.Warehouses on h.WarehouseID equals w.WarehouseID
            join c in db.Customers on h.CustomerID equals c.CustomerID into cc
            from c in cc.DefaultIfEmpty()
            join s in db.Suppliers on h.SupplierID equals s.SupplierID into ss
            from s in ss.DefaultIfEmpty()
            join so in db.SalesOrders on h.SalesOrderID equals so.SalesOrderID into soo
            from so in soo.DefaultIfEmpty()
            join po in db.PurchaseOrders on h.PurchaseOrderID equals po.PurchaseOrderID into poo
            from po in poo.DefaultIfEmpty()
            select new DocFlat
            {
                Id = h.StockNoteID, Number = h.NoteNumber, Date = h.NoteDate, Kind = h.NoteType, Status = h.Status,
                Party = c != null ? c.CustomerName : s != null ? s.SupplierName : "", PartyEn = c != null ? c.CustomerNameEn : s != null ? s.SupplierNameEn : null,
                WarehouseID = h.WarehouseID, Warehouse = w.WarehouseName, WarehouseEn = w.WarehouseNameEn,
                Ref = so != null ? so.OrderNumber : po != null ? po.OrderNumber : null, Text = h.Notes, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                PartyID = null, KindText = null, KindTextEn = null, Amount = 0, Paid = 0, Remaining = 0, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null, BoxID = null, Box = null, BoxEn = null, MethodID = null,
            },
        DocumentKinds.Journal =>
            from h in db.JournalEntries.AsNoTracking()
            join k in db.JournalSourceTypes on h.SourceType equals k.SourceType
            select new DocFlat
            {
                Id = h.EntryID, Number = h.EntryNumber, Date = h.EntryDate, Kind = h.SourceType, KindText = k.TypeName, KindTextEn = k.TypeNameEn,
                Amount = h.TotalDebit, Paid = h.TotalCredit, Ref = h.SourceNumber, Text = h.Description,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                PartyID = null, Party = "", PartyEn = null, Status = "", Remaining = 0, WarehouseID = null, Warehouse = null, WarehouseEn = null, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null, BoxID = null, Box = null, BoxEn = null, MethodID = null, Employee = "",
            },
        DocumentKinds.ManualEntries =>
            from h in db.ManualEntries.AsNoTracking()
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            select new DocFlat
            {
                Id = h.ManualEntryID, Number = h.EntryNumber, Date = h.EntryDate, Status = h.ReversalOfID != null ? "REVERSAL" : "",
                Amount = h.TotalAmount, Ref = h.Reference, Text = h.Description, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                PartyID = null, Party = "", PartyEn = null, Kind = "", KindText = null, KindTextEn = null, Paid = 0, Remaining = 0, WarehouseID = null, Warehouse = null, WarehouseEn = null, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null, BoxID = null, Box = null, BoxEn = null, MethodID = null,
            },
        DocumentKinds.CashClosings =>
            from h in db.CashClosings.AsNoTracking()
            join e in db.Employees on h.EmployeeID equals e.EmployeeID
            join b in db.CashBoxes on h.CashBoxID equals b.CashBoxID
            select new DocFlat
            {
                Id = h.ClosingID, Number = h.ClosingNumber, Date = h.ClosingDate, Kind = h.Destination, Amount = h.CountedAmount,
                Paid = h.ExpectedBalance, Remaining = h.Difference, BoxID = h.CashBoxID, Box = b.BoxName, BoxEn = b.BoxNameEn,
                Text = h.Notes, Employee = e.EmployeeName,
                // every member is set, so that a filter or a search on one this kind has not translates to SQL
                PartyID = null, Party = "", PartyEn = null, KindText = null, KindTextEn = null, Status = "", WarehouseID = null, Warehouse = null, WarehouseEn = null, ToWarehouseID = null, ToWarehouse = null, ToWarehouseEn = null, MethodID = null, Ref = null,
            },
        _ => throw new ArgumentOutOfRangeException(nameof(kind), kind, null),
    };

    // ------------------------------------------------------------------ filters

    /// <summary>The advanced filters of a kind: its party, the warehouse (only with ALL_WAREHOUSES), the box, the payment method or
    /// the kind of operation, the amount from / to.</summary>
    public async Task<List<ListFilter>> FiltersAsync(string kind, bool english, int? onlyWarehouse)
    {
        var spec = DocumentKinds.Of(kind);
        await using var db = await factory.CreateDbContextAsync();
        static List<(string, string)> Choices<T>(IEnumerable<T> rows, Func<T, string> key, Func<T, string> text) =>
            rows.Select(r => (key(r), text(r))).OrderBy(x => x.Item2).ToList();
        static string Id(int v) => v.ToString(System.Globalization.CultureInfo.InvariantCulture);
        var list = new List<ListFilter>();
        switch (spec.PartyKind)
        {
            case "customer":
                list.Add(new("party", "العميل", FilterKind.Choice, Choices(await db.Customers.AsNoTracking().Where(c => c.IsActive).ToListAsync(),
                    c => Id(c.CustomerID), c => SalesService.Name(c.CustomerName, c.CustomerNameEn, english))));
                break;
            case "supplier":
                list.Add(new("party", "المورد", FilterKind.Choice, Choices(await db.Suppliers.AsNoTracking().Where(c => c.IsActive).ToListAsync(),
                    c => Id(c.SupplierID), c => SalesService.Name(c.SupplierName, c.SupplierNameEn, english))));
                break;
            case "stockparty":
                list.Add(new("party", "الجهة", FilterKind.Choice, Choices(await db.StockParties.AsNoTracking().Where(c => c.IsActive).ToListAsync(),
                    c => Id(c.StockPartyID), c => SalesService.Name(c.PartyName, c.PartyNameEn, english))));
                break;
            case "bank":
                list.Add(new("party", "البنك", FilterKind.Choice, Choices(await db.Banks.AsNoTracking().ToListAsync(),
                    c => Id(c.BankID), c => SalesService.Name(c.BankName, c.BankNameEn, english))));
                break;
        }
        bool hasWarehouse = spec.Columns.Any(c => c.Key == "warehouse");
        if (hasWarehouse && onlyWarehouse is null)
        {
            list.Add(new("warehouse", "المخزن", FilterKind.Choice, Choices(await db.Warehouses.AsNoTracking().ToListAsync(),
                w => Id(w.WarehouseID), w => SalesService.Name(w.WarehouseName, w.WarehouseNameEn, english))));
        }
        if (spec.Columns.Any(c => c.Key == "box"))
        {
            list.Add(new("box", "الصندوق", FilterKind.Choice, Choices(await db.CashBoxes.AsNoTracking().ToListAsync(),
                b => Id(b.CashBoxID), b => SalesService.Name(b.BoxName, b.BoxNameEn, english))));
        }
        if (kind is DocumentKinds.Payments or DocumentKinds.SupplierPayments or DocumentKinds.Purchases)
        {
            list.Add(new("method", "طريقة الدفع", FilterKind.Choice, Choices(await db.PaymentMethods.AsNoTracking().ToListAsync(),
                m => Id(m.PaymentMethodID), m => SalesService.Name(m.MethodName, m.MethodNameEn, english))));
        }
        if (kind == DocumentKinds.Journal)
        {
            list.Add(new("kind", "نوع العملية", FilterKind.Choice, Choices(await db.JournalSourceTypes.AsNoTracking().ToListAsync(),
                t => t.SourceType, t => SalesService.Name(t.TypeName, t.TypeNameEn, english))));
        }
        if (kind == DocumentKinds.BankTx)
        {
            list.Add(new("kind", "النوع", FilterKind.Choice, TreasuryService.BankTxTypes.Select(t => (t, TreasuryService.BankTxTypeName(t))).ToList()));
        }
        if (spec.Columns.Any(c => c.Key == "amount"))
        {
            list.Add(new("amountFrom", "المبلغ من", FilterKind.AmountFrom));
            list.Add(new("amountTo", "المبلغ إلى", FilterKind.AmountTo));
        }
        return list;
    }

    /// <summary>The documents of the period, the scope and the filters, before the tab.</summary>
    private static IQueryable<DocFlat> Filtered(RetailDbContext db, DocKindSpec spec, ListQuery q, DateTime fiscalStart, int? onlyWarehouse,
                                                DateTime today)
    {
        var x = Base(db, spec.Key);
        if (spec.ShowPeriod && Periods.Range(q.Period, today, fiscalStart, q.From, q.To) is { } r)
        {
            var start = r.From;
            var end = r.To.AddDays(1);
            x = x.Where(i => i.Date >= start && i.Date < end);
        }
        if (spec.Scoped && onlyWarehouse is { } ow)
        {
            x = x.Where(i => i.WarehouseID == ow || i.ToWarehouseID == ow);
        }
        string s = q.Search.Trim();
        if (s.Length > 0)
        {
            x = x.Where(i => i.Number.Contains(s) || i.Party.Contains(s) || (i.PartyEn != null && i.PartyEn.Contains(s)) ||
                             (i.Ref != null && i.Ref.Contains(s)) || (i.Text != null && i.Text.Contains(s)));
        }
        if (q.FilterInt("party") is { } party)
        {
            x = x.Where(i => i.PartyID == party);
        }
        if (!(spec.Scoped && onlyWarehouse is not null) && q.FilterInt("warehouse") is { } wh)
        {
            x = x.Where(i => i.WarehouseID == wh || i.ToWarehouseID == wh);
        }
        if (q.FilterInt("box") is { } box)
        {
            x = x.Where(i => i.BoxID == box || (spec.Key == DocumentKinds.CashVouchers && i.ToWarehouseID == box));
        }
        if (q.FilterInt("method") is { } method)
        {
            x = x.Where(i => i.MethodID == method);
        }
        if (q.Filter("kind") is { } k)
        {
            x = x.Where(i => i.Kind == k);
        }
        if (q.FilterAmount("amountFrom") is { } lo)
        {
            double v = (double)lo;
            x = x.Where(i => (double)i.Amount >= v);
        }
        if (q.FilterAmount("amountTo") is { } hi)
        {
            double v = (double)hi;
            x = x.Where(i => (double)i.Amount <= v);
        }
        return x;
    }

    private static IQueryable<DocFlat> Tab(DocKindSpec spec, IQueryable<DocFlat> x, string tab) =>
        spec.Tabs.FirstOrDefault(t => t.Key == tab)?.Where is { } w ? x.Where(w) : x;

    /// <summary>The sort (the money columns as numbers on every database); newest first by default.</summary>
    private static IOrderedQueryable<DocFlat> Sort(IQueryable<DocFlat> x, string by, bool desc)
    {
        IOrderedQueryable<DocFlat> o = by switch
        {
            "number" => desc ? x.OrderByDescending(i => i.Number) : x.OrderBy(i => i.Number),
            "party" => desc ? x.OrderByDescending(i => i.Party) : x.OrderBy(i => i.Party),
            "kind" => desc ? x.OrderByDescending(i => i.KindText ?? i.Kind) : x.OrderBy(i => i.KindText ?? i.Kind),
            "status" => desc ? x.OrderByDescending(i => i.Status) : x.OrderBy(i => i.Status),
            "amount" => desc ? x.OrderByDescending(i => (double)i.Amount) : x.OrderBy(i => (double)i.Amount),
            "paid" => desc ? x.OrderByDescending(i => (double)i.Paid) : x.OrderBy(i => (double)i.Paid),
            "remaining" => desc ? x.OrderByDescending(i => (double)i.Remaining) : x.OrderBy(i => (double)i.Remaining),
            "warehouse" => desc ? x.OrderByDescending(i => i.Warehouse) : x.OrderBy(i => i.Warehouse),
            "to" => desc ? x.OrderByDescending(i => i.ToWarehouse) : x.OrderBy(i => i.ToWarehouse),
            "box" => desc ? x.OrderByDescending(i => i.Box) : x.OrderBy(i => i.Box),
            "ref" => desc ? x.OrderByDescending(i => i.Ref) : x.OrderBy(i => i.Ref),
            "text" => desc ? x.OrderByDescending(i => i.Text) : x.OrderBy(i => i.Text),
            "employee" => desc ? x.OrderByDescending(i => i.Employee) : x.OrderBy(i => i.Employee),
            "date" => desc ? x.OrderByDescending(i => i.Date) : x.OrderBy(i => i.Date),
            _ => x.OrderByDescending(i => i.Date),
        };
        return desc || by is "" ? o.ThenByDescending(i => i.Id) : o.ThenBy(i => i.Id);
    }

    /// <summary>A page of a document list with the total count, the totals of the money columns, the tab counts and the cards.</summary>
    public async Task<ListResult<DocListRow>> PageAsync(string kind, ListQuery q, bool english, int? onlyWarehouse, DateTime fiscalStart,
                                                        DateTime? today = null)
    {
        var spec = DocumentKinds.Of(kind);
        await using var db = await factory.CreateDbContextAsync();
        var filtered = Filtered(db, spec, q, fiscalStart, onlyWarehouse, (today ?? DateTime.Today).Date);
        var all = await filtered.ToListAsync();
        var tabs = spec.Tabs.Select(t => new ListTab(t.Key, t.Caption, t.Where is null ? all.Count : all.Count(t.Where.Compile()))).ToList();
        var tabSpec = spec.Tabs.FirstOrDefault(t => t.Key == q.Tab);
        var inTab = tabSpec?.Where is { } w ? all.Where(w.Compile()).ToList() : all;
        var totals = spec.Columns.Where(c => c.Total).ToDictionary(c => c.Key, c => inTab.Sum(i => Money(i, c.Key)));
        var kpis = spec.Kpis.Select(k => new ListKpi(k.Key, k.Caption, k.Value(all), k.Kind, k.Tab)).ToList();
        var page = await Sort(Tab(spec, filtered, q.Tab), q.SortBy, q.Descending).Skip(q.Skip).Take(q.Take).ToListAsync();
        return new ListResult<DocListRow>(page.Select(i => Row(i, english)).ToList(), inTab.Count, totals, tabs, kpis);
    }

    private static decimal Money(DocFlat i, string key) => key switch
    {
        "amount" => i.Amount,
        "paid" => i.Paid,
        "remaining" => i.Remaining,
        _ => 0,
    };

    /// <summary>Every row of the list in its order (the export and the selection of all), at most max.</summary>
    public async Task<List<DocListRow>> AllAsync(string kind, ListQuery q, bool english, int? onlyWarehouse, DateTime fiscalStart,
                                                 int max = 10000, DateTime? today = null)
    {
        var spec = DocumentKinds.Of(kind);
        await using var db = await factory.CreateDbContextAsync();
        var x = Sort(Tab(spec, Filtered(db, spec, q, fiscalStart, onlyWarehouse, (today ?? DateTime.Today).Date), q.Tab), q.SortBy, q.Descending);
        return (await x.Take(max).ToListAsync()).Select(i => Row(i, english)).ToList();
    }

    /// <summary>The document before and after one in the list as the user left it (docs/89 4.3).</summary>
    public async Task<(int? Previous, int? Next, int Position, int Count)> NeighboursAsync(string kind, ListQuery q, int id, int? onlyWarehouse,
                                                                                         DateTime fiscalStart, DateTime? today = null)
    {
        var spec = DocumentKinds.Of(kind);
        await using var db = await factory.CreateDbContextAsync();
        var ids = await Sort(Tab(spec, Filtered(db, spec, q, fiscalStart, onlyWarehouse, (today ?? DateTime.Today).Date), q.Tab), q.SortBy, q.Descending)
            .Select(i => i.Id).Take(20000).ToListAsync();
        int at = ids.IndexOf(id);
        if (at < 0)
        {
            return (null, null, 0, ids.Count);
        }
        return (at > 0 ? ids[at - 1] : null, at < ids.Count - 1 ? ids[at + 1] : null, at + 1, ids.Count);
    }

    /// <summary>False when the user sees one warehouse (docs/92) and a document of a warehouse kind is of another: the page says
    /// "not found", as the list does not show it.</summary>
    public async Task<bool> VisibleAsync(string kind, int id, int? onlyWarehouse)
    {
        var spec = DocumentKinds.Of(kind);
        if (!spec.Scoped || onlyWarehouse is not { } only)
        {
            return true;
        }
        await using var db = await factory.CreateDbContextAsync();
        return await Base(db, kind).AnyAsync(i => i.Id == id && (i.WarehouseID == only || i.ToWarehouseID == only));
    }

    private static DocListRow Row(DocFlat i, bool english) =>
        new(i.Id, i.Number, i.Date, SalesService.Name(i.Party, i.PartyEn, english),
            i.Kind, i.KindText is null ? null : SalesService.Name(i.KindText, i.KindTextEn, english), i.Status, i.Amount, i.Paid, i.Remaining,
            i.Warehouse is null ? null : SalesService.Name(i.Warehouse, i.WarehouseEn, english),
            i.ToWarehouse is null ? null : SalesService.Name(i.ToWarehouse, i.ToWarehouseEn, english),
            i.Box is null ? null : SalesService.Name(i.Box, i.BoxEn, english), i.Ref, i.Text, i.Employee);

    /// <summary>The value of a column of a row for the export (numbers and dates as such).</summary>
    public static object? Cell(DocListRow r, string column) => column switch
    {
        "number" => r.Number,
        "date" => r.Date,
        "party" => r.Party,
        "kind" => r.KindText ?? r.Kind,
        "status" => r.Status,
        "amount" => r.Amount,
        "paid" => r.Paid,
        "remaining" => r.Remaining,
        "warehouse" => r.Warehouse,
        "to" => r.ToWarehouse,
        "box" => r.Box,
        "ref" => r.Ref,
        "text" => r.Text,
        "employee" => r.Employee,
        _ => null,
    };
}
