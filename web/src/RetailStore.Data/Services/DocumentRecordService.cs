using Microsoft.EntityFrameworkCore;
using RetailStore.Domain.Lists;

namespace RetailStore.Data.Services;

/// <summary>A fact of the head of a document: caption (Arabic), value, whether it is a number, an optional link and whether the value
/// is an Arabic text to translate.</summary>
public sealed record DocFact(string Caption, string Value, bool Number = false, string? Href = null, bool Translate = false);

/// <summary>The lines of a document: their columns, their cells and the link of each line (a product, an account, a document).</summary>
public sealed record DocLineTable(IReadOnlyList<ListColumn> Columns, IReadOnlyList<IReadOnlyList<object?>> Rows, IReadOnlyList<string?> Links);

/// <summary>A total of a document under its lines.</summary>
public sealed record DocTotal(string Caption, decimal Value, bool Grand = false);

/// <summary>A document of phase 8E as its record page shows it (docs/89 4.3, docs/95).</summary>
public sealed record DocRecord(string Kind, int Id, string Number, DateTime Date, string Party, string? PartyHref, string KindCode,
                               string? KindText, string Status, decimal? Amount, List<DocFact> Facts, DocLineTable? Lines, List<DocTotal> Totals,
                               List<RelatedDoc> Related, int? EntryId, int? WarehouseID, int? ToWarehouseID, int? BoxID, int? ToBoxID,
                               string? Notes, int? PartyID);

/// <summary>The record page of every document of phase 8E (docs/95): the head, the facts, the lines and totals, the related documents
/// and the journal entry (after SyncJournal), read from the same tables Access writes.</summary>
public sealed class DocumentRecordService(IDbContextFactory<RetailDbContext> factory)
{
    private static string N(string arabic, string? english, bool en) => SalesService.Name(arabic, english, en);
    private static string M(decimal v) => v.ToString("#,##0.00", System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>The page of a journal source (docs/95: the ledger, the journal and the related documents open the document).</summary>
    public static string? RouteOfSource(string sourceType, int sourceId) => sourceType switch
    {
        "SALE" => "sales/" + sourceId,
        "SALES_RETURN" => "sales-returns/" + sourceId,
        "PURCHASE" => "purchases/" + sourceId,
        "PURCHASE_RETURN" => "purchase-returns/" + sourceId,
        "CUSTOMER_PAYMENT" => "payments/" + sourceId,
        "SUPPLIER_PAYMENT" => "supplier-payments/" + sourceId,
        "CASH_VOUCHER" or "CASH_RECEIVE" => "cash-vouchers/" + sourceId,
        "BANK_TX" => "bank-transactions/" + sourceId,
        "STOCK_TRANSFER" or "STOCK_RECEIVE" => "transfers/" + sourceId,
        "MANUAL" => "manual-entries/" + sourceId,
        "STOCK_COUNT" => "stock-counts/" + sourceId,
        "STOCK_ISSUE" or "STOCK_RECEIPT" => "stock-documents/" + sourceId,
        "DELIVERY_NOTE" or "RECEIPT_NOTE" => "stock-notes/" + sourceId,
        _ => null,
    };

    private static readonly ListColumn[] ProductLineColumns =
    [
        new("product", "الصنف"), new("unit", "الوحدة"), new("qty", "الكمية", ColumnKind.Quantity), new("price", "السعر", ColumnKind.Money),
        new("discount", "الخصم", ColumnKind.Money), new("tax", "الضريبة", ColumnKind.Money), new("total", "الإجمالي", ColumnKind.Money),
    ];

    private static readonly ListColumn[] EntryLineColumns =
    [
        new("account", "الحساب"), new("debit", "مدين", ColumnKind.Money), new("credit", "دائن", ColumnKind.Money),
        new("text", "البيان"), new("center", "مركز التكلفة"),
    ];

    public async Task<DocRecord?> LoadAsync(string kind, int id, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var r = kind switch
        {
            DocumentKinds.Purchases => await PurchaseAsync(db, id, english),
            DocumentKinds.SalesReturns => await SalesReturnAsync(db, id, english),
            DocumentKinds.PurchaseReturns => await PurchaseReturnAsync(db, id, english),
            DocumentKinds.Payments => await CustomerPaymentAsync(db, id, english),
            DocumentKinds.SupplierPayments => await SupplierPaymentAsync(db, id, english),
            DocumentKinds.CashVouchers or DocumentKinds.CashTransfers => await CashVoucherAsync(db, id, english),
            DocumentKinds.BankTx => await BankTxAsync(db, id, english),
            DocumentKinds.Transfers => await TransferAsync(db, id, english),
            DocumentKinds.Journal => await JournalAsync(db, id, english),
            DocumentKinds.ManualEntries => await ManualAsync(db, id, english),
            DocumentKinds.CashClosings => await ClosingAsync(db, id, english),
            DocumentKinds.StockCounts => await StockCountAsync(db, id, english),
            DocumentKinds.StockDocs => await StockDocAsync(db, id, english),
            DocumentKinds.StockNotes => await StockNoteAsync(db, id, english),
            _ => null,
        };
        if (r is null)
        {
            return null;
        }
        string? source = kind switch
        {
            DocumentKinds.StockDocs => r.KindCode == "ISSUE" ? "STOCK_ISSUE" : "STOCK_RECEIPT",       // two journal sources each
            DocumentKinds.StockNotes => r.KindCode == "DELIVERY" ? "DELIVERY_NOTE" : "RECEIPT_NOTE",
            _ => DocumentKinds.Of(kind == DocumentKinds.CashTransfers ? DocumentKinds.CashVouchers : kind).JournalSource,
        };
        if (source is not null && r.EntryId is null)
        {
            r = r with
            {
                EntryId = await db.JournalEntries.AsNoTracking().Where(j => j.SourceType == source && j.SourceID == id)
                    .Select(j => (int?)j.EntryID).FirstOrDefaultAsync(),
            };
        }
        return r;
    }

    private static async Task<Dictionary<int, (string Code, string Name)>> ProductsAsync(RetailDbContext db, IEnumerable<int> ids, bool en)
    {
        var list = ids.Distinct().ToList();
        return (await db.Products.AsNoTracking().Where(p => list.Contains(p.ProductID))
                .Select(p => new { p.ProductID, p.ProductCode, p.ProductName, p.ProductNameEn }).ToListAsync())
            .ToDictionary(p => p.ProductID, p => (p.ProductCode, N(p.ProductName, p.ProductNameEn, en)));
    }

    private static async Task<Dictionary<int, string>> UnitsAsync(RetailDbContext db, bool en) =>
        (await db.Units.AsNoTracking().ToListAsync()).ToDictionary(u => u.UnitID, u => N(u.UnitName, u.UnitNameEn, en));

    private static async Task<string> ProductUnitAsync(RetailDbContext db, Dictionary<int, string> units, int productId, int? unitId)
    {
        if (unitId is { } u && units.TryGetValue(u, out var name))
        {
            return name;
        }
        int? baseUnit = await db.Products.AsNoTracking().Where(p => p.ProductID == productId).Select(p => p.UnitID).FirstOrDefaultAsync();
        return baseUnit is { } b && units.TryGetValue(b, out var n) ? n : "";
    }

    private static async Task<DocLineTable> ProductLinesAsync(RetailDbContext db, bool en,
        IEnumerable<(int ProductID, int? UnitID, decimal Qty, decimal Price, decimal Discount, decimal Tax, decimal Total)> lines)
    {
        var all = lines.ToList();
        var products = await ProductsAsync(db, all.Select(l => l.ProductID), en);
        var units = await UnitsAsync(db, en);
        var rows = new List<IReadOnlyList<object?>>();
        var links = new List<string?>();
        foreach (var l in all)
        {
            var p = products.TryGetValue(l.ProductID, out var x) ? x : ("", "");
            rows.Add([p.Item2 + " (" + p.Item1 + ")", await ProductUnitAsync(db, units, l.ProductID, l.UnitID), l.Qty, l.Price, l.Discount, l.Tax, l.Total]);
            links.Add("products/" + l.ProductID);
        }
        return new DocLineTable(ProductLineColumns, rows, links);
    }

    private static async Task<(string? Name, string? Box)> PlaceAsync(RetailDbContext db, int? warehouseId, int? boxId, bool en)
    {
        string? w = null, b = null;
        if (warehouseId is { } wid)
        {
            var x = await db.Warehouses.AsNoTracking().FirstOrDefaultAsync(r => r.WarehouseID == wid);
            w = x is null ? null : N(x.WarehouseName, x.WarehouseNameEn, en);
        }
        if (boxId is { } bid)
        {
            var x = await db.CashBoxes.AsNoTracking().FirstOrDefaultAsync(r => r.CashBoxID == bid);
            b = x is null ? null : N(x.BoxName, x.BoxNameEn, en);
        }
        return (w, b);
    }

    private static async Task<string?> MethodAsync(RetailDbContext db, int? methodId, bool en)
    {
        if (methodId is not { } m)
        {
            return null;
        }
        var x = await db.PaymentMethods.AsNoTracking().FirstOrDefaultAsync(r => r.PaymentMethodID == m);
        return x is null ? null : N(x.MethodName, x.MethodNameEn, en);
    }

    private static async Task<string> EmployeeAsync(RetailDbContext db, int employeeId) =>
        await db.Employees.AsNoTracking().Where(e => e.EmployeeID == employeeId).Select(e => e.EmployeeName).FirstOrDefaultAsync() ?? "";

    // ------------------------------------------------------------------ purchases and returns

    private static async Task<DocRecord?> PurchaseAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.PurchaseInvoices.AsNoTracking().FirstOrDefaultAsync(x => x.PurchaseInvoiceID == id);
        if (h is null)
        {
            return null;
        }
        var s = await db.Suppliers.AsNoTracking().FirstAsync(x => x.SupplierID == h.SupplierID);
        var lines = await db.PurchaseInvoiceDetails.AsNoTracking().Where(d => d.PurchaseInvoiceID == id).OrderBy(d => d.LineNumber).ToListAsync();
        var (w, b) = await PlaceAsync(db, h.WarehouseID, h.CashBoxID, en);
        var facts = new List<DocFact> { new("نوع الدفع", h.PaymentType == "CREDIT" ? "آجل" : "نقدي", Translate: true) };
        if (await MethodAsync(db, h.PaymentMethodID, en) is { } m)
        {
            facts.Add(new("طريقة الدفع", m));
        }
        if (!string.IsNullOrEmpty(h.SupplierInvoiceNo))
        {
            facts.Add(new("رقم فاتورة المورد", h.SupplierInvoiceNo, true));
        }
        if (w is not null)
        {
            facts.Add(new("المخزن", w));
        }
        if (b is not null)
        {
            facts.Add(new("الصندوق", b));
        }
        if (h.DueDate is { } due && h.RemainingAmount != 0)
        {
            facts.Add(new("تاريخ الاستحقاق", due.ToString("yyyy-MM-dd"), true));
        }
        if (!string.IsNullOrEmpty(h.CurrencyCode))
        {
            facts.Add(new("العملة", h.CurrencyCode + " " + M(h.ForeignAmount) + " @ " + h.ExchangeRate.ToString("0.####", System.Globalization.CultureInfo.InvariantCulture), true));
        }
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        var related = new List<RelatedDoc>();
        related.AddRange((await db.SupplierPayments.AsNoTracking().Where(x => x.PurchaseInvoiceID == id).ToListAsync())
            .Select(x => new RelatedDoc("سند صرف", x.PaymentID, x.PaymentNumber, x.PaymentDate, x.Amount, null, "supplier-payments/" + x.PaymentID)));
        related.AddRange((await db.PurchaseReturns.AsNoTracking().Where(x => x.PurchaseInvoiceID == id).ToListAsync())
            .Select(x => new RelatedDoc("مرتجع مشتريات", x.PurchaseReturnID, x.ReturnNumber, x.ReturnDate, x.TotalAmount, null, "purchase-returns/" + x.PurchaseReturnID)));
        related.AddRange((await db.StockNotes.AsNoTracking().Where(x => x.PurchaseInvoiceID == id).ToListAsync())
            .Select(x => new RelatedDoc("إذن استلام", x.StockNoteID, x.NoteNumber, x.NoteDate, null, x.Status, "stock-notes/" + x.StockNoteID)));
        var totals = new List<DocTotal>
        {
            new("الإجمالي قبل الخصم", h.SubTotal), new("الخصم", h.Discount), new("قبل الضريبة", h.TaxableAmount), new("ضريبة القيمة المضافة", h.Tax),
            new("الإجمالي", h.TotalAmount, true), new("المدفوع", h.PaidAmount), new("المتبقي", h.RemainingAmount),
        };
        return new DocRecord(DocumentKinds.Purchases, id, h.InvoiceNumber, h.InvoiceDate, N(s.SupplierName, s.SupplierNameEn, en),
            "suppliers/" + h.SupplierID, h.PaymentType, null, h.RemainingAmount > 0 ? (h.PaidAmount > 0 ? "PARTIAL" : "UNPAID") : "PAID",
            h.TotalAmount, facts,
            await ProductLinesAsync(db, en, lines.Select(l => (l.ProductID, l.UnitID, l.Quantity, l.UnitCost, l.Discount, l.Tax, l.LineTotal))),
            totals, related.OrderBy(r => r.Date).ToList(), null, h.WarehouseID, null, h.CashBoxID, null, h.Notes, h.SupplierID);
    }

    private static async Task<DocRecord?> SalesReturnAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.SalesReturns.AsNoTracking().FirstOrDefaultAsync(x => x.SalesReturnID == id);
        if (h is null)
        {
            return null;
        }
        var c = await db.Customers.AsNoTracking().FirstAsync(x => x.CustomerID == h.CustomerID);
        var inv = await db.SalesInvoices.AsNoTracking().Where(x => x.SalesInvoiceID == h.SalesInvoiceID)
            .Select(x => new { x.InvoiceNumber, x.InvoiceDate, x.TotalAmount, x.ZatcaStatus }).FirstOrDefaultAsync();
        var lines = await db.SalesReturnDetails.AsNoTracking().Where(d => d.SalesReturnID == id).OrderBy(d => d.ReturnDetailID).ToListAsync();
        var (w, b) = await PlaceAsync(db, h.WarehouseID, h.CashBoxID, en);
        var facts = new List<DocFact>
        {
            new("رقم الفاتورة", inv?.InvoiceNumber ?? "", true, "sales/" + h.SalesInvoiceID),
            new("طريقة رد المبلغ", DocumentKinds.KindName(DocumentKinds.SalesReturns, h.RefundType), Translate: true),
        };
        if (await MethodAsync(db, h.PaymentMethodID, en) is { } m)
        {
            facts.Add(new("طريقة الدفع", m));
        }
        if (w is not null)
        {
            facts.Add(new("المخزن", w));
        }
        if (b is not null)
        {
            facts.Add(new("الصندوق", b));
        }
        if (!string.IsNullOrEmpty(h.Reason))
        {
            facts.Add(new("السبب", h.Reason));
        }
        facts.Add(new("الفاتورة الإلكترونية", DocumentKinds.StatusName(DocumentKinds.SalesReturns, h.ZatcaStatus), Translate: true));
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        var related = new List<RelatedDoc>();
        if (inv is not null)
        {
            related.Add(new RelatedDoc("فاتورة بيع", h.SalesInvoiceID, inv.InvoiceNumber, inv.InvoiceDate, inv.TotalAmount, inv.ZatcaStatus, "sales/" + h.SalesInvoiceID));
        }
        related.AddRange((await db.SalesReturns.AsNoTracking().Where(x => x.SalesInvoiceID == h.SalesInvoiceID && x.SalesReturnID != id).ToListAsync())
            .Select(x => new RelatedDoc("مرتجع مبيعات", x.SalesReturnID, x.ReturnNumber, x.ReturnDate, x.TotalAmount, x.ZatcaStatus, "sales-returns/" + x.SalesReturnID)));
        var totals = new List<DocTotal>
        {
            new("الإجمالي قبل الخصم", h.SubTotal), new("الخصم", h.Discount), new("قبل الضريبة", h.TaxableAmount), new("ضريبة القيمة المضافة", h.Tax),
            new("الإجمالي", h.TotalAmount, true), new("المردود", h.RefundedAmount),
        };
        return new DocRecord(DocumentKinds.SalesReturns, id, h.ReturnNumber, h.ReturnDate, N(c.CustomerName, c.CustomerNameEn, en),
            "customers/" + h.CustomerID, h.RefundType, null, h.ZatcaStatus, h.TotalAmount, facts,
            await ProductLinesAsync(db, en, lines.Select(l => (l.ProductID, l.UnitID, l.Quantity, l.UnitPrice, l.Discount, l.Tax, l.LineTotal))),
            totals, related.OrderBy(r => r.Date).ToList(), null, h.WarehouseID, null, h.CashBoxID, null, h.Notes, h.CustomerID);
    }

    private static async Task<DocRecord?> PurchaseReturnAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.PurchaseReturns.AsNoTracking().FirstOrDefaultAsync(x => x.PurchaseReturnID == id);
        if (h is null)
        {
            return null;
        }
        var s = await db.Suppliers.AsNoTracking().FirstAsync(x => x.SupplierID == h.SupplierID);
        var inv = await db.PurchaseInvoices.AsNoTracking().Where(x => x.PurchaseInvoiceID == h.PurchaseInvoiceID)
            .Select(x => new { x.InvoiceNumber, x.InvoiceDate, x.TotalAmount }).FirstOrDefaultAsync();
        var lines = await db.PurchaseReturnDetails.AsNoTracking().Where(d => d.PurchaseReturnID == id).OrderBy(d => d.PurchaseReturnDetailID).ToListAsync();
        var (w, b) = await PlaceAsync(db, h.WarehouseID, h.CashBoxID, en);
        var facts = new List<DocFact>
        {
            new("رقم الفاتورة", inv?.InvoiceNumber ?? "", true, "purchases/" + h.PurchaseInvoiceID),
            new("طريقة الاسترداد", DocumentKinds.KindName(DocumentKinds.PurchaseReturns, h.RefundType), Translate: true),
        };
        if (w is not null)
        {
            facts.Add(new("المخزن", w));
        }
        if (b is not null)
        {
            facts.Add(new("الصندوق", b));
        }
        if (!string.IsNullOrEmpty(h.Reason))
        {
            facts.Add(new("السبب", h.Reason));
        }
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        var related = new List<RelatedDoc>();
        if (inv is not null)
        {
            related.Add(new RelatedDoc("فاتورة شراء", h.PurchaseInvoiceID, inv.InvoiceNumber, inv.InvoiceDate, inv.TotalAmount, null, "purchases/" + h.PurchaseInvoiceID));
        }
        var totals = new List<DocTotal>
        {
            new("الإجمالي قبل الخصم", h.SubTotal), new("الخصم", h.Discount), new("قبل الضريبة", h.TaxableAmount), new("ضريبة القيمة المضافة", h.Tax),
            new("الإجمالي", h.TotalAmount, true), new("المسترد", h.RefundedAmount),
        };
        return new DocRecord(DocumentKinds.PurchaseReturns, id, h.ReturnNumber, h.ReturnDate, N(s.SupplierName, s.SupplierNameEn, en),
            "suppliers/" + h.SupplierID, h.RefundType, null, "", h.TotalAmount, facts,
            await ProductLinesAsync(db, en, lines.Select(l => (l.ProductID, l.UnitID, l.Quantity, l.UnitCost, l.Discount, l.Tax, l.LineTotal))),
            totals, related, null, h.WarehouseID, null, h.CashBoxID, null, h.Notes, h.SupplierID);
    }

    // ------------------------------------------------------------------ receipts and payments

    private static async Task<DocRecord?> CustomerPaymentAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.CustomerPayments.AsNoTracking().FirstOrDefaultAsync(x => x.PaymentID == id);
        if (h is null)
        {
            return null;
        }
        var c = await db.Customers.AsNoTracking().FirstAsync(x => x.CustomerID == h.CustomerID);
        var (_, b) = await PlaceAsync(db, null, h.CashBoxID, en);
        var method = await MethodAsync(db, h.PaymentMethodID, en);
        var facts = new List<DocFact> { new("طريقة الدفع", method ?? "") };
        var related = new List<RelatedDoc>();
        if (h.SalesInvoiceID is { } inv)
        {
            var i = await db.SalesInvoices.AsNoTracking().FirstOrDefaultAsync(x => x.SalesInvoiceID == inv);
            if (i is not null)
            {
                facts.Add(new("رقم الفاتورة", i.InvoiceNumber, true, "sales/" + inv));
                related.Add(new RelatedDoc("فاتورة بيع", inv, i.InvoiceNumber, i.InvoiceDate, i.TotalAmount, i.ZatcaStatus, "sales/" + inv));
            }
        }
        if (b is not null)
        {
            facts.Add(new("الصندوق", b));
        }
        if (!string.IsNullOrEmpty(h.CurrencyCode))
        {
            facts.Add(new("العملة", h.CurrencyCode + " " + M(h.ForeignAmount), true));
        }
        facts.Add(new("رصيد العميل الآن", M(c.CurrentBalance), true));
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        return new DocRecord(DocumentKinds.Payments, id, h.PaymentNumber, h.PaymentDate, N(c.CustomerName, c.CustomerNameEn, en),
            "customers/" + h.CustomerID, h.PaymentMethodID.ToString(), method, "", h.Amount, facts, null, [new("المبلغ", h.Amount, true)],
            related, null, null, null, h.CashBoxID, null, h.Notes, h.CustomerID);
    }

    private static async Task<DocRecord?> SupplierPaymentAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.SupplierPayments.AsNoTracking().FirstOrDefaultAsync(x => x.PaymentID == id);
        if (h is null)
        {
            return null;
        }
        var s = await db.Suppliers.AsNoTracking().FirstAsync(x => x.SupplierID == h.SupplierID);
        var (_, b) = await PlaceAsync(db, null, h.CashBoxID, en);
        var method = await MethodAsync(db, h.PaymentMethodID, en);
        var facts = new List<DocFact> { new("طريقة الدفع", method ?? "") };
        var related = new List<RelatedDoc>();
        if (h.PurchaseInvoiceID is { } inv)
        {
            var i = await db.PurchaseInvoices.AsNoTracking().FirstOrDefaultAsync(x => x.PurchaseInvoiceID == inv);
            if (i is not null)
            {
                facts.Add(new("رقم الفاتورة", i.InvoiceNumber, true, "purchases/" + inv));
                related.Add(new RelatedDoc("فاتورة شراء", inv, i.InvoiceNumber, i.InvoiceDate, i.TotalAmount, null, "purchases/" + inv));
            }
        }
        if (b is not null)
        {
            facts.Add(new("الصندوق", b));
        }
        if (!string.IsNullOrEmpty(h.CurrencyCode))
        {
            facts.Add(new("العملة", h.CurrencyCode + " " + M(h.ForeignAmount), true));
        }
        facts.Add(new("رصيد المورد الآن", M(s.CurrentBalance), true));
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        return new DocRecord(DocumentKinds.SupplierPayments, id, h.PaymentNumber, h.PaymentDate, N(s.SupplierName, s.SupplierNameEn, en),
            "suppliers/" + h.SupplierID, h.PaymentMethodID.ToString(), method, "", h.Amount, facts, null, [new("المبلغ", h.Amount, true)],
            related, null, null, null, h.CashBoxID, null, h.Notes, h.SupplierID);
    }

    // ------------------------------------------------------------------ treasury

    private static async Task<DocRecord?> CashVoucherAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.CashVouchers.AsNoTracking().FirstOrDefaultAsync(x => x.CashVoucherID == id);
        if (h is null)
        {
            return null;
        }
        var (_, b) = await PlaceAsync(db, null, h.CashBoxID, en);
        var facts = new List<DocFact>
        {
            new("نوع السند", DocumentKinds.KindName(DocumentKinds.CashVouchers, h.VoucherType), Translate: true),
            new("الصندوق", b ?? ""),
        };
        if (h.ToCashBoxID is { } to)
        {
            facts.Add(new("إلى صندوق", (await PlaceAsync(db, null, to, en)).Box ?? ""));
        }
        if (!string.IsNullOrEmpty(h.Category))
        {
            string cat = h.Category switch
            {
                "EXPENSE" => "مصروف", "OWNER" => h.VoucherType == "IN" ? "إيداع من المالك" : "تسوية / مسحوبات المالك",
                "OTHER" => h.VoucherType == "IN" ? "قبض نقدية (إيرادات أخرى)" : "صرف آخر", "ADVANCE" => "سلفة موظف", "COMMISSION" => "عمولة مندوب",
                _ => h.Category,
            };
            facts.Add(new("التصنيف", cat, Translate: true));
        }
        if (h.ExpenseID is { } exp)
        {
            var e = await db.Expenses.AsNoTracking().FirstOrDefaultAsync(x => x.ExpenseID == exp);
            if (e is not null)
            {
                var t = await db.ExpenseTypes.AsNoTracking().FirstOrDefaultAsync(x => x.ExpenseTypeID == e.ExpenseTypeID);
                facts.Add(new("نوع المصروف", t is null ? "" : N(t.ExpenseTypeName, t.ExpenseTypeNameEn, en)));
            }
        }
        if (h.InTransit)
        {
            facts.Add(new("الحالة", "بالطريق", Translate: true));
        }
        else if (h.ReceivedAt is { } at)
        {
            facts.Add(new("استُلم في", at.ToString("yyyy-MM-dd HH:mm"), true));
            if (h.ReceivedByID is { } by)
            {
                facts.Add(new("استلمه", await EmployeeAsync(db, by)));
            }
        }
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        string status = h.InTransit ? "IN_TRANSIT" : h.ReceivedAt != null ? "RECEIVED" : "";
        int? entry = null;
        if (h.ReceivedAt != null)
        {
            // the receipt has its own entry (CASH_RECEIVE); the voucher keeps CASH_VOUCHER
            entry = await db.JournalEntries.AsNoTracking().Where(j => j.SourceType == "CASH_VOUCHER" && j.SourceID == id)
                .Select(j => (int?)j.EntryID).FirstOrDefaultAsync();
        }
        return new DocRecord(DocumentKinds.CashVouchers, id, h.VoucherNumber, h.VoucherDate, h.PartyName ?? "", null, h.VoucherType, null, status,
            h.Amount, facts, null, [new("المبلغ", h.Amount, true)], [], entry, null, null, h.CashBoxID, h.ToCashBoxID, h.Description, null);
    }

    private static async Task<DocRecord?> BankTxAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.BankTransactions.AsNoTracking().FirstOrDefaultAsync(x => x.BankTxID == id);
        if (h is null)
        {
            return null;
        }
        var bank = await db.Banks.AsNoTracking().FirstAsync(x => x.BankID == h.BankID);
        var facts = new List<DocFact> { new("النوع", TreasuryService.BankTxTypeName(h.TxType), Translate: true) };
        if (h.ToBankID is { } tb)
        {
            var t = await db.Banks.AsNoTracking().FirstOrDefaultAsync(x => x.BankID == tb);
            facts.Add(new("إلى بنك", t is null ? "" : N(t.BankName, t.BankNameEn, en)));
        }
        if (h.CashBoxID is { } box)
        {
            facts.Add(new("الصندوق", (await PlaceAsync(db, null, box, en)).Box ?? ""));
        }
        if (h.CounterAccount is { } acc)
        {
            var a = await db.Accounts.AsNoTracking().FirstOrDefaultAsync(x => x.AccountCode == acc);
            facts.Add(new("الحساب المقابل", acc + " - " + (a is null ? "" : N(a.AccountName, a.AccountNameEn, en)), false, "ledger?account=" + acc));
        }
        if (h.FeeAmount != 0)
        {
            facts.Add(new("العمولة", M(h.FeeAmount), true));
            facts.Add(new("ضريبة العمولة", M(h.FeeVAT), true));
        }
        if (!string.IsNullOrEmpty(h.Reference))
        {
            facts.Add(new("المرجع", h.Reference, true));
        }
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        return new DocRecord(DocumentKinds.BankTx, id, h.TxNumber, h.TxDate, N(bank.BankName, bank.BankNameEn, en), null, h.TxType, null, "",
            h.Amount, facts, null, [new("المبلغ", h.Amount, true)], [], null, null, null, h.CashBoxID, null, h.Description, h.BankID);
    }

    private static async Task<DocRecord?> ClosingAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.CashClosings.AsNoTracking().FirstOrDefaultAsync(x => x.ClosingID == id);
        if (h is null)
        {
            return null;
        }
        var (_, b) = await PlaceAsync(db, null, h.CashBoxID, en);
        var facts = new List<DocFact>
        {
            new("الصندوق", b ?? ""),
            new("من", h.PeriodStart is { } ps ? ps.ToString("yyyy-MM-dd HH:mm") : "", true),
            new("الترحيل إلى", DocumentKinds.KindName(DocumentKinds.CashClosings, h.Destination), Translate: true),
        };
        if (h.ToCashBoxID is { } to)
        {
            facts.Add(new("إلى صندوق", (await PlaceAsync(db, null, to, en)).Box ?? ""));
        }
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        var totals = new List<DocTotal>
        {
            new("رصيد أول المدة", h.OpeningBalance), new("المقبوض", h.CashIn), new("المصروف", h.CashOut), new("الرصيد الدفتري", h.ExpectedBalance),
            new("النقدية الفعلية", h.CountedAmount, true), new("الفرق", h.Difference), new("المحوَّل", h.TransferAmount), new("المتبقي في الصندوق", h.KeptAmount),
        };
        var related = (await db.CashVouchers.AsNoTracking().Where(v => v.ClosingID == id).ToListAsync())
            .Select(v => new RelatedDoc(DocumentKinds.KindName(DocumentKinds.CashVouchers, v.VoucherType), v.CashVoucherID, v.VoucherNumber, v.VoucherDate,
                                        v.Amount, v.InTransit ? "IN_TRANSIT" : null, "cash-vouchers/" + v.CashVoucherID)).ToList();
        string status = h.Difference < 0 ? "SHORT" : h.Difference > 0 ? "OVER" : "";
        return new DocRecord(DocumentKinds.CashClosings, id, h.ClosingNumber, h.ClosingDate, "", null, h.Destination, null, status, h.CountedAmount,
            facts, null, totals, related, null, null, null, h.CashBoxID, h.ToCashBoxID, h.Notes, null);
    }

    // ------------------------------------------------------------------ stock transfers

    private static async Task<DocRecord?> TransferAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.StockTransfers.AsNoTracking().FirstOrDefaultAsync(x => x.StockTransferID == id);
        if (h is null)
        {
            return null;
        }
        var from = (await PlaceAsync(db, h.FromWarehouseID, null, en)).Name ?? "";
        var to = (await PlaceAsync(db, h.ToWarehouseID, null, en)).Name ?? "";
        var lines = await db.StockTransferLines.AsNoTracking().Where(l => l.StockTransferID == id).OrderBy(l => l.StockTransferLineID).ToListAsync();
        var products = await ProductsAsync(db, lines.Select(l => l.ProductID), en);
        var units = await UnitsAsync(db, en);
        var rows = new List<IReadOnlyList<object?>>();
        foreach (var l in lines)
        {
            var p = products.TryGetValue(l.ProductID, out var x) ? x : ("", "");
            rows.Add([p.Item2 + " (" + p.Item1 + ")", await ProductUnitAsync(db, units, l.ProductID, null), l.Quantity, l.UnitCost, l.Quantity * l.UnitCost]);
        }
        var cols = new ListColumn[]
        {
            new("product", "الصنف"), new("unit", "الوحدة"), new("qty", "الكمية", ColumnKind.Quantity),
            new("cost", "التكلفة", ColumnKind.Money, Sensitive: true), new("value", "القيمة", ColumnKind.Money, Sensitive: true),
        };
        var facts = new List<DocFact>
        {
            new("من مخزن", from), new("إلى مخزن", to),
            new("الحالة", DocumentKinds.StatusName(DocumentKinds.Transfers, h.Status), Translate: true),
        };
        if (h.ReceivedAt is { } at)
        {
            facts.Add(new("استُلم في", at.ToString("yyyy-MM-dd HH:mm"), true));
            if (h.ReceivedByID is { } by)
            {
                facts.Add(new("استلمه", await EmployeeAsync(db, by)));
            }
        }
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        return new DocRecord(DocumentKinds.Transfers, id, h.TransferNumber, h.TransferDate, "", null, "", null, h.Status, null, facts,
            new DocLineTable(cols, rows, lines.Select(l => (string?)("products/" + l.ProductID)).ToList()),
            [new("عدد الأصناف", lines.Count), new("إجمالي الكمية", lines.Sum(l => l.Quantity)), new("القيمة", lines.Sum(l => l.Quantity * l.UnitCost), true)],
            [], null, h.FromWarehouseID, h.ToWarehouseID, null, null, h.Notes, null);
    }

    // ------------------------------------------------------------------ the stock documents of 8F-2 (docs/97)

    private static string Q(decimal v) => v.ToString("0.####", System.Globalization.CultureInfo.InvariantCulture);

    private static async Task<DocRecord?> StockCountAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.StockCounts.AsNoTracking().FirstOrDefaultAsync(x => x.StockCountID == id);
        if (h is null)
        {
            return null;
        }
        var lines = await (from d in db.StockCountDetails.AsNoTracking()
                           join p in db.Products on d.ProductID equals p.ProductID
                           where d.StockCountID == id
                           select new { d, p.ProductCode, p.ProductName, p.ProductNameEn }).ToListAsync();
        lines = lines.OrderBy(l => N(l.ProductName, l.ProductNameEn, en), StringComparer.Ordinal).ToList();
        var cols = new ListColumn[]
        {
            new("product", "الصنف"), new("system", "الكمية المسجلة", ColumnKind.Quantity), new("actual", "الكمية الفعلية", ColumnKind.Quantity),
            new("diff", "الفرق", ColumnKind.Quantity), new("cost", "التكلفة", ColumnKind.Money, Sensitive: true),
            new("value", "قيمة الفرق", ColumnKind.Money, Sensitive: true),
        };
        var rows = lines.Select(l => (IReadOnlyList<object?>)[N(l.ProductName, l.ProductNameEn, en) + " (" + l.ProductCode + ")", l.d.SystemQuantity,
                                                              l.d.ActualQuantity, l.d.Difference, l.d.UnitCost, l.d.DifferenceValue]).ToList();
        var g = h.CategoryID is { } cat ? await db.Categories.AsNoTracking().FirstOrDefaultAsync(x => x.CategoryID == cat) : null;
        var facts = new List<DocFact>
        {
            new("المخزن", (await PlaceAsync(db, h.WarehouseID, null, en)).Name ?? ""),
            g is null ? new("التصنيف", "كل الأصناف", Translate: true) : new("التصنيف", N(g.CategoryName, g.CategoryNameEn, en)),
            new("الحالة", DocumentKinds.StatusName(DocumentKinds.StockCounts, h.Status), Translate: true),
            new("الأصناف المعدودة", lines.Count(l => l.d.ActualQuantity is not null) + " / " + lines.Count, true),
        };
        if (h.PostedAt is { } at)
        {
            facts.Add(new("رُحّل في", at.ToString("yyyy-MM-dd HH:mm"), true));
        }
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        decimal shortage = -lines.Where(l => l.d.DifferenceValue < 0).Sum(l => l.d.DifferenceValue);
        decimal overage = lines.Where(l => l.d.DifferenceValue > 0).Sum(l => l.d.DifferenceValue);
        return new DocRecord(DocumentKinds.StockCounts, id, h.CountNumber, h.CountDate, "", null, "", null, h.Status, null, facts,
            new DocLineTable(cols, rows, lines.Select(l => (string?)("products/" + l.d.ProductID)).ToList()),
            [new("العجز", shortage, true), new("الزيادة", overage, true), new("الصافي", overage - shortage, true)],
            [], null, h.WarehouseID, null, null, null, h.Notes, null);
    }

    private static async Task<DocRecord?> StockDocAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.StockDocuments.AsNoTracking().FirstOrDefaultAsync(x => x.StockDocumentID == id);
        if (h is null)
        {
            return null;
        }
        var party = await db.StockParties.AsNoTracking().FirstOrDefaultAsync(x => x.StockPartyID == h.StockPartyID);
        var lines = await db.StockDocumentLines.AsNoTracking().Where(l => l.StockDocumentID == id).OrderBy(l => l.StockDocumentLineID).ToListAsync();
        var products = await ProductsAsync(db, lines.Select(l => l.ProductID), en);
        var units = await UnitsAsync(db, en);
        var rows = new List<IReadOnlyList<object?>>();
        foreach (var l in lines)
        {
            var p = products.TryGetValue(l.ProductID, out var x) ? x : ("", "");
            rows.Add([p.Item2 + " (" + p.Item1 + ")", await ProductUnitAsync(db, units, l.ProductID, null), l.Quantity, l.UnitCost, l.Quantity * l.UnitCost]);
        }
        var cols = new ListColumn[]
        {
            new("product", "الصنف"), new("unit", "الوحدة"), new("qty", "الكمية", ColumnKind.Quantity),
            new("cost", "التكلفة", ColumnKind.Money, Sensitive: true), new("value", "القيمة", ColumnKind.Money, Sensitive: true),
        };
        var facts = new List<DocFact>
        {
            new("النوع", DocumentKinds.KindName(DocumentKinds.StockDocs, h.DocType), Translate: true),
            new("المخزن", (await PlaceAsync(db, h.WarehouseID, null, en)).Name ?? ""),
            new("الحالة", DocumentKinds.StatusName(DocumentKinds.StockDocs, h.Status), Translate: true),
            new("المستخدم", await EmployeeAsync(db, h.EmployeeID)),
        };
        return new DocRecord(DocumentKinds.StockDocs, id, h.DocNumber, h.DocDate, party is null ? "" : N(party.PartyName, party.PartyNameEn, en), null,
            h.DocType, null, h.Status, null, facts, new DocLineTable(cols, rows, lines.Select(l => (string?)("products/" + l.ProductID)).ToList()),
            [new("عدد الأصناف", lines.Count), new("إجمالي الكمية", lines.Sum(l => l.Quantity)), new("القيمة", lines.Sum(l => l.Quantity * l.UnitCost), true)],
            [], null, h.WarehouseID, null, null, null, h.Notes, h.StockPartyID);
    }

    private static async Task<DocRecord?> StockNoteAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.StockNotes.AsNoTracking().FirstOrDefaultAsync(x => x.StockNoteID == id);
        if (h is null)
        {
            return null;
        }
        string party = "";
        string? partyHref = null;
        if (h.CustomerID is { } cid && await db.Customers.AsNoTracking().FirstOrDefaultAsync(x => x.CustomerID == cid) is { } c)
        {
            (party, partyHref) = (N(c.CustomerName, c.CustomerNameEn, en), "customers/" + cid);
        }
        else if (h.SupplierID is { } sid && await db.Suppliers.AsNoTracking().FirstOrDefaultAsync(x => x.SupplierID == sid) is { } s)
        {
            (party, partyHref) = (N(s.SupplierName, s.SupplierNameEn, en), "suppliers/" + sid);
        }
        var lines = await db.StockNoteLines.AsNoTracking().Where(l => l.StockNoteID == id).OrderBy(l => l.StockNoteLineID).ToListAsync();
        var products = await ProductsAsync(db, lines.Select(l => l.ProductID), en);
        var units = await UnitsAsync(db, en);
        var rows = new List<IReadOnlyList<object?>>();
        foreach (var l in lines)
        {
            var p = products.TryGetValue(l.ProductID, out var x) ? x : ("", "");
            rows.Add([p.Item2 + " (" + p.Item1 + ")", await ProductUnitAsync(db, units, l.ProductID, null), l.Quantity, l.UnitPrice,
                      l.Quantity * l.UnitPrice, l.UnitCost]);
        }
        var cols = new ListColumn[]
        {
            new("product", "الصنف"), new("unit", "الوحدة"), new("qty", "الكمية", ColumnKind.Quantity), new("price", "السعر", ColumnKind.Money),
            new("total", "الإجمالي", ColumnKind.Money), new("cost", "التكلفة", ColumnKind.Money, Sensitive: true),
        };
        var facts = new List<DocFact>
        {
            new("النوع", DocumentKinds.KindName(DocumentKinds.StockNotes, h.NoteType), Translate: true),
            new("المخزن", (await PlaceAsync(db, h.WarehouseID, null, en)).Name ?? ""),
            new("الحالة", DocumentKinds.StatusName(DocumentKinds.StockNotes, h.Status), Translate: true),
            new("المستخدم", await EmployeeAsync(db, h.EmployeeID)),
        };
        var related = new List<RelatedDoc>();
        if (h.SalesOrderID is { } so && await db.SalesOrders.AsNoTracking().FirstOrDefaultAsync(x => x.SalesOrderID == so) is { } o)
        {
            related.Add(new RelatedDoc("طلبية عميل", so, o.OrderNumber, o.OrderDate, null, null, null));
        }
        if (h.PurchaseOrderID is { } po && await db.PurchaseOrders.AsNoTracking().FirstOrDefaultAsync(x => x.PurchaseOrderID == po) is { } pord)
        {
            related.Add(new RelatedDoc("أمر شراء", po, pord.OrderNumber, pord.OrderDate, null, null, null));
        }
        if (h.SalesInvoiceID is { } si && await db.SalesInvoices.AsNoTracking().FirstOrDefaultAsync(x => x.SalesInvoiceID == si) is { } inv)
        {
            related.Add(new RelatedDoc("فاتورة مبيعات", si, inv.InvoiceNumber, inv.InvoiceDate, inv.TotalAmount, null, "sales/" + si));
        }
        if (h.PurchaseInvoiceID is { } pi && await db.PurchaseInvoices.AsNoTracking().FirstOrDefaultAsync(x => x.PurchaseInvoiceID == pi) is { } pinv)
        {
            related.Add(new RelatedDoc("فاتورة مشتريات", pi, pinv.InvoiceNumber, pinv.InvoiceDate, pinv.TotalAmount, null, "purchases/" + pi));
        }
        return new DocRecord(DocumentKinds.StockNotes, id, h.NoteNumber, h.NoteDate, party, partyHref, h.NoteType, null, h.Status, null, facts,
            new DocLineTable(cols, rows, lines.Select(l => (string?)("products/" + l.ProductID)).ToList()),
            [new("عدد الأصناف", lines.Count), new("إجمالي الكمية", lines.Sum(l => l.Quantity)), new("الإجمالي", lines.Sum(l => l.Quantity * l.UnitPrice))],
            related, null, h.WarehouseID, null, null, null, h.Notes, h.CustomerID ?? h.SupplierID);
    }

    // ------------------------------------------------------------------ the journal

    private static async Task<DocLineTable> EntryLinesAsync(RetailDbContext db, bool en,
        IEnumerable<(int Account, decimal Debit, decimal Credit, string? Text, int? Center)> lines)
    {
        var all = lines.ToList();
        var codes = all.Select(l => l.Account).Distinct().ToList();
        var accounts = (await db.Accounts.AsNoTracking().Where(a => codes.Contains(a.AccountCode)).ToListAsync())
            .ToDictionary(a => a.AccountCode, a => N(a.AccountName, a.AccountNameEn, en));
        var centers = (await db.CostCenters.AsNoTracking().ToListAsync()).ToDictionary(c => c.CostCenterID, c => N(c.CenterName, c.CenterNameEn, en));
        var rows = all.Select(l => (IReadOnlyList<object?>)[l.Account + " - " + (accounts.TryGetValue(l.Account, out var n) ? n : ""), l.Debit, l.Credit,
                                                            l.Text, l.Center is { } c && centers.TryGetValue(c, out var cn) ? cn : null]).ToList();
        return new DocLineTable(EntryLineColumns, rows, all.Select(l => (string?)("ledger?account=" + l.Account)).ToList());
    }

    private static async Task<DocRecord?> JournalAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.JournalEntries.AsNoTracking().FirstOrDefaultAsync(x => x.EntryID == id);
        if (h is null)
        {
            return null;
        }
        var kind = await db.JournalSourceTypes.AsNoTracking().FirstOrDefaultAsync(k => k.SourceType == h.SourceType);
        string kindName = kind is null ? h.SourceType : N(kind.TypeName, kind.TypeNameEn, en);
        var lines = await db.JournalLines.AsNoTracking().Where(l => l.EntryID == id).OrderBy(l => l.LineNumber).ToListAsync();
        string? route = RouteOfSource(h.SourceType, h.SourceID);
        var facts = new List<DocFact> { new("نوع العملية", kindName) };
        if (!string.IsNullOrEmpty(h.SourceNumber))
        {
            facts.Add(new("رقم المستند", h.SourceNumber, true, route));
        }
        if (!string.IsNullOrEmpty(h.CurrencyCode))
        {
            facts.Add(new("العملة", h.CurrencyCode + " " + M(h.ForeignAmount), true));
        }
        facts.Add(new("عدد السطور", h.LineCount.ToString(System.Globalization.CultureInfo.InvariantCulture), true));
        var related = new List<RelatedDoc>();
        if (route is not null && !string.IsNullOrEmpty(h.SourceNumber))
        {
            related.Add(new RelatedDoc(kindName, h.SourceID, h.SourceNumber, h.EntryDate, h.TotalDebit, null, route));
        }
        return new DocRecord(DocumentKinds.Journal, id, h.EntryNumber, h.EntryDate, "", null, h.SourceType, kindName,
            h.TotalDebit == h.TotalCredit ? "BALANCED" : "UNBALANCED", h.TotalDebit, facts,
            await EntryLinesAsync(db, en, lines.Select(l => (l.AccountCode, l.Debit, l.Credit, l.LineText, l.CostCenterID))),
            [new("المدين", h.TotalDebit), new("الدائن", h.TotalCredit), new("الفرق", h.TotalDebit - h.TotalCredit, true)],
            related, id, null, null, null, null, h.Description, null);
    }

    private static async Task<DocRecord?> ManualAsync(RetailDbContext db, int id, bool en)
    {
        var h = await db.ManualEntries.AsNoTracking().FirstOrDefaultAsync(x => x.ManualEntryID == id);
        if (h is null)
        {
            return null;
        }
        var lines = await db.ManualEntryLines.AsNoTracking().Where(l => l.ManualEntryID == id).OrderBy(l => l.LineNumber).ToListAsync();
        var facts = new List<DocFact>();
        if (!string.IsNullOrEmpty(h.Reference))
        {
            facts.Add(new("المرجع", h.Reference, true));
        }
        var related = new List<RelatedDoc>();
        if (h.ReversalOfID is { } of)
        {
            var o = await db.ManualEntries.AsNoTracking().FirstOrDefaultAsync(x => x.ManualEntryID == of);
            if (o is not null)
            {
                facts.Add(new("عكس القيد", o.EntryNumber, true, "manual-entries/" + of));
                related.Add(new RelatedDoc("القيد المعكوس", of, o.EntryNumber, o.EntryDate, o.TotalAmount, null, "manual-entries/" + of));
            }
        }
        related.AddRange((await db.ManualEntries.AsNoTracking().Where(x => x.ReversalOfID == id).ToListAsync())
            .Select(x => new RelatedDoc("قيد عكسي", x.ManualEntryID, x.EntryNumber, x.EntryDate, x.TotalAmount, null, "manual-entries/" + x.ManualEntryID)));
        if (!string.IsNullOrEmpty(h.CurrencyCode))
        {
            facts.Add(new("العملة", h.CurrencyCode + " " + M(h.ForeignAmount), true));
        }
        facts.Add(new("المستخدم", await EmployeeAsync(db, h.EmployeeID)));
        return new DocRecord(DocumentKinds.ManualEntries, id, h.EntryNumber, h.EntryDate, h.Description, null, "", null,
            h.ReversalOfID != null ? "REVERSAL" : "", h.TotalAmount, facts,
            await EntryLinesAsync(db, en, lines.Select(l => (l.AccountCode, l.Debit, l.Credit, l.LineText, l.CostCenterID))),
            [new("المدين", lines.Sum(l => l.Debit)), new("الدائن", lines.Sum(l => l.Credit)), new("المبلغ", h.TotalAmount, true)],
            related, null, null, null, null, null, h.Description, null);
    }
}
