using Microsoft.EntityFrameworkCore;
using RetailStore.Domain.Lists;

namespace RetailStore.Data.Services;

/// <summary>A row of the list of sales invoices (docs/93).</summary>
public sealed record SalesListRow(int SalesInvoiceID, string InvoiceNumber, DateTime InvoiceDate, string CustomerName, string PaymentType,
                                  string? MethodName, decimal TotalAmount, decimal PaidAmount, decimal RemainingAmount, string ZatcaStatus,
                                  string EmployeeName, string? WarehouseName, string? RepName);

/// <summary>A document tied to an invoice (the tab "المستندات المرتبطة"): its kind, number, date, amount and page (null = only in
/// Access for now).</summary>
public sealed record RelatedDoc(string Kind, int Id, string Number, DateTime Date, decimal? Amount, string? Status, string? Route);

/// <summary>An attempt of the electronic invoice (EInvoiceLog) of a document.</summary>
public sealed record EInvoiceAttempt(DateTime LoggedAt, string Action, string Result, string? Message, int? HttpStatus);

/// <summary>The list of sales invoices on the pattern of docs/89 4.2 (docs/93): the period, the status tabs with their counts, the
/// indicator cards, the advanced filters, the sort and the pages are computed by the server; the warehouse of a user without
/// ALL_WAREHOUSES is always applied (docs/92). Also the neighbours of an invoice in the same list (previous / next) and the
/// tabs of the invoice page: the related documents, the journal entry and the e-invoice attempts.</summary>
public sealed class SalesListService(IDbContextFactory<RetailDbContext> factory)
{
    public const string Screen = "sales";
    public const string TabAll = "", TabCash = "cash", TabCredit = "credit", TabUnpaid = "unpaid", TabEInvoice = "einvoice";
    private static readonly string[] OpenEInvoice = ["PENDING", "REJECTED", "INVALID"];

    public static readonly IReadOnlyList<ListColumn> Columns =
    [
        new("number", "رقم الفاتورة", Hideable: false),
        new("date", "التاريخ", ColumnKind.DateTime),
        new("customer", "العميل"),
        new("payment", "نوع الدفع", ColumnKind.Status),
        new("method", "طريقة الدفع", Sortable: false),
        new("total", "الإجمالي", ColumnKind.Money, Total: true),
        new("paid", "المدفوع", ColumnKind.Money, Total: true),
        new("remaining", "المتبقي", ColumnKind.Money, Total: true),
        new("einvoice", "الفاتورة الإلكترونية", ColumnKind.Status),
        new("employee", "الكاشير"),
        new("warehouse", "المخزن"),
        new("rep", "المندوب"),
    ];

    /// <summary>The columns shown before the user chooses (the others are in the column chooser).</summary>
    public static readonly string[] DefaultColumns = ["number", "date", "customer", "payment", "total", "remaining", "einvoice"];

    /// <summary>The advanced filters: customer, rep, warehouse (only with ALL_WAREHOUSES), box, payment method, amount from / to,
    /// a product in the invoice (code, barcode or name).</summary>
    public async Task<List<ListFilter>> FiltersAsync(bool english, int? onlyWarehouse)
    {
        await using var db = await factory.CreateDbContextAsync();
        static List<(string, string)> Choices<T>(IEnumerable<T> rows, Func<T, int> key, Func<T, string> text) =>
            rows.Select(r => (key(r).ToString(System.Globalization.CultureInfo.InvariantCulture), text(r))).OrderBy(x => x.Item2).ToList();
        var customers = await db.Customers.AsNoTracking().Where(c => c.IsActive).Select(c => new { c.CustomerID, c.CustomerName, c.CustomerNameEn }).ToListAsync();
        var reps = await db.SalesReps.AsNoTracking().Select(r => new { r.SalesRepID, r.RepName, r.RepNameEn }).ToListAsync();
        var houses = await db.Warehouses.AsNoTracking().Select(w => new { w.WarehouseID, w.WarehouseName, w.WarehouseNameEn }).ToListAsync();
        var boxes = await db.CashBoxes.AsNoTracking().Select(b => new { b.CashBoxID, b.BoxName, b.BoxNameEn }).ToListAsync();
        var methods = await db.PaymentMethods.AsNoTracking().Select(m => new { m.PaymentMethodID, m.MethodName, m.MethodNameEn }).ToListAsync();
        var list = new List<ListFilter>
        {
            new("customer", "العميل", FilterKind.Choice, Choices(customers, c => c.CustomerID, c => SalesService.Name(c.CustomerName, c.CustomerNameEn, english))),
            new("rep", "المندوب", FilterKind.Choice, Choices(reps, r => r.SalesRepID, r => SalesService.Name(r.RepName, r.RepNameEn, english))),
        };
        if (onlyWarehouse is null)
        {
            list.Add(new("warehouse", "المخزن", FilterKind.Choice, Choices(houses, w => w.WarehouseID, w => SalesService.Name(w.WarehouseName, w.WarehouseNameEn, english))));
        }
        list.Add(new("box", "الصندوق", FilterKind.Choice, Choices(boxes, b => b.CashBoxID, b => SalesService.Name(b.BoxName, b.BoxNameEn, english))));
        list.Add(new("method", "طريقة الدفع", FilterKind.Choice, Choices(methods, m => m.PaymentMethodID, m => SalesService.Name(m.MethodName, m.MethodNameEn, english))));
        list.Add(new("amountFrom", "المبلغ من", FilterKind.AmountFrom));
        list.Add(new("amountTo", "المبلغ إلى", FilterKind.AmountTo));
        list.Add(new("product", "صنف في الفاتورة", FilterKind.Text));
        return list;
    }

    private sealed class Flat
    {
        public int Id { get; init; }
        public string Number { get; init; } = "";
        public DateTime Date { get; init; }
        public int CustomerID { get; init; }
        public string Customer { get; init; } = "";
        public string? CustomerEn { get; init; }
        public string Payment { get; init; } = "";
        public int? MethodID { get; init; }
        public string? Method { get; init; }
        public string? MethodEn { get; init; }
        public decimal Total { get; init; }
        public decimal Paid { get; init; }
        public decimal Remaining { get; init; }
        public string Status { get; init; } = "";
        public string Employee { get; init; } = "";
        public int WarehouseID { get; init; }
        public string? Warehouse { get; init; }
        public string? WarehouseEn { get; init; }
        public int? RepID { get; init; }
        public string? Rep { get; init; }
        public string? RepEn { get; init; }
        public int? BoxID { get; init; }
    }

    private IQueryable<Flat> Base(RetailDbContext db) =>
        from h in db.SalesInvoices.AsNoTracking()
        join c in db.Customers on h.CustomerID equals c.CustomerID
        join e in db.Employees on h.EmployeeID equals e.EmployeeID
        join m in db.PaymentMethods on h.PaymentMethodID equals m.PaymentMethodID into mm
        from m in mm.DefaultIfEmpty()
        join w in db.Warehouses on h.WarehouseID equals w.WarehouseID into ww
        from w in ww.DefaultIfEmpty()
        join r in db.SalesReps on h.SalesRepID equals r.SalesRepID into rr
        from r in rr.DefaultIfEmpty()
        select new Flat
        {
            Id = h.SalesInvoiceID, Number = h.InvoiceNumber, Date = h.InvoiceDate, CustomerID = h.CustomerID, Customer = c.CustomerName,
            CustomerEn = c.CustomerNameEn, Payment = h.PaymentType, MethodID = h.PaymentMethodID, Method = m == null ? null : m.MethodName,
            MethodEn = m == null ? null : m.MethodNameEn, Total = h.TotalAmount, Paid = h.PaidAmount, Remaining = h.RemainingAmount,
            Status = h.ZatcaStatus, Employee = e.EmployeeName, WarehouseID = h.WarehouseID, Warehouse = w == null ? null : w.WarehouseName,
            WarehouseEn = w == null ? null : w.WarehouseNameEn, RepID = h.SalesRepID, Rep = r == null ? null : r.RepName,
            RepEn = r == null ? null : r.RepNameEn, BoxID = h.CashBoxID,
        };

    /// <summary>The invoices of the period, the scope and the filters, before the tab.</summary>
    private IQueryable<Flat> Filtered(RetailDbContext db, ListQuery q, DateTime fiscalStart, int? onlyWarehouse, DateTime today)
    {
        var x = Base(db);
        var range = Periods.Range(q.Period, today, fiscalStart, q.From, q.To);
        if (range is { } r)
        {
            var start = r.From;
            var end = r.To.AddDays(1);
            x = x.Where(i => i.Date >= start && i.Date < end);
        }
        if (onlyWarehouse is { } ow)
        {
            x = x.Where(i => i.WarehouseID == ow);
        }
        string s = q.Search.Trim();
        if (s.Length > 0)
        {
            x = x.Where(i => i.Number.Contains(s) || i.Customer.Contains(s) || (i.CustomerEn != null && i.CustomerEn.Contains(s)));
        }
        if (q.FilterInt("customer") is { } cust)
        {
            x = x.Where(i => i.CustomerID == cust);
        }
        if (q.FilterInt("rep") is { } rep)
        {
            x = x.Where(i => i.RepID == rep);
        }
        if (onlyWarehouse is null && q.FilterInt("warehouse") is { } wh)
        {
            x = x.Where(i => i.WarehouseID == wh);
        }
        if (q.FilterInt("box") is { } box)
        {
            x = x.Where(i => i.BoxID == box);
        }
        if (q.FilterInt("method") is { } method)
        {
            x = x.Where(i => i.MethodID == method);
        }
        if (q.FilterAmount("amountFrom") is { } lo)
        {
            double v = (double)lo;
            x = x.Where(i => (double)i.Total >= v);
        }
        if (q.FilterAmount("amountTo") is { } hi)
        {
            double v = (double)hi;
            x = x.Where(i => (double)i.Total <= v);
        }
        if (q.Filter("product") is { } prod)
        {
            var ids = from d in db.SalesInvoiceDetails
                      join p in db.Products on d.ProductID equals p.ProductID
                      where p.ProductCode == prod || p.Barcode == prod || p.ProductName.Contains(prod) ||
                            (p.ProductNameEn != null && p.ProductNameEn.Contains(prod))
                      select d.SalesInvoiceID;
            x = x.Where(i => ids.Contains(i.Id));
        }
        return x;
    }

    private static IQueryable<Flat> Tab(IQueryable<Flat> x, string tab) => tab switch
    {
        TabCash => x.Where(i => i.Payment == "CASH"),
        TabCredit => x.Where(i => i.Payment == "CREDIT"),
        TabUnpaid => x.Where(i => (double)i.Remaining > 0),
        TabEInvoice => x.Where(i => OpenEInvoice.Contains(i.Status)),
        _ => x,
    };

    /// <summary>The sort of the list (the money columns sorted as numbers on every database); newest first by default.</summary>
    private static IOrderedQueryable<Flat> Sort(IQueryable<Flat> x, string by, bool desc)
    {
        IOrderedQueryable<Flat> o = by switch
        {
            "number" => desc ? x.OrderByDescending(i => i.Number) : x.OrderBy(i => i.Number),
            "customer" => desc ? x.OrderByDescending(i => i.Customer) : x.OrderBy(i => i.Customer),
            "payment" => desc ? x.OrderByDescending(i => i.Payment) : x.OrderBy(i => i.Payment),
            "total" => desc ? x.OrderByDescending(i => (double)i.Total) : x.OrderBy(i => (double)i.Total),
            "paid" => desc ? x.OrderByDescending(i => (double)i.Paid) : x.OrderBy(i => (double)i.Paid),
            "remaining" => desc ? x.OrderByDescending(i => (double)i.Remaining) : x.OrderBy(i => (double)i.Remaining),
            "einvoice" => desc ? x.OrderByDescending(i => i.Status) : x.OrderBy(i => i.Status),
            "employee" => desc ? x.OrderByDescending(i => i.Employee) : x.OrderBy(i => i.Employee),
            "warehouse" => desc ? x.OrderByDescending(i => i.Warehouse) : x.OrderBy(i => i.Warehouse),
            "rep" => desc ? x.OrderByDescending(i => i.Rep) : x.OrderBy(i => i.Rep),
            "date" => desc ? x.OrderByDescending(i => i.Date) : x.OrderBy(i => i.Date),
            _ => x.OrderByDescending(i => i.Date),
        };
        return desc || by is "" ? o.ThenByDescending(i => i.Id) : o.ThenBy(i => i.Id);
    }

    /// <summary>A page of the list with the total count, the totals of the money columns, the tab counts and the cards.</summary>
    public async Task<ListResult<SalesListRow>> PageAsync(ListQuery q, bool english, int? onlyWarehouse, DateTime fiscalStart,
                                                          DateTime? today = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var day = (today ?? DateTime.Today).Date;
        var filtered = Filtered(db, q, fiscalStart, onlyWarehouse, day);
        var small = await filtered.Select(i => new { i.Payment, i.Total, i.Paid, i.Remaining, i.Status }).ToListAsync();
        var tabs = new List<ListTab>
        {
            new(TabAll, "الكل", small.Count),
            new(TabCash, "نقدي", small.Count(i => i.Payment == "CASH")),
            new(TabCredit, "آجل", small.Count(i => i.Payment == "CREDIT")),
            new(TabUnpaid, "عليها متبقٍ", small.Count(i => i.Remaining > 0)),
            new(TabEInvoice, "إلكترونية غير مقبولة", small.Count(i => OpenEInvoice.Contains(i.Status))),
        };
        var inTab = small.Where(i => q.Tab switch
        {
            TabCash => i.Payment == "CASH",
            TabCredit => i.Payment == "CREDIT",
            TabUnpaid => i.Remaining > 0,
            TabEInvoice => OpenEInvoice.Contains(i.Status),
            _ => true,
        }).ToList();
        var totals = new Dictionary<string, decimal>
        {
            ["total"] = inTab.Sum(i => i.Total),
            ["paid"] = inTab.Sum(i => i.Paid),
            ["remaining"] = inTab.Sum(i => i.Remaining),
        };
        var kpis = new List<ListKpi>
        {
            new("sales", "إجمالي المبيعات", small.Sum(i => i.Total), ColumnKind.Money, TabAll),
            new("count", "عدد الفواتير", small.Count, ColumnKind.Number, TabAll),
            new("remaining", "المتبقي على العملاء", small.Sum(i => i.Remaining), ColumnKind.Money, TabUnpaid),
            new("einvoice", "إلكترونية غير مقبولة", tabs[4].Count, ColumnKind.Number, TabEInvoice),
        };
        var page = await Sort(Tab(filtered, q.Tab), q.SortBy, q.Descending).Skip(q.Skip).Take(q.Take).ToListAsync();
        var rows = page.Select(i => Row(i, english)).ToList();
        return new ListResult<SalesListRow>(rows, inTab.Count, totals, tabs, kpis);
    }

    /// <summary>Every row of the list in its order (the export and the selection of all), at most max.</summary>
    public async Task<List<SalesListRow>> AllAsync(ListQuery q, bool english, int? onlyWarehouse, DateTime fiscalStart, int max = 10000,
                                                   DateTime? today = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var x = Sort(Tab(Filtered(db, q, fiscalStart, onlyWarehouse, (today ?? DateTime.Today).Date), q.Tab), q.SortBy, q.Descending);
        return (await x.Take(max).ToListAsync()).Select(i => Row(i, english)).ToList();
    }

    /// <summary>The invoice before and after one in the list as the user left it (docs/89 4.3 "السابق والتالي").</summary>
    public async Task<(int? Previous, int? Next, int Position, int Count)> NeighboursAsync(ListQuery q, int invoiceId, int? onlyWarehouse,
                                                                                         DateTime fiscalStart, DateTime? today = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var ids = await Sort(Tab(Filtered(db, q, fiscalStart, onlyWarehouse, (today ?? DateTime.Today).Date), q.Tab), q.SortBy, q.Descending)
            .Select(i => i.Id).Take(20000).ToListAsync();
        int at = ids.IndexOf(invoiceId);
        if (at < 0)
        {
            return (null, null, 0, ids.Count);
        }
        return (at > 0 ? ids[at - 1] : null, at < ids.Count - 1 ? ids[at + 1] : null, at + 1, ids.Count);
    }

    private static SalesListRow Row(Flat i, bool english) =>
        new(i.Id, i.Number, i.Date, SalesService.Name(i.Customer, i.CustomerEn, english), i.Payment,
            i.Method is null ? null : SalesService.Name(i.Method, i.MethodEn, english), i.Total, i.Paid, i.Remaining, i.Status, i.Employee,
            i.Warehouse is null ? null : SalesService.Name(i.Warehouse, i.WarehouseEn, english),
            i.Rep is null ? null : SalesService.Name(i.Rep, i.RepEn, english));

    /// <summary>The value of a column of a row for the export (numbers and dates as such).</summary>
    public static object? Cell(SalesListRow r, string column) => column switch
    {
        "number" => r.InvoiceNumber,
        "date" => r.InvoiceDate,
        "customer" => r.CustomerName,
        "payment" => r.PaymentType == "CREDIT" ? "آجل" : "نقدي",
        "method" => r.MethodName,
        "total" => r.TotalAmount,
        "paid" => r.PaidAmount,
        "remaining" => r.RemainingAmount,
        "einvoice" => r.ZatcaStatus,
        "employee" => r.EmployeeName,
        "warehouse" => r.WarehouseName,
        "rep" => r.RepName,
        _ => null,
    };

    // ------------------------------------------------------------------ the tabs of the invoice page

    /// <summary>The documents tied to an invoice: the quotation and the order it came from, the delivery note it invoiced, its
    /// receipts and its returns, by date.</summary>
    public async Task<List<RelatedDoc>> RelatedAsync(int invoiceId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var list = new List<RelatedDoc>();
        list.AddRange((await db.Quotations.AsNoTracking().Where(x => x.SalesInvoiceID == invoiceId).ToListAsync())
            .Select(x => new RelatedDoc("عرض سعر", x.QuotationID, x.QuotationNumber, x.QuoteDate, x.TotalAmount, x.Status, null)));
        var notes = await db.StockNotes.AsNoTracking().Where(x => x.SalesInvoiceID == invoiceId).ToListAsync();
        list.AddRange(notes.Select(x => new RelatedDoc("إذن تسليم", x.StockNoteID, x.NoteNumber, x.NoteDate, null, x.Status, "stock-notes/" + x.StockNoteID)));
        var orderIds = notes.Where(n => n.SalesOrderID != null).Select(n => n.SalesOrderID!.Value).ToList();
        orderIds.AddRange(await db.Quotations.AsNoTracking().Where(x => x.SalesInvoiceID == invoiceId && x.SalesOrderID != null)
            .Select(x => x.SalesOrderID!.Value).ToListAsync());
        list.AddRange((await db.SalesOrders.AsNoTracking().Where(x => orderIds.Contains(x.SalesOrderID)).ToListAsync())
            .Select(x => new RelatedDoc("طلبية", x.SalesOrderID, x.OrderNumber, x.OrderDate, null, x.Status, null)));
        list.AddRange((await db.CustomerPayments.AsNoTracking().Where(x => x.SalesInvoiceID == invoiceId).ToListAsync())
            .Select(x => new RelatedDoc("سند قبض", x.PaymentID, x.PaymentNumber, x.PaymentDate, x.Amount, null, "payments")));
        list.AddRange((await db.SalesReturns.AsNoTracking().Where(x => x.SalesInvoiceID == invoiceId).ToListAsync())
            .Select(x => new RelatedDoc("مرتجع مبيعات", x.SalesReturnID, x.ReturnNumber, x.ReturnDate, x.TotalAmount, x.ZatcaStatus, "sales-returns")));
        return list.OrderBy(d => d.Date).ToList();
    }

    /// <summary>False when the user sees one warehouse (docs/92, no ALL_WAREHOUSES) and the invoice is of another: the page
    /// says "not found", as the list does not show it.</summary>
    public async Task<bool> VisibleAsync(int invoiceId, int? onlyWarehouse)
    {
        if (onlyWarehouse is not { } only)
        {
            return true;
        }
        await using var db = await factory.CreateDbContextAsync();
        return await db.SalesInvoices.AsNoTracking().AnyAsync(i => i.SalesInvoiceID == invoiceId && i.WarehouseID == only);
    }

    /// <summary>The customer of an invoice (the "تحصيل" action opens the receipts on him).</summary>
    public async Task<int?> CustomerOfAsync(int invoiceId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.SalesInvoices.AsNoTracking().Where(i => i.SalesInvoiceID == invoiceId).Select(i => (int?)i.CustomerID).FirstOrDefaultAsync();
    }

    /// <summary>The entry of the invoice (journal source SALE), null until SyncJournal made it.</summary>
    public async Task<int?> JournalEntryIdAsync(int invoiceId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.JournalEntries.AsNoTracking().Where(j => j.SourceType == "SALE" && j.SourceID == invoiceId)
            .Select(j => (int?)j.EntryID).FirstOrDefaultAsync();
    }

    /// <summary>The attempts of sending the invoice to the e-invoicing platform, newest first.</summary>
    public async Task<List<EInvoiceAttempt>> EInvoiceAttemptsAsync(int invoiceId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.EInvoiceLog.AsNoTracking().Where(l => l.DocKind == "SALE" && l.DocID == invoiceId)
            .OrderByDescending(l => l.LoggedAt).ThenByDescending(l => l.LogID).Take(50).ToListAsync();
        return rows.Select(l => new EInvoiceAttempt(l.LoggedAt, l.Action, l.Result, l.Message, l.HttpStatus)).ToList();
    }
}
