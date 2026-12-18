using Microsoft.EntityFrameworkCore;
using RetailStore.Domain.Lists;
using RetailStore.Domain.Sales;

namespace RetailStore.Data.Services;

/// <summary>A card of the head of a customer or a supplier (balance, credit, the sales of the year ...); Value null = hidden.</summary>
public sealed record PartyCard(string Caption, decimal? Value, ColumnKind Kind = ColumnKind.Money, bool Warn = false);

/// <summary>A document of a customer or a supplier in its "documents" tab: kind, number, date, amount, what is left, page.</summary>
public sealed record PartyDoc(string Kind, int Id, string Number, DateTime Date, decimal Amount, decimal? Remaining, string? Route);

/// <summary>An open document of the aging of a customer, with its days late.</summary>
public sealed record PartyAgingLine(string DocNo, DateTime? DocDate, DateTime? DueDate, decimal Open, int DaysLate, string? Route);

/// <summary>A customer or a supplier as its record page shows it (docs/89 4.3, the record page of master data, docs/95).</summary>
public sealed record PartyRecord(string Kind, int Id, string Name, string? Code, bool IsActive, decimal Balance, List<DocFact> Facts,
                                 List<PartyCard> Cards, List<PartyDoc> Documents, List<PartyAgingLine> Aging, bool IsSystem);

/// <summary>The record page of a customer or a supplier (docs/95): the head, the cards, the general facts, the documents (sales or
/// purchases, returns, receipts or payments, newest first) and the aging of a customer (modAging.ComputeAging). The statement is the
/// saved query of Access (reports CUSTOMER_STATEMENT / SUPPLIER_STATEMENT through ReportService), never rewritten.</summary>
public sealed class PartyRecordService(IDbContextFactory<RetailDbContext> factory)
{
    public const string Customer = "customer", Supplier = "supplier";
    public const int MaxDocuments = 100;

    private static string N(string arabic, string? english, bool en) => SalesService.Name(arabic, english, en);

    public async Task<PartyRecord?> LoadAsync(string kind, int id, bool english, DateTime fiscalStart, DateTime? today = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var day = (today ?? DateTime.Today).Date;
        return kind == Customer ? await CustomerAsync(db, id, english, fiscalStart, day) : await SupplierAsync(db, id, english, fiscalStart, day);
    }

    private static void Add(List<DocFact> facts, string caption, string? value, bool number = false)
    {
        if (!string.IsNullOrWhiteSpace(value))
        {
            facts.Add(new DocFact(caption, value.Trim(), number));
        }
    }

    private static async Task<PartyRecord?> CustomerAsync(RetailDbContext db, int id, bool en, DateTime fiscalStart, DateTime day)
    {
        var c = await db.Customers.AsNoTracking().FirstOrDefaultAsync(x => x.CustomerID == id);
        if (c is null)
        {
            return null;
        }
        var facts = new List<DocFact>();
        Add(facts, "الجوال", c.Mobile, true);
        Add(facts, "الهاتف", c.Phone, true);
        Add(facts, "البريد الإلكتروني", c.Email, true);
        Add(facts, "الرقم الضريبي", c.VATNumber, true);
        Add(facts, "السجل التجاري", c.CRNumber, true);
        Add(facts, "المدينة", c.City);
        Add(facts, "العنوان", string.Join("، ", new[] { c.BuildingNo, c.StreetName, c.District, c.PostalCode, c.Address }.Where(s => !string.IsNullOrWhiteSpace(s))));
        if (c.SalesRepID is { } rep)
        {
            var r = await db.SalesReps.AsNoTracking().FirstOrDefaultAsync(x => x.SalesRepID == rep);
            Add(facts, "المندوب", r is null ? null : N(r.RepName, r.RepNameEn, en));
        }
        if (c.PriceListID is { } pl)
        {
            var p = await db.PriceLists.AsNoTracking().FirstOrDefaultAsync(x => x.PriceListID == pl);
            Add(facts, "قائمة الأسعار", p is null ? null : N(p.ListName, p.ListNameEn, en));
        }
        facts.Add(new DocFact("البيع الآجل", c.AllowCredit ? "مسموح" : "غير مسموح", Translate: true));
        if (c.PaymentTermsDays is { } terms && terms > 0)
        {
            facts.Add(new DocFact("مدة السداد (يوم)", terms.ToString(System.Globalization.CultureInfo.InvariantCulture), true));
        }
        Add(facts, "ملاحظات", c.Notes);

        var year = await db.SalesInvoices.AsNoTracking().Where(i => i.CustomerID == id && i.InvoiceDate >= fiscalStart)
            .Select(i => i.TotalAmount).ToListAsync();
        var aging = await SalesService.CustomerAgingAsync(db, id, day);
        int late = CustomerAging.MaxDaysLate(aging, day);
        var cards = new List<PartyCard>
        {
            new("الرصيد", c.CurrentBalance, ColumnKind.Money, c.CreditLimit > 0 && c.CurrentBalance > c.CreditLimit),
            new("حد الائتمان", c.CreditLimit > 0 ? c.CreditLimit : null),
            new("مبيعات السنة", year.Sum()),
            new("عدد فواتير السنة", year.Count, ColumnKind.Number),
            new("أقدم تأخير (يوم)", late, ColumnKind.Number, late > 0),
        };

        var docs = new List<PartyDoc>();
        docs.AddRange((await db.SalesInvoices.AsNoTracking().Where(x => x.CustomerID == id).OrderByDescending(x => x.InvoiceDate).Take(MaxDocuments).ToListAsync())
            .Select(x => new PartyDoc("فاتورة بيع", x.SalesInvoiceID, x.InvoiceNumber, x.InvoiceDate, x.TotalAmount, x.RemainingAmount, "sales/" + x.SalesInvoiceID)));
        docs.AddRange((await db.SalesReturns.AsNoTracking().Where(x => x.CustomerID == id).OrderByDescending(x => x.ReturnDate).Take(MaxDocuments).ToListAsync())
            .Select(x => new PartyDoc("مرتجع مبيعات", x.SalesReturnID, x.ReturnNumber, x.ReturnDate, x.TotalAmount, null, "sales-returns/" + x.SalesReturnID)));
        docs.AddRange((await db.CustomerPayments.AsNoTracking().Where(x => x.CustomerID == id).OrderByDescending(x => x.PaymentDate).Take(MaxDocuments).ToListAsync())
            .Select(x => new PartyDoc("سند قبض", x.PaymentID, x.PaymentNumber, x.PaymentDate, x.Amount, null, "payments/" + x.PaymentID)));

        var lines = aging.Where(a => a.OpenAmount != 0)
            .Select(a => new PartyAgingLine(a.DocNo, a.DocDate, a.DueDate, a.OpenAmount,
                                            a.DueDate is { } d && d < day ? (day - d.Date).Days : 0,
                                            a.DocType == "INVOICE" ? "sales/" + a.DocID : null))
            .OrderBy(a => a.DueDate ?? a.DocDate).ToList();
        return new PartyRecord(Customer, id, N(c.CustomerName, c.CustomerNameEn, en), c.NationalID, c.IsActive, c.CurrentBalance, facts, cards,
                               docs.OrderByDescending(d => d.Date).Take(MaxDocuments).ToList(), lines, c.IsSystem);
    }

    private static async Task<PartyRecord?> SupplierAsync(RetailDbContext db, int id, bool en, DateTime fiscalStart, DateTime day)
    {
        var s = await db.Suppliers.AsNoTracking().FirstOrDefaultAsync(x => x.SupplierID == id);
        if (s is null)
        {
            return null;
        }
        var facts = new List<DocFact>();
        Add(facts, "الشخص المسؤول", s.ContactPerson);
        Add(facts, "الجوال", s.Mobile, true);
        Add(facts, "الهاتف", s.Phone, true);
        Add(facts, "البريد الإلكتروني", s.Email, true);
        Add(facts, "الرقم الضريبي", s.VATNumber, true);
        Add(facts, "السجل التجاري", s.CRNumber, true);
        Add(facts, "المدينة", s.City);
        Add(facts, "العنوان", s.Address);
        Add(facts, "العملة", s.CurrencyCode, true);
        if (s.PaymentTermsDays is { } terms && terms > 0)
        {
            facts.Add(new DocFact("مدة السداد (يوم)", terms.ToString(System.Globalization.CultureInfo.InvariantCulture), true));
        }
        Add(facts, "ملاحظات", s.Notes);

        var year = await db.PurchaseInvoices.AsNoTracking().Where(i => i.SupplierID == id && i.InvoiceDate >= fiscalStart)
            .Select(i => new { i.TotalAmount, i.RemainingAmount, i.DueDate }).ToListAsync();
        var open = await db.PurchaseInvoices.AsNoTracking().Where(i => i.SupplierID == id && (double)i.RemainingAmount > 0)
            .Select(i => new { i.PurchaseInvoiceID, i.InvoiceNumber, i.InvoiceDate, i.DueDate, i.RemainingAmount }).ToListAsync();
        decimal overdue = open.Where(i => i.DueDate is { } d && d.Date < day).Sum(i => i.RemainingAmount);
        var cards = new List<PartyCard>
        {
            new("الرصيد", s.CurrentBalance),
            new("مشتريات السنة", year.Sum(i => i.TotalAmount)),
            new("عدد فواتير السنة", year.Count, ColumnKind.Number),
            new("المستحق المتأخر", overdue, ColumnKind.Money, overdue > 0),
        };
        var docs = new List<PartyDoc>();
        docs.AddRange((await db.PurchaseInvoices.AsNoTracking().Where(x => x.SupplierID == id).OrderByDescending(x => x.InvoiceDate).Take(MaxDocuments).ToListAsync())
            .Select(x => new PartyDoc("فاتورة شراء", x.PurchaseInvoiceID, x.InvoiceNumber, x.InvoiceDate, x.TotalAmount, x.RemainingAmount, "purchases/" + x.PurchaseInvoiceID)));
        docs.AddRange((await db.PurchaseReturns.AsNoTracking().Where(x => x.SupplierID == id).OrderByDescending(x => x.ReturnDate).Take(MaxDocuments).ToListAsync())
            .Select(x => new PartyDoc("مرتجع مشتريات", x.PurchaseReturnID, x.ReturnNumber, x.ReturnDate, x.TotalAmount, null, "purchase-returns/" + x.PurchaseReturnID)));
        docs.AddRange((await db.SupplierPayments.AsNoTracking().Where(x => x.SupplierID == id).OrderByDescending(x => x.PaymentDate).Take(MaxDocuments).ToListAsync())
            .Select(x => new PartyDoc("سند صرف", x.PaymentID, x.PaymentNumber, x.PaymentDate, x.Amount, null, "supplier-payments/" + x.PaymentID)));
        var lines = open.Select(i => new PartyAgingLine(i.InvoiceNumber, i.InvoiceDate, i.DueDate, i.RemainingAmount,
                                                        i.DueDate is { } d && d.Date < day ? (day - d.Date).Days : 0, "purchases/" + i.PurchaseInvoiceID))
            .OrderBy(a => a.DueDate ?? a.DocDate).ToList();
        return new PartyRecord(Supplier, id, N(s.SupplierName, s.SupplierNameEn, en), null, s.IsActive, s.CurrentBalance, facts, cards,
                               docs.OrderByDescending(d => d.Date).Take(MaxDocuments).ToList(), lines, false);
    }

    /// <summary>The customers or suppliers in the order of the list (name), for previous / next on the record page.</summary>
    public async Task<(int? Previous, int? Next, int Position, int Count)> NeighboursAsync(string kind, int id)
    {
        await using var db = await factory.CreateDbContextAsync();
        var ids = kind == Customer
            ? await db.Customers.AsNoTracking().Where(c => c.IsActive).OrderBy(c => c.CustomerName).ThenBy(c => c.CustomerID).Select(c => c.CustomerID).ToListAsync()
            : await db.Suppliers.AsNoTracking().Where(c => c.IsActive).OrderBy(c => c.SupplierName).ThenBy(c => c.SupplierID).Select(c => c.SupplierID).ToListAsync();
        int at = ids.IndexOf(id);
        if (at < 0)
        {
            return (null, null, 0, ids.Count);
        }
        return (at > 0 ? ids[at - 1] : null, at < ids.Count - 1 ? ids[at + 1] : null, at + 1, ids.Count);
    }
}
