using Microsoft.EntityFrameworkCore;
using RetailStore.Domain.Navigation;
using RetailStore.Domain.Search;

namespace RetailStore.Data.Services;

/// <summary>The global search of the web (Ctrl+K, docs/89 4.1 and 4.7 item 5, docs/94): the commands and the screens the user
/// may open, then the products (name, code, barcode, the barcode of a unit), customers, suppliers, sales and purchase invoices
/// and vouchers, each group only for who may open its Access form, the documents of a warehouse only in his warehouse scope
/// (ALL_WAREHOUSES, docs/92). Texts are compared with SearchRules (Arabic letters in their several forms).</summary>
public sealed class SearchService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public async Task<List<SearchHit>> SearchAsync(int employeeId, string? text, bool english)
    {
        string search = SearchRules.Digits(text ?? "");
        var hits = new List<SearchHit>();
        if (employeeId <= 0 || search.Length < SearchRules.MinLength)
        {
            return hits;
        }
        string Tr(string s) => english ? Domain.Localization.Translator.ToEnglish(s) : s;
        bool Fits(params string?[] texts) => SearchRules.Matches(string.Join(" ", texts), search);

        // the commands and the screens of the menu
        foreach (var c in SearchRules.AllCommands)
        {
            if ((SearchRules.Matches(c.Caption, search) || SearchRules.Matches(Tr(c.Caption), search))
                && await permissions.CanOpenScreenAsync(employeeId, c.FormName)
                && (!c.Adds || (await permissions.ActionProblemAsync(employeeId, c.FormName, ScreenAction.Add)).Length == 0))
            {
                hits.Add(new SearchHit(SearchRules.Commands, c.Caption, "", c.Route));
            }
        }
        foreach (var s in await permissions.MenuAsync(employeeId))
        {
            foreach (var l in s.Links)
            {
                if (SearchRules.Matches(l.Caption, search) || SearchRules.Matches(Tr(l.Caption), search))
                {
                    hits.Add(new SearchHit(SearchRules.Screens, l.Caption, s.Caption, l.Route));
                }
            }
        }

        await using var db = await factory.CreateDbContextAsync();
        string like = SearchRules.LikePattern(SearchRules.FirstWord(search));
        const string esc = "\\";
        int take = SearchRules.PerGroup;

        if (await permissions.CanOpenScreenAsync(employeeId, "frmProducts"))
        {
            // a barcode of a unit finds its product
            var byUnit = await db.ProductUnits.AsNoTracking().Where(u => u.Barcode == search).Select(u => u.ProductID).ToListAsync();
            var products = await db.Products.AsNoTracking()
                .Where(p => byUnit.Contains(p.ProductID) || p.Barcode == search || p.ProductCode == search
                            || EF.Functions.Like(p.ProductName, like, esc) || EF.Functions.Like(p.ProductNameEn ?? "", like, esc)
                            || EF.Functions.Like(p.ProductCode, like, esc))
                .OrderByDescending(p => p.IsActive).ThenBy(p => p.ProductName).Take(50)
                .Select(p => new { p.ProductID, p.ProductCode, p.Barcode, p.ProductName, p.ProductNameEn, p.IsActive }).ToListAsync();
            hits.AddRange(products.Where(p => byUnit.Contains(p.ProductID) || p.Barcode == search || p.ProductCode == search
                                              || Fits(p.ProductName, p.ProductNameEn, p.ProductCode)).Take(take)
                .Select(p => new SearchHit(SearchRules.Products, Name(p.ProductName, p.ProductNameEn, english), p.ProductCode + (p.Barcode is { Length: > 0 } b ? " · " + b : ""),
                                           "products/" + p.ProductID)));
        }
        if (await permissions.CanOpenScreenAsync(employeeId, "frmCustomers"))
        {
            var rows = await db.Customers.AsNoTracking()
                .Where(c => EF.Functions.Like(c.CustomerName, like, esc) || EF.Functions.Like(c.CustomerNameEn ?? "", like, esc)
                            || EF.Functions.Like(c.Mobile ?? "", like, esc) || EF.Functions.Like(c.VATNumber ?? "", like, esc))
                .OrderByDescending(c => c.IsActive).ThenBy(c => c.CustomerName).Take(50)
                .Select(c => new { c.CustomerID, c.CustomerName, c.CustomerNameEn, c.Mobile, c.VATNumber }).ToListAsync();
            hits.AddRange(rows.Where(c => Fits(c.CustomerName, c.CustomerNameEn, c.Mobile, c.VATNumber)).Take(take)
                .Select(c => new SearchHit(SearchRules.Customers, Name(c.CustomerName, c.CustomerNameEn, english), c.Mobile ?? "", "customers?open=" + c.CustomerID)));
        }
        if (await permissions.CanOpenScreenAsync(employeeId, "frmSuppliers"))
        {
            var rows = await db.Suppliers.AsNoTracking()
                .Where(s => EF.Functions.Like(s.SupplierName, like, esc) || EF.Functions.Like(s.SupplierNameEn ?? "", like, esc)
                            || EF.Functions.Like(s.Mobile ?? "", like, esc) || EF.Functions.Like(s.VATNumber ?? "", like, esc))
                .OrderByDescending(s => s.IsActive).ThenBy(s => s.SupplierName).Take(50)
                .Select(s => new { s.SupplierID, s.SupplierName, s.SupplierNameEn, s.Mobile, s.VATNumber }).ToListAsync();
            hits.AddRange(rows.Where(s => Fits(s.SupplierName, s.SupplierNameEn, s.Mobile, s.VATNumber)).Take(take)
                .Select(s => new SearchHit(SearchRules.Suppliers, Name(s.SupplierName, s.SupplierNameEn, english), s.Mobile ?? "", "suppliers?open=" + s.SupplierID)));
        }
        var scope = await permissions.ScopeAsync(employeeId);
        if (await permissions.CanOpenScreenAsync(employeeId, "frmSalesInvoice"))
        {
            var q = from h in db.SalesInvoices.AsNoTracking()
                    join c in db.Customers on h.CustomerID equals c.CustomerID into cs
                    from c in cs.DefaultIfEmpty()
                    where EF.Functions.Like(h.InvoiceNumber, like, esc)
                    select new { h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.TotalAmount, h.WarehouseID, Customer = c == null ? null : c.CustomerName };
            if (scope.Warehouse is { } w)
            {
                q = q.Where(x => x.WarehouseID == w);
            }
            var rows = await q.OrderByDescending(x => x.InvoiceDate).ThenByDescending(x => x.SalesInvoiceID).Take(50).ToListAsync();
            hits.AddRange(rows.Where(x => Fits(x.InvoiceNumber)).Take(take)
                .Select(x => new SearchHit(SearchRules.SalesInvoices, x.InvoiceNumber, Line(x.InvoiceDate, x.Customer, x.TotalAmount), "sales/" + x.SalesInvoiceID)));
        }
        if (await permissions.CanOpenScreenAsync(employeeId, "frmPurchaseView"))
        {
            var q = from h in db.PurchaseInvoices.AsNoTracking()
                    join s in db.Suppliers on h.SupplierID equals s.SupplierID
                    where EF.Functions.Like(h.InvoiceNumber, like, esc) || EF.Functions.Like(h.SupplierInvoiceNo ?? "", like, esc)
                    select new { h.PurchaseInvoiceID, h.InvoiceNumber, h.SupplierInvoiceNo, h.InvoiceDate, h.TotalAmount, h.WarehouseID, s.SupplierName };
            if (scope.Warehouse is { } w)
            {
                q = q.Where(x => x.WarehouseID == w);
            }
            var rows = await q.OrderByDescending(x => x.InvoiceDate).ThenByDescending(x => x.PurchaseInvoiceID).Take(50).ToListAsync();
            hits.AddRange(rows.Where(x => Fits(x.InvoiceNumber, x.SupplierInvoiceNo)).Take(take)
                .Select(x => new SearchHit(SearchRules.PurchaseInvoices, x.InvoiceNumber, Line(x.InvoiceDate, x.SupplierName, x.TotalAmount),
                                           "purchases/" + x.PurchaseInvoiceID)));
        }
        var vouchers = new List<(DateTime Date, SearchHit Hit)>();
        if (await permissions.CanOpenScreenAsync(employeeId, "frmCustomerPayment"))
        {
            var rows = await db.CustomerPayments.AsNoTracking().Where(p => EF.Functions.Like(p.PaymentNumber, like, esc))
                .OrderByDescending(p => p.PaymentDate).Take(20).Select(p => new { p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount }).ToListAsync();
            vouchers.AddRange(rows.Where(p => Fits(p.PaymentNumber)).Select(p => (p.PaymentDate,
                new SearchHit(SearchRules.Vouchers, p.PaymentNumber, Line(p.PaymentDate, null, p.Amount), "payments/" + p.PaymentID))));
        }
        if (await permissions.CanOpenScreenAsync(employeeId, "frmSupplierPayment"))
        {
            var rows = await db.SupplierPayments.AsNoTracking().Where(p => EF.Functions.Like(p.PaymentNumber, like, esc))
                .OrderByDescending(p => p.PaymentDate).Take(20).Select(p => new { p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount }).ToListAsync();
            vouchers.AddRange(rows.Where(p => Fits(p.PaymentNumber)).Select(p => (p.PaymentDate,
                new SearchHit(SearchRules.Vouchers, p.PaymentNumber, Line(p.PaymentDate, null, p.Amount), "supplier-payments/" + p.PaymentID))));
        }
        if (await permissions.CanOpenScreenAsync(employeeId, "frmCashVoucher"))
        {
            var rows = await db.CashVouchers.AsNoTracking().Where(v => EF.Functions.Like(v.VoucherNumber, like, esc))
                .OrderByDescending(v => v.VoucherDate).Take(20).Select(v => new { v.CashVoucherID, v.VoucherNumber, v.VoucherDate, v.Amount, v.PartyName }).ToListAsync();
            vouchers.AddRange(rows.Where(v => Fits(v.VoucherNumber)).Select(v => (v.VoucherDate,
                new SearchHit(SearchRules.Vouchers, v.VoucherNumber, Line(v.VoucherDate, v.PartyName, v.Amount), "cash-vouchers/" + v.CashVoucherID))));
        }
        hits.AddRange(vouchers.OrderByDescending(v => v.Date).Take(take).Select(v => v.Hit));
        return hits;
    }

    private static string Name(string arabic, string? englishName, bool english) =>
        english && !string.IsNullOrWhiteSpace(englishName) ? englishName : arabic;

    private static string Line(DateTime date, string? party, decimal amount) =>
        date.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture) + (string.IsNullOrEmpty(party) ? "" : " · " + party)
        + " · " + amount.ToString("#,0.00", System.Globalization.CultureInfo.InvariantCulture);
}
