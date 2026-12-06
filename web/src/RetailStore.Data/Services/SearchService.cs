using System.Globalization;
using Microsoft.EntityFrameworkCore;

namespace RetailStore.Data.Services;

/// <summary>A kind of frmSearch (forms.SEARCH_KINDS): its key, caption, the headers of its columns (the first is the record number,
/// hidden), which columns are amounts or dates, and whether it has a period (the invoices).</summary>
public sealed record SearchKindSpec(string Key, string Caption, string[] Headers, string Kinds, bool Dated);

/// <summary>A result: the record number and its cells (as the list of the Access screen; amounts and dates as values).</summary>
public sealed record SearchRow(int Id, object?[] Cells);

/// <summary>The advanced search of modScreens (plan 8, batch 8I, docs/106): RunSearch over the queries of forms.SEARCH_KINDS - a text in
/// the name, code, barcode, number or mobile (the record number when the text is digits only, up to 9), the invoices in a period
/// (no date = no limit); the names of customers and suppliers in the interface language ([@Customers] / [@Suppliers]); SearchOpen
/// opens the screen of the record (the page decides the route).</summary>
public sealed class SearchService(IDbContextFactory<RetailDbContext> factory)
{
    public const string Form = "frmSearch";
    public const int MaxRows = 1000;

    /// <summary>The kinds of the screen: Kinds = one letter per visible column (t text, n number, m money, d date).</summary>
    public static readonly SearchKindSpec[] KindList =
    [
        new("PRODUCT", "المنتجات", ["الكود", "رقم الباركود", "المنتج", "الكمية", "السعر"], "tttnm", false),
        new("CUSTOMER", "العملاء", ["العميل", "رقم الجوال", "الرقم الضريبي", "الرصيد"], "tttm", false),
        new("SUPPLIER", "الموردون", ["المورد", "المسؤول", "رقم الجوال", "الرصيد"], "tttm", false),
        new("SALE", "فواتير البيع", ["رقم الفاتورة", "التاريخ", "العميل", "الإجمالي", "المتبقي"], "tdtmm", true),
        new("PURCHASE", "فواتير الشراء", ["رقم الفاتورة", "فاتورة المورد", "التاريخ", "المورد", "الإجمالي"], "ttdtm", true),
    ];

    public static SearchKindSpec KindOf(string? key) => KindList.FirstOrDefault(k => k.Key == key) ?? KindList[0];

    /// <summary>RunSearch: {NUM} = the text when it is 1 to 9 digits, else no record; {LIKE} = the text anywhere (an empty text
    /// matches every record); {FROM} / {TO} = the period of the invoices.</summary>
    public async Task<List<SearchRow>> SearchAsync(string? kind, string? text, DateTime? from, DateTime? to, bool english)
    {
        string txt = (text ?? "").Trim();
        int num = txt.Length is > 0 and <= 9 && txt.All(char.IsAsciiDigit) ? int.Parse(txt, CultureInfo.InvariantCulture) : -1;
        DateTime start = from?.Date ?? new DateTime(1900, 1, 1);
        DateTime end = to?.Date.AddDays(1) ?? DateTime.MaxValue;
        await using var db = await factory.CreateDbContextAsync();
        switch (KindOf(kind).Key)
        {
            case "CUSTOMER":
                return (await db.Customers.AsNoTracking()
                    .Where(c => c.CustomerName.Contains(txt) || (c.CustomerNameEn != null && c.CustomerNameEn.Contains(txt)) ||
                                (c.Mobile != null && c.Mobile.Contains(txt)) || (c.Phone != null && c.Phone.Contains(txt)) ||
                                (c.VATNumber != null && c.VATNumber.Contains(txt)) || c.CustomerID == num)
                    .OrderBy(c => c.CustomerName).Take(MaxRows)
                    .Select(c => new { c.CustomerID, c.CustomerName, c.CustomerNameEn, c.Mobile, c.VATNumber, c.CurrentBalance }).ToListAsync())
                    .Select(c => new SearchRow(c.CustomerID, [english ? c.CustomerNameEn ?? c.CustomerName : c.CustomerName, c.Mobile, c.VATNumber,
                                                              c.CurrentBalance])).ToList();
            case "SUPPLIER":
                return (await db.Suppliers.AsNoTracking()
                    .Where(s => s.SupplierName.Contains(txt) || (s.SupplierNameEn != null && s.SupplierNameEn.Contains(txt)) ||
                                (s.ContactPerson != null && s.ContactPerson.Contains(txt)) || (s.Mobile != null && s.Mobile.Contains(txt)) ||
                                (s.VATNumber != null && s.VATNumber.Contains(txt)) || s.SupplierID == num)
                    .OrderBy(s => s.SupplierName).Take(MaxRows)
                    .Select(s => new { s.SupplierID, s.SupplierName, s.SupplierNameEn, s.ContactPerson, s.Mobile, s.CurrentBalance }).ToListAsync())
                    .Select(s => new SearchRow(s.SupplierID, [english ? s.SupplierNameEn ?? s.SupplierName : s.SupplierName, s.ContactPerson,
                                                              s.Mobile, s.CurrentBalance])).ToList();
            case "SALE":
                return (await (from h in db.SalesInvoices.AsNoTracking()
                               join c in db.Customers.AsNoTracking() on h.CustomerID equals c.CustomerID
                               where (h.InvoiceNumber.Contains(txt) || c.CustomerName.Contains(txt) ||
                                      (c.CustomerNameEn != null && c.CustomerNameEn.Contains(txt)) || (c.Mobile != null && c.Mobile.Contains(txt)))
                                     && h.InvoiceDate >= start && h.InvoiceDate < end
                               orderby h.InvoiceDate descending
                               select new { h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, c.CustomerName, c.CustomerNameEn, h.TotalAmount,
                                            h.RemainingAmount }).Take(MaxRows).ToListAsync())
                    .Select(h => new SearchRow(h.SalesInvoiceID, [h.InvoiceNumber, h.InvoiceDate,
                                                                  english ? h.CustomerNameEn ?? h.CustomerName : h.CustomerName,
                                                                  h.TotalAmount, h.RemainingAmount])).ToList();
            case "PURCHASE":
                return (await (from h in db.PurchaseInvoices.AsNoTracking()
                               join s in db.Suppliers.AsNoTracking() on h.SupplierID equals s.SupplierID
                               where (h.InvoiceNumber.Contains(txt) || (h.SupplierInvoiceNo != null && h.SupplierInvoiceNo.Contains(txt)) ||
                                      s.SupplierName.Contains(txt) || (s.SupplierNameEn != null && s.SupplierNameEn.Contains(txt)))
                                     && h.InvoiceDate >= start && h.InvoiceDate < end
                               orderby h.InvoiceDate descending
                               select new { h.PurchaseInvoiceID, h.InvoiceNumber, h.SupplierInvoiceNo, h.InvoiceDate, s.SupplierName,
                                            s.SupplierNameEn, h.TotalAmount }).Take(MaxRows).ToListAsync())
                    .Select(h => new SearchRow(h.PurchaseInvoiceID, [h.InvoiceNumber, h.SupplierInvoiceNo, h.InvoiceDate,
                                                                     english ? h.SupplierNameEn ?? h.SupplierName : h.SupplierName,
                                                                     h.TotalAmount])).ToList();
            default:
                return (await db.Products.AsNoTracking()
                    .Where(p => p.ProductName.Contains(txt) || (p.ProductCode != null && p.ProductCode.Contains(txt)) ||
                                (p.Barcode != null && p.Barcode.Contains(txt)) || (p.ProductNameEn != null && p.ProductNameEn.Contains(txt)) ||
                                p.ProductID == num)
                    .OrderBy(p => p.ProductName).Take(MaxRows)
                    .Select(p => new { p.ProductID, p.ProductCode, p.Barcode, p.ProductName, p.CurrentQuantity, p.SellingPrice }).ToListAsync())
                    .Select(p => new SearchRow(p.ProductID, [p.ProductCode, p.Barcode, p.ProductName, p.CurrentQuantity, p.SellingPrice])).ToList();
        }
    }

    /// <summary>The count line lblCount of RunSearch (the web opens a result with one click).</summary>
    public static string CountText(int n) => n.ToString(CultureInfo.InvariantCulture) + " نتيجة";
}
