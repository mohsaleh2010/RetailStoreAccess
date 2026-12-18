using Microsoft.EntityFrameworkCore;
using RetailStore.Domain.Dashboard;

namespace RetailStore.Data.Services;

/// <summary>A point of a chart: its label and value (an amount with DASHBOARD_FINANCIAL, else a count or a quantity).</summary>
public sealed record ChartPoint(string Label, double Value);

/// <summary>A chart of the dashboard: its points and whether the values are amounts (hidden without DASHBOARD_FINANCIAL: then
/// the chart counts documents or quantities).</summary>
public sealed record ChartData(IReadOnlyList<ChartPoint> Points, bool Amounts);

/// <summary>A row of a list card: its text, the line under it, the value on its side and the page it opens.</summary>
public sealed record WidgetRow(string Title, string Sub, string Value, string? Route, bool Warning = false);

/// <summary>The charts and list cards of the dashboard (docs/89 4.5, docs/94), each from the tables Access writes: sales over time
/// (qrySalesDocuments: invoices less returns), the month sales by payment method, the products sold most this month, the open
/// invoices by age (modAging buckets on the due date), the products at or under their minimum (LowStockQuery), the last invoices
/// (in the warehouse scope, docs/92), the open customer orders, the transfers waiting for this user, the rejected e-invoices.
/// Without DASHBOARD_FINANCIAL the amounts are not given: counts and quantities take their place.</summary>
public sealed class DashboardWidgetService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, StockService stock)
{
    private static string Money(decimal v) => v.ToString("#,0.00", System.Globalization.CultureInfo.InvariantCulture);

    private static string Day(DateTime d) => d.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>The widgets the user may see, in his order (DashboardWidgets.Read of his preference, each checked against the
    /// permission of its Access form).</summary>
    public async Task<List<DashboardWidget>> VisibleAsync(int employeeId, IReadOnlyList<string> keys)
    {
        var list = new List<DashboardWidget>();
        foreach (var w in keys.Select(DashboardWidgets.Find).OfType<DashboardWidget>())
        {
            if (w.FormName is null || await permissions.CanOpenScreenAsync(employeeId, w.FormName))
            {
                list.Add(w);
            }
        }
        return list;
    }

    /// <summary>Every widget the user may add (for the choice of cards).</summary>
    public Task<List<DashboardWidget>> AvailableAsync(int employeeId) => VisibleAsync(employeeId, DashboardWidgets.All.Select(w => w.Key).ToList());

    /// <summary>The sales of each of the last days (the invoices less the returns of the day).</summary>
    public async Task<ChartData> SalesByDayAsync(int employeeId, DateTime today, int days = 30)
    {
        bool money = await permissions.HasPermissionAsync(employeeId, "DASHBOARD_FINANCIAL");
        await using var db = await factory.CreateDbContextAsync();
        var start = today.Date.AddDays(1 - days);
        var end = today.Date.AddDays(1);
        var inv = await db.SalesInvoices.AsNoTracking().Where(h => h.InvoiceDate >= start && h.InvoiceDate < end)
            .Select(h => new { h.InvoiceDate, h.TotalAmount }).ToListAsync();
        var ret = await db.SalesReturns.AsNoTracking().Where(r => r.ReturnDate >= start && r.ReturnDate < end)
            .Select(r => new { r.ReturnDate, r.TotalAmount }).ToListAsync();
        var points = Enumerable.Range(0, days).Select(i => start.AddDays(i)).Select(d => new ChartPoint(
            d.ToString("MM-dd", System.Globalization.CultureInfo.InvariantCulture),
            money
                ? (double)(inv.Where(x => x.InvoiceDate.Date == d).Sum(x => x.TotalAmount) - ret.Where(x => x.ReturnDate.Date == d).Sum(x => x.TotalAmount))
                : inv.Count(x => x.InvoiceDate.Date == d))).ToList();
        return new ChartData(points, money);
    }

    /// <summary>The sales of the month by payment method; a credit invoice is "آجل".</summary>
    public async Task<ChartData> SalesByPaymentAsync(int employeeId, DateTime today, bool english)
    {
        bool money = await permissions.HasPermissionAsync(employeeId, "DASHBOARD_FINANCIAL");
        await using var db = await factory.CreateDbContextAsync();
        var month = new DateTime(today.Year, today.Month, 1);
        var end = today.Date.AddDays(1);
        var rows = await (from h in db.SalesInvoices.AsNoTracking()
                          join m in db.PaymentMethods on h.PaymentMethodID equals m.PaymentMethodID into ms
                          from m in ms.DefaultIfEmpty()
                          where h.InvoiceDate >= month && h.InvoiceDate < end
                          select new { h.PaymentType, Name = m == null ? null : m.MethodName, NameEn = m == null ? null : m.MethodNameEn, h.TotalAmount })
            .ToListAsync();
        var points = rows.GroupBy(r => r.PaymentType == "CREDIT" ? Credit : (english && !string.IsNullOrEmpty(r.NameEn) ? r.NameEn : r.Name ?? Cash))
            .Select(g => new ChartPoint(g.Key, money ? (double)g.Sum(x => x.TotalAmount) : g.Count()))
            .OrderByDescending(p => p.Value).ToList();
        return new ChartData(points, money);
    }

    public const string Credit = "آجل", Cash = "نقدي";

    /// <summary>The products sold most this month: by net amount with DASHBOARD_FINANCIAL, else by pieces.</summary>
    public async Task<ChartData> TopProductsAsync(int employeeId, DateTime today, bool english, int count = 8)
    {
        bool money = await permissions.HasPermissionAsync(employeeId, "DASHBOARD_FINANCIAL");
        await using var db = await factory.CreateDbContextAsync();
        var month = new DateTime(today.Year, today.Month, 1);
        var end = today.Date.AddDays(1);
        var rows = await (from d in db.SalesInvoiceDetails.AsNoTracking()
                          join h in db.SalesInvoices on d.SalesInvoiceID equals h.SalesInvoiceID
                          join p in db.Products on d.ProductID equals p.ProductID
                          where h.InvoiceDate >= month && h.InvoiceDate < end
                          select new { p.ProductID, p.ProductName, p.ProductNameEn, Pieces = (double)d.Quantity * (double)d.UnitFactor, d.NetAmount })
            .ToListAsync();
        var points = rows.GroupBy(r => r.ProductID)
            .Select(g => new ChartPoint(english && !string.IsNullOrEmpty(g.First().ProductNameEn) ? g.First().ProductNameEn! : g.First().ProductName,
                                        money ? (double)g.Sum(x => x.NetAmount) : g.Sum(x => x.Pieces)))
            .OrderByDescending(p => p.Value).Take(count).ToList();
        return new ChartData(points, money);
    }

    /// <summary>What is still unpaid on the sales invoices by the age of its due date (DueDate, else the invoice date and the
    /// customer's payment terms), in the buckets of DashboardWidgets.AgeBuckets; the number of invoices without the figures.</summary>
    public async Task<ChartData> AgingAsync(int employeeId, DateTime today)
    {
        bool money = await permissions.HasPermissionAsync(employeeId, "DASHBOARD_FINANCIAL");
        await using var db = await factory.CreateDbContextAsync();
        var rows = await (from h in db.SalesInvoices.AsNoTracking()
                          join c in db.Customers on h.CustomerID equals c.CustomerID
                          where h.RemainingAmount > 0
                          select new { h.InvoiceDate, h.DueDate, Terms = c.PaymentTermsDays, h.RemainingAmount }).ToListAsync();
        var aged = rows.Select(r => new
        {
            Days = Math.Max(0, (int)(today.Date - (r.DueDate ?? r.InvoiceDate.Date.AddDays(r.Terms ?? 0)).Date).TotalDays),
            r.RemainingAmount,
        }).ToList();
        var points = DashboardWidgets.AgeBuckets.Select(b =>
        {
            var inBucket = aged.Where(a => a.Days >= b.From && a.Days <= b.To).ToList();
            return new ChartPoint(b.Caption, money ? (double)inBucket.Sum(a => a.RemainingAmount) : inBucket.Count);
        }).ToList();
        return new ChartData(points, money);
    }

    /// <summary>LowStockQuery: the shortest first.</summary>
    public async Task<List<WidgetRow>> LowStockAsync(bool english, int count = 8)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.Products.AsNoTracking().Where(p => p.IsActive && p.TrackStock && p.CurrentQuantity <= p.MinimumQuantity)
            .Select(p => new { p.ProductID, p.ProductName, p.ProductNameEn, p.ProductCode, p.CurrentQuantity, p.MinimumQuantity }).ToListAsync();
        return rows.OrderByDescending(p => p.MinimumQuantity - p.CurrentQuantity).ThenBy(p => p.ProductName).Take(count)
            .Select(p => new WidgetRow(english && !string.IsNullOrEmpty(p.ProductNameEn) ? p.ProductNameEn : p.ProductName, p.ProductCode,
                                       Qty(p.CurrentQuantity) + " / " + Qty(p.MinimumQuantity), "products/" + p.ProductID, p.CurrentQuantity <= 0))
            .ToList();
    }

    private static string Qty(decimal v) => v.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>The last sales invoices, in the user's warehouse scope; the amount only with DASHBOARD_FINANCIAL.</summary>
    public async Task<List<WidgetRow>> LastInvoicesAsync(int employeeId, int count = 8)
    {
        bool money = await permissions.HasPermissionAsync(employeeId, "DASHBOARD_FINANCIAL");
        var scope = await permissions.ScopeAsync(employeeId);
        await using var db = await factory.CreateDbContextAsync();
        var q = from h in db.SalesInvoices.AsNoTracking()
                join c in db.Customers on h.CustomerID equals c.CustomerID into cs
                from c in cs.DefaultIfEmpty()
                select new { h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.TotalAmount, h.RemainingAmount, h.WarehouseID, Customer = c == null ? "" : c.CustomerName };
        if (scope.Warehouse is { } w)
        {
            q = q.Where(x => x.WarehouseID == w);
        }
        var rows = await q.OrderByDescending(x => x.InvoiceDate).ThenByDescending(x => x.SalesInvoiceID).Take(count).ToListAsync();
        return rows.Select(x => new WidgetRow(x.InvoiceNumber, Day(x.InvoiceDate) + " · " + x.Customer, money ? Money(x.TotalAmount) : "",
                                              "sales/" + x.SalesInvoiceID, x.RemainingAmount > 0)).ToList();
    }

    /// <summary>The customer orders still open (qrySalesOrderLineStatus: draft, approved, preparing, partly delivered), oldest first.</summary>
    public async Task<List<WidgetRow>> PendingOrdersAsync(int count = 8)
    {
        string[] open = ["DRAFT", "APPROVED", "PREPARING", "PARTIAL"];
        await using var db = await factory.CreateDbContextAsync();
        var rows = await (from o in db.SalesOrders.AsNoTracking()
                          join c in db.Customers on o.CustomerID equals c.CustomerID
                          where open.Contains(o.Status)
                          orderby o.OrderDate, o.SalesOrderID
                          select new { o.OrderNumber, o.OrderDate, o.RequiredDate, o.Status, c.CustomerName }).Take(count).ToListAsync();
        return rows.Select(o => new WidgetRow(o.OrderNumber, Day(o.OrderDate) + " · " + o.CustomerName, StatusText(o.Status), null,
                                              o.RequiredDate is { } r && r.Date < DateTime.Today)).ToList();
    }

    /// <summary>The Arabic of a status of SalesOrders (frmSalesOrder).</summary>
    public static string StatusText(string status) => status switch
    {
        "DRAFT" => "مسودة", "APPROVED" => "معتمدة", "PREPARING" => "قيد التجهيز", "PARTIAL" => "مسلّمة جزئيًا", _ => status,
    };

    /// <summary>The stock transfers sent to a warehouse whose receipt this user confirms (modWarehouses.CanReceiveIn).</summary>
    public async Task<List<WidgetRow>> TransfersInAsync(int employeeId, bool english, int count = 8)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await (from t in db.StockTransfers.AsNoTracking()
                          join f in db.Warehouses on t.FromWarehouseID equals f.WarehouseID
                          join w in db.Warehouses on t.ToWarehouseID equals w.WarehouseID
                          where t.Status == "SENT" && t.InTransit
                          orderby t.TransferDate, t.StockTransferID
                          select new { t.TransferNumber, t.TransferDate, t.ToWarehouseID, From = english && f.WarehouseNameEn != null ? f.WarehouseNameEn : f.WarehouseName,
                                       To = english && w.WarehouseNameEn != null ? w.WarehouseNameEn : w.WarehouseName }).ToListAsync();
        var list = new List<WidgetRow>();
        foreach (var t in rows)
        {
            if (list.Count < count && await stock.CanReceiveInAsync(db, employeeId, t.ToWarehouseID))
            {
                list.Add(new WidgetRow(t.TransferNumber, Day(t.TransferDate) + " · " + t.From + " ← " + t.To, "", "transfers"));
            }
        }
        return list;
    }

    /// <summary>The documents the e-invoicing platform refused (REJECTED, INVALID), newest first.</summary>
    public async Task<List<WidgetRow>> RejectedEInvoicesAsync(int count = 8)
    {
        string[] bad = ["REJECTED", "INVALID"];
        await using var db = await factory.CreateDbContextAsync();
        var sales = await db.SalesInvoices.AsNoTracking().Where(h => bad.Contains(h.ZatcaStatus))
            .OrderByDescending(h => h.InvoiceDate).Take(count)
            .Select(h => new { h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.EInvoiceError }).ToListAsync();
        var returns = await db.SalesReturns.AsNoTracking().Where(r => bad.Contains(r.ZatcaStatus))
            .OrderByDescending(r => r.ReturnDate).Take(count)
            .Select(r => new { r.ReturnNumber, r.ReturnDate, r.EInvoiceError }).ToListAsync();
        return sales.Select(h => (h.InvoiceDate, Row: new WidgetRow(h.InvoiceNumber, Day(h.InvoiceDate), Short(h.EInvoiceError), "sales/" + h.SalesInvoiceID, true)))
            .Concat(returns.Select(r => (Date: r.ReturnDate, Row: new WidgetRow(r.ReturnNumber, Day(r.ReturnDate), Short(r.EInvoiceError), "sales-returns", true))))
            .OrderByDescending(x => x.Item1).Take(count).Select(x => x.Row).ToList();
    }

    private static string Short(string? s) => string.IsNullOrEmpty(s) ? "" : s.Length <= 60 ? s : s[..60] + "…";
}
