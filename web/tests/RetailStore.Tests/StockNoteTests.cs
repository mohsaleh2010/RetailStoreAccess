using System.Net;
using System.Net.Http.Json;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Printing;

namespace RetailStore.Tests;

/// <summary>modStockNotes (delivery and receipt notes, their invoice) and modLabels (barcode labels) in C# (plan 8, batch 8C-2,
/// docs/93): the cases of TestStockNotes and TestLabels.</summary>
public class StockNoteTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public StockNoteService Notes => new(Db, Db.Permissions);
        public int Product, Customer, Supplier;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var p = new Products { ProductCode = "TEST-SN-P", Barcode = "6281000000014", ProductName = "TEST صنف الأذون", SellingPrice = 23,
                                   PurchasePrice = 8 };
            var c = new Customers { CustomerName = "TEST عميل الأذون" };
            var s = new Suppliers { SupplierName = "TEST مورد الأذون" };
            db.AddRange(p, c, s);
            db.SaveChanges();
            (Product, Customer, Supplier) = (p.ProductID, c.CustomerID, s.SupplierID);
        }

        public async Task StockInAsync(decimal qty, decimal cost)
        {
            await using var db = Db.CreateDbContext();
            await SalesService.ApplyStockMovementAsync(db, TestDb.Admin, Product, qty, 2, cost, "MANUAL", 0, "TEST", 1, recalcAverage: true);
        }

        public async Task<(decimal Qty, decimal Avg)> ProductAsync()
        {
            await using var db = Db.CreateDbContext();
            var p = await db.Products.AsNoTracking().FirstAsync(x => x.ProductID == Product);
            return (p.CurrentQuantity, p.AverageCost);
        }

        public void Dispose() => Db.Dispose();
    }

    private static StockNoteRequest Note(string type, int party, params StockNoteLineInput[] lines) => new(type, 1, party, "TEST", lines);

    [Fact]
    public async Task A_delivery_leaves_at_the_average_cost_and_its_invoice_moves_no_stock()
    {
        using var s = new Store();
        await s.StockInAsync(10, 6);
        var r = await s.Notes.CreateNoteAsync(TestDb.Admin, Note("DELIVERY", s.Customer, new StockNoteLineInput(null, s.Product, 4, 23)));
        Assert.Equal(SaveStatus.Saved, r.Status);
        Assert.Equal(SaveStatus.Saved, (await s.Notes.PostNoteAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal((6m, 6m), await s.ProductAsync());
        await using (var db = s.Db.CreateDbContext())
        {
            var move = await db.InventoryTransactions.SingleAsync(t => t.ReferenceType == "STOCK_NOTE");
            Assert.Equal((-4m, 6m, StockNoteService.TtDeliveryNote), (move.Quantity, move.UnitCost, move.TransactionTypeID));
        }
        // unposting gives the goods back, posting again takes them
        Assert.Equal(SaveStatus.Saved, (await s.Notes.UnpostNoteAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal((10m, 6m), await s.ProductAsync());
        Assert.Equal(SaveStatus.Saved, (await s.Notes.PostNoteAsync(TestDb.Admin, r.Id)).Status);

        var inv = await s.Notes.InvoiceNoteAsync(TestDb.Admin, r.Id, new NoteInvoiceRequest("CREDIT", null));
        Assert.Equal(SaveStatus.Saved, inv.Status);
        Assert.Equal((6m, 6m), await s.ProductAsync());                    // the stock moved once, with the note
        var view = (await s.Notes.NoteAsync(r.Id, false))!;
        Assert.Equal(("INVOICED", inv.InvoiceID, inv.InvoiceNumber), (view.Status, view.InvoiceID ?? 0, view.InvoiceNumber));
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal(inv.InvoiceID, (await db.StockNotes.AsNoTracking().FirstAsync(x => x.StockNoteID == r.Id)).SalesInvoiceID);
            var line = await db.SalesInvoiceDetails.AsNoTracking().SingleAsync(x => x.SalesInvoiceID == inv.InvoiceID);
            Assert.Equal((4m, 20m, 6m), (line.Quantity, line.UnitPrice, line.UnitCost));   // 23 with VAT
            Assert.Single(await db.InventoryTransactions.Where(t => t.ProductID == s.Product && t.Quantity < 0).ToListAsync());
            Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "STOCK_NOTE_INVOICE"));
        }
        // a note gets one invoice; an invoiced note is not unposted
        Assert.Equal("تصدر الفاتورة من إذن مُرحَّل لم تصدر فاتورته.",
                     (await s.Notes.InvoiceNoteAsync(TestDb.Admin, r.Id, new NoteInvoiceRequest("CREDIT", null))).Message);
        Assert.NotEqual(SaveStatus.Saved, (await s.Notes.UnpostNoteAsync(TestDb.Admin, r.Id)).Status);
    }

    [Fact]
    public async Task A_receipt_enters_at_its_price_and_its_purchase_invoice_keeps_the_stock()
    {
        using var s = new Store();
        await s.StockInAsync(10, 6);
        var r = await s.Notes.CreateNoteAsync(TestDb.Admin, Note("RECEIPT", s.Supplier, new StockNoteLineInput(null, s.Product, 10, 10)));
        Assert.Equal(SaveStatus.Saved, (await s.Notes.PostNoteAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal((20m, 8m), await s.ProductAsync());
        var inv = await s.Notes.InvoiceNoteAsync(TestDb.Admin, r.Id, new NoteInvoiceRequest("CREDIT", "TEST-SUP-1"));
        Assert.Equal(SaveStatus.Saved, inv.Status);
        Assert.Equal((20m, 8m), await s.ProductAsync());
        await using var db = s.Db.CreateDbContext();
        Assert.Equal(inv.InvoiceID, (await db.StockNotes.AsNoTracking().FirstAsync(x => x.StockNoteID == r.Id)).PurchaseInvoiceID);
        Assert.Equal("INVOICED", (await db.StockNotes.AsNoTracking().FirstAsync(x => x.StockNoteID == r.Id)).Status);
    }

    [Fact]
    public async Task The_checks_and_messages_are_those_of_access()
    {
        using var s = new Store();
        await s.StockInAsync(2, 6);
        var draft = await s.Notes.CreateNoteAsync(TestDb.Admin, Note("DELIVERY", s.Customer));
        Assert.Equal(SaveStatus.Saved, draft.Status);
        Assert.NotEqual(SaveStatus.Saved, (await s.Notes.PostNoteAsync(TestDb.Admin, draft.Id)).Status);
        Assert.Equal("تصدر الفاتورة من إذن مُرحَّل لم تصدر فاتورته.",
                     (await s.Notes.InvoiceNoteAsync(TestDb.Admin, draft.Id, new NoteInvoiceRequest("CREDIT", null))).Message);
        // more than the stock of the warehouse is refused, the note stays a draft
        var big = await s.Notes.CreateNoteAsync(TestDb.Admin, Note("DELIVERY", s.Customer, new StockNoteLineInput(null, s.Product, 99, 23)));
        Assert.NotEqual(SaveStatus.Saved, (await s.Notes.PostNoteAsync(TestDb.Admin, big.Id)).Status);
        Assert.Equal("DRAFT", (await s.Notes.NoteAsync(big.Id, false))!.Status);
        // a draft is deleted, a posted note is not
        Assert.Equal(SaveStatus.Saved, (await s.Notes.DeleteNoteAsync(TestDb.Admin, big.Id)).Status);
        Assert.Null(await s.Notes.NoteAsync(big.Id, false));
        // a delivery starts from the selling price, a receipt from the purchase price
        Assert.Equal(23m, await s.Notes.StartPriceAsync("DELIVERY", s.Customer, s.Product));
        Assert.Equal(8m, await s.Notes.StartPriceAsync("RECEIPT", s.Supplier, s.Product));
    }

    [Fact]
    public async Task A_sale_or_purchase_with_a_note_must_hold_the_lines_of_the_note()
    {
        using var s = new Store();
        await s.StockInAsync(10, 6);
        var r = await s.Notes.CreateNoteAsync(TestDb.Admin, Note("DELIVERY", s.Customer, new StockNoteLineInput(null, s.Product, 4, 23)));
        await s.Notes.PostNoteAsync(TestDb.Admin, r.Id);
        var sales = new SalesService(s.Db, s.Db.Permissions);
        var wrong = new SaleRequest(s.Customer, "CREDIT", null, 0, null, "", [new CartLine(s.Product, 4, 23), new CartLine(s.Product, 1, 23)]);
        Assert.Equal("أسطر الفاتورة ليست أسطر الإذن.", (await sales.PostSaleAsync(TestDb.Admin, wrong, stockNoteId: r.Id)).Message);
        var purchases = new PurchaseService(s.Db, s.Db.Permissions);
        var buy = new PurchaseRequest(s.Supplier, null, DateTime.Today, "CREDIT", null, true, 0, null, "", [new PurchaseLine(s.Product, 4, 8)]);
        Assert.NotEqual(SaveStatus.Saved, (await purchases.PostPurchaseAsync(TestDb.Admin, buy, stockNoteId: r.Id)).Status);
    }

    [Fact]
    public void The_barcode_patterns_are_those_of_the_python_mirror()
    {
        foreach (var (code, modules) in Vectors.Barcodes)
        {
            Assert.Equal(modules, Barcode.Pattern(code));
        }
        Assert.True(Barcode.EanCheckOk("6281000000014"));
        Assert.False(Barcode.EanCheckOk("6281000000015"));
        Assert.Equal("P-1", Barcode.LabelCode("سكر", "P-1"));
        Assert.Equal((1, 3, 500), (Barcode.UnitsToCopies(0.4m), Barcode.UnitsToCopies(2.5m), Barcode.UnitsToCopies(9999)));
    }

    [Fact]
    public void The_label_layout_places_the_lines_and_fits_the_bars()
    {
        var l = LabelLayout.For(38, 25, 10, 0.25, 7, "STORE", "NAME", "BARCODE", "PRICE");
        Assert.Equal(4, l.Lines.Count);
        Assert.Equal(1, l.Lines[0].Top, 3);
        Assert.True(l.Lines.All(x => x.Top >= 0 && x.Top + x.Height <= 25 + 1e-9));
        Assert.True(l.BarTop > l.Lines[1].Top + l.Lines[1].Height && l.BarTop + l.BarHeight < l.Lines[3].Top);
        var (module, left) = l.Bars(95);                                  // EAN-13 fits at 0.25 mm
        Assert.Equal(0.25, module, 6);
        Assert.True(left >= l.BarLeft);
        var narrow = LabelLayout.For(20, 25, 10, 0.5, 7, "NONE", "NONE", "NONE", "NONE");
        var (m2, _) = narrow.Bars(95);
        Assert.True(m2 * (95 + 14) <= narrow.BarWidth + 1e-9);
        Assert.Equal(10, narrow.BarHeight, 6);
    }

    [Fact]
    public async Task The_labels_api_gives_the_bars_and_refuses_an_empty_list()
    {
        using var host = new ApiHost();
        var client = await host.AdminAsync();
        int product;
        await using (var db = host.Db.CreateDbContext())
        {
            var p = new Products { ProductCode = "TEST-LBL", Barcode = "6281000000014", ProductName = "TEST ملصق", SellingPrice = 5 };
            db.Add(p);
            db.SaveChanges();
            product = p.ProductID;
        }
        var empty = await client.PostAsJsonAsync("/api/v1/barcode-labels", Array.Empty<object>());
        Assert.Equal(HttpStatusCode.UnprocessableEntity, empty.StatusCode);
        var ok = await client.PostAsJsonAsync("/api/v1/barcode-labels", new[] { new { ProductID = product, Copies = 3 } });
        Assert.Equal(HttpStatusCode.OK, ok.StatusCode);
        var rows = await ok.Content.ReadFromJsonAsync<List<RetailStore.Web.Api.StockNotesApi.LabelRow>>();
        Assert.Equal(("6281000000014", 95, 3), (rows![0].Code, rows[0].Pattern.Length, rows[0].Copies));
        var notes = await client.GetAsync("/api/v1/stock-notes");
        Assert.Equal(HttpStatusCode.OK, notes.StatusCode);
    }
}
