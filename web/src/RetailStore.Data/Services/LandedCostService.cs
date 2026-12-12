using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Domain.Common;

namespace RetailStore.Data.Services;

/// <summary>The header of a landed cost document (frmLandedCosts): the VAT is in the currency of the document.</summary>
public sealed record LandedCostRequest(int PurchaseInvoiceID, int SupplierID, string? SupplierInvoiceNo, string Method,
                                       string? CurrencyCode = null, decimal ExchangeRate = 1, decimal ForeignTax = 0, string? Notes = null);

/// <summary>A charge of a document, in its currency. ChargeType: FREIGHT, CUSTOMS, CLEARANCE, INSURANCE, OTHER.</summary>
public sealed record LandedChargeRequest(string ChargeType, decimal Amount, string? Description = null);

/// <summary>A document of LandedCostListQuery.</summary>
public sealed record LandedCostRow(int LandedCostID, string CostNumber, DateTime CostDate, int PurchaseInvoiceID, string PurchaseNumber,
                                   int SupplierID, string SupplierName, string? SupplierInvoiceNo, string Method, string Status,
                                   decimal ChargesAmount, decimal Tax, decimal TotalAmount, string? CurrencyCode, decimal ExchangeRate,
                                   decimal ForeignTax, string? Notes);

public sealed record LandedChargeRow(int ChargeID, string ChargeType, string? Description, decimal ForeignAmount, decimal Amount);

/// <summary>The share of a line of the purchase invoice: on hand, stock part, cost of sales part and the averages are set
/// on posting.</summary>
public sealed record LandedLineRow(int LineID, int LineNumber, int ProductID, string ProductName, decimal Pieces, decimal LineValue,
                                   decimal Allocated, decimal PerPiece, decimal OnHandQty, decimal StockPart, decimal CostPart,
                                   decimal AvgBefore, decimal AvgAfter);

public sealed record LandedCostView(LandedCostRow Header, List<LandedChargeRow> Charges, List<LandedLineRow> Lines);

/// <summary>Landed costs (modLandedCost, docs/122, module 6 of docs/69) on the web: the same checks, their order and their
/// Arabic messages, the same rows. A document is the invoice of a service supplier on one purchase invoice; its charges are
/// spread over the lines whose product tracks stock by value or by quantity (the last line takes the rest). Posting: the part
/// of each share on the stock still on hand raises the average cost, carried by two moves per warehouse (type 15, LANDED_COST:
/// out at the old average, in at the new one); the rest went with the pieces sold (cost of sales, in the entry); the total is
/// added to the balance of the service supplier. Access builds the entry (qryJournalLandedCost) through SyncJournal.</summary>
public sealed class LandedCostService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string LandedForm = "frmLandedCosts";
    public const int TtLandedCost = 15;
    private const string NoPermission = "ليست لديك صلاحية تكاليف الاستيراد.";
    private const string NotDraft = "المستند غير موجود أو تم ترحيله.";
    private const string NoSupplier = "اختر مورد الخدمة (الشاحن أو المخلّص أو الجمارك).";
    private const string NoLines = "لا توجد في فاتورة الشراء أصناف تتابع المخزون.";
    private static readonly string[] ChargeTypes = ["FREIGHT", "CUSTOMS", "CLEARANCE", "INSURANCE", "OTHER"];

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, LandedForm);

    private async Task<string> SyncJournalAsync(ActingUser user) => journal is null ? "" : (await journal.SyncAsync(user)).Message;

    private async Task<bool> AllowedAsync(int employeeId) =>
        (await permissions.OpenProblemAsync(employeeId, LandedForm)).Length == 0 && await permissions.HasPermissionAsync(employeeId, "LANDED_COSTS");

    // ------------------------------------------------------------------ the rules

    /// <summary>LandedStockPart: the part of a share that stays on the stock still on hand.</summary>
    public static decimal StockPart(decimal share, decimal pieces, decimal onHand) =>
        onHand <= 0 ? 0 : onHand >= pieces ? share : MoneyMath.RoundMoney(share * onHand / pieces);

    /// <summary>LandedNewAverage.</summary>
    public static decimal NewAverage(decimal avg, decimal part, decimal onHand) =>
        onHand <= 0 || part == 0 ? avg : MoneyMath.RoundMoney(avg + part / onHand, 4);

    /// <summary>AllocateLandedCost: the share of each line (by its weight), every line but the last rounded to 2 decimals.</summary>
    public static List<decimal> Allocate(IReadOnlyList<decimal> weights, decimal total)
    {
        decimal whole = weights.Sum(), given = 0;
        var shares = new List<decimal>();
        for (int i = 0; i < weights.Count; i++)
        {
            if (i == weights.Count - 1)
            {
                shares.Add(total - given);
            }
            else
            {
                decimal s = MoneyMath.RoundMoney(total * weights[i] / whole);
                shares.Add(s);
                given += s;
            }
        }
        return shares;
    }

    private static async Task<string> BaseCurrencyAsync(RetailDbContext db)
    {
        var settings = await SettingsReader.ReadAsync(db);
        return string.IsNullOrWhiteSpace(settings.CurrencyCode) ? "SAR" : settings.CurrencyCode;
    }

    private static Task<bool> SupplierActiveAsync(RetailDbContext db, int supplierId) =>
        db.Suppliers.AnyAsync(s => s.IsActive && s.SupplierID == supplierId);

    // ------------------------------------------------------------------ the checks

    /// <summary>modLandedCost.LandedHeaderProblem.</summary>
    public async Task<string> HeaderProblemAsync(int employeeId, LandedCostRequest req)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية تكاليف الاستيراد.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.PurchaseInvoices.AnyAsync(h => h.PurchaseInvoiceID == req.PurchaseInvoiceID))
        {
            return "اختر فاتورة الشراء.";
        }
        if (!await SupplierActiveAsync(db, req.SupplierID))
        {
            return "اختر مورد الخدمة (الشاحن أو المخلّص أو الجمارك).";
        }
        if (req.Method is not ("VALUE" or "QTY"))
        {
            return "اختر طريقة التوزيع: بالقيمة أو بالكمية.";
        }
        string baseCurrency = await BaseCurrencyAsync(db);
        string code = string.IsNullOrWhiteSpace(req.CurrencyCode) ? baseCurrency : req.CurrencyCode.Trim();
        decimal rate = string.Equals(code, baseCurrency, StringComparison.OrdinalIgnoreCase) ? 1 : req.ExchangeRate;
        string msg = await SalesService.CurrencyProblemAsync(db, code, rate, baseCurrency);
        if (msg.Length == 0 && req.ForeignTax < 0)
        {
            msg = "الضريبة لا تكون سالبة.";
        }
        return msg;
    }

    /// <summary>modLandedCost.LandedChargeProblem.</summary>
    public async Task<string> ChargeProblemAsync(int employeeId, int landedCostId, LandedChargeRequest req)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية تكاليف الاستيراد.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.LandedCosts.AnyAsync(l => l.LandedCostID == landedCostId && l.Status == "DRAFT"))
        {
            return "المستند غير موجود أو تم ترحيله.";
        }
        if (!ChargeTypes.Contains(req.ChargeType))
        {
            return "اختر نوع التكلفة.";
        }
        return req.Amount <= 0 ? "المبلغ أكبر من صفر." : "";
    }

    /// <summary>The tracked lines of the purchase invoice of a document (LinesSql): id, product, pieces, value.</summary>
    private static async Task<List<(int DetailId, int ProductId, decimal Pieces, decimal Value)>> TrackedLinesAsync(RetailDbContext db, int purchaseId) =>
        (await (from d in db.PurchaseInvoiceDetails
                join p in db.Products on d.ProductID equals p.ProductID
                where d.PurchaseInvoiceID == purchaseId && p.TrackStock
                orderby d.LineNumber, d.PurchaseDetailID
                select new { d.PurchaseDetailID, d.ProductID, d.Quantity, d.UnitFactor, d.NetAmount }).ToListAsync())
        .Select(x => (x.PurchaseDetailID, x.ProductID, x.Quantity * x.UnitFactor, x.NetAmount)).ToList();

    /// <summary>modLandedCost.LandedAllocProblem.</summary>
    public async Task<string> AllocProblemAsync(int landedCostId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var l = await db.LandedCosts.AsNoTracking().FirstAsync(x => x.LandedCostID == landedCostId);
        var lines = await TrackedLinesAsync(db, l.PurchaseInvoiceID);
        decimal whole = l.Method == "QTY" ? lines.Sum(x => x.Pieces) : lines.Sum(x => x.Value);
        if (lines.Count == 0)
        {
            return "لا توجد في فاتورة الشراء أصناف تتابع المخزون.";
        }
        if (whole <= 0)
        {
            return l.Method == "QTY" ? NoLines : "قيمة أصناف فاتورة الشراء صفر: وزّع بالكمية.";
        }
        return "";
    }

    /// <summary>modLandedCost.LandedPostProblem.</summary>
    public async Task<string> PostProblemAsync(int employeeId, int landedCostId)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية تكاليف الاستيراد.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var l = await db.LandedCosts.AsNoTracking().FirstOrDefaultAsync(x => x.LandedCostID == landedCostId);
        if (l is null || l.Status != "DRAFT")
        {
            return "المستند غير موجود أو تم ترحيله.";
        }
        if (!await SupplierActiveAsync(db, l.SupplierID))
        {
            return "اختر مورد الخدمة (الشاحن أو المخلّص أو الجمارك).";
        }
        if (!await db.LandedCostCharges.AnyAsync(c => c.LandedCostID == landedCostId))
        {
            return "أضف تكاليف الشحن أو الجمارك أو التخليص أولًا.";
        }
        string msg = StockService.ClosedPeriodProblem(DateTime.Today, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        return msg.Length > 0 ? msg : await AllocProblemAsync(landedCostId);
    }

    /// <summary>modLandedCost.LandedMovedProduct: a product of the document that moved, or whose average changed, since it was
    /// posted; null = none.</summary>
    private static async Task<string?> MovedProductAsync(RetailDbContext db, int landedCostId)
    {
        var lines = await db.LandedCostLines.AsNoTracking().Where(x => x.LandedCostID == landedCostId)
                            .OrderByDescending(x => x.LineNumber).ToListAsync();
        foreach (var x in lines.Where(x => x.AvgAfter != x.AvgBefore))
        {
            int lastMove = await db.InventoryTransactions.Where(t => t.ReferenceType == "LANDED_COST" && t.ReferenceID == landedCostId
                                                                    && t.ProductID == x.ProductID)
                                   .Select(t => (int?)t.TransactionID).MaxAsync() ?? 0;
            var p = await db.Products.AsNoTracking().FirstAsync(q => q.ProductID == x.ProductID);
            decimal lastAfter = lines.Where(y => y.ProductID == x.ProductID).OrderByDescending(y => y.LineNumber).First().AvgAfter;
            if (await db.InventoryTransactions.AnyAsync(t => t.ProductID == x.ProductID && t.TransactionID > lastMove) || p.AverageCost != lastAfter)
            {
                return p.ProductName;
            }
        }
        return null;
    }

    /// <summary>modLandedCost.LandedUnpostProblem.</summary>
    public async Task<string> UnpostProblemAsync(int employeeId, int landedCostId)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية تكاليف الاستيراد.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var l = await db.LandedCosts.AsNoTracking().FirstOrDefaultAsync(x => x.LandedCostID == landedCostId);
        if (l is null || l.Status != "POSTED")
        {
            return "المستند ليس مُرحَّلًا.";
        }
        string msg = StockService.ClosedPeriodProblem(l.CostDate, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        if (msg.Length > 0)
        {
            return msg;
        }
        string? moved = await MovedProductAsync(db, landedCostId);
        return moved is null ? "" : "تحرّك الصنف " + moved + " بعد ترحيل تكاليف الاستيراد عليه، فلا يُلغى ترحيلها.";
    }

    // ------------------------------------------------------------------ the document and its charges

    /// <summary>modLandedCost.LandedTotals: the charges, the total and the foreign total of a document.</summary>
    private static async Task TotalsAsync(RetailDbContext db, LandedCosts l, decimal foreignTax)
    {
        var charges = await db.LandedCostCharges.Where(c => c.LandedCostID == l.LandedCostID).ToListAsync();
        l.ChargesAmount = charges.Sum(c => c.Amount);
        l.TotalAmount = l.ChargesAmount + l.Tax;
        l.ForeignAmount = charges.Sum(c => c.ForeignAmount) + foreignTax;
    }

    private static async Task<decimal> ForeignTaxAsync(RetailDbContext db, LandedCosts l) =>
        l.ForeignAmount - (await db.LandedCostCharges.Where(c => c.LandedCostID == l.LandedCostID).Select(c => c.ForeignAmount).ToListAsync()).Sum();

    /// <summary>modLandedCost.AllocateLandedCost: the lines of a draft again.</summary>
    private static async Task AllocateAsync(RetailDbContext db, LandedCosts l)
    {
        db.LandedCostLines.RemoveRange(await db.LandedCostLines.Where(x => x.LandedCostID == l.LandedCostID).ToListAsync());
        await db.SaveChangesAsync();
        var lines = await TrackedLinesAsync(db, l.PurchaseInvoiceID);
        var weights = lines.Select(x => l.Method == "QTY" ? x.Pieces : x.Value).ToList();
        if (lines.Count == 0 || weights.Sum() <= 0)
        {
            return;
        }
        var shares = Allocate(weights, l.ChargesAmount);
        for (int i = 0; i < lines.Count; i++)
        {
            db.LandedCostLines.Add(new LandedCostLines
            {
                LandedCostID = l.LandedCostID, LineNumber = (short)(i + 1), PurchaseDetailID = lines[i].DetailId, ProductID = lines[i].ProductId,
                Pieces = lines[i].Pieces, LineValue = lines[i].Value, Allocated = shares[i],
            });
        }
        await db.SaveChangesAsync();
    }

    /// <summary>modLandedCost.SaveLandedCost: a new draft (id 0) or a draft changed; the charges are converted again at the rate.</summary>
    public async Task<StockResult> SaveAsync(ActingUser user, int landedCostId, LandedCostRequest req)
    {
        string msg = await HeaderProblemAsync(user.EmployeeID, req);
        await using var db = await factory.CreateDbContextAsync();
        LandedCosts? l = null;
        if (msg.Length == 0 && landedCostId > 0)
        {
            l = await db.LandedCosts.FirstOrDefaultAsync(x => x.LandedCostID == landedCostId);
            if (l is null || l.Status != "DRAFT")
            {
                msg = NotDraft;
            }
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        string baseCurrency = await BaseCurrencyAsync(db);
        string code = string.IsNullOrWhiteSpace(req.CurrencyCode) ? baseCurrency : req.CurrencyCode.Trim();
        decimal rate = string.Equals(code, baseCurrency, StringComparison.OrdinalIgnoreCase) ? 1 : req.ExchangeRate;
        await using var tx = await db.Database.BeginTransactionAsync();
        if (l is null)
        {
            l = new LandedCosts
            {
                CostNumber = await NumberSequences.NextNumberAsync(db, "LANDED_COST"), CostDate = DateTime.Now, Status = "DRAFT",
                EmployeeID = user.EmployeeID,
            };
            db.LandedCosts.Add(l);
        }
        l.PurchaseInvoiceID = req.PurchaseInvoiceID;
        l.SupplierID = req.SupplierID;
        l.SupplierInvoiceNo = string.IsNullOrWhiteSpace(req.SupplierInvoiceNo) ? null : Cut(req.SupplierInvoiceNo.Trim(), 30);
        l.Method = req.Method;
        l.CurrencyCode = code;
        l.ExchangeRate = rate;
        l.Tax = MoneyMath.RoundMoney(req.ForeignTax * rate);
        l.Notes = string.IsNullOrWhiteSpace(req.Notes) ? null : Cut(req.Notes.Trim(), 255);
        await db.SaveChangesAsync();
        foreach (var c in await db.LandedCostCharges.Where(c => c.LandedCostID == l.LandedCostID).ToListAsync())
        {
            c.Amount = MoneyMath.RoundMoney(c.ForeignAmount * rate);
        }
        await db.SaveChangesAsync();
        await TotalsAsync(db, l, req.ForeignTax);
        Audit.LogAction(db, user, landedCostId == 0 ? "LANDED_COST_NEW" : "LANDED_COST_EDIT", "LandedCosts", l.LandedCostID.ToString());
        await db.SaveChangesAsync();
        await AllocateAsync(db, l);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", l.LandedCostID, l.CostNumber);
    }

    private static string Cut(string s, int n) => s.Length > n ? s[..n] : s;

    /// <summary>modLandedCost.AddLandedCharge.</summary>
    public async Task<StockResult> AddChargeAsync(ActingUser user, int landedCostId, LandedChargeRequest req)
    {
        string msg = await ChargeProblemAsync(user.EmployeeID, landedCostId, req);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var l = await db.LandedCosts.FirstAsync(x => x.LandedCostID == landedCostId);
        decimal foreignTax = await ForeignTaxAsync(db, l);
        await using var tx = await db.Database.BeginTransactionAsync();
        var c = new LandedCostCharges
        {
            LandedCostID = landedCostId, ChargeType = req.ChargeType,
            Description = string.IsNullOrWhiteSpace(req.Description) ? null : Cut(req.Description.Trim(), 100),
            ForeignAmount = req.Amount, Amount = MoneyMath.RoundMoney(req.Amount * l.ExchangeRate),
        };
        db.LandedCostCharges.Add(c);
        await db.SaveChangesAsync();
        await TotalsAsync(db, l, foreignTax);
        await db.SaveChangesAsync();
        await AllocateAsync(db, l);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", c.ChargeID, l.CostNumber);
    }

    /// <summary>modLandedCost.RemoveLandedCharge.</summary>
    public async Task<StockResult> RemoveChargeAsync(ActingUser user, int chargeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.LandedCostCharges.FirstOrDefaultAsync(x => x.ChargeID == chargeId);
        if (!await AllowedAsync(user.EmployeeID))
        {
            return StockResult.Refused(NoPermission);
        }
        var l = c is null ? null : await db.LandedCosts.FirstOrDefaultAsync(x => x.LandedCostID == c.LandedCostID);
        if (c is null || l is null || l.Status != "DRAFT")
        {
            return StockResult.Refused(NotDraft);
        }
        decimal foreignTax = await ForeignTaxAsync(db, l);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.LandedCostCharges.Remove(c);
        await db.SaveChangesAsync();
        await TotalsAsync(db, l, foreignTax);
        await db.SaveChangesAsync();
        await AllocateAsync(db, l);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", chargeId, l.CostNumber);
    }

    // ------------------------------------------------------------------ posting, unposting, deleting

    /// <summary>modLandedCost.PostLandedCost: one transaction; then SyncJournal.</summary>
    public async Task<StockResult> PostAsync(ActingUser user, int landedCostId)
    {
        string msg = await PostProblemAsync(user.EmployeeID, landedCostId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var l = await db.LandedCosts.FirstAsync(x => x.LandedCostID == landedCostId);
        string purchaseNo = await db.PurchaseInvoices.Where(h => h.PurchaseInvoiceID == l.PurchaseInvoiceID).Select(h => h.InvoiceNumber)
                                    .FirstOrDefaultAsync() ?? "";
        await using var tx = await db.Database.BeginTransactionAsync();
        await AllocateAsync(db, l);
        var now = DateTime.Now;
        foreach (var x in await db.LandedCostLines.Where(x => x.LandedCostID == landedCostId).OrderBy(x => x.LineNumber).ToListAsync())
        {
            var p = await db.Products.FirstAsync(q => q.ProductID == x.ProductID);
            var held = (await db.InventoryTransactions.Where(t => t.ProductID == x.ProductID)
                                .Select(t => new { t.WarehouseID, t.Quantity }).ToListAsync())
                       .GroupBy(t => t.WarehouseID).Select(g => new { Wh = g.Key, Qty = g.Sum(t => t.Quantity) })
                       .Where(g => g.Qty > 0).OrderBy(g => g.Wh).ToList();
            decimal onHand = held.Sum(g => g.Qty), before = p.AverageCost;
            decimal after = NewAverage(before, StockPart(x.Allocated, x.Pieces, onHand), onHand);
            decimal moved = 0;
            if (after != before)
            {
                foreach (var g in held)
                {
                    foreach (var (q, cost) in new[] { (-g.Qty, before), (g.Qty, after) })
                    {
                        db.InventoryTransactions.Add(new InventoryTransactions
                        {
                            TransactionDate = now, ProductID = x.ProductID, TransactionTypeID = TtLandedCost, Quantity = q, UnitCost = cost,
                            QuantityAfter = p.CurrentQuantity, ReferenceType = "LANDED_COST", ReferenceID = landedCostId,
                            ReferenceNumber = l.CostNumber, EmployeeID = user.EmployeeID, Notes = Cut("تكاليف استيراد على " + purchaseNo, 255),
                            WarehouseID = g.Wh,
                        });
                    }
                    moved += g.Qty * (after - before);
                }
                p.AverageCost = after;
                p.UpdatedAt = now;
            }
            moved = MoneyMath.RoundMoney(moved);
            x.OnHandQty = onHand;
            x.AvgBefore = before;
            x.AvgAfter = after;
            x.StockPart = moved;
            x.CostPart = x.Allocated - moved;
            await db.SaveChangesAsync();
        }
        var s = await db.Suppliers.FirstAsync(q => q.SupplierID == l.SupplierID);
        s.CurrentBalance += l.TotalAmount;
        l.Status = "POSTED";
        l.CostDate = now;
        l.PostedAt = now;
        Audit.LogAction(db, user, "LANDED_COST_POST", "LandedCosts", l.CostNumber, purchaseNo);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), landedCostId, l.CostNumber);
    }

    /// <summary>modLandedCost.UnpostLandedCost: the averages go back (the last line first), the moves are deleted, the supplier
    /// balance goes back; a draft again.</summary>
    public async Task<StockResult> UnpostAsync(ActingUser user, int landedCostId)
    {
        string msg = await UnpostProblemAsync(user.EmployeeID, landedCostId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var l = await db.LandedCosts.FirstAsync(x => x.LandedCostID == landedCostId);
        var before = Audit.Snapshot("LandedCosts", l);
        await using var tx = await db.Database.BeginTransactionAsync();
        foreach (var x in await db.LandedCostLines.Where(x => x.LandedCostID == landedCostId).OrderByDescending(x => x.LineNumber).ToListAsync())
        {
            if (x.AvgAfter != x.AvgBefore)
            {
                var p = await db.Products.FirstAsync(q => q.ProductID == x.ProductID);
                p.AverageCost = x.AvgBefore;
                p.UpdatedAt = DateTime.Now;
                await db.SaveChangesAsync();
            }
        }
        db.InventoryTransactions.RemoveRange(await db.InventoryTransactions
            .Where(t => t.ReferenceType == "LANDED_COST" && t.ReferenceID == landedCostId).ToListAsync());
        var s = await db.Suppliers.FirstAsync(q => q.SupplierID == l.SupplierID);
        s.CurrentBalance -= l.TotalAmount;
        l.Status = "DRAFT";
        l.PostedAt = null;
        await db.SaveChangesAsync();
        var after = Audit.Snapshot("LandedCosts", l);
        var changes = before.Zip(after).Where(x => !Audit.SameValue(x.First.Value, x.Second.Value))
                            .Select(x => new AuditChange(x.First.Field, x.First.Caption, Audit.ValueText(x.First.Value), Audit.ValueText(x.Second.Value)))
                            .ToList();
        await Audit.WriteAsync(db, user, "LANDED_COST_UNPOST", "LandedCosts", landedCostId.ToString(),
                               Audit.Label(after.Select(a => (a.Field, a.Value))), changes);
        await AllocateAsync(db, l);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), landedCostId, l.CostNumber);
    }

    /// <summary>modLandedCost.DeleteLandedCost: a draft only, with its charges and lines.</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int landedCostId)
    {
        if (!await AllowedAsync(user.EmployeeID))
        {
            return StockResult.Refused(NoPermission);
        }
        await using var db = await factory.CreateDbContextAsync();
        var l = await db.LandedCosts.FirstOrDefaultAsync(x => x.LandedCostID == landedCostId);
        if (l is null || l.Status != "DRAFT")
        {
            return StockResult.Refused("يُحذف المستند غير المرحَّل فقط. ألغِ ترحيله أولًا.");
        }
        var snapshot = Audit.Snapshot("LandedCosts", l);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.LandedCostLines.RemoveRange(await db.LandedCostLines.Where(x => x.LandedCostID == landedCostId).ToListAsync());
        db.LandedCostCharges.RemoveRange(await db.LandedCostCharges.Where(x => x.LandedCostID == landedCostId).ToListAsync());
        db.LandedCosts.Remove(l);
        await db.SaveChangesAsync();
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList();
        await Audit.WriteAsync(db, user, "LANDED_COST_DELETE", "LandedCosts", landedCostId.ToString(),
                               Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", landedCostId, l.CostNumber);
    }

    // ------------------------------------------------------------------ what the screen reads

    /// <summary>LandedCostListQuery, the newest first; optionally the documents of one purchase invoice.</summary>
    public async Task<List<LandedCostRow>> ListAsync(int? purchaseInvoiceId, bool english, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await (from l in db.LandedCosts
                          join h in db.PurchaseInvoices on l.PurchaseInvoiceID equals h.PurchaseInvoiceID
                          join s in db.Suppliers on l.SupplierID equals s.SupplierID
                          where purchaseInvoiceId == null || l.PurchaseInvoiceID == purchaseInvoiceId
                          orderby l.LandedCostID descending
                          select new { l, h.InvoiceNumber, s.SupplierName, s.SupplierNameEn }).Take(take).ToListAsync();
        var foreignCharges = (await db.LandedCostCharges.Select(c => new { c.LandedCostID, c.ForeignAmount }).ToListAsync())
                             .GroupBy(c => c.LandedCostID).ToDictionary(g => g.Key, g => g.Sum(c => c.ForeignAmount));
        return rows.Select(r => new LandedCostRow(r.l.LandedCostID, r.l.CostNumber, r.l.CostDate, r.l.PurchaseInvoiceID, r.InvoiceNumber,
                                                  r.l.SupplierID, SalesService.Name(r.SupplierName, r.SupplierNameEn, english),
                                                  r.l.SupplierInvoiceNo, r.l.Method, r.l.Status, r.l.ChargesAmount, r.l.Tax, r.l.TotalAmount,
                                                  r.l.CurrencyCode, r.l.ExchangeRate,
                                                  r.l.ForeignAmount - foreignCharges.GetValueOrDefault(r.l.LandedCostID), r.l.Notes)).ToList();
    }

    /// <summary>A document with its charges and the share of each line (a draft is spread again first, as LandedShow).</summary>
    public async Task<LandedCostView?> GetAsync(int landedCostId, bool english)
    {
        await using (var db = await factory.CreateDbContextAsync())
        {
            var l = await db.LandedCosts.FirstOrDefaultAsync(x => x.LandedCostID == landedCostId);
            if (l is null)
            {
                return null;
            }
            if (l.Status == "DRAFT")
            {
                await AllocateAsync(db, l);
            }
        }
        var header = (await ListAsync(null, english, int.MaxValue)).First(r => r.LandedCostID == landedCostId);
        await using var dbr = await factory.CreateDbContextAsync();
        var charges = await dbr.LandedCostCharges.AsNoTracking().Where(c => c.LandedCostID == landedCostId).OrderBy(c => c.ChargeID)
                               .Select(c => new LandedChargeRow(c.ChargeID, c.ChargeType, c.Description, c.ForeignAmount, c.Amount)).ToListAsync();
        var lines = (await (from x in dbr.LandedCostLines
                            join p in dbr.Products on x.ProductID equals p.ProductID
                            where x.LandedCostID == landedCostId
                            orderby x.LineNumber
                            select new { x, p.ProductName, p.ProductNameEn }).ToListAsync())
                    .Select(r => new LandedLineRow(r.x.LineID, r.x.LineNumber, r.x.ProductID, SalesService.Name(r.ProductName, r.ProductNameEn, english),
                                                   r.x.Pieces, r.x.LineValue, r.x.Allocated,
                                                   r.x.Pieces > 0 ? MoneyMath.RoundMoney(r.x.Allocated / r.x.Pieces, 4) : 0, r.x.OnHandQty,
                                                   r.x.StockPart, r.x.CostPart, r.x.AvgBefore, r.x.AvgAfter)).ToList();
        return new LandedCostView(header, charges, lines);
    }

    /// <summary>The purchase invoices (cboPurchase), the newest first.</summary>
    public async Task<List<(int Id, string Number)>> PurchasesAsync(int take = 300)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.PurchaseInvoices.AsNoTracking().OrderByDescending(h => h.PurchaseInvoiceID).Take(take)
                        .Select(h => new { h.PurchaseInvoiceID, h.InvoiceNumber }).ToListAsync())
               .Select(h => (h.PurchaseInvoiceID, h.InvoiceNumber)).ToList();
    }

    /// <summary>The active suppliers (cboSupplier).</summary>
    public async Task<List<(int Id, string Name)>> SuppliersAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Suppliers.AsNoTracking().Where(s => s.IsActive).OrderBy(s => s.SupplierName)
                        .Select(s => new { s.SupplierID, s.SupplierName, s.SupplierNameEn }).ToListAsync())
               .Select(s => (s.SupplierID, SalesService.Name(s.SupplierName, s.SupplierNameEn, english))).ToList();
    }
}
