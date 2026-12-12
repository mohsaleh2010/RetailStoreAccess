using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;

namespace RetailStore.Data.Services;

/// <summary>A product of the screen (cboProduct of frmBatches): its two settings and the quantities of its batches.</summary>
public sealed record BatchProductRow(int ProductID, string ProductCode, string ProductName, bool HasExpiry, int AlertDays,
                                     decimal Remaining, decimal Expired, decimal Near);

/// <summary>A batch of BatchListQuery. State: EMPTY, EXPIRED, NEAR or OK.</summary>
public sealed record BatchRow(int BatchID, int ProductID, string ProductName, int WarehouseID, string WarehouseName, string BatchNo,
                              DateTime ExpiryDate, DateTime? ProductionDate, DateTime ReceivedDate, string? PurchaseNumber,
                              decimal Remaining, int DaysLeft, int AlertDays, string State, string? Notes);

/// <summary>A move of BatchMoveQuery: its document = the sales invoice, the return or the write-off voucher.</summary>
public sealed record BatchMoveRow(int MoveID, int BatchID, DateTime MoveDate, string MoveType, decimal Quantity, string? DocRef, string? Notes);

/// <summary>Batches and expiry dates (modBatches, docs/121, module 5 of docs/69) on the web: the same checks, their order and their
/// Arabic messages, the same rows. A batch of a product marked HasExpiry is received in a warehouse (number, expiry, the date of the
/// purchase invoice or today); its quantity is the sum of its moves. SyncAsync = SyncBatches: each sales line takes its pieces from
/// the batches of its warehouse received on or before its day and not expired on it, the first expiry first (FEFO); a return line
/// put back in stock goes back to the batches its sale took from, the latest expiry first. A write-off is a stock issue voucher to
/// the waste party (StockDocService, then SyncJournal). The sale posting is untouched.</summary>
public sealed class BatchService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string BatchesForm = "frmBatches";

    /// <summary>The reports of the report centre that read the batch quantities (modBatches.BatchReportSyncs).</summary>
    public static bool ReportSyncs(string key) => key is "BATCH_STOCK" or "NEAR_EXPIRY" or "BATCHES_MISSING";

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, BatchesForm);

    /// <summary>The screen first, then CanScreenAction of the button with the message of the module.</summary>
    private async Task<string> ScreenProblemAsync(int employeeId, ScreenAction action)
    {
        string msg = await permissions.OpenProblemAsync(employeeId, BatchesForm);
        if (msg.Length > 0)
        {
            return msg;
        }
        if ((await permissions.ActionProblemAsync(employeeId, BatchesForm, action)).Length > 0)
        {
            return action switch
            {
                ScreenAction.Delete => "لا تملك صلاحية الحذف في شاشة التشغيلات.",
                ScreenAction.Edit => "لا تملك صلاحية التعديل في شاشة التشغيلات.",
                _ => "لا تملك صلاحية الإضافة في شاشة التشغيلات.",
            };
        }
        return "";
    }

    // ------------------------------------------------------------------ the rules

    public static int DaysLeft(DateTime expiry, DateTime onDate) => (expiry.Date - onDate.Date).Days;

    /// <summary>BatchExpiryState: EMPTY, EXPIRED (the day after its expiry), NEAR (within the alert days) or OK.</summary>
    public static string ExpiryState(decimal remaining, DateTime expiry, DateTime onDate, int alertDays)
    {
        if (remaining <= 0)
        {
            return "EMPTY";
        }
        int left = DaysLeft(expiry, onDate);
        return left < 0 ? "EXPIRED" : left <= alertDays ? "NEAR" : "OK";
    }

    private static string Num(decimal v) => v.ToString("0.###", CultureInfo.InvariantCulture);

    /// <summary>BatchOverText.</summary>
    public static string OverText(decimal remaining) => "الكمية أكبر من رصيد التشغيلة (" + Num(remaining) + ").";

    /// <summary>FEFO: the batches a sale line of `need` pieces on `onDay` takes from: (id, expiry, received, remaining); those with
    /// a quantity, received on or before the day and not expired on it, the first expiry first (then the smaller id).</summary>
    public static (List<(int Id, decimal Take)> Takes, decimal Left) Fefo(
        IEnumerable<(int Id, DateTime Expiry, DateTime Received, decimal Remaining)> batches, decimal need, DateTime onDay)
    {
        var takes = new List<(int, decimal)>();
        foreach (var b in batches.OrderBy(b => b.Expiry.Date).ThenBy(b => b.Id))
        {
            if (need <= 0)
            {
                break;
            }
            if (b.Remaining <= 0 || b.Received.Date > onDay.Date || b.Expiry.Date < onDay.Date)
            {
                continue;
            }
            decimal take = Math.Min(need, b.Remaining);
            takes.Add((b.Id, take));
            need -= take;
        }
        return (takes, need);
    }

    /// <summary>A returned piece goes back to a batch its sale line took from, the latest expiry first (then the bigger id):
    /// (id, expiry, taken less already returned).</summary>
    public static (List<(int Id, decimal Back)> Backs, decimal Left) ReturnBack(IEnumerable<(int Id, DateTime Expiry, decimal Left)> taken,
                                                                            decimal need)
    {
        var backs = new List<(int, decimal)>();
        foreach (var b in taken.OrderByDescending(b => b.Expiry.Date).ThenByDescending(b => b.Id))
        {
            if (need <= 0)
            {
                break;
            }
            if (b.Left <= 0)
            {
                continue;
            }
            decimal back = Math.Min(need, b.Left);
            backs.Add((b.Id, back));
            need -= back;
        }
        return (backs, need);
    }

    private static async Task<decimal> RemainingAsync(RetailDbContext db, int batchId) =>
        (await db.BatchMoves.Where(m => m.BatchID == batchId).Select(m => m.Quantity).ToListAsync()).Sum();

    private static Task<ProductBatches?> BatchOfAsync(RetailDbContext db, int productId, int warehouseId, string batchNo)
    {
        string no = batchNo.Trim().ToLowerInvariant();
        return db.ProductBatches.FirstOrDefaultAsync(b => b.ProductID == productId && b.WarehouseID == warehouseId && b.BatchNo.ToLower() == no);
    }

    /// <summary>WastePartyID: the waste party of the stock vouchers, 0 when there is none.</summary>
    private static async Task<int> WastePartyAsync(RetailDbContext db) =>
        await db.StockParties.Where(p => p.PartyType == "WASTE" && p.IsActive).OrderBy(p => p.StockPartyID)
            .Select(p => p.StockPartyID).FirstOrDefaultAsync();

    private static Task<bool> WarehouseActiveAsync(RetailDbContext db, int? warehouseId) =>
        db.Warehouses.AnyAsync(w => w.IsActive && w.WarehouseID == warehouseId);

    // ------------------------------------------------------------------ the sales and returns taken from the batches

    /// <summary>modBatches.SyncBatches: the SALE moves of the lines not yet taken (FEFO), the RETURN moves of the return lines put
    /// back in stock, the moves of lines that no longer exist dropped. The number of moves changed.</summary>
    public async Task<int> SyncAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await SyncAsync(db);
    }

    public static async Task<int> SyncAsync(RetailDbContext db)
    {
        int changed = 0;
        var lineIds = db.SalesInvoiceDetails.Select(d => d.SalesDetailID);
        var gone = await db.BatchMoves.Where(m => m.MoveType == "SALE" && !lineIds.Contains(m.SalesDetailID!.Value)).ToListAsync();
        var stockReturns = db.SalesReturnDetails.Where(r => r.ReturnToStock).Select(r => r.ReturnDetailID);
        gone.AddRange(await db.BatchMoves.Where(m => m.MoveType == "RETURN" && !stockReturns.Contains(m.ReturnDetailID!.Value)).ToListAsync());
        if (gone.Count > 0)
        {
            db.BatchMoves.RemoveRange(gone);
            await db.SaveChangesAsync();
            changed += gone.Count;
        }

        var batches = await db.ProductBatches.AsNoTracking().ToListAsync();
        if (batches.Count == 0)
        {
            return changed;
        }
        var moves = await db.BatchMoves.AsNoTracking().ToListAsync();
        var remaining = batches.ToDictionary(b => b.BatchID, b => moves.Where(m => m.BatchID == b.BatchID).Sum(m => m.Quantity));
        var first = batches.GroupBy(b => (b.ProductID, b.WarehouseID)).ToDictionary(g => g.Key, g => g.Min(b => b.ReceivedDate.Date));
        var tracked = (await db.Products.AsNoTracking().Where(p => p.HasExpiry).Select(p => p.ProductID).ToListAsync()).ToHashSet();
        var taken = moves.Where(m => m.MoveType == "SALE" && m.SalesDetailID != null).GroupBy(m => m.SalesDetailID!.Value)
            .ToDictionary(g => g.Key, g => -g.Sum(m => m.Quantity));

        // the sales (qryBatchSaleLines where the pieces are more than what was taken), oldest first
        var lines = await (from d in db.SalesInvoiceDetails.AsNoTracking()
                           join h in db.SalesInvoices.AsNoTracking() on d.SalesInvoiceID equals h.SalesInvoiceID
                           where tracked.Contains(d.ProductID)
                           select new { d.SalesDetailID, d.ProductID, h.WarehouseID, h.InvoiceDate, Pieces = d.Quantity * d.UnitFactor })
                          .ToListAsync();
        foreach (var l in lines.Where(l => first.TryGetValue((l.ProductID, l.WarehouseID), out var f) && l.InvoiceDate >= f)
                     .OrderBy(l => l.InvoiceDate).ThenBy(l => l.SalesDetailID))
        {
            decimal need = l.Pieces - taken.GetValueOrDefault(l.SalesDetailID);
            if (need <= 0)
            {
                continue;
            }
            var (takes, _) = Fefo(batches.Where(b => b.ProductID == l.ProductID && b.WarehouseID == l.WarehouseID)
                                      .Select(b => (b.BatchID, b.ExpiryDate, b.ReceivedDate, remaining[b.BatchID])), need, l.InvoiceDate);
            foreach (var (id, take) in takes)
            {
                db.BatchMoves.Add(new BatchMoves { BatchID = id, MoveType = "SALE", MoveDate = l.InvoiceDate, Quantity = -take,
                                                   SalesDetailID = l.SalesDetailID });
                remaining[id] -= take;
                changed++;
            }
        }
        await db.SaveChangesAsync();

        // the returns put back in stock of the lines that took from batches
        moves = await db.BatchMoves.AsNoTracking().ToListAsync();
        var saleMoves = moves.Where(m => m.MoveType == "SALE" && m.SalesDetailID != null).ToList();
        var soldLines = saleMoves.Select(m => m.SalesDetailID!.Value).ToHashSet();
        var returns = await (from r in db.SalesReturnDetails.AsNoTracking()
                             join h in db.SalesReturns.AsNoTracking() on r.SalesReturnID equals h.SalesReturnID
                             where r.ReturnToStock
                             select new { r.ReturnDetailID, r.SalesDetailID, h.ReturnDate, Pieces = r.Quantity * r.UnitFactor })
                            .ToListAsync();
        var lineOfReturn = returns.ToDictionary(r => r.ReturnDetailID, r => r.SalesDetailID);
        var expiry = batches.ToDictionary(b => b.BatchID, b => b.ExpiryDate);
        var added = new List<BatchMoves>();
        foreach (var r in returns.Where(r => soldLines.Contains(r.SalesDetailID)).OrderBy(r => r.ReturnDate).ThenBy(r => r.ReturnDetailID))
        {
            decimal back = moves.Concat(added).Where(m => m.MoveType == "RETURN" && m.ReturnDetailID == r.ReturnDetailID).Sum(m => m.Quantity);
            decimal need = r.Pieces - back;
            if (need <= 0)
            {
                continue;
            }
            var takenBy = saleMoves.Where(m => m.SalesDetailID == r.SalesDetailID).GroupBy(m => m.BatchID)
                .Select(g =>
                {
                    decimal returned = moves.Concat(added).Where(m => m.MoveType == "RETURN" && m.BatchID == g.Key && m.ReturnDetailID != null
                                                                && lineOfReturn.GetValueOrDefault(m.ReturnDetailID.Value) == r.SalesDetailID)
                        .Sum(m => m.Quantity);
                    return (g.Key, expiry[g.Key], -g.Sum(m => m.Quantity) - returned);
                });
            var (backs, _) = ReturnBack(takenBy.ToList(), need);
            foreach (var (id, qty) in backs)
            {
                var m = new BatchMoves { BatchID = id, MoveType = "RETURN", MoveDate = r.ReturnDate, Quantity = qty, ReturnDetailID = r.ReturnDetailID };
                db.BatchMoves.Add(m);
                added.Add(m);
                changed++;
            }
        }
        await db.SaveChangesAsync();
        return changed;
    }

    // ------------------------------------------------------------------ what the screen reads

    /// <summary>The stock products of the screen, the tracked ones last (as cboProduct), with the quantities of their batches.</summary>
    public async Task<List<BatchProductRow>> ProductsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await RowsAsync(db, db.ProductBatches, english);
        return (await db.Products.AsNoTracking().Where(p => p.IsActive && p.TrackStock).ToListAsync())
            .Select(p =>
            {
                var mine = rows.Where(r => r.ProductID == p.ProductID && r.Remaining > 0).ToList();
                return new BatchProductRow(p.ProductID, p.ProductCode, SalesService.Name(p.ProductName, p.ProductNameEn, english), p.HasExpiry,
                                           p.ExpiryAlertDays ?? 30, mine.Sum(r => r.Remaining), mine.Where(r => r.DaysLeft < 0).Sum(r => r.Remaining),
                                           mine.Where(r => r.DaysLeft >= 0 && r.DaysLeft <= r.AlertDays).Sum(r => r.Remaining));
            })
            .OrderBy(p => p.HasExpiry).ThenBy(p => p.ProductName).ToList();
    }

    private static async Task<List<BatchRow>> RowsAsync(RetailDbContext db, IQueryable<ProductBatches> q, bool english)
    {
        var batches = await q.AsNoTracking().ToListAsync();
        var ids = batches.Select(b => b.BatchID).ToList();
        var qty = (await db.BatchMoves.AsNoTracking().Where(m => ids.Contains(m.BatchID)).Select(m => new { m.BatchID, m.Quantity }).ToListAsync())
            .GroupBy(m => m.BatchID).ToDictionary(g => g.Key, g => g.Sum(m => m.Quantity));
        var productIds = batches.Select(b => b.ProductID).Distinct().ToList();
        var products = await db.Products.AsNoTracking().Where(p => productIds.Contains(p.ProductID)).ToDictionaryAsync(p => p.ProductID);
        var warehouses = (await db.Warehouses.AsNoTracking().ToListAsync())
            .ToDictionary(w => w.WarehouseID, w => SalesService.Name(w.WarehouseName, w.WarehouseNameEn, english));
        var buyIds = batches.Where(b => b.PurchaseInvoiceID != null).Select(b => b.PurchaseInvoiceID!.Value).Distinct().ToList();
        var buys = await db.PurchaseInvoices.AsNoTracking().Where(h => buyIds.Contains(h.PurchaseInvoiceID))
            .ToDictionaryAsync(h => h.PurchaseInvoiceID, h => h.InvoiceNumber);
        var today = DateTime.Today;
        return batches.Select(b =>
        {
            var p = products[b.ProductID];
            decimal remaining = qty.GetValueOrDefault(b.BatchID);
            int alert = p.ExpiryAlertDays ?? 30;
            return new BatchRow(b.BatchID, b.ProductID, SalesService.Name(p.ProductName, p.ProductNameEn, english), b.WarehouseID,
                                warehouses.GetValueOrDefault(b.WarehouseID) ?? "", b.BatchNo, b.ExpiryDate, b.ProductionDate, b.ReceivedDate,
                                b.PurchaseInvoiceID is { } h ? buys.GetValueOrDefault(h) : null, remaining, DaysLeft(b.ExpiryDate, today), alert,
                                ExpiryState(remaining, b.ExpiryDate, today, alert), b.Notes);
        }).ToList();
    }

    /// <summary>BatchesProductPicked: the batches of a product, those with a quantity first, the first expiry first.</summary>
    public async Task<List<BatchRow>> BatchesAsync(int productId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await RowsAsync(db, db.ProductBatches.Where(b => b.ProductID == productId), english))
            .OrderBy(r => r.Remaining > 0 ? 0 : 1).ThenBy(r => r.ExpiryDate).ThenBy(r => r.BatchID).ToList();
    }

    /// <summary>NearExpiryQuery: the batches with a quantity expired or within their alert days, the first expiry first.</summary>
    public async Task<List<BatchRow>> NearExpiryAsync(int? warehouseId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = db.ProductBatches.AsQueryable();
        if (warehouseId is > 0)
        {
            q = q.Where(b => b.WarehouseID == warehouseId);
        }
        return (await RowsAsync(db, q, english)).Where(r => r.Remaining > 0 && r.DaysLeft <= r.AlertDays)
            .OrderBy(r => r.ExpiryDate).ThenBy(r => r.ProductName).ThenBy(r => r.BatchNo).ToList();
    }

    /// <summary>BatchMoveQuery: the moves of a batch, newest first, with their document.</summary>
    public async Task<List<BatchMoveRow>> MovesAsync(int batchId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var moves = await db.BatchMoves.AsNoTracking().Where(m => m.BatchID == batchId).ToListAsync();
        var lineIds = moves.Where(m => m.SalesDetailID != null).Select(m => m.SalesDetailID!.Value).ToList();
        var sales = await (from d in db.SalesInvoiceDetails join h in db.SalesInvoices on d.SalesInvoiceID equals h.SalesInvoiceID
                           where lineIds.Contains(d.SalesDetailID) select new { d.SalesDetailID, h.InvoiceNumber })
            .ToDictionaryAsync(x => x.SalesDetailID, x => x.InvoiceNumber);
        var retIds = moves.Where(m => m.ReturnDetailID != null).Select(m => m.ReturnDetailID!.Value).ToList();
        var rets = await (from r in db.SalesReturnDetails join h in db.SalesReturns on r.SalesReturnID equals h.SalesReturnID
                          where retIds.Contains(r.ReturnDetailID) select new { r.ReturnDetailID, h.ReturnNumber })
            .ToDictionaryAsync(x => x.ReturnDetailID, x => x.ReturnNumber);
        var docIds = moves.Where(m => m.StockDocumentID != null).Select(m => m.StockDocumentID!.Value).ToList();
        var docs = await db.StockDocuments.Where(d => docIds.Contains(d.StockDocumentID)).ToDictionaryAsync(d => d.StockDocumentID, d => d.DocNumber);
        return moves.Select(m => new BatchMoveRow(m.MoveID, m.BatchID, m.MoveDate, m.MoveType, m.Quantity,
                m.SalesDetailID is { } s ? sales.GetValueOrDefault(s) : m.ReturnDetailID is { } r ? rets.GetValueOrDefault(r)
                    : m.StockDocumentID is { } d ? docs.GetValueOrDefault(d) : null, m.Notes))
            .OrderByDescending(m => m.MoveDate).ThenByDescending(m => m.MoveID).ToList();
    }

    /// <summary>The purchase invoices that have the product (cboPurchase), newest first.</summary>
    public async Task<List<(int Id, string Number)>> PurchasesAsync(int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var ids = db.PurchaseInvoiceDetails.Where(d => d.ProductID == productId).Select(d => d.PurchaseInvoiceID);
        return (await db.PurchaseInvoices.AsNoTracking().Where(h => ids.Contains(h.PurchaseInvoiceID))
                .OrderByDescending(h => h.PurchaseInvoiceID).Take(200).Select(h => new { h.PurchaseInvoiceID, h.InvoiceNumber }).ToListAsync())
            .Select(h => (h.PurchaseInvoiceID, h.InvoiceNumber)).ToList();
    }

    /// <summary>The active warehouses (WarehouseRows).</summary>
    public async Task<List<(int Id, string Name)>> WarehousesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Warehouses.AsNoTracking().Where(w => w.IsActive).OrderBy(w => w.WarehouseID).ToListAsync())
            .Select(w => (w.WarehouseID, SalesService.Name(w.WarehouseName, w.WarehouseNameEn, english))).ToList();
    }

    // ------------------------------------------------------------------ the settings of a product

    /// <summary>modBatches.BatchSettingsProblem.</summary>
    public async Task<string> SettingsProblemAsync(ActingUser user, int productId, int alertDays)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        if (productId <= 0)
        {
            return "اختر الصنف.";
        }
        return alertDays < 0 ? "أيام التنبيه لا تكون سالبة" : "";
    }

    /// <summary>modBatches.SaveBatchSettings: HasExpiry and ExpiryAlertDays of the product, an EDIT audit line.</summary>
    public async Task<StockResult> SaveSettingsAsync(ActingUser user, int productId, bool hasExpiry, int alertDays)
    {
        string msg = await SettingsProblemAsync(user, productId, alertDays);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var p = await db.Products.FirstOrDefaultAsync(x => x.ProductID == productId);
        if (p is null)
        {
            return StockResult.Refused("اختر الصنف.");
        }
        var before = Audit.Snapshot("Products", p);
        p.HasExpiry = hasExpiry;
        p.ExpiryAlertDays = (short)alertDays;
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "EDIT", "Products", productId, before, p);
        return new StockResult(SaveStatus.Saved, "", productId);
    }

    // ------------------------------------------------------------------ receiving

    /// <summary>modBatches.ReceiveBatchProblem, in its order.</summary>
    public async Task<string> ReceiveProblemAsync(ActingUser user, int productId, int? warehouseId, string? batchNo, DateTime? expiry,
                                                  DateTime? production, decimal qty, int? purchaseInvoiceId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return msg;
        }
        string no = (batchNo ?? "").Trim();
        if (productId <= 0)
        {
            return "اختر الصنف.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.Products.AnyAsync(p => p.ProductID == productId && p.HasExpiry))
        {
            return "الصنف لا يُتتبع بالتشغيلة: علّم «يُتتبع بالتشغيلة وتاريخ الانتهاء» في شاشة التشغيلات.";
        }
        if (!await WarehouseActiveAsync(db, warehouseId))
        {
            return "اختر المخزن.";
        }
        if (no.Length == 0)
        {
            return "اكتب رقم التشغيلة.";
        }
        if (no.Length > 30)
        {
            return "رقم التشغيلة أطول من 30 حرفًا.";
        }
        if (expiry is null)
        {
            return "اكتب تاريخ الانتهاء.";
        }
        if (production is { } made && made.Date > expiry.Value.Date)
        {
            return "تاريخ الإنتاج بعد تاريخ الانتهاء.";
        }
        if (qty <= 0)
        {
            return "الكمية أكبر من صفر.";
        }
        var existing = await BatchOfAsync(db, productId, warehouseId!.Value, no);
        if (existing is not null && existing.ExpiryDate.Date != expiry.Value.Date)
        {
            return "التشغيلة مسجلة من قبل في هذا المخزن بتاريخ انتهاء آخر: " + StockService.GDate(existing.ExpiryDate);
        }
        if (purchaseInvoiceId is > 0 &&
            !await db.PurchaseInvoiceDetails.AnyAsync(d => d.PurchaseInvoiceID == purchaseInvoiceId && d.ProductID == productId))
        {
            return "الصنف ليس في فاتورة الشراء المختارة.";
        }
        return "";
    }

    /// <summary>modBatches.ReceiveBatch: a new batch (received on the date of the purchase invoice, else today) or more of the same
    /// one, and its RECEIVE move; Id = the batch.</summary>
    public async Task<StockResult> ReceiveAsync(ActingUser user, int productId, int? warehouseId, string? batchNo, DateTime? expiry,
                                                DateTime? production, decimal qty, int? purchaseInvoiceId)
    {
        string msg = await ReceiveProblemAsync(user, productId, warehouseId, batchNo, expiry, production, qty, purchaseInvoiceId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        string no = batchNo!.Trim();
        await using var db = await factory.CreateDbContextAsync();
        DateTime received = DateTime.Today;
        if (purchaseInvoiceId is > 0)
        {
            received = (await db.PurchaseInvoices.Where(h => h.PurchaseInvoiceID == purchaseInvoiceId).Select(h => h.InvoiceDate).FirstAsync()).Date;
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var b = await BatchOfAsync(db, productId, warehouseId!.Value, no);
        if (b is null)
        {
            b = new ProductBatches
            {
                ProductID = productId, WarehouseID = warehouseId.Value, BatchNo = no, ExpiryDate = expiry!.Value.Date,
                ProductionDate = production?.Date, ReceivedDate = received, PurchaseInvoiceID = purchaseInvoiceId is > 0 ? purchaseInvoiceId : null,
                EmployeeID = user.EmployeeID,
            };
            db.ProductBatches.Add(b);
            await db.SaveChangesAsync();
        }
        db.BatchMoves.Add(new BatchMoves { BatchID = b.BatchID, MoveType = "RECEIVE", MoveDate = DateTime.Now, Quantity = qty, EmployeeID = user.EmployeeID });
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "BATCH_RECEIVE", "ProductBatches", b.BatchID.ToString(CultureInfo.InvariantCulture), no + " x " + Num(qty));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", b.BatchID, no);
    }

    // ------------------------------------------------------------------ adjusting, moving, deleting

    /// <summary>modBatches.AdjustBatchProblem, in its order.</summary>
    public async Task<string> AdjustProblemAsync(ActingUser user, int batchId, decimal qty, string? reason)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.ProductBatches.AnyAsync(b => b.BatchID == batchId))
        {
            return "اختر تشغيلة من القائمة.";
        }
        if (qty == 0)
        {
            return "اكتب كمية التسوية: موجبة للزيادة وسالبة للنقص.";
        }
        if ((reason ?? "").Trim().Length == 0)
        {
            return "اكتب سبب التسوية.";
        }
        decimal remaining = await RemainingAsync(db, batchId);
        return remaining + qty < 0 ? OverText(remaining) : "";
    }

    /// <summary>modBatches.AdjustBatch: an ADJUST move with its reason.</summary>
    public async Task<StockResult> AdjustAsync(ActingUser user, int batchId, decimal qty, string? reason)
    {
        await SyncAsync();
        string msg = await AdjustProblemAsync(user, batchId, qty, reason);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        string why = reason!.Trim();
        await using var db = await factory.CreateDbContextAsync();
        db.BatchMoves.Add(new BatchMoves { BatchID = batchId, MoveType = "ADJUST", MoveDate = DateTime.Now, Quantity = qty,
                                           Notes = SalesService.Clip(why, 255), EmployeeID = user.EmployeeID });
        Audit.LogAction(db, user, "BATCH_ADJUST", "ProductBatches", batchId.ToString(CultureInfo.InvariantCulture), Num(qty) + " " + why);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", batchId);
    }

    /// <summary>modBatches.TransferBatchProblem, in its order.</summary>
    public async Task<string> TransferProblemAsync(ActingUser user, int batchId, int? toWarehouseId, decimal qty)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var b = await db.ProductBatches.AsNoTracking().FirstOrDefaultAsync(x => x.BatchID == batchId);
        if (b is null)
        {
            return "اختر تشغيلة من القائمة.";
        }
        if (!await WarehouseActiveAsync(db, toWarehouseId))
        {
            return "اختر المخزن.";
        }
        if (toWarehouseId == b.WarehouseID)
        {
            return "اختر مخزنًا غير مخزن التشغيلة.";
        }
        if (qty <= 0)
        {
            return "الكمية أكبر من صفر.";
        }
        decimal remaining = await RemainingAsync(db, batchId);
        if (qty > remaining)
        {
            return OverText(remaining);
        }
        var target = await BatchOfAsync(db, b.ProductID, toWarehouseId!.Value, b.BatchNo);
        if (target is not null && target.ExpiryDate.Date != b.ExpiryDate.Date)
        {
            return "التشغيلة مسجلة من قبل في هذا المخزن بتاريخ انتهاء آخر: " + StockService.GDate(target.ExpiryDate);
        }
        return "";
    }

    /// <summary>modBatches.TransferBatch: the quantity leaves the batch and enters the same number in the other warehouse; Id = it.</summary>
    public async Task<StockResult> TransferAsync(ActingUser user, int batchId, int? toWarehouseId, decimal qty)
    {
        await SyncAsync();
        string msg = await TransferProblemAsync(user, batchId, toWarehouseId, qty);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var src = await db.ProductBatches.AsNoTracking().FirstAsync(x => x.BatchID == batchId);
        var names = await db.Warehouses.AsNoTracking().ToDictionaryAsync(w => w.WarehouseID, w => w.WarehouseName);
        string fromName = names.GetValueOrDefault(src.WarehouseID) ?? "", toName = names.GetValueOrDefault(toWarehouseId!.Value) ?? "";
        await using var tx = await db.Database.BeginTransactionAsync();
        var target = await BatchOfAsync(db, src.ProductID, toWarehouseId.Value, src.BatchNo);
        if (target is null)
        {
            target = new ProductBatches
            {
                ProductID = src.ProductID, WarehouseID = toWarehouseId.Value, BatchNo = src.BatchNo, ExpiryDate = src.ExpiryDate,
                ProductionDate = src.ProductionDate, ReceivedDate = DateTime.Today, Notes = SalesService.Clip("نُقلت من مخزن " + fromName, 255),
                EmployeeID = user.EmployeeID,
            };
            db.ProductBatches.Add(target);
            await db.SaveChangesAsync();
        }
        DateTime now = DateTime.Now;
        db.BatchMoves.Add(new BatchMoves { BatchID = batchId, MoveType = "TRANSFER", MoveDate = now, Quantity = -qty,
                                           Notes = SalesService.Clip("إلى مخزن " + toName, 255), EmployeeID = user.EmployeeID });
        db.BatchMoves.Add(new BatchMoves { BatchID = target.BatchID, MoveType = "TRANSFER", MoveDate = now, Quantity = qty,
                                           Notes = SalesService.Clip("من مخزن " + fromName, 255), EmployeeID = user.EmployeeID });
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "BATCH_TRANSFER", "ProductBatches", batchId.ToString(CultureInfo.InvariantCulture),
                        "-> " + target.BatchID.ToString(CultureInfo.InvariantCulture) + " x " + Num(qty));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", target.BatchID);
    }

    /// <summary>modBatches.DeleteBatchProblem.</summary>
    public async Task<string> DeleteProblemAsync(ActingUser user, int batchId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.ProductBatches.AnyAsync(b => b.BatchID == batchId))
        {
            return "اختر تشغيلة من القائمة.";
        }
        if (await db.BatchMoves.AnyAsync(m => m.BatchID == batchId && m.MoveType != "RECEIVE"))
        {
            return "للتشغيلة حركات غير الاستلام، فلا تُحذف: سوِّها أو أتلفها.";
        }
        return "";
    }

    /// <summary>modBatches.DeleteBatch: a batch typed by mistake, with its receipts.</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int batchId)
    {
        await SyncAsync();
        string msg = await DeleteProblemAsync(user, batchId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var b = await db.ProductBatches.FirstAsync(x => x.BatchID == batchId);
        var before = Audit.Snapshot("ProductBatches", b);
        db.BatchMoves.RemoveRange(await db.BatchMoves.Where(m => m.BatchID == batchId).ToListAsync());
        db.ProductBatches.Remove(b);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "BATCH_DELETE", "ProductBatches", batchId, before);
        return new StockResult(SaveStatus.Saved, "", batchId);
    }

    // ------------------------------------------------------------------ writing off

    /// <summary>modBatches.WriteOffBatchProblem, in its order.</summary>
    public async Task<string> WriteOffProblemAsync(ActingUser user, int batchId, decimal qty)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.ProductBatches.AnyAsync(b => b.BatchID == batchId))
        {
            return "اختر تشغيلة من القائمة.";
        }
        if (qty <= 0)
        {
            return "الكمية أكبر من صفر.";
        }
        decimal remaining = await RemainingAsync(db, batchId);
        if (qty > remaining)
        {
            return OverText(remaining);
        }
        return await WastePartyAsync(db) == 0 ? "لا توجد جهة هالك نشطة: أضفها في جهات الصرف والاستلام المخزني." : "";
    }

    /// <summary>The expired batches of a warehouse that still have a quantity (expiry before today).</summary>
    private static async Task<List<(int Id, int ProductID, decimal Qty)>> ExpiredAsync(RetailDbContext db, int warehouseId)
    {
        var today = DateTime.Today;
        var batches = await db.ProductBatches.AsNoTracking().Where(b => b.WarehouseID == warehouseId && b.ExpiryDate < today).ToListAsync();
        var ids = batches.Select(b => b.BatchID).ToList();
        var qty = (await db.BatchMoves.AsNoTracking().Where(m => ids.Contains(m.BatchID)).Select(m => new { m.BatchID, m.Quantity }).ToListAsync())
            .GroupBy(m => m.BatchID).ToDictionary(g => g.Key, g => g.Sum(m => m.Quantity));
        return batches.Where(b => qty.GetValueOrDefault(b.BatchID) > 0).OrderBy(b => b.ProductID).ThenBy(b => b.ExpiryDate).ThenBy(b => b.BatchID)
            .Select(b => (b.BatchID, b.ProductID, qty[b.BatchID])).ToList();
    }

    /// <summary>modBatches.WriteOffExpiredProblem, in its order.</summary>
    public async Task<string> WriteOffExpiredProblemAsync(ActingUser user, int? warehouseId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await WarehouseActiveAsync(db, warehouseId))
        {
            return "اختر المخزن.";
        }
        if ((await ExpiredAsync(db, warehouseId!.Value)).Count == 0)
        {
            return "لا توجد تشغيلات منتهية لها رصيد في هذا المخزن.";
        }
        return await WastePartyAsync(db) == 0 ? "لا توجد جهة هالك نشطة: أضفها في جهات الصرف والاستلام المخزني." : "";
    }

    /// <summary>WriteOffList: one issue voucher to the waste party (a line per batch) posted at the average cost, then a WRITE_OFF
    /// move per batch; a voucher that cannot be posted is deleted. Number = the voucher; Message = the journal warning.</summary>
    private async Task<StockResult> WriteOffListAsync(ActingUser user, int warehouseId, List<(int Id, int ProductID, decimal Qty)> list,
                                                      string notes, bool confirmStock)
    {
        int party;
        await using (var db = await factory.CreateDbContextAsync())
        {
            party = await WastePartyAsync(db);
        }
        var docs = new StockDocService(factory, permissions, journal);
        var made = await docs.CreateDocumentAsync(user, new StockDocRequest("ISSUE", warehouseId, party, notes,
                                                                          list.Select(x => new StockDocLineInput(x.ProductID, x.Qty, 0)).ToList()));
        if (made.Status != SaveStatus.Saved)
        {
            return made;
        }
        var posted = await docs.PostDocumentAsync(user, made.Id, confirmStock);
        if (posted.Status != SaveStatus.Saved)
        {
            await docs.DeleteDocumentAsync(user, made.Id);
            return posted;
        }
        await using var db2 = await factory.CreateDbContextAsync();
        DateTime now = DateTime.Now;
        foreach (var x in list)
        {
            db2.BatchMoves.Add(new BatchMoves { BatchID = x.Id, MoveType = "WRITE_OFF", MoveDate = now, Quantity = -x.Qty, StockDocumentID = made.Id,
                                                Notes = SalesService.Clip(notes, 255), EmployeeID = user.EmployeeID });
        }
        Audit.LogAction(db2, user, "BATCH_WRITE_OFF", "StockDocuments", made.Number, list.Count.ToString(CultureInfo.InvariantCulture));
        await db2.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, posted.Message, made.Id, made.Number);
    }

    /// <summary>modBatches.WriteOffBatch: a quantity of a batch (expired or damaged) to the waste party.</summary>
    public async Task<StockResult> WriteOffAsync(ActingUser user, int batchId, decimal qty, string? reason, bool confirmStock = false)
    {
        await SyncAsync();
        string msg = await WriteOffProblemAsync(user, batchId, qty);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        ProductBatches b;
        await using (var db = await factory.CreateDbContextAsync())
        {
            b = await db.ProductBatches.AsNoTracking().FirstAsync(x => x.BatchID == batchId);
        }
        string note = "إتلاف التشغيلة " + b.BatchNo;
        string why = (reason ?? "").Trim();
        if (why.Length > 0)
        {
            note += ": " + why;
        }
        return await WriteOffListAsync(user, b.WarehouseID, [(b.BatchID, b.ProductID, qty)], note, confirmStock);
    }

    /// <summary>modBatches.WriteOffExpired: every batch of the warehouse expired before today that still has a quantity, in one
    /// voucher; Id = the voucher.</summary>
    public async Task<StockResult> WriteOffExpiredAsync(ActingUser user, int? warehouseId, bool confirmStock = false)
    {
        await SyncAsync();
        string msg = await WriteOffExpiredProblemAsync(user, warehouseId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        List<(int, int, decimal)> list;
        await using (var db = await factory.CreateDbContextAsync())
        {
            list = await ExpiredAsync(db, warehouseId!.Value);
        }
        return await WriteOffListAsync(user, warehouseId!.Value, list, "إتلاف التشغيلات المنتهية حتى " + StockService.GDate(DateTime.Today),
                                       confirmStock);
    }
}
