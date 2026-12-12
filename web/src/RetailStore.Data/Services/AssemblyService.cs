using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Common;
using RetailStore.Domain.Sales;

namespace RetailStore.Data.Services;

/// <summary>A component of a bill of materials: its quantity for one piece of the product, in its smallest unit.</summary>
public sealed record ComponentRequest(int ComponentID, decimal Quantity, string? Notes = null);

/// <summary>The head of an assembly order: the product, the quantity to assemble and the warehouse.</summary>
public sealed record AssemblyRequest(int ProductID, decimal Quantity, int WarehouseID, string? Notes = null);

/// <summary>A row of ProductComponentQuery.</summary>
public sealed record BomLineRow(int ComponentLineID, int ComponentID, string ComponentCode, string ComponentName, string? UnitName,
                                decimal Quantity, decimal AverageCost, decimal EstCost, decimal ComponentStock, string? Notes);

/// <summary>The bill of materials of a product: its components, the estimated cost of one piece (BomCost) and how many pieces
/// the free stock of the warehouse can make (BuildableQty).</summary>
public sealed record BomView(int ProductID, string ProductName, List<BomLineRow> Lines, decimal EstCost, decimal Buildable);

/// <summary>A product that has a bill of materials.</summary>
public sealed record BomRow(int ProductID, string ProductCode, string ProductName, int Components, decimal EstCost);

/// <summary>A row of AssemblyListQuery.</summary>
public sealed record AssemblyRow(int AssemblyID, string AssemblyNumber, DateTime AssemblyDate, int ProductID, string ProductCode,
                                 string ProductName, decimal Quantity, int WarehouseID, string WarehouseName, string Status,
                                 decimal ComponentsCost, decimal UnitCost, DateTime? PostedAt, string? Notes);

/// <summary>A row of AssemblyLineQuery.</summary>
public sealed record AssemblyLineRow(int LineID, int LineNumber, int ComponentID, string ComponentCode, string ComponentName,
                                     decimal QtyPer, decimal Quantity, decimal UnitCost, decimal LineCost);

public sealed record AssemblyView(AssemblyRow Header, List<AssemblyLineRow> Lines);

/// <summary>Assembly and simple manufacturing (modAssembly, docs/123, module 13 of docs/69) on the web: the same checks, their
/// order and their Arabic messages, the same rows. The bill of materials of a product lists its components (products that track
/// stock, never the product itself nor a product made with it) and the quantity of each for one piece. An assembly order is a
/// draft whose lines are built again from it; posting issues each component at its average cost (move type 16) and receives the
/// product in the same warehouse (type 17, reference ASSEMBLY) at the components cost / the quantity, which updates its average;
/// the value stays in the stock of the warehouse, so there is no journal entry. Unposting takes it back.</summary>
public sealed class AssemblyService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string AssemblyForm = "frmAssembly";
    public const int TtAssemblyIssue = 16;
    public const int TtAssemblyReceipt = 17;
    private const string NoPermission = "ليست لديك صلاحية التجميع والتصنيع.";
    private const string NoProduct = "اختر الصنف المجمَّع (صنف يتابع المخزون).";
    private const string NoBom = "عرّف مكونات الصنف أولًا.";
    private const string NotDraft = "أمر التجميع غير موجود أو تم ترحيله.";

    private SalesService Sales => new(factory, permissions);

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, AssemblyForm);

    private async Task<bool> AllowedAsync(int employeeId) =>
        (await permissions.OpenProblemAsync(employeeId, AssemblyForm)).Length == 0 && await permissions.HasPermissionAsync(employeeId, "ASSEMBLY");

    // ------------------------------------------------------------------ the rules

    /// <summary>AssemblyLineQty: the quantity for one piece x the quantity, 4 decimals.</summary>
    public static decimal LineQty(decimal qtyPer, decimal quantity) => MoneyMath.RoundMoney(qtyPer * quantity, 4);

    /// <summary>AssemblyUnitCost: the components cost / the quantity, 4 decimals.</summary>
    public static decimal UnitCostOf(decimal componentsCost, decimal quantity) =>
        quantity <= 0 ? 0 : MoneyMath.RoundMoney(componentsCost / quantity, 4);

    /// <summary>BuildableQty: (quantity for one piece, free stock) of each component -> the whole pieces it can make.</summary>
    public static decimal Buildable(IEnumerable<(decimal Per, decimal Free)> components)
    {
        decimal? best = null;
        foreach (var (per, free) in components)
        {
            decimal n = free <= 0 ? 0 : Math.Floor(free / per);
            if (best is null || n < best)
            {
                best = n;
            }
        }
        return best ?? 0;
    }

    /// <summary>BomContains: is target a component of product at any level (a chain deeper than 20 counts as a loop).</summary>
    public static bool Contains(IReadOnlyDictionary<int, List<int>> bom, int product, int target, int depth = 0)
    {
        if (depth > 20)
        {
            return true;
        }
        return bom.TryGetValue(product, out var parts) && parts.Any(c => c == target || Contains(bom, c, target, depth + 1));
    }

    private static Task<bool> ProductOkAsync(RetailDbContext db, int productId) =>
        db.Products.AnyAsync(p => p.TrackStock && p.IsActive && p.ProductID == productId);

    /// <summary>BomCount: the components of a product that still exist.</summary>
    private static Task<int> BomCountAsync(RetailDbContext db, int productId) =>
        (from c in db.ProductComponents join p in db.Products on c.ComponentID equals p.ProductID where c.ProductID == productId select c).CountAsync();

    // ------------------------------------------------------------------ the bill of materials

    /// <summary>modAssembly.ComponentProblem.</summary>
    public async Task<string> ComponentProblemAsync(int employeeId, int productId, ComponentRequest req)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية التجميع والتصنيع.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await ProductOkAsync(db, productId))
        {
            return "اختر الصنف المجمَّع (صنف يتابع المخزون).";
        }
        if (!await db.Products.AnyAsync(p => p.TrackStock && p.ProductID == req.ComponentID))
        {
            return "اختر المكوّن (صنف يتابع المخزون).";
        }
        if (req.ComponentID == productId)
        {
            return "لا يكون الصنف مكوّنًا لنفسه.";
        }
        var bom = (await db.ProductComponents.AsNoTracking().Select(c => new { c.ProductID, c.ComponentID }).ToListAsync())
                  .GroupBy(c => c.ProductID).ToDictionary(g => g.Key, g => g.Select(c => c.ComponentID).ToList());
        if (Contains(bom, req.ComponentID, productId))
        {
            return "المكوّن يدخل في تجميعه الصنف المجمَّع نفسه، فلا يكون مكوّنًا له.";
        }
        return req.Quantity <= 0 ? "كمية المكوّن أكبر من صفر." : "";
    }

    /// <summary>modAssembly.SetProductComponent: a new component of the product, or the quantity of one already there.</summary>
    public async Task<StockResult> SetComponentAsync(ActingUser user, int productId, ComponentRequest req)
    {
        string msg = await ComponentProblemAsync(user.EmployeeID, productId, req);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var line = await db.ProductComponents.FirstOrDefaultAsync(c => c.ProductID == productId && c.ComponentID == req.ComponentID);
        string action = line is null ? "BOM_ADD" : "BOM_EDIT";
        if (line is null)
        {
            line = new ProductComponents { ProductID = productId, ComponentID = req.ComponentID };
            db.ProductComponents.Add(line);
        }
        line.Quantity = req.Quantity;
        line.Notes = string.IsNullOrWhiteSpace(req.Notes) ? null : Cut(req.Notes.Trim(), 100);
        Audit.LogAction(db, user, action, "ProductComponents", productId.ToString(),
                        "Component=" + req.ComponentID + " Qty=" + InvoiceCalculator.Plain(req.Quantity));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", line.ComponentLineID);
    }

    /// <summary>modAssembly.RemoveProductComponent.</summary>
    public async Task<StockResult> RemoveComponentAsync(ActingUser user, int componentLineId)
    {
        if (!await AllowedAsync(user.EmployeeID))
        {
            return StockResult.Refused(NoPermission);
        }
        await using var db = await factory.CreateDbContextAsync();
        var line = await db.ProductComponents.FirstOrDefaultAsync(c => c.ComponentLineID == componentLineId);
        if (line is null)
        {
            return new StockResult(SaveStatus.Saved, "", componentLineId);
        }
        var snapshot = Audit.Snapshot("ProductComponents", line);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.ProductComponents.Remove(line);
        await db.SaveChangesAsync();
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList();
        await Audit.WriteAsync(db, user, "BOM_DELETE", "ProductComponents", componentLineId.ToString(),
                               Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", componentLineId);
    }

    /// <summary>The bill of materials of a product (ProductComponentQuery), its estimated cost and what the warehouse can make.</summary>
    public async Task<BomView?> BomAsync(int productId, int warehouseId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == productId);
        if (p is null)
        {
            return null;
        }
        var rows = await (from c in db.ProductComponents
                          join k in db.Products on c.ComponentID equals k.ProductID
                          join u in db.Units on k.UnitID equals u.UnitID into us
                          from u in us.DefaultIfEmpty()
                          where c.ProductID == productId
                          orderby c.ComponentLineID
                          select new { c, k.ProductCode, k.ProductName, k.ProductNameEn, k.AverageCost, k.CurrentQuantity,
                                       UnitName = u == null ? null : u.UnitName, UnitNameEn = u == null ? null : u.UnitNameEn }).ToListAsync();
        var lines = rows.Select(r => new BomLineRow(r.c.ComponentLineID, r.c.ComponentID, r.ProductCode, SalesService.Name(r.ProductName, r.ProductNameEn, english),
                                                    r.UnitName is null ? null : SalesService.Name(r.UnitName, r.UnitNameEn, english), r.c.Quantity,
                                                    r.AverageCost, MoneyMath.RoundMoney(r.c.Quantity * r.AverageCost), r.CurrentQuantity, r.c.Notes)).ToList();
        var free = new List<(decimal, decimal)>();
        foreach (var r in rows)
        {
            free.Add((r.c.Quantity, await SalesService.AvailableQtyAsync(db, r.c.ComponentID, warehouseId)
                                    - await SalesService.ReservedQtyAsync(db, r.c.ComponentID, warehouseId)));
        }
        return new BomView(productId, SalesService.Name(p.ProductName, p.ProductNameEn, english), lines, lines.Sum(l => l.EstCost), Buildable(free));
    }

    /// <summary>The products that have a bill of materials, with the number of their components and their estimated cost.</summary>
    public async Task<List<BomRow>> BomsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await (from c in db.ProductComponents
                          join k in db.Products on c.ComponentID equals k.ProductID
                          join p in db.Products on c.ProductID equals p.ProductID
                          select new { p.ProductID, p.ProductCode, p.ProductName, p.ProductNameEn, c.Quantity, k.AverageCost }).ToListAsync();
        return rows.GroupBy(r => r.ProductID)
                   .Select(g => new BomRow(g.Key, g.First().ProductCode, SalesService.Name(g.First().ProductName, g.First().ProductNameEn, english),
                                           g.Count(), g.Sum(r => MoneyMath.RoundMoney(r.Quantity * r.AverageCost))))
                   .OrderBy(r => r.ProductName).ToList();
    }

    // ------------------------------------------------------------------ the assembly order

    /// <summary>modAssembly.AssemblyHeaderProblem.</summary>
    public async Task<string> HeaderProblemAsync(int employeeId, AssemblyRequest req)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية التجميع والتصنيع.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await ProductOkAsync(db, req.ProductID))
        {
            return "اختر الصنف المجمَّع (صنف يتابع المخزون).";
        }
        if (await BomCountAsync(db, req.ProductID) == 0)
        {
            return "عرّف مكونات الصنف أولًا.";
        }
        if (req.Quantity <= 0)
        {
            return "الكمية المطلوب تجميعها أكبر من صفر.";
        }
        return await PurchaseService.WarehouseProblemAsync(db, req.WarehouseID);
    }

    /// <summary>modAssembly.BuildAssemblyLines: a draft's lines again from the bill of materials, at today's averages.</summary>
    private static async Task BuildLinesAsync(RetailDbContext db, AssemblyOrders o)
    {
        if (o.Status != "DRAFT")
        {
            return;
        }
        db.AssemblyLines.RemoveRange(await db.AssemblyLines.Where(x => x.AssemblyID == o.AssemblyID).ToListAsync());
        await db.SaveChangesAsync();
        var parts = await (from c in db.ProductComponents
                           join p in db.Products on c.ComponentID equals p.ProductID
                           where c.ProductID == o.ProductID
                           orderby c.ComponentLineID
                           select new { c.ComponentID, c.Quantity, p.AverageCost }).ToListAsync();
        decimal total = 0;
        short i = 0;
        foreach (var c in parts)
        {
            decimal q = LineQty(c.Quantity, o.Quantity), cost = MoneyMath.RoundMoney(q * c.AverageCost);
            total += cost;
            db.AssemblyLines.Add(new AssemblyLines
            {
                AssemblyID = o.AssemblyID, LineNumber = ++i, ComponentID = c.ComponentID, QtyPer = c.Quantity, Quantity = q,
                UnitCost = c.AverageCost, LineCost = cost,
            });
        }
        o.ComponentsCost = total;
        o.UnitCost = UnitCostOf(total, o.Quantity);
        await db.SaveChangesAsync();
    }

    /// <summary>modAssembly.SaveAssemblyOrder: a new draft (id 0) or a draft changed; its lines are built again.</summary>
    public async Task<StockResult> SaveAsync(ActingUser user, int assemblyId, AssemblyRequest req)
    {
        string msg = await HeaderProblemAsync(user.EmployeeID, req);
        await using var db = await factory.CreateDbContextAsync();
        AssemblyOrders? o = null;
        if (msg.Length == 0 && assemblyId > 0)
        {
            o = await db.AssemblyOrders.FirstOrDefaultAsync(x => x.AssemblyID == assemblyId);
            if (o is null || o.Status != "DRAFT")
            {
                msg = NotDraft;
            }
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        if (o is null)
        {
            o = new AssemblyOrders
            {
                AssemblyNumber = await NumberSequences.NextNumberAsync(db, "ASSEMBLY"), AssemblyDate = DateTime.Now, Status = "DRAFT",
                EmployeeID = user.EmployeeID,
            };
            db.AssemblyOrders.Add(o);
        }
        o.ProductID = req.ProductID;
        o.Quantity = req.Quantity;
        o.WarehouseID = req.WarehouseID;
        o.Notes = string.IsNullOrWhiteSpace(req.Notes) ? null : Cut(req.Notes.Trim(), 255);
        await db.SaveChangesAsync();
        await BuildLinesAsync(db, o);
        Audit.LogAction(db, user, assemblyId == 0 ? "ASSEMBLY_NEW" : "ASSEMBLY_EDIT", "AssemblyOrders", o.AssemblyID.ToString());
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", o.AssemblyID, o.AssemblyNumber);
    }

    private static string Cut(string s, int n) => s.Length > n ? s[..n] : s;

    // ------------------------------------------------------------------ posting, unposting, deleting

    /// <summary>modAssembly.AssemblyPostProblem.</summary>
    public async Task<string> PostProblemAsync(int employeeId, int assemblyId)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية التجميع والتصنيع.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.AssemblyOrders.AsNoTracking().FirstOrDefaultAsync(x => x.AssemblyID == assemblyId);
        if (o is null || o.Status != "DRAFT")
        {
            return "أمر التجميع غير موجود أو تم ترحيله.";
        }
        if (!await ProductOkAsync(db, o.ProductID))
        {
            return "اختر الصنف المجمَّع (صنف يتابع المخزون).";
        }
        if (await BomCountAsync(db, o.ProductID) == 0)
        {
            return "عرّف مكونات الصنف أولًا.";
        }
        string msg = await PurchaseService.WarehouseProblemAsync(db, o.WarehouseID);
        return msg.Length > 0 ? msg : StockService.ClosedPeriodProblem(DateTime.Today, (await SettingsReader.ReadAsync(db)).ClosedThrough);
    }

    /// <summary>modAssembly.PostAssembly: the components leave at their average cost, the product enters at their total cost / the
    /// quantity, in one transaction. confirmStock = the user answered yes to the question on the stock.</summary>
    public async Task<StockResult> PostAsync(ActingUser user, int assemblyId, bool confirmStock = false)
    {
        string msg = await PostProblemAsync(user.EmployeeID, assemblyId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.AssemblyOrders.FirstAsync(x => x.AssemblyID == assemblyId);
        await BuildLinesAsync(db, o);
        var settings = await SettingsReader.ReadAsync(db);
        var lines = await db.AssemblyLines.Where(x => x.AssemblyID == assemblyId).OrderBy(x => x.LineNumber).ToListAsync();
        var ids = lines.Select(l => l.ComponentID).Distinct().ToList();
        var products = await db.Products.AsNoTracking().Where(p => ids.Contains(p.ProductID)).ToDictionaryAsync(p => p.ProductID);
        const string operation = "صرف مكونات التجميع";
        var stock = await Sales.CheckStockAsync(db, settings, user.EmployeeID, lines.Select(l => (products[l.ComponentID], l.Quantity)).ToList(),
                                                o.WarehouseID, operation);
        if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
        {
            return new StockResult(stock.Status, stock.Message);
        }
        var product = await db.Products.AsNoTracking().FirstAsync(p => p.ProductID == o.ProductID);

        await using var tx = await db.Database.BeginTransactionAsync();
        if (stock.ShortList.Length > 0)
        {
            Audit.LogAction(db, user, "NEGATIVE_STOCK", "Products", "",
                            stock.Status == SaveStatus.Saved ? stock.Message : operation + " - approved by user:" + stock.ShortList);
        }
        decimal total = 0;
        foreach (var l in lines)
        {
            decimal cost = await db.Products.Where(p => p.ProductID == l.ComponentID).Select(p => p.AverageCost).FirstAsync();
            l.UnitCost = cost;
            l.LineCost = MoneyMath.RoundMoney(l.Quantity * cost);
            total += l.LineCost;
            await db.SaveChangesAsync();
            await SalesService.ApplyStockMovementAsync(db, user, l.ComponentID, -l.Quantity, TtAssemblyIssue, cost, "ASSEMBLY", assemblyId,
                                                       o.AssemblyNumber, o.WarehouseID, notes: Cut("تجميع " + product.ProductName, 255));
        }
        decimal unitCost = UnitCostOf(total, o.Quantity);
        await SalesService.ApplyStockMovementAsync(db, user, o.ProductID, o.Quantity, TtAssemblyReceipt, unitCost, "ASSEMBLY", assemblyId,
                                                   o.AssemblyNumber, o.WarehouseID, recalcAverage: true);
        var now = DateTime.Now;
        o.Status = "POSTED";
        o.ComponentsCost = total;
        o.UnitCost = unitCost;
        o.AssemblyDate = now;
        o.PostedAt = now;
        Audit.LogAction(db, user, "ASSEMBLY_POST", "AssemblyOrders", o.AssemblyNumber,
                        "Product=" + o.ProductID + " Qty=" + InvoiceCalculator.Plain(o.Quantity) + " Warehouse=" + o.WarehouseID);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", assemblyId, o.AssemblyNumber);
    }

    /// <summary>modAssembly.AssemblyUnpostProblem.</summary>
    public async Task<string> UnpostProblemAsync(int employeeId, int assemblyId)
    {
        if (!await AllowedAsync(employeeId))
        {
            return "ليست لديك صلاحية التجميع والتصنيع.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.AssemblyOrders.AsNoTracking().FirstOrDefaultAsync(x => x.AssemblyID == assemblyId);
        if (o is null || o.Status != "POSTED")
        {
            return "أمر التجميع ليس مُرحَّلًا.";
        }
        return StockService.ClosedPeriodProblem(o.AssemblyDate, (await SettingsReader.ReadAsync(db)).ClosedThrough);
    }

    /// <summary>modAssembly.UnpostAssembly: the product leaves again and the components come back, each average taken back with
    /// WeightedAverage of the opposite quantity at the cost of its move; the order is a draft again.</summary>
    public async Task<StockResult> UnpostAsync(ActingUser user, int assemblyId, bool confirmStock = false)
    {
        string msg = await UnpostProblemAsync(user.EmployeeID, assemblyId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.AssemblyOrders.FirstAsync(x => x.AssemblyID == assemblyId);
        var settings = await SettingsReader.ReadAsync(db);
        var product = await db.Products.AsNoTracking().FirstAsync(p => p.ProductID == o.ProductID);
        const string operation = "إلغاء ترحيل أمر التجميع";
        var stock = await Sales.CheckStockAsync(db, settings, user.EmployeeID, [(product, o.Quantity)], o.WarehouseID, operation);
        if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
        {
            return new StockResult(stock.Status, stock.Message);
        }
        var before = Audit.Snapshot("AssemblyOrders", o);
        await using var tx = await db.Database.BeginTransactionAsync();
        if (stock.ShortList.Length > 0)
        {
            Audit.LogAction(db, user, "NEGATIVE_STOCK", "Products", "",
                            stock.Status == SaveStatus.Saved ? stock.Message : operation + " - approved by user:" + stock.ShortList);
        }
        var moves = await db.InventoryTransactions.Where(t => t.ReferenceType == "ASSEMBLY" && t.ReferenceID == assemblyId)
                            .OrderByDescending(t => t.TransactionID).ToListAsync();
        foreach (var m in moves)
        {
            var p = await db.Products.FirstAsync(x => x.ProductID == m.ProductID);
            p.AverageCost = InvoiceCalculator.WeightedAverage(p.CurrentQuantity, p.AverageCost, -m.Quantity, m.UnitCost);
            p.CurrentQuantity -= m.Quantity;
            p.UpdatedAt = DateTime.Now;
            await db.SaveChangesAsync();
        }
        db.InventoryTransactions.RemoveRange(moves);
        o.Status = "DRAFT";
        o.PostedAt = null;
        await db.SaveChangesAsync();
        var after = Audit.Snapshot("AssemblyOrders", o);
        var changes = before.Zip(after).Where(x => !Audit.SameValue(x.First.Value, x.Second.Value))
                            .Select(x => new AuditChange(x.First.Field, x.First.Caption, Audit.ValueText(x.First.Value), Audit.ValueText(x.Second.Value)))
                            .ToList();
        await Audit.WriteAsync(db, user, "ASSEMBLY_UNPOST", "AssemblyOrders", assemblyId.ToString(),
                               Audit.Label(after.Select(a => (a.Field, a.Value))), changes);
        await BuildLinesAsync(db, o);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", assemblyId, o.AssemblyNumber);
    }

    /// <summary>modAssembly.DeleteAssembly: a draft only, with its lines.</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int assemblyId)
    {
        if (!await AllowedAsync(user.EmployeeID))
        {
            return StockResult.Refused(NoPermission);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.AssemblyOrders.FirstOrDefaultAsync(x => x.AssemblyID == assemblyId);
        if (o is null || o.Status != "DRAFT")
        {
            return StockResult.Refused("يُحذف أمر التجميع غير المرحَّل فقط. ألغِ ترحيله أولًا.");
        }
        var snapshot = Audit.Snapshot("AssemblyOrders", o);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.AssemblyLines.RemoveRange(await db.AssemblyLines.Where(x => x.AssemblyID == assemblyId).ToListAsync());
        db.AssemblyOrders.Remove(o);
        await db.SaveChangesAsync();
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList();
        await Audit.WriteAsync(db, user, "ASSEMBLY_DELETE", "AssemblyOrders", assemblyId.ToString(),
                               Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", assemblyId, o.AssemblyNumber);
    }

    // ------------------------------------------------------------------ what the screen reads

    /// <summary>AssemblyListQuery, the newest first; optionally the orders of one product.</summary>
    public async Task<List<AssemblyRow>> ListAsync(int? productId, bool english, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await (from o in db.AssemblyOrders
                          join p in db.Products on o.ProductID equals p.ProductID
                          join w in db.Warehouses on o.WarehouseID equals w.WarehouseID
                          where productId == null || o.ProductID == productId
                          orderby o.AssemblyID descending
                          select new { o, p.ProductCode, p.ProductName, p.ProductNameEn, w.WarehouseName, w.WarehouseNameEn }).Take(take).ToListAsync();
        return rows.Select(r => new AssemblyRow(r.o.AssemblyID, r.o.AssemblyNumber, r.o.AssemblyDate, r.o.ProductID, r.ProductCode,
                                                SalesService.Name(r.ProductName, r.ProductNameEn, english), r.o.Quantity, r.o.WarehouseID,
                                                SalesService.Name(r.WarehouseName, r.WarehouseNameEn, english), r.o.Status, r.o.ComponentsCost,
                                                r.o.UnitCost, r.o.PostedAt, r.o.Notes)).ToList();
    }

    /// <summary>An order with its lines (a draft is built again first, as AssemblyShow).</summary>
    public async Task<AssemblyView?> GetAsync(int assemblyId, bool english)
    {
        await using (var db = await factory.CreateDbContextAsync())
        {
            var o = await db.AssemblyOrders.FirstOrDefaultAsync(x => x.AssemblyID == assemblyId);
            if (o is null)
            {
                return null;
            }
            await BuildLinesAsync(db, o);
        }
        var header = (await ListAsync(null, english, int.MaxValue)).First(r => r.AssemblyID == assemblyId);
        await using var dbr = await factory.CreateDbContextAsync();
        var lines = (await (from x in dbr.AssemblyLines
                            join k in dbr.Products on x.ComponentID equals k.ProductID
                            where x.AssemblyID == assemblyId
                            orderby x.LineNumber
                            select new { x, k.ProductCode, k.ProductName, k.ProductNameEn }).ToListAsync())
                    .Select(r => new AssemblyLineRow(r.x.LineID, r.x.LineNumber, r.x.ComponentID, r.ProductCode,
                                                     SalesService.Name(r.ProductName, r.ProductNameEn, english), r.x.QtyPer, r.x.Quantity,
                                                     r.x.UnitCost, r.x.LineCost)).ToList();
        return new AssemblyView(header, lines);
    }

    /// <summary>The active products that track stock (cboProduct, cboComponent).</summary>
    public async Task<List<(int Id, string Name)>> ProductsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Products.AsNoTracking().Where(p => p.TrackStock && p.IsActive).OrderBy(p => p.ProductName)
                        .Select(p => new { p.ProductID, p.ProductName, p.ProductNameEn }).ToListAsync())
               .Select(p => (p.ProductID, SalesService.Name(p.ProductName, p.ProductNameEn, english))).ToList();
    }

    /// <summary>The active warehouses (cboWarehouse).</summary>
    public async Task<List<(int Id, string Name)>> WarehousesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Warehouses.AsNoTracking().Where(w => w.IsActive).OrderBy(w => w.WarehouseID)
                        .Select(w => new { w.WarehouseID, w.WarehouseName, w.WarehouseNameEn }).ToListAsync())
               .Select(w => (w.WarehouseID, SalesService.Name(w.WarehouseName, w.WarehouseNameEn, english))).ToList();
    }
}
