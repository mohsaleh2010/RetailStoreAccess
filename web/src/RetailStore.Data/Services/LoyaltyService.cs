using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;

namespace RetailStore.Data.Services;

/// <summary>The points balance of a customer (qryLoyaltyBalance / LoyaltyBalanceQuery).</summary>
public sealed record LoyaltyCustomerRow(int CustomerID, string CustomerName, string? Mobile, int Earned, int Redeemed, int Adjusted,
                                        int Points, decimal PointsValue);

/// <summary>A move of LoyaltyMoves (lstMoves of frmLoyalty): the invoice of an EARN, the coupon of a REDEEM.</summary>
public sealed record LoyaltyMoveRow(int MoveID, DateTime MoveDate, string MoveType, int Points, string? Document, string? Notes,
                                    bool CouponUsed);

/// <summary>A gift card of GiftCardQuery.</summary>
public sealed record GiftCardRow(int GiftCardID, string CardCode, string? HolderName, DateTime CreatedAt, decimal Amount, int CustomerID,
                                 decimal CardBalance, decimal SpentAmount);

/// <summary>The settings of the points (Settings.Loyalty*).</summary>
public sealed record LoyaltySettings(bool Enabled, decimal EarnAmount, decimal PointValue, int MinRedeem, int CouponDays, DateTime? StartDate);

/// <summary>A gift card sold (CreateGiftCard).</summary>
public sealed record GiftCardRequest(decimal Amount, string? HolderName, int PaymentMethodID, string? Notes);

/// <summary>Loyalty points and gift cards (modLoyalty, docs/118) on the web: the same checks, their order and their Arabic messages,
/// the same rows. Each sales invoice of a registered customer (not the cash customer, not a gift card customer) from
/// LoyaltyStartDate earns Int((total - returns) / LoyaltyEarnAmount) points in one EARN row (SyncAsync); redeeming = a one-use coupon
/// of docs/114 (LP-) worth points x LoyaltyPointValue; a gift card = a customer of its own and a receipt voucher on it, spent by a
/// credit sale to that customer. No journal of its own.</summary>
public sealed class LoyaltyService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string LoyaltyForm = "frmLoyalty";

    public const string Disabled = "نقاط الولاء غير مفعَّلة: فعّلها من شاشة نقاط الولاء وبطاقات الهدايا.";
    public const string Excluded = "لا تُحسب نقاط للعميل النقدي ولا لعميل بطاقة هدية.";

    private SalesService Sales => new(factory, permissions);

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, LoyaltyForm);

    /// <summary>The screen first, then CanScreenAction of the button with the message of the module.</summary>
    private async Task<string> ScreenProblemAsync(int employeeId, ScreenAction action)
    {
        string msg = await permissions.OpenProblemAsync(employeeId, LoyaltyForm);
        if (msg.Length > 0)
        {
            return msg;
        }
        if ((await permissions.ActionProblemAsync(employeeId, LoyaltyForm, action)).Length > 0)
        {
            return action switch
            {
                ScreenAction.Delete => "لا تملك صلاحية الحذف في شاشة نقاط الولاء.",
                ScreenAction.Edit => "لا تملك صلاحية التعديل في شاشة نقاط الولاء.",
                _ => "لا تملك صلاحية الإضافة في شاشة نقاط الولاء.",
            };
        }
        return "";
    }

    // ------------------------------------------------------------------ the rules

    /// <summary>InvoicePoints: Int((total - returns) / the amount of a point), never below 0.</summary>
    public static int InvoicePoints(decimal total, decimal returned, decimal earnAmount)
    {
        if (earnAmount <= 0)
        {
            return 0;
        }
        decimal net = total - returned;
        return net <= 0 ? 0 : (int)Math.Floor(net / earnAmount);
    }

    /// <summary>GiftCardName: «بطاقة هدية» + the code (+ « - » + the holder).</summary>
    public static string CardName(string code, string? holder)
    {
        string h = (holder ?? "").Trim();
        return "بطاقة هدية " + code + (h.Length > 0 ? " - " + h : "");
    }

    private static async Task<bool> ExcludedAsync(RetailDbContext db, Settings s, int customerId) =>
        customerId == s.DefaultCustomerID || await db.GiftCards.AnyAsync(g => g.CustomerID == customerId);

    public async Task<int> BalanceAsync(int customerId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await BalanceAsync(db, customerId);
    }

    private static async Task<int> BalanceAsync(RetailDbContext db, int customerId) =>
        await db.LoyaltyMoves.Where(m => m.CustomerID == customerId).SumAsync(m => (int?)m.Points) ?? 0;

    public async Task<LoyaltySettings> SettingsAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        return new LoyaltySettings(s.LoyaltyEnabled, s.LoyaltyEarnAmount, s.LoyaltyPointValue, s.LoyaltyMinRedeem ?? 100,
                                   s.LoyaltyCouponDays ?? 30, s.LoyaltyStartDate);
    }

    // ------------------------------------------------------------------ the points of the invoices

    /// <summary>SyncLoyalty: the EARN row of each new invoice, the returns of the old ones; the number of rows changed.</summary>
    public async Task<int> SyncAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        if (!s.LoyaltyEnabled)
        {
            return 0;
        }
        var cards = db.GiftCards.Select(g => g.CustomerID);
        var q = db.SalesInvoices.AsNoTracking().Where(h => h.CustomerID != s.DefaultCustomerID && !cards.Contains(h.CustomerID));
        if (s.LoyaltyStartDate is { } start)
        {
            q = q.Where(h => h.InvoiceDate >= start.Date);
        }
        var invoices = await q.Select(h => new { h.SalesInvoiceID, h.CustomerID, h.InvoiceDate, h.TotalAmount }).ToListAsync();
        var ids = invoices.Select(h => h.SalesInvoiceID).ToList();
        var returns = (await db.SalesReturns.AsNoTracking().Where(r => ids.Contains(r.SalesInvoiceID))
                .Select(r => new { r.SalesInvoiceID, r.TotalAmount }).ToListAsync())
            .GroupBy(r => r.SalesInvoiceID).ToDictionary(g => g.Key, g => g.Sum(r => r.TotalAmount));
        var moves = await db.LoyaltyMoves.Where(m => m.SalesInvoiceID != null && ids.Contains(m.SalesInvoiceID.Value))
            .ToDictionaryAsync(m => m.SalesInvoiceID!.Value);
        int changed = 0;
        foreach (var h in invoices)
        {
            decimal returned = returns.GetValueOrDefault(h.SalesInvoiceID);
            if (!moves.TryGetValue(h.SalesInvoiceID, out var m))
            {
                int pts = InvoicePoints(h.TotalAmount, returned, s.LoyaltyEarnAmount);
                if (pts > 0)
                {
                    db.LoyaltyMoves.Add(new LoyaltyMoves
                    {
                        CustomerID = h.CustomerID, MoveDate = h.InvoiceDate.Date, MoveType = "EARN", SalesInvoiceID = h.SalesInvoiceID,
                        Points = pts, EarnAmount = s.LoyaltyEarnAmount,
                    });
                    changed++;
                }
            }
            else
            {
                int pts = InvoicePoints(h.TotalAmount, returned, m.EarnAmount > 0 ? m.EarnAmount : s.LoyaltyEarnAmount);
                if (pts != m.Points)
                {
                    m.Points = pts;
                    changed++;
                }
            }
        }
        await db.SaveChangesAsync();
        return changed;
    }

    // ------------------------------------------------------------------ what the screen reads

    /// <summary>LoyaltyBalanceQuery: the customers with moves, the biggest balance first.</summary>
    public async Task<List<LoyaltyCustomerRow>> CustomersAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        var sums = await db.LoyaltyMoves.AsNoTracking().GroupBy(m => m.CustomerID).Select(g => new
        {
            CustomerID = g.Key, Points = g.Sum(m => m.Points),
            Earned = g.Sum(m => m.MoveType == "EARN" ? m.Points : 0),
            Redeemed = g.Sum(m => m.MoveType == "REDEEM" ? -m.Points : 0),
            Adjusted = g.Sum(m => m.MoveType == "ADJUST" ? m.Points : 0),
        }).ToListAsync();
        var ids = sums.Select(x => x.CustomerID).ToList();
        var customers = await db.Customers.AsNoTracking().Where(c => ids.Contains(c.CustomerID)).ToDictionaryAsync(c => c.CustomerID);
        return sums.Where(x => customers.ContainsKey(x.CustomerID)).Select(x =>
        {
            var c = customers[x.CustomerID];
            return new LoyaltyCustomerRow(x.CustomerID, SalesService.Name(c.CustomerName, c.CustomerNameEn, english), c.Mobile, x.Earned,
                                          x.Redeemed, x.Adjusted, x.Points, x.Points * s.LoyaltyPointValue);
        }).OrderByDescending(r => r.Points).ThenBy(r => r.CustomerName).ToList();
    }

    /// <summary>The customers that may earn points (cboCustomer): active, not a gift card customer.</summary>
    public async Task<List<(int Id, string Name)>> PickableCustomersAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var cards = db.GiftCards.Select(g => g.CustomerID);
        return (await db.Customers.AsNoTracking().Where(c => c.IsActive && !cards.Contains(c.CustomerID)).ToListAsync())
            .Select(c => (c.CustomerID, SalesService.Name(c.CustomerName, c.CustomerNameEn, english))).OrderBy(c => c.Item2).ToList();
    }

    /// <summary>LoyaltyCustomerPicked: the moves of a customer, newest first.</summary>
    public async Task<List<LoyaltyMoveRow>> MovesAsync(int customerId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var moves = await db.LoyaltyMoves.AsNoTracking().Where(m => m.CustomerID == customerId)
            .OrderByDescending(m => m.MoveDate).ThenByDescending(m => m.MoveID).ToListAsync();
        var invIds = moves.Where(m => m.SalesInvoiceID != null).Select(m => m.SalesInvoiceID!.Value).ToList();
        var couponIds = moves.Where(m => m.CouponID != null).Select(m => m.CouponID!.Value).ToList();
        var invoices = await db.SalesInvoices.AsNoTracking().Where(h => invIds.Contains(h.SalesInvoiceID))
            .ToDictionaryAsync(h => h.SalesInvoiceID, h => h.InvoiceNumber);
        var coupons = await db.Coupons.AsNoTracking().Where(c => couponIds.Contains(c.CouponID)).ToDictionaryAsync(c => c.CouponID, c => c.CouponCode);
        var used = await db.SalesInvoices.AsNoTracking().Where(h => h.CouponID != null && couponIds.Contains(h.CouponID.Value))
            .Select(h => h.CouponID!.Value).Distinct().ToListAsync();
        return moves.Select(m => new LoyaltyMoveRow(m.MoveID, m.MoveDate, m.MoveType, m.Points,
            m.MoveType == "EARN" ? (m.SalesInvoiceID is { } i ? invoices.GetValueOrDefault(i) : null)
                                 : (m.CouponID is { } c ? coupons.GetValueOrDefault(c) : null),
            m.Notes, m.CouponID is { } k && used.Contains(k))).ToList();
    }

    /// <summary>GiftCardQuery: the cards, newest first, with what is left of each (the credit balance of its customer).</summary>
    public async Task<List<GiftCardRow>> CardsAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var cards = await db.GiftCards.AsNoTracking().OrderByDescending(g => g.GiftCardID).ToListAsync();
        var ids = cards.Select(g => g.CustomerID).ToList();
        var balances = await db.Customers.AsNoTracking().Where(c => ids.Contains(c.CustomerID))
            .ToDictionaryAsync(c => c.CustomerID, c => c.CurrentBalance);
        return cards.Select(g =>
        {
            decimal b = balances.GetValueOrDefault(g.CustomerID);
            return new GiftCardRow(g.GiftCardID, g.CardCode, g.HolderName, g.CreatedAt, g.Amount, g.CustomerID, b < 0 ? -b : 0,
                                   g.Amount + (b < 0 ? b : 0));
        }).ToList();
    }

    // ------------------------------------------------------------------ redeeming and adjusting

    /// <summary>modLoyalty.RedeemProblem, in its order.</summary>
    public async Task<string> RedeemProblemAsync(ActingUser user, int customerId, int points)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        if (!s.LoyaltyEnabled)
        {
            return Disabled;
        }
        if (customerId <= 0)
        {
            return "اختر العميل.";
        }
        if (await ExcludedAsync(db, s, customerId))
        {
            return Excluded;
        }
        if (points <= 0)
        {
            return "اكتب عدد النقاط.";
        }
        int minRedeem = s.LoyaltyMinRedeem ?? 1;
        int balance = await BalanceAsync(db, customerId);
        if (points < minRedeem)
        {
            return "أقل عدد يُستبدل " + minRedeem.ToString(CultureInfo.InvariantCulture) + " نقطة.";
        }
        if (points > balance)
        {
            return "النقاط أكبر من رصيد العميل (" + balance.ToString(CultureInfo.InvariantCulture) + " نقطة).";
        }
        if (s.LoyaltyPointValue <= 0)
        {
            return "قيمة النقطة صفر: اكتبها في إعدادات نقاط الولاء.";
        }
        return "";
    }

    /// <summary>modLoyalty.RedeemPoints: a one-use coupon worth points x the value of a point (half to even, as VBA Round), valid
    /// LoyaltyCouponDays days with that value as its least invoice, and a REDEEM row; Number = the coupon code.</summary>
    public async Task<StockResult> RedeemAsync(ActingUser user, int customerId, int points)
    {
        await SyncAsync();
        string msg = await RedeemProblemAsync(user, customerId, points);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        decimal amount = Math.Round(points * s.LoyaltyPointValue, 2, MidpointRounding.ToEven);
        string name = "استبدال نقاط " + (await db.Customers.Where(c => c.CustomerID == customerId).Select(c => c.CustomerName).FirstAsync());
        await using var tx = await db.Database.BeginTransactionAsync();
        var coupon = new Coupons
        {
            CouponCode = await NumberSequences.NextNumberAsync(db, "LOYALTY_COUPON"), CouponName = name[..Math.Min(100, name.Length)],
            DiscountPercent = 0, DiscountAmount = amount, MinInvoice = amount, MaxUses = 1, ValidFrom = DateTime.Today,
            ValidTo = DateTime.Today.AddDays(s.LoyaltyCouponDays ?? 30), IsActive = true, Notes = "LOYALTY",
        };
        db.Coupons.Add(coupon);
        await db.SaveChangesAsync();
        db.LoyaltyMoves.Add(new LoyaltyMoves
        {
            CustomerID = customerId, MoveDate = DateTime.Now, MoveType = "REDEEM", Points = -points, PointValue = s.LoyaltyPointValue,
            CouponID = coupon.CouponID, EmployeeID = user.EmployeeID,
        });
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "LOYALTY_REDEEM", "LoyaltyMoves", customerId.ToString(CultureInfo.InvariantCulture),
                        points.ToString(CultureInfo.InvariantCulture) + " = " + coupon.CouponCode);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", coupon.CouponID, coupon.CouponCode);
    }

    /// <summary>modLoyalty.AdjustProblem, in its order.</summary>
    public async Task<string> AdjustProblemAsync(ActingUser user, int customerId, int points, string? notes)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        if (!s.LoyaltyEnabled)
        {
            return Disabled;
        }
        if (customerId <= 0)
        {
            return "اختر العميل.";
        }
        if (await ExcludedAsync(db, s, customerId))
        {
            return Excluded;
        }
        if (points == 0)
        {
            return "اكتب عدد النقاط.";
        }
        if (string.IsNullOrWhiteSpace(notes))
        {
            return "اكتب سبب تعديل النقاط في الملاحظات.";
        }
        int balance = await BalanceAsync(db, customerId);
        return balance + points < 0 ? "النقاط أكبر من رصيد العميل (" + balance.ToString(CultureInfo.InvariantCulture) + " نقطة)." : "";
    }

    public async Task<StockResult> AdjustAsync(ActingUser user, int customerId, int points, string? notes)
    {
        await SyncAsync();
        string msg = await AdjustProblemAsync(user, customerId, points, notes);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        string note = notes!.Trim();
        var m = new LoyaltyMoves
        {
            CustomerID = customerId, MoveDate = DateTime.Now, MoveType = "ADJUST", Points = points,
            Notes = note[..Math.Min(255, note.Length)], EmployeeID = user.EmployeeID,
        };
        db.LoyaltyMoves.Add(m);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "LOYALTY_ADJUST", "LoyaltyMoves", customerId.ToString(CultureInfo.InvariantCulture),
                        points.ToString(CultureInfo.InvariantCulture) + " " + note);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", m.MoveID);
    }

    /// <summary>modLoyalty.CancelRedemption: only a redemption whose coupon was not used; the move and its coupon go.</summary>
    public async Task<StockResult> CancelRedemptionAsync(ActingUser user, int moveId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var m = await db.LoyaltyMoves.FirstOrDefaultAsync(x => x.MoveID == moveId);
        if (m is null || m.MoveType != "REDEEM")
        {
            return StockResult.Refused("اختر حركة استبدال من حركات العميل.");
        }
        Coupons? coupon = m.CouponID is { } cid ? await db.Coupons.FirstOrDefaultAsync(c => c.CouponID == cid) : null;
        if (coupon is not null && await db.SalesInvoices.AnyAsync(h => h.CouponID == coupon.CouponID))
        {
            return StockResult.Refused("استُعمل كوبون هذا الاستبدال في فاتورة، فلا يُلغى.");
        }
        var moveBefore = Audit.Snapshot("LoyaltyMoves", m);
        var couponBefore = coupon is null ? null : Audit.Snapshot("Coupons", coupon);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.LoyaltyMoves.Remove(m);
        await db.SaveChangesAsync();
        if (coupon is not null)
        {
            db.Coupons.Remove(coupon);
            await db.SaveChangesAsync();
        }
        await tx.CommitAsync();
        await LineAudit.DeletedAsync(db, user, "LOYALTY_DELETE", "LoyaltyMoves", moveId, moveBefore);
        if (coupon is not null)
        {
            await LineAudit.DeletedAsync(db, user, "LOYALTY_DELETE", "Coupons", coupon.CouponID, couponBefore!);
        }
        return new StockResult(SaveStatus.Saved, "", moveId);
    }

    // ------------------------------------------------------------------ gift cards

    /// <summary>modLoyalty.GiftCardProblem, in its order.</summary>
    public async Task<string> GiftCardProblemAsync(ActingUser user, GiftCardRequest req)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return msg;
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "CUSTOMER_PAYMENTS"))
        {
            return "لا تملك صلاحية سندات القبض.";
        }
        if (req.Amount <= 0)
        {
            return "اكتب قيمة البطاقة.";
        }
        return req.PaymentMethodID <= 0 ? "اختر طريقة الدفع." : "";
    }

    /// <summary>modLoyalty.CreateGiftCard: a customer of the card (credit allowed up to 0.01), a receipt voucher on it (above its
    /// balance on purpose: no question), then the card; Number = the card code. The customer goes again if the voucher is refused.</summary>
    public async Task<StockResult> CreateGiftCardAsync(ActingUser user, GiftCardRequest req)
    {
        string msg = await GiftCardProblemAsync(user, req);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        string code;
        int customerId;
        await using (var db = await factory.CreateDbContextAsync())
        {
            code = await NumberSequences.NextNumberAsync(db, "GIFT_CARD");
            string name = CardName(code, req.HolderName);
            var c = new Customers
            {
                CustomerName = name[..Math.Min(150, name.Length)], AllowCredit = true, CreditLimit = 0.01m, CurrentBalance = 0,
                Notes = "GIFT_CARD",
            };
            db.Customers.Add(c);
            await db.SaveChangesAsync();
            customerId = c.CustomerID;
        }
        var pay = await Sales.PostPaymentAsync(user, new PaymentRequest(customerId, req.Amount, req.PaymentMethodID, "بطاقة هدية " + code),
                                               confirmOverBalance: true);
        await using var db2 = await factory.CreateDbContextAsync();
        if (pay.Status != SaveStatus.Saved)
        {
            await db2.Customers.Where(c => c.CustomerID == customerId).ExecuteDeleteAsync();
            return StockResult.Refused(pay.Message);
        }
        string holder = (req.HolderName ?? "").Trim();
        string notes = (req.Notes ?? "").Trim();
        var card = new GiftCards
        {
            CardCode = code, CustomerID = customerId, Amount = pay.Total, HolderName = holder.Length > 0 ? holder[..Math.Min(100, holder.Length)] : null,
            Notes = notes.Length > 0 ? notes[..Math.Min(255, notes.Length)] : null, PaymentID = pay.InvoiceID, EmployeeID = user.EmployeeID,
        };
        db2.GiftCards.Add(card);
        await db2.SaveChangesAsync();
        Audit.LogAction(db2, user, "GIFT_CARD", "GiftCards", code, pay.Total.ToString("0.00", CultureInfo.InvariantCulture));
        await db2.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", card.GiftCardID, code);
    }

    // ------------------------------------------------------------------ the settings

    /// <summary>modLoyalty.LoyaltySettingsProblem then the save (LOYALTY_SETTINGS), then SyncLoyalty.</summary>
    public async Task<string> SaveSettingsAsync(ActingUser user, LoyaltySettings value)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        if (value.EarnAmount <= 0)
        {
            return "مبلغ النقطة يجب أن يكون أكبر من صفر";
        }
        if (value.PointValue < 0)
        {
            return "قيمة النقطة لا تكون سالبة.";
        }
        if (value.MinRedeem < 1)
        {
            return "أقل عدد للاستبدال نقطة واحدة";
        }
        if (value.CouponDays < 1)
        {
            return "صلاحية الكوبون يوم واحد على الأقل";
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            var s = await db.Settings.FirstAsync(x => x.SettingID == 1);
            s.LoyaltyEnabled = value.Enabled;
            s.LoyaltyEarnAmount = value.EarnAmount;
            s.LoyaltyPointValue = value.PointValue;
            s.LoyaltyMinRedeem = value.MinRedeem;
            s.LoyaltyCouponDays = (short)Math.Min(value.CouponDays, short.MaxValue);
            s.LoyaltyStartDate = value.StartDate?.Date;
            Audit.LogAction(db, user, "LOYALTY_SETTINGS", "Settings", "1",
                            value.EarnAmount.ToString("0.00", CultureInfo.InvariantCulture) + " / " +
                            value.PointValue.ToString("0.0000", CultureInfo.InvariantCulture));
            await db.SaveChangesAsync();
        }
        await SyncAsync();
        return "";
    }
}
