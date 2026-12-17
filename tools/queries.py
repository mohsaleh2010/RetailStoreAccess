"""Phase 4: saved queries (Access SQL), the test fixture and expected results.

Dialect rules (checked by tests/test_queries.py):
  * Access SQL only: IIf, Nz(x, 0), INNER/LEFT JOIN with nested parentheses,
    no CASE / COALESCE / LIMIT / TOP / COUNT(DISTINCT) / || inside saved queries.
  * Numeric Nz() is always wrapped in CCur() - Access otherwise types the
    column as text.
  * An alias never appears inside its own expression (Access "circular
    reference" error) and union branches have the same number of columns.
  * Parameters come from QDate('...') / QLong('...') (modQueryParams).
  * A query may only use queries defined above it (creation order).
"""

from dataclasses import dataclass, field
from typing import Dict, List, Optional
import message_reference as MR


@dataclass
class Query:
    name: str
    caption: str
    sql: str
    params: List[str] = field(default_factory=list)


def period(col):
    return f"{col} >= QDate('PeriodStart') AND {col} < QDate('PeriodEnd')"


def nz(expr):
    return f"CCur(Nz({expr}, 0))"


P = ["PeriodStart", "PeriodEnd"]


# --------------------------------------------------------------------------
# Journal entries: one query per kind of operation gives the lines of its entry
# (SourceType, SourceID, SourceNumber, SourceDate, LineOrder, AccountCode, Debit, Credit, LineText).
# modJournal.SyncJournal creates / refreshes one entry per (SourceType, SourceID).
# --------------------------------------------------------------------------
def cash_account(a):
    """The cash box of a document (110000 + box), else 1190 (cash without a box), the bank of a bank
    transfer (120000 + bank), or 1200 (Mada / wallets waiting for the bank settlement)."""
    return (f"IIf({a}.CashBoxID Is Null, IIf({a}.PaymentMethodID Is Null Or {a}.PaymentMethodID = 1, 1190, "
            f"IIf({a}.BankID Is Null, 1200, 120000 + {a}.BankID)), 110000 + {a}.CashBoxID)")


def attachment_kind_name(col):
    """The name of the kind of an attachment (docs/126): IIf over attachment_reference.KINDS, the last one the default."""
    from attachment_reference import KINDS
    out = f"'{KINDS[-1][1]}'"
    for code, caption, *_ in reversed(KINDS[:-1]):
        out = f"IIf({col} = '{code}', '{caption}', {out})"
    return out


def message_name(col, pairs):
    """The name of a code of the messages (docs/127): IIf over its pairs, the last one the default."""
    out = f"'{pairs[-1][1]}'"
    for code, caption in reversed(pairs[:-1]):
        out = f"IIf({col} = '{code}', '{caption}', {out})"
    return out


def installment_lines_sql(where: str) -> str:
    """The installments left of every plan with their invoice and customer (docs/115)."""
    return f"""
SELECT s.InstallmentLineID, s.PlanID, h.InvoiceNumber, h.InvoiceDate, p.CustomerID, c.CustomerName, c.Mobile,
       s.InstallmentNo, p.InstallmentCount, s.DueDate, s.Amount, s.PaidPart, s.LeftPart,
       IIf(s.DueDate < Date(), DateDiff('d', s.DueDate, Date()), 0) AS DaysLate,
       IIf(s.DueDate < Date(), 'متأخر', IIf(s.DueDate = Date(), 'مستحق اليوم', 'قادم')) AS StateName
FROM ((qryInstallmentStatus AS s INNER JOIN InstallmentPlans AS p ON s.PlanID = p.PlanID)
      INNER JOIN SalesInvoices AS h ON p.SalesInvoiceID = h.SalesInvoiceID)
     INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID
WHERE {where}
ORDER BY s.DueDate, h.InvoiceNumber, s.InstallmentNo"""


def jline(stype, key, number, when, party, order, account, debit, credit, text, source, where, center="0"):
    """party: the customer / supplier / payee of the operation (the entry description).
    center: the cost centre of the line (0 = not allocated)."""
    return (f"SELECT {stype} AS SourceType, {key} AS SourceID, {number} AS SourceNumber, {when} AS SourceDate, "
            f"{party} AS Party, {order} AS LineOrder, {account} AS AccountCode, {debit} AS Debit, "
            f"{credit} AS Credit, {text} AS LineText, {center} AS CostCenter\nFROM {source}\nWHERE {where}")


def with_center(sql, expr):
    """Every line of the entry on the cost centre of its document."""
    return sql.replace(", 0 AS CostCenter\n", f", {expr} AS CostCenter\n")


def cc(alias, field="CostCenterID"):
    """The cost centre of a document, 0 when it has none."""
    return f"IIf({alias}.{field} Is Null, 0, {alias}.{field})"


def stock_account(warehouse):
    """The stock account of a warehouse (docs/58): 1400 for the main one, 140000 + its number for the others."""
    return f"IIf({warehouse} = 1, 1400, 140000 + {warehouse})"


def jquery(branches):
    return "\nUNION ALL\n".join(branches)


ZERO = "CCur(0)"
JOURNAL_SOURCE_QUERIES = ["qryJournalSale", "qryJournalSalesReturn", "qryJournalPurchase", "qryJournalPurchaseReturn",
                          "qryJournalPayments", "qryJournalExpense", "qryJournalCashVoucher", "qryJournalStock",
                          "qryJournalOpening", "qryJournalManual", "qryJournalYearClose", "qryJournalVatReturn",
                          "qryJournalBankTx", "qryJournalCheque", "qryJournalAsset", "qryJournalDepreciation",
                          "qryJournalPayroll", "qryJournalCommission", "qryJournalStockTransfer",
                          "qryJournalStockDocument", "qryJournalStockNote", "qryJournalAssetReval",
                          "qryJournalAssetTransfer", "qryJournalRepShortage", "qryJournalLandedCost"]


def _sale():
    # an invoice made from a delivery note (docs/61) takes its cost out of 1430: the note took the goods out
    src = "SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID"
    cost = (f"(({src}) INNER JOIN qrySaleCost AS k ON h.SalesInvoiceID = k.SalesInvoiceID) "
            "LEFT JOIN qryInvoicedNotes AS nv ON h.SalesInvoiceID = nv.SalesInvoiceID")
    k = ("'SALE'", "h.SalesInvoiceID", "h.InvoiceNumber", "h.InvoiceDate", "c.CustomerName")
    return with_center(jquery([
        jline(*k, 1, cash_account("h"), "h.PaidAmount", ZERO, "c.CustomerName", src, "h.PaidAmount <> 0"),
        jline(*k, 2, 1300, "h.RemainingAmount", ZERO, "c.CustomerName", src, "h.RemainingAmount <> 0"),
        jline(*k, 3, 4100, ZERO, "h.TaxableAmount", "'المبيعات'", src, "h.TaxableAmount <> 0"),
        jline(*k, 4, 2200, ZERO, "h.Tax", "'ضريبة المخرجات'", src, "h.Tax <> 0"),
        jline(*k, 5, 5100, "k.SaleCost", ZERO, "'تكلفة البضاعة المباعة'", cost, "k.SaleCost <> 0"),
        jline(*k, 6, f"IIf(nv.StockNoteID Is Null, {stock_account('h.WarehouseID')}, 1430)", ZERO, "k.SaleCost",
              "'المخزون'", cost, "k.SaleCost <> 0")]), cc("h"))


def _sales_return():
    src = "SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID"
    cost = f"({src}) INNER JOIN qryReturnCost AS k ON r.SalesReturnID = k.SalesReturnID"
    k = ("'SALES_RETURN'", "r.SalesReturnID", "r.ReturnNumber", "r.ReturnDate", "c.CustomerName")
    return with_center(jquery([
        jline(*k, 1, 4110, "r.TaxableAmount", ZERO, "'مردودات المبيعات'", src, "r.TaxableAmount <> 0"),
        jline(*k, 2, 2200, "r.Tax", ZERO, "'ضريبة المخرجات'", src, "r.Tax <> 0"),
        jline(*k, 3, cash_account("r"), ZERO, "r.RefundedAmount", "c.CustomerName", src, "r.RefundedAmount <> 0"),
        jline(*k, 4, 1300, ZERO, "r.TotalAmount - r.RefundedAmount", "c.CustomerName", src,
              "r.TotalAmount - r.RefundedAmount <> 0"),
        jline(*k, 5, stock_account("r.WarehouseID"), "k.ReturnCost", ZERO, "'المخزون'", cost, "k.ReturnCost <> 0"),
        jline(*k, 6, 5100, ZERO, "k.ReturnCost", "'تكلفة البضاعة المباعة'", cost, "k.ReturnCost <> 0")]), cc("r"))


def _purchase():
    # an invoice made from a receipt note (docs/61) clears 2150 by the value of the note; only a difference
    # (rounding) is left on the stock account
    src = "PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID"
    noted = f"({src}) LEFT JOIN qryInvoicedNotes AS nv ON h.PurchaseInvoiceID = nv.PurchaseInvoiceID"
    stock_part = f"h.TaxableAmount - {nz('nv.NoteValue')}"
    k = ("'PURCHASE'", "h.PurchaseInvoiceID", "h.InvoiceNumber", "h.InvoiceDate", "s.SupplierName")
    return jquery([
        jline(*k, 1, stock_account("h.WarehouseID"), stock_part, ZERO, "'المخزون'", noted, f"{stock_part} <> 0"),
        jline(*k, 5, 2150, "nv.NoteValue", ZERO, "'بضاعة مستلمة لم تُفوتر'", noted,
              "nv.NoteValue Is Not Null AND nv.NoteValue <> 0"),
        jline(*k, 2, 1500, "h.Tax", ZERO, "'ضريبة المدخلات'", src, "h.Tax <> 0"),
        jline(*k, 3, cash_account("h"), ZERO, "h.PaidAmount", "s.SupplierName", src, "h.PaidAmount <> 0"),
        jline(*k, 4, 2100, ZERO, "h.RemainingAmount", "s.SupplierName", src, "h.RemainingAmount <> 0")])


def _landed_cost():
    """Landed costs (docs/122): the stock of each warehouse takes what its moves added (the remaining pieces at the new average),
    cost of sales takes the rest of the charges (the pieces already sold), input VAT, and the service supplier is credited."""
    src = "LandedCosts AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID"
    stock = f"({src}) INNER JOIN qryLandedCostStock AS k ON h.LandedCostID = k.LandedCostID"
    rest = f"({src}) LEFT JOIN qryLandedCostStockTotal AS t ON h.LandedCostID = t.LandedCostID"
    sold = f"h.ChargesAmount - {nz('t.StockTotal')}"
    posted = "h.Status = 'POSTED'"
    k = ("'LANDED_COST'", "h.LandedCostID", "h.CostNumber", "h.CostDate", "s.SupplierName")
    return jquery([
        jline(*k, 1, stock_account("k.WarehouseID"), "IIf(k.StockValue > 0, k.StockValue, 0)",
              "IIf(k.StockValue < 0, -k.StockValue, 0)", "'المخزون'", stock, f"{posted} AND k.StockValue <> 0"),
        jline(*k, 2, 5100, f"IIf({sold} > 0, {sold}, 0)", f"IIf({sold} < 0, -({sold}), 0)", "'تكلفة البضاعة المباعة'", rest,
              f"{posted} AND {sold} <> 0"),
        jline(*k, 3, 1500, "h.Tax", ZERO, "'ضريبة المدخلات'", src, f"{posted} AND h.Tax <> 0"),
        jline(*k, 4, 2100, ZERO, "h.TotalAmount", "s.SupplierName", src, f"{posted} AND h.TotalAmount <> 0")])


def _purchase_return():
    src = "PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID"
    k = ("'PURCHASE_RETURN'", "r.PurchaseReturnID", "r.ReturnNumber", "r.ReturnDate", "s.SupplierName")
    return jquery([
        jline(*k, 1, cash_account("r"), "r.RefundedAmount", ZERO, "s.SupplierName", src, "r.RefundedAmount <> 0"),
        jline(*k, 2, 2100, "r.TotalAmount - r.RefundedAmount", ZERO, "s.SupplierName", src,
              "r.TotalAmount - r.RefundedAmount <> 0"),
        jline(*k, 3, stock_account("r.WarehouseID"), ZERO, "r.TaxableAmount", "'المخزون'", src, "r.TaxableAmount <> 0"),
        jline(*k, 4, 1500, ZERO, "r.Tax", "'ضريبة المدخلات'", src, "r.Tax <> 0")])


def _payments():
    cs = "CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID"
    ss = "SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID"
    kc = ("'CUSTOMER_PAYMENT'", "p.PaymentID", "p.PaymentNumber", "p.PaymentDate", "c.CustomerName")
    ks = ("'SUPPLIER_PAYMENT'", "p.PaymentID", "p.PaymentNumber", "p.PaymentDate", "s.SupplierName")
    return jquery([
        jline(*kc, 1, cash_account("p"), "p.Amount", ZERO, "c.CustomerName", cs, "p.Amount <> 0"),
        jline(*kc, 2, 1300, ZERO, "p.Amount", "c.CustomerName", cs, "p.Amount <> 0"),
        jline(*ks, 1, 2100, "p.Amount", ZERO, "s.SupplierName", ss, "p.Amount <> 0"),
        jline(*ks, 2, cash_account("p"), ZERO, "p.Amount", "s.SupplierName", ss, "p.Amount <> 0")])


def _expense():
    # an expense recorded by a cash voucher is booked by the voucher's entry
    src = ("(Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID) "
           "LEFT JOIN CashVouchers AS v ON e.ExpenseID = v.ExpenseID")
    k = ("'EXPENSE'", "e.ExpenseID", "e.ExpenseNumber", "e.ExpenseDate", "t.ExpenseTypeName")
    return with_center(jquery([
        jline(*k, 1, "530000 + e.ExpenseTypeID", "e.Amount", ZERO, "t.ExpenseTypeName", src,
              "v.CashVoucherID Is Null AND e.Amount <> 0"),
        jline(*k, 2, 1500, "e.Tax", ZERO, "'ضريبة المدخلات'", src, "v.CashVoucherID Is Null AND e.Tax <> 0"),
        jline(*k, 3, cash_account("e"), ZERO, "e.TotalAmount", "e.Description", src,
              "v.CashVoucherID Is Null AND e.TotalAmount <> 0")]), cc("e"))


def _cash_voucher():
    k = ("'CASH_VOUCHER'", "v.CashVoucherID", "v.VoucherNumber", "v.VoucherDate",
         "IIf(v.PartyName Is Null, v.Description, v.PartyName)")
    r = ("'CASH_RECEIVE'", "v.CashVoucherID", "v.VoucherNumber", "v.ReceivedAt", "v.Description")
    received = "v.VoucherType = 'TRANSFER' AND v.InTransit <> 0 AND v.ReceivedAt Is Not Null"
    out_src = "CashVouchers AS v LEFT JOIN Expenses AS x ON v.ExpenseID = x.ExpenseID"
    out_account = ("IIf(v.Category = 'OWNER', 3100, IIf(v.Category = 'ADVANCE', 1600, IIf(v.Category = 'SHORTAGE', "
                   "5400, IIf(v.Category = 'COMMISSION', 2330, IIf(v.Category = 'EXPENSE' AND x.ExpenseTypeID "
                   "Is Not Null, 530000 + x.ExpenseTypeID, 5900)))))")
    return with_center(jquery([
        jline(*k, 1, "110000 + v.CashBoxID", "v.Amount", ZERO, "v.PartyName", "CashVouchers AS v",
              "v.VoucherType = 'IN'"),
        jline(*k, 2, "IIf(v.Category = 'OWNER', 3100, IIf(v.Category = 'OVERAGE', 4300, IIf(v.Category = 'ADVANCE', "
                     "1600, 4200)))", ZERO, "v.Amount",
              "v.Description", "CashVouchers AS v", "v.VoucherType = 'IN'"),
        # an expense with a tax invoice (its tax added later in the expenses screen): the tax is input VAT
        jline(*k, 1, out_account, f"v.Amount - {nz('x.Tax')}", ZERO, "v.Description", out_src, "v.VoucherType = 'OUT'"),
        jline(*k, 2, "110000 + v.CashBoxID", ZERO, "v.Amount", "v.PartyName", out_src, "v.VoucherType = 'OUT'"),
        jline(*k, 3, 1500, "x.Tax", ZERO, "'ضريبة المدخلات'", out_src, "v.VoucherType = 'OUT' AND x.Tax <> 0"),
        # a transfer to a box that confirms its receipts goes through 1195 (cash in transit) until received
        jline(*k, 1, "IIf(v.InTransit, 1195, 110000 + v.ToCashBoxID)", "v.Amount", ZERO, "v.Description",
              "CashVouchers AS v", "v.VoucherType = 'TRANSFER'"),
        jline(*k, 2, "110000 + v.CashBoxID", ZERO, "v.Amount", "v.Description", "CashVouchers AS v",
              "v.VoucherType = 'TRANSFER'"),
        jline(*r, 1, "110000 + v.ToCashBoxID", "v.Amount", ZERO, "v.Description", "CashVouchers AS v", received),
        jline(*r, 2, 1195, ZERO, "v.Amount", "'نقدية بالطريق'", "CashVouchers AS v", received)]), cc("v"))


def _stock():
    val = "i.Quantity * i.UnitCost"
    km = ("'STOCK_MOVE'", "i.TransactionID", "i.ReferenceNumber", "i.TransactionDate", "p.ProductName")
    kc = ("'STOCK_COUNT'", "k.StockCountID", "k.CountNumber", "k.CountDate", "'تسوية الجرد'")
    moves = "InventoryTransactions AS i INNER JOIN Products AS p ON i.ProductID = p.ProductID"
    manual = "i.ReferenceType = 'MANUAL' AND " + val + " <> 0"
    other = "IIf(i.TransactionTypeID = 8, 3900, 5200)"          # 8 = opening stock
    return jquery([
        jline(*km, 1, stock_account("i.WarehouseID"), f"IIf({val} > 0, {val}, 0)", f"IIf({val} < 0, -{val}, 0)",
              "i.Notes", moves, manual),
        jline(*km, 2, other, f"IIf({val} < 0, -{val}, 0)", f"IIf({val} > 0, {val}, 0)", "i.Notes", moves, manual),
        jline(*kc, 1, stock_account("k.CountWarehouse"), "IIf(k.CountValue > 0, k.CountValue, 0)",
              "IIf(k.CountValue < 0, -k.CountValue, 0)",
              "'المخزون'", "qryStockCountValue AS k", "k.CountValue <> 0"),
        jline(*kc, 2, 5200, "IIf(k.CountValue < 0, -k.CountValue, 0)", "IIf(k.CountValue > 0, k.CountValue, 0)",
              "'فروقات الجرد'", "qryStockCountValue AS k", "k.CountValue <> 0")])


def _stock_transfer():
    """Sent: the receiving warehouse (or 1410, goods in transit) against the sending one; received after a
    transit: the receiving warehouse against 1410, on the day of the receipt (docs/58)."""
    src = "StockTransfers AS t INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID"
    k = ("'STOCK_TRANSFER'", "t.StockTransferID", "t.TransferNumber", "t.TransferDate", "'تحويل بين المخازن'")
    r = ("'STOCK_RECEIVE'", "t.StockTransferID", "t.TransferNumber", "t.ReceivedAt", "'استلام تحويل مخزني'")
    sent = "t.Status <> 'DRAFT' AND v.TransferValue <> 0"
    received = "t.Status = 'RECEIVED' AND t.InTransit <> 0 AND v.TransferValue <> 0"
    return jquery([
        jline(*k, 1, f"IIf(t.InTransit, 1410, {stock_account('t.ToWarehouseID')})", "v.TransferValue", ZERO,
              "t.Notes", src, sent),
        jline(*k, 2, stock_account("t.FromWarehouseID"), ZERO, "v.TransferValue", "t.Notes", src, sent),
        jline(*r, 1, stock_account("t.ToWarehouseID"), "v.TransferValue", ZERO, "t.Notes", src, received),
        jline(*r, 2, 1410, ZERO, "v.TransferValue", "'بضاعة بالطريق'", src, received)])


def _stock_document():
    """Issue: the account of the party against the stock of the warehouse; receipt: the reverse (docs/59).
    Every line on the cost centre of the party."""
    src = ("(StockDocuments AS d INNER JOIN qryStockDocumentValue AS v ON d.StockDocumentID = v.StockDocumentID) "
           "INNER JOIN qryStockPartyAccounts AS p ON d.StockPartyID = p.StockPartyID")
    ki = ("'STOCK_ISSUE'", "d.StockDocumentID", "d.DocNumber", "d.DocDate", "p.PartyName")
    kr = ("'STOCK_RECEIPT'", "d.StockDocumentID", "d.DocNumber", "d.DocDate", "p.PartyName")
    issue = "d.Status = 'POSTED' AND d.DocType = 'ISSUE' AND v.DocValue <> 0"
    receipt = "d.Status = 'POSTED' AND d.DocType = 'RECEIPT' AND v.DocValue <> 0"
    return with_center(jquery([
        jline(*ki, 1, "p.PartyAccount", "v.DocValue", ZERO, "d.Notes", src, issue),
        jline(*ki, 2, stock_account("d.WarehouseID"), ZERO, "v.DocValue", "'المخزون'", src, issue),
        jline(*kr, 1, stock_account("d.WarehouseID"), "v.DocValue", ZERO, "'المخزون'", src, receipt),
        jline(*kr, 2, "p.PartyAccount", ZERO, "v.DocValue", "d.Notes", src, receipt)]), cc("p"))


def _stock_note():
    """Delivery note: 1430 goods delivered not invoiced / the stock of the warehouse; receipt note: the stock /
    2150 goods received not invoiced (docs/61). The invoice made from the note clears 1430 / 2150."""
    base = "StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID"
    ds = f"({base}) INNER JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID"
    rs_ = f"({base}) INNER JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID"
    kd = ("'DELIVERY_NOTE'", "n.StockNoteID", "n.NoteNumber", "n.NoteDate", "c.CustomerName")
    kr = ("'RECEIPT_NOTE'", "n.StockNoteID", "n.NoteNumber", "n.NoteDate", "s.SupplierName")
    delivery = "n.Status <> 'DRAFT' AND n.NoteType = 'DELIVERY' AND v.NoteValue <> 0"
    receipt = "n.Status <> 'DRAFT' AND n.NoteType = 'RECEIPT' AND v.NoteValue <> 0"
    return jquery([
        jline(*kd, 1, 1430, "v.NoteValue", ZERO, "c.CustomerName", ds, delivery),
        jline(*kd, 2, stock_account("n.WarehouseID"), ZERO, "v.NoteValue", "'المخزون'", ds, delivery),
        jline(*kr, 1, stock_account("n.WarehouseID"), "v.NoteValue", ZERO, "'المخزون'", rs_, receipt),
        jline(*kr, 2, 2150, ZERO, "v.NoteValue", "s.SupplierName", rs_, receipt)])


def _manual():
    k = ("'MANUAL'", "m.ManualEntryID", "m.EntryNumber", "m.EntryDate", "m.Description")
    return jline(*k, "m.LineNo", "m.LineAccount", "m.LineDebit", "m.LineCredit", "m.LineNote",
                 "qryManualEntryLines AS m", "m.LineDebit + m.LineCredit <> 0", center="m.LineCenter")


def _bank_tx():
    # BANK = the account of the bank of the transaction; 1200 holds Mada / wallet collections until settled
    src, bank = "BankTransactions AS t", "120000 + t.BankID"
    k = ("'BANK_TX'", "t.BankTxID", "t.TxNumber", "t.TxDate", "t.Description")
    net = "t.Amount - t.FeeAmount - t.FeeVAT"

    def kind(*types):
        return " OR ".join(f"t.TxType = '{x}'" for x in types)
    return jquery([
        # deposit: cash box -> bank; withdraw: bank -> cash box
        jline(*k, 1, bank, "t.Amount", ZERO, "'إيداع نقدية'", src, kind("DEPOSIT")),
        jline(*k, 2, "110000 + t.CashBoxID", ZERO, "t.Amount", "'إيداع في البنك'", src, kind("DEPOSIT")),
        jline(*k, 1, "110000 + t.CashBoxID", "t.Amount", ZERO, "'سحب من البنك'", src, kind("WITHDRAW")),
        jline(*k, 2, bank, ZERO, "t.Amount", "'سحب نقدية'", src, kind("WITHDRAW")),
        # Mada settlement: the collections leave 1200, the net reaches the bank, the fee is an expense
        jline(*k, 1, bank, net, ZERO, "'صافي تسوية مدى'", src, f"t.TxType = 'SETTLEMENT' AND {net} <> 0"),
        jline(*k, 2, 5610, "t.FeeAmount", ZERO, "'عمولة مدى'", src, "t.TxType = 'SETTLEMENT' AND t.FeeAmount <> 0"),
        jline(*k, 3, 1500, "t.FeeVAT", ZERO, "'ضريبة العمولة'", src, "t.FeeVAT <> 0 AND (" + kind("SETTLEMENT", "OTHER_OUT") + ")"),
        jline(*k, 4, 1200, ZERO, "t.Amount", "'تحصيلات مدى'", src, kind("SETTLEMENT")),
        # between two banks
        jline(*k, 1, "120000 + t.ToBankID", "t.Amount", ZERO, "'تحويل وارد'", src, kind("TRANSFER")),
        jline(*k, 2, bank, ZERO, "t.Amount", "'تحويل صادر'", src, kind("TRANSFER")),
        # other: the account chosen (interest, loans, owner...; bank charges with their VAT)
        jline(*k, 1, bank, "t.Amount", ZERO, "t.Reference", src, kind("OTHER_IN")),
        jline(*k, 2, "t.CounterAccount", ZERO, "t.Amount", "t.Description", src, kind("OTHER_IN")),
        jline(*k, 1, "t.CounterAccount", "t.Amount - t.FeeVAT", ZERO, "t.Description", src, kind("OTHER_OUT")),
        jline(*k, 2, bank, ZERO, "t.Amount", "t.Reference", src, kind("OTHER_OUT"))])


def _cheque():
    # received: 1250 until the bank collects it; issued: 2110 until the bank pays it. A bounced cheque goes
    # back to the customer / supplier. CHEQUE = the receipt / issue, CHEQUE_STATUS = the collection / bounce.
    src = "Cheques AS q"
    k = ("'CHEQUE'", "q.ChequeID", "q.ChequeRef", "q.IssueDate", "q.ChequeNo")
    ks = ("'CHEQUE_STATUS'", "q.ChequeID", "q.ChequeRef", "q.StatusDate", "q.ChequeNo")
    bank = "120000 + q.BankID"
    return jquery([
        jline(*k, 1, 1250, "q.Amount", ZERO, "'شيك وارد تحت التحصيل'", src, "q.Direction = 'IN'"),
        jline(*k, 2, 1300, ZERO, "q.Amount", "q.ChequeNo", src, "q.Direction = 'IN'"),
        jline(*k, 1, 2100, "q.Amount", ZERO, "q.ChequeNo", src, "q.Direction = 'OUT'"),
        jline(*k, 2, 2110, ZERO, "q.Amount", "'شيك صادر'", src, "q.Direction = 'OUT'"),
        jline(*ks, 1, bank, "q.Amount", ZERO, "'تحصيل شيك'", src, "q.Direction = 'IN' AND q.Status = 'COLLECTED'"),
        jline(*ks, 2, 1250, ZERO, "q.Amount", "q.ChequeNo", src, "q.Direction = 'IN' AND q.Status = 'COLLECTED'"),
        jline(*ks, 1, 1300, "q.Amount", ZERO, "'شيك مرتد'", src, "q.Direction = 'IN' AND q.Status = 'BOUNCED'"),
        jline(*ks, 2, 1250, ZERO, "q.Amount", "q.ChequeNo", src, "q.Direction = 'IN' AND q.Status = 'BOUNCED'"),
        jline(*ks, 1, 2110, "q.Amount", ZERO, "q.ChequeNo", src, "q.Direction = 'OUT' AND q.Status = 'COLLECTED'"),
        jline(*ks, 2, bank, ZERO, "q.Amount", "'صرف شيك'", src, "q.Direction = 'OUT' AND q.Status = 'COLLECTED'"),
        jline(*ks, 1, 2110, "q.Amount", ZERO, "q.ChequeNo", src, "q.Direction = 'OUT' AND q.Status = 'BOUNCED'"),
        jline(*ks, 2, 2100, ZERO, "q.Amount", "'شيك مرتد'", src, "q.Direction = 'OUT' AND q.Status = 'BOUNCED'")])


def _asset():
    # buying: the asset account (and the input VAT) against the bank, a cash box, another account, or for an
    # asset owned before the program, the opening balances (3900) with its depreciation until then (1790);
    # on the cost centre the asset had when bought (the "from" of its first transfer, docs/65).
    # selling / scrapping: the accumulated depreciation and the price (with its output VAT, 2200) against the
    # value (cost + revaluations); gain 4500, loss 5650; the revaluation surplus left goes to retained earnings
    src = "FixedAssets AS a LEFT JOIN qryAssetFirstCenter AS pc ON a.AssetID = pc.AssetID"
    dsrc = "FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID"
    k = ("'ASSET'", "a.AssetID", "a.AssetCode", "a.PurchaseDate", "a.AssetName")
    kd = ("'ASSET_DISPOSAL'", "a.AssetID", "a.AssetCode", "a.DisposalDate", "a.AssetName")
    credit = ("IIf(a.SourceType = 'BANK', 120000 + a.BankID, IIf(a.SourceType = 'CASHBOX', 110000 + a.CashBoxID, "
              "IIf(a.SourceType = 'ACCOUNT', a.CounterAccount, 3900)))")
    paid = "IIf(a.SourceType = 'OPENING', a.Cost - a.OpeningAccumDep, a.Cost + a.InputVAT)"
    value = f"(a.Cost + {nz('rv.SumReval')})"
    surplus = nz("rv.SumSurplus")
    gain = f"(a.DisposalProceeds + a.DisposalAccumDep - {value})"
    disposed = "a.Status = 'DISPOSED'"
    bought = with_center(jquery([
        jline(*k, 1, "a.AssetAccount", "a.Cost", ZERO, "a.AssetName", src, "a.Cost <> 0"),
        jline(*k, 2, 1500, "a.InputVAT", ZERO, "'ضريبة المدخلات'", src, "a.InputVAT <> 0 AND a.SourceType <> 'OPENING'"),
        jline(*k, 3, credit, ZERO, paid, "a.Notes", src, f"{paid} <> 0"),
        jline(*k, 4, 1790, ZERO, "a.OpeningAccumDep", "'إهلاك سابق'", src,
              "a.SourceType = 'OPENING' AND a.OpeningAccumDep <> 0")]),
        f"IIf(pc.AssetID Is Null, {cc('a')}, {cc('pc', 'FromCenterID')})")
    sold = with_center(jquery([
        jline(*kd, 1, 1790, "a.DisposalAccumDep", ZERO, "'مجمع إهلاك الأصل'", dsrc, f"{disposed} AND a.DisposalAccumDep <> 0"),
        jline(*kd, 2, "IIf(a.DisposalTo = 'BANK', 120000 + a.DisposalBankID, 110000 + a.DisposalCashBoxID)",
              "a.DisposalProceeds + a.DisposalVAT", ZERO, "'ثمن بيع الأصل'", dsrc, f"{disposed} AND a.DisposalProceeds <> 0"),
        jline(*kd, 3, "a.AssetAccount", ZERO, value, "a.AssetName", dsrc, disposed),
        jline(*kd, 4, 4500, ZERO, gain, "'ربح بيع الأصل'", dsrc, f"{disposed} AND {gain} > 0"),
        jline(*kd, 5, 5650, f"-{gain}", ZERO, "'خسارة بيع / استبعاد الأصل'", dsrc, f"{disposed} AND {gain} < 0"),
        jline(*kd, 6, 2200, ZERO, "a.DisposalVAT", "'ضريبة المخرجات على بيع الأصل'", dsrc,
              f"{disposed} AND a.DisposalVAT <> 0"),
        jline(*kd, 7, 3500, surplus, ZERO, "'فائض إعادة تقييم الأصل المستبعد'", dsrc, f"{disposed} AND {surplus} > 0"),
        jline(*kd, 8, 3300, ZERO, surplus, "'فائض إعادة تقييم الأصل المستبعد'", dsrc, f"{disposed} AND {surplus} > 0")]),
        cc("a"))
    return bought + "\nUNION ALL\n" + sold


def _asset_reval():
    # the difference to the asset account; the surplus part to 3500, the loss part to 5660 (docs/65)
    src = "AssetRevaluations AS r INNER JOIN FixedAssets AS a ON r.AssetID = a.AssetID"
    k = ("'ASSET_REVAL'", "r.RevaluationID", "r.RevalNumber", "r.RevalDate", "a.AssetName")
    return with_center(jquery([
        jline(*k, 1, "a.AssetAccount", *_signed("r.ValueChange"), "a.AssetName", src, "r.ValueChange <> 0"),
        jline(*k, 2, 3500, *reversed(_signed("r.SurplusPart")), "'فائض إعادة تقييم الأصول'", src, "r.SurplusPart <> 0"),
        jline(*k, 3, 5660, *_signed("r.LossPart"), "'انخفاض قيمة أصل ثابت'", src, "r.LossPart <> 0")]),
        "IIf(r.RevalCenter Is Null, 0, r.RevalCenter)")


def _rep_shortage():
    # the goods shortage of a rep day charged to the rep (docs/66): an employee advance instead of a stock loss
    src = "RepDays AS d INNER JOIN [@SalesReps] AS r ON d.SalesRepID = r.SalesRepID"
    k = ("'REP_SHORTAGE'", "d.RepDayID", "d.DayNumber", "d.SettledAt", "r.RepName")
    where = "d.Status = 'SETTLED' AND d.GoodsShortage <> 0 AND d.AdvanceEmployeeID Is Not Null"
    return jquery([
        jline(*k, 1, 1600, "d.GoodsShortage", ZERO, "'عجز بضاعة السيارة سلفة على المندوب'", src, where),
        jline(*k, 2, 5200, ZERO, "d.GoodsShortage", "'عجز بضاعة السيارة سلفة على المندوب'", src, where)])


def _asset_transfer():
    # the value and the accumulated depreciation leave the old cost centre for the new one (docs/65)
    src = "AssetTransfers AS t INNER JOIN FixedAssets AS a ON t.AssetID = a.AssetID"
    k = ("'ASSET_TRANSFER'", "t.TransferID", "t.TransferNumber", "t.TransferDate", "a.AssetName")
    to_, from_ = cc("t", "ToCenterID"), cc("t", "FromCenterID")
    return jquery([
        jline(*k, 1, "a.AssetAccount", "t.AssetValue", ZERO, "a.AssetName", src, "t.AssetValue <> 0", center=to_),
        jline(*k, 2, "a.AssetAccount", ZERO, "t.AssetValue", "a.AssetName", src, "t.AssetValue <> 0", center=from_),
        jline(*k, 3, 1790, "t.AccumDep", ZERO, "'مجمع إهلاك الأصل'", src, "t.AccumDep <> 0", center=from_),
        jline(*k, 4, 1790, ZERO, "t.AccumDep", "'مجمع إهلاك الأصل'", src, "t.AccumDep <> 0", center=to_)])


def _depreciation():
    k = ("'DEPRECIATION'", "d.RunID", "d.RunNumber", "d.RunMonth", "'الإهلاك الشهري'")
    src = "qryDepreciationLines AS d"
    return jquery([
        jline(*k, "2 * d.LineNo - 1", 5600, "d.Amount", ZERO, "d.AssetName", src, "d.Amount <> 0", center="d.LineCenter"),
        jline(*k, "2 * d.LineNo", 1790, ZERO, "d.Amount", "d.AssetName", src, "d.Amount <> 0", center="d.LineCenter")])


def _payroll():
    # the posted payroll on the last day of its month: salaries 5500 (basic + housing - absence), allowances 5510,
    # the employer's GOSI 5520 against GOSI payable 2320 (both shares), the advances deducted 1600, the
    # penalties 4200, the net salaries payable 2310 and the Egyptian salary tax payable 2340 (docs/117); the payment: 2310 against the bank or a cash box
    src = "PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID"
    k = ("'PAYROLL'", "r.PayrollRunID", "r.RunNumber", "r.PayMonth", "'مسير الرواتب'")
    kp = ("'PAYROLL_PAYMENT'", "r.PayrollRunID", "r.RunNumber", "r.PaidDate", "'صرف الرواتب'")
    posted = "r.Status = 'POSTED'"
    lines = [(1, 5500, "t.SumSalaries", True, "'الرواتب'"), (2, 5510, "t.SumAllowances", True, "'البدلات والإضافي'"),
             (3, 5520, "t.SumGosiER", True, "'التأمينات - حصة المنشأة'"),
             (4, 2320, "t.SumGosi", False, "'التأمينات المستحقة'"), (5, 1600, "t.SumAdvance", False, "'خصم السلف'"),
             (6, 4200, "t.SumOtherDed", False, "'جزاءات وخصومات'"), (7, 2310, "t.SumNet", False, "'صافي الرواتب'"),
             (8, 2340, "t.SumTax", False, "'ضريبة كسب العمل'")]
    # a group of lines for each cost centre of the employees (line order: centre x 10 + line)
    out = [jline(*k, f"{n} + 10 * t.CenterKey", acc, amount if debit else ZERO, ZERO if debit else amount, text, src,
                 f"{posted} AND {amount} <> 0", center="t.CenterKey") for n, acc, amount, debit, text in lines]
    paid_from = "IIf(r.PaidFrom = 'BANK', 120000 + r.BankID, 110000 + r.CashBoxID)"
    out += [jline(*kp, 1, 2310, "r.PaidAmount", ZERO, "'صافي الرواتب'", "PayrollRuns AS r",
                  f"{posted} AND r.PaidAmount <> 0"),
            jline(*kp, 2, paid_from, ZERO, "r.PaidAmount", "'صرف الرواتب'", "PayrollRuns AS r",
                  f"{posted} AND r.PaidAmount <> 0")]
    return jquery(out)


def _commission():
    # the posted commissions of a month on its last day: the commissions expense 5530 (on the cost centre
    # of each sales rep) against the commissions payable 2330; paid by a cash voucher (category COMMISSION)
    src = "CommissionRuns AS r INNER JOIN qryCommissionCenterTotals AS t ON r.CommissionRunID = t.CommissionRunID"
    k = ("'COMMISSION'", "r.CommissionRunID", "r.RunNumber", "r.RunMonth", "'عمولات المندوبين'")
    posted = "r.Status = 'POSTED' AND t.SumCommission <> 0"
    return jquery([
        jline(*k, "1 + 10 * t.CenterKey", 5530, "t.SumCommission", ZERO, "'عمولات المندوبين'", src, posted,
              center="t.CenterKey"),
        jline(*k, "2 + 10 * t.CenterKey", 2330, ZERO, "t.SumCommission", "'عمولات مستحقة'", src, posted,
              center="t.CenterKey")])


def _year_close():
    k = ("'YEAR_CLOSE'", "y.YearClosingID", "y.ClosingNumber", "y.ClosingDate", "y.Notes")
    return jline(*k, "y.LineNo", "y.LineAccount", "y.LineDebit", "y.LineCredit", "y.LineNote",
                 "qryYearCloseLines AS y", "y.LineDebit + y.LineCredit <> 0")


def _signed(x):
    """(debit, credit) of a signed amount: positive on the debit side, negative on the credit side."""
    return f"IIf({x} > 0, {x}, 0)", f"IIf({x} < 0, -{x}, 0)"


def _vat_return():
    # the filed return: output VAT (2200) and input VAT (1500) of the period closed into the VAT
    # settlement account 2250, with the corrections of earlier periods; the credit carried from
    # the return before is already a debit balance of 2250. The payment: 2250 to the bank.
    src, filed = "VatReturns AS v", "v.Status = 'FILED'"
    k = ("'VAT_RETURN'", "v.VatReturnID", "v.ReturnNumber", "v.FiledDate", "v.ReturnNumber")
    kp = ("'VAT_PAYMENT'", "v.VatReturnID", "v.ReturnNumber", "v.PaidDate", "v.ReturnNumber")
    net = "(v.SalesStdVAT - v.PurchStdVAT + v.Corrections)"
    return jquery([
        jline(*k, 1, 2200, *_signed("v.SalesStdVAT"), "'ضريبة المخرجات للفترة'", src,
              f"{filed} AND v.SalesStdVAT <> 0"),
        jline(*k, 2, 1500, *reversed(_signed("v.PurchStdVAT")), "'ضريبة المدخلات للفترة'", src,
              f"{filed} AND v.PurchStdVAT <> 0"),
        jline(*k, 3, 2200, *_signed("v.Corrections"), "'تصحيحات من الفترات السابقة'", src,
              f"{filed} AND v.Corrections <> 0"),
        jline(*k, 4, 2250, *reversed(_signed(net)), "'صافي ضريبة الفترة'", src, f"{filed} AND {net} <> 0"),
        jline(*kp, 1, 2250, "v.PaidAmount", ZERO, "'سداد ضريبة القيمة المضافة'", src,
              f"{filed} AND v.PaidAmount <> 0"),
        jline(*kp, 2, "v.PaidAccount", ZERO, "v.PaidAmount", "v.FilingRef", src, f"{filed} AND v.PaidAmount <> 0")])


# The boxes of the VAT return form: (box, caption, amount, adjustment, VAT, kind)
# L = a line, T = a total, N = the net figures. Each box is one of the figures below (its key);
# "0" = a box the shop does not record (it stays zero, the user adds it through the corrections).
_SALES = "v.SalesStdAmount + v.SalesZeroAmount + v.SalesExemptAmount"
_SALES_ADJ = "v.SalesStdAdjust + v.SalesZeroAdjust + v.SalesExemptAdjust"
VAT_FIGURES = {
    "SS": ("v.SalesStdAmount", "v.SalesStdAdjust", "v.SalesStdVAT", "L"),
    "SZ": ("v.SalesZeroAmount", "v.SalesZeroAdjust", ZERO, "L"),
    "SE": ("v.SalesExemptAmount", "v.SalesExemptAdjust", ZERO, "L"),
    "ST": (_SALES, _SALES_ADJ, "v.SalesStdVAT", "T"),
    "PS": ("v.PurchStdAmount", "v.PurchStdAdjust", "v.PurchStdVAT", "L"),
    "PZ": ("v.PurchZeroAmount", "v.PurchZeroAdjust", ZERO, "L"),
    "PT": ("v.PurchStdAmount + v.PurchZeroAmount", "v.PurchStdAdjust + v.PurchZeroAdjust", "v.PurchStdVAT", "T"),
    "0": (ZERO, ZERO, ZERO, "L"),
    "DUE": ("Null", "Null", "v.SalesStdVAT - v.PurchStdVAT", "N"),
    "COR": ("Null", "Null", "v.Corrections", "N"),
    "CAR": ("Null", "Null", "v.CarriedCredit", "N"),
    "NET": ("Null", "Null", "v.NetDue", "N"),
}
# Saudi Arabia: the 16 boxes of the return of the Zakat, Tax and Customs Authority
VAT_LAYOUT_SA = [
    ("SS", "المبيعات الخاضعة للنسبة الأساسية (15%)"),
    ("0", "المبيعات للمواطنين (الخدمات الصحية الخاصة والتعليم الأهلي والمسكن الأول)"),
    ("SZ", "المبيعات المحلية الخاضعة للنسبة الصفرية"),
    ("0", "الصادرات"),
    ("SE", "المبيعات المعفاة"),
    ("ST", "إجمالي المبيعات"),
    ("PS", "المشتريات الخاضعة للنسبة الأساسية (مع المصروفات بفاتورة ضريبية)"),
    ("0", "الاستيرادات الخاضعة للنسبة الأساسية والمدفوعة ضريبتها في الجمارك"),
    ("0", "الاستيرادات الخاضعة للضريبة بآلية الاحتساب العكسي"),
    ("PZ", "المشتريات الخاضعة للنسبة الصفرية"),
    ("0", "المشتريات المعفاة"),
    ("PT", "إجمالي المشتريات"),
    ("DUE", "إجمالي ضريبة القيمة المضافة المستحقة عن الفترة الحالية"),
    ("COR", "تصحيحات من الفترات السابقة"),
    ("CAR", "ضريبة القيمة المضافة المرحَّلة من الفترات السابقة (رصيد دائن)"),
    ("NET", "صافي الضريبة المستحقة (سالب = مستردة)"),
]
# Egypt: the monthly return of the Egyptian Tax Authority (form 10), in the order of its parts
# (sales, purchases, the tax); a zero-rated sale is an export, a purchase without VAT is exempt
VAT_LAYOUT_EG = [
    ("SS", "المبيعات المحلية الخاضعة للضريبة بالسعر العام"),
    ("0", "مبيعات سلع وخدمات الجدول"),
    ("SZ", "الصادرات (بسعر صفر)"),
    ("SE", "المبيعات المعفاة"),
    ("ST", "إجمالي المبيعات"),
    ("PS", "المشتريات المحلية الخاضعة للضريبة بالسعر العام (مع المصروفات بفاتورة ضريبية)"),
    ("0", "الواردات من السلع (المسددة ضريبتها في الجمارك)"),
    ("0", "الخدمات المستوردة من الخارج"),
    ("PZ", "المشتريات المعفاة وغير الخاضعة"),
    ("PT", "إجمالي المشتريات"),
    ("DUE", "ضريبة المبيعات ناقص الضريبة القابلة للخصم عن الشهر"),
    ("COR", "تسويات وتصحيحات من الفترات السابقة"),
    ("CAR", "الرصيد الدائن المرحَّل من الشهر السابق"),
    ("NET", "صافي الضريبة المستحقة (سالب = رصيد دائن يُرحَّل للشهر التالي)"),
]


def vat_boxes(layout):
    return [(i, caption) + VAT_FIGURES[key] for i, (key, caption) in enumerate(layout, 1)]


VAT_BOXES = vat_boxes(VAT_LAYOUT_SA)
VAT_BOXES_EG = vat_boxes(VAT_LAYOUT_EG)


def _vat_boxes(boxes=None):
    head = ("v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, "
            "v.PaidDate, v.PaidAmount")
    rows = []
    for box, caption, amount, adjust, vat, kind in boxes or VAT_BOXES:
        if box == 1:
            rows.append(f"SELECT {box} AS BoxNo, '{caption}' AS BoxText, {amount} AS Amount, {adjust} AS Adjust, "
                        f"{vat} AS VAT, '{kind}' AS RowKind, {head}\nFROM qryVatReturnHead AS v")
        else:
            rows.append(f"SELECT {box}, '{caption}', {amount}, {adjust}, {vat}, '{kind}', {head}\n"
                        f"FROM qryVatReturnHead AS v")
    return "\nUNION ALL\n".join(rows)


def _vat_lines():
    sale = ("SalesInvoices AS h INNER JOIN SalesInvoiceDetails AS d ON h.SalesInvoiceID = d.SalesInvoiceID")
    sret = ("SalesReturns AS r INNER JOIN SalesReturnDetails AS d ON r.SalesReturnID = d.SalesReturnID")
    buy = ("PurchaseInvoices AS h INNER JOIN PurchaseInvoiceDetails AS d ON h.PurchaseInvoiceID = d.PurchaseInvoiceID")
    pret = ("PurchaseReturns AS r INNER JOIN PurchaseReturnDetails AS d ON r.PurchaseReturnID = d.PurchaseReturnID")
    cat = "IIf(d.VATRate > 0, 'S', 'Z')"
    return f"""SELECT 'S' AS Side, d.VATCategory AS Category, h.InvoiceDate AS DocDate, d.NetAmount AS Amount,
       {ZERO} AS Adjust, d.Tax AS VAT
FROM {sale}
UNION ALL
SELECT 'S', d.VATCategory, r.ReturnDate, {ZERO}, -d.NetAmount, -d.Tax
FROM {sret}
UNION ALL
SELECT 'P', {cat}, h.InvoiceDate, d.NetAmount, {ZERO}, d.Tax
FROM {buy}
UNION ALL
SELECT 'P', {cat}, r.ReturnDate, {ZERO}, -d.NetAmount, -d.Tax
FROM {pret}
UNION ALL
SELECT 'P', 'S', e.ExpenseDate, e.Amount, {ZERO}, e.Tax
FROM Expenses AS e
WHERE e.Tax <> 0
UNION ALL
SELECT 'P', 'S', a.PurchaseDate, a.Cost, {ZERO}, a.InputVAT
FROM FixedAssets AS a
WHERE a.InputVAT <> 0 AND a.SourceType <> 'OPENING'
UNION ALL
SELECT 'S', 'S', a.DisposalDate, a.DisposalProceeds, {ZERO}, a.DisposalVAT
FROM FixedAssets AS a
WHERE a.Status = 'DISPOSED' AND a.DisposalVAT <> 0
UNION ALL
SELECT 'P', 'S', l.CostDate, l.ChargesAmount, {ZERO}, l.Tax
FROM LandedCosts AS l
WHERE l.Status = 'POSTED' AND l.Tax <> 0"""


def _vat_totals():
    cols = []
    for name, side, cat, col in [
            ("SalesStdAmount", "S", "S", "Amount"), ("SalesStdAdjust", "S", "S", "Adjust"), ("SalesStdVAT", "S", "S", "VAT"),
            ("SalesZeroAmount", "S", "Z", "Amount"), ("SalesZeroAdjust", "S", "Z", "Adjust"),
            ("SalesExemptAmount", "S", "E", "Amount"), ("SalesExemptAdjust", "S", "E", "Adjust"),
            ("PurchStdAmount", "P", "S", "Amount"), ("PurchStdAdjust", "P", "S", "Adjust"), ("PurchStdVAT", "P", "S", "VAT"),
            ("PurchZeroAmount", "P", "Z", "Amount"), ("PurchZeroAdjust", "P", "Z", "Adjust")]:
        expr = f"Sum(IIf(Side = '{side}' AND Category = '{cat}', {col}, 0))"
        cols.append(f"{nz(expr)} AS {name}")
    return "SELECT " + ",\n       ".join(cols) + f"\nFROM qryVatReturnLines\nWHERE {period('DocDate')}"


def _tree_rollup():
    # each account appears once, in the LevelNCode of its own level; the lines of its
    # sub-accounts carry the same code in that column - so every level is summed once
    parts = []
    for n in range(1, 6):
        parts.append(f"""SELECT d.Level{n}Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit,
       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing
FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode
WHERE d.Level{n}Code Is Not Null
GROUP BY d.Level{n}Code""")
    return "\nUNION ALL\n".join(parts)


def IN_TREE(alias):
    """The account of the line is the chosen account or one of its sub-accounts."""
    return "(" + " OR ".join(f"{alias}.Level{n}Code = QLong('AccountCode')" for n in range(1, 6)) + ")"


ONE_ROW = "Settings AS z WHERE z.SettingID = 1"        # a FROM for the fixed rows (Access needs one)
INCOME_SECTIONS = [(1, "إيرادات النشاط", "صافي إيرادات النشاط"), (2, "تكلفة المبيعات", "إجمالي تكلفة المبيعات"),
                   (3, "المصروفات التشغيلية والإدارية", "إجمالي المصروفات التشغيلية والإدارية"),
                   (4, "إيرادات أخرى", "إجمالي الإيرادات الأخرى"), (5, "مصروفات أخرى", "إجمالي المصروفات الأخرى")]
# results after a section: (block, caption, sign of each section)
INCOME_RESULTS = [(25, "مجمل الربح", {1: 1, 2: -1}), (35, "الربح التشغيلي", {1: 1, 2: -1, 3: -1}),
                  (60, "صافي الربح (الخسارة)", {1: 1, 2: -1, 3: -1, 4: 1, 5: -1})]


def _income_statement():
    def amount(col, signs):
        terms = " + ".join(f"IIf(q.SectionNo = {n}, {sign} * q.{col}, 0)" for n, sign in signs.items())
        return nz(f"Sum({terms})")
    parts = ["""SELECT q.SectionNo * 10 + 1 AS Block, q.TreeKey AS AccountKey, 'A' AS RowKind, q.AccountName AS Caption,
       q.AccountCode AS LineAccount, q.CurrentAmount AS CurrentValue, q.PriorAmount AS PriorValue
FROM qryIncomeAccounts AS q"""]
    for n, title, total in INCOME_SECTIONS:
        parts.append(f"SELECT {n * 10}, '', 'H', '{title}', Null, Null, Null\nFROM {ONE_ROW}")
        parts.append(f"SELECT {n * 10 + 2}, '', 'T', '{total}', Null, {amount('CurrentAmount', {n: 1})}, "
                     f"{amount('PriorAmount', {n: 1})}\nFROM qryIncomeAccounts AS q")
    for block, title, signs in INCOME_RESULTS:
        parts.append(f"SELECT {block}, '', 'R', '{title}', Null, {amount('CurrentAmount', signs)}, "
                     f"{amount('PriorAmount', signs)}\nFROM qryIncomeAccounts AS q")
    return "\nUNION ALL\n".join(parts) + "\nORDER BY Block, AccountKey"


CLASS_TOTALS = "IIf(i.ClassNo = 1, 'إجمالي الأصول', IIf(i.ClassNo = 2, 'إجمالي الخصوم', 'إجمالي حقوق الملكية'))"


def _balance_sheet():
    return f"""SELECT q.Level1Code AS ClassNo, g.TreeKey AS GroupKey, 1 AS Pos, q.TreeKey AS AccountKey, 'A' AS RowKind,
       q.AccountName AS Caption, q.AccountCode AS LineAccount, q.CurrentAmount AS CurrentValue,
       q.PriorAmount AS PriorValue
FROM qryBalanceAccounts AS q INNER JOIN [@Accounts] AS g ON q.Level2Code = g.AccountCode
UNION ALL
SELECT 3, g.TreeKey, 1, 'Z', 'A', 'صافي ربح (خسارة) الفترات غير المقفلة', Null, -x.NetProfitSum, -y.NetCompareSum
FROM [@Accounts] AS g, qryProfitAt AS x, qryProfitCompare AS y
WHERE g.AccountCode = 32
UNION ALL
SELECT c.AccountCode, '', 0, '', 'C', c.AccountName, Null, Null, Null
FROM [@Accounts] AS c
WHERE c.AccountCode IN (1, 2, 3)
UNION ALL
SELECT g.Level1Code, g.TreeKey, 0, '', 'G', g.AccountName, Null, Null, Null
FROM [@Accounts] AS g
WHERE g.AccountCode IN (SELECT GroupCode FROM qryBalanceItems)
UNION ALL
SELECT g.Level1Code, g.TreeKey, 2, '', 'S', g.AccountName, Null, Sum(i.CurrentValue), Sum(i.PriorValue)
FROM [@Accounts] AS g INNER JOIN qryBalanceItems AS i ON g.AccountCode = i.GroupCode
GROUP BY g.Level1Code, g.TreeKey, g.AccountName
UNION ALL
SELECT i.ClassNo, '~', 9, '', 'T', {CLASS_TOTALS}, Null, Sum(i.CurrentValue), Sum(i.PriorValue)
FROM qryBalanceItems AS i
GROUP BY i.ClassNo
UNION ALL
SELECT 4, '', 9, '', 'T', 'إجمالي الخصوم وحقوق الملكية', Null, {nz("Sum(i.CurrentValue)")}, {nz("Sum(i.PriorValue)")}
FROM qryBalanceItems AS i
WHERE i.ClassNo IN (2, 3)
ORDER BY ClassNo, GroupKey, Pos, AccountKey"""


ACCOUNT_TYPE_NAME = ("IIf(a.AccountType = 'ASSET', 'أصول', IIf(a.AccountType = 'LIABILITY', 'خصوم', "
                     "IIf(a.AccountType = 'EQUITY', 'حقوق ملكية', IIf(a.AccountType = 'REVENUE', 'إيرادات', "
                     "'مصروفات'))))")


def _opening():
    kb = ("'BOX_OPENING'", "b.CashBoxID", "b.BoxName", "b.OpeningDate", "b.BoxName")
    kc = ("'CUSTOMER_OPENING'", "c.CustomerID", "c.CustomerName", "c.OpeningOn", "c.CustomerName")
    ks = ("'SUPPLIER_OPENING'", "s.SupplierID", "s.SupplierName", "s.OpeningOn", "s.SupplierName")
    ka = ("'ACCOUNT_OPENING'", "o.OpeningLineID", "o.AccountName", "o.OpeningOn", "o.AccountName")
    acc = ("qryOpeningAccountLines AS o", "o.LineDebit + o.LineCredit <> 0")
    kk = ("'BANK_OPENING'", "k.BankID", "k.BankName", "k.OpeningDate", "k.BankName")
    pos, neg = "IIf({0}.OpeningBalance > 0, {0}.OpeningBalance, 0)", "IIf({0}.OpeningBalance < 0, -{0}.OpeningBalance, 0)"
    return jquery([
        jline(*kb, 1, "110000 + b.CashBoxID", "b.OpeningBalance", ZERO, "b.BoxName", "[@CashBoxes] AS b",
              "b.OpeningBalance <> 0"),
        jline(*kb, 2, 3900, ZERO, "b.OpeningBalance", "'رصيد افتتاحي'", "[@CashBoxes] AS b", "b.OpeningBalance <> 0"),
        jline(*kc, 1, 1300, pos.format("c"), neg.format("c"), "c.CustomerName", "qryCustomerOpening AS c",
              "c.OpeningBalance <> 0"),
        jline(*kc, 2, 3900, neg.format("c"), pos.format("c"), "'رصيد افتتاحي'", "qryCustomerOpening AS c",
              "c.OpeningBalance <> 0"),
        jline(*ks, 1, 2100, neg.format("s"), pos.format("s"), "s.SupplierName", "qrySupplierOpening AS s",
              "s.OpeningBalance <> 0"),
        jline(*ks, 2, 3900, pos.format("s"), neg.format("s"), "'رصيد افتتاحي'", "qrySupplierOpening AS s",
              "s.OpeningBalance <> 0"),
        jline(*ka, 1, "o.LineAccount", "o.LineDebit", "o.LineCredit", "o.AccountName", *acc),
        jline(*ka, 2, 3900, "o.LineCredit", "o.LineDebit", "'رصيد افتتاحي'", *acc),
        jline(*kk, 1, "120000 + k.BankID", pos.format("k"), neg.format("k"), "k.BankName", "[@Banks] AS k",
              "k.OpeningBalance <> 0"),
        jline(*kk, 2, 3900, neg.format("k"), pos.format("k"), "'رصيد افتتاحي'", "[@Banks] AS k",
              "k.OpeningBalance <> 0")])

def localized_queries() -> List[Query]:
    """The English names of the master data (docs/39-English-Master-Data.md): for each table with an English
    name field, qryLoc<Table> has the same columns as the table, with the English name of each row (else its
    Arabic name) in the name column. An English front-end reads it where the SQL says [@Table] (modLang.LangSql).
    Two steps, so that no alias repeats a field of its own expression (Access: circular reference)."""
    from master_en import ENGLISH_NAMES, EXTRA_NAMES
    from schema import table
    out = []
    for tbl, (en_field, ar_field, _, _) in ENGLISH_NAMES.items():
        names = [f.name for f in table(tbl).fields]
        pairs = {ar_field: (en_field, "LocArabicName")}
        pairs.update({ar: (en, f"LocArabic{ar}") for en, ar, _ in EXTRA_NAMES.get(tbl, [])})
        step1 = ", ".join(f"t.{n} AS {pairs[n][1]}" if n in pairs else f"t.{n}" for n in names)
        step2 = ", ".join(f"Nz({pairs[n][0]}, {pairs[n][1]}) AS {n}" if n in pairs else n for n in names)
        out.append(Query(f"qryLoc{tbl}1", f"{tbl} للواجهة الإنجليزية (خطوة 1)", f"SELECT {step1} FROM {tbl} AS t"))
        out.append(Query(f"qryLoc{tbl}", f"{tbl} بالأسماء الإنجليزية (الواجهة الإنجليزية)",
                         f"SELECT {step2} FROM qryLoc{tbl}1"))
    return out


QUERIES: List[Query] = localized_queries() + [

    # ================================================================ SALES
    Query("qrySalesDocuments", "مستندات البيع: الفواتير (+) والمرتجعات (−) بقيم موقّعة", """
SELECT 'SALE' AS DocType, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.InvoiceDate AS DocDate, h.CustomerID, h.EmployeeID, h.PaymentType,
       h.TaxableAmount AS NetAmount, h.Tax AS VATAmount, h.TotalAmount AS GrossAmount,
       h.PaidAmount AS SettledAmount, h.RemainingAmount AS OnAccount
FROM SalesInvoices AS h
UNION ALL
SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, r.CustomerID, r.EmployeeID,
       r.RefundType, -r.TaxableAmount, -r.Tax, -r.TotalAmount, -r.RefundedAmount,
       -(r.TotalAmount - r.RefundedAmount)
FROM SalesReturns AS r"""),

    Query("qrySalesLineItems", "أسطر البيع والمرتجعات مع التكلفة (أساس تحليل المنتجات والأرباح)", """
SELECT 'SALE' AS DocType, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.InvoiceDate AS DocDate, h.CustomerID, d.ProductID, d.Quantity * d.UnitFactor AS SignedQty,
       d.Quantity * d.UnitFactor AS SoldQty, CCur(0) AS ReturnedQty, d.NetAmount AS LineNet,
       d.Tax AS LineVAT, d.LineTotal AS LineGross, d.Quantity * d.UnitCost AS LineCost
FROM SalesInvoices AS h INNER JOIN SalesInvoiceDetails AS d
     ON h.SalesInvoiceID = d.SalesInvoiceID
UNION ALL
SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, r.CustomerID, d.ProductID,
       -d.Quantity * d.UnitFactor, CCur(0), d.Quantity * d.UnitFactor, -d.NetAmount, -d.Tax, -d.LineTotal,
       IIf(d.ReturnToStock, -d.Quantity * d.UnitCost, 0)
FROM SalesReturns AS r INNER JOIN SalesReturnDetails AS d
     ON r.SalesReturnID = d.SalesReturnID"""),

    Query("qrySalesLinesInPeriod", "أسطر البيع والمرتجعات داخل الفترة", f"""
SELECT * FROM qrySalesLineItems
WHERE {period("DocDate")}""", P),

    Query("DailySalesQuery", "المبيعات اليومية: عدد الفواتير والمرتجعات والصافي والنقدي والآجل", """
SELECT DateValue(DocDate) AS SaleDate,
       Sum(IIf(DocType = 'SALE', 1, 0)) AS InvoiceCount,
       Sum(IIf(DocType = 'RETURN', 1, 0)) AS ReturnCount,
       Sum(IIf(DocType = 'SALE', NetAmount, 0)) AS SalesExVAT,
       -Sum(IIf(DocType = 'RETURN', NetAmount, 0)) AS ReturnsExVAT,
       Sum(NetAmount) AS NetSalesExVAT, Sum(VATAmount) AS NetVAT,
       Sum(GrossAmount) AS NetSalesTotal,
       Sum(IIf(DocType = 'SALE' AND PaymentType = 'CASH', GrossAmount, 0)) AS CashSales,
       Sum(IIf(DocType = 'SALE' AND PaymentType = 'CREDIT', GrossAmount, 0)) AS CreditSales,
       Sum(SettledAmount) AS CollectedAmount
FROM qrySalesDocuments
GROUP BY DateValue(DocDate)
ORDER BY DateValue(DocDate) DESC"""),

    Query("qrySalesMonthlyDocs", "تجميع شهري لمستندات البيع", """
SELECT Year(DocDate) AS SalesYear, Month(DocDate) AS SalesMonth,
       Sum(IIf(DocType = 'SALE', 1, 0)) AS InvoiceCount,
       Sum(IIf(DocType = 'RETURN', 1, 0)) AS ReturnCount,
       Sum(NetAmount) AS NetSalesExVAT, Sum(VATAmount) AS NetVAT,
       Sum(GrossAmount) AS NetSalesTotal
FROM qrySalesDocuments
GROUP BY Year(DocDate), Month(DocDate)"""),

    Query("qrySalesMonthlyCost", "تكلفة البضاعة المباعة شهريًا", """
SELECT Year(DocDate) AS SalesYear, Month(DocDate) AS SalesMonth, Sum(LineCost) AS MonthCost
FROM qrySalesLineItems
GROUP BY Year(DocDate), Month(DocDate)"""),

    Query("MonthlySalesQuery", "المبيعات الشهرية مع التكلفة ومجمل الربح", f"""
SELECT d.SalesYear, d.SalesMonth, d.InvoiceCount, d.ReturnCount, d.NetSalesExVAT,
       d.NetVAT, d.NetSalesTotal, {nz("c.MonthCost")} AS CostOfSales,
       d.NetSalesExVAT - {nz("c.MonthCost")} AS GrossProfit
FROM qrySalesMonthlyDocs AS d LEFT JOIN qrySalesMonthlyCost AS c
     ON (d.SalesYear = c.SalesYear AND d.SalesMonth = c.SalesMonth)
ORDER BY d.SalesYear DESC, d.SalesMonth DESC"""),

    Query("SalesByPeriodQuery", "فواتير ومرتجعات البيع خلال فترة مع العميل والكاشير", f"""
SELECT s.DocType, s.DocID, s.DocNumber, s.DocDate, s.CustomerID, c.CustomerName,
       e.EmployeeName, s.PaymentType, s.NetAmount, s.VATAmount, s.GrossAmount,
       s.SettledAmount, s.OnAccount
FROM (qrySalesDocuments AS s INNER JOIN [@Customers] AS c ON s.CustomerID = c.CustomerID)
     INNER JOIN Employees AS e ON s.EmployeeID = e.EmployeeID
WHERE {period("s.DocDate")}
ORDER BY s.DocDate""", P),

    Query("SalesByProductQuery", "المبيعات حسب المنتج خلال فترة (كمية، صافي، تكلفة، ربح)", """
SELECT p.ProductID, p.ProductCode, p.ProductName, c.CategoryName,
       Sum(l.SoldQty) AS QtySold, Sum(l.ReturnedQty) AS QtyReturned, Sum(l.SignedQty) AS NetQty,
       Sum(l.LineNet) AS NetSales, Sum(l.LineVAT) AS SalesVAT, Sum(l.LineGross) AS SalesTotal,
       Sum(l.LineCost) AS CostOfSales, Sum(l.LineNet) - Sum(l.LineCost) AS GrossProfit
FROM (qrySalesLinesInPeriod AS l INNER JOIN Products AS p ON l.ProductID = p.ProductID)
     INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID
GROUP BY p.ProductID, p.ProductCode, p.ProductName, c.CategoryName
ORDER BY p.ProductName""", P),

    Query("BestSellingProductsQuery", "أفضل المنتجات مبيعًا خلال فترة (حسب صافي الكمية)", """
SELECT * FROM SalesByProductQuery
ORDER BY NetQty DESC, NetSales DESC""", P),

    Query("SalesByCategoryQuery", "المبيعات حسب التصنيف خلال فترة (للرسم الدائري)", """
SELECT CategoryName, Count(*) AS ProductCount, Sum(NetQty) AS CategoryQty,
       Sum(NetSales) AS CategoryNet, Sum(SalesTotal) AS CategoryTotal, Sum(GrossProfit) AS CategoryProfit
FROM SalesByProductQuery
GROUP BY CategoryName
ORDER BY Sum(SalesTotal) DESC""", P),

    Query("LeastSellingProductsQuery", "أقل المنتجات مبيعًا خلال فترة (تشمل المنتجات التي لم تُبع)", f"""
SELECT p.ProductID, p.ProductCode, p.ProductName, c.CategoryName, p.CurrentQuantity,
       {nz("s.NetQty")} AS NetQtySold, {nz("s.NetSales")} AS NetSalesAmount
FROM (Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)
     LEFT JOIN SalesByProductQuery AS s ON p.ProductID = s.ProductID
WHERE p.IsActive <> 0
ORDER BY {nz("s.NetQty")}, p.ProductName""", P),

    # ============================================================ PURCHASES
    Query("qryPurchaseDocuments", "مستندات الشراء: الفواتير (+) والمرتجعات (−)", """
SELECT 'PURCHASE' AS DocType, h.PurchaseInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.SupplierInvoiceNo AS SupplierRef, h.InvoiceDate AS DocDate, h.SupplierID,
       h.PaymentType, h.TaxableAmount AS NetAmount, h.Tax AS VATAmount,
       h.TotalAmount AS GrossAmount, h.PaidAmount AS SettledAmount,
       h.RemainingAmount AS OnAccount
FROM PurchaseInvoices AS h
UNION ALL
SELECT 'RETURN', r.PurchaseReturnID, r.ReturnNumber, Null, r.ReturnDate, r.SupplierID,
       r.RefundType, -r.TaxableAmount, -r.Tax, -r.TotalAmount, -r.RefundedAmount,
       -(r.TotalAmount - r.RefundedAmount)
FROM PurchaseReturns AS r"""),

    Query("PurchasesQuery", "فواتير ومرتجعات الشراء خلال فترة مع المورد", f"""
SELECT d.DocType, d.DocID, d.DocNumber, d.SupplierRef, d.DocDate, d.SupplierID,
       s.SupplierName, d.PaymentType, d.NetAmount, d.VATAmount, d.GrossAmount,
       d.SettledAmount, d.OnAccount
FROM qryPurchaseDocuments AS d INNER JOIN [@Suppliers] AS s ON d.SupplierID = s.SupplierID
WHERE {period("d.DocDate")}
ORDER BY d.DocDate""", P),

    # ============================================================ INVENTORY
    Query("qryProductLedger", "رصيد كل منتج من دفتر حركة المخزون", """
SELECT ProductID, Sum(Quantity) AS LedgerQty, Max(TransactionDate) AS LastMovementDate
FROM InventoryTransactions
GROUP BY ProductID"""),

    Query("qryWarehouseStock", "رصيد كل منتج في كل مخزن من دفتر حركة المخزون (docs/57)", """
SELECT ProductID, WarehouseID, Sum(Quantity) AS StockQty, Max(TransactionDate) AS LastMovementDate
FROM InventoryTransactions
GROUP BY ProductID, WarehouseID"""),

    Query("StockByWarehouseQuery", "أرصدة الأصناف لكل مخزن: الكمية والقيمة بمتوسط التكلفة", """
SELECT q.WarehouseID, w.WarehouseName, p.ProductID, p.ProductCode, p.ProductName, c.CategoryName,
       q.StockQty, p.AverageCost, q.StockQty * p.AverageCost AS StockCostValue, q.LastMovementDate
FROM ((qryWarehouseStock AS q INNER JOIN [@Warehouses] AS w ON q.WarehouseID = w.WarehouseID)
      INNER JOIN Products AS p ON q.ProductID = p.ProductID)
     INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID
WHERE q.StockQty <> 0
ORDER BY w.WarehouseName, p.ProductName"""),

    Query("qryProductLastSale", "تاريخ آخر بيع لكل منتج", """
SELECT d.ProductID, Max(h.InvoiceDate) AS LastSaleDate
FROM SalesInvoiceDetails AS d INNER JOIN SalesInvoices AS h
     ON d.SalesInvoiceID = h.SalesInvoiceID
GROUP BY d.ProductID"""),

    Query("StockBalanceQuery", "المخزون الحالي: الكمية والقيمة بالتكلفة وبسعر البيع ومطابقتها مع الحركات", f"""
SELECT p.ProductID, p.ProductCode, p.Barcode, p.ProductName, c.CategoryName, u.UnitName,
       p.ProductLocation, p.CurrentQuantity, p.MinimumQuantity, p.AverageCost, p.SellingPrice,
       p.CurrentQuantity * p.AverageCost AS StockCostValue,
       p.CurrentQuantity * p.SellingPrice AS StockSalesValue,
       {nz("l.LedgerQty")} AS LedgerQuantity,
       p.CurrentQuantity - {nz("l.LedgerQty")} AS QuantityMismatch,
       IIf(p.CurrentQuantity <= p.MinimumQuantity, True, False) AS IsLowStock, p.IsActive
FROM ((Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)
      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)
     LEFT JOIN qryProductLedger AS l ON p.ProductID = l.ProductID
ORDER BY p.ProductName"""),

    Query("LowStockQuery", "المنتجات منخفضة المخزون: CurrentQuantity <= MinimumQuantity", """
SELECT p.ProductID, p.ProductCode, p.Barcode, p.ProductName, c.CategoryName,
       p.CurrentQuantity, p.MinimumQuantity, p.MinimumQuantity - p.CurrentQuantity AS ShortageQty,
       s.SupplierName, s.Mobile AS SupplierMobile
FROM (Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)
     LEFT JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID
WHERE p.IsActive <> 0 AND p.TrackStock <> 0 AND p.CurrentQuantity <= p.MinimumQuantity
ORDER BY p.MinimumQuantity - p.CurrentQuantity DESC, p.ProductName"""),

    Query("ProductMovementQuery", "حركة منتج خلال فترة مع رصيد أول المدة (الرصيد التراكمي في التقرير)", f"""
SELECT 1 AS SortKey, t.TransactionID, t.TransactionDate AS MovementDate,
       tt.TypeName AS MovementType, t.ReferenceNumber,
       IIf(t.Quantity > 0, t.Quantity, 0) AS QtyIn, IIf(t.Quantity < 0, -t.Quantity, 0) AS QtyOut,
       t.Quantity AS NetQty, t.UnitCost, t.Notes
FROM InventoryTransactions AS t INNER JOIN [@TransactionTypes] AS tt
     ON t.TransactionTypeID = tt.TransactionTypeID
WHERE t.ProductID = QLong('ProductID') AND {period("t.TransactionDate")}
UNION ALL
SELECT 0, 0, QDate('PeriodStart'), 'رصيد أول المدة', Null,
       IIf({nz("Sum(o.Quantity)")} > 0, {nz("Sum(o.Quantity)")}, 0),
       IIf({nz("Sum(o.Quantity)")} < 0, -{nz("Sum(o.Quantity)")}, 0),
       {nz("Sum(o.Quantity)")}, Null, Null
FROM InventoryTransactions AS o
WHERE o.ProductID = QLong('ProductID') AND o.TransactionDate < QDate('PeriodStart')
ORDER BY SortKey, MovementDate, TransactionID""", P + ["ProductID"]),

    # ---- item card and warehouse reports (docs/60, plan 2D)
    Query("qryStockMoveParty", "الجهة الأخرى لكل حركة مخزون: العميل، أو المورد، أو جهة السند، أو المخزن الآخر في التحويل", """
SELECT t.TransactionID, c.CustomerName AS PartyName
FROM (InventoryTransactions AS t INNER JOIN SalesInvoices AS h ON t.ReferenceID = h.SalesInvoiceID)
     INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
WHERE t.ReferenceType = 'SALE'
UNION ALL
SELECT t.TransactionID, c.CustomerName
FROM (InventoryTransactions AS t INNER JOIN SalesReturns AS r ON t.ReferenceID = r.SalesReturnID)
     INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID
WHERE t.ReferenceType = 'SALES_RETURN'
UNION ALL
SELECT t.TransactionID, s.SupplierName
FROM (InventoryTransactions AS t INNER JOIN PurchaseInvoices AS h ON t.ReferenceID = h.PurchaseInvoiceID)
     INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE t.ReferenceType = 'PURCHASE'
UNION ALL
SELECT t.TransactionID, s.SupplierName
FROM (InventoryTransactions AS t INNER JOIN PurchaseReturns AS r ON t.ReferenceID = r.PurchaseReturnID)
     INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID
WHERE t.ReferenceType = 'PURCHASE_RETURN'
UNION ALL
SELECT t.TransactionID, p.PartyName
FROM (InventoryTransactions AS t INNER JOIN StockDocuments AS d ON t.ReferenceID = d.StockDocumentID)
     INNER JOIN [@StockParties] AS p ON d.StockPartyID = p.StockPartyID
WHERE t.ReferenceType = 'STOCK_DOC'
UNION ALL
SELECT t.TransactionID, c.CustomerName
FROM (InventoryTransactions AS t INNER JOIN StockNotes AS n ON t.ReferenceID = n.StockNoteID)
     INNER JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID
WHERE t.ReferenceType = 'STOCK_NOTE' AND n.NoteType = 'DELIVERY'
UNION ALL
SELECT t.TransactionID, s.SupplierName
FROM (InventoryTransactions AS t INNER JOIN StockNotes AS n ON t.ReferenceID = n.StockNoteID)
     INNER JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID
WHERE t.ReferenceType = 'STOCK_NOTE' AND n.NoteType = 'RECEIPT'
UNION ALL
SELECT t.TransactionID, w.WarehouseName
FROM (InventoryTransactions AS t INNER JOIN StockTransfers AS x ON t.ReferenceID = x.StockTransferID)
     INNER JOIN [@Warehouses] AS w ON x.ToWarehouseID = w.WarehouseID
WHERE t.ReferenceType = 'TRANSFER' AND t.Quantity < 0
UNION ALL
SELECT t.TransactionID, w.WarehouseName
FROM (InventoryTransactions AS t INNER JOIN StockTransfers AS x ON t.ReferenceID = x.StockTransferID)
     INNER JOIN [@Warehouses] AS w ON x.FromWarehouseID = w.WarehouseID
WHERE t.ReferenceType = 'TRANSFER' AND t.Quantity > 0
UNION ALL
SELECT t.TransactionID, s.SupplierName
FROM (InventoryTransactions AS t INNER JOIN LandedCosts AS l ON t.ReferenceID = l.LandedCostID)
     INNER JOIN [@Suppliers] AS s ON l.SupplierID = s.SupplierID
WHERE t.ReferenceType = 'LANDED_COST'
UNION ALL
SELECT t.TransactionID, p.ProductName
FROM (InventoryTransactions AS t INNER JOIN AssemblyOrders AS o ON t.ReferenceID = o.AssemblyID)
     INNER JOIN Products AS p ON o.ProductID = p.ProductID
WHERE t.ReferenceType = 'ASSEMBLY' AND t.Quantity < 0"""),

    Query("ItemCardQuery", "كارت الصنف: رصيد أول المدة بالكمية والقيمة، ثم كل حركة في مخزن (أو كل المخازن) خلال فترة", f"""
SELECT 1 AS SortKey, t.TransactionID AS MoveID, t.TransactionDate AS MovementDate, tt.TypeName AS MovementType,
       t.ReferenceNumber, w.WarehouseName, m.PartyName,
       IIf(t.Quantity > 0, t.Quantity, 0) AS QtyIn, IIf(t.Quantity < 0, -t.Quantity, 0) AS QtyOut,
       t.Quantity AS NetQty, {nz("t.UnitCost")} AS MoveCost,
       IIf(t.Quantity > 0, CCur(t.Quantity * {nz("t.UnitCost")}), 0) AS ValueIn,
       IIf(t.Quantity < 0, CCur(-t.Quantity * {nz("t.UnitCost")}), 0) AS ValueOut,
       CCur(t.Quantity * {nz("t.UnitCost")}) AS NetValue, t.Notes
FROM ((InventoryTransactions AS t INNER JOIN [@TransactionTypes] AS tt ON t.TransactionTypeID = tt.TransactionTypeID)
      INNER JOIN [@Warehouses] AS w ON t.WarehouseID = w.WarehouseID)
     LEFT JOIN qryStockMoveParty AS m ON t.TransactionID = m.TransactionID
WHERE t.ProductID = QLong('ProductID') AND {period("t.TransactionDate")}
  AND (QLong('WarehouseID') = 0 OR t.WarehouseID = QLong('WarehouseID'))
UNION ALL
SELECT 0, 0, QDate('PeriodStart'), 'رصيد أول المدة', Null, Null, Null,
       IIf({nz("Sum(o.Quantity)")} > 0, {nz("Sum(o.Quantity)")}, 0),
       IIf({nz("Sum(o.Quantity)")} < 0, -{nz("Sum(o.Quantity)")}, 0),
       {nz("Sum(o.Quantity)")}, Null,
       IIf({nz("Sum(CCur(o.Quantity * o.UnitCost))")} > 0, {nz("Sum(CCur(o.Quantity * o.UnitCost))")}, 0),
       IIf({nz("Sum(CCur(o.Quantity * o.UnitCost))")} < 0, -{nz("Sum(CCur(o.Quantity * o.UnitCost))")}, 0),
       {nz("Sum(CCur(o.Quantity * o.UnitCost))")}, Null
FROM InventoryTransactions AS o
WHERE o.ProductID = QLong('ProductID') AND o.TransactionDate < QDate('PeriodStart')
  AND (QLong('WarehouseID') = 0 OR o.WarehouseID = QLong('WarehouseID'))
ORDER BY SortKey, MovementDate, MoveID""", P + ["ProductID", "WarehouseID"]),

    Query("StockValueByWarehouseQuery", "تقييم المخزون لكل مخزن: عدد الأصناف والكمية والقيمة بالتكلفة وبسعر البيع", """
SELECT q.WarehouseID, w.WarehouseName, Min(IIf(q.WarehouseID = 1, 1400, 140000 + q.WarehouseID)) AS StockAccount,
       Count(*) AS ProductCount, Sum(q.StockQty) AS TotalQuantity,
       Sum(q.StockQty * p.AverageCost) AS StockCostValue, Sum(q.StockQty * p.SellingPrice) AS StockSalesValue
FROM (qryWarehouseStock AS q INNER JOIN [@Warehouses] AS w ON q.WarehouseID = w.WarehouseID)
     INNER JOIN Products AS p ON q.ProductID = p.ProductID
WHERE q.StockQty <> 0
GROUP BY q.WarehouseID, w.WarehouseName
ORDER BY q.WarehouseID"""),

    Query("StockCountDiffQuery", "فروقات الجرد المرحّلة لكل مخزن: العجز والزيادة وقيمتهما كما رُحّلت", """
SELECT c.StockCountID, c.CountNumber, c.CountDate, c.WarehouseID, w.WarehouseName, p.ProductID, p.ProductCode,
       p.ProductName, IIf(t.Quantity < 0, -t.Quantity, 0) AS ShortQty, IIf(t.Quantity > 0, t.Quantity, 0) AS ExtraQty,
       t.UnitCost, CCur(t.Quantity * t.UnitCost) AS DiffValue
FROM ((InventoryTransactions AS t INNER JOIN StockCounts AS c ON t.ReferenceID = c.StockCountID)
      INNER JOIN [@Warehouses] AS w ON c.WarehouseID = w.WarehouseID)
     INNER JOIN Products AS p ON t.ProductID = p.ProductID
WHERE t.ReferenceType = 'STOCK_COUNT'
ORDER BY c.CountDate, p.ProductName"""),

    Query("SlowMovingProductsQuery", "المنتجات غير المتحركة: لها رصيد ولم تُبع منذ عدد الأيام المحدد في الإعدادات", """
SELECT p.ProductID, p.ProductCode, p.ProductName, c.CategoryName, p.CurrentQuantity,
       p.AverageCost, p.CurrentQuantity * p.AverageCost AS StockCostValue, ls.LastSaleDate,
       DateDiff('d', Nz(ls.LastSaleDate, p.CreatedAt), Date()) AS DaysWithoutSale
FROM (Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)
     LEFT JOIN qryProductLastSale AS ls ON p.ProductID = ls.ProductID
WHERE p.IsActive <> 0 AND p.CurrentQuantity > 0
  AND DateDiff('d', Nz(ls.LastSaleDate, p.CreatedAt), Date()) >=
      (SELECT SlowMovingDays FROM Settings)
ORDER BY DateDiff('d', Nz(ls.LastSaleDate, p.CreatedAt), Date()) DESC"""),

    Query("StockByCategoryQuery", "المخزون حسب التصنيف: عدد المنتجات والكمية والقيمة", """
SELECT c.CategoryID, c.CategoryName, Count(*) AS ProductCount,
       Sum(p.CurrentQuantity) AS TotalQuantity,
       Sum(p.CurrentQuantity * p.AverageCost) AS StockCostValue,
       Sum(p.CurrentQuantity * p.SellingPrice) AS StockSalesValue
FROM Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID
WHERE p.IsActive <> 0
GROUP BY c.CategoryID, c.CategoryName
ORDER BY c.CategoryName"""),

    Query("StockCountQuery", "تفاصيل جلسات الجرد: الكمية المسجلة والفعلية والفرق وقيمته", """
SELECT c.StockCountID, c.CountNumber, c.CountDate, c.Status, c.CategoryID, g.CategoryName,
       c.WarehouseID, w.WarehouseName,
       d.ProductID, p.ProductCode, p.ProductName, d.SystemQuantity, d.ActualQuantity, d.Difference,
       d.UnitCost, d.DifferenceValue, d.Notes
FROM (((StockCountDetails AS d INNER JOIN StockCounts AS c ON d.StockCountID = c.StockCountID)
       INNER JOIN Products AS p ON d.ProductID = p.ProductID)
      LEFT JOIN [@Categories] AS g ON c.CategoryID = g.CategoryID)
     LEFT JOIN [@Warehouses] AS w ON c.WarehouseID = w.WarehouseID
ORDER BY c.StockCountID, p.ProductName"""),

    # ============================================================ OPENING BALANCES (docs/52)
    # the opening balance of a customer / supplier is dated Settings.OpeningDate (the start-up date);
    # an older back-end without that date keeps the day the card was created
    Query("qryCustomerOpening", "الرصيد الافتتاحي لكل عميل بتاريخ بدء التشغيل", """
SELECT c.CustomerID, c.CustomerName, c.OpeningBalance,
       IIf(st.OpeningDate Is Null, c.CreatedAt, st.OpeningDate) AS OpeningOn
FROM [@Customers] AS c, Settings AS st
WHERE st.SettingID = 1 AND c.OpeningBalance <> 0"""),
    Query("qrySupplierOpening", "الرصيد الافتتاحي لكل مورد بتاريخ بدء التشغيل", """
SELECT s.SupplierID, s.SupplierName, s.OpeningBalance,
       IIf(st.OpeningDate Is Null, s.CreatedAt, st.OpeningDate) AS OpeningOn
FROM [@Suppliers] AS s, Settings AS st
WHERE st.SettingID = 1 AND s.OpeningBalance <> 0"""),
    Query("qryOpeningAccountLines", "الأرصدة الافتتاحية للحسابات العامة بتاريخ بدء التشغيل (لا شيء قبل حفظ التاريخ)", """
SELECT o.OpeningLineID, o.AccountCode AS LineAccount, o.Debit AS LineDebit, o.Credit AS LineCredit, a.AccountName,
       st.OpeningDate AS OpeningOn
FROM (OpeningBalances AS o INNER JOIN [@Accounts] AS a ON o.AccountCode = a.AccountCode), Settings AS st
WHERE st.SettingID = 1 AND st.OpeningDate Is Not Null"""),
    Query("qryOpeningTotals", "حساب إجمالي الأرصدة الافتتاحية (3900): مدينه ودائنه حسب مصدر الرصيد", """
SELECT e.SourceType, t.TypeName, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit
FROM (JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)
     INNER JOIN [@JournalSourceTypes] AS t ON e.SourceType = t.SourceType
WHERE l.AccountCode = 3900
GROUP BY e.SourceType, t.TypeName"""),

    # ============================================================ CUSTOMERS
    Query("qryCustomerLedger", "دفتر حساب العملاء: مدين (عليه) / دائن (له)", """
SELECT h.CustomerID, h.InvoiceDate AS EntryDate, 'SALE' AS EntryType,
       'فاتورة بيع' AS EntryTypeName, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.TotalAmount AS Debit, h.PaidAmount AS Credit
FROM SalesInvoices AS h
UNION ALL
SELECT r.CustomerID, r.ReturnDate, 'SALES_RETURN', 'مرتجع بيع', r.SalesReturnID, r.ReturnNumber,
       r.RefundedAmount, r.TotalAmount
FROM SalesReturns AS r
UNION ALL
SELECT p.CustomerID, p.PaymentDate, 'PAYMENT', 'سند قبض', p.PaymentID, p.PaymentNumber,
       CCur(0), p.Amount
FROM CustomerPayments AS p
UNION ALL
SELECT c.CustomerID, c.OpeningOn, 'OPENING', 'رصيد افتتاحي', 0, '-',
       IIf(c.OpeningBalance > 0, c.OpeningBalance, 0),
       IIf(c.OpeningBalance < 0, -c.OpeningBalance, 0)
FROM qryCustomerOpening AS c
UNION ALL
SELECT q.CustomerID, q.IssueDate, 'CHEQUE', 'شيك وارد', q.ChequeID, q.ChequeNo, CCur(0), q.Amount
FROM Cheques AS q
WHERE q.Direction = 'IN'
UNION ALL
SELECT q.CustomerID, q.StatusDate, 'CHEQUE_BOUNCE', 'شيك مرتد', q.ChequeID, q.ChequeNo, q.Amount, CCur(0)
FROM Cheques AS q
WHERE q.Direction = 'IN' AND q.Status = 'BOUNCED'"""),

    Query("qryCustomerLedgerTotals", "مجاميع حساب كل عميل", """
SELECT CustomerID, Sum(Debit) AS TotalDebit, Sum(Credit) AS TotalCredit,
       Max(EntryDate) AS LastEntryDate
FROM qryCustomerLedger
GROUP BY CustomerID"""),

    Query("CustomerBalanceQuery", "رصيد كل عميل محسوبًا من الحركات (موجب = عليه للمحل)", f"""
SELECT c.CustomerID, c.CustomerName, c.Mobile, c.CreditLimit, c.AllowCredit, c.IsActive,
       {nz("l.TotalDebit")} AS DebitTotal, {nz("l.TotalCredit")} AS CreditTotal,
       {nz("l.TotalDebit")} - {nz("l.TotalCredit")} AS Balance,
       c.CurrentBalance AS CachedBalance, l.LastEntryDate
FROM [@Customers] AS c LEFT JOIN qryCustomerLedgerTotals AS l ON c.CustomerID = l.CustomerID
ORDER BY c.CustomerName"""),

    Query("CustomersWithDebtQuery", "العملاء الذين عليهم مبالغ مستحقة", """
SELECT * FROM CustomerBalanceQuery
WHERE Balance > 0
ORDER BY Balance DESC"""),

    Query("CustomerStatementQuery", "كشف حساب عميل لفترة: رصيد سابق ثم الحركات", f"""
SELECT 1 AS SortKey, l.EntryDate, l.EntryType, l.EntryTypeName, l.DocNumber, l.Debit, l.Credit
FROM qryCustomerLedger AS l
WHERE l.CustomerID = QLong('CustomerID') AND {period("l.EntryDate")}
UNION ALL
SELECT 0, QDate('PeriodStart'), 'BALANCE_FWD', 'رصيد سابق', '-',
       IIf({nz("Sum(o.Debit)")} - {nz("Sum(o.Credit)")} > 0, {nz("Sum(o.Debit)")} - {nz("Sum(o.Credit)")}, 0),
       IIf({nz("Sum(o.Debit)")} - {nz("Sum(o.Credit)")} < 0, {nz("Sum(o.Credit)")} - {nz("Sum(o.Debit)")}, 0)
FROM qryCustomerLedger AS o
WHERE o.CustomerID = QLong('CustomerID') AND o.EntryDate < QDate('PeriodStart')
ORDER BY SortKey, EntryDate""", P + ["CustomerID"]),

    # ============================================================ SUPPLIERS
    Query("qrySupplierLedger", "دفتر حساب الموردين: دائن (للمورد) / مدين (سُدِّد له)", """
SELECT h.SupplierID, h.InvoiceDate AS EntryDate, 'PURCHASE' AS EntryType,
       'فاتورة شراء' AS EntryTypeName, h.PurchaseInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.PaidAmount AS Debit, h.TotalAmount AS Credit
FROM PurchaseInvoices AS h
UNION ALL
SELECT r.SupplierID, r.ReturnDate, 'PURCHASE_RETURN', 'مرتجع شراء', r.PurchaseReturnID,
       r.ReturnNumber, r.TotalAmount, r.RefundedAmount
FROM PurchaseReturns AS r
UNION ALL
SELECT p.SupplierID, p.PaymentDate, 'PAYMENT', 'سند صرف', p.PaymentID, p.PaymentNumber,
       p.Amount, CCur(0)
FROM SupplierPayments AS p
UNION ALL
SELECT s.SupplierID, s.OpeningOn, 'OPENING', 'رصيد افتتاحي', 0, '-',
       IIf(s.OpeningBalance < 0, -s.OpeningBalance, 0),
       IIf(s.OpeningBalance > 0, s.OpeningBalance, 0)
FROM qrySupplierOpening AS s
UNION ALL
SELECT q.SupplierID, q.IssueDate, 'CHEQUE', 'شيك صادر', q.ChequeID, q.ChequeNo, q.Amount, CCur(0)
FROM Cheques AS q
WHERE q.Direction = 'OUT'
UNION ALL
SELECT q.SupplierID, q.StatusDate, 'CHEQUE_BOUNCE', 'شيك مرتد', q.ChequeID, q.ChequeNo, CCur(0), q.Amount
FROM Cheques AS q
WHERE q.Direction = 'OUT' AND q.Status = 'BOUNCED'
UNION ALL
SELECT l.SupplierID, l.CostDate, 'LANDED_COST', 'تكاليف استيراد', l.LandedCostID, l.CostNumber, CCur(0), l.TotalAmount
FROM LandedCosts AS l
WHERE l.Status = 'POSTED'"""),

    Query("qrySupplierLedgerTotals", "مجاميع حساب كل مورد", """
SELECT SupplierID, Sum(Debit) AS TotalDebit, Sum(Credit) AS TotalCredit,
       Max(EntryDate) AS LastEntryDate
FROM qrySupplierLedger
GROUP BY SupplierID"""),

    Query("SupplierBalanceQuery", "رصيد كل مورد محسوبًا من الحركات (موجب = مستحق للمورد)", f"""
SELECT s.SupplierID, s.SupplierName, s.ContactPerson, s.Mobile, s.IsActive,
       {nz("l.TotalDebit")} AS DebitTotal, {nz("l.TotalCredit")} AS CreditTotal,
       {nz("l.TotalCredit")} - {nz("l.TotalDebit")} AS Balance,
       s.CurrentBalance AS CachedBalance, l.LastEntryDate
FROM [@Suppliers] AS s LEFT JOIN qrySupplierLedgerTotals AS l ON s.SupplierID = l.SupplierID
ORDER BY s.SupplierName"""),

    # ------------------------------------------------- currencies (modCurrency)
    # each operation on a supplier's balance in the program currency and in the currency of its document
    Query("qrySupplierFxMoves", "حركات أرصدة الموردين بعملة كل مستند (الرصيد الافتتاحي والشيكات بعملة البرنامج)", """
SELECT h.SupplierID, h.CurrencyCode, h.TotalAmount - h.PaidAmount AS BaseAmount,
       Round((h.TotalAmount - h.PaidAmount) / h.ExchangeRate, 2) AS FxAmount
FROM PurchaseInvoices AS h
UNION ALL
SELECT r.SupplierID, r.CurrencyCode, r.RefundedAmount - r.TotalAmount, Round((r.RefundedAmount - r.TotalAmount) / r.ExchangeRate, 2)
FROM PurchaseReturns AS r
UNION ALL
SELECT p.SupplierID, p.CurrencyCode, -p.Amount, Round(-p.Amount / p.ExchangeRate, 2)
FROM SupplierPayments AS p
UNION ALL
SELECT s.SupplierID, z.CurrencyCode, s.OpeningBalance, s.OpeningBalance
FROM Suppliers AS s, Settings AS z
WHERE z.SettingID = 1 AND s.OpeningBalance <> 0
UNION ALL
SELECT q.SupplierID, z.CurrencyCode, IIf(q.Status = 'BOUNCED', 0, -q.Amount), IIf(q.Status = 'BOUNCED', 0, -q.Amount)
FROM Cheques AS q, Settings AS z
WHERE z.SettingID = 1 AND q.Direction = 'OUT'
UNION ALL
SELECT l.SupplierID, l.CurrencyCode, l.TotalAmount, Round(l.TotalAmount / l.ExchangeRate, 2)
FROM LandedCosts AS l
WHERE l.Status = 'POSTED'"""),
    Query("qryLatestRateDates", "تاريخ آخر سعر لكل عملة", """
SELECT CurrencyCode, Max(RateDate) AS LastRateDate
FROM CurrencyRates
GROUP BY CurrencyCode"""),
    Query("qryLatestRates", "آخر معامل لكل عملة", """
SELECT r.CurrencyCode, r.RateDate, r.Rate
FROM CurrencyRates AS r INNER JOIN qryLatestRateDates AS d
     ON (r.CurrencyCode = d.CurrencyCode AND r.RateDate = d.LastRateDate)"""),
    Query("qrySupplierFxTotals", "رصيد كل مورد بكل عملة", """
SELECT SupplierID, CurrencyCode, Sum(BaseAmount) AS BookBalance, Sum(FxAmount) AS FxBalance
FROM qrySupplierFxMoves
GROUP BY SupplierID, CurrencyCode"""),
    Query("SupplierFxBalanceQuery", "أرصدة الموردين بالعملات الأجنبية: بالدفاتر، وبآخر سعر، وفرق العملة غير المحقق", f"""
SELECT s.SupplierName, t.SupplierID, t.CurrencyCode, t.FxBalance, t.BookBalance, l.Rate AS LastRate, l.RateDate AS LastRateDate,
       Round(t.FxBalance * {nz("l.Rate")}, 2) AS RevaluedBalance,
       Round(t.FxBalance * {nz("l.Rate")}, 2) - t.BookBalance AS FxDifference
FROM (qrySupplierFxTotals AS t INNER JOIN [@Suppliers] AS s ON t.SupplierID = s.SupplierID)
      LEFT JOIN qryLatestRates AS l ON t.CurrencyCode = l.CurrencyCode
WHERE t.CurrencyCode <> (SELECT st.CurrencyCode FROM Settings AS st WHERE st.SettingID = 1) AND (t.FxBalance <> 0 OR t.BookBalance <> 0)"""),

    Query("SupplierStatementQuery", "كشف حساب مورد لفترة: رصيد سابق ثم الحركات", f"""
SELECT 1 AS SortKey, l.EntryDate, l.EntryType, l.EntryTypeName, l.DocNumber, l.Debit, l.Credit
FROM qrySupplierLedger AS l
WHERE l.SupplierID = QLong('SupplierID') AND {period("l.EntryDate")}
UNION ALL
SELECT 0, QDate('PeriodStart'), 'BALANCE_FWD', 'رصيد سابق', '-',
       IIf({nz("Sum(o.Debit)")} - {nz("Sum(o.Credit)")} > 0, {nz("Sum(o.Debit)")} - {nz("Sum(o.Credit)")}, 0),
       IIf({nz("Sum(o.Debit)")} - {nz("Sum(o.Credit)")} < 0, {nz("Sum(o.Credit)")} - {nz("Sum(o.Debit)")}, 0)
FROM qrySupplierLedger AS o
WHERE o.SupplierID = QLong('SupplierID') AND o.EntryDate < QDate('PeriodStart')
ORDER BY SortKey, EntryDate""", P + ["SupplierID"]),


    # ======================================================= AGING (modAging)

    Query("qryCustomerAllocSums", "مجموع ما رُبط من كل سند بالفواتير", """
SELECT PaymentID, Sum(Amount) AS SumAllocated
FROM CustomerAllocations
GROUP BY PaymentID"""),
    Query("qryCustomerPaymentFree", "سندات القبض: المربوط بالفواتير والباقي غير المربوط", f"""
SELECT p.PaymentID, p.CustomerID AS PartyID, p.PaymentNumber, p.PaymentDate, p.Amount,
       {nz("s.SumAllocated")} AS Allocated, p.Amount - {nz("s.SumAllocated")} AS Free
FROM CustomerPayments AS p LEFT JOIN qryCustomerAllocSums AS s ON p.PaymentID = s.PaymentID"""),
    Query("qryCustomerInvoiceAlloc", "مجموع ما رُبط بكل فاتورة من السندات", """
SELECT SalesInvoiceID, Sum(Amount) AS SumAllocated
FROM CustomerAllocations
GROUP BY SalesInvoiceID"""),
    Query("qryCustomerInvoiceReturns", "مرتجعات كل فاتورة المخصومة من رصيد الحساب", """
SELECT SalesInvoiceID, Sum(TotalAmount - RefundedAmount) AS SumReturned
FROM SalesReturns
GROUP BY SalesInvoiceID"""),
    Query("qryCustomerInvoiceFree", "الفواتير الآجلة: المتبقي وما رُبط بها وما يمكن ربطه", f"""
SELECT h.SalesInvoiceID AS InvoiceID, h.CustomerID AS PartyID, h.InvoiceNumber, h.InvoiceDate, h.DueDate,
       h.RemainingAmount, {nz("a.SumAllocated")} AS Allocated, {nz("r.SumReturned")} AS Returned,
       h.RemainingAmount - {nz("a.SumAllocated")} - {nz("r.SumReturned")} AS Free
FROM (SalesInvoices AS h LEFT JOIN qryCustomerInvoiceAlloc AS a ON h.SalesInvoiceID = a.SalesInvoiceID)
     LEFT JOIN qryCustomerInvoiceReturns AS r ON h.SalesInvoiceID = r.SalesInvoiceID
WHERE h.RemainingAmount > 0"""),

    Query("qrySupplierAllocSums", "مجموع ما رُبط من كل سند بالفواتير", """
SELECT PaymentID, Sum(Amount) AS SumAllocated
FROM SupplierAllocations
GROUP BY PaymentID"""),
    Query("qrySupplierPaymentFree", "سندات الصرف: المربوط بالفواتير والباقي غير المربوط", f"""
SELECT p.PaymentID, p.SupplierID AS PartyID, p.PaymentNumber, p.PaymentDate, p.Amount,
       {nz("s.SumAllocated")} AS Allocated, p.Amount - {nz("s.SumAllocated")} AS Free
FROM SupplierPayments AS p LEFT JOIN qrySupplierAllocSums AS s ON p.PaymentID = s.PaymentID"""),
    Query("qrySupplierInvoiceAlloc", "مجموع ما رُبط بكل فاتورة من السندات", """
SELECT PurchaseInvoiceID, Sum(Amount) AS SumAllocated
FROM SupplierAllocations
GROUP BY PurchaseInvoiceID"""),
    Query("qrySupplierInvoiceReturns", "مرتجعات كل فاتورة المخصومة من رصيد الحساب", """
SELECT PurchaseInvoiceID, Sum(TotalAmount - RefundedAmount) AS SumReturned
FROM PurchaseReturns
GROUP BY PurchaseInvoiceID"""),
    Query("qrySupplierInvoiceFree", "الفواتير الآجلة: المتبقي وما رُبط بها وما يمكن ربطه", f"""
SELECT h.PurchaseInvoiceID AS InvoiceID, h.SupplierID AS PartyID, h.InvoiceNumber, h.InvoiceDate, h.DueDate,
       h.RemainingAmount, {nz("a.SumAllocated")} AS Allocated, {nz("r.SumReturned")} AS Returned,
       h.RemainingAmount - {nz("a.SumAllocated")} - {nz("r.SumReturned")} AS Free
FROM (PurchaseInvoices AS h LEFT JOIN qrySupplierInvoiceAlloc AS a ON h.PurchaseInvoiceID = a.PurchaseInvoiceID)
     LEFT JOIN qrySupplierInvoiceReturns AS r ON h.PurchaseInvoiceID = r.PurchaseInvoiceID
WHERE h.RemainingAmount > 0"""),

    # what each party owes, by document (C customers, S suppliers); the due date is DueDate,
    # else the document date + the terms of the party (modAging.DueOf)
    Query("qryAgingDebits", "المستحق على كل عميل وللمورد بالمستند: الفواتير الآجلة والرصيد الافتتاحي", """
SELECT 'C' AS PartyKind, h.CustomerID AS PartyID, 'INVOICE' AS DocType, h.SalesInvoiceID AS DocID,
       h.InvoiceNumber AS DocNo, h.InvoiceDate AS DocDate, h.DueDate, c.PaymentTermsDays AS TermsDays,
       h.RemainingAmount AS Amount
FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
WHERE h.RemainingAmount > 0
UNION ALL
SELECT 'C', c.CustomerID, 'OPENING', c.CustomerID, 'رصيد افتتاحي', c.OpeningOn, c.OpeningOn, 0, c.OpeningBalance
FROM qryCustomerOpening AS c
WHERE c.OpeningBalance > 0
UNION ALL
SELECT 'S', h.SupplierID, 'INVOICE', h.PurchaseInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.DueDate,
       s.PaymentTermsDays, h.RemainingAmount
FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE h.RemainingAmount > 0
UNION ALL
SELECT 'S', s.SupplierID, 'OPENING', s.SupplierID, 'رصيد افتتاحي', s.OpeningOn, s.OpeningOn, 0, s.OpeningBalance
FROM qrySupplierOpening AS s
WHERE s.OpeningBalance > 0"""),

    # what pays it: returns (on their own invoice first), payments, cheques (a bounced one pays nothing:
    # the invoices it paid are open again), a credit opening balance
    Query("qryAgingCredits", "ما يسدد المستحق: المرتجعات (على فاتورتها أولًا) والسندات والرصيد الافتتاحي الدائن", """
SELECT 'C' AS PartyKind, r.CustomerID AS PartyID, 'RETURN' AS CreditType, r.SalesReturnID AS CreditID,
       r.ReturnNumber AS CreditNo, r.ReturnDate AS CreditDate, r.TotalAmount - r.RefundedAmount AS Amount,
       r.SalesInvoiceID AS TargetID
FROM SalesReturns AS r
WHERE r.TotalAmount - r.RefundedAmount > 0
UNION ALL
SELECT 'C', p.CustomerID, 'PAYMENT', p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount, 0
FROM CustomerPayments AS p
UNION ALL
SELECT 'C', c.CustomerID, 'OPENING', c.CustomerID, 'رصيد افتتاحي', c.OpeningOn, -c.OpeningBalance, 0
FROM qryCustomerOpening AS c
WHERE c.OpeningBalance < 0
UNION ALL
SELECT 'S', r.SupplierID, 'RETURN', r.PurchaseReturnID, r.ReturnNumber, r.ReturnDate, r.TotalAmount - r.RefundedAmount,
       r.PurchaseInvoiceID
FROM PurchaseReturns AS r
WHERE r.TotalAmount - r.RefundedAmount > 0
UNION ALL
SELECT 'S', p.SupplierID, 'PAYMENT', p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount, 0
FROM SupplierPayments AS p
UNION ALL
SELECT 'S', s.SupplierID, 'OPENING', s.SupplierID, 'رصيد افتتاحي', s.OpeningOn, -s.OpeningBalance, 0
FROM qrySupplierOpening AS s
WHERE s.OpeningBalance < 0
UNION ALL
SELECT 'C', q.CustomerID, 'CHEQUE', q.ChequeID, q.ChequeNo, q.IssueDate, q.Amount, 0
FROM Cheques AS q
WHERE q.Direction = 'IN' AND q.Status <> 'BOUNCED'
UNION ALL
SELECT 'S', q.SupplierID, 'CHEQUE', q.ChequeID, q.ChequeNo, q.IssueDate, q.Amount, 0
FROM Cheques AS q
WHERE q.Direction = 'OUT' AND q.Status <> 'BOUNCED'"""),

    # the invoices a payment was linked to (an older payment made "for an invoice" counts as linked)
    Query("qryAgingAllocations", "ربط السندات بالفواتير (ومنها السند المسجل عن فاتورة قبل الربط)", """
SELECT 'C' AS PartyKind, p.CustomerID AS PartyID, a.PaymentID, a.SalesInvoiceID AS InvoiceID, a.Amount
FROM CustomerAllocations AS a INNER JOIN CustomerPayments AS p ON a.PaymentID = p.PaymentID
UNION ALL
SELECT 'C', p.CustomerID, p.PaymentID, p.SalesInvoiceID, p.Amount
FROM CustomerPayments AS p LEFT JOIN qryCustomerAllocSums AS s ON p.PaymentID = s.PaymentID
WHERE p.SalesInvoiceID Is Not Null AND s.PaymentID Is Null
UNION ALL
SELECT 'S', p.SupplierID, a.PaymentID, a.PurchaseInvoiceID, a.Amount
FROM SupplierAllocations AS a INNER JOIN SupplierPayments AS p ON a.PaymentID = p.PaymentID
UNION ALL
SELECT 'S', p.SupplierID, p.PaymentID, p.PurchaseInvoiceID, p.Amount
FROM SupplierPayments AS p LEFT JOIN qrySupplierAllocSums AS s ON p.PaymentID = s.PaymentID
WHERE p.PurchaseInvoiceID Is Not Null AND s.PaymentID Is Null"""),

    # ============================================================= INSTALLMENTS (docs/115)
    # the paid part of a plan = what was linked to its invoice and its returns (qryCustomerInvoiceFree), paying the
    # installments in their order
    Query("qryInstallmentUpTo", "كل قسط ومجموع الأقساط حتى هو في جدوله (docs/115)", """
SELECT l.InstallmentLineID, l.PlanID, l.InstallmentNo, l.DueDate, l.Amount, Sum(e.Amount) AS UpTo
FROM InstallmentLines AS l INNER JOIN InstallmentLines AS e ON l.PlanID = e.PlanID
WHERE e.InstallmentNo <= l.InstallmentNo
GROUP BY l.InstallmentLineID, l.PlanID, l.InstallmentNo, l.DueDate, l.Amount"""),
    Query("qryInstallmentPlanPaid", "المسدَّد من كل جدول أقساط: ما رُبط بفاتورته من سندات القبض ومرتجعاتها (docs/115)", f"""
SELECT p.PlanID, p.SalesInvoiceID, p.CustomerID, p.FinancedAmount,
       IIf({nz("f.Allocated")} + {nz("f.Returned")} > p.FinancedAmount, p.FinancedAmount,
           {nz("f.Allocated")} + {nz("f.Returned")}) AS PaidAmount
FROM InstallmentPlans AS p LEFT JOIN qryCustomerInvoiceFree AS f ON p.SalesInvoiceID = f.InvoiceID"""),
    Query("qryInstallmentStatus", "كل قسط: المسدَّد منه والباقي، والمسدَّد يسدد الأقساط بترتيبها (docs/115)", """
SELECT u.InstallmentLineID, u.PlanID, u.InstallmentNo, u.DueDate, u.Amount,
       IIf(pp.PaidAmount >= u.UpTo, u.Amount,
           IIf(pp.PaidAmount <= u.UpTo - u.Amount, 0, pp.PaidAmount - u.UpTo + u.Amount)) AS PaidPart,
       IIf(pp.PaidAmount >= u.UpTo, 0,
           IIf(pp.PaidAmount <= u.UpTo - u.Amount, u.Amount, u.UpTo - pp.PaidAmount)) AS LeftPart
FROM qryInstallmentUpTo AS u INNER JOIN qryInstallmentPlanPaid AS pp ON u.PlanID = pp.PlanID"""),
    Query("qryInstallmentPlanDue", "لكل جدول أقساط: المتأخر وعدد أقساطه وأقرب استحقاق باقٍ (docs/115)", """
SELECT s.PlanID, Sum(IIf(s.DueDate < Date(), s.LeftPart, 0)) AS LateLeft,
       Sum(IIf(s.DueDate < Date(), 1, 0)) AS LateParts, Min(s.DueDate) AS NextDue
FROM qryInstallmentStatus AS s
WHERE s.LeftPart > 0
GROUP BY s.PlanID"""),
    Query("InstallmentPlanQuery", "جداول الأقساط: الفاتورة والعميل والمسدَّد والباقي والمتأخر وحالة كل جدول (docs/115)", f"""
SELECT p.PlanID, h.InvoiceNumber, h.InvoiceDate, p.CustomerID, c.CustomerName, p.PlanDate, p.FinancedAmount,
       p.InstallmentCount, pp.PaidAmount, p.FinancedAmount - pp.PaidAmount AS LeftAmount,
       {nz("d.LateLeft")} AS LateAmount, {nz("d.LateParts")} AS LateCount, d.NextDue,
       IIf(pp.PaidAmount >= p.FinancedAmount, 'مكتمل', IIf({nz("d.LateParts")} > 0, 'متأخر', 'جارٍ')) AS StatusName
FROM (((InstallmentPlans AS p INNER JOIN qryInstallmentPlanPaid AS pp ON p.PlanID = pp.PlanID)
       INNER JOIN SalesInvoices AS h ON p.SalesInvoiceID = h.SalesInvoiceID)
      INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID)
     LEFT JOIN qryInstallmentPlanDue AS d ON p.PlanID = d.PlanID
ORDER BY p.PlanDate DESC, p.PlanID DESC"""),
    Query("InstallmentScheduleQuery", "الأقساط الباقية: المتأخرة والمستحقة اليوم والقادمة، والمسدَّد من كل قسط (docs/115)",
          installment_lines_sql("s.LeftPart > 0")),
    Query("InstallmentLateQuery", "الأقساط المتأخرة: ما فات استحقاقه ولم يُسدَّد كله (docs/115)",
          installment_lines_sql("s.LeftPart > 0 AND s.DueDate < Date()")),

    # ============================================================= LOYALTY AND GIFT CARDS (docs/118)
    Query("qryLoyaltyReturns", "مجموع مرتجعات كل فاتورة بيع (لنقاط الولاء، docs/118)", """
SELECT SalesInvoiceID, Sum(TotalAmount) AS SumReturned
FROM SalesReturns
GROUP BY SalesInvoiceID"""),
    Query("qryLoyaltyBalance", "رصيد نقاط كل عميل: المكتسب والمستبدل والتعديلات (docs/118)", """
SELECT CustomerID, Sum(Points) AS Balance, Sum(IIf(MoveType = 'EARN', Points, 0)) AS Earned,
       Sum(IIf(MoveType = 'REDEEM', -Points, 0)) AS Redeemed, Sum(IIf(MoveType = 'ADJUST', Points, 0)) AS Adjusted
FROM LoyaltyMoves
GROUP BY CustomerID"""),
    Query("LoyaltyBalanceQuery", "أرصدة نقاط الولاء للعملاء وقيمتها (docs/118)", f"""
SELECT b.CustomerID, c.CustomerName, c.Mobile, b.Earned, b.Redeemed, b.Adjusted, b.Balance AS Points,
       b.Balance * {nz("st.LoyaltyPointValue")} AS PointsValue
FROM qryLoyaltyBalance AS b INNER JOIN [@Customers] AS c ON b.CustomerID = c.CustomerID, Settings AS st
WHERE st.SettingID = 1
ORDER BY b.Balance DESC"""),
    Query("GiftCardQuery", "بطاقات الهدايا: القيمة والمستعمل والرصيد الباقي (docs/118)", """
SELECT g.GiftCardID, g.CardCode, g.HolderName, g.CreatedAt, g.Amount, g.CustomerID,
       IIf(c.CurrentBalance < 0, -c.CurrentBalance, 0) AS CardBalance,
       g.Amount + IIf(c.CurrentBalance < 0, c.CurrentBalance, 0) AS SpentAmount
FROM GiftCards AS g INNER JOIN Customers AS c ON g.CustomerID = c.CustomerID
ORDER BY g.GiftCardID DESC"""),

    # ============================================================= SERIAL NUMBERS AND WARRANTY (docs/119)
    Query("qrySerialSaleLines", "قطع كل صنف يُتتبع بالرقم التسلسلي في كل فاتورة بيع (docs/119)", """
SELECT d.SalesInvoiceID, d.ProductID, Sum(d.Quantity * d.UnitFactor) AS Pieces
FROM SalesInvoiceDetails AS d INNER JOIN Products AS p ON d.ProductID = p.ProductID
WHERE p.HasSerial <> 0
GROUP BY d.SalesInvoiceID, d.ProductID"""),
    Query("qrySerialSoldCount", "عدد الأرقام التسلسلية المربوطة بكل صنف في كل فاتورة بيع (docs/119)", """
SELECT SalesInvoiceID, ProductID, Count(*) AS SerialCount
FROM ProductSerials
WHERE SalesInvoiceID Is Not Null
GROUP BY SalesInvoiceID, ProductID"""),
    Query("SerialsMissingQuery", "فواتير بيع لأصناف تُتتبع بالرقم التسلسلي لم تُربط كل قطعها بأرقام (docs/119)", f"""
SELECT h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, c.CustomerName, p.ProductCode, p.ProductName,
       l.Pieces, Nz(n.SerialCount, 0) AS LinkedCount, l.Pieces - Nz(n.SerialCount, 0) AS MissingCount
FROM (((qrySerialSaleLines AS l INNER JOIN SalesInvoices AS h ON l.SalesInvoiceID = h.SalesInvoiceID)
      INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID)
     INNER JOIN Products AS p ON l.ProductID = p.ProductID)
     LEFT JOIN qrySerialSoldCount AS n ON (l.SalesInvoiceID = n.SalesInvoiceID AND l.ProductID = n.ProductID)
WHERE l.Pieces > Nz(n.SerialCount, 0)
ORDER BY h.InvoiceDate DESC, h.InvoiceNumber"""),
    Query("SerialListQuery", "الأرقام التسلسلية: الحالة والفاتورة والعميل ونهاية الضمان (docs/119)", """
SELECT s.SerialID, s.SerialNo, s.ProductID, p.ProductCode, p.ProductName, s.Status,
       IIf(s.Status = 'SOLD', 'مباع', 'في المخزون') AS StatusName, s.ReceivedDate, pi.InvoiceNumber AS PurchaseNumber,
       h.InvoiceNumber AS SaleNumber, s.SoldDate, c.CustomerName, s.WarrantyUntil,
       IIf(s.Status <> 'SOLD', '', IIf(s.WarrantyUntil Is Null, 'بدون ضمان',
           IIf(s.WarrantyUntil >= Date(), 'داخل الضمان', 'انتهى الضمان'))) AS WarrantyState, s.Notes
FROM (((ProductSerials AS s INNER JOIN Products AS p ON s.ProductID = p.ProductID)
       LEFT JOIN PurchaseInvoices AS pi ON s.PurchaseInvoiceID = pi.PurchaseInvoiceID)
      LEFT JOIN SalesInvoices AS h ON s.SalesInvoiceID = h.SalesInvoiceID)
     LEFT JOIN [@Customers] AS c ON s.CustomerID = c.CustomerID
ORDER BY p.ProductName, s.SerialNo"""),
    Query("SerialRepairQuery", "طلبات الصيانة: القطعة والعميل والضمان والحالة والتكلفة (docs/119)", """
SELECT r.RepairID, r.RepairNumber, r.ReceivedDate, s.SerialNo, p.ProductName, c.CustomerName, r.Problem,
       IIf(r.InWarranty <> 0, 'داخل الضمان', 'خارج الضمان') AS WarrantyText, r.Status,
       IIf(r.Status = 'OPEN', 'مفتوح', IIf(r.Status = 'DONE', 'تم الإصلاح', 'سُلِّم للعميل')) AS StatusName,
       r.Result, r.Cost, r.DoneDate, r.DeliveredDate, r.SerialID
FROM ((SerialRepairs AS r INNER JOIN ProductSerials AS s ON r.SerialID = s.SerialID)
      INNER JOIN Products AS p ON s.ProductID = p.ProductID)
     LEFT JOIN [@Customers] AS c ON s.CustomerID = c.CustomerID
ORDER BY r.ReceivedDate DESC, r.RepairID DESC"""),

    # ============================================================= SIZES AND COLOURS (docs/120)
    Query("VariantStockQuery", "أرصدة المقاسات والألوان لكل موديل وسعرها (docs/120)", """
SELECT m.ProductID AS ModelID, m.ProductCode AS ModelCode, m.ProductName AS ModelName, p.ProductID, p.ProductCode,
       p.ProductName, p.VariantSize, p.VariantColor, p.CurrentQuantity, p.SellingPrice, p.IsActive
FROM Products AS p INNER JOIN Products AS m ON p.ParentProductID = m.ProductID
ORDER BY m.ProductName, p.VariantSize, p.VariantColor"""),

    # ============================================================= BATCHES AND EXPIRY (docs/121)
    Query("qryBatchBalance", "رصيد كل تشغيلة = مجموع حركاتها (docs/121)", """
SELECT BatchID, Sum(Quantity) AS BatchQty
FROM BatchMoves
GROUP BY BatchID"""),
    Query("qryBatchState", "التشغيلات برصيدها والأيام الباقية حتى الانتهاء وأيام تنبيه الصنف (docs/121)", """
SELECT b.BatchID, b.ProductID, b.WarehouseID, b.BatchNo, b.ExpiryDate, b.ProductionDate, b.ReceivedDate,
       b.PurchaseInvoiceID, b.Notes, Nz(bb.BatchQty, 0) AS Remaining, DateDiff('d', Date(), b.ExpiryDate) AS DaysLeft,
       p.ExpiryAlertDays AS AlertDays
FROM (ProductBatches AS b INNER JOIN Products AS p ON b.ProductID = p.ProductID)
     LEFT JOIN qryBatchBalance AS bb ON b.BatchID = bb.BatchID"""),
    Query("BatchListQuery", "التشغيلات: الصنف والمخزن والرصيد وتاريخ الانتهاء وحالته (docs/121)", """
SELECT s.BatchID, s.ProductID, p.ProductCode, p.ProductName, s.WarehouseID, w.WarehouseName, s.BatchNo, s.ExpiryDate,
       s.ProductionDate, s.ReceivedDate, pi.InvoiceNumber AS PurchaseNumber, s.Remaining, s.DaysLeft, s.AlertDays,
       IIf(s.Remaining <= 0, 'EMPTY', IIf(s.DaysLeft < 0, 'EXPIRED', IIf(s.DaysLeft <= s.AlertDays, 'NEAR', 'OK')))
           AS ExpiryState,
       IIf(s.Remaining <= 0, 'نفدت', IIf(s.DaysLeft < 0, 'منتهية', IIf(s.DaysLeft <= s.AlertDays, 'قرب الانتهاء', 'سارية')))
           AS StateName, s.Notes
FROM ((qryBatchState AS s INNER JOIN Products AS p ON s.ProductID = p.ProductID)
      INNER JOIN [@Warehouses] AS w ON s.WarehouseID = w.WarehouseID)
     LEFT JOIN PurchaseInvoices AS pi ON s.PurchaseInvoiceID = pi.PurchaseInvoiceID
ORDER BY p.ProductName, s.ExpiryDate, s.BatchID"""),
    Query("BatchStockQuery", "التشغيلات التي لها رصيد، الأقرب انتهاءً أولًا لكل صنف (docs/121)", """
SELECT q.BatchID, q.ProductID, q.ProductCode, q.ProductName, q.WarehouseID, q.WarehouseName, q.BatchNo, q.ExpiryDate,
       q.ReceivedDate, q.PurchaseNumber, q.Remaining, q.DaysLeft, q.ExpiryState, q.StateName
FROM BatchListQuery AS q
WHERE q.Remaining > 0
ORDER BY q.ProductName, q.ExpiryDate, q.BatchID"""),
    Query("NearExpiryQuery", "تشغيلات برصيد انتهت أو تنتهي خلال أيام التنبيه، الأقرب انتهاءً أولًا (docs/121)", """
SELECT s.BatchID, s.ProductID, p.ProductCode, p.ProductName, s.WarehouseID, w.WarehouseName, s.BatchNo, s.ExpiryDate,
       s.Remaining, s.DaysLeft, IIf(s.DaysLeft < 0, 'منتهية', 'قرب الانتهاء') AS StateName,
       s.Remaining * p.AverageCost AS StockValue
FROM (qryBatchState AS s INNER JOIN Products AS p ON s.ProductID = p.ProductID)
     INNER JOIN [@Warehouses] AS w ON s.WarehouseID = w.WarehouseID
WHERE s.Remaining > 0 AND s.DaysLeft <= s.AlertDays
ORDER BY s.ExpiryDate, p.ProductName, s.BatchNo"""),
    Query("qryBatchFirstReceived", "أول استلام لتشغيلات كل صنف في كل مخزن: البيع قبله لا يؤخذ من تشغيلة (docs/121)", """
SELECT ProductID, WarehouseID, Min(ReceivedDate) AS FirstReceived
FROM ProductBatches
GROUP BY ProductID, WarehouseID"""),
    Query("qryBatchSaleTaken", "ما أخذه كل سطر بيع من التشغيلات (docs/121)", """
SELECT SalesDetailID, 0 - Sum(Quantity) AS Taken
FROM BatchMoves
WHERE MoveType = 'SALE'
GROUP BY SalesDetailID"""),
    Query("qryBatchSaleLines", "أسطر بيع الأصناف المتتبعة بالتشغيلة منذ أول استلام في مخزن الفاتورة: القطع وما أُخذ (docs/121)", """
SELECT d.SalesDetailID, d.SalesInvoiceID, d.ProductID, h.WarehouseID, h.InvoiceDate, d.Quantity * d.UnitFactor AS Pieces,
       Nz(t.Taken, 0) AS TakenQty
FROM (((SalesInvoiceDetails AS d INNER JOIN SalesInvoices AS h ON d.SalesInvoiceID = h.SalesInvoiceID)
       INNER JOIN Products AS p ON d.ProductID = p.ProductID)
      INNER JOIN qryBatchFirstReceived AS f ON (d.ProductID = f.ProductID AND h.WarehouseID = f.WarehouseID))
     LEFT JOIN qryBatchSaleTaken AS t ON d.SalesDetailID = t.SalesDetailID
WHERE p.HasExpiry <> 0 AND h.InvoiceDate >= f.FirstReceived"""),
    Query("qryBatchReturnBack", "ما عاد للتشغيلات من كل سطر مرتجع بيع (docs/121)", """
SELECT ReturnDetailID, Sum(Quantity) AS BackQty
FROM BatchMoves
WHERE MoveType = 'RETURN'
GROUP BY ReturnDetailID"""),
    Query("BatchMoveQuery", "حركات التشغيلات بنوعها ومستندها: فاتورة البيع أو المرتجع أو سند الإتلاف (docs/121)", """
SELECT m.MoveID, m.BatchID, m.MoveDate, m.MoveType,
       IIf(m.MoveType = 'RECEIVE', 'استلام', IIf(m.MoveType = 'SALE', 'بيع', IIf(m.MoveType = 'RETURN', 'مرتجع بيع',
       IIf(m.MoveType = 'WRITE_OFF', 'إتلاف', IIf(m.MoveType = 'ADJUST', 'تسوية', 'نقل'))))) AS MoveName,
       m.Quantity, Nz(h.InvoiceNumber, Nz(sr.ReturnNumber, sd.DocNumber)) AS DocRef, m.Notes
FROM ((((BatchMoves AS m LEFT JOIN SalesInvoiceDetails AS d ON m.SalesDetailID = d.SalesDetailID)
        LEFT JOIN SalesInvoices AS h ON d.SalesInvoiceID = h.SalesInvoiceID)
       LEFT JOIN SalesReturnDetails AS r ON m.ReturnDetailID = r.ReturnDetailID)
      LEFT JOIN SalesReturns AS sr ON r.SalesReturnID = sr.SalesReturnID)
     LEFT JOIN StockDocuments AS sd ON m.StockDocumentID = sd.StockDocumentID
ORDER BY m.MoveDate DESC, m.MoveID DESC"""),
    Query("BatchesMissingQuery", "مبيعات أصناف متتبعة بالتشغيلة لم تؤخذ كل قطعها من تشغيلة سارية (docs/121)", """
SELECT l.SalesDetailID, h.InvoiceNumber, h.InvoiceDate, p.ProductCode, p.ProductName, w.WarehouseName, l.Pieces,
       l.TakenQty, l.Pieces - l.TakenQty AS MissingQty
FROM ((qryBatchSaleLines AS l INNER JOIN SalesInvoices AS h ON l.SalesInvoiceID = h.SalesInvoiceID)
      INNER JOIN Products AS p ON l.ProductID = p.ProductID)
     INNER JOIN [@Warehouses] AS w ON l.WarehouseID = w.WarehouseID
WHERE l.Pieces > l.TakenQty
ORDER BY h.InvoiceDate DESC, h.InvoiceNumber"""),

    # ============================================================= LANDED COSTS (docs/122)
    Query("qryLandedCostStock", "ما أضافته تكاليف الاستيراد لقيمة المخزون في كل مخزن: حركتا تعديل التكلفة (docs/122)", """
SELECT t.ReferenceID AS LandedCostID, t.WarehouseID, Round(Sum(t.Quantity * t.UnitCost), 2) AS StockValue
FROM InventoryTransactions AS t
WHERE t.ReferenceType = 'LANDED_COST'
GROUP BY t.ReferenceID, t.WarehouseID"""),
    Query("qryLandedCostStockTotal", "ما أضافه كل مستند تكاليف استيراد لقيمة المخزون (docs/122)", """
SELECT LandedCostID, Sum(StockValue) AS StockTotal
FROM qryLandedCostStock
GROUP BY LandedCostID"""),
    Query("LandedCostListQuery", "مستندات تكاليف الاستيراد: فاتورة الشراء ومورد الخدمة والطريقة والحالة والمبالغ (docs/122)", """
SELECT l.LandedCostID, l.CostNumber, l.CostDate, l.PurchaseInvoiceID, h.InvoiceNumber AS PurchaseNumber, l.SupplierID,
       s.SupplierName, l.SupplierInvoiceNo, l.Method, IIf(l.Method = 'QTY', 'بالكمية', 'بالقيمة') AS MethodName, l.Status,
       IIf(l.Status = 'POSTED', 'مُرحَّل', 'مسودة') AS StatusName, l.ChargesAmount, l.Tax, l.TotalAmount, l.CurrencyCode,
       l.ExchangeRate, l.ForeignAmount, l.PostedAt, l.Notes
FROM (LandedCosts AS l INNER JOIN PurchaseInvoices AS h ON l.PurchaseInvoiceID = h.PurchaseInvoiceID)
     INNER JOIN [@Suppliers] AS s ON l.SupplierID = s.SupplierID
ORDER BY l.LandedCostID DESC"""),
    Query("LandedCostChargeQuery", "بنود تكاليف الاستيراد بنوعها (docs/122)", """
SELECT c.ChargeID, c.LandedCostID, c.ChargeType,
       IIf(c.ChargeType = 'FREIGHT', 'شحن', IIf(c.ChargeType = 'CUSTOMS', 'جمارك', IIf(c.ChargeType = 'CLEARANCE', 'تخليص',
       IIf(c.ChargeType = 'INSURANCE', 'تأمين', 'أخرى')))) AS ChargeTypeName, c.Description, c.ForeignAmount, c.Amount
FROM LandedCostCharges AS c
ORDER BY c.ChargeID"""),
    Query("LandedCostLineQuery", "توزيع تكاليف الاستيراد على أصناف فاتورة الشراء: النصيب ونصيب القطعة وأثره على متوسط التكلفة (docs/122)", """
SELECT x.LineID, x.LandedCostID, x.LineNumber, p.ProductCode, p.ProductName, x.Pieces, x.LineValue, x.Allocated,
       IIf(x.Pieces > 0, Round(x.Allocated / x.Pieces, 4), 0) AS PerPiece, x.OnHandQty, x.StockPart, x.CostPart,
       x.AvgBefore, x.AvgAfter
FROM LandedCostLines AS x INNER JOIN Products AS p ON x.ProductID = p.ProductID
ORDER BY x.LandedCostID, x.LineNumber"""),
    Query("LandedCostReportQuery", "تكاليف الاستيراد المرحَّلة خلال فترة مع فاتورة الشراء ومورد الخدمة (docs/122)", f"""
SELECT q.LandedCostID, q.CostNumber, q.CostDate, q.PurchaseNumber, q.SupplierID, q.SupplierName, q.SupplierInvoiceNo,
       q.MethodName, q.ChargesAmount, q.Tax, q.TotalAmount, q.CurrencyCode
FROM LandedCostListQuery AS q
WHERE q.Status = 'POSTED' AND {period("q.CostDate")}
ORDER BY q.CostDate, q.CostNumber""", P),
    Query("LandedCostItemsQuery", "أثر تكاليف الاستيراد المرحَّلة على تكلفة كل صنف خلال فترة (docs/122)", f"""
SELECT l.LandedCostID, l.CostNumber, l.CostDate, l.SupplierID, h.InvoiceNumber AS PurchaseNumber, x.LineNumber, x.ProductCode,
       x.ProductName, x.Pieces, x.Allocated, x.PerPiece, x.StockPart, x.CostPart, x.AvgBefore, x.AvgAfter
FROM (LandedCosts AS l INNER JOIN PurchaseInvoices AS h ON l.PurchaseInvoiceID = h.PurchaseInvoiceID)
     INNER JOIN LandedCostLineQuery AS x ON l.LandedCostID = x.LandedCostID
WHERE l.Status = 'POSTED' AND {period("l.CostDate")}
ORDER BY l.CostDate, l.CostNumber, x.LineNumber""", P),

    # ============================================================= ASSEMBLY (docs/123)
    Query("ProductComponentQuery", "مكونات كل صنف مجمَّع: الكمية لقطعة ومتوسط تكلفة المكوّن وتكلفته التقديرية ورصيده (docs/123)", """
SELECT c.ComponentLineID, c.ProductID, p.ProductCode, p.ProductName, c.ComponentID, k.ProductCode AS ComponentCode,
       k.ProductName AS ComponentName, u.UnitName, c.Quantity, k.AverageCost, Round(c.Quantity * k.AverageCost, 2) AS EstCost,
       k.CurrentQuantity AS ComponentStock, c.Notes
FROM ((ProductComponents AS c INNER JOIN Products AS p ON c.ProductID = p.ProductID)
     INNER JOIN Products AS k ON c.ComponentID = k.ProductID)
     LEFT JOIN [@Units] AS u ON k.UnitID = u.UnitID
ORDER BY p.ProductName, c.ComponentLineID"""),
    Query("AssemblyListQuery", "أوامر التجميع: الصنف والكمية والمخزن والحالة وتكلفة المكونات وتكلفة القطعة (docs/123)", """
SELECT o.AssemblyID, o.AssemblyNumber, o.AssemblyDate, o.ProductID, p.ProductCode, p.ProductName, o.Quantity, o.WarehouseID,
       w.WarehouseName, o.Status, IIf(o.Status = 'POSTED', 'مُرحَّل', 'مسودة') AS StatusName, o.ComponentsCost, o.UnitCost,
       o.PostedAt, o.Notes
FROM (AssemblyOrders AS o INNER JOIN Products AS p ON o.ProductID = p.ProductID)
     INNER JOIN [@Warehouses] AS w ON o.WarehouseID = w.WarehouseID
ORDER BY o.AssemblyID DESC"""),
    Query("AssemblyLineQuery", "مكونات كل أمر تجميع: الكمية لقطعة والكمية المصروفة وتكلفتها (docs/123)", """
SELECT x.LineID, x.AssemblyID, x.LineNumber, x.ComponentID, k.ProductCode AS ComponentCode, k.ProductName AS ComponentName,
       x.QtyPer, x.Quantity, x.UnitCost, x.LineCost
FROM AssemblyLines AS x INNER JOIN Products AS k ON x.ComponentID = k.ProductID
ORDER BY x.AssemblyID, x.LineNumber"""),
    Query("AssemblyReportQuery", "أوامر التجميع المرحَّلة خلال فترة: الصنف والكمية وتكلفة المكونات وتكلفة القطعة (docs/123)", f"""
SELECT q.AssemblyID, q.AssemblyNumber, q.AssemblyDate, q.ProductID, q.ProductCode, q.ProductName, q.Quantity, q.WarehouseID,
       q.WarehouseName, q.ComponentsCost, q.UnitCost
FROM AssemblyListQuery AS q
WHERE q.Status = 'POSTED' AND {period("q.AssemblyDate")}
ORDER BY q.AssemblyDate, q.AssemblyNumber""", P),

    # ============================================================= HUMAN RESOURCES (docs/124)
    Query("qryEmployeeDocState", "وثائق الموظفين بنوعها والأيام الباقية حتى الانتهاء وحالتها بأيام التنبيه في الإعدادات (docs/124)", """
SELECT d.DocumentID, d.EmployeeID, d.DocType,
       IIf(d.DocType = 'IQAMA', 'إقامة', IIf(d.DocType = 'NATIONAL_ID', 'هوية وطنية', IIf(d.DocType = 'PASSPORT', 'جواز سفر',
       IIf(d.DocType = 'WORK_PERMIT', 'رخصة عمل', IIf(d.DocType = 'HEALTH_CARD', 'شهادة صحية',
       IIf(d.DocType = 'DRIVING', 'رخصة قيادة', 'وثيقة أخرى')))))) AS DocTypeName,
       d.DocNumber, d.IssueDate, d.ExpiryDate, d.IssuePlace, d.Notes, DateDiff('d', Date(), d.ExpiryDate) AS DaysLeft,
       IIf(d.ExpiryDate Is Null, 'NONE', IIf(DateDiff('d', Date(), d.ExpiryDate) < 0, 'EXPIRED',
           IIf(DateDiff('d', Date(), d.ExpiryDate) <= st.HrAlertDays, 'NEAR', 'OK'))) AS ExpiryState,
       IIf(d.ExpiryDate Is Null, 'بلا انتهاء', IIf(DateDiff('d', Date(), d.ExpiryDate) < 0, 'منتهية',
           IIf(DateDiff('d', Date(), d.ExpiryDate) <= st.HrAlertDays, 'قرب الانتهاء', 'سارية'))) AS StateName
FROM EmployeeDocuments AS d, Settings AS st
WHERE st.SettingID = 1"""),
    Query("EmployeeDocQuery", "وثائق الموظفين: الموظف والنوع والرقم والإصدار والانتهاء وحالتها (docs/124)", """
SELECT s.DocumentID, s.EmployeeID, e.EmployeeName, e.IsActive, s.DocType, s.DocTypeName, s.DocNumber, s.IssueDate,
       s.ExpiryDate, s.IssuePlace, s.DaysLeft, s.ExpiryState, s.StateName, s.Notes
FROM qryEmployeeDocState AS s INNER JOIN Employees AS e ON s.EmployeeID = e.EmployeeID
ORDER BY e.EmployeeName, s.ExpiryDate"""),
    Query("ContractListQuery", "عقود الموظفين: النوع والمدة وفترة التجربة والراتب والحالة والأيام الباقية (docs/124)", """
SELECT c.ContractID, c.ContractNumber, c.EmployeeID, e.EmployeeName, e.IsActive, c.ContractType,
       IIf(c.ContractType = 'FIXED', 'محدد المدة', 'غير محدد المدة') AS ContractTypeName, c.StartDate, c.EndDate,
       c.ProbationDays, DateAdd('d', c.ProbationDays, c.StartDate) AS ProbationEnd, c.JobTitle, c.BasicSalary,
       c.HousingAllowance, c.TransportAllowance, c.OtherAllowance,
       c.BasicSalary + c.HousingAllowance + c.TransportAllowance + c.OtherAllowance AS TotalSalary, c.Status,
       IIf(c.Status = 'ACTIVE', 'ساري', IIf(c.Status = 'ENDED', 'منتهٍ', 'مسودة')) AS StatusName,
       DateDiff('d', Date(), c.EndDate) AS DaysLeft, c.ActivatedAt, c.EndedOn, c.EndReason, c.Notes
FROM EmployeeContracts AS c INNER JOIN Employees AS e ON c.EmployeeID = e.EmployeeID
ORDER BY c.ContractID DESC"""),
    Query("HrExpiringQuery", "الوثائق والعقود المنتهية أو التي تنتهي خلال أيام التنبيه، ونهاية فترة التجربة، للموظفين النشطين (docs/124)", """
SELECT d.EmployeeID, e.EmployeeName, 'DOC' AS ItemKind, 'وثيقة' AS KindName, d.DocTypeName AS ItemName,
       d.DocNumber AS ItemNumber, d.ExpiryDate AS DueDate, d.DaysLeft,
       IIf(d.DaysLeft < 0, 'منتهية', 'قرب الانتهاء') AS DueState
FROM qryEmployeeDocState AS d INNER JOIN Employees AS e ON d.EmployeeID = e.EmployeeID
WHERE e.IsActive <> 0 AND d.ExpiryState In ('EXPIRED', 'NEAR')
UNION ALL
SELECT c.EmployeeID, c.EmployeeName, 'CONTRACT', 'عقد', c.ContractTypeName, c.ContractNumber, c.EndDate, c.DaysLeft,
       IIf(c.DaysLeft < 0, 'منتهية', 'قرب الانتهاء')
FROM ContractListQuery AS c, Settings AS st
WHERE st.SettingID = 1 AND c.IsActive <> 0 AND c.Status = 'ACTIVE' AND c.EndDate Is Not Null AND c.DaysLeft <= st.HrAlertDays
UNION ALL
SELECT c.EmployeeID, c.EmployeeName, 'PROBATION', 'نهاية فترة التجربة', c.ContractTypeName, c.ContractNumber, c.ProbationEnd,
       DateDiff('d', Date(), c.ProbationEnd), 'قرب الانتهاء'
FROM ContractListQuery AS c, Settings AS st
WHERE st.SettingID = 1 AND c.IsActive <> 0 AND c.Status = 'ACTIVE' AND c.ProbationDays > 0
  AND DateDiff('d', Date(), c.ProbationEnd) >= 0 AND DateDiff('d', Date(), c.ProbationEnd) <= st.HrAlertDays
ORDER BY DueDate, EmployeeName"""),
    Query("AttendanceListQuery", "الحضور والانصراف: يوم كل موظف وحالته ووقتاه ودقائق العمل والتأخير والانصراف المبكر والإضافي (docs/124)", """
SELECT a.AttendanceID, a.EmployeeID, e.EmployeeName, a.WorkDate, a.Status,
       IIf(a.Status = 'PRESENT', 'حاضر', IIf(a.Status = 'ABSENT', 'غائب', 'إجازة')) AS StatusName, a.CheckIn, a.CheckOut,
       a.WorkedMinutes, a.LateMinutes, a.EarlyMinutes, a.OvertimeMinutes, a.Source,
       IIf(a.Source = 'SELF', 'الموظف', 'الموارد البشرية') AS SourceName, a.Notes
FROM Attendance AS a INNER JOIN Employees AS e ON a.EmployeeID = e.EmployeeID
ORDER BY a.WorkDate DESC, e.EmployeeName"""),
    Query("AttendanceSummaryQuery", "ملخص الحضور لكل موظف خلال فترة: أيام الحضور والغياب والإجازة ودقائق التأخير والإضافي وساعات العمل (docs/124)", f"""
SELECT a.EmployeeID, e.EmployeeName, Sum(IIf(a.Status = 'PRESENT', 1, 0)) AS DaysPresent,
       Sum(IIf(a.Status = 'ABSENT', 1, 0)) AS DaysAbsent, Sum(IIf(a.Status = 'LEAVE', 1, 0)) AS DaysLeave,
       Sum(a.LateMinutes) AS TotalLate, Sum(a.EarlyMinutes) AS TotalEarly, Sum(a.OvertimeMinutes) AS TotalOvertime,
       Round(Sum(a.WorkedMinutes) / 60, 2) AS WorkedHours
FROM Attendance AS a INNER JOIN Employees AS e ON a.EmployeeID = e.EmployeeID
WHERE {period("a.WorkDate")}
GROUP BY a.EmployeeID, e.EmployeeName
ORDER BY e.EmployeeName""", P),

    # ============================================================= APPROVAL WORKFLOW (docs/125)
    Query("ApprovalRuleQuery", "مستويات الاعتماد: النوع والمستوى وحد المبلغ ودور المعتمِد (docs/125)", """
SELECT a.RuleID, a.DocType,
       IIf(a.DocType = 'PURCHASE_ORDER', 'أمر شراء', IIf(a.DocType = 'DISCOUNT', 'خصم', 'مصروف')) AS DocTypeName,
       a.LevelNo, a.MinAmount, a.RoleID, ro.RoleName, a.IsActive, a.Notes
FROM ApprovalRules AS a INNER JOIN [@Roles] AS ro ON a.RoleID = ro.RoleID
ORDER BY a.DocType, a.LevelNo"""),
    Query("ApprovalListQuery", "طلبات الاعتماد: النوع والمستند والمبلغ وصاحب الطلب والحالة والدور الذي ينتظر قراره (docs/125)", """
SELECT r.RequestID, r.RequestNumber, r.DocType,
       IIf(r.DocType = 'PURCHASE_ORDER', 'أمر شراء', IIf(r.DocType = 'DISCOUNT', 'خصم', 'مصروف')) AS DocTypeName,
       r.DocID, r.DocNumber, r.Amount, r.DiscountPercent, r.CustomerID, r.ExpenseTypeID, r.Description, r.Status,
       IIf(r.Status = 'PENDING', 'معلّق', IIf(r.Status = 'APPROVED', 'معتمد', IIf(r.Status = 'REJECTED', 'مرفوض',
           IIf(r.Status = 'CANCELLED', 'ملغى', 'مستعمل')))) AS StatusName,
       r.CurrentLevel, r.LevelCount, r.RequestedBy, e.EmployeeName AS RequesterName, r.RequestedAt, r.DecidedAt,
       r.UsedDocNumber, r.UsedAt, s.RoleID AS WaitingRoleID, ro.RoleName AS WaitingRoleName
FROM ((ApprovalRequests AS r INNER JOIN Employees AS e ON r.RequestedBy = e.EmployeeID)
     LEFT JOIN ApprovalSteps AS s ON (r.RequestID = s.RequestID AND r.CurrentLevel = s.LevelNo))
     LEFT JOIN [@Roles] AS ro ON s.RoleID = ro.RoleID
ORDER BY r.RequestID DESC"""),
    Query("ApprovalStepQuery", "مستويات كل طلب اعتماد: الدور والقرار ومن قرره ومتى والتعليق (docs/125)", """
SELECT s.StepID, s.RequestID, s.LevelNo, s.RoleID, ro.RoleName, s.Decision,
       IIf(s.Decision = 'APPROVED', 'معتمد', IIf(s.Decision = 'REJECTED', 'مرفوض', 'معلّق')) AS DecisionName,
       s.DecidedBy, e.EmployeeName AS DeciderName, s.DecidedAt, s.Comment
FROM (ApprovalSteps AS s INNER JOIN [@Roles] AS ro ON s.RoleID = ro.RoleID)
     LEFT JOIN Employees AS e ON s.DecidedBy = e.EmployeeID
ORDER BY s.RequestID, s.LevelNo"""),
    Query("ApprovalReportQuery", "طلبات الاعتماد خلال فترة: النوع والمستند والمبلغ وصاحب الطلب والحالة وأين استُعمل (docs/125)", f"""
SELECT q.RequestID, q.RequestNumber, q.DocType, q.DocTypeName, q.DocNumber, q.Amount, q.DiscountPercent, q.Description,
       q.Status, q.StatusName, q.RequesterName, q.RequestedAt, q.DecidedAt, q.WaitingRoleName, q.UsedDocNumber
FROM ApprovalListQuery AS q
WHERE {period("q.RequestedAt")}
ORDER BY q.RequestedAt, q.RequestNumber""", P),

    # ============================================================= ATTACHMENTS (docs/126)
    Query("AttachmentListQuery", "المرفقات: نوع المستند ورقمه أو اسم صاحبه، واسم الملف وحجمه ووصفه ومن أضافه ومتى، بلا محتوى الملف (docs/126)", f"""
SELECT a.AttachmentID, a.DocType, {attachment_kind_name("a.DocType")} AS DocTypeName, a.DocID,
       IIf(a.DocType = 'CUSTOMER', c.CustomerName, IIf(a.DocType = 'SUPPLIER', s.SupplierName,
           IIf(a.DocType = 'EMPLOYEE', w.EmployeeName, a.DocNumber))) AS DocLabel,
       a.FileName, a.FileExt, a.FileSize, CCur(a.FileSize) / 1024 AS SizeKB, a.Description, a.CreatedBy, e.EmployeeName AS CreatorName,
       a.CreatedAt
FROM (((Attachments AS a INNER JOIN Employees AS e ON a.CreatedBy = e.EmployeeID)
     LEFT JOIN [@Customers] AS c ON a.DocID = c.CustomerID)
     LEFT JOIN [@Suppliers] AS s ON a.DocID = s.SupplierID)
     LEFT JOIN Employees AS w ON a.DocID = w.EmployeeID
ORDER BY a.AttachmentID DESC"""),
    Query("AttachmentReportQuery", "المرفقات المضافة خلال فترة: نوع المستند ورقمه واسم الملف وحجمه ومن أضافه ومتى (docs/126)", f"""
SELECT q.AttachmentID, q.DocType, q.DocTypeName, q.DocLabel, q.FileName, q.FileExt, q.SizeKB, q.Description, q.CreatorName,
       q.CreatedAt
FROM AttachmentListQuery AS q
WHERE {period("q.CreatedAt")}
ORDER BY q.CreatedAt, q.AttachmentID""", P),

    # ============================================================= MESSAGES (docs/127)
    Query("MessageListQuery", "رسائل العملاء: النوع والقناة والعميل والجوال والمستند والنص والحالة ومن أضافها وأرسلها (docs/127)", f"""
SELECT m.MessageID, m.MessageKind, {message_name("m.MessageKind", MR.KINDS)} AS KindName, m.Channel,
       {message_name("m.Channel", MR.CHANNELS)} AS ChannelName, m.CustomerID, c.CustomerName, m.DocID, m.DocNumber, m.Phone,
       m.MessageText, m.Status, {message_name("m.Status", MR.STATUSES)} AS StatusName, m.Attempts, m.LastError,
       m.CreatedBy, e.EmployeeName AS CreatorName, m.CreatedAt, m.SentAt
FROM (Messages AS m INNER JOIN [@Customers] AS c ON m.CustomerID = c.CustomerID)
     INNER JOIN Employees AS e ON m.CreatedBy = e.EmployeeID
ORDER BY m.MessageID DESC"""),
    Query("MessageReportQuery", "رسائل العملاء المضافة خلال فترة: النوع والقناة والعميل والجوال والمستند والحالة ووقت الإرسال (docs/127)", f"""
SELECT q.MessageID, q.KindName, q.ChannelName, q.CustomerName, q.Phone, q.DocNumber, q.StatusName, q.Attempts, q.CreatorName,
       q.CreatedAt, q.SentAt
FROM MessageListQuery AS q
WHERE {period("q.CreatedAt")}
ORDER BY q.CreatedAt, q.MessageID""", P),

    # ============================================================= EXPENSES
    Query("ExpensesQuery", "المصروفات خلال فترة", f"""
SELECT e.ExpenseID, e.ExpenseNumber, e.ExpenseDate, t.ExpenseTypeName, e.Amount, e.Tax,
       e.TotalAmount, pm.MethodName, e.Description, em.EmployeeName, e.ExpenseTypeID
FROM ((Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID)
      INNER JOIN Employees AS em ON e.EmployeeID = em.EmployeeID)
     LEFT JOIN [@PaymentMethods] AS pm ON e.PaymentMethodID = pm.PaymentMethodID
WHERE {period("e.ExpenseDate")}
ORDER BY e.ExpenseDate""", P),

    Query("ExpensesByTypeQuery", "المصروفات مجمّعة حسب النوع خلال فترة", f"""
SELECT t.ExpenseTypeName, Count(*) AS ExpenseCount, Sum(e.Amount) AS AmountExVAT,
       Sum(e.Tax) AS InputVAT, Sum(e.TotalAmount) AS AmountTotal
FROM Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID
WHERE {period("e.ExpenseDate")}
GROUP BY t.ExpenseTypeName
ORDER BY Sum(e.TotalAmount) DESC""", P),

    # =============================================================== PROFIT
    Query("qryProfitSales", "صافي المبيعات وتكلفتها خلال الفترة", f"""
SELECT {nz("Sum(LineNet)")} AS PeriodNetSales, {nz("Sum(LineCost)")} AS PeriodCost
FROM qrySalesLinesInPeriod""", P),

    Query("qryProfitAdjustments", "قيمة فروقات المخزون (جرد، إضافة، خصم) خلال الفترة", f"""
SELECT {nz("Sum(t.Quantity * t.UnitCost)")} AS PeriodAdjustments
FROM InventoryTransactions AS t INNER JOIN TransactionTypes AS tt
     ON t.TransactionTypeID = tt.TransactionTypeID
WHERE tt.TypeCode IN ('STOCK_IN', 'STOCK_OUT', 'ADJUSTMENT') AND {period("t.TransactionDate")}""", P),

    Query("qryProfitExpenses", "المصروفات (بدون ضريبة) خلال الفترة", f"""
SELECT {nz("Sum(Amount)")} AS PeriodExpenses
FROM Expenses
WHERE {period("ExpenseDate")}""", P),

    Query("ProfitQuery", "الأرباح: صافي المبيعات − التكلفة = مجمل الربح؛ ثم ± فروقات المخزون − المصروفات = صافي الربح", """
SELECT QDate('PeriodStart') AS PeriodFrom, DateAdd('d', -1, QDate('PeriodEnd')) AS PeriodTo,
       s.PeriodNetSales AS NetSales, s.PeriodCost AS CostOfSales,
       s.PeriodNetSales - s.PeriodCost AS GrossProfit,
       a.PeriodAdjustments AS InventoryAdjustments, x.PeriodExpenses AS TotalExpenses,
       s.PeriodNetSales - s.PeriodCost + a.PeriodAdjustments - x.PeriodExpenses AS NetProfit
FROM qryProfitSales AS s, qryProfitAdjustments AS a, qryProfitExpenses AS x""", P),

    # ================================================================== VAT
    Query("qryVatOutput", "ضريبة المخرجات (المبيعات ناقص المرتجعات)", f"""
SELECT {nz("Sum(LineNet)")} AS TaxableSales, {nz("Sum(LineVAT)")} AS OutputVAT
FROM qrySalesLinesInPeriod""", P),

    Query("qryVatInputPurchases", "ضريبة المدخلات من المشتريات (ناقص المرتجعات)", f"""
SELECT {nz("Sum(NetAmount)")} AS TaxablePurchases, {nz("Sum(VATAmount)")} AS PurchaseVAT
FROM qryPurchaseDocuments
WHERE {period("DocDate")}""", P),

    Query("qryVatInputExpenses", "ضريبة المدخلات من المصروفات", f"""
SELECT {nz("Sum(Tax)")} AS ExpenseVAT
FROM Expenses
WHERE {period("ExpenseDate")}""", P),

    Query("VatSummaryQuery", "ملخص ضريبة القيمة المضافة للفترة (للإقرار الضريبي)", """
SELECT QDate('PeriodStart') AS PeriodFrom, DateAdd('d', -1, QDate('PeriodEnd')) AS PeriodTo,
       o.TaxableSales, o.OutputVAT, p.TaxablePurchases, p.PurchaseVAT, e.ExpenseVAT,
       p.PurchaseVAT + e.ExpenseVAT AS InputVAT,
       o.OutputVAT - p.PurchaseVAT - e.ExpenseVAT AS NetVATDue
FROM qryVatOutput AS o, qryVatInputPurchases AS p, qryVatInputExpenses AS e""", P),

    # the VAT return (modVat, frmVatReturn): the lines of every taxable document by side
    # (S sales, P purchases and expenses) and category (S standard, Z zero rate, E exempt)
    Query("qryVatReturnLines", "أسطر الإقرار الضريبي: المبيعات والمشتريات والمصروفات بفئتها الضريبية", _vat_lines()),
    Query("qryVatReturnTotals", "خانات الإقرار الضريبي للفترة محسوبة من المستندات (صف واحد)", _vat_totals(), P),
    Query("qryVatReturnHead", "الإقرار الضريبي المختار", """
SELECT * FROM VatReturns
WHERE VatReturnID = QLong('VatReturnID')""", ["VatReturnID"]),
    Query("VatReturnQuery", "إقرار ضريبة القيمة المضافة بخانات نموذج الهيئة (1 إلى 16)", _vat_boxes(), ["VatReturnID"]),
    Query("VatReturnQueryEG", "إقرار ضريبة القيمة المضافة المصري (نموذج 10) بنفس أرقام الإقرار", _vat_boxes(VAT_BOXES_EG),
          ["VatReturnID"]),

    # ============================================================ DASHBOARD
    # Own parameters (set by modDashboard), so the dashboard never changes the
    # period chosen in the report centre: DashDay = today, DashMonth = first day
    # of the month, DashEnd = tomorrow (exclusive).
    Query("DashboardQuery", "مؤشرات لوحة التحكم في سجل واحد (اليوم، الشهر، الأرصدة، المخزون)", f"""
SELECT (SELECT {nz("Sum(d.GrossAmount)")} FROM qrySalesDocuments AS d
        WHERE d.DocDate >= QDate('DashDay') AND d.DocDate < QDate('DashEnd')) AS TodaySales,
       (SELECT Count(*) FROM SalesInvoices AS h
        WHERE h.InvoiceDate >= QDate('DashDay') AND h.InvoiceDate < QDate('DashEnd')) AS TodayInvoices,
       (SELECT {nz("Sum(d.GrossAmount)")} FROM qrySalesDocuments AS d
        WHERE d.DocDate >= QDate('DashMonth') AND d.DocDate < QDate('DashEnd')) AS MonthSales,
       (SELECT {nz("Sum(d.VATAmount)")} FROM qrySalesDocuments AS d
        WHERE d.DocDate >= QDate('DashMonth') AND d.DocDate < QDate('DashEnd')) AS MonthVAT,
       (SELECT Count(*) FROM SalesInvoices AS h
        WHERE h.InvoiceDate >= QDate('DashMonth') AND h.InvoiceDate < QDate('DashEnd')) AS MonthInvoices,
       (SELECT {nz("Sum(e.Amount)")} FROM Expenses AS e
        WHERE e.ExpenseDate >= QDate('DashMonth') AND e.ExpenseDate < QDate('DashEnd')) AS MonthExpenses,
       (SELECT {nz("Sum(c.CurrentBalance)")} FROM Customers AS c WHERE c.CurrentBalance > 0) AS CustomerDebt,
       (SELECT Count(*) FROM Customers AS c WHERE c.CurrentBalance > 0) AS DebtorCount,
       (SELECT {nz("Sum(s.CurrentBalance)")} FROM Suppliers AS s WHERE s.CurrentBalance > 0) AS SupplierDue,
       (SELECT {nz("Sum(p.CurrentQuantity * p.AverageCost)")} FROM Products AS p
        WHERE p.IsActive <> 0 AND p.CurrentQuantity > 0) AS StockValue,
       (SELECT Count(*) FROM LowStockQuery) AS LowStockCount
FROM Settings AS st
WHERE st.SettingID = 1""", ["DashDay", "DashMonth", "DashEnd"]),

    # ======================================================= SALES REPS (modSalesReps)
    # each operation of a sales rep: net sales before VAT and what was collected (cash part of
    # the invoices, minus refunds, plus the customer payments)
    Query("qryRepDocs", "عمليات المندوبين: صافي المبيعات بدون الضريبة والتحصيل", """
SELECT h.SalesRepID, h.InvoiceDate AS DocDate, h.TaxableAmount AS NetSales, h.PaidAmount AS Collected
FROM SalesInvoices AS h
WHERE h.SalesRepID Is Not Null
UNION ALL
SELECT r.SalesRepID, r.ReturnDate, -r.TaxableAmount, -r.RefundedAmount
FROM SalesReturns AS r
WHERE r.SalesRepID Is Not Null
UNION ALL
SELECT p.SalesRepID, p.PaymentDate, CCur(0), p.Amount
FROM CustomerPayments AS p
WHERE p.SalesRepID Is Not Null"""),
    Query("qryRepPeriodTotals", "مبيعات وتحصيل كل مندوب في الفترة", f"""
SELECT SalesRepID, Sum(NetSales) AS SumSales, Sum(Collected) AS SumCollected
FROM qryRepDocs
WHERE {period("DocDate")}
GROUP BY SalesRepID""", P),
    Query("qryRepTargetTotals", "أهداف كل مندوب في أشهر الفترة", """
SELECT SalesRepID, Sum(TargetAmount) AS SumTarget
FROM SalesRepTargets
WHERE TargetYear * 100 + TargetMonth >= Year(QDate('PeriodStart')) * 100 + Month(QDate('PeriodStart'))
  AND TargetYear * 100 + TargetMonth <= Year(DateAdd('d', -1, QDate('PeriodEnd'))) * 100
                                        + Month(DateAdd('d', -1, QDate('PeriodEnd')))
GROUP BY SalesRepID""", P),
    Query("qryRepCommissionPaid", "ما صُرف لكل مندوب من عمولاته (سندات صرف النقدية)", """
SELECT SalesRepID, Sum(Amount) AS SumPaid
FROM CashVouchers
WHERE Category = 'COMMISSION' AND SalesRepID Is Not Null
GROUP BY SalesRepID"""),
    Query("qryRepCommissionPosted", "العمولات المرحَّلة لكل مندوب", """
SELECT l.SalesRepID, Sum(l.Commission) AS SumPosted
FROM CommissionLines AS l INNER JOIN CommissionRuns AS r ON l.CommissionRunID = r.CommissionRunID
WHERE r.Status = 'POSTED'
GROUP BY l.SalesRepID"""),
    Query("RepPerformanceQuery", "أداء المندوبين في الفترة: المبيعات والتحصيل والهدف والإنجاز والعمولة المتوقعة", f"""
SELECT s.SalesRepID, s.RepCode, s.RepName, s.Region, s.IsActive, s.CommissionRate, s.CommissionBase,
       {nz("t.SumSales")} AS NetSales, {nz("t.SumCollected")} AS Collections, {nz("g.SumTarget")} AS Target,
       IIf({nz("g.SumTarget")} = 0, Null, {nz("t.SumSales")} / {nz("g.SumTarget")}) AS Achievement,
       IIf(s.CommissionBase = 'COLLECTION', {nz("t.SumCollected")}, {nz("t.SumSales")}) AS BaseAmount,
       IIf(IIf(s.CommissionBase = 'COLLECTION', {nz("t.SumCollected")}, {nz("t.SumSales")}) > 0,
           Round(IIf(s.CommissionBase = 'COLLECTION', {nz("t.SumCollected")}, {nz("t.SumSales")}) * s.CommissionRate, 2),
           0) AS Commission
FROM ([@SalesReps] AS s LEFT JOIN qryRepPeriodTotals AS t ON s.SalesRepID = t.SalesRepID)
     LEFT JOIN qryRepTargetTotals AS g ON s.SalesRepID = g.SalesRepID
WHERE s.IsActive <> 0 OR {nz("t.SumSales")} <> 0 OR {nz("t.SumCollected")} <> 0""", P),
    Query("RepCustomersQuery", "عملاء كل مندوب وأرصدتهم", f"""
SELECT s.SalesRepID, s.RepName, c.CustomerID, c.CustomerName, c.Mobile, b.Balance
FROM ([@Customers] AS c INNER JOIN [@SalesReps] AS s ON c.SalesRepID = s.SalesRepID)
     INNER JOIN CustomerBalanceQuery AS b ON c.CustomerID = b.CustomerID"""),
    Query("RepCommissionBalanceQuery", "العمولات المستحقة لكل مندوب: المرحَّل والمصروف والباقي", f"""
SELECT s.SalesRepID, s.RepCode, s.RepName, {nz("p.SumPosted")} AS Posted, {nz("d.SumPaid")} AS Paid,
       {nz("p.SumPosted")} - {nz("d.SumPaid")} AS Payable
FROM ([@SalesReps] AS s LEFT JOIN qryRepCommissionPosted AS p ON s.SalesRepID = p.SalesRepID)
     LEFT JOIN qryRepCommissionPaid AS d ON s.SalesRepID = d.SalesRepID"""),
    Query("CommissionSheetQuery", "مسير العمولات المختار بأسطر المندوبين", """
SELECT r.CommissionRunID, r.RunNumber, r.RunMonth, r.Status, l.SalesRepID, l.RepName, l.NetSales, l.Collections,
       IIf(l.CommissionBase = 'COLLECTION', 'التحصيل', 'المبيعات') AS BaseName, l.BaseAmount, l.CommissionRate,
       l.Adjustment, l.Commission, l.Notes
FROM CommissionRuns AS r INNER JOIN CommissionLines AS l ON r.CommissionRunID = l.CommissionRunID
WHERE r.CommissionRunID = QLong('CommissionRunID')""", ["CommissionRunID"]),

    # Financial indicators (modIndicators): from the journal, so they agree with the financial
    # statements. IndEnd = the day after AsOf (exclusive); IndMonth / IndPrevMonth = first day of this /
    # the previous month; IndYear = AsOf - 364 (the last 365 days); Ind90 = AsOf - 89 (the last 90 days).
    Query("qryIndicatorLines", "أسطر القيود مع مجموعة الحساب (المستوى 2) لحساب المؤشرات المالية", """
SELECT l.AccountCode, a.Level2Code, e.EntryDate, e.SourceType, l.Debit, l.Credit
FROM (JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)
     INNER JOIN Accounts AS a ON l.AccountCode = a.AccountCode"""),

    Query("FinancialIndicatorsQuery", "المؤشرات المالية (صف واحد): هامش الربح، دوران المخزون، فترة التحصيل، السيولة", f"""
SELECT {nz("Sum(IIf(i.Level2Code = 41 AND i.EntryDate >= QDate('IndMonth') AND i.EntryDate < QDate('IndEnd') AND i.SourceType <> 'YEAR_CLOSE', i.Credit - i.Debit, 0))")} AS MonthSales,
       {nz("Sum(IIf(i.Level2Code = 51 AND i.EntryDate >= QDate('IndMonth') AND i.EntryDate < QDate('IndEnd') AND i.SourceType <> 'YEAR_CLOSE', i.Debit - i.Credit, 0))")} AS MonthCost,
       {nz("Sum(IIf(i.Level2Code = 41 AND i.EntryDate >= QDate('IndPrevMonth') AND i.EntryDate < QDate('IndMonth') AND i.SourceType <> 'YEAR_CLOSE', i.Credit - i.Debit, 0))")} AS PrevSales,
       {nz("Sum(IIf(i.Level2Code = 51 AND i.EntryDate >= QDate('IndPrevMonth') AND i.EntryDate < QDate('IndMonth') AND i.SourceType <> 'YEAR_CLOSE', i.Debit - i.Credit, 0))")} AS PrevCost,
       {nz("Sum(IIf(i.Level2Code = 51 AND i.EntryDate >= QDate('IndYear') AND i.EntryDate < QDate('IndEnd') AND i.SourceType <> 'YEAR_CLOSE', i.Debit - i.Credit, 0))")} AS YearCost,
       {nz("Sum(IIf((i.AccountCode = 1400 OR i.AccountCode BETWEEN 140001 AND 149999) AND i.EntryDate < QDate('IndYear'), i.Debit - i.Credit, 0))")} AS StockStart,
       {nz("Sum(IIf((i.AccountCode = 1400 OR i.AccountCode BETWEEN 140001 AND 149999) AND i.EntryDate < QDate('IndEnd'), i.Debit - i.Credit, 0))")} AS StockEnd,
       {nz("Sum(IIf(i.AccountCode = 1300 AND i.EntryDate < QDate('IndEnd'), i.Debit - i.Credit, 0))")} AS Receivables,
       {nz("Sum(IIf(i.AccountCode = 1300 AND i.SourceType = 'SALE' AND i.EntryDate >= QDate('Ind90') AND i.EntryDate < QDate('IndEnd'), i.Debit, 0))")} AS CreditSales,
       {nz("Sum(IIf(i.Level2Code = 11 AND i.EntryDate < QDate('IndEnd'), i.Debit - i.Credit, 0))")} AS CurrentAssets,
       {nz("Sum(IIf(i.Level2Code = 21 AND i.EntryDate < QDate('IndEnd'), i.Credit - i.Debit, 0))")} AS CurrentLiabilities
FROM qryIndicatorLines AS i""", ["IndEnd", "IndMonth", "IndPrevMonth", "IndYear", "Ind90"]),

    Query("qryDashboardTopProducts", "صافي الكمية المباعة لكل منتج منذ بداية الشهر (لوحة التحكم)", """
SELECT l.ProductID, p.ProductName, Sum(l.SignedQty) AS NetQty, Sum(l.LineGross) AS NetSales
FROM qrySalesLineItems AS l INNER JOIN Products AS p ON l.ProductID = p.ProductID
WHERE l.DocDate >= QDate('DashMonth') AND l.DocDate < QDate('DashEnd')
GROUP BY l.ProductID, p.ProductName
HAVING Sum(l.SignedQty) > 0""", ["DashMonth", "DashEnd"]),

    # ============================================================ E-INVOICING (docs/45)
    Query("qryEInvoiceDocs", "مستندات البيع وحالة الفاتورة الإلكترونية (الفواتير والمرتجعات)", """
SELECT 'SALE' AS DocKind, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber, h.InvoiceDate AS DocDate,
       'فاتورة بيع' AS DocKindName, c.CustomerName, h.TotalAmount, h.ZatcaStatus AS EStatus,
       IIf(h.ZatcaStatus = 'PENDING', 'بانتظار الإرسال', IIf(h.ZatcaStatus = 'REPORTED', 'مُبلَّغ', IIf(h.ZatcaStatus = 'CLEARED', 'معتمد', IIf(h.ZatcaStatus = 'WARNING', 'مقبول مع تحذير', IIf(h.ZatcaStatus = 'REJECTED', 'مرفوض', IIf(h.ZatcaStatus = 'SUBMITTED', 'مُرسل', IIf(h.ZatcaStatus = 'VALID', 'صالح', IIf(h.ZatcaStatus = 'INVALID', 'غير صالح', IIf(h.ZatcaStatus = 'CANCELLED', 'ملغى', 'لا يُرسل'))))))))) AS StatusName,
       Nz(h.EInvoiceAttempts, 0) AS Attempts, h.EInvoiceError AS LastError, h.ICV, h.InvoiceSubType
FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
UNION ALL
SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, 'مرتجع بيع', c.CustomerName, r.TotalAmount,
       r.ZatcaStatus, IIf(r.ZatcaStatus = 'PENDING', 'بانتظار الإرسال', IIf(r.ZatcaStatus = 'REPORTED', 'مُبلَّغ', IIf(r.ZatcaStatus = 'CLEARED', 'معتمد', IIf(r.ZatcaStatus = 'WARNING', 'مقبول مع تحذير', IIf(r.ZatcaStatus = 'REJECTED', 'مرفوض', IIf(r.ZatcaStatus = 'SUBMITTED', 'مُرسل', IIf(r.ZatcaStatus = 'VALID', 'صالح', IIf(r.ZatcaStatus = 'INVALID', 'غير صالح', IIf(r.ZatcaStatus = 'CANCELLED', 'ملغى', 'لا يُرسل'))))))))),
       Nz(r.EInvoiceAttempts, 0), r.EInvoiceError, r.ICV, r.InvoiceSubType
FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID"""),
    # the report of the e-documents (docs/50): each document with its group, the return negative
    #   GroupNo 1 rejected / invalid, 2 waiting (pending, submitted), 3 accepted, 4 cancelled, 5 not sent
    Query("EInvoiceReportQuery", "تقرير مستندات الفاتورة الإلكترونية: الحالة ومجموعتها والمبلغ بإشارته", """
SELECT d.DocKind, d.DocID, d.DocNumber, d.DocDate, d.DocKindName, d.CustomerName, d.TotalAmount,
       IIf(d.DocKind = 'RETURN', -d.TotalAmount, d.TotalAmount) AS SignedTotal, d.EStatus, d.StatusName,
       d.Attempts, d.LastError,
       IIf(d.EStatus IN ('REJECTED', 'INVALID'), 1, IIf(d.EStatus IN ('PENDING', 'SUBMITTED'), 2,
       IIf(d.EStatus IN ('REPORTED', 'CLEARED', 'WARNING', 'VALID'), 3, IIf(d.EStatus = 'CANCELLED', 4, 5)))) AS GroupNo
FROM qryEInvoiceDocs AS d"""),

    # ============================================================ PRINTING
    Query("qrySalesDocPrint", "بيانات طباعة فواتير البيع والإشعارات الدائنة (سطر لكل صنف)", """
SELECT 'SALE' AS DocKind, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.InvoiceDate AS DocDate, '' AS OriginalNumber, h.InvoiceSubType, h.PaymentType,
       h.CustomerID, c.CustomerName, c.VATNumber AS CustomerVAT, c.City AS CustomerCity,
       c.District AS CustomerDistrict, c.StreetName AS CustomerStreet,
       c.BuildingNo AS CustomerBuilding, c.PostalCode AS CustomerPostal, e.EmployeeName,
       h.SubTotal AS DocSubTotal, h.Discount AS DocDiscount, h.TaxableAmount, h.Tax AS DocTax,
       h.TotalAmount, h.PaidAmount, h.RemainingAmount, h.AmountTendered, h.ChangeDue,
       d.LineNumber, p.ProductName, p.ProductCode, u.UnitName, v.UnitName AS LineUnit,
       d.Quantity, d.UnitPrice,
       d.Discount AS LineDiscount, d.NetAmount, d.VATRate, d.Tax AS LineTax, d.LineTotal,
       h.OrderType, h.TableNo, h.OrderName, d.LineNote
FROM (((((SalesInvoices AS h INNER JOIN SalesInvoiceDetails AS d ON h.SalesInvoiceID = d.SalesInvoiceID)
       INNER JOIN Products AS p ON d.ProductID = p.ProductID)
      INNER JOIN Units AS u ON p.UnitID = u.UnitID)
     INNER JOIN Customers AS c ON h.CustomerID = c.CustomerID)
    INNER JOIN Employees AS e ON h.EmployeeID = e.EmployeeID)
    LEFT JOIN Units AS v ON d.UnitID = v.UnitID
UNION ALL
SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, o.InvoiceNumber, r.InvoiceSubType,
       r.RefundType, r.CustomerID, c.CustomerName, c.VATNumber, c.City, c.District, c.StreetName,
       c.BuildingNo, c.PostalCode, e.EmployeeName, r.SubTotal, r.Discount, r.TaxableAmount, r.Tax,
       r.TotalAmount, r.RefundedAmount, r.TotalAmount - r.RefundedAmount, CCur(0), CCur(0),
       rd.ReturnDetailID, p.ProductName, p.ProductCode, u.UnitName, v.UnitName,
       rd.Quantity, rd.UnitPrice,
       rd.Discount, rd.NetAmount, rd.VATRate, rd.Tax, rd.LineTotal, o.OrderType, o.TableNo, o.OrderName,
       od.LineNote
FROM (((((((SalesReturns AS r INNER JOIN SalesReturnDetails AS rd ON r.SalesReturnID = rd.SalesReturnID)
        INNER JOIN SalesInvoices AS o ON r.SalesInvoiceID = o.SalesInvoiceID)
        INNER JOIN SalesInvoiceDetails AS od ON rd.SalesDetailID = od.SalesDetailID)
       INNER JOIN Products AS p ON rd.ProductID = p.ProductID)
      INNER JOIN Units AS u ON p.UnitID = u.UnitID)
     INNER JOIN Customers AS c ON r.CustomerID = c.CustomerID)
    INNER JOIN Employees AS e ON r.EmployeeID = e.EmployeeID)
    LEFT JOIN Units AS v ON rd.UnitID = v.UnitID"""),

    Query("qryPurchaseDocPrint", "بيانات طباعة فواتير الشراء ومرتجعاتها (سطر لكل صنف)", """
SELECT 'PURCHASE' AS DocKind, h.PurchaseInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.InvoiceDate AS DocDate, h.SupplierInvoiceNo, '' AS OriginalNumber, h.PaymentType,
       '' AS Reason, h.SupplierID, s.SupplierName, s.VATNumber AS SupplierVAT,
       s.Mobile AS SupplierMobile, e.EmployeeName, h.SubTotal AS DocSubTotal,
       h.Discount AS DocDiscount, h.TaxableAmount, h.Tax AS DocTax, h.TotalAmount,
       h.PaidAmount, h.RemainingAmount, d.LineNumber, p.ProductCode, p.ProductName,
       u.UnitName, v.UnitName AS LineUnit,
       d.Quantity, d.UnitCost, d.Discount AS LineDiscount, d.NetAmount, d.VATRate,
       d.Tax AS LineTax, d.LineTotal
FROM (((((PurchaseInvoices AS h INNER JOIN PurchaseInvoiceDetails AS d
         ON h.PurchaseInvoiceID = d.PurchaseInvoiceID)
       INNER JOIN Products AS p ON d.ProductID = p.ProductID)
      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)
     INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID)
    INNER JOIN Employees AS e ON h.EmployeeID = e.EmployeeID)
    LEFT JOIN [@Units] AS v ON d.UnitID = v.UnitID
UNION ALL
SELECT 'RETURN', r.PurchaseReturnID, r.ReturnNumber, r.ReturnDate, o.SupplierInvoiceNo,
       o.InvoiceNumber, r.RefundType, r.Reason, r.SupplierID, s.SupplierName, s.VATNumber,
       s.Mobile, e.EmployeeName, r.SubTotal, r.Discount, r.TaxableAmount, r.Tax, r.TotalAmount,
       r.RefundedAmount, r.TotalAmount - r.RefundedAmount, od.LineNumber, p.ProductCode,
       p.ProductName, u.UnitName, v.UnitName, rd.Quantity, rd.UnitCost, rd.Discount, rd.NetAmount,
       rd.VATRate, rd.Tax, rd.LineTotal
FROM (((((((PurchaseReturns AS r INNER JOIN PurchaseReturnDetails AS rd
           ON r.PurchaseReturnID = rd.PurchaseReturnID)
         INNER JOIN PurchaseInvoiceDetails AS od ON rd.PurchaseDetailID = od.PurchaseDetailID)
        INNER JOIN PurchaseInvoices AS o ON r.PurchaseInvoiceID = o.PurchaseInvoiceID)
       INNER JOIN Products AS p ON rd.ProductID = p.ProductID)
      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)
     INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID)
    INNER JOIN Employees AS e ON r.EmployeeID = e.EmployeeID)
    LEFT JOIN [@Units] AS v ON rd.UnitID = v.UnitID"""),

    Query("qryVoucherPrint", "بيانات طباعة سندات القبض (من العملاء) وسندات الصرف (للموردين)", """
SELECT 'RECEIPT' AS DocKind, p.PaymentID AS DocID, p.PaymentNumber AS DocNumber,
       p.PaymentDate AS DocDate, 1 AS LineNumber, c.CustomerName AS PartyName,
       c.Mobile AS PartyMobile, p.Amount, m.MethodName, p.Notes, e.EmployeeName,
       c.CurrentBalance AS PartyBalance
FROM ((CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID)
      INNER JOIN [@PaymentMethods] AS m ON p.PaymentMethodID = m.PaymentMethodID)
     INNER JOIN Employees AS e ON p.EmployeeID = e.EmployeeID
UNION ALL
SELECT 'PAYMENT', p.PaymentID, p.PaymentNumber, p.PaymentDate, 1, s.SupplierName, s.Mobile,
       p.Amount, m.MethodName, p.Notes, e.EmployeeName, s.CurrentBalance
FROM ((SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID)
      INNER JOIN [@PaymentMethods] AS m ON p.PaymentMethodID = m.PaymentMethodID)
     INNER JOIN Employees AS e ON p.EmployeeID = e.EmployeeID"""),

    # ============================================================= TREASURY
    Query("qryCashMovements", "كل حركات النقدية في الخزينة والصناديق: داخل (+) وخارج (−)", f"""
SELECT h.CashBoxID, h.InvoiceDate AS MoveDate, 'SALE' AS MoveType, 'فاتورة بيع' AS MoveTypeName,
       h.InvoiceNumber AS DocNumber, c.CustomerName AS PartyName, h.Notes AS Details,
       h.PaidAmount AS AmountIn, CCur(0) AS AmountOut, h.EmployeeID
FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
WHERE h.CashBoxID Is Not Null AND h.PaidAmount <> 0
UNION ALL
SELECT r.CashBoxID, r.ReturnDate, 'SALES_RETURN', 'مرتجع بيع (رد نقدي)', r.ReturnNumber,
       c.CustomerName, r.Reason, CCur(0), r.RefundedAmount, r.EmployeeID
FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID
WHERE r.CashBoxID Is Not Null AND r.RefundedAmount <> 0
UNION ALL
SELECT p.CashBoxID, p.PaymentDate, 'CUSTOMER_PAYMENT', 'سند قبض من عميل', p.PaymentNumber,
       c.CustomerName, p.Notes, p.Amount, CCur(0), p.EmployeeID
FROM CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID
WHERE p.CashBoxID Is Not Null
UNION ALL
SELECT h.CashBoxID, h.InvoiceDate, 'PURCHASE', 'فاتورة شراء', h.InvoiceNumber,
       s.SupplierName, h.Notes, CCur(0), h.PaidAmount, h.EmployeeID
FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE h.CashBoxID Is Not Null AND h.PaidAmount <> 0
UNION ALL
SELECT r.CashBoxID, r.ReturnDate, 'PURCHASE_RETURN', 'مرتجع شراء (استرداد نقدي)', r.ReturnNumber,
       s.SupplierName, r.Reason, r.RefundedAmount, CCur(0), r.EmployeeID
FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID
WHERE r.CashBoxID Is Not Null AND r.RefundedAmount <> 0
UNION ALL
SELECT p.CashBoxID, p.PaymentDate, 'SUPPLIER_PAYMENT', 'سند صرف لمورد', p.PaymentNumber,
       s.SupplierName, p.Notes, CCur(0), p.Amount, p.EmployeeID
FROM SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID
WHERE p.CashBoxID Is Not Null
UNION ALL
SELECT e.CashBoxID, e.ExpenseDate, 'EXPENSE', 'مصروف', e.ExpenseNumber,
       t.ExpenseTypeName, e.Description, CCur(0), e.TotalAmount, e.EmployeeID
FROM Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID
WHERE e.CashBoxID Is Not Null
UNION ALL
SELECT v.CashBoxID, v.VoucherDate, 'CASH_IN',
       IIf(v.Category = 'OWNER', 'إيداع من المالك', IIf(v.Category = 'OVERAGE', 'زيادة في الصندوق',
           'سند قبض نقدية')),
       v.VoucherNumber, v.PartyName, v.Description, v.Amount, CCur(0), v.EmployeeID
FROM CashVouchers AS v
WHERE v.VoucherType = 'IN'
UNION ALL
SELECT v.CashBoxID, v.VoucherDate, 'CASH_OUT',
       IIf(v.Category = 'OWNER', 'تسوية مع المالك', IIf(v.Category = 'EXPENSE', 'مصروف (سند صرف)',
           IIf(v.Category = 'ADVANCE', 'سلفة موظف', IIf(v.Category = 'SHORTAGE', 'عجز في الصندوق',
           'سند صرف نقدية')))),
       v.VoucherNumber, v.PartyName, v.Description, CCur(0), v.Amount, v.EmployeeID
FROM CashVouchers AS v
WHERE v.VoucherType = 'OUT'
UNION ALL
SELECT v.CashBoxID, v.VoucherDate, 'TRANSFER_OUT', 'تحويل إلى صندوق آخر', v.VoucherNumber,
       b.BoxName, v.Description, CCur(0), v.Amount, v.EmployeeID
FROM CashVouchers AS v INNER JOIN [@CashBoxes] AS b ON v.ToCashBoxID = b.CashBoxID
WHERE v.VoucherType = 'TRANSFER'
UNION ALL
SELECT v.ToCashBoxID, IIf(v.InTransit, v.ReceivedAt, v.VoucherDate), 'TRANSFER_IN', 'تحويل من صندوق آخر',
       v.VoucherNumber, b.BoxName, v.Description, v.Amount, CCur(0), v.EmployeeID
FROM CashVouchers AS v INNER JOIN [@CashBoxes] AS b ON v.CashBoxID = b.CashBoxID
WHERE v.VoucherType = 'TRANSFER' AND (v.InTransit = 0 OR v.ReceivedAt Is Not Null)
UNION ALL
SELECT t.CashBoxID, t.TxDate, 'BANK_DEPOSIT', 'إيداع في البنك', t.TxNumber, k.BankName, t.Description,
       CCur(0), t.Amount, t.EmployeeID
FROM BankTransactions AS t INNER JOIN [@Banks] AS k ON t.BankID = k.BankID
WHERE t.TxType = 'DEPOSIT'
UNION ALL
SELECT t.CashBoxID, t.TxDate, 'BANK_WITHDRAW', 'سحب من البنك', t.TxNumber, k.BankName, t.Description,
       t.Amount, CCur(0), t.EmployeeID
FROM BankTransactions AS t INNER JOIN [@Banks] AS k ON t.BankID = k.BankID
WHERE t.TxType = 'WITHDRAW'
UNION ALL
SELECT r.CashBoxID, r.PaidDate, 'PAYROLL', 'صرف الرواتب', r.RunNumber, '-', r.Notes, CCur(0), r.PaidAmount,
       r.EmployeeID
FROM PayrollRuns AS r
WHERE r.Status = 'POSTED' AND r.PaidFrom = 'CASHBOX' AND r.PaidAmount <> 0
UNION ALL
SELECT a.CashBoxID, a.PurchaseDate, 'ASSET', 'شراء أصل ثابت', a.AssetCode, a.AssetName, a.Notes,
       CCur(0), a.Cost + a.InputVAT, a.EmployeeID
FROM FixedAssets AS a
WHERE a.SourceType = 'CASHBOX'
UNION ALL
SELECT a.DisposalCashBoxID, a.DisposalDate, 'ASSET_SALE', 'بيع أصل ثابت', a.AssetCode, a.AssetName, a.Notes,
       a.DisposalProceeds + a.DisposalVAT, CCur(0), a.EmployeeID
FROM FixedAssets AS a
WHERE a.Status = 'DISPOSED' AND a.DisposalTo = 'CASHBOX' AND a.DisposalProceeds <> 0
UNION ALL
SELECT b.CashBoxID, b.OpeningDate, 'OPENING', 'رصيد افتتاحي', '-', b.BoxName, b.Notes,
       b.OpeningBalance, CCur(0), Null
FROM [@CashBoxes] AS b
WHERE b.OpeningBalance <> 0"""),

    Query("qryCashBoxTotals", "إجمالي الداخل والخارج لكل صندوق", """
SELECT CashBoxID, Sum(AmountIn) AS BoxIn, Sum(AmountOut) AS BoxOut, Max(MoveDate) AS LastMoveDate
FROM qryCashMovements
GROUP BY CashBoxID"""),

    Query("CashBoxBalanceQuery", "أرصدة الخزينة والصناديق الآن", f"""
SELECT b.CashBoxID, b.BoxName, b.BoxType,
       IIf(b.BoxType = 'MAIN', 'خزينة رئيسية', IIf(b.BoxType = 'CUSTODY', 'عهدة مندوب', 'صندوق كاشير')) AS BoxTypeName,
       b.IsActive,
       {nz("t.BoxIn")} AS TotalIn, {nz("t.BoxOut")} AS TotalOut,
       {nz("t.BoxIn")} - {nz("t.BoxOut")} AS Balance, t.LastMoveDate
FROM [@CashBoxes] AS b LEFT JOIN qryCashBoxTotals AS t ON b.CashBoxID = t.CashBoxID
ORDER BY b.BoxType DESC, b.BoxName"""),

    Query("CashStatementQuery", "حركة الخزينة / الصندوق لفترة: رصيد أول المدة ثم الحركات (0 = كل الصناديق)", f"""
SELECT 1 AS SortKey, m.MoveDate, m.MoveType, m.MoveTypeName, m.DocNumber, m.PartyName, m.Details,
       b.BoxName, m.AmountIn, m.AmountOut, m.CashBoxID
FROM qryCashMovements AS m INNER JOIN [@CashBoxes] AS b ON m.CashBoxID = b.CashBoxID
WHERE (QLong('CashBoxID') = 0 OR m.CashBoxID = QLong('CashBoxID')) AND {period("m.MoveDate")}
UNION ALL
SELECT 0, QDate('PeriodStart'), 'BALANCE_FWD', 'رصيد أول المدة', '-', Null, Null, Null,
       IIf({nz("Sum(o.AmountIn)")} - {nz("Sum(o.AmountOut)")} > 0, {nz("Sum(o.AmountIn)")} - {nz("Sum(o.AmountOut)")}, 0),
       IIf({nz("Sum(o.AmountIn)")} - {nz("Sum(o.AmountOut)")} < 0, {nz("Sum(o.AmountOut)")} - {nz("Sum(o.AmountIn)")}, 0),
       QLong('CashBoxID')
FROM qryCashMovements AS o
WHERE (QLong('CashBoxID') = 0 OR o.CashBoxID = QLong('CashBoxID')) AND o.MoveDate < QDate('PeriodStart')
ORDER BY SortKey, MoveDate""", P + ["CashBoxID"]),

    Query("qryCashDays", "مقبوضات ومدفوعات كل يوم داخل الفترة", f"""
SELECT DateValue(m.MoveDate) AS CashDay, Sum(m.AmountIn) AS Receipts, Sum(m.AmountOut) AS Payments,
       Count(*) AS MoveCount
FROM qryCashMovements AS m
WHERE (QLong('CashBoxID') = 0 OR m.CashBoxID = QLong('CashBoxID')) AND {period("m.MoveDate")}
GROUP BY DateValue(m.MoveDate)""", P + ["CashBoxID"]),

    Query("qryCashDayOpening", "رصيد أول كل يوم من أيام الحركة (كل الحركات قبل ذلك اليوم)", """
SELECT d.CashDay, Sum(x.AmountIn - x.AmountOut) AS DayOpening
FROM qryCashDays AS d, qryCashMovements AS x
WHERE (QLong('CashBoxID') = 0 OR x.CashBoxID = QLong('CashBoxID')) AND x.MoveDate < d.CashDay
GROUP BY d.CashDay""", P + ["CashBoxID"]),

    # No subqueries here: a report that totals its columns wraps its record source in a
    # GROUP BY, and Access refuses subqueries in it (error 3612).
    Query("CashDailyQuery", "حركة الخزينة اليومية: رصيد أول اليوم والمقبوضات والمدفوعات ورصيد آخر اليوم", f"""
SELECT d.CashDay, {nz("o.DayOpening")} AS OpeningBalance, d.Receipts, d.Payments,
       {nz("o.DayOpening")} + d.Receipts - d.Payments AS ClosingBalance, d.MoveCount
FROM qryCashDays AS d LEFT JOIN qryCashDayOpening AS o ON d.CashDay = o.CashDay
ORDER BY d.CashDay""", P + ["CashBoxID"]),

    # the cash day book (docs/55): one page per box and day; the day key groups the report (box * 100000 + day of the period)
    Query("qryCashBoxMoves", "حركات النقدية داخل الفترة لكل صندوق، بيومها", f"""
SELECT m.CashBoxID, DateValue(m.MoveDate) AS CashDay, m.MoveDate, m.MoveType, m.MoveTypeName, m.DocNumber,
       m.PartyName, m.Details, m.AmountIn, m.AmountOut
FROM qryCashMovements AS m
WHERE (QLong('CashBoxID') = 0 OR m.CashBoxID = QLong('CashBoxID')) AND {period("m.MoveDate")}""", P + ["CashBoxID"]),

    Query("qryCashBoxDays", "أيام الحركة لكل صندوق داخل الفترة", """
SELECT d.CashBoxID, d.CashDay
FROM qryCashBoxMoves AS d
GROUP BY d.CashBoxID, d.CashDay""", P + ["CashBoxID"]),

    Query("qryCashBoxDayOpening", "رصيد أول كل يوم لكل صندوق (كل حركاته قبل ذلك اليوم)", """
SELECT d.CashBoxID, d.CashDay, Sum(x.AmountIn - x.AmountOut) AS BoxOpening
FROM qryCashBoxDays AS d, qryCashMovements AS x
WHERE x.CashBoxID = d.CashBoxID AND x.MoveDate < d.CashDay
GROUP BY d.CashBoxID, d.CashDay""", P + ["CashBoxID"]),

    Query("qryCashBoxDayClosings", "تصفيات الكاشير لكل صندوق في كل يوم: عددها والنقدية بالعدّ والفرق", """
SELECT c.CashBoxID, DateValue(c.ClosingDate) AS CashDay, Count(*) AS DayClosings,
       Sum(c.CountedAmount) AS DayCounted, Sum(c.Difference) AS DayDifference
FROM CashClosings AS c
GROUP BY c.CashBoxID, DateValue(c.ClosingDate)"""),

    # No subqueries here either: the report totals each day in its group footer.
    Query("CashDayBookQuery", "يومية الصندوق التفصيلية: لكل صندوق ويوم رصيد أول اليوم ثم المقبوضات ثم المصروفات", f"""
SELECT m.CashBoxID * 100000 + DateDiff('d', QDate('PeriodStart'), m.CashDay) AS DayKey, m.CashBoxID, b.BoxName, m.CashDay,
       IIf(m.AmountIn > 0, 1, 2) AS SideNo, m.MoveDate, m.MoveType, m.MoveTypeName, m.DocNumber, m.PartyName,
       m.Details, m.AmountIn, m.AmountOut, {nz("o.BoxOpening")} AS DayOpening,
       Nz(k.DayClosings, 0) AS ClosingCount, {nz("k.DayCounted")} AS CountedTotal,
       {nz("k.DayDifference")} AS DifferenceTotal
FROM ((qryCashBoxMoves AS m INNER JOIN [@CashBoxes] AS b ON m.CashBoxID = b.CashBoxID)
      LEFT JOIN qryCashBoxDayOpening AS o ON (m.CashBoxID = o.CashBoxID AND m.CashDay = o.CashDay))
     LEFT JOIN qryCashBoxDayClosings AS k ON (m.CashBoxID = k.CashBoxID AND m.CashDay = k.CashDay)
ORDER BY m.CashBoxID, m.CashDay, IIf(m.AmountIn > 0, 1, 2), m.MoveDate""", P + ["CashBoxID"]),

    Query("CashClosingsQuery", "تصفيات يومية الكاشير خلال فترة (0 = كل الصناديق)", f"""
SELECT c.ClosingID, c.ClosingNumber, c.ClosingDate, b.BoxName, e.EmployeeName, c.PeriodStart,
       c.OpeningBalance, c.CashIn, c.CashOut, c.ExpectedBalance, c.CountedAmount, c.Difference,
       IIf(c.Destination = 'MAIN', 'الخزينة الرئيسية', IIf(c.Destination = 'OWNER', 'تسوية مع المالك',
           'يبقى في الصندوق')) AS DestinationName,
       t.BoxName AS ToBoxName, c.TransferAmount, c.KeptAmount, c.Notes, c.CashBoxID
FROM ((CashClosings AS c INNER JOIN [@CashBoxes] AS b ON c.CashBoxID = b.CashBoxID)
      INNER JOIN Employees AS e ON c.EmployeeID = e.EmployeeID)
     LEFT JOIN [@CashBoxes] AS t ON c.ToCashBoxID = t.CashBoxID
WHERE (QLong('CashBoxID') = 0 OR c.CashBoxID = QLong('CashBoxID')) AND {period("c.ClosingDate")}
ORDER BY c.ClosingDate""", P + ["CashBoxID"]),

    Query("qryCashClosingPrint", "بيانات طباعة تصفية الكاشير", """
SELECT c.ClosingID, c.ClosingNumber, c.ClosingDate, b.BoxName, e.EmployeeName, c.PeriodStart,
       c.OpeningBalance, c.CashIn, c.CashOut, c.ExpectedBalance, c.CountedAmount, c.Difference,
       IIf(c.Destination = 'MAIN', 'الخزينة الرئيسية', IIf(c.Destination = 'OWNER', 'تسوية مع المالك',
           'يبقى في الصندوق')) AS DestinationName,
       t.BoxName AS ToBoxName, c.TransferAmount, c.KeptAmount, c.Notes
FROM ((CashClosings AS c INNER JOIN [@CashBoxes] AS b ON c.CashBoxID = b.CashBoxID)
      INNER JOIN Employees AS e ON c.EmployeeID = e.EmployeeID)
     LEFT JOIN [@CashBoxes] AS t ON c.ToCashBoxID = t.CashBoxID"""),

    Query("qryCashVoucherPrint", "بيانات طباعة سندات قبض وصرف وتحويل النقدية", """
SELECT v.CashVoucherID AS DocID, v.VoucherNumber, v.VoucherDate, v.VoucherType,
       IIf(v.VoucherType = 'IN', 'سند قبض نقدية', IIf(v.VoucherType = 'OUT', 'سند صرف نقدية',
           'سند تحويل نقدية')) AS VoucherTitle,
       IIf(v.Category = 'OWNER', IIf(v.VoucherType = 'IN', 'إيداع من المالك', 'تسوية مع المالك'),
           IIf(v.Category = 'EXPENSE', 'مصروف', IIf(v.Category = 'ADVANCE', 'سلفة موظف',
           IIf(v.Category = 'SHORTAGE', 'عجز في الصندوق', IIf(v.Category = 'OVERAGE', 'زيادة في الصندوق',
           IIf(v.Category = 'TRANSFER', 'تحويل بين الصناديق', 'أخرى')))))) AS CategoryName,
       b.BoxName, t.BoxName AS ToBoxName, v.Amount, v.PartyName, v.Description,
       x.ExpenseTypeName, e.EmployeeName
FROM ((((CashVouchers AS v INNER JOIN [@CashBoxes] AS b ON v.CashBoxID = b.CashBoxID)
        INNER JOIN Employees AS e ON v.EmployeeID = e.EmployeeID)
       LEFT JOIN [@CashBoxes] AS t ON v.ToCashBoxID = t.CashBoxID)
      LEFT JOIN Expenses AS ex ON v.ExpenseID = ex.ExpenseID)
     LEFT JOIN [@ExpenseTypes] AS x ON ex.ExpenseTypeID = x.ExpenseTypeID"""),

    # ============================================================ JOURNAL
    Query("qrySaleCost", "تكلفة كل فاتورة بيع", """
SELECT SalesInvoiceID, Sum(Quantity * UnitCost) AS SaleCost
FROM SalesInvoiceDetails
GROUP BY SalesInvoiceID"""),

    Query("qryReturnCost", "تكلفة ما عاد للمخزون من كل مرتجع بيع", """
SELECT SalesReturnID, Sum(IIf(ReturnToStock, Quantity * UnitCost, 0)) AS ReturnCost
FROM SalesReturnDetails
GROUP BY SalesReturnID"""),

    Query("qryStockCountValue", "قيمة فروقات كل جرد مُرحّل", """
SELECT ReferenceID AS StockCountID, Max(ReferenceNumber) AS CountNumber, Max(TransactionDate) AS CountDate,
       Max(WarehouseID) AS CountWarehouse, Sum(Quantity * UnitCost) AS CountValue
FROM InventoryTransactions
WHERE ReferenceType = 'STOCK_COUNT'
GROUP BY ReferenceID"""),

    Query("qryStockTransferValue", "قيمة كل تحويل بين المخازن بتكلفة الترحيل", """
SELECT StockTransferID, Sum(CCur(Quantity * UnitCost)) AS TransferValue
FROM StockTransferLines
GROUP BY StockTransferID"""),
    Query("qryStockNoteValue", "قيمة كل إذن تسليم أو استلام بتكلفته", """
SELECT StockNoteID, Sum(Quantity * UnitCost) AS NoteValue
FROM StockNoteLines
GROUP BY StockNoteID"""),
    Query("qryInvoicedNotes", "الأذونات التي صدرت منها فواتير: فاتورة البيع أو الشراء وقيمة الإذن", """
SELECT n.StockNoteID, n.SalesInvoiceID, n.PurchaseInvoiceID, v.NoteValue
FROM StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID
WHERE n.Status = 'INVOICED'"""),
    Query("NotesNotInvoicedQuery", "أذونات التسليم والاستلام المرحّلة التي لم تصدر فواتيرها بعد", """
SELECT n.StockNoteID, n.NoteNumber, n.NoteType, n.NoteDate, n.WarehouseID, w.WarehouseName,
       IIf(n.NoteType = 'DELIVERY', c.CustomerName, s.SupplierName) AS PartyName, v.NoteValue,
       DateDiff('d', n.NoteDate, Date()) AS DaysOpen, n.Notes
FROM (((StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID)
       INNER JOIN [@Warehouses] AS w ON n.WarehouseID = w.WarehouseID)
      LEFT JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID)
     LEFT JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID
WHERE n.Status = 'POSTED'
ORDER BY n.NoteDate"""),
    Query("qryOrderLineNotes", "ما سُلِّم وما فُوتر من كل سطر طلبية: أسطر أذونات التسليم المرحّلة المرتبطة به (docs/62)", """
SELECT nl.SalesOrderLineID, Sum(nl.Quantity) AS NoteQty,
       Sum(IIf(n.Status = 'INVOICED', nl.Quantity, 0)) AS InvQty
FROM StockNoteLines AS nl INNER JOIN StockNotes AS n ON nl.StockNoteID = n.StockNoteID
WHERE n.Status <> 'DRAFT' AND nl.SalesOrderLineID Is Not Null
GROUP BY nl.SalesOrderLineID"""),
    Query("qrySalesOrderLineStatus", "كل سطر طلبية: المطلوب والمُسلَّم والمفوتر والباقي، ومخزن الطلبية وحالتها", """
SELECT l.SalesOrderLineID, l.SalesOrderID, l.ProductID, o.WarehouseID, o.CustomerID, o.Status AS OrderStatus,
       l.Quantity, l.UnitPrice, Nz(d.NoteQty, 0) AS DeliveredQty, Nz(d.InvQty, 0) AS InvoicedQty,
       IIf(l.Quantity > Nz(d.NoteQty, 0), l.Quantity - Nz(d.NoteQty, 0), 0) AS RemainingQty
FROM (SalesOrderLines AS l INNER JOIN SalesOrders AS o ON l.SalesOrderID = o.SalesOrderID)
     LEFT JOIN qryOrderLineNotes AS d ON l.SalesOrderLineID = d.SalesOrderLineID"""),
    Query("qryReservedStock", "الكمية المحجوزة لكل صنف في كل مخزن: باقي الطلبيات المعتمدة التي لم تُسلَّم", """
SELECT ProductID, WarehouseID, Sum(RemainingQty) AS ReservedQty
FROM qrySalesOrderLineStatus
WHERE OrderStatus In ('APPROVED', 'PREPARING', 'PARTIAL') AND RemainingQty > 0
GROUP BY ProductID, WarehouseID"""),
    Query("ReservedStockQuery", "الأصناف المحجوزة لطلبيات العملاء: الرصيد والمحجوز والمتاح للبيع في كل مخزن", """
SELECT r.WarehouseID, w.WarehouseName, p.ProductID, p.ProductCode, p.ProductName,
       Nz(q.StockQty, 0) AS OnHandQty, r.ReservedQty, Nz(q.StockQty, 0) - r.ReservedQty AS FreeQty
FROM ((qryReservedStock AS r INNER JOIN [@Warehouses] AS w ON r.WarehouseID = w.WarehouseID)
      INNER JOIN Products AS p ON r.ProductID = p.ProductID)
     LEFT JOIN qryWarehouseStock AS q ON (r.ProductID = q.ProductID AND r.WarehouseID = q.WarehouseID)
ORDER BY w.WarehouseName, p.ProductName"""),
    Query("PendingOrdersQuery", "أسطر طلبيات العملاء المفتوحة التي لم تُسلَّم كلها: الباقي وقيمته والتأخير عن الموعد", """
SELECT o.SalesOrderID, o.OrderNumber, o.OrderDate, o.RequiredDate, o.CustomerID, c.CustomerName, r.RepName,
       o.WarehouseID, w.WarehouseName, p.ProductCode, p.ProductName, s.Quantity, s.DeliveredQty, s.RemainingQty,
       s.RemainingQty * s.UnitPrice AS RemainingValue,
       IIf(o.Status = 'PARTIAL', 'مُسلَّمة جزئيًا', IIf(o.Status = 'PREPARING', 'قيد التجهيز', 'معتمدة')) AS StatusName,
       IIf(o.RequiredDate Is Null, 0, IIf(Date() > o.RequiredDate, DateDiff('d', o.RequiredDate, Date()), 0)) AS DaysLate
FROM ((((qrySalesOrderLineStatus AS s INNER JOIN SalesOrders AS o ON s.SalesOrderID = o.SalesOrderID)
        INNER JOIN [@Customers] AS c ON o.CustomerID = c.CustomerID)
       INNER JOIN [@Warehouses] AS w ON o.WarehouseID = w.WarehouseID)
      INNER JOIN Products AS p ON s.ProductID = p.ProductID)
     LEFT JOIN [@SalesReps] AS r ON o.SalesRepID = r.SalesRepID
WHERE o.Status In ('APPROVED', 'PREPARING', 'PARTIAL') AND s.RemainingQty > 0
ORDER BY o.OrderDate, o.OrderNumber"""),
    Query("qryPurchaseOrderLineNotes", "ما استُلم وما فُوتر من كل سطر أمر شراء: أسطر أذونات الاستلام المرحّلة المرتبطة به (docs/74)", """
SELECT nl.PurchaseOrderLineID, Sum(nl.Quantity) AS NoteQty,
       Sum(IIf(n.Status = 'INVOICED', nl.Quantity, 0)) AS InvQty
FROM StockNoteLines AS nl INNER JOIN StockNotes AS n ON nl.StockNoteID = n.StockNoteID
WHERE n.Status <> 'DRAFT' AND nl.PurchaseOrderLineID Is Not Null
GROUP BY nl.PurchaseOrderLineID"""),
    Query("qryPurchaseOrderLineStatus", "كل سطر أمر شراء: المطلوب والمستلم والمفوتر والباقي، ومخزن الأمر ومورده وحالته", """
SELECT l.PurchaseOrderLineID, l.PurchaseOrderID, l.ProductID, o.WarehouseID, o.SupplierID, o.Status AS OrderStatus,
       l.Quantity, l.UnitCost, Nz(d.NoteQty, 0) AS ReceivedQty, Nz(d.InvQty, 0) AS InvoicedQty,
       IIf(l.Quantity > Nz(d.NoteQty, 0), l.Quantity - Nz(d.NoteQty, 0), 0) AS RemainingQty
FROM (PurchaseOrderLines AS l INNER JOIN PurchaseOrders AS o ON l.PurchaseOrderID = o.PurchaseOrderID)
     LEFT JOIN qryPurchaseOrderLineNotes AS d ON l.PurchaseOrderLineID = d.PurchaseOrderLineID"""),
    Query("qryOnOrderStock", "الكمية تحت الطلب لكل صنف: باقي أوامر الشراء المعتمدة التي لم تُستلم", """
SELECT ProductID, Sum(RemainingQty) AS OpenQty
FROM qryPurchaseOrderLineStatus
WHERE OrderStatus In ('APPROVED', 'PARTIAL') AND RemainingQty > 0
GROUP BY ProductID"""),
    Query("PurchaseSuggestQuery", "اقتراح الشراء: الأصناف التي وصل رصيدها مع ما تحت الطلب إلى حد إعادة الطلب، والكمية المقترحة (docs/74)", """
SELECT p.ProductID, p.ProductCode, p.ProductName, p.SupplierID, s.SupplierName, p.CurrentQuantity,
       Nz(o.OpenQty, 0) AS OnOrderQty, p.MinimumQuantity, p.ReorderQuantity,
       IIf(p.ReorderQuantity > 0, p.ReorderQuantity,
           2 * p.MinimumQuantity - p.CurrentQuantity - Nz(o.OpenQty, 0)) AS SuggestQty,
       p.PurchasePrice,
       IIf(p.ReorderQuantity > 0, p.ReorderQuantity,
           2 * p.MinimumQuantity - p.CurrentQuantity - Nz(o.OpenQty, 0)) * p.PurchasePrice AS SuggestValue
FROM (Products AS p LEFT JOIN qryOnOrderStock AS o ON p.ProductID = o.ProductID)
     LEFT JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID
WHERE p.IsActive <> 0 AND p.TrackStock <> 0 AND p.MinimumQuantity > 0
  AND p.CurrentQuantity + Nz(o.OpenQty, 0) <= p.MinimumQuantity
ORDER BY s.SupplierName, p.ProductName"""),
    Query("PendingPurchaseOrdersQuery", "أسطر أوامر الشراء المفتوحة التي لم تُستلم كلها: الباقي وقيمته والتأخير عن الموعد", """
SELECT o.PurchaseOrderID, o.OrderNumber, o.OrderDate, o.ExpectedDate, o.SupplierID, s.SupplierName,
       o.WarehouseID, w.WarehouseName, p.ProductCode, p.ProductName, l.Quantity, l.ReceivedQty, l.RemainingQty,
       l.RemainingQty * l.UnitCost AS RemainingValue,
       IIf(o.Status = 'PARTIAL', 'مستلم جزئيًا', 'معتمد') AS StatusName,
       IIf(o.ExpectedDate Is Null, 0, IIf(Date() > o.ExpectedDate, DateDiff('d', o.ExpectedDate, Date()), 0)) AS DaysLate
FROM (((qryPurchaseOrderLineStatus AS l INNER JOIN PurchaseOrders AS o ON l.PurchaseOrderID = o.PurchaseOrderID)
       INNER JOIN [@Suppliers] AS s ON o.SupplierID = s.SupplierID)
      INNER JOIN [@Warehouses] AS w ON o.WarehouseID = w.WarehouseID)
     INNER JOIN Products AS p ON l.ProductID = p.ProductID
WHERE o.Status In ('APPROVED', 'PARTIAL') AND l.RemainingQty > 0
ORDER BY o.OrderDate, o.OrderNumber"""),
    Query("QuotationListQuery", "عروض الأسعار للعملاء: قيمتها وصلاحيتها وحالتها وما تحوّلت إليه (docs/75)", """
SELECT q.QuotationID, q.QuotationNumber, q.QuoteDate, q.ValidUntil, q.CustomerID, c.CustomerName, q.Status,
       q.TotalAmount,
       IIf(q.Status = 'DRAFT', 'مسودة', IIf(q.Status = 'ISSUED', IIf(q.ValidUntil < Date(), 'منتهي', 'صادر'),
           IIf(q.Status = 'ORDERED', 'تحوّل إلى طلبية', IIf(q.Status = 'INVOICED', 'تحوّل إلى فاتورة',
           'رفضه العميل')))) AS StatusName,
       IIf(q.Status = 'ORDERED', o.OrderNumber, IIf(q.Status = 'INVOICED', i.InvoiceNumber, '')) AS ConvertedNumber,
       IIf(q.Status = 'ORDERED' Or q.Status = 'INVOICED', 1, 0) AS IsConverted
FROM ((Quotations AS q INNER JOIN [@Customers] AS c ON q.CustomerID = c.CustomerID)
      LEFT JOIN SalesOrders AS o ON q.SalesOrderID = o.SalesOrderID)
     LEFT JOIN SalesInvoices AS i ON q.SalesInvoiceID = i.SalesInvoiceID
ORDER BY q.QuoteDate, q.QuotationNumber"""),
    Query("qryQuotationPrint", "بيانات طباعة عرض السعر (سطر لكل صنف، docs/75)", """
SELECT q.QuotationID, q.QuotationNumber, q.QuoteDate, q.ValidUntil, q.Status, q.SubTotal, q.Tax AS DocTax,
       q.TotalAmount, q.Terms, q.Notes, c.CustomerName, c.VATNumber AS CustomerVAT, c.Mobile AS CustomerMobile,
       e.EmployeeName, l.QuotationLineID, p.ProductCode, p.ProductName, u.UnitName, l.Quantity, l.UnitPrice,
       l.NetAmount, l.Tax AS LineTax, l.LineTotal
FROM ((((Quotations AS q INNER JOIN QuotationLines AS l ON q.QuotationID = l.QuotationID)
        INNER JOIN Products AS p ON l.ProductID = p.ProductID)
       INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)
      INNER JOIN [@Customers] AS c ON q.CustomerID = c.CustomerID)
     INNER JOIN Employees AS e ON q.EmployeeID = e.EmployeeID"""),
    Query("qryRepDayStock", "حركة مخزن سيارة المندوب في يومه بالتكلفة: المحمَّل والمفرَّغ والمباع والمرتجع وفرق الجرد (docs/63)", """
SELECT d.RepDayID,
       Sum(IIf(t.ReferenceType = 'TRANSFER' AND t.Quantity > 0, t.Quantity * t.UnitCost, 0)) AS LoadedVal,
       Sum(IIf(t.ReferenceType = 'TRANSFER' AND t.Quantity < 0, -t.Quantity * t.UnitCost, 0)) AS UnloadedVal,
       Sum(IIf(t.ReferenceType = 'SALE', -t.Quantity * t.UnitCost, 0)) AS SoldVal,
       Sum(IIf(t.ReferenceType = 'SALES_RETURN', t.Quantity * t.UnitCost, 0)) AS ReturnedVal,
       Sum(IIf(t.ReferenceType = 'STOCK_COUNT', t.Quantity * t.UnitCost, 0)) AS CountDiffVal
FROM RepDays AS d, InventoryTransactions AS t
WHERE t.WarehouseID = d.WarehouseID AND t.TransactionDate >= d.OpenedAt AND (d.SettledAt Is Null OR t.TransactionDate <= d.SettledAt)
GROUP BY d.RepDayID"""),
    Query("qryRepDaySales", "فواتير البيع من سيارة المندوب في يومه: العدد والقيمة وما قُبض نقدًا في صندوق العهدة", """
SELECT d.RepDayID, Count(s.SalesInvoiceID) AS InvCount, Sum(s.TotalAmount) AS SalesAmt,
       Sum(IIf(s.CashBoxID = d.CashBoxID, s.PaidAmount, 0)) AS CashSalesAmt
FROM RepDays AS d, SalesInvoices AS s
WHERE s.WarehouseID = d.WarehouseID AND s.InvoiceDate >= d.OpenedAt AND (d.SettledAt Is Null OR s.InvoiceDate <= d.SettledAt)
GROUP BY d.RepDayID"""),
    Query("qryRepDayReturns", "مرتجعات المبيعات إلى سيارة المندوب في يومه، وما رُدّ نقدًا من صندوق العهدة", """
SELECT d.RepDayID, Sum(r.TotalAmount) AS ReturnsAmt,
       Sum(IIf(r.CashBoxID = d.CashBoxID, r.RefundedAmount, 0)) AS RefundsAmt
FROM RepDays AS d, SalesReturns AS r
WHERE r.WarehouseID = d.WarehouseID AND r.ReturnDate >= d.OpenedAt AND (d.SettledAt Is Null OR r.ReturnDate <= d.SettledAt)
GROUP BY d.RepDayID"""),
    Query("qryRepDayCollections", "سندات القبض من العملاء في صندوق عهدة المندوب في يومه", """
SELECT d.RepDayID, Count(p.PaymentID) AS PayCount, Sum(p.Amount) AS CollectedAmt
FROM RepDays AS d, CustomerPayments AS p
WHERE p.CashBoxID = d.CashBoxID AND p.PaymentDate >= d.OpenedAt AND (d.SettledAt Is Null OR p.PaymentDate <= d.SettledAt)
GROUP BY d.RepDayID"""),
    Query("RepDaySummaryQuery", "تسوية يوم المندوب: البضاعة (المحمَّل والمباع والمرتجع والمفرَّغ وفرق الجرد) والنقدية (المبيعات والتحصيل والمتوقع والفعلي والفرق)", """
SELECT d.RepDayID, d.DayNumber, d.DayDate, d.SalesRepID, r.RepName, d.WarehouseID, w.WarehouseName, d.CashBoxID,
       b.BoxName, d.Status, IIf(d.Status = 'OPEN', 'مفتوح', 'تمت تسويته') AS StatusName,
       Nz(k.LoadedVal, 0) AS LoadedValue, Nz(k.SoldVal, 0) AS SoldCost, Nz(k.ReturnedVal, 0) AS ReturnedCost,
       Nz(k.UnloadedVal, 0) AS UnloadedValue, Nz(k.CountDiffVal, 0) AS CountDiffValue,
       Nz(s.InvCount, 0) AS InvoiceCount, Nz(s.SalesAmt, 0) AS SalesTotal, Nz(s.CashSalesAmt, 0) AS CashSales,
       Nz(t.ReturnsAmt, 0) AS ReturnsTotal, Nz(t.RefundsAmt, 0) AS CashRefunds,
       Nz(p.CollectedAmt, 0) AS Collections, c.ExpectedBalance AS CashExpected, c.CountedAmount AS CashCounted,
       c.Difference AS CashDifference, c.TransferAmount AS CashHandedOver, d.ClosingID, d.GoodsShortage
FROM (((((((RepDays AS d INNER JOIN [@SalesReps] AS r ON d.SalesRepID = r.SalesRepID)
            INNER JOIN [@Warehouses] AS w ON d.WarehouseID = w.WarehouseID)
           INNER JOIN [@CashBoxes] AS b ON d.CashBoxID = b.CashBoxID)
          LEFT JOIN qryRepDayStock AS k ON d.RepDayID = k.RepDayID)
         LEFT JOIN qryRepDaySales AS s ON d.RepDayID = s.RepDayID)
        LEFT JOIN qryRepDayReturns AS t ON d.RepDayID = t.RepDayID)
       LEFT JOIN qryRepDayCollections AS p ON d.RepDayID = p.RepDayID)
      LEFT JOIN CashClosings AS c ON d.ClosingID = c.ClosingID
ORDER BY d.DayDate, d.DayNumber"""),
    Query("RepVisitListQuery", "زيارات المندوبين: المخططة من خط السير وخارجه ونتيجة كل زيارة (docs/64)", """
SELECT v.RepVisitID, v.VisitDate, v.SalesRepID, r.RepName, v.CustomerID, c.CustomerName, v.StopOrder, v.IsPlanned,
       IIf(v.IsPlanned, 'من خط السير', 'خارج الخط') AS PlanName, v.Result,
       IIf(v.Result = 'PENDING', 'لم تتم', IIf(v.Result = 'ORDER', 'طلبية', IIf(v.Result = 'SALE', 'بيع',
       IIf(v.Result = 'PAYMENT', 'تحصيل', IIf(v.Result = 'NO_SALE', 'بلا نتيجة', 'المحل مغلق'))))) AS ResultName,
       v.VisitedAt, v.Notes
FROM (RepVisits AS v INNER JOIN [@SalesReps] AS r ON v.SalesRepID = r.SalesRepID)
     INNER JOIN [@Customers] AS c ON v.CustomerID = c.CustomerID"""),

    Query("RouteExecutionQuery", "تنفيذ خط السير لكل مندوب ويوم: المخطط والمنفذ والفائت ونتائج الزيارات (docs/64)", """
SELECT v.VisitDate, v.SalesRepID, r.RepName, Count(*) AS VisitCount,
       Sum(IIf(v.IsPlanned, 1, 0)) AS PlannedCount,
       Sum(IIf(v.Result <> 'PENDING', 1, 0)) AS DoneCount,
       Sum(IIf(v.Result = 'PENDING', 1, 0)) AS MissedCount,
       Sum(IIf(v.Result = 'ORDER', 1, 0)) AS OrderCount,
       Sum(IIf(v.Result = 'SALE', 1, 0)) AS SaleCount,
       Sum(IIf(v.Result = 'PAYMENT', 1, 0)) AS PaymentCount,
       Sum(IIf(v.Result = 'NO_SALE', 1, 0)) AS NoSaleCount,
       Sum(IIf(v.Result = 'CLOSED', 1, 0)) AS ClosedCount,
       Sum(IIf(v.Result <> 'PENDING', 1.0, 0)) / Count(*) AS DoneRate
FROM RepVisits AS v INNER JOIN [@SalesReps] AS r ON v.SalesRepID = r.SalesRepID
GROUP BY v.VisitDate, v.SalesRepID, r.RepName"""),

    Query("PriceListQuery", "أسعار قوائم الأسعار: سعر كل صنف في كل قائمة لكل وحدة، وسعر البيع المعتاد، والسريان (docs/73)", """
SELECT i.PriceListItemID, l.PriceListID, l.ListName, p.ProductCode, p.ProductName,
       IIf(i.UnitID Is Null, u.UnitName, v.UnitName) AS PriceUnit, i.UnitPrice,
       IIf(i.UnitID Is Null, p.SellingPrice,
           IIf(CCur(Nz(pu.SellingPrice, 0)) > 0, pu.SellingPrice, p.SellingPrice * CCur(Nz(pu.UnitFactor, 1)))) AS UsualPrice,
       i.ValidFrom, i.ValidTo,
       IIf(i.ValidTo < Date(), 'انتهى سريانه', IIf(i.ValidFrom > Date(), 'لم يبدأ بعد', 'ساري')) AS StatusName
FROM ((((PriceListItems AS i INNER JOIN [@PriceLists] AS l ON i.PriceListID = l.PriceListID)
      INNER JOIN Products AS p ON i.ProductID = p.ProductID)
      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)
      LEFT JOIN [@Units] AS v ON i.UnitID = v.UnitID)
     LEFT JOIN ProductUnits AS pu ON (i.ProductID = pu.ProductID AND i.UnitID = pu.UnitID)
WHERE l.IsActive <> 0"""),
    Query("RepVanStockQuery", "رصيد سيارة كل مندوب: الكمية والقيمة بمتوسط التكلفة (docs/64)", """
SELECT q.WarehouseID, w.SalesRepID, r.RepName, w.WarehouseName, p.ProductID, p.ProductCode, p.ProductName,
       q.StockQty, p.AverageCost, q.StockQty * p.AverageCost AS StockCostValue
FROM ((qryWarehouseStock AS q INNER JOIN [@Warehouses] AS w ON q.WarehouseID = w.WarehouseID)
      INNER JOIN [@SalesReps] AS r ON w.SalesRepID = r.SalesRepID)
     INNER JOIN Products AS p ON q.ProductID = p.ProductID
WHERE w.WarehouseType = 'VAN' AND q.StockQty <> 0"""),

    Query("qryJournalStockTransfer", "أسطر قيود التحويل بين المخازن واستلامها", _stock_transfer()),
    Query("qryJournalStockNote", "أسطر قيود أذونات التسليم والاستلام (1430 و2150)", _stock_note()),
    Query("TransfersInTransitQuery", "التحويلات بين المخازن المرسلة ولم تُستلم بعد، بقيمتها وعدد أيامها بالطريق", """
SELECT t.StockTransferID, t.TransferNumber, t.TransferDate, t.FromWarehouseID, f.WarehouseName AS FromName,
       t.ToWarehouseID, d.WarehouseName AS ToName, v.TransferValue,
       DateDiff('d', t.TransferDate, Date()) AS DaysInTransit, t.Notes
FROM ((StockTransfers AS t INNER JOIN [@Warehouses] AS f ON t.FromWarehouseID = f.WarehouseID)
      INNER JOIN [@Warehouses] AS d ON t.ToWarehouseID = d.WarehouseID)
     INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID
WHERE t.Status = 'SENT'
ORDER BY t.TransferDate"""),
    Query("qryStockPartyAccounts", "حساب كل جهة صرف واستلام: حسابها، وإلا حساب نوعها", """
SELECT p.StockPartyID, p.PartyName, p.CostCenterID,
       IIf(p.AccountCode Is Null, IIf(p.PartyType = 'PRODUCTION', 1420, IIf(p.PartyType = 'WASTE', 5250,
       IIf(p.PartyType = 'DEPARTMENT', 5640, 5900))), p.AccountCode) AS PartyAccount
FROM [@StockParties] AS p"""),
    Query("qryStockDocumentValue", "قيمة كل سند صرف أو استلام مخزني", """
SELECT StockDocumentID, Sum(CCur(Quantity * UnitCost)) AS DocValue
FROM StockDocumentLines
GROUP BY StockDocumentID"""),
    Query("qryJournalStockDocument", "أسطر قيود سندات الصرف والاستلام المخزني", _stock_document()),

    Query("qryJournalSale", "أسطر قيود فواتير البيع", _sale()),
    Query("qryJournalSalesReturn", "أسطر قيود مرتجعات البيع", _sales_return()),
    Query("qryJournalPurchase", "أسطر قيود فواتير الشراء", _purchase()),
    Query("qryJournalPurchaseReturn", "أسطر قيود مرتجعات الشراء", _purchase_return()),
    Query("qryJournalPayments", "أسطر قيود سندات القبض من العملاء والصرف للموردين", _payments()),
    Query("qryJournalExpense", "أسطر قيود المصروفات (عدا المسجلة بسند نقدية)", _expense()),
    Query("qryJournalCashVoucher", "أسطر قيود سندات النقدية (قبض وصرف وتحويل)", _cash_voucher()),
    Query("qryJournalStock", "أسطر قيود حركات المخزون اليدوية وتسويات الجرد", _stock()),
    Query("qryJournalOpening", "أسطر قيود الأرصدة الافتتاحية للصناديق والعملاء والموردين والبنوك والحسابات", _opening()),
    Query("qryManualEntryLines", "أسطر القيود اليدوية مع رأس كل قيد", """
SELECT h.ManualEntryID, h.EntryNumber, h.EntryDate, h.Description, l.LineNumber AS LineNo,
       l.AccountCode AS LineAccount, l.Debit AS LineDebit, l.Credit AS LineCredit, l.LineText AS LineNote,
       IIf(l.CostCenterID Is Null, 0, l.CostCenterID) AS LineCenter
FROM ManualEntries AS h INNER JOIN ManualEntryLines AS l ON h.ManualEntryID = l.ManualEntryID"""),
    Query("qryJournalManual", "أسطر القيود اليدوية", _manual()),
    Query("qryYearCloseLines", "أسطر قيود إقفال السنوات مع رأس كل إقفال", """
SELECT h.YearClosingID, h.ClosingNumber, h.ClosingDate, h.Notes, l.LineNumber AS LineNo,
       l.AccountCode AS LineAccount, l.Debit AS LineDebit, l.Credit AS LineCredit, l.LineText AS LineNote
FROM FiscalYearClosings AS h INNER JOIN FiscalYearClosingLines AS l ON h.YearClosingID = l.YearClosingID"""),
    Query("qryJournalYearClose", "أسطر قيود إقفال السنوات: الإيرادات والمصروفات إلى الأرباح المحتجزة", _year_close()),
    Query("qryJournalVatReturn", "أسطر قيود الإقرار الضريبي المعتمد (التسوية) وسداده", _vat_return()),
    Query("qryJournalCheque", "أسطر قيود الشيكات: الاستلام أو الإصدار، ثم التحصيل أو الارتداد", _cheque()),
    Query("qryAssetRevalTotals", "مجموع إعادة تقييم كل أصل: الفرق، والفائض، وخسائر الانخفاض", """
SELECT AssetID, Sum(ValueChange) AS SumReval, Sum(SurplusPart) AS SumSurplus, Sum(LossPart) AS SumLoss, Count(*) AS RevalCount
FROM AssetRevaluations
GROUP BY AssetID"""),
    Query("qryAssetLastReval", "آخر إعادة تقييم لكل أصل: القيمة الجديدة والعمر الباقي", """
SELECT r.AssetID, r.RevalDate, r.NewValue, r.MonthsLeft
FROM AssetRevaluations AS r
WHERE r.RevaluationID IN (SELECT Max(x.RevaluationID) FROM AssetRevaluations AS x GROUP BY x.AssetID)"""),
    Query("qryAssetFirstCenter", "مركز تكلفة الأصل وقت شرائه: مصدر أول نقل له", """
SELECT t.AssetID, t.FromCenterID
FROM AssetTransfers AS t
WHERE t.TransferID IN (SELECT Min(x.TransferID) FROM AssetTransfers AS x GROUP BY x.AssetID)"""),
    Query("qryJournalAsset", "أسطر قيود اقتناء الأصول الثابتة وبيعها أو استبعادها", _asset()),
    Query("qryJournalAssetReval", "أسطر قيود إعادة تقييم الأصول الثابتة", _asset_reval()),
    Query("qryJournalAssetTransfer", "أسطر قيود نقل الأصول الثابتة بين مراكز التكلفة", _asset_transfer()),
    Query("qryJournalRepShortage", "أسطر قيود عجز بضاعة المندوب المحمَّل عليه سلفة", _rep_shortage()),
    Query("qryJournalLandedCost", "أسطر قيود تكاليف الاستيراد على فواتير الشراء (docs/122)", _landed_cost()),
    Query("qryDepreciationLines", "أسطر قيود الإهلاك الشهرية مع اسم الأصل", """
SELECT r.RunID, r.RunNumber, r.RunMonth, d.LineNo, d.AssetID, d.Amount, a.AssetName,
       IIf(d.DepCenter Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), d.DepCenter) AS LineCenter
FROM (DepreciationRuns AS r INNER JOIN AssetDepreciations AS d ON r.RunID = d.RunID)
     INNER JOIN FixedAssets AS a ON d.AssetID = a.AssetID"""),
    Query("qryJournalDepreciation", "أسطر قيود الإهلاك الشهرية: مصروف الإهلاك ومجمع الإهلاك لكل أصل", _depreciation()),
    Query("qryPayrollTotals", "مجاميع كل مسير رواتب لقيده", """
SELECT PayrollRunID, Sum(Basic + Housing - AbsenceDeduction) AS SumSalaries,
       Sum(OtherAllow + Overtime + Additions) AS SumAllowances, Sum(GosiEmployer) AS SumGosiER,
       Sum(GosiEmployee + GosiEmployer) AS SumGosi, Sum(AdvanceDeduction) AS SumAdvance,
       Sum(OtherDeduction) AS SumOtherDed, Sum(NetPay) AS SumNet, Sum(SalaryTax) AS SumTax, Count(*) AS LineCount
FROM PayrollLines
GROUP BY PayrollRunID"""),
    Query("qryPayrollCenterTotals", "مجاميع كل مسير رواتب لكل مركز تكلفة لقيده", """
SELECT PayrollRunID, IIf(CostCenterID Is Null, 0, CostCenterID) AS CenterKey,
       Sum(Basic + Housing - AbsenceDeduction) AS SumSalaries, Sum(OtherAllow + Overtime + Additions) AS SumAllowances,
       Sum(GosiEmployer) AS SumGosiER, Sum(GosiEmployee + GosiEmployer) AS SumGosi, Sum(AdvanceDeduction) AS SumAdvance,
       Sum(OtherDeduction) AS SumOtherDed, Sum(NetPay) AS SumNet, Sum(SalaryTax) AS SumTax
FROM PayrollLines
GROUP BY PayrollRunID, IIf(CostCenterID Is Null, 0, CostCenterID)"""),
    Query("qryJournalPayroll", "أسطر قيود مسيرات الرواتب المرحَّلة وصرفها", _payroll()),
    Query("qryCommissionCenterTotals", "عمولات كل مسير لكل مركز تكلفة لقيده", """
SELECT CommissionRunID, IIf(CostCenterID Is Null, 0, CostCenterID) AS CenterKey, Sum(Commission) AS SumCommission
FROM CommissionLines
GROUP BY CommissionRunID, IIf(CostCenterID Is Null, 0, CostCenterID)"""),
    Query("qryJournalCommission", "أسطر قيود مسيرات العمولات المرحَّلة", _commission()),
    Query("qryJournalBankTx", "أسطر قيود الحركات البنكية: الإيداع والسحب وتسوية مدى والتحويل والحركات الأخرى", _bank_tx()),

    # ================================================================ BANKS (modBank)
    # every operation on the account of a bank (120000 + BankID), whatever made it: one item per
    # operation, with its net amount (debit positive) and whether it appeared in a bank statement
    Query("qryBankItemSums", "صافي كل عملية على حساب كل بنك في القيود", """
SELECT l.AccountCode - 120000 AS BankID, e.SourceType, e.SourceID, Max(e.EntryDate) AS ItemDate,
       Max(e.SourceNumber) AS ItemNumber, Max(e.Description) AS ItemText, Sum(l.Debit) - Sum(l.Credit) AS ItemAmount
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE l.AccountCode > 120000 AND l.AccountCode < 130000
GROUP BY l.AccountCode, e.SourceType, e.SourceID"""),

    Query("qryBankItems", "عمليات البنوك: المبلغ، وهل طابقت كشف البنك ومبلغها يوم المطابقة", """
SELECT i.BankID, i.SourceType, i.SourceID, i.ItemDate, i.ItemNumber, i.ItemText, i.ItemAmount,
       t.TypeName, c.ReconciliationID, c.ClearedAmount, IIf(c.ClearingID Is Null, 0, 1) AS IsCleared
FROM (qryBankItemSums AS i INNER JOIN [@JournalSourceTypes] AS t ON i.SourceType = t.SourceType)
     LEFT JOIN BankClearings AS c ON (i.BankID = c.BankID AND i.SourceType = c.SourceType AND i.SourceID = c.SourceID)
WHERE i.ItemAmount <> 0"""),

    Query("qryBankTotals", "رصيد كل بنك في الدفاتر", """
SELECT BankID, Sum(ItemAmount) AS BookBalance, Max(ItemDate) AS LastItemDate
FROM qryBankItemSums
GROUP BY BankID"""),

    Query("BankBalanceQuery", "أرصدة البنوك في الدفاتر", f"""
SELECT k.BankID, k.BankName, k.AccountNo, k.IBAN, k.IsActive, {nz("t.BookBalance")} AS Balance, t.LastItemDate
FROM [@Banks] AS k LEFT JOIN qryBankTotals AS t ON k.BankID = t.BankID
ORDER BY k.BankName"""),

    Query("qryAssetDepTotals", "مجموع إهلاك كل أصل في القيود الشهرية", """
SELECT AssetID, Sum(Amount) AS SumDep, Count(*) AS DepCount
FROM AssetDepreciations
GROUP BY AssetID"""),

    Query("FixedAssetsQuery", "سجل الأصول الثابتة: التكلفة ومجمع الإهلاك والقيمة الدفترية والقسط الشهري", f"""
SELECT a.AssetID, a.AssetCode, a.AssetName, a.AssetAccount, c.AccountName AS AssetGroup, a.PurchaseDate, a.Cost,
       a.SalvageValue, a.UsefulLifeMonths, a.DepStartDate, a.Status, IIf(a.Status = 'ACTIVE', 'قائم', 'مستبعد') AS StatusName,
       a.DepMethod, IIf(a.DepMethod = 'DB', 'متناقص', 'ثابت') AS MethodName, {nz("rv.SumReval")} AS RevalTotal,
       a.OpeningAccumDep + {nz("t.SumDep")} AS AccumDep, a.Cost + {nz("rv.SumReval")} - a.OpeningAccumDep - {nz("t.SumDep")} AS BookValue,
       IIf(a.DepMethod = 'DB', Round((a.Cost + {nz("rv.SumReval")} - a.OpeningAccumDep - {nz("t.SumDep")}) * IIf(a.DepRate > 0, a.DepRate, 24 / a.UsefulLifeMonths) / 12, 2),
           IIf(lr.AssetID Is Null, Round((a.Cost - a.SalvageValue) / a.UsefulLifeMonths, 2),
               Round((lr.NewValue - a.SalvageValue) / lr.MonthsLeft, 2))) AS MonthlyDep,
       {nz("t.DepCount")} AS DepMonths, a.DisposalDate, a.DisposalProceeds
FROM (((FixedAssets AS a INNER JOIN [@Accounts] AS c ON a.AssetAccount = c.AccountCode)
     LEFT JOIN qryAssetDepTotals AS t ON a.AssetID = t.AssetID)
     LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID)
     LEFT JOIN qryAssetLastReval AS lr ON a.AssetID = lr.AssetID"""),

    Query("AuditTrailQuery", "سجل التدقيق: كل عملية بمن قام بها ووقتها، وحقولها بالقيمة قبل وبعد", """
SELECT a.LogID, a.LogDate, a.EmployeeID, IIf(e.EmployeeName Is Null, '-', e.EmployeeName) AS UserName, a.ActionType,
       IIf(a.ActionType = 'ADD', 'إضافة', IIf(a.ActionType = 'EDIT', 'تعديل', IIf(a.ActionType = 'DELETE', 'حذف',
       IIf(a.ActionType = 'LOGIN', 'دخول', IIf(a.ActionType = 'LOGOUT', 'خروج', a.ActionType))))) AS ActionLabel,
       a.ObjectName, a.RecordID, a.RecordLabel, a.ComputerName, a.Details,
       c.LineNo, c.FieldCaption, c.OldValue, c.NewValue
FROM (AuditLog AS a LEFT JOIN Employees AS e ON a.EmployeeID = e.EmployeeID)
     LEFT JOIN AuditChanges AS c ON a.LogID = c.LogID"""),

    # employee advances: given by cash voucher (OUT ADVANCE), paid back in cash (IN ADVANCE) or deducted
    # in a posted payroll; a rep's goods shortage charged to him at the settlement of his day (docs/66)
    Query("qryAdvanceMoves", "حركات سلف الموظفين: الصرف والسداد النقدي والخصم من الرواتب", """
SELECT v.AdvanceEmployeeID AS EmployeeID, v.VoucherDate AS MoveDate, IIf(v.VoucherType = 'OUT', v.Amount, -v.Amount) AS MoveAmount
FROM CashVouchers AS v
WHERE v.Category = 'ADVANCE' AND v.AdvanceEmployeeID Is Not Null
UNION ALL
SELECT l.EmployeeID, r.PayMonth, -l.AdvanceDeduction
FROM PayrollLines AS l INNER JOIN PayrollRuns AS r ON l.PayrollRunID = r.PayrollRunID
WHERE r.Status = 'POSTED' AND l.AdvanceDeduction <> 0
UNION ALL
SELECT d.AdvanceEmployeeID, d.SettledAt, d.GoodsShortage
FROM RepDays AS d
WHERE d.Status = 'SETTLED' AND d.GoodsShortage <> 0 AND d.AdvanceEmployeeID Is Not Null"""),

    Query("qryAdvanceTotals", "رصيد سلف كل موظف", """
SELECT EmployeeID, Sum(MoveAmount) AS AdvanceBalance
FROM qryAdvanceMoves
GROUP BY EmployeeID"""),

    Query("AdvanceBalanceQuery", "أرصدة سلف الموظفين", f"""
SELECT e.EmployeeID, e.EmployeeName, e.AdvanceInstallment, {nz("t.AdvanceBalance")} AS Balance
FROM Employees AS e LEFT JOIN qryAdvanceTotals AS t ON e.EmployeeID = t.EmployeeID
WHERE t.AdvanceBalance <> 0"""),

    Query("PayrollSheetQuery", "مسير الرواتب المختار بأسطر الموظفين", """
SELECT r.PayrollRunID, r.RunNumber, r.PayMonth, r.Status, l.EmployeeName, l.Basic, l.Housing, l.OtherAllow, l.Overtime,
       l.Additions, l.Basic + l.Housing + l.OtherAllow + l.Overtime + l.Additions AS Gross, l.AbsenceDeduction,
       l.AdvanceDeduction, l.OtherDeduction, l.GosiEmployee, l.GosiEmployer, l.SalaryTax, l.NetPay
FROM PayrollRuns AS r INNER JOIN PayrollLines AS l ON r.PayrollRunID = l.PayrollRunID
WHERE r.PayrollRunID = QLong('PayrollRunID')""", ["PayrollRunID"]),

    Query("InsuranceContributionsQuery", "اشتراكات التأمينات الاجتماعية من المسيرات المرحَّلة: لكل شهر وموظف (docs/116)", f"""
SELECT r.PayMonth, l.EmployeeName, e.NationalID, l.GosiWage, l.GosiEmployee, l.GosiEmployer,
       l.GosiEmployee + l.GosiEmployer AS GosiTotal
FROM (PayrollRuns AS r INNER JOIN PayrollLines AS l ON r.PayrollRunID = l.PayrollRunID)
     INNER JOIN Employees AS e ON l.EmployeeID = e.EmployeeID
WHERE r.Status = 'POSTED' AND l.GosiEmployee + l.GosiEmployer <> 0 AND {period("r.PayMonth")}""", P),

    Query("SalaryTaxQuery", "ضريبة كسب العمل من المسيرات المرحَّلة: لكل شهر وموظف (docs/117)", f"""
SELECT r.PayMonth, l.EmployeeName, e.NationalID,
       l.Basic + l.Housing + l.OtherAllow + l.Overtime + l.Additions - l.AbsenceDeduction AS TaxGross,
       l.GosiEmployee, l.Basic + l.Housing + l.OtherAllow + l.Overtime + l.Additions - l.AbsenceDeduction - l.GosiEmployee AS TaxBase,
       l.SalaryTax
FROM (PayrollRuns AS r INNER JOIN PayrollLines AS l ON r.PayrollRunID = l.PayrollRunID)
     INNER JOIN Employees AS e ON l.EmployeeID = e.EmployeeID
WHERE r.Status = 'POSTED' AND l.SalaryTax <> 0 AND {period("r.PayMonth")}""", P),

    Query("ChequesQuery", "الشيكات الواردة والصادرة مع العميل أو المورد وحالتها", """
SELECT q.ChequeID, q.ChequeRef, q.Direction, IIf(q.Direction = 'IN', 'وارد', 'صادر') AS DirectionName,
       IIf(q.Direction = 'IN', c.CustomerName, s.SupplierName) AS PartyName, q.ChequeNo, q.DrawerBank,
       k.BankName, q.IssueDate, q.DueDate, q.Amount, q.Status,
       IIf(q.Status = 'PENDING', 'تحت التحصيل', IIf(q.Status = 'COLLECTED', IIf(q.Direction = 'IN', 'محصَّل', 'مصروف'),
           'مرتد')) AS StatusName, q.StatusDate, q.Notes
FROM ((Cheques AS q LEFT JOIN [@Customers] AS c ON q.CustomerID = c.CustomerID)
      LEFT JOIN [@Suppliers] AS s ON q.SupplierID = s.SupplierID)
     LEFT JOIN [@Banks] AS k ON q.BankID = k.BankID"""),

    Query("JournalLinesQuery", "قيود اليومية خلال فترة بأسطرها", f"""
SELECT e.EntryID, e.EntryNumber, e.EntryDate, e.SourceType, t.TypeName, e.SourceID, e.SourceNumber,
       e.Description, l.LineNumber, l.AccountCode, a.AccountName, l.LineText, l.Debit, l.Credit
FROM ((JournalEntries AS e INNER JOIN [@JournalSourceTypes] AS t ON e.SourceType = t.SourceType)
      INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID)
     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode
WHERE {period("e.EntryDate")}
ORDER BY e.EntryDate, e.EntryNumber, l.LineNumber""", P),

    Query("qryJournalEntryPrint", "بيانات طباعة قيد", """
SELECT e.EntryID, e.EntryNumber, e.EntryDate, t.TypeName, e.SourceNumber, e.Description, e.TotalDebit,
       l.LineNumber, l.AccountCode, a.AccountName, l.LineText, l.Debit, l.Credit
FROM ((JournalEntries AS e INNER JOIN [@JournalSourceTypes] AS t ON e.SourceType = t.SourceType)
      INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID)
     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode"""),

    Query("qryTrialBefore", "مجموع الحسابات قبل الفترة", """
SELECT l.AccountCode, Sum(l.Debit) AS DebitBefore, Sum(l.Credit) AS CreditBefore
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE e.EntryDate < QDate('PeriodStart')
GROUP BY l.AccountCode""", ["PeriodStart"]),

    Query("qryTrialPeriod", "حركة الحسابات خلال الفترة", f"""
SELECT l.AccountCode, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE {period("e.EntryDate")}
GROUP BY l.AccountCode""", P),

    Query("TrialBalanceQuery", "ميزان المراجعة: رصيد أول المدة وحركة الفترة والرصيد الختامي (المدين موجب)", f"""
SELECT a.AccountCode, a.AccountName, a.AccountType,
       {nz("b.DebitBefore")} - {nz("b.CreditBefore")} AS OpeningBalance,
       {nz("p.SumDebit")} AS PeriodDebit, {nz("p.SumCredit")} AS PeriodCredit,
       {nz("b.DebitBefore")} - {nz("b.CreditBefore")} + {nz("p.SumDebit")} - {nz("p.SumCredit")} AS ClosingBalance
FROM ([@Accounts] AS a LEFT JOIN qryTrialBefore AS b ON a.AccountCode = b.AccountCode)
     LEFT JOIN qryTrialPeriod AS p ON a.AccountCode = p.AccountCode
WHERE b.AccountCode Is Not Null OR p.AccountCode Is Not Null
ORDER BY a.AccountCode""", P),

    # A main account takes all its sub-accounts: QLong('AccountCode') is one of the LevelNCode of the line.
    Query("qryStatementBefore", "رصيد الحساب المختار (مع حساباته التابعة) قبل بداية الفترة", f"""
SELECT {nz("Sum(o.Debit)")} - {nz("Sum(o.Credit)")} AS SumBefore
FROM (JournalLines AS o INNER JOIN JournalEntries AS f ON o.EntryID = f.EntryID)
     INNER JOIN Accounts AS b ON o.AccountCode = b.AccountCode
WHERE {IN_TREE("b")} AND f.EntryDate < QDate('PeriodStart')""", ["PeriodStart", "AccountCode"]),

    Query("AccountStatementQuery", "كشف حساب لفترة: رصيد أول المدة ثم كل سطر قيد (الحساب الرئيسي يشمل حساباته التابعة)", f"""
SELECT 1 AS SortKey, s.AccountCode AS StatementAccount, s.AccountName AS StatementName, e.EntryDate AS LineDate,
       e.EntryNumber AS EntryNo, e.EntryID AS EntryRef, k.TypeName AS KindName, e.SourceNumber AS DocNo,
       e.Description AS Details, a.AccountCode AS SubCode, a.AccountName AS SubName, l.Debit AS LineDebit,
       l.Credit AS LineCredit
FROM (((JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)
      INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode)
     INNER JOIN [@JournalSourceTypes] AS k ON e.SourceType = k.SourceType), [@Accounts] AS s
WHERE s.AccountCode = QLong('AccountCode') AND {IN_TREE("a")} AND {period("e.EntryDate")}
UNION ALL
SELECT 0, s.AccountCode, s.AccountName, QDate('PeriodStart'), '-', 0, 'رصيد أول المدة', Null, Null, Null, Null,
       IIf(x.SumBefore > 0, x.SumBefore, 0), IIf(x.SumBefore < 0, -x.SumBefore, 0)
FROM [@Accounts] AS s, qryStatementBefore AS x
WHERE s.AccountCode = QLong('AccountCode')
ORDER BY SortKey, LineDate, EntryNo""", P + ["AccountCode"]),

    Query("GeneralLedgerQuery", "دفتر الأستاذ لفترة: لكل حساب فرعي رصيد أول المدة ثم أسطر قيوده (0 = كل الحسابات)", f"""
SELECT 1 AS SortKey, a.TreeKey AS AccountKey, a.AccountCode AS LedgerCode, a.AccountName AS LedgerName,
       e.EntryDate AS LineDate, e.EntryNumber AS EntryNo, e.EntryID AS EntryRef, k.TypeName AS KindName,
       e.SourceNumber AS DocNo, e.Description AS Details, l.Debit AS LineDebit, l.Credit AS LineCredit
FROM ((JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)
      INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode)
     INNER JOIN [@JournalSourceTypes] AS k ON e.SourceType = k.SourceType
WHERE (QLong('AccountCode') = 0 OR {IN_TREE("a")}) AND {period("e.EntryDate")}
UNION ALL
SELECT 0, b.TreeKey, b.AccountCode, b.AccountName, QDate('PeriodStart'), '-', 0, 'رصيد أول المدة', Null, Null,
       IIf(t.OpeningBalance > 0, t.OpeningBalance, 0), IIf(t.OpeningBalance < 0, -t.OpeningBalance, 0)
FROM TrialBalanceQuery AS t INNER JOIN [@Accounts] AS b ON t.AccountCode = b.AccountCode
WHERE QLong('AccountCode') = 0 OR {IN_TREE("b")}
ORDER BY AccountKey, SortKey, LineDate, EntryNo""", P + ["AccountCode"]),

    Query("qryTreeRollup", "أرصدة ميزان المراجعة مجمّعة على كل مستوى من شجرة الحسابات", _tree_rollup(), P),

    Query("TrialBalanceTreeQuery", "ميزان المراجعة بالمستويات: كل حساب رئيسي بمجموع حساباته التابعة", f"""
SELECT a.AccountCode, a.AccountName, {ACCOUNT_TYPE_NAME} AS TypeName, a.AccountLevel, a.TreeKey, a.IsPosting,
       r.SumOpening AS OpeningBalance, r.SumDebit AS PeriodDebit, r.SumCredit AS PeriodCredit,
       r.SumClosing AS ClosingBalance
FROM [@Accounts] AS a INNER JOIN qryTreeRollup AS r ON a.AccountCode = r.TreeCode
ORDER BY a.TreeKey""", P),

    # ======================================================= FINANCIAL STATEMENTS
    # Rows in their printed order: Block / ClassNo, GroupKey, Pos, AccountKey. RowKind: H heading,
    # C class, G group, A account, S group total, T total, R result (gross profit, net profit...).
    # the income statement leaves out the year closing entries (they empty revenue and expenses)
    Query("qryIncomeMoves", "حركة الحسابات في الفترة بدون قيود إقفال السنة", f"""
SELECT l.AccountCode, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE {period("e.EntryDate")} AND e.SourceType <> 'YEAR_CLOSE'
GROUP BY l.AccountCode""", P),

    Query("qryCompareMoves", "حركة الحسابات في فترة المقارنة بدون قيود إقفال السنة", """
SELECT l.AccountCode, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE e.EntryDate >= QDate('CompareStart') AND e.EntryDate < QDate('CompareEnd') AND e.SourceType <> 'YEAR_CLOSE'
GROUP BY l.AccountCode""", ["CompareStart", "CompareEnd"]),

    Query("qryIncomeAccounts", "حسابات قائمة الدخل: صافي حركة كل حساب إيرادات أو مصروفات في الفترة وفترة المقارنة", f"""
SELECT a.AccountCode, a.AccountName, a.TreeKey,
       IIf(a.Level2Code = 41, 1, IIf(a.Level2Code = 51, 2, IIf(a.Level2Code = 52, 3,
           IIf(a.AccountType = 'REVENUE', 4, 5)))) AS SectionNo,
       IIf(a.AccountType = 'REVENUE', 1, -1) * ({nz("c.SumCredit")} - {nz("c.SumDebit")}) AS CurrentAmount,
       IIf(a.AccountType = 'REVENUE', 1, -1) * ({nz("p.SumCredit")} - {nz("p.SumDebit")}) AS PriorAmount
FROM ([@Accounts] AS a LEFT JOIN qryIncomeMoves AS c ON a.AccountCode = c.AccountCode)
     LEFT JOIN qryCompareMoves AS p ON a.AccountCode = p.AccountCode
WHERE a.AccountType IN ('REVENUE', 'EXPENSE') AND (c.AccountCode Is Not Null OR p.AccountCode Is Not Null)""",
          P + ["CompareStart", "CompareEnd"]),

    Query("IncomeStatementQuery", "قائمة الدخل: الإيرادات والتكاليف والمصروفات ومجمل وصافي الربح، مع فترة المقارنة", f"""
{_income_statement()}""", P + ["CompareStart", "CompareEnd"]),

    # ============================================================ COST CENTRES
    # revenue and expenses of the period by cost centre (0 = not allocated), without the year closing entries
    Query("qryCenterMoves", "صافي حركة كل حساب إيرادات أو مصروفات لكل مركز تكلفة في الفترة", f"""
SELECT IIf(l.CostCenterID Is Null, 0, l.CostCenterID) AS CenterKey, l.AccountCode, a.AccountName, a.TreeKey,
       a.Level2Code, IIf(a.AccountType = 'REVENUE', 1, -1) * (Sum(l.Credit) - Sum(l.Debit)) AS CenterAmount
FROM (JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID)
     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode
WHERE {period("e.EntryDate")} AND e.SourceType <> 'YEAR_CLOSE' AND a.AccountType IN ('REVENUE', 'EXPENSE')
GROUP BY IIf(l.CostCenterID Is Null, 0, l.CostCenterID), l.AccountCode, a.AccountName, a.TreeKey, a.Level2Code,
         a.AccountType""", P),

    Query("qryCenterNames", "مراكز التكلفة ومعها «غير موزع»", """
SELECT CostCenterID AS CenterKey, CenterCode, CenterName
FROM [@CostCenters]
UNION ALL
SELECT 0, '-', 'غير موزع'
FROM Settings AS z
WHERE z.SettingID = 1"""),

    Query("qryCenterSums", "الإيرادات وتكلفة المبيعات والمصروفات لكل مركز تكلفة", """
SELECT CenterKey, Sum(IIf(Level2Code = 41 Or Level2Code = 42, CenterAmount, 0)) AS SumRevenue,
       Sum(IIf(Level2Code = 51, CenterAmount, 0)) AS SumCostOfSales,
       Sum(IIf(Level2Code = 52 Or Level2Code = 53, CenterAmount, 0)) AS SumExpenses
FROM qryCenterMoves
GROUP BY CenterKey"""),

    Query("CostCenterProfitQuery", "قائمة الدخل لكل مركز تكلفة: الإيرادات، تكلفة المبيعات، مجمل الربح، المصروفات، صافي الربح", """
SELECT n.CenterKey, n.CenterCode, n.CenterName, s.SumRevenue AS Revenue, s.SumCostOfSales AS CostOfSales,
       s.SumRevenue - s.SumCostOfSales AS GrossProfit, s.SumExpenses AS Expenses,
       s.SumRevenue - s.SumCostOfSales - s.SumExpenses AS NetProfit
FROM qryCenterNames AS n INNER JOIN qryCenterSums AS s ON n.CenterKey = s.CenterKey""", P),

    Query("CostCenterAccountsQuery", "إيرادات ومصروفات كل مركز تكلفة بالحسابات", """
SELECT n.CenterKey, n.CenterName, m.AccountCode, m.AccountName, m.TreeKey,
       IIf(m.Level2Code = 41 Or m.Level2Code = 42, 'إيرادات', IIf(m.Level2Code = 51, 'تكلفة المبيعات', 'مصروفات'))
           AS SectionName, m.CenterAmount
FROM qryCenterNames AS n INNER JOIN qryCenterMoves AS m ON n.CenterKey = m.CenterKey""", P),

    # ================================================================== BUDGET
    # the budget of the year of the period start; whole months: a month counts when the period touches it
    Query("qryBudgetMonths", "أشهر الموازنة: سطر لكل شهر من كل سطر موازنة", """
SELECT l.BudgetLineID, h.BudgetYear, 1 AS MonthNo, h.BudgetYear * 100 + 1 AS MonthKey, l.M1 AS PlanAmount
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 2, h.BudgetYear * 100 + 2, l.M2
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 3, h.BudgetYear * 100 + 3, l.M3
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 4, h.BudgetYear * 100 + 4, l.M4
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 5, h.BudgetYear * 100 + 5, l.M5
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 6, h.BudgetYear * 100 + 6, l.M6
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 7, h.BudgetYear * 100 + 7, l.M7
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 8, h.BudgetYear * 100 + 8, l.M8
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 9, h.BudgetYear * 100 + 9, l.M9
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 10, h.BudgetYear * 100 + 10, l.M10
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 11, h.BudgetYear * 100 + 11, l.M11
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 12, h.BudgetYear * 100 + 12, l.M12
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID"""),

    Query("qryBudgetPlanned", "مبلغ الموازنة لكل سطر في أشهر الفترة", """
SELECT BudgetLineID, Sum(PlanAmount) AS SumPlan
FROM qryBudgetMonths
WHERE BudgetYear = Year(QDate('PeriodStart')) AND MonthKey >= Year(QDate('PeriodStart')) * 100 + Month(QDate('PeriodStart'))
      AND MonthKey <= Year(DateAdd('d', -1, QDate('PeriodEnd'))) * 100 + Month(DateAdd('d', -1, QDate('PeriodEnd')))
GROUP BY BudgetLineID""", P),

    # the actual of a budget line: its account and its sub-accounts (a main account takes all of them),
    # in its cost centre when it has one, without the year closing entries
    Query("qryBudgetActual", "الفعلي لكل سطر موازنة في الفترة من القيود", f"""
SELECT b.BudgetLineID, Sum(IIf(a.AccountType = 'REVENUE', l.Credit - l.Debit, l.Debit - l.Credit)) AS SumActual
FROM Budgets AS h, BudgetLines AS b, Accounts AS a, JournalEntries AS e, JournalLines AS l, Accounts AS d
WHERE h.BudgetYear = Year(QDate('PeriodStart')) AND b.BudgetID = h.BudgetID AND a.AccountCode = b.AccountCode
      AND l.EntryID = e.EntryID AND d.AccountCode = l.AccountCode AND (d.Level1Code = b.AccountCode OR d.Level2Code = b.AccountCode OR d.Level3Code = b.AccountCode OR d.Level4Code = b.AccountCode OR d.Level5Code = b.AccountCode)
      AND (b.CostCenterID Is Null OR l.CostCenterID = b.CostCenterID)
      AND {period("e.EntryDate")} AND e.SourceType <> 'YEAR_CLOSE'
GROUP BY b.BudgetLineID""", P),

    Query("BudgetVsActualQuery", "الموازنة مقابل الفعلي في الفترة: الانحراف ونسبته، وهل هو ملائم", f"""
SELECT b.BudgetLineID, b.AccountCode, a.AccountName, a.TreeKey, a.AccountType,
       IIf(a.AccountType = 'REVENUE', 'الإيرادات', 'المصروفات') AS SectionName,
       IIf(c.CenterName Is Null, 'كل المراكز', c.CenterName) AS BudgetCenter,
       {nz("p.SumPlan")} AS BudgetAmount, {nz("x.SumActual")} AS ActualAmount,
       {nz("x.SumActual")} - {nz("p.SumPlan")} AS Variance,
       IIf({nz("p.SumPlan")} = 0, Null, ({nz("x.SumActual")} - {nz("p.SumPlan")}) / {nz("p.SumPlan")}) AS VariancePct,
       IIf({nz("x.SumActual")} = {nz("p.SumPlan")}, 'مطابق', IIf(IIf(a.AccountType = 'REVENUE', 1, 0) =
           IIf({nz("x.SumActual")} > {nz("p.SumPlan")}, 1, 0), 'ملائم', 'غير ملائم')) AS VarianceNote
FROM ((((Budgets AS h INNER JOIN BudgetLines AS b ON h.BudgetID = b.BudgetID)
       INNER JOIN [@Accounts] AS a ON b.AccountCode = a.AccountCode)
      LEFT JOIN [@CostCenters] AS c ON b.CostCenterID = c.CostCenterID)
     LEFT JOIN qryBudgetPlanned AS p ON b.BudgetLineID = p.BudgetLineID)
     LEFT JOIN qryBudgetActual AS x ON b.BudgetLineID = x.BudgetLineID
WHERE h.BudgetYear = Year(QDate('PeriodStart'))""", P),

    Query("qryBalanceAt", "رصيد كل حساب في نهاية الفترة (مدين موجب)", """
SELECT l.AccountCode, Sum(l.Debit) - Sum(l.Credit) AS NetAt
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE e.EntryDate < QDate('PeriodEnd')
GROUP BY l.AccountCode""", ["PeriodEnd"]),

    Query("qryBalanceCompare", "رصيد كل حساب في نهاية فترة المقارنة (مدين موجب)", """
SELECT l.AccountCode, Sum(l.Debit) - Sum(l.Credit) AS NetCompare
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE e.EntryDate < QDate('CompareEnd')
GROUP BY l.AccountCode""", ["CompareEnd"]),

    Query("qryBalanceAccounts", "حسابات الميزانية: رصيد كل حساب أصول أو خصوم أو حقوق ملكية (بطبيعته موجب)", f"""
SELECT a.AccountCode, a.AccountName, a.TreeKey, a.Level1Code, a.Level2Code,
       IIf(a.AccountType = 'ASSET', 1, -1) * {nz("b.NetAt")} AS CurrentAmount,
       IIf(a.AccountType = 'ASSET', 1, -1) * {nz("c.NetCompare")} AS PriorAmount
FROM ([@Accounts] AS a LEFT JOIN qryBalanceAt AS b ON a.AccountCode = b.AccountCode)
     LEFT JOIN qryBalanceCompare AS c ON a.AccountCode = c.AccountCode
WHERE a.AccountType IN ('ASSET', 'LIABILITY', 'EQUITY') AND ({nz("b.NetAt")} <> 0 OR {nz("c.NetCompare")} <> 0)""",
          ["PeriodEnd", "CompareEnd"]),

    Query("qryProfitAt", "صافي ربح الفترات غير المقفلة حتى نهاية الفترة (مدين موجب)", f"""
SELECT {nz("Sum(b.NetAt)")} AS NetProfitSum
FROM qryBalanceAt AS b INNER JOIN Accounts AS a ON b.AccountCode = a.AccountCode
WHERE a.AccountType IN ('REVENUE', 'EXPENSE')""", ["PeriodEnd"]),

    Query("qryProfitCompare", "صافي ربح الفترات غير المقفلة حتى نهاية فترة المقارنة (مدين موجب)", f"""
SELECT {nz("Sum(c.NetCompare)")} AS NetCompareSum
FROM qryBalanceCompare AS c INNER JOIN Accounts AS a ON c.AccountCode = a.AccountCode
WHERE a.AccountType IN ('REVENUE', 'EXPENSE')""", ["CompareEnd"]),

    Query("qryBalanceItems", "بنود الميزانية بمجموعاتها، ومعها صافي الربح غير المقفل في الأرباح المحتجزة (32)", """
SELECT q.Level1Code AS ClassNo, q.Level2Code AS GroupCode, q.CurrentAmount AS CurrentValue, q.PriorAmount AS PriorValue
FROM qryBalanceAccounts AS q
UNION ALL
SELECT 3, 32, -x.NetProfitSum, -y.NetCompareSum
FROM qryProfitAt AS x, qryProfitCompare AS y""", ["PeriodEnd", "CompareEnd"]),

    Query("BalanceSheetQuery", "الميزانية العمومية في نهاية الفترة: الأصول = الخصوم + حقوق الملكية، مع فترة المقارنة", f"""
{_balance_sheet()}""", P + ["CompareStart", "CompareEnd"]),

    Query("OpeningBalancesReportQuery", "أرصدة أول المدة في بداية يوم PeriodStart: الحسابات، والعملاء، والموردون، والمخزون بالكمية والقيمة (docs/54)", """
SELECT 1 AS SectionNo, 'الحسابات' AS SectionName, CStr(a.AccountCode) AS ItemCode, a.AccountName AS ItemName,
       IIf(Sum(l.Debit) - Sum(l.Credit) > 0, Sum(l.Debit) - Sum(l.Credit), 0) AS DebitBalance,
       IIf(Sum(l.Debit) - Sum(l.Credit) < 0, Sum(l.Credit) - Sum(l.Debit), 0) AS CreditBalance, 0 AS ItemQty
FROM (JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)
     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode
WHERE e.EntryDate < QDate('PeriodStart')
GROUP BY a.AccountCode, a.AccountName
HAVING Round(Sum(l.Debit) - Sum(l.Credit), 2) <> 0
UNION ALL
SELECT 2, 'العملاء', CStr(c.CustomerID), c.CustomerName,
       IIf(Sum(g.Debit) - Sum(g.Credit) > 0, Sum(g.Debit) - Sum(g.Credit), 0),
       IIf(Sum(g.Debit) - Sum(g.Credit) < 0, Sum(g.Credit) - Sum(g.Debit), 0), 0
FROM qryCustomerLedger AS g INNER JOIN [@Customers] AS c ON g.CustomerID = c.CustomerID
WHERE g.EntryDate < QDate('PeriodStart')
GROUP BY c.CustomerID, c.CustomerName
HAVING Round(Sum(g.Debit) - Sum(g.Credit), 2) <> 0
UNION ALL
SELECT 3, 'الموردون', CStr(s.SupplierID), s.SupplierName,
       IIf(Sum(g.Debit) - Sum(g.Credit) > 0, Sum(g.Debit) - Sum(g.Credit), 0),
       IIf(Sum(g.Debit) - Sum(g.Credit) < 0, Sum(g.Credit) - Sum(g.Debit), 0), 0
FROM qrySupplierLedger AS g INNER JOIN [@Suppliers] AS s ON g.SupplierID = s.SupplierID
WHERE g.EntryDate < QDate('PeriodStart')
GROUP BY s.SupplierID, s.SupplierName
HAVING Round(Sum(g.Debit) - Sum(g.Credit), 2) <> 0
UNION ALL
SELECT 4, 'المخزون', p.ProductCode, p.ProductName, Round(Sum(t.Quantity * t.UnitCost), 2), 0, Sum(t.Quantity)
FROM InventoryTransactions AS t INNER JOIN Products AS p ON t.ProductID = p.ProductID
WHERE t.TransactionDate < QDate('PeriodStart')
GROUP BY p.ProductID, p.ProductCode, p.ProductName
HAVING Round(Sum(t.Quantity), 3) <> 0""", ["PeriodStart"]),

    Query("AccountTreeQuery", "شجرة الحسابات: كل حساب بمستواه ونوعه وهل يقبل القيود", f"""
SELECT a.AccountCode, a.AccountName, {ACCOUNT_TYPE_NAME} AS TypeName, a.AccountLevel, a.TreeKey,
       a.ParentCode, IIf(a.IsPosting, 'فرعي', 'رئيسي') AS KindName, a.IsPosting, a.IsActive
FROM [@Accounts] AS a
ORDER BY a.TreeKey"""),

    # ============================================================ INTEGRITY
    Query("qrySalesInvoiceLineTotals", "مجموع أسطر كل فاتورة بيع", """
SELECT SalesInvoiceID, Sum(LineTotal) AS LinesTotal
FROM SalesInvoiceDetails
GROUP BY SalesInvoiceID"""),

    Query("qryPurchaseInvoiceLineTotals", "مجموع أسطر كل فاتورة شراء", """
SELECT PurchaseInvoiceID, Sum(LineTotal) AS LinesTotal
FROM PurchaseInvoiceDetails
GROUP BY PurchaseInvoiceID"""),

    Query("qrySalesReturnedQty", "الكمية المرتجعة من كل سطر فاتورة بيع", """
SELECT SalesDetailID, Sum(Quantity) AS QtyReturned
FROM SalesReturnDetails
GROUP BY SalesDetailID"""),

    Query("qryPurchaseReturnedQty", "الكمية المرتجعة للمورد من كل سطر فاتورة شراء", """
SELECT PurchaseDetailID, Sum(Quantity) AS QtyReturned
FROM PurchaseReturnDetails
GROUP BY PurchaseDetailID"""),

    Query("IntegrityCheckQuery", "فحص سلامة البيانات: أي سطر هنا مشكلة يجب مراجعتها (النتيجة الفارغة = سليم)", f"""
SELECT 'STOCK_MISMATCH' AS IssueCode, 'الكمية المسجلة لا تطابق حركات المخزون' AS IssueText,
       'Products' AS SourceTable, p.ProductID AS RecordID,
       {nz("l.LedgerQty")} AS ExpectedValue, CCur(p.CurrentQuantity) AS ActualValue
FROM Products AS p LEFT JOIN qryProductLedger AS l ON p.ProductID = l.ProductID
WHERE p.CurrentQuantity <> {nz("l.LedgerQty")}
UNION ALL
SELECT 'NEGATIVE_STOCK', 'رصيد المنتج سالب', 'Products', p.ProductID, CCur(0),
       CCur(p.CurrentQuantity)
FROM Products AS p
WHERE p.CurrentQuantity < 0
UNION ALL
SELECT 'CUSTOMER_BALANCE', 'رصيد العميل المسجل لا يطابق الحركات', 'Customers', b.CustomerID,
       CCur(b.Balance), CCur(b.CachedBalance)
FROM CustomerBalanceQuery AS b
WHERE b.Balance <> b.CachedBalance
UNION ALL
SELECT 'SUPPLIER_BALANCE', 'رصيد المورد المسجل لا يطابق الحركات', 'Suppliers', b.SupplierID,
       CCur(b.Balance), CCur(b.CachedBalance)
FROM SupplierBalanceQuery AS b
WHERE b.Balance <> b.CachedBalance
UNION ALL
SELECT 'SALE_TOTAL', 'إجمالي فاتورة البيع لا يساوي مجموع أسطرها', 'SalesInvoices',
       h.SalesInvoiceID, {nz("t.LinesTotal")}, CCur(h.TotalAmount)
FROM SalesInvoices AS h LEFT JOIN qrySalesInvoiceLineTotals AS t
     ON h.SalesInvoiceID = t.SalesInvoiceID
WHERE h.TotalAmount <> {nz("t.LinesTotal")} OR t.SalesInvoiceID Is Null
UNION ALL
SELECT 'PURCHASE_TOTAL', 'إجمالي فاتورة الشراء لا يساوي مجموع أسطرها', 'PurchaseInvoices',
       h.PurchaseInvoiceID, {nz("t.LinesTotal")}, CCur(h.TotalAmount)
FROM PurchaseInvoices AS h LEFT JOIN qryPurchaseInvoiceLineTotals AS t
     ON h.PurchaseInvoiceID = t.PurchaseInvoiceID
WHERE h.TotalAmount <> {nz("t.LinesTotal")} OR t.PurchaseInvoiceID Is Null
UNION ALL
SELECT 'CREDIT_NOT_ALLOWED', 'بيع آجل لعميل غير مسموح له بالآجل', 'SalesInvoices',
       h.SalesInvoiceID, CCur(0), CCur(h.RemainingAmount)
FROM SalesInvoices AS h INNER JOIN Customers AS c ON h.CustomerID = c.CustomerID
WHERE h.RemainingAmount > 0 AND c.AllowCredit = 0
UNION ALL
SELECT 'RETURN_CUSTOMER', 'عميل المرتجع يختلف عن عميل الفاتورة الأصلية', 'SalesReturns',
       r.SalesReturnID, CCur(h.CustomerID), CCur(r.CustomerID)
FROM SalesReturns AS r INNER JOIN SalesInvoices AS h ON r.SalesInvoiceID = h.SalesInvoiceID
WHERE r.CustomerID <> h.CustomerID
UNION ALL
SELECT 'RETURN_LINE_INVOICE', 'سطر المرتجع من فاتورة غير فاتورة المرتجع', 'SalesReturnDetails',
       d.ReturnDetailID, CCur(r.SalesInvoiceID), CCur(o.SalesInvoiceID)
FROM (SalesReturnDetails AS d INNER JOIN SalesReturns AS r ON d.SalesReturnID = r.SalesReturnID)
     INNER JOIN SalesInvoiceDetails AS o ON d.SalesDetailID = o.SalesDetailID
WHERE o.SalesInvoiceID <> r.SalesInvoiceID
UNION ALL
SELECT 'RETURN_LINE_PRODUCT', 'منتج سطر المرتجع يختلف عن منتج السطر الأصلي', 'SalesReturnDetails',
       d.ReturnDetailID, CCur(o.ProductID), CCur(d.ProductID)
FROM SalesReturnDetails AS d INNER JOIN SalesInvoiceDetails AS o
     ON d.SalesDetailID = o.SalesDetailID
WHERE d.ProductID <> o.ProductID
UNION ALL
SELECT 'SALE_RETURN_QTY', 'الكمية المرتجعة أكبر من الكمية المباعة', 'SalesInvoiceDetails',
       o.SalesDetailID, CCur(o.Quantity), CCur(q.QtyReturned)
FROM SalesInvoiceDetails AS o INNER JOIN qrySalesReturnedQty AS q
     ON o.SalesDetailID = q.SalesDetailID
WHERE q.QtyReturned > o.Quantity
UNION ALL
SELECT 'PURCHASE_RETURN_QTY', 'الكمية المرتجعة للمورد أكبر من الكمية المشتراة', 'PurchaseInvoiceDetails',
       o.PurchaseDetailID, CCur(o.Quantity), CCur(q.QtyReturned)
FROM PurchaseInvoiceDetails AS o INNER JOIN qryPurchaseReturnedQty AS q
     ON o.PurchaseDetailID = q.PurchaseDetailID
WHERE q.QtyReturned > o.Quantity
ORDER BY IssueCode, RecordID"""),
]


# --------------------------------------------------------------------------
# Test fixture: a small, fully posted business history.
# Values: Ref("KEY") = id of an earlier fixture row, Day(n, h) = n days ago at h:00.
# --------------------------------------------------------------------------
@dataclass(frozen=True)
class Ref:
    key: str


@dataclass(frozen=True)
class Day:
    days_ago: int
    hour: int = 0


@dataclass
class Row:
    key: str
    table: str
    values: Dict[str, object]


def _inv_tx(key, day, product, type_id, qty, cost, after, ref_type, ref_key, ref_no):
    return Row(key, "InventoryTransactions", {
        "TransactionDate": day, "ProductID": Ref(product), "TransactionTypeID": type_id,
        "Quantity": qty, "UnitCost": cost, "QuantityAfter": after, "ReferenceType": ref_type,
        "ReferenceID": Ref(ref_key) if ref_key else None, "ReferenceNumber": ref_no,
        "EmployeeID": 1})


FIXTURE: List[Row] = [
    # Treasury: main safe 10000 and a cashier box 500 (opening balances 60 days ago)
    Row("BOXM", "CashBoxes", {"BoxName": "TEST الخزينة", "BoxType": "MAIN", "OpeningBalance": 10000,
                              "OpeningDate": Day(60)}),
    Row("BOXC", "CashBoxes", {"BoxName": "TEST صندوق كاشير", "BoxType": "CASHIER", "OpeningBalance": 500,
                              "OpeningDate": Day(60)}),
    Row("S1", "Suppliers", {"SupplierName": "TEST مورد", "OpeningBalance": 0,
                            "CurrentBalance": 2855, "CreatedAt": Day(120)}),
    Row("C2", "Customers", {"CustomerName": "TEST عميل آجل", "OpeningBalance": 50,
                            "CurrentBalance": 164, "AllowCredit": True, "CreatedAt": Day(90)}),
    Row("CAT2", "Categories", {"CategoryName": "TEST مواد غذائية"}),
    Row("P1", "Products", {"ProductCode": "TEST-P1", "ProductName": "TEST منتج 1", "CategoryID": 1,
                           "UnitID": 1, "PurchasePrice": 60, "AverageCost": 60, "SellingPrice": 115,
                           "CurrentQuantity": 83, "MinimumQuantity": 5, "SupplierID": Ref("S1"),
                           "CreatedAt": Day(120)}),
    Row("P2", "Products", {"ProductCode": "TEST-P2", "ProductName": "TEST منتج 2",
                           "CategoryID": Ref("CAT2"), "UnitID": 1, "PurchasePrice": 10,
                           "AverageCost": 10, "SellingPrice": 23, "CurrentQuantity": 186,
                           "MinimumQuantity": 200, "SupplierID": Ref("S1"), "CreatedAt": Day(120)}),
    Row("P3", "Products", {"ProductCode": "TEST-P3", "ProductName": "TEST منتج 3", "CategoryID": 1,
                           "UnitID": 1, "PurchasePrice": 10, "AverageCost": 10, "SellingPrice": 20,
                           "CurrentQuantity": 20, "MinimumQuantity": 0, "CreatedAt": Day(120)}),
    _inv_tx("T1", Day(60, 8), "P3", 8, 20, 10, 20, "MANUAL", None, "TEST-OPEN"),

    # Purchase 100 x P1 @60 and 200 x P2 @10, VAT 15%, paid 5000 of 9200
    Row("PUR1", "PurchaseInvoices", {
        "InvoiceNumber": "TEST-PUR-1", "SupplierInvoiceNo": "S-100", "InvoiceDate": Day(50, 9),
        "SupplierID": Ref("S1"), "EmployeeID": 1, "PaymentType": "CREDIT", "PaymentMethodID": 1,
        "SubTotal": 8000, "Discount": 0, "TaxableAmount": 8000, "Tax": 1200, "TotalAmount": 9200,
        "PaidAmount": 5000, "RemainingAmount": 4200, "CashBoxID": Ref("BOXM")}),
    Row("PUR1L1", "PurchaseInvoiceDetails", {
        "PurchaseInvoiceID": Ref("PUR1"), "LineNumber": 1, "ProductID": Ref("P1"), "Quantity": 100,
        "UnitCost": 60, "Discount": 0, "NetAmount": 6000, "VATRate": 0.15, "Tax": 900,
        "LineTotal": 6900}),
    Row("PUR1L2", "PurchaseInvoiceDetails", {
        "PurchaseInvoiceID": Ref("PUR1"), "LineNumber": 2, "ProductID": Ref("P2"), "Quantity": 200,
        "UnitCost": 10, "Discount": 0, "NetAmount": 2000, "VATRate": 0.15, "Tax": 300,
        "LineTotal": 2300}),
    _inv_tx("T2", Day(50, 9), "P1", 1, 100, 60, 100, "PURCHASE", "PUR1", "TEST-PUR-1"),
    _inv_tx("T3", Day(50, 9), "P2", 1, 200, 10, 200, "PURCHASE", "PUR1", "TEST-PUR-1"),

    # Old cash sale (outside the 30-day test period): 5 x P2 @23 incl. VAT
    Row("INV0", "SalesInvoices", {
        "InvoiceNumber": "TEST-INV-0", "InvoiceDate": Day(45, 10), "CustomerID": 1,
        "EmployeeID": 1, "PaymentType": "CASH", "PaymentMethodID": 1, "SubTotal": 100,
        "Discount": 0, "TaxableAmount": 100, "Tax": 15, "TotalAmount": 115, "PaidAmount": 115,
        "RemainingAmount": 0, "AmountTendered": 115, "ChangeDue": 0, "CashBoxID": Ref("BOXC")}),
    Row("INV0L1", "SalesInvoiceDetails", {
        "SalesInvoiceID": Ref("INV0"), "LineNumber": 1, "ProductID": Ref("P2"), "Quantity": 5,
        "UnitPrice": 20, "Discount": 0, "NetAmount": 100, "VATRate": 0.15, "Tax": 15,
        "LineTotal": 115, "UnitCost": 10}),
    _inv_tx("T4", Day(45, 10), "P2", 2, -5, 10, 195, "SALE", "INV0", "TEST-INV-0"),

    # Cash sale: 10 x P1 @115 incl. VAT -> net 1000, VAT 150
    Row("INV1", "SalesInvoices", {
        "InvoiceNumber": "TEST-INV-1", "InvoiceDate": Day(10, 11), "CustomerID": 1,
        "EmployeeID": 1, "PaymentType": "CASH", "PaymentMethodID": 1, "SubTotal": 1000,
        "Discount": 0, "TaxableAmount": 1000, "Tax": 150, "TotalAmount": 1150,
        "PaidAmount": 1150, "RemainingAmount": 0, "AmountTendered": 1200, "ChangeDue": 50,
        "CashBoxID": Ref("BOXC")}),
    Row("INV1L1", "SalesInvoiceDetails", {
        "SalesInvoiceID": Ref("INV1"), "LineNumber": 1, "ProductID": Ref("P1"), "Quantity": 10,
        "UnitPrice": 100, "Discount": 0, "NetAmount": 1000, "VATRate": 0.15, "Tax": 150,
        "LineTotal": 1150, "UnitCost": 60}),
    _inv_tx("T5", Day(10, 11), "P1", 2, -10, 60, 90, "SALE", "INV1", "TEST-INV-1"),

    # Credit sale to C2: 2 x P1 + 10 x P2 = 460, paid 100
    Row("INV2", "SalesInvoices", {
        "InvoiceNumber": "TEST-INV-2", "InvoiceDate": Day(5, 12), "CustomerID": Ref("C2"),
        "EmployeeID": 1, "PaymentType": "CREDIT", "PaymentMethodID": 1, "SubTotal": 400,
        "Discount": 0, "TaxableAmount": 400, "Tax": 60, "TotalAmount": 460, "PaidAmount": 100,
        "RemainingAmount": 360, "AmountTendered": 100, "ChangeDue": 0, "CashBoxID": Ref("BOXC")}),
    Row("INV2L1", "SalesInvoiceDetails", {
        "SalesInvoiceID": Ref("INV2"), "LineNumber": 1, "ProductID": Ref("P1"), "Quantity": 2,
        "UnitPrice": 100, "Discount": 0, "NetAmount": 200, "VATRate": 0.15, "Tax": 30,
        "LineTotal": 230, "UnitCost": 60}),
    Row("INV2L2", "SalesInvoiceDetails", {
        "SalesInvoiceID": Ref("INV2"), "LineNumber": 2, "ProductID": Ref("P2"), "Quantity": 10,
        "UnitPrice": 20, "Discount": 0, "NetAmount": 200, "VATRate": 0.15, "Tax": 30,
        "LineTotal": 230, "UnitCost": 10}),
    _inv_tx("T6", Day(5, 12), "P1", 2, -2, 60, 88, "SALE", "INV2", "TEST-INV-2"),
    _inv_tx("T7", Day(5, 12), "P2", 2, -10, 10, 185, "SALE", "INV2", "TEST-INV-2"),

    # Payments
    Row("PAY1", "SupplierPayments", {
        "PaymentNumber": "TEST-PAY-1", "SupplierID": Ref("S1"), "PaymentDate": Day(4, 10),
        "Amount": 1000, "PaymentMethodID": 3, "EmployeeID": 1}),
    Row("RCV1", "CustomerPayments", {
        "PaymentNumber": "TEST-RCV-1", "CustomerID": Ref("C2"), "PaymentDate": Day(3, 10),
        "Amount": 200, "PaymentMethodID": 1, "EmployeeID": 1, "CashBoxID": Ref("BOXC")}),

    # C2 returns 2 x P2 (back to stock), credited to the account
    Row("CRN1", "SalesReturns", {
        "ReturnNumber": "TEST-CRN-1", "ReturnDate": Day(2, 13), "SalesInvoiceID": Ref("INV2"),
        "CustomerID": Ref("C2"), "EmployeeID": 1, "Reason": "TEST إرجاع العميل",
        "RefundType": "CREDIT", "SubTotal": 40, "Discount": 0, "TaxableAmount": 40, "Tax": 6,
        "TotalAmount": 46, "RefundedAmount": 0}),
    Row("CRN1L1", "SalesReturnDetails", {
        "SalesReturnID": Ref("CRN1"), "SalesDetailID": Ref("INV2L2"), "ProductID": Ref("P2"),
        "Quantity": 2, "UnitPrice": 20, "Discount": 0, "NetAmount": 40, "VATRate": 0.15,
        "Tax": 6, "LineTotal": 46, "UnitCost": 10, "ReturnToStock": True}),
    _inv_tx("T8", Day(2, 13), "P2", 4, 2, 10, 187, "SALES_RETURN", "CRN1", "TEST-CRN-1"),

    # 5 x P1 returned to the supplier, deducted from the supplier balance
    Row("PRT1", "PurchaseReturns", {
        "ReturnNumber": "TEST-PRT-1", "ReturnDate": Day(1, 10), "PurchaseInvoiceID": Ref("PUR1"),
        "SupplierID": Ref("S1"), "EmployeeID": 1, "Reason": "TEST عيب مصنعي",
        "RefundType": "CREDIT", "SubTotal": 300, "Discount": 0, "TaxableAmount": 300, "Tax": 45,
        "TotalAmount": 345, "RefundedAmount": 0}),
    Row("PRT1L1", "PurchaseReturnDetails", {
        "PurchaseReturnID": Ref("PRT1"), "PurchaseDetailID": Ref("PUR1L1"), "ProductID": Ref("P1"),
        "Quantity": 5, "UnitCost": 60, "Discount": 0, "NetAmount": 300, "VATRate": 0.15,
        "Tax": 45, "LineTotal": 345}),
    _inv_tx("T9", Day(1, 10), "P1", 3, -5, 60, 83, "PURCHASE_RETURN", "PRT1", "TEST-PRT-1"),

    # 1 x P2 damaged (manual stock-out)
    _inv_tx("T10", Day(1, 15), "P2", 6, -1, 10, 186, "MANUAL", None, "TEST-ADJ-1"),

    # An open stocktake (not posted, so no stock movement): P1 counted 80, P2 not counted yet
    Row("CNT1", "StockCounts", {"CountNumber": "TEST-CNT-1", "CountDate": Day(1, 18),
                                "Status": "OPEN", "EmployeeID": 1}),
    Row("CNT1L1", "StockCountDetails", {
        "StockCountID": Ref("CNT1"), "ProductID": Ref("P1"), "SystemQuantity": 83,
        "ActualQuantity": 80, "Difference": -3, "UnitCost": 60, "DifferenceValue": -180}),
    Row("CNT1L2", "StockCountDetails", {
        "StockCountID": Ref("CNT1"), "ProductID": Ref("P2"), "SystemQuantity": 186,
        "ActualQuantity": None, "Difference": 0, "UnitCost": 10, "DifferenceValue": 0}),

    # Expenses: electricity inside the period, rent outside it
    Row("EXP1", "Expenses", {
        "ExpenseNumber": "TEST-EXP-1", "ExpenseDate": Day(6), "ExpenseTypeID": 2, "Amount": 200,
        "Tax": 30, "TotalAmount": 230, "PaymentMethodID": 1, "Description": "TEST كهرباء",
        "EmployeeID": 1, "CashBoxID": Ref("BOXC")}),
    Row("EXP2", "Expenses", {
        "ExpenseNumber": "TEST-EXP-2", "ExpenseDate": Day(40), "ExpenseTypeID": 1, "Amount": 1000,
        "Tax": 0, "TotalAmount": 1000, "PaymentMethodID": 3, "Description": "TEST إيجار",
        "EmployeeID": 1}),

    # Cash voucher for an expense (35 days ago): 50 out of the cashier box, recorded as an expense
    Row("EXPV", "Expenses", {
        "ExpenseNumber": "TEST-EXP-V", "ExpenseDate": Day(35), "ExpenseTypeID": 9, "Amount": 50,
        "Tax": 0, "TotalAmount": 50, "PaymentMethodID": 1, "Description": "TEST نثريات", "EmployeeID": 1}),
    Row("V1", "CashVouchers", {
        "VoucherNumber": "TEST-COT-1", "VoucherDate": Day(35, 12), "VoucherType": "OUT",
        "CashBoxID": Ref("BOXC"), "Category": "EXPENSE", "Amount": 50, "PartyName": "TEST محل",
        "ExpenseID": Ref("EXPV"), "EmployeeID": 1}),
    # Cashier closing 4 days ago: book 500 + 115 + 1150 + 100 - 230 - 50 = 1585, counted 1570
    # (shortage 15), 1000 moved to the main safe, 570 kept as float
    Row("CL1", "CashClosings", {
        "ClosingNumber": "TEST-CLS-1", "ClosingDate": Day(4, 18), "CashBoxID": Ref("BOXC"),
        "EmployeeID": 1, "OpeningBalance": 0, "CashIn": 1865, "CashOut": 280,
        "ExpectedBalance": 1585, "CountedAmount": 1570, "Difference": -15, "Destination": "MAIN",
        "ToCashBoxID": Ref("BOXM"), "TransferAmount": 1000, "KeptAmount": 570}),
    Row("V2", "CashVouchers", {
        "VoucherNumber": "TEST-COT-2", "VoucherDate": Day(4, 18), "VoucherType": "OUT",
        "CashBoxID": Ref("BOXC"), "Category": "SHORTAGE", "Amount": 15, "ClosingID": Ref("CL1"),
        "EmployeeID": 1}),
    Row("V3", "CashVouchers", {
        "VoucherNumber": "TEST-TRF-1", "VoucherDate": Day(4, 18), "VoucherType": "TRANSFER",
        "CashBoxID": Ref("BOXC"), "ToCashBoxID": Ref("BOXM"), "Category": "TRANSFER", "Amount": 1000,
        "ClosingID": Ref("CL1"), "EmployeeID": 1}),
    # Owner puts in 2000, later takes 300
    Row("V4", "CashVouchers", {
        "VoucherNumber": "TEST-CIN-1", "VoucherDate": Day(2, 9), "VoucherType": "IN",
        "CashBoxID": Ref("BOXM"), "Category": "OWNER", "Amount": 2000, "PartyName": "TEST المالك",
        "EmployeeID": 1}),
    Row("V5", "CashVouchers", {
        "VoucherNumber": "TEST-COT-3", "VoucherDate": Day(1, 12), "VoucherType": "OUT",
        "CashBoxID": Ref("BOXM"), "Category": "OWNER", "Amount": 300, "PartyName": "TEST المالك",
        "EmployeeID": 1}),
    # Manual entry 3 days ago: salaries of the month accrued (3000 = 2500 to pay + 500 social insurance)
    Row("MJ1", "ManualEntries", {
        "EntryNumber": "TEST-MJ-1", "EntryDate": Day(3), "Description": "TEST رواتب الشهر المستحقة",
        "TotalAmount": 3000, "EmployeeID": 1}),
    Row("MJ1A", "ManualEntryLines", {"ManualEntryID": Ref("MJ1"), "LineNumber": 1, "AccountCode": 5500,
                                     "Debit": 3000, "Credit": 0}),
    Row("MJ1B", "ManualEntryLines", {"ManualEntryID": Ref("MJ1"), "LineNumber": 2, "AccountCode": 2310,
                                     "Debit": 0, "Credit": 2500, "LineText": "TEST صافي الرواتب"}),
    Row("MJ1C", "ManualEntryLines", {"ManualEntryID": Ref("MJ1"), "LineNumber": 3, "AccountCode": 2320,
                                     "Debit": 0, "Credit": 500}),
]

# Test period: the last 30 days including today
PERIOD_START_DAYS_AGO = 30


@dataclass
class Check:
    label: str
    sql: str            # may contain {ref:KEY} and {day:N}
    expected: float
    params: Optional[Dict[str, str]] = None   # TempVars set before the check (values are fixture keys)


CHECKS: List[Check] = [
    # Stock (spec: buy 100, sell 10 -> 90; further movements bring P1 to 83)
    Check("رصيد المنتج 1 = 100 شراء − 10 − 2 بيع − 5 مرتجع شراء = 83",
          "SELECT CurrentQuantity FROM StockBalanceQuery WHERE ProductID = {ref:P1}", 83),
    Check("رصيد المنتج 1 من دفتر الحركات = 83",
          "SELECT LedgerQuantity FROM StockBalanceQuery WHERE ProductID = {ref:P1}", 83),
    Check("رصيد المنتج 2 = 200 − 5 − 10 + 2 − 1 = 186",
          "SELECT LedgerQuantity FROM StockBalanceQuery WHERE ProductID = {ref:P2}", 186),
    Check("لا توجد فروقات بين الكمية المسجلة والحركات",
          "SELECT COUNT(*) FROM StockBalanceQuery WHERE QuantityMismatch <> 0", 0),
    Check("قيمة مخزون المنتج 1 بالتكلفة = 83 × 60",
          "SELECT StockCostValue FROM StockBalanceQuery WHERE ProductID = {ref:P1}", 4980),
    Check("منخفض المخزون: منتج واحد فقط",
          "SELECT COUNT(*) FROM LowStockQuery", 1),
    Check("منخفض المخزون: المنتج 2 (186 ≤ 200)",
          "SELECT ShortageQty FROM LowStockQuery WHERE ProductID = {ref:P2}", 14),
    Check("طباعة فاتورة الشراء: سطران",
          "SELECT COUNT(*) FROM qryPurchaseDocPrint WHERE DocKind = 'PURCHASE' AND DocID = {ref:PUR1}", 2),
    Check("طباعة مرتجع الشراء: رقم السطر الأصلي ورقم الفاتورة الأصلية",
          "SELECT COUNT(*) FROM qryPurchaseDocPrint WHERE DocKind = 'RETURN' AND DocID = {ref:PRT1} "
          "AND LineNumber = 1 AND OriginalNumber = 'TEST-PUR-1' AND RemainingAmount = 345", 1),
    Check("طباعة سند الصرف: المبلغ وطريقة الدفع",
          "SELECT Amount FROM qryVoucherPrint WHERE DocKind = 'PAYMENT' AND DocID = {ref:PAY1}", 1000),
    Check("طباعة سند القبض",
          "SELECT COUNT(*) FROM qryVoucherPrint WHERE DocKind = 'RECEIPT' AND DocID = {ref:RCV1}", 1),
    Check("الجرد المفتوح: عجز المنتج 1 = −3 × 60",
          "SELECT DifferenceValue FROM StockCountQuery WHERE ProductID = {ref:P1}", -180),
    Check("الجرد المفتوح: صنف واحد لم يُعدّ بعد",
          "SELECT COUNT(*) FROM StockCountQuery WHERE ActualQuantity Is Null", 1),
    Check("غير المتحركة: منتج واحد",
          "SELECT COUNT(*) FROM SlowMovingProductsQuery", 1),
    Check("غير المتحركة: المنتج 3 بقيمة 200",
          "SELECT StockCostValue FROM SlowMovingProductsQuery WHERE ProductID = {ref:P3}", 200),
    Check("المخزون حسب التصنيف: تصنيف عام = 83 + 20",
          "SELECT TotalQuantity FROM StockByCategoryQuery WHERE CategoryID = 1", 103),
    Check("المخزون حسب التصنيف: قيمة تصنيف عام = 4980 + 200",
          "SELECT StockCostValue FROM StockByCategoryQuery WHERE CategoryID = 1", 5180),
    Check("المخزون حسب التصنيف: قيمة التصنيف 2 = 186 × 10",
          "SELECT StockCostValue FROM StockByCategoryQuery WHERE CategoryID = {ref:CAT2}", 1860),
    Check("حركة المنتج 2: رصيد أول المدة = 195",
          "SELECT NetQty FROM ProductMovementQuery WHERE SortKey = 0", 195,
          {"ProductID": "P2"}),
    Check("حركة المنتج 2: 3 حركات + سطر الرصيد السابق",
          "SELECT COUNT(*) FROM ProductMovementQuery", 4, {"ProductID": "P2"}),
    Check("حركة المنتج 2: الرصيد الختامي = 186",
          "SELECT Sum(NetQty) FROM ProductMovementQuery", 186, {"ProductID": "P2"}),

    # Sales
    Check("المبيعات اليومية: يوم الفاتورة الآجلة = 460",
          "SELECT NetSalesTotal FROM DailySalesQuery WHERE SaleDate = DateValue({day:5})", 460),
    Check("المبيعات اليومية: الآجل في نفس اليوم = 460",
          "SELECT CreditSales FROM DailySalesQuery WHERE SaleDate = DateValue({day:5})", 460),
    Check("المبيعات اليومية: يوم الفاتورة النقدية = 1150 نقدًا",
          "SELECT CashSales FROM DailySalesQuery WHERE SaleDate = DateValue({day:10})", 1150),
    Check("المبيعات اليومية: يوم المرتجع = −46",
          "SELECT NetSalesTotal FROM DailySalesQuery WHERE SaleDate = DateValue({day:2})", -46),
    Check("المبيعات الشهرية: صافي كل الأشهر = 100 + 1000 + 400 − 40",
          "SELECT Sum(NetSalesExVAT) FROM MonthlySalesQuery", 1460),
    Check("المبيعات الشهرية: مجمل ربح كل الأشهر = 1460 − 850",
          "SELECT Sum(GrossProfit) FROM MonthlySalesQuery", 610),
    Check("المبيعات خلال الفترة: فاتورتان ومرتجع",
          "SELECT COUNT(*) FROM SalesByPeriodQuery", 3),
    Check("المبيعات خلال الفترة: الإجمالي = 1150 + 460 − 46",
          "SELECT Sum(GrossAmount) FROM SalesByPeriodQuery", 1564),
    Check("المبيعات حسب المنتج: المنتج 1 صافي كمية 12",
          "SELECT NetQty FROM SalesByProductQuery WHERE ProductID = {ref:P1}", 12),
    Check("المبيعات حسب المنتج: ربح المنتج 1 = 1200 − 720",
          "SELECT GrossProfit FROM SalesByProductQuery WHERE ProductID = {ref:P1}", 480),
    Check("المبيعات حسب المنتج: المنتج 2 مرتجع 2",
          "SELECT QtyReturned FROM SalesByProductQuery WHERE ProductID = {ref:P2}", 2),
    Check("المبيعات حسب المنتج: صافي مبيعات المنتج 2 = 200 − 40",
          "SELECT NetSales FROM SalesByProductQuery WHERE ProductID = {ref:P2}", 160),
    Check("المبيعات حسب التصنيف: المجموع = المبيعات حسب المنتج",
          "SELECT (SELECT Sum(CategoryTotal) FROM SalesByCategoryQuery) - "
          "(SELECT Sum(SalesTotal) FROM SalesByProductQuery) FROM Settings", 0),
    Check("المبيعات حسب التصنيف: صافي الكمية = 12 + 8",
          "SELECT Sum(CategoryQty) FROM SalesByCategoryQuery", 20),
    Check("الأكثر مبيعًا: المنتج 1",
          "SELECT TOP 1 ProductID FROM BestSellingProductsQuery ORDER BY NetQty DESC, NetSales DESC",
          "ref:P1"),
    Check("الأقل مبيعًا: المنتج 3 (لم يُبع)",
          "SELECT TOP 1 ProductID FROM LeastSellingProductsQuery ORDER BY NetQtySold, ProductName",
          "ref:P3"),

    # Purchases
    Check("المشتريات خلال الفترة: مرتجع الشراء فقط",
          "SELECT COUNT(*) FROM PurchasesQuery", 1),
    Check("المشتريات خلال الفترة: −345",
          "SELECT Sum(GrossAmount) FROM PurchasesQuery", -345),

    # Customers / suppliers
    Check("رصيد العميل الآجل = 50 + 460 − 100 − 46 − 200",
          "SELECT Balance FROM CustomerBalanceQuery WHERE CustomerID = {ref:C2}", 164),
    Check("رصيد العميل النقدي = 0",
          "SELECT Balance FROM CustomerBalanceQuery WHERE CustomerID = 1", 0),
    Check("العملاء المدينون: عميل واحد",
          "SELECT COUNT(*) FROM CustomersWithDebtQuery", 1),
    Check("كشف العميل: الرصيد السابق = 50",
          "SELECT Debit FROM CustomerStatementQuery WHERE SortKey = 0", 50, {"CustomerID": "C2"}),
    Check("كشف العميل: رصيد سابق + 3 حركات",
          "SELECT COUNT(*) FROM CustomerStatementQuery", 4, {"CustomerID": "C2"}),
    Check("كشف العميل: الرصيد الختامي = 164",
          "SELECT Sum(Debit) - Sum(Credit) FROM CustomerStatementQuery", 164, {"CustomerID": "C2"}),
    Check("رصيد المورد = 9200 − 5000 − 1000 − 345",
          "SELECT Balance FROM SupplierBalanceQuery WHERE SupplierID = {ref:S1}", 2855),
    Check("كشف المورد: الرصيد السابق = 4200",
          "SELECT Credit FROM SupplierStatementQuery WHERE SortKey = 0", 4200, {"SupplierID": "S1"}),
    Check("كشف المورد: الرصيد الختامي = 2855",
          "SELECT Sum(Credit) - Sum(Debit) FROM SupplierStatementQuery", 2855, {"SupplierID": "S1"}),

    # Expenses
    Check("المصروفات خلال الفترة: مصروف واحد",
          "SELECT COUNT(*) FROM ExpensesQuery", 1),
    Check("المصروفات خلال الفترة: 230 شامل الضريبة",
          "SELECT Sum(TotalAmount) FROM ExpensesQuery", 230),
    Check("المصروفات حسب النوع: الكهرباء 200",
          "SELECT AmountExVAT FROM ExpensesByTypeQuery", 200),

    # Profit (spec section 11)
    Check("الأرباح: صافي المبيعات = 1000 + 400 − 40",
          "SELECT NetSales FROM ProfitQuery", 1360),
    Check("الأرباح: تكلفة المبيعات = 600 + 220 − 20",
          "SELECT CostOfSales FROM ProfitQuery", 800),
    Check("الأرباح: مجمل الربح = 1360 − 800",
          "SELECT GrossProfit FROM ProfitQuery", 560),
    Check("الأرباح: فروقات المخزون = −10 (منتج تالف)",
          "SELECT InventoryAdjustments FROM ProfitQuery", -10),
    Check("الأرباح: المصروفات = 200",
          "SELECT TotalExpenses FROM ProfitQuery", 200),
    Check("الأرباح: صافي الربح = 560 − 10 − 200",
          "SELECT NetProfit FROM ProfitQuery", 350),

    # VAT
    Check("الضريبة: ضريبة المخرجات = 150 + 60 − 6",
          "SELECT OutputVAT FROM VatSummaryQuery", 204),
    Check("الضريبة: ضريبة المدخلات = −45 (مرتجع شراء) + 30 (مصروف)",
          "SELECT InputVAT FROM VatSummaryQuery", -15),
    Check("الضريبة: الصافي المستحق = 204 + 15",
          "SELECT NetVATDue FROM VatSummaryQuery", 219),

    # VAT return (the boxes of the form)
    Check("الإقرار الضريبي: ضريبة المبيعات الخاضعة (الخانة 1) = ضريبة المخرجات",
          "SELECT SalesStdVAT FROM qryVatReturnTotals", 204),
    Check("الإقرار الضريبي: ضريبة المشتريات والمصروفات (الخانة 7) = ضريبة المدخلات",
          "SELECT PurchStdVAT FROM qryVatReturnTotals", -15),
    Check("الإقرار الضريبي: صافي المبيعات الخاضعة (الخانة 1 مع التعديلات) = صافي المبيعات",
          "SELECT SalesStdAmount + SalesStdAdjust + SalesZeroAmount + SalesZeroAdjust + SalesExemptAmount + "
          "SalesExemptAdjust FROM qryVatReturnTotals", 1360),

    # Printing
    Check("طباعة الفاتورة الآجلة: سطران",
          "SELECT COUNT(*) FROM qrySalesDocPrint WHERE DocKind = 'SALE' AND DocID = {ref:INV2}", 2),
    Check("طباعة الفاتورة الآجلة: مجموع الأسطر = 460",
          "SELECT Sum(LineTotal) FROM qrySalesDocPrint WHERE DocKind = 'SALE' AND DocID = {ref:INV2}", 460),
    Check("طباعة الإشعار الدائن: سطر واحد بقيمة 46",
          "SELECT Sum(LineTotal) FROM qrySalesDocPrint WHERE DocKind = 'RETURN' AND DocID = {ref:CRN1}", 46),

    # Treasury
    Check("رصيد صندوق الكاشير = 500 + 115 + 1150 + 100 + 200 − 230 − 50 − 15 − 1000",
          "SELECT Balance FROM CashBoxBalanceQuery WHERE CashBoxID = {ref:BOXC}", 770),
    Check("رصيد الخزينة = 10000 − 5000 + 1000 + 2000 − 300",
          "SELECT Balance FROM CashBoxBalanceQuery WHERE CashBoxID = {ref:BOXM}", 7700),
    Check("الصناديق المسجلة بدون حركة رصيدها صفر",
          "SELECT Sum(Balance) FROM CashBoxBalanceQuery WHERE CashBoxID <= 2", 0),
    Check("حركة صندوق الكاشير: رصيد أول المدة = 500 + 115 − 50",
          "SELECT AmountIn FROM CashStatementQuery WHERE SortKey = 0", 565, {"CashBoxID": "BOXC"}),
    Check("حركة صندوق الكاشير: 6 حركات في الفترة",
          "SELECT COUNT(*) FROM CashStatementQuery WHERE SortKey = 1", 6, {"CashBoxID": "BOXC"}),
    Check("حركة صندوق الكاشير: رصيد آخر المدة = 770",
          "SELECT Sum(AmountIn) - Sum(AmountOut) FROM CashStatementQuery", 770, {"CashBoxID": "BOXC"}),
    Check("حركة الخزينة: التحويل من الكاشير داخل = 1000",
          "SELECT AmountIn FROM CashStatementQuery WHERE MoveType = 'TRANSFER_IN'", 1000,
          {"CashBoxID": "BOXM"}),
    Check("يومية صندوق الكاشير يوم التصفية: رصيد أول اليوم = 565 + 1150 + 100 − 230",
          "SELECT OpeningBalance FROM CashDailyQuery WHERE CashDay = DateValue({day:4})", 1585,
          {"CashBoxID": "BOXC"}),
    Check("يومية صندوق الكاشير يوم التصفية: المدفوعات = 15 عجز + 1000 تحويل",
          "SELECT Payments FROM CashDailyQuery WHERE CashDay = DateValue({day:4})", 1015,
          {"CashBoxID": "BOXC"}),
    Check("يومية صندوق الكاشير يوم التصفية: رصيد آخر اليوم = 570",
          "SELECT ClosingBalance FROM CashDailyQuery WHERE CashDay = DateValue({day:4})", 570,
          {"CashBoxID": "BOXC"}),
    Check("يومية صندوق الكاشير: آخر يوم = الرصيد الحالي",
          "SELECT ClosingBalance FROM CashDailyQuery WHERE CashDay = DateValue({day:3})", 770,
          {"CashBoxID": "BOXC"}),
    Check("تصفيات الكاشير خلال الفترة: تصفية واحدة بعجز 15",
          "SELECT Difference FROM CashClosingsQuery", -15, {"CashBoxID": "BOXC"}),
    Check("طباعة سند صرف المصروف: نوع المصروف",
          "SELECT COUNT(*) FROM qryCashVoucherPrint WHERE DocID = {ref:V1} AND ExpenseTypeName = 'مصروفات أخرى'", 1),
    Check("طباعة سند التحويل: الصندوق المستلم",
          "SELECT COUNT(*) FROM qryCashVoucherPrint WHERE DocID = {ref:V3} AND ToBoxName = 'TEST الخزينة'", 1),

    # Journal entries (the lines the sync posts)
    Check("قيود Sale: كل قيد متوازن",
          "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalSale GROUP BY SourceType, SourceID "
          "HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0),
    Check("قيود SalesReturn: كل قيد متوازن",
          "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalSalesReturn GROUP BY SourceType, SourceID "
          "HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0),
    Check("قيود Purchase: كل قيد متوازن",
          "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalPurchase GROUP BY SourceType, SourceID "
          "HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0),
    Check("قيود PurchaseReturn: كل قيد متوازن",
          "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalPurchaseReturn GROUP BY SourceType, SourceID "
          "HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0),
    Check("قيود Payments: كل قيد متوازن",
          "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalPayments GROUP BY SourceType, SourceID "
          "HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0),
    Check("قيود Expense: كل قيد متوازن",
          "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalExpense GROUP BY SourceType, SourceID "
          "HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0),
    Check("قيود CashVoucher: كل قيد متوازن",
          "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalCashVoucher GROUP BY SourceType, SourceID "
          "HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0),
    Check("قيود Stock: كل قيد متوازن",
          "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalStock GROUP BY SourceType, SourceID "
          "HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0),
    Check("قيود Opening: كل قيد متوازن",
          "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalOpening GROUP BY SourceType, SourceID "
          "HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0),
    Check("قيد الفاتورة الآجلة: 6 أسطر (نقدي، عميل، مبيعات، ضريبة، تكلفة، مخزون)",
          "SELECT COUNT(*) FROM qryJournalSale WHERE SourceID = {ref:INV2}", 6),
    Check("قيد الفاتورة الآجلة: المتبقي على العميل 360 في ذمم العملاء",
          "SELECT Debit FROM qryJournalSale WHERE SourceID = {ref:INV2} AND AccountCode = 1300", 360),
    Check("قيد الفاتورة الآجلة: التكلفة = 2×60 + 10×10",
          "SELECT Debit FROM qryJournalSale WHERE SourceID = {ref:INV2} AND AccountCode = 5100", 220),
    Check("ذمم العملاء من القيود = أرصدة العملاء (164)",
          'SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 1300', 164),
    Check("ذمم الموردين من القيود = رصيد المورد (2855 دائن)",
          'SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 2100', -2855),
    Check("المخزون من القيود = قيمة المخزون بالتكلفة (7040)",
          'SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalStock) AS x WHERE AccountCode = 1400', 7040),
    Check("صندوق الكاشير من القيود = رصيده (770)",
          'SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalExpense UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalCashVoucher UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalStock UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 110000 + {ref:BOXC}', 770),
    Check("الخزينة من القيود = رصيدها (7700)",
          'SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalExpense UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalCashVoucher UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalStock UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 110000 + {ref:BOXM}', 7700),
    Check("ضريبة المخرجات من القيود = 15 + 150 + 60 − 6",
          'SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn) AS x WHERE AccountCode = 2200', -219),
    Check("مصروف سند النقدية لا يُقيَّد مرتين",
          "SELECT COUNT(*) FROM qryJournalExpense WHERE SourceID = {ref:EXPV}", 0),
    Check("القيد اليدوي: 3 أسطر متوازنة (3000)",
          "SELECT COUNT(*) FROM qryJournalManual WHERE SourceID = {ref:MJ1} AND SourceType = 'MANUAL'", 3),
    Check("قيود Manual: كل قيد متوازن",
          "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalManual GROUP BY SourceType, SourceID "
          "HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0),
    Check("سند صرف المصروف يُقيَّد على حساب نوع المصروف",
          "SELECT Debit FROM qryJournalCashVoucher WHERE SourceID = {ref:V1} AND AccountCode = 530009", 50),

    # Integrity
    Check("فحص السلامة: لا توجد مشكلات",
          "SELECT COUNT(*) FROM IntegrityCheckQuery", 0),
]

# Deliberate corruption -> IntegrityCheckQuery must report it
CORRUPTIONS = [
    ("UPDATE [Products] SET [CurrentQuantity] = 80 WHERE [ProductID] = {ref:P1}",
     Check("فحص السلامة يكتشف تلاعبًا بالكمية",
           "SELECT COUNT(*) FROM IntegrityCheckQuery WHERE IssueCode = 'STOCK_MISMATCH'", 1)),
    ("UPDATE [Customers] SET [CurrentBalance] = 0 WHERE [CustomerID] = {ref:C2}",
     Check("فحص السلامة يكتشف رصيد عميل خاطئ",
           "SELECT ExpectedValue FROM IntegrityCheckQuery WHERE IssueCode = 'CUSTOMER_BALANCE'", 164)),
    ("UPDATE [SalesReturns] SET [CustomerID] = 1 WHERE [SalesReturnID] = {ref:CRN1}",
     Check("فحص السلامة يكتشف مرتجعًا لعميل مختلف",
           "SELECT COUNT(*) FROM IntegrityCheckQuery WHERE IssueCode = 'RETURN_CUSTOMER'", 1)),
]


def query(name: str) -> Query:
    for q in QUERIES:
        if q.name == name:
            return q
    raise KeyError(name)
