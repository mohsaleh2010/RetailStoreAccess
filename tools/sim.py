"""Python replay of the VBA posting functions on the SQLite mirror of the back end.

Each method mirrors one VBA function (named in its comment) with the same
calculation engine (tools/pricing.py) and the same ledger conventions, so the
saved queries can be checked against a known history:
  * tests/test_purchases.py replays the Phase 7 scenario;
  * tools/demo_data.py replays the demo data and the expected results it
    produces are written into modDemoData, which verifies them in Access.

The rules that refuse a document in VBA (not enough stock, credit limit, ...)
raise SimError here, so a plan that Access would refuse cannot pass in Python.
"""

import datetime as dt
from decimal import Decimal as D
from typing import Dict, List, Optional, Tuple

import pricing as P

TT = {"PURCHASE": 1, "SALE": 2, "PURCHASE_RETURN": 3, "SALES_RETURN": 4, "STOCK_IN": 5,
      "STOCK_OUT": 6, "ADJUSTMENT": 7, "OPENING": 8}
VAT = D("0.15")


class SimError(ValueError):
    pass


def dec(v) -> D:
    return D(str(v if v is not None else 0))


def cur(v) -> D:
    """A sum read back from SQLite as Access Currency (4 decimals): SQLite adds REALs, so a
    sum like 58.4 + 267.4 - ... can come back as 3e-14 instead of 0."""
    return dec(v).quantize(D("0.0001"))


class Store:

    def __init__(self, con, now: str = "2026-10-03 12:00:00", vat_registered: bool = True):
        self.c = con
        self.now = now                    # date/time given to the next documents
        self.vat_registered = vat_registered
        self.user = 1

    # ------------------------------------------------------------- helpers
    def one(self, sql, *args):
        row = self.c.execute(sql, args).fetchone()
        return None if row is None else row[0]

    def insert(self, table, **values):
        cols = ", ".join(values)
        ph = ", ".join("?" for _ in values)
        return self.c.execute(f'INSERT INTO "{table}" ({cols}) VALUES ({ph})', list(values.values())).lastrowid

    def next_number(self, seq):                                   # modCommon.NextNumber
        n, prefix, pad = self.c.execute("SELECT NextValue, Prefix, PadLength FROM Sequences "
                                        "WHERE SequenceName = ?", (seq,)).fetchone()
        self.c.execute("UPDATE Sequences SET NextValue = NextValue + 1 WHERE SequenceName = ?", (seq,))
        return (prefix or "") + (str(n).zfill(pad) if pad else str(n))

    # ------------------------------------------------------------- cash boxes (modCash)
    def has_permission(self, key):                                # modCommon.HasPermission
        return self.one("SELECT COUNT(*) FROM RolePermissions AS rp INNER JOIN Employees AS e "
                        "ON e.RoleID = rp.RoleID WHERE e.EmployeeID = ? AND rp.PermissionKey = ?",
                        self.user, key) > 0

    acting = None                     # (warehouse, box, rep) of the rep day the office works for (modVanSales)

    def cash_box(self):                                           # CurrentCashBoxID
        if self.acting:
            return self.acting[1]
        box = self.one("SELECT e.CashBoxID FROM Employees AS e INNER JOIN CashBoxes AS b "
                       "ON e.CashBoxID = b.CashBoxID WHERE e.EmployeeID = ? AND b.IsActive = 1", self.user)
        if box is None and self.has_permission("CASH_BOX"):
            box = self.one("SELECT Min(CashBoxID) FROM CashBoxes WHERE BoxType = 'MAIN' AND IsActive = 1")
        if box is None:
            box = self.one("SELECT Min(CashBoxID) FROM CashBoxes WHERE BoxType = 'CASHIER' AND IsActive = 1")
        if box is None:
            box = self.one("SELECT Min(CashBoxID) FROM CashBoxes WHERE IsActive = 1")
        return box

    def box_for(self, method, amount):                            # CashBoxFor
        return self.cash_box() if method == 1 and dec(amount) != 0 else None

    def box_of_type(self, kind):
        return self.one("SELECT Min(CashBoxID) FROM CashBoxes WHERE BoxType = ? AND IsActive = 1", kind)

    def cash_balance(self, box, before=None, inclusive=False) -> D:     # CashBoxBalance
        sql = "SELECT Sum(AmountIn) - Sum(AmountOut) FROM qryCashMovements WHERE CashBoxID = ?"
        args = [box]
        if before is not None:
            sql += " AND MoveDate " + ("<= ?" if inclusive else "< ?")
            args.append(before)
        return cur(self.one(sql, *args))

    def cash_voucher(self, vtype, box, amount, category, party=None, text=None, to_box=None,
                     expense_type=None, closing=None):                  # PostCashVoucher / InsertVoucher
        seq = {"IN": "CASH_IN", "OUT": "CASH_OUT"}.get(vtype, "CASH_TRANSFER")
        no = self.next_number(seq)
        expense = None
        if vtype == "OUT" and category == "EXPENSE":
            expense = self.insert("Expenses", ExpenseNumber=self.next_number("EXPENSE"),
                                  ExpenseDate=self.now[:10] + " 00:00:00", ExpenseTypeID=expense_type,
                                  Amount=float(amount), Tax=0, TotalAmount=float(amount), PaymentMethodID=1,
                                  Description="سند صرف نقدية " + no, EmployeeID=self.user)
        in_transit = vtype == "TRANSFER" and bool(self.one("SELECT ConfirmReceipt FROM CashBoxes WHERE CashBoxID = ?",
                                                             to_box))
        return self.insert("CashVouchers", VoucherNumber=no, VoucherDate=self.now, VoucherType=vtype,
                           CashBoxID=box, ToCashBoxID=to_box if vtype == "TRANSFER" else None,
                           Category="TRANSFER" if vtype == "TRANSFER" else category, Amount=float(amount),
                           PartyName=party, Description=text, ExpenseID=expense, ClosingID=closing,
                           EmployeeID=self.user, InTransit=int(in_transit))

    def receive_transfer(self, voucher):                                # ReceiveCashTransfer
        self.c.execute("UPDATE CashVouchers SET ReceivedAt = ?, ReceivedByID = ? WHERE CashVoucherID = ? "
                       "AND InTransit = 1 AND ReceivedAt Is Null", (self.now, self.user, voucher))

    def cash_closing(self, box, counted, destination, to_box, transfer):   # PostCashClosing
        counted, transfer = dec(counted), dec(transfer)
        if destination == "KEEP":
            transfer = D(0)
        start = self.one("SELECT Max(ClosingDate) FROM CashClosings WHERE CashBoxID = ?", box)
        opening = self.cash_balance(box, start, True) if start is not None else D(0)
        after = "" if start is None else " AND MoveDate > ?"
        args = [box] + ([] if start is None else [start])
        cash_in = cur(self.one("SELECT Sum(AmountIn) FROM qryCashMovements WHERE CashBoxID = ?" + after, *args))
        cash_out = cur(self.one("SELECT Sum(AmountOut) FROM qryCashMovements WHERE CashBoxID = ?" + after, *args))
        expected = opening + cash_in - cash_out
        diff = counted - expected
        no = self.next_number("CASH_CLOSING")
        cid = self.insert("CashClosings", ClosingNumber=no, ClosingDate=self.now, CashBoxID=box, EmployeeID=self.user,
                          PeriodStart=start, OpeningBalance=float(opening), CashIn=float(cash_in),
                          CashOut=float(cash_out), ExpectedBalance=float(expected), CountedAmount=float(counted),
                          Difference=float(diff), Destination=destination,
                          ToCashBoxID=to_box if destination == "MAIN" and transfer > 0 else None,
                          TransferAmount=float(transfer), KeptAmount=float(counted - transfer))
        if diff < 0:
            employee = self.one("SELECT r.EmployeeID FROM CashBoxes AS b INNER JOIN SalesReps AS r ON b.SalesRepID = "
                                "r.SalesRepID WHERE b.BoxType = 'CUSTODY' AND r.EmployeeID IS NOT NULL AND b.CashBoxID = ?",
                                box)                                             # ShortageEmployeeFor (docs/66)
            if employee is None:
                self.cash_voucher("OUT", box, -diff, "SHORTAGE", text="عجز تصفية " + no, closing=cid)
            else:
                vid = self.cash_voucher("OUT", box, -diff, "ADVANCE", text="عجز تصفية " + no + " سلفة على المندوب",
                                        closing=cid)
                self.c.execute("UPDATE CashVouchers SET AdvanceEmployeeID = ? WHERE CashVoucherID = ?", (employee, vid))
        elif diff > 0:
            self.cash_voucher("IN", box, diff, "OVERAGE", text="زيادة تصفية " + no, closing=cid)
        if transfer > 0:
            if destination == "MAIN":
                self.cash_voucher("TRANSFER", box, transfer, "TRANSFER", text="ترحيل تصفية " + no, to_box=to_box,
                                  closing=cid)
            else:
                self.cash_voucher("OUT", box, transfer, "OWNER", party="المالك", text="تسوية تصفية " + no,
                                  closing=cid)
        return cid, expected

    # ------------------------------------------------------------- account tree (modAccounts)
    def rebuild_account_tree(self, max_levels=5):
        """Same steps as RebuildAccountTree: returns the accounts that cannot be placed."""
        c = self.c
        parents = {code: parent or 0 for code, parent in c.execute("SELECT AccountCode, ParentCode FROM Accounts")}
        problems = []
        for code in parents:
            chain, k = [], code
            while k and len(chain) < max_levels + 1:
                chain.append(k)
                k = parents[k]
                if k and k not in parents:
                    k = 0
            if len(chain) > max_levels:
                problems.append(code)
                continue
            chain.reverse()                                   # level 1 first
            levels = chain + [None] * (max_levels - len(chain))
            c.execute("UPDATE Accounts SET AccountLevel = ?, TreeKey = ?, Level1Code = ?, Level2Code = ?, "
                      "Level3Code = ?, Level4Code = ?, Level5Code = ? WHERE AccountCode = ?",
                      [len(chain), "".join(f"{a:010d}" for a in chain)] + levels + [code])
        return problems

    # ------------------------------------------------------------- year closing (modClosing.CloseFiscalYear)
    def close_year(self, fiscal_year):
        """Same steps as CloseFiscalYear (without its checks): revenue and expense balances until
        31 December reversed, the net profit to retained earnings 3300, closed through 31 December."""
        c = self.c
        year_end, next_year = f"{fiscal_year}-12-31 00:00:00", f"{fiscal_year + 1}-01-01 00:00:00"
        cid = self.insert("FiscalYearClosings", FiscalYear=fiscal_year, ClosingNumber=f"FY-{fiscal_year}",
                          ClosingDate=year_end, NetProfit=0, EmployeeID=self.user,
                          Notes=f"إقفال السنة {fiscal_year}")
        rows = c.execute("SELECT l.AccountCode, Sum(l.Debit) - Sum(l.Credit) FROM (JournalLines AS l INNER JOIN "
                         "JournalEntries AS e ON l.EntryID = e.EntryID) INNER JOIN Accounts AS a ON l.AccountCode = "
                         "a.AccountCode WHERE e.EntryDate < ? AND a.AccountType IN ('REVENUE', 'EXPENSE') "
                         "GROUP BY l.AccountCode HAVING Sum(l.Debit) <> Sum(l.Credit) ORDER BY l.AccountCode",
                         (next_year,)).fetchall()
        profit, n = D(0), 0
        for code, net in rows:
            net = cur(net)
            n += 1
            self.insert("FiscalYearClosingLines", YearClosingID=cid, LineNumber=n, AccountCode=code,
                        Debit=float(-net if net < 0 else 0), Credit=float(net if net > 0 else 0),
                        LineText=f"إقفال السنة {fiscal_year}")
            profit -= net
        if n and profit:
            self.insert("FiscalYearClosingLines", YearClosingID=cid, LineNumber=n + 1, AccountCode=3300,
                        Debit=float(-profit if profit < 0 else 0), Credit=float(profit if profit > 0 else 0),
                        LineText=f"صافي ربح السنة {fiscal_year}")
        c.execute("UPDATE FiscalYearClosings SET NetProfit = ? WHERE YearClosingID = ?", (float(profit), cid))
        c.execute("UPDATE Settings SET ClosedThrough = ? WHERE SettingID = 1", (year_end,))
        self.sync_journal()
        return cid, profit

    # ------------------------------------------------------------- VAT return (modVat.FileVatReturn)
    VAT_FIELDS = ["SalesStdAmount", "SalesStdAdjust", "SalesStdVAT", "SalesZeroAmount", "SalesZeroAdjust",
                  "SalesExemptAmount", "SalesExemptAdjust", "PurchStdAmount", "PurchStdAdjust", "PurchStdVAT",
                  "PurchZeroAmount", "PurchZeroAdjust"]

    def file_vat_return(self, totals, period_from, period_to, filed, corrections=0, carried=0, ref=None):
        """Same steps as SaveVatDraft + FileVatReturn (without their checks): totals = the row of
        qryVatReturnTotals for the period; box 16 = output VAT - input VAT + corrections - carried credit."""
        values = {f: float(cur(totals[f])) for f in self.VAT_FIELDS}
        net = cur(totals["SalesStdVAT"]) - cur(totals["PurchStdVAT"]) + cur(corrections) - cur(carried)
        vid = self.insert("VatReturns", ReturnNumber="VAT-" + period_to[:10].replace("-", ""), PeriodFrom=period_from,
                          PeriodTo=period_to, Status="FILED", Corrections=float(corrections),
                          CarriedCredit=float(carried), NetDue=float(net), FiledDate=filed, FilingRef=ref,
                          PaidAmount=0, EmployeeID=self.user, **values)
        self.sync_journal()
        return vid, net

    def pay_vat_return(self, vid, paid, amount, account=1200):
        """PayVatReturn: the payment entry, 2250 to the bank."""
        self.c.execute("UPDATE VatReturns SET PaidDate = ?, PaidAmount = ?, PaidAccount = ? WHERE VatReturnID = ?",
                       (paid, float(amount), account, vid))
        return self.sync_journal()

    # ------------------------------------------------------------- aging (modAging.ComputeAging)
    def aging(self, kind, as_of):
        """Same steps as ComputeAging: what each customer (kind 'C') or supplier ('S') still owes, by
        document, on the day as_of ('yyyy-mm-dd'). A return pays its own invoice first, a payment the
        invoices it is linked to; everything else pays the oldest due documents first.
        Returns (open documents [(party, doc_type, doc_id, doc_no, doc_date, due, open)], {party: credit})."""
        import datetime as _dt
        nxt = (_dt.date.fromisoformat(as_of[:10]) + _dt.timedelta(days=1)).isoformat()
        rows = self.c.execute("SELECT PartyID, DocType, DocID, DocNo, DocDate, DueDate, TermsDays, Amount "
                              "FROM qryAgingDebits WHERE PartyKind = ? AND DocDate < ?", (kind, nxt)).fetchall()
        docs, open_ = [], {}
        for party, dtype, did, dno, ddate, due, terms, amount in rows:
            if due:
                due = due[:10]
            else:
                due = (_dt.date.fromisoformat(ddate[:10]) + _dt.timedelta(days=terms or 0)).isoformat()
            docs.append((party, dtype, did, dno, ddate[:10], due, ddate))
            open_[(party, dtype, did)] = cur(amount)
        docs.sort(key=lambda d: (d[0], d[5], d[6], d[1] != "OPENING", d[2]))
        credits = self.c.execute("SELECT PartyID, CreditType, CreditID, Amount, TargetID FROM qryAgingCredits "
                                 "WHERE PartyKind = ? AND CreditDate < ? ORDER BY CreditDate, CreditType, CreditID",
                                 (kind, nxt)).fetchall()
        links = {}
        for pay, inv, amount in self.c.execute("SELECT PaymentID, InvoiceID, Amount FROM qryAgingAllocations "
                                               "WHERE PartyKind = ? ORDER BY PaymentID, InvoiceID", (kind,)):
            links.setdefault(pay, []).append((inv, cur(amount)))
        pool = {}

        def apply(party, inv, amount):                 # pays the invoice up to what is open, returns the rest
            key = (party, "INVOICE", inv)
            if key in open_:
                part = min(amount, open_[key])
                open_[key] -= part
                amount -= part
            return amount

        for party, ctype, cid, amount, target in credits:     # 1. returns and linked payments
            left = cur(amount)
            if ctype == "RETURN":
                left = apply(party, target, left)
            elif ctype == "PAYMENT":
                for inv, part in links.get(cid, []):
                    part = min(part, left)
                    left -= part - apply(party, inv, part)
            pool[party] = pool.get(party, D(0)) + left
        for party, dtype, did, *_ in docs:                     # 2. the rest: oldest due first
            key = (party, dtype, did)
            part = min(pool.get(party, D(0)), open_[key])
            if part > 0:
                open_[key] -= part
                pool[party] -= part
        result = [(d[0], d[1], d[2], d[3], d[4], d[5], open_[(d[0], d[1], d[2])]) for d in docs
                  if open_[(d[0], d[1], d[2])] != 0]
        return result, {p: v for p, v in pool.items() if v != 0}

    # ------------------------------------------------------------- depreciation (modAssets.RecordDepreciation)
    def asset_value(self, aid):                                    # modAssets.AssetValue
        return dec(self.one("SELECT Cost FROM FixedAssets WHERE AssetID = ?", aid)) + dec(
            self.one("SELECT Coalesce(Sum(ValueChange), 0) FROM AssetRevaluations WHERE AssetID = ?", aid))

    def asset_depreciated(self, aid):                              # modAssets.AssetDepreciated
        return dec(self.one("SELECT OpeningAccumDep FROM FixedAssets WHERE AssetID = ?", aid)) + dec(
            self.one("SELECT Coalesce(Sum(Amount), 0) FROM AssetDepreciations WHERE AssetID = ?", aid))

    def depreciation_for(self, aid, month_end):
        """modAssets.DepreciationFor: SL (cost - salvage) / months, DB book value x yearly rate / 12 (0 = 24 / life)
        and all that is left in the last month of its life; after a revaluation from its new value over the
        months left, starting in its month."""
        end = month_end[:10]
        (cost, salvage, months, start, bought, status, disposed, method, rate) = self.c.execute(
            "SELECT Cost, SalvageValue, UsefulLifeMonths, DepStartDate, PurchaseDate, Status, DisposalDate, DepMethod, "
            "DepRate FROM FixedAssets WHERE AssetID = ?", (aid,)).fetchone()
        if start[:10] > end or bought[:10] > end or (status != "ACTIVE" and (disposed or "")[:10] <= end):
            return D(0)
        remaining = self.asset_value(aid) - dec(salvage) - self.asset_depreciated(aid)
        last = self.c.execute("SELECT RevalDate, NewValue, MonthsLeft FROM AssetRevaluations WHERE AssetID = ? AND "
                              "substr(RevalDate, 1, 10) <= ? ORDER BY RevalDate DESC, RevaluationID DESC LIMIT 1",
                              (aid, end)).fetchone()
        first, n, base = (start, months, dec(cost)) if last is None else (last[0], last[2], dec(last[1]))
        if (method or "SL") == "DB":
            year_rate = dec(rate or 0)
            if year_rate <= 0:
                year_rate = D(24) / months
            monthly = ((remaining + dec(salvage)) * year_rate / 12).quantize(D("0.01"))
            y, m = int(first[:4]), int(first[5:7]) + n - 1
            y, m = y + (m - 1) // 12, (m - 1) % 12 + 1
            if end[:7] >= f"{y:04d}-{m:02d}":                      # the last month of its life
                monthly = remaining
        else:
            monthly = ((base - dec(salvage)) / n).quantize(D("0.01"))
        if monthly > remaining:
            monthly = remaining
        if remaining - monthly < 1:                                # the rounding cents in the last month
            monthly = remaining
        return monthly if monthly > 0 else D(0)

    def depreciate(self, month_end):
        """Same amounts as RecordDepreciation for the month ending on month_end ('yyyy-mm-dd'), a line per asset on
        its cost centre that month. Returns (run id, total)."""
        end = month_end[:10]
        run = self.insert("DepreciationRuns", RunNumber=self.next_number("DEPRECIATION"), RunMonth=end + " 00:00:00",
                          TotalAmount=0, EmployeeID=self.user)
        total, n = D(0), 0
        for aid, center in self.c.execute("SELECT AssetID, CostCenterID FROM FixedAssets ORDER BY AssetID").fetchall():
            amount = self.depreciation_for(aid, end)
            if amount > 0:
                n += 1
                self.insert("AssetDepreciations", RunID=run, LineNo=n, AssetID=aid, Amount=float(amount),
                            DepCenter=center or 0)
                total += amount
        self.c.execute("UPDATE DepreciationRuns SET TotalAmount = ? WHERE RunID = ?", (float(total), run))
        self.sync_journal()
        return run, total

    def revalue(self, aid, when, new_value, months_left):
        """modAssets.RevalueAsset: a rise first takes back the impairment losses of the asset, the rest is surplus;
        a fall first uses the surplus of the asset, the rest is a loss. Returns the revaluation id."""
        new_value = dec(new_value)
        before = self.asset_value(aid) - self.asset_depreciated(aid)
        amount = new_value - before
        if amount > 0:
            part = max(D(0), min(amount, dec(self.one(
                "SELECT Coalesce(Sum(LossPart), 0) FROM AssetRevaluations WHERE AssetID = ?", aid))))
            surplus, loss = amount - part, -part
        else:
            part = max(D(0), min(-amount, dec(self.one(
                "SELECT Coalesce(Sum(SurplusPart), 0) FROM AssetRevaluations WHERE AssetID = ?", aid))))
            surplus, loss = -part, -amount - part
        rid = self.insert("AssetRevaluations", RevalNumber=self.next_number("ASSET_REVAL"), AssetID=aid,
                          RevalDate=when[:10] + " 00:00:00", BookValueBefore=float(before), NewValue=float(new_value),
                          ValueChange=float(amount), SurplusPart=float(surplus), LossPart=float(loss), MonthsLeft=months_left,
                          RevalCenter=self.one("SELECT CostCenterID FROM FixedAssets WHERE AssetID = ?", aid) or 0,
                          EmployeeID=self.user)
        self.sync_journal()
        return rid

    def transfer_asset(self, aid, when, to_center):
        """modAssets.TransferAsset: the value and the accumulated depreciation move to the new cost centre."""
        from_center = self.one("SELECT CostCenterID FROM FixedAssets WHERE AssetID = ?", aid)
        self.c.execute("UPDATE AssetDepreciations SET DepCenter = ? WHERE AssetID = ? AND DepCenter IS NULL",
                       (from_center or 0, aid))
        tid = self.insert("AssetTransfers", TransferNumber=self.next_number("ASSET_TRANSFER"), AssetID=aid,
                          TransferDate=when[:10] + " 00:00:00", FromCenterID=from_center, ToCenterID=to_center,
                          AssetValue=float(self.asset_value(aid)), AccumDep=float(self.asset_depreciated(aid)),
                          EmployeeID=self.user)
        self.c.execute("UPDATE FixedAssets SET CostCenterID = ? WHERE AssetID = ?", (to_center, aid))
        self.sync_journal()
        return tid

    # ------------------------------------------------------------- payroll (modPayroll)
    @staticmethod
    def insurance_wage(basic, housing, other, insured, full_wage, min_wage, max_wage):
        """modPayroll.InsuranceWage (docs/116): the insured wage when typed, else the salary (Egypt: basic + housing +
        the other allowances; Saudi Arabia: basic + housing), at least the minimum, at most the maximum (0 = none)."""
        if dec(insured) > 0:
            w = dec(insured)
        elif full_wage:
            w = dec(basic) + dec(housing) + dec(other)
        else:
            w = dec(basic) + dec(housing)
        if dec(min_wage) > 0 and w > 0 and w < dec(min_wage):
            w = dec(min_wage)
        if dec(max_wage) > 0 and w > dec(max_wage):
            w = dec(max_wage)
        return w

    def payroll_line(self, basic, housing, other, overtime=0, additions=0, absence=0, advance=0, penalties=0,
                     saudi=False, insured=0, tax_exempt=False, with_tax=False):
        """CalcPayLine: (net, GOSI wage, employee share, employer share), + the salary tax when with_tax (docs/117)."""
        import salary_tax_reference as ST
        ee_rate, er_rate, non_rate, max_wage, min_wage = (dec(v) for v in self.c.execute(
            "SELECT GosiEmployeeRate, GosiEmployerRate, GosiNonSaudiRate, GosiMaxWage, GosiMinWage FROM Settings").fetchone())
        egypt = (self.one("SELECT CountryCode FROM Settings") or "SA").upper() == "EG"
        wage = self.insurance_wage(basic, housing, other, insured, egypt, min_wage, max_wage)
        ee = (wage * ee_rate).quantize(D("0.01")) if saudi else D(0)
        er = (wage * (er_rate if saudi else non_rate)).quantize(D("0.01"))
        tax = D(0)
        if egypt and not tax_exempt:
            brackets = self.c.execute("SELECT UpTo, TaxRate, FlatAbove FROM SalaryTaxBrackets").fetchall()
            exemption = dec(self.one("SELECT SalaryTaxExemption FROM Settings") or 0)
            tax = ST.monthly_tax(dec(basic) + dec(housing) + dec(other) + dec(overtime) + dec(additions) - dec(absence) - ee,
                                 exemption, [(dec(t), dec(r), dec(f)) for t, r, f in brackets])
        net = (dec(basic) + dec(housing) + dec(other) + dec(overtime) + dec(additions) - dec(absence) - dec(advance)
               - dec(penalties) - ee - tax)
        return (net, wage, ee, er, tax) if with_tax else (net, wage, ee, er)

    def advance_balance(self, emp):
        return dec(self.one("SELECT AdvanceBalance FROM qryAdvanceTotals WHERE EmployeeID = ?", emp) or 0)

    def create_payroll(self, month_end):
        """CreatePayroll: a draft with a line for each active employee on payroll (with the advance installment)."""
        run = self.insert("PayrollRuns", RunNumber=self.next_number("PAYROLL"), PayMonth=month_end[:10] + " 00:00:00",
                          Status="DRAFT", PaidAmount=0, EmployeeID=self.user)
        for emp, name, saudi, basic, housing, transport, other, installment, insured, exempt in self.c.execute(
                "SELECT EmployeeID, EmployeeName, IsSaudi, BasicSalary, HousingAllowance, TransportAllowance, "
                "OtherAllowance, AdvanceInstallment, InsuredWage, SalaryTaxExempt FROM Employees WHERE OnPayroll = 1 AND IsActive = 1 AND "
                "BasicSalary > 0 ORDER BY EmployeeName").fetchall():
            allow = dec(transport) + dec(other)
            advance = self.advance_balance(emp)
            if dec(installment) > 0 and advance > dec(installment):
                advance = dec(installment)
            room = self.payroll_line(basic, housing, allow, saudi=bool(saudi), insured=insured or 0,
                                     tax_exempt=bool(exempt))[0]
            advance = max(D(0), min(advance, room))
            net, wage, ee, er, tax = self.payroll_line(basic, housing, allow, advance=advance, saudi=bool(saudi),
                                                       insured=insured or 0, tax_exempt=bool(exempt), with_tax=True)
            self.insert("PayrollLines", PayrollRunID=run, EmployeeID=emp, EmployeeName=name, IsSaudi=saudi,
                        InsuredWage=float(dec(insured or 0)), SalaryTaxExempt=exempt, SalaryTax=float(tax),
                        Basic=basic, Housing=housing, OtherAllow=float(allow), Overtime=0, Additions=0,
                        AbsenceDeduction=0, AdvanceDeduction=float(advance), OtherDeduction=0, GosiWage=float(wage),
                        GosiEmployee=float(ee), GosiEmployer=float(er), NetPay=float(net))
        return run

    # ------------------------------------------------------------- journal (modJournal.SyncJournal)
    def sync_journal(self):
        """Same steps as SyncJournal: returns (added, updated, removed)."""
        import queries as Q
        c = self.c
        c.execute("INSERT INTO Accounts (AccountCode, AccountName, AccountType, ParentCode, IsPosting, IsSystem) "
                  "SELECT 110000 + b.CashBoxID, b.BoxName, 'ASSET', 1100, 1, 1 FROM CashBoxes AS b "
                  "WHERE 110000 + b.CashBoxID NOT IN (SELECT AccountCode FROM Accounts)")
        c.execute("INSERT INTO Accounts (AccountCode, AccountName, AccountType, ParentCode, IsPosting, IsSystem) "
                  "SELECT 530000 + t.ExpenseTypeID, t.ExpenseTypeName, 'EXPENSE', 5300, 1, 1 FROM ExpenseTypes AS t "
                  "WHERE 530000 + t.ExpenseTypeID NOT IN (SELECT AccountCode FROM Accounts)")
        c.execute("INSERT INTO Accounts (AccountCode, AccountName, AccountType, ParentCode, IsPosting, IsSystem) "
                  "SELECT 140000 + w.WarehouseID, w.WarehouseName, 'ASSET', 11, 1, 1 FROM Warehouses AS w "
                  "WHERE w.WarehouseID <> 1 AND 140000 + w.WarehouseID NOT IN (SELECT AccountCode FROM Accounts)")
        self.rebuild_account_tree()
        kinds = dict(c.execute("SELECT SourceType, TypeName FROM JournalSourceTypes").fetchall())
        existing = {(t, i): (eid, dec(sig), when, dec(debit)) for eid, t, i, sig, when, debit in c.execute(
            "SELECT EntryID, SourceType, SourceID, Signature, EntryDate, TotalDebit FROM JournalEntries").fetchall()}
        seen, added, updated, removed = set(), 0, 0, 0
        closed = (self.one("SELECT ClosedThrough FROM Settings WHERE SettingID = 1") or "")[:10]
        self.locked = []

        def in_closed(t, when):                        # InClosedPeriod
            return bool(closed) and t != "YEAR_CLOSE" and bool(when) and when[:10] <= closed
        for q in Q.JOURNAL_SOURCE_QUERIES:
            for t, i, no, when, debit, credit, sig, n, first in c.execute(
                    f"SELECT SourceType, SourceID, Max(SourceNumber), Max(SourceDate), Sum(Debit), Sum(Credit), "
                    f"Sum(AccountCode * (Debit + Debit + Credit)) + Sum(CostCenter * (Debit + Debit + Credit) * 7), Count(*), "
                    f"Max(Party) FROM {q} GROUP BY SourceType, SourceID").fetchall():
                seen.add((t, i))
                debit, credit, sig = (dec(round(v or 0, 4)) for v in (debit, credit, sig))
                if debit != credit:
                    continue
                when = when or "2000-01-01 00:00:00"
                doc = (no or "-")[:20]
                text = (kinds[t] + " " + doc + (" - " + first if first else ""))[:255]
                head = dict(EntryDate=when, SourceType=t, SourceID=i, SourceNumber=doc, Description=text,
                            TotalDebit=float(debit), TotalCredit=float(credit), Signature=float(sig), LineCount=-n)
                if (t, i) not in existing and in_closed(t, when):
                    self.locked.append((t, i))
                elif (t, i) not in existing:
                    added += 1
                    self.insert("JournalEntries", EntryNumber=f"~{added:06d}", **head)
                else:
                    eid, old_sig, old_when, old_debit = existing[(t, i)]
                    if old_sig == sig and old_when == when and old_debit == debit:
                        pass
                    elif in_closed(t, old_when) or in_closed(t, when):
                        self.locked.append((t, i))
                    else:
                        c.execute("DELETE FROM JournalLines WHERE EntryID = ?", (eid,))
                        sets = ", ".join(f"{k} = ?" for k in head)
                        c.execute(f"UPDATE JournalEntries SET {sets}, UpdatedAt = ? WHERE EntryID = ?",
                                  list(head.values()) + [self.now, eid])
                        updated += 1
            c.execute(f"INSERT INTO JournalLines (EntryID, LineNumber, AccountCode, Debit, Credit, LineText, CostCenterID) "
                      f"SELECT e.EntryID, q.LineOrder, q.AccountCode, q.Debit, q.Credit, q.LineText, "
                      f"IIf(q.CostCenter = 0, Null, q.CostCenter) FROM {q} AS q "
                      f"INNER JOIN JournalEntries AS e ON (q.SourceType = e.SourceType AND q.SourceID = e.SourceID) "
                      f"WHERE e.LineCount < 0")
        c.execute("UPDATE JournalEntries SET LineCount = -LineCount WHERE LineCount < 0")
        for key, (eid, _sig, old_when, _debit) in existing.items():
            if key not in seen and in_closed(key[0], old_when):
                self.locked.append(key)
            elif key not in seen:
                c.execute("DELETE FROM JournalLines WHERE EntryID = ?", (eid,))
                c.execute("DELETE FROM JournalEntries WHERE EntryID = ?", (eid,))
                removed += 1
        for (eid,) in c.execute("SELECT EntryID FROM JournalEntries WHERE EntryNumber LIKE '~%' "
                                "ORDER BY EntryDate, EntryID").fetchall():
            c.execute("UPDATE JournalEntries SET EntryNumber = ? WHERE EntryID = ?", (self.next_number("JOURNAL"), eid))
        return added, updated, removed

    def stock(self, pid) -> D:
        return dec(self.one("SELECT CurrentQuantity FROM Products WHERE ProductID = ?", pid))

    def avg(self, pid) -> D:
        return dec(self.one("SELECT AverageCost FROM Products WHERE ProductID = ?", pid))

    def warehouse(self):                                            # CurrentWarehouseID
        if self.acting:
            return self.acting[0]
        wh = self.one("SELECT e.WarehouseID FROM Employees AS e INNER JOIN Warehouses AS w ON e.WarehouseID = "
                      "w.WarehouseID WHERE e.EmployeeID = ? AND w.IsActive = 1", self.user)
        return wh or self.one("SELECT Min(WarehouseID) FROM Warehouses WHERE IsActive = 1 AND WarehouseType = 'MAIN'") or 1

    def apply_stock(self, pid, qty, tt, cost, ref_type, ref_id, ref_no, recalc=False, warehouse=0):
        """ApplyStockMovement: warehouse 0 = the warehouse of the user."""
        cur, avg = self.stock(pid), self.avg(pid)
        new = cur + qty
        if recalc:
            avg = P.weighted_average(cur, avg, qty, cost)
        self.c.execute("UPDATE Products SET CurrentQuantity = ?, AverageCost = ? WHERE ProductID = ?",
                       (float(new), float(avg), pid))
        self.insert("InventoryTransactions", TransactionDate=self.now, ProductID=pid, TransactionTypeID=tt,
                    Quantity=float(qty), UnitCost=float(cost), QuantityAfter=float(new), ReferenceType=ref_type,
                    ReferenceID=ref_id or None, ReferenceNumber=ref_no, EmployeeID=self.user,
                    WarehouseID=warehouse or self.warehouse())

    # ------------------------------------------------------------- transfers (modWarehouses, docs/58)
    def stock_transfer(self, src, dst, lines, notes=None):           # CreateStockTransfer + its lines
        tid = self.insert("StockTransfers", TransferNumber=self.next_number("STOCK_TRANSFER"), TransferDate=self.now,
                          FromWarehouseID=src, ToWarehouseID=dst, Status="DRAFT", InTransit=0,
                          EmployeeID=self.user, Notes=notes)
        for pid, q in lines:
            self.insert("StockTransferLines", StockTransferID=tid, ProductID=pid, Quantity=float(q), UnitCost=0)
        return tid

    def send_transfer(self, tid):                                    # SendStockTransfer
        src, dst, no = self.c.execute("SELECT FromWarehouseID, ToWarehouseID, TransferNumber FROM StockTransfers "
                                      "WHERE StockTransferID = ?", (tid,)).fetchone()
        transit = bool(self.one("SELECT ConfirmReceipt FROM Warehouses WHERE WarehouseID = ?", dst))
        for lid, pid, q in self.c.execute("SELECT StockTransferLineID, ProductID, Quantity FROM StockTransferLines "
                                          "WHERE StockTransferID = ?", (tid,)).fetchall():
            cost = self.avg(pid)
            self.c.execute("UPDATE StockTransferLines SET UnitCost = ? WHERE StockTransferLineID = ?", (float(cost), lid))
            self.apply_stock(pid, -dec(q), 9, cost, "TRANSFER", tid, no, warehouse=src)
            if not transit:
                self.apply_stock(pid, dec(q), 10, cost, "TRANSFER", tid, no, warehouse=dst)
        self.c.execute("UPDATE StockTransfers SET TransferDate = ?, Status = ?, InTransit = ?, ReceivedAt = ? "
                       "WHERE StockTransferID = ?", (self.now, "SENT" if transit else "RECEIVED", int(transit),
                                                     None if transit else self.now, tid))

    def receive_transfer_stock(self, tid):                           # ReceiveStockTransfer
        dst, no = self.c.execute("SELECT ToWarehouseID, TransferNumber FROM StockTransfers WHERE StockTransferID = ?",
                                 (tid,)).fetchone()
        for pid, q, cost in self.c.execute("SELECT ProductID, Quantity, UnitCost FROM StockTransferLines "
                                           "WHERE StockTransferID = ?", (tid,)).fetchall():
            self.apply_stock(pid, dec(q), 10, dec(cost), "TRANSFER", tid, no, warehouse=dst)
        self.c.execute("UPDATE StockTransfers SET Status = 'RECEIVED', ReceivedAt = ?, ReceivedByID = ? "
                       "WHERE StockTransferID = ?", (self.now, self.user, tid))

    # ------------------------------------------------------------- issue / receipt vouchers (modStockDocs, docs/59)
    def stock_document(self, kind, warehouse, party, lines, notes=None):  # CreateStockDocument + its lines
        did = self.insert("StockDocuments", DocNumber=self.next_number("STOCK_ISSUE" if kind == "ISSUE" else "STOCK_RECEIPT"),
                          DocType=kind, DocDate=self.now, WarehouseID=warehouse, StockPartyID=party, Status="DRAFT",
                          EmployeeID=self.user, Notes=notes)
        for line in lines:
            pid, q = line[0], line[1]
            cost = line[2] if len(line) > 2 else 0
            self.insert("StockDocumentLines", StockDocumentID=did, ProductID=pid, Quantity=float(q), UnitCost=float(cost))
        return did

    def post_stock_document(self, did):                              # PostStockDocument
        kind, wh, no = self.c.execute("SELECT DocType, WarehouseID, DocNumber FROM StockDocuments "
                                      "WHERE StockDocumentID = ?", (did,)).fetchone()
        for lid, pid, q, cost in self.c.execute("SELECT StockDocumentLineID, ProductID, Quantity, UnitCost "
                                                "FROM StockDocumentLines WHERE StockDocumentID = ?", (did,)).fetchall():
            if kind == "ISSUE":
                cost = self.avg(pid)
                self.c.execute("UPDATE StockDocumentLines SET UnitCost = ? WHERE StockDocumentLineID = ?",
                               (float(cost), lid))
                self.apply_stock(pid, -dec(q), 11, cost, "STOCK_DOC", did, no, warehouse=wh)
            else:
                self.apply_stock(pid, dec(q), 12, dec(cost), "STOCK_DOC", did, no, recalc=True, warehouse=wh)
        self.c.execute("UPDATE StockDocuments SET DocDate = ?, Status = 'POSTED' WHERE StockDocumentID = ?",
                       (self.now, did))

    def unpost_stock_document(self, did):                            # UnpostStockDocument
        kind = self.one("SELECT DocType FROM StockDocuments WHERE StockDocumentID = ?", did)
        for pid, q, cost in self.c.execute("SELECT ProductID, Quantity, UnitCost FROM InventoryTransactions "
                                           "WHERE ReferenceType = 'STOCK_DOC' AND ReferenceID = ?", (did,)).fetchall():
            cur, avg = self.stock(pid), self.avg(pid)
            if kind == "RECEIPT":
                avg = P.weighted_average(cur, avg, -dec(q), dec(cost))
            self.c.execute("UPDATE Products SET CurrentQuantity = ?, AverageCost = ? WHERE ProductID = ?",
                           (float(cur - dec(q)), float(avg), pid))
        self.c.execute("DELETE FROM InventoryTransactions WHERE ReferenceType = 'STOCK_DOC' AND ReferenceID = ?", (did,))
        self.c.execute("UPDATE StockDocuments SET Status = 'DRAFT' WHERE StockDocumentID = ?", (did,))

    # ------------------------------------------------------------- delivery / receipt notes (modStockNotes, docs/61)
    def stock_note(self, kind, warehouse, party, lines, notes=None):    # CreateStockNote + its lines (pid, qty, price)
        nid = self.insert("StockNotes", NoteNumber=self.next_number("DELIVERY_NOTE" if kind == "DELIVERY" else "RECEIPT_NOTE"),
                          NoteType=kind, NoteDate=self.now, WarehouseID=warehouse,
                          CustomerID=party if kind == "DELIVERY" else None,
                          SupplierID=party if kind == "RECEIPT" else None, Status="DRAFT", EmployeeID=self.user,
                          Notes=notes)
        for pid, q, price in lines:
            self.insert("StockNoteLines", StockNoteID=nid, ProductID=pid, Quantity=float(q), UnitPrice=float(price),
                        UnitCost=0)
        return nid

    def post_stock_note(self, nid):                                  # PostStockNote
        kind, wh, no = self.c.execute("SELECT NoteType, WarehouseID, NoteNumber FROM StockNotes WHERE StockNoteID = ?",
                                      (nid,)).fetchone()
        lines = self.c.execute("SELECT StockNoteLineID, ProductID, Quantity, UnitPrice FROM StockNoteLines "
                               "WHERE StockNoteID = ? ORDER BY StockNoteLineID", (nid,)).fetchall()
        oid = self._note_order(nid)
        if oid:
            self.check_order_note(nid, oid)
        if kind == "DELIVERY":
            needs: Dict[int, D] = {}
            for _, pid, q, _ in lines:
                needs[pid] = needs.get(pid, D(0)) + dec(q)
            self.check_stock(needs, wh, oid or 0)
        for lid, pid, q, price in lines:
            cost = self.avg(pid) if kind == "DELIVERY" else dec(price)
            self.c.execute("UPDATE StockNoteLines SET UnitCost = ? WHERE StockNoteLineID = ?", (float(cost), lid))
            if kind == "DELIVERY":
                self.apply_stock(pid, -dec(q), 13, cost, "STOCK_NOTE", nid, no, warehouse=wh)
            else:
                self.apply_stock(pid, dec(q), 14, cost, "STOCK_NOTE", nid, no, recalc=True, warehouse=wh)
        self.c.execute("UPDATE StockNotes SET NoteDate = ?, Status = 'POSTED' WHERE StockNoteID = ?", (self.now, nid))
        if oid:
            self.sync_order(oid)

    def unpost_stock_note(self, nid):                                # UnpostStockNote
        kind, status = self.c.execute("SELECT NoteType, Status FROM StockNotes WHERE StockNoteID = ?", (nid,)).fetchone()
        if status != "POSTED":
            raise SimError("only a posted note that is not invoiced")
        for pid, q, cost in self.c.execute("SELECT ProductID, Quantity, UnitCost FROM InventoryTransactions "
                                           "WHERE ReferenceType = 'STOCK_NOTE' AND ReferenceID = ?", (nid,)).fetchall():
            cur, avg = self.stock(pid), self.avg(pid)
            if kind == "RECEIPT":
                avg = P.weighted_average(cur, avg, -dec(q), dec(cost))
            self.c.execute("UPDATE Products SET CurrentQuantity = ?, AverageCost = ? WHERE ProductID = ?",
                           (float(cur - dec(q)), float(avg), pid))
        self.c.execute("DELETE FROM InventoryTransactions WHERE ReferenceType = 'STOCK_NOTE' AND ReferenceID = ?", (nid,))
        self.c.execute("UPDATE StockNotes SET Status = 'DRAFT' WHERE StockNoteID = ?", (nid,))
        if self._note_order(nid):
            self.sync_order(self._note_order(nid))

    def invoice_note(self, nid, credit=True, charge_vat=True):       # InvoiceStockNote
        kind, party, status = self.c.execute("SELECT NoteType, IIf(NoteType = 'DELIVERY', CustomerID, SupplierID), "
                                             "Status FROM StockNotes WHERE StockNoteID = ?", (nid,)).fetchone()
        if status != "POSTED":
            raise SimError("the invoice is made from a posted note not yet invoiced")
        lines = self.c.execute("SELECT ProductID, Quantity, UnitPrice FROM StockNoteLines WHERE StockNoteID = ? "
                               "ORDER BY StockNoteLineID", (nid,)).fetchall()
        if kind == "DELIVERY":
            return self.sale([(pid, q) for pid, q, _ in lines], customer=party, credit=credit, note=nid)
        return self.purchase(party, [(pid, q, price) for pid, q, price in lines], credit, charge_vat=charge_vat, note=nid)

    def _note_lines(self, nid):
        return self.c.execute("SELECT UnitPrice, UnitCost FROM StockNoteLines WHERE StockNoteID = ? "
                              "ORDER BY StockNoteLineID", (nid,)).fetchall()

    def _mark_invoiced(self, nid, field, inv):                       # MarkNoteInvoiced
        cur = self.c.execute(f"UPDATE StockNotes SET Status = 'INVOICED', {field} = ? "
                             "WHERE Status = 'POSTED' AND StockNoteID = ?", (inv, nid))
        if cur.rowcount != 1:
            raise SimError("the note is no longer posted")
        if self._note_order(nid):
            self.sync_order(self._note_order(nid))

    def adjust(self, table, key, kid, delta):                      # AdjustBalance
        self.c.execute(f"UPDATE {table} SET CurrentBalance = CurrentBalance + ? WHERE {key} = ?",
                       (float(delta), kid))

    def check_stock(self, needs: Dict[int, D], warehouse=None, except_order=0):   # CheckStockAvailable (no override)
        for pid, need in needs.items():
            free = self.stock(pid) - self.reserved(pid, warehouse or self.warehouse(), except_order)
            if need > free:
                raise SimError(f"not enough stock of product {pid}: need {need}, free {free}")

    # ------------------------------------------------------------- customer orders (modSalesOrders, docs/62)
    def reserved(self, pid, warehouse, except_order=0) -> D:          # ReservedQty
        return dec(self.one("SELECT Sum(RemainingQty) FROM qrySalesOrderLineStatus WHERE ProductID = ? AND "
                            "WarehouseID = ? AND OrderStatus In ('APPROVED', 'PREPARING', 'PARTIAL') AND "
                            "SalesOrderID <> ?", pid, warehouse, except_order) or 0)

    def sales_order(self, customer, warehouse, lines, required=None):  # CreateSalesOrder + its lines (pid, qty, price)
        oid = self.insert("SalesOrders", OrderNumber=self.next_number("SALES_ORDER"), OrderDate=self.now,
                          CustomerID=customer, WarehouseID=warehouse, RequiredDate=required, Status="DRAFT",
                          EmployeeID=self.user)
        for pid, q, price in lines:
            self.insert("SalesOrderLines", SalesOrderID=oid, ProductID=pid, Quantity=float(q), UnitPrice=float(price))
        return oid

    def order_status(self, oid):
        return self.one("SELECT Status FROM SalesOrders WHERE SalesOrderID = ?", oid)

    def approve_order(self, oid):                                    # ApproveSalesOrder
        if self.order_status(oid) != "DRAFT":
            raise SimError("only a draft order is approved")
        needs: Dict[int, D] = {}
        for pid, q in self.c.execute("SELECT ProductID, Quantity FROM SalesOrderLines WHERE SalesOrderID = ?",
                                     (oid,)).fetchall():
            needs[pid] = needs.get(pid, D(0)) + dec(q)
        self.check_stock(needs, self.one("SELECT WarehouseID FROM SalesOrders WHERE SalesOrderID = ?", oid), oid)
        self.c.execute("UPDATE SalesOrders SET Status = 'APPROVED', ApprovedAt = ? WHERE SalesOrderID = ?", (self.now, oid))

    def order_note(self, oid):                                       # CreateOrderDeliveryNote
        if self.order_status(oid) not in ("APPROVED", "PREPARING", "PARTIAL"):
            raise SimError("a delivery note is made from an open order")
        if self.one("SELECT COUNT(*) FROM StockNotes WHERE SalesOrderID = ? AND Status = 'DRAFT'", oid):
            raise SimError("the order has a draft delivery note")
        cust, wh = self.c.execute("SELECT CustomerID, WarehouseID FROM SalesOrders WHERE SalesOrderID = ?",
                                  (oid,)).fetchone()
        nid = self.stock_note("DELIVERY", wh, cust, [])
        self.c.execute("UPDATE StockNotes SET SalesOrderID = ? WHERE StockNoteID = ?", (oid, nid))
        for lid, pid, q, price in self.c.execute(
                "SELECT SalesOrderLineID, ProductID, RemainingQty, UnitPrice FROM qrySalesOrderLineStatus "
                "WHERE SalesOrderID = ? AND RemainingQty > 0 ORDER BY SalesOrderLineID", (oid,)).fetchall():
            self.insert("StockNoteLines", StockNoteID=nid, ProductID=pid, Quantity=q, UnitPrice=price, UnitCost=0,
                        SalesOrderLineID=lid)
        return nid

    def check_order_note(self, nid, oid):                            # OrderNoteProblem
        if self.order_status(oid) not in ("APPROVED", "PREPARING", "PARTIAL"):
            raise SimError("the order of this note is not open")
        for lid, pid, q in self.c.execute("SELECT SalesOrderLineID, ProductID, Sum(Quantity) FROM StockNoteLines "
                                          "WHERE StockNoteID = ? AND SalesOrderLineID Is Not Null "
                                          "GROUP BY SalesOrderLineID, ProductID", (nid,)).fetchall():
            row = self.c.execute("SELECT SalesOrderID, ProductID, RemainingQty FROM qrySalesOrderLineStatus "
                                 "WHERE SalesOrderLineID = ?", (lid,)).fetchone()
            if row is None or row[0] != oid or row[1] != pid:
                raise SimError("a note line does not match its order line")
            if dec(q) > dec(row[2]):
                raise SimError(f"more than what is left of the order: {q} > {row[2]}")

    def sync_order(self, oid):                                       # SyncSalesOrder
        st, prepared = self.c.execute("SELECT Status, PreparedAt FROM SalesOrders WHERE SalesOrderID = ?",
                                      (oid,)).fetchone()
        if st not in ("APPROVED", "PREPARING", "PARTIAL", "DELIVERED", "INVOICED"):
            return
        delivered, invoiced, remaining = (dec(v or 0) for v in self.c.execute(
            "SELECT Sum(DeliveredQty), Sum(InvoicedQty), Sum(RemainingQty) FROM qrySalesOrderLineStatus "
            "WHERE SalesOrderID = ?", (oid,)).fetchone())
        if delivered == 0:
            new = "PREPARING" if prepared else "APPROVED"
        elif remaining > 0:
            new = "PARTIAL"
        else:
            new = "INVOICED" if invoiced >= delivered else "DELIVERED"
        self.c.execute("UPDATE SalesOrders SET Status = ? WHERE SalesOrderID = ?", (new, oid))

    def cancel_order(self, oid):                                     # CancelSalesOrder
        if self.order_status(oid) not in ("DRAFT", "APPROVED", "PREPARING", "PARTIAL"):
            raise SimError("the order is delivered or cancelled")
        if self.one("SELECT COUNT(*) FROM StockNotes WHERE SalesOrderID = ? AND Status = 'DRAFT'", oid):
            raise SimError("the order has a draft delivery note")
        delivered = dec(self.one("SELECT Sum(DeliveredQty) FROM qrySalesOrderLineStatus WHERE SalesOrderID = ?", oid) or 0)
        self.c.execute("UPDATE SalesOrders SET Status = ? WHERE SalesOrderID = ?",
                       ("CLOSED" if delivered > 0 else "CANCELLED", oid))

    # ------------------------------------------------------------- the rep day (modVanSales, docs/63)
    def open_rep_day(self, rep, store=1):                            # OpenRepDay
        van = self.one("SELECT Min(WarehouseID) FROM Warehouses WHERE WarehouseType = 'VAN' AND IsActive = 1 "
                       "AND SalesRepID = ?", rep)
        box = self.one("SELECT Min(CashBoxID) FROM CashBoxes WHERE BoxType = 'CUSTODY' AND IsActive = 1 "
                       "AND SalesRepID = ?", rep)
        if not van or not box:
            raise SimError("the rep needs a van warehouse and a custody box")
        if self.one("SELECT COUNT(*) FROM RepDays WHERE Status = 'OPEN' AND SalesRepID = ?", rep):
            raise SimError("the rep has an open day")
        return self.insert("RepDays", DayNumber=self.next_number("REP_DAY"), DayDate=self.now[:10] + " 00:00:00",
                           SalesRepID=rep, WarehouseID=van, CashBoxID=box, StoreID=store, Status="OPEN",
                           OpenedAt=self.now, EmployeeID=self.user)

    def act_as_rep(self, did):                                       # StartActingAsRep
        self.acting = self.c.execute("SELECT WarehouseID, CashBoxID, SalesRepID FROM RepDays WHERE RepDayID = ?",
                                     (did,)).fetchone()

    def settle_rep_day(self, did):                                   # SettleRepDay
        van, box, opened = self.c.execute("SELECT WarehouseID, CashBoxID, OpenedAt FROM RepDays WHERE RepDayID = ?",
                                          (did,)).fetchone()
        if self.one("SELECT COUNT(*) FROM StockTransfers WHERE Status In ('DRAFT', 'SENT') AND "
                    "(FromWarehouseID = ? OR ToWarehouseID = ?)", van, van):
            raise SimError("the van has transfers not complete")
        count = self.one("SELECT Max(StockCountID) FROM StockCounts WHERE Status = 'POSTED' AND WarehouseID = ? "
                         "AND PostedAt >= ?", van, opened)
        closing = self.one("SELECT Max(ClosingID) FROM CashClosings WHERE CashBoxID = ? AND ClosingDate >= ?", box, opened)
        if count is None or closing is None:
            raise SimError("count the van and close the custody box first")
        employee = self.one("SELECT r.EmployeeID FROM RepDays AS d INNER JOIN SalesReps AS r ON d.SalesRepID = "
                            "r.SalesRepID WHERE d.RepDayID = ?", did)
        shortage = -dec(self.one("SELECT CountDiffValue FROM RepDaySummaryQuery WHERE RepDayID = ?", did) or 0
                        ).quantize(D("0.01"))
        if shortage < 0 or employee is None:
            shortage = D(0)
        self.c.execute("UPDATE RepDays SET Status = 'SETTLED', SettledAt = ?, StockCountID = ?, ClosingID = ?, "
                       "GoodsShortage = ?, AdvanceEmployeeID = ? WHERE RepDayID = ?",
                       (self.now, count, closing, float(shortage), employee if shortage > 0 else None, did))
        self.acting = None
        if shortage > 0:
            self.sync_journal()

    # ------------------------------------------------------------- routes, visits and rep limits (modRepRoutes, docs/64)
    def rep_for(self, customer):                                     # SalesRepFor
        if self.acting:
            return self.acting[2]
        rep = self.one("SELECT c.SalesRepID FROM Customers AS c INNER JOIN SalesReps AS s ON c.SalesRepID = s.SalesRepID "
                       "WHERE s.IsActive = 1 AND c.CustomerID = ?", customer)
        return rep or self.one("SELECT Min(SalesRepID) FROM SalesReps WHERE IsActive = 1 AND EmployeeID = ?", self.user)

    def session_rep(self):                                           # SessionRepID
        if self.acting:
            return self.acting[2]
        return self.one("SELECT Min(SalesRepID) FROM SalesReps WHERE IsActive = 1 AND EmployeeID = ?", self.user) or 0

    def rep_price(self, rep, pid):                                   # RepProductPrice
        return self.one("SELECT UnitPrice FROM RepPrices WHERE SalesRepID = ? AND ProductID = ?", rep, pid) if rep else None

    def rep_credit_problem(self, rep, remaining):                    # RepCreditProblem
        if not rep or remaining <= 0:
            return False
        limit = dec(self.one("SELECT CreditLimit FROM SalesReps WHERE SalesRepID = ?", rep) or 0)
        bal = dec(self.one("SELECT Sum(CurrentBalance) FROM Customers WHERE CurrentBalance > 0 AND SalesRepID = ?", rep) or 0)
        return limit > 0 and bal + remaining > limit

    @staticmethod
    def weekday(d):                                                  # VBA Weekday(d, vbSunday): Sunday = 1
        return dt.date.fromisoformat(str(d)[:10]).isoweekday() % 7 + 1

    def create_visit_plan(self, rep, d):                             # CreateVisitPlan
        d = str(d)[:10] + " 00:00:00"
        if not self.one("SELECT Count(*) FROM RouteStops WHERE IsActive = 1 AND SalesRepID = ? AND VisitWeekday = ?",
                        rep, self.weekday(d)):
            raise SimError("no customers on the route of this weekday")
        cur = self.c.execute(
            "INSERT INTO RepVisits (VisitDate, SalesRepID, CustomerID, IsPlanned, StopOrder, Result, EmployeeID) "
            "SELECT ?, s.SalesRepID, s.CustomerID, 1, s.StopOrder, 'PENDING', ? FROM RouteStops AS s INNER JOIN Customers "
            "AS c ON s.CustomerID = c.CustomerID WHERE s.IsActive = 1 AND c.IsActive = 1 AND s.SalesRepID = ? AND "
            "s.VisitWeekday = ? AND s.CustomerID NOT IN (SELECT v.CustomerID FROM RepVisits AS v WHERE v.VisitDate = ? "
            "AND v.SalesRepID = ?)", (d, self.user, rep, self.weekday(d), d, rep))
        return cur.rowcount

    def add_visit(self, rep, customer, d):                           # AddRepVisit
        d = str(d)[:10] + " 00:00:00"
        if self.one("SELECT Count(*) FROM RepVisits WHERE VisitDate = ? AND SalesRepID = ? AND CustomerID = ?",
                    d, rep, customer):
            raise SimError("the customer is in the visits of the day")
        order = (self.one("SELECT Max(StopOrder) FROM RepVisits WHERE VisitDate = ? AND SalesRepID = ?", d, rep) or 0) + 1
        return self.insert("RepVisits", VisitDate=d, SalesRepID=rep, CustomerID=customer, IsPlanned=0, StopOrder=order,
                           Result="PENDING", EmployeeID=self.user)

    def suggested_result(self, vid):                                 # SuggestedVisitResult
        cust, d = self.c.execute("SELECT CustomerID, VisitDate FROM RepVisits WHERE RepVisitID = ?", (vid,)).fetchone()
        nxt = (dt.date.fromisoformat(str(d)[:10]) + dt.timedelta(days=1)).isoformat()
        for table, col, result in (("SalesInvoices", "InvoiceDate", "SALE"), ("SalesOrders", "OrderDate", "ORDER"),
                                   ("CustomerPayments", "PaymentDate", "PAYMENT")):
            if self.one(f"SELECT Count(*) FROM {table} WHERE CustomerID = ? AND {col} >= ? AND {col} < ?", cust, d, nxt):
                return result
        return ""

    def record_visit(self, vid, result=None, notes=None):            # RecordRepVisit
        result = result or self.suggested_result(vid)
        if result not in ("ORDER", "SALE", "PAYMENT", "NO_SALE", "CLOSED"):
            raise SimError("choose the result of the visit")
        self.c.execute("UPDATE RepVisits SET Result = ?, VisitedAt = ?, EmployeeID = ?, Notes = Coalesce(?, Notes) "
                       "WHERE RepVisitID = ?", (result, self.now, self.user, notes, vid))

    def _note_order(self, nid):
        return self.one("SELECT SalesOrderID FROM StockNotes WHERE StockNoteID = ?", nid)

    # ------------------------------------------------------------- purchases
    def purchase(self, sid, lines, credit, paid=None, charge_vat=True, supplier_no=None,
                 discount=0, note=None):                            # PostPurchaseFromCart
        out = P.calc([P.LineIn(dec(q), dec(c), D(0), VAT if charge_vat else D(0)) for _, q, c in lines],
                     dec(discount), False)
        tendered = (D(0) if credit else out.total) if paid is None else dec(paid)
        paid_amt, remaining, _ = P.settle(out.total, tendered, credit)
        no = self.next_number("PURCHASE_INVOICE")
        inv = self.insert("PurchaseInvoices", InvoiceNumber=no, SupplierInvoiceNo=supplier_no, InvoiceDate=self.now,
                          SupplierID=sid, EmployeeID=self.user, PaymentType="CREDIT" if credit else "CASH",
                          PaymentMethodID=1, SubTotal=float(out.subtotal), Discount=float(out.discount),
                          TaxableAmount=float(out.taxable), Tax=float(out.tax), TotalAmount=float(out.total),
                          PaidAmount=float(paid_amt), RemainingAmount=float(remaining),
                          CashBoxID=self.box_for(1, paid_amt),
                          WarehouseID=self.one("SELECT WarehouseID FROM StockNotes WHERE StockNoteID = ?", note)
                          if note else self.warehouse())
        for i, ((pid, q, c), ln) in enumerate(zip(lines, out.lines)):
            self.insert("PurchaseInvoiceDetails", PurchaseInvoiceID=inv, LineNumber=i + 1, ProductID=pid,
                        Quantity=float(q), UnitCost=float(ln.unit_price), Discount=float(ln.discount),
                        NetAmount=float(ln.net), VATRate=float(VAT if charge_vat else 0), Tax=float(ln.tax),
                        LineTotal=float(ln.total))
            if not note:                                             # the note brought the goods in already
                cost = P.purchase_unit_cost(ln.net, ln.total, dec(q), self.vat_registered)
                self.apply_stock(pid, dec(q), TT["PURCHASE"], cost, "PURCHASE", inv, no, recalc=True)
            self.c.execute("UPDATE Products SET PurchasePrice = ? WHERE ProductID = ?", (float(ln.unit_price), pid))
        if note:
            self._mark_invoiced(note, "PurchaseInvoiceID", inv)
        if remaining:
            self.adjust("Suppliers", "SupplierID", sid, remaining)
        return inv

    def purchase_return(self, inv, qty_by_detail, cash_refund=False):    # PostPurchaseReturn
        sid = self.one("SELECT SupplierID FROM PurchaseInvoices WHERE PurchaseInvoiceID = ?", inv)
        rows, total_sum, tax_sum = [], D(0), D(0)
        needs: Dict[int, D] = {}
        for detail, qty in qty_by_detail.items():
            pid, q, total, tax, net = self.c.execute(
                "SELECT ProductID, Quantity, LineTotal, Tax, NetAmount FROM PurchaseInvoiceDetails "
                "WHERE PurchaseDetailID = ?", (detail,)).fetchone()
            prev = self.c.execute("SELECT Sum(Quantity), Sum(LineTotal), Sum(Tax) FROM PurchaseReturnDetails "
                                  "WHERE PurchaseDetailID = ?", (detail,)).fetchone()
            pq, pt, px = (dec(v) for v in prev)
            r_net, r_tax, r_total = P.return_amounts(dec(q), dec(total), dec(tax), pq, pt, px, dec(qty))
            cost = P.purchase_unit_cost(dec(net), dec(total), dec(q), self.vat_registered)
            rows.append((detail, pid, dec(qty), r_net, r_tax, r_total, cost))
            needs[pid] = needs.get(pid, D(0)) + dec(qty)
            total_sum += r_total
            tax_sum += r_tax
        self.check_stock(needs)
        refunded = total_sum if cash_refund else D(0)
        no = self.next_number("PURCHASE_RETURN")
        ret = self.insert("PurchaseReturns", ReturnNumber=no, ReturnDate=self.now, PurchaseInvoiceID=inv,
                          SupplierID=sid, EmployeeID=self.user, Reason="DEMO", RefundType="CASH" if cash_refund
                          else "CREDIT", SubTotal=float(total_sum - tax_sum), Discount=0,
                          TaxableAmount=float(total_sum - tax_sum), Tax=float(tax_sum),
                          TotalAmount=float(total_sum), RefundedAmount=float(refunded),
                          CashBoxID=self.box_for(1, refunded))
        for detail, pid, qty, r_net, r_tax, r_total, cost in rows:
            self.insert("PurchaseReturnDetails", PurchaseReturnID=ret, PurchaseDetailID=detail, ProductID=pid,
                        Quantity=float(qty), UnitCost=float(cost), Discount=0, NetAmount=float(r_net),
                        VATRate=float(VAT), Tax=float(r_tax), LineTotal=float(r_total))
            self.apply_stock(pid, -qty, TT["PURCHASE_RETURN"], cost, "PURCHASE_RETURN", ret, no, recalc=True)
        if refunded - total_sum:
            self.adjust("Suppliers", "SupplierID", sid, refunded - total_sum)
        return ret, total_sum, tax_sum

    def payment(self, sid, amount):                                     # PostSupplierPayment
        no = self.next_number("SUPPLIER_PAYMENT")
        self.insert("SupplierPayments", PaymentNumber=no, SupplierID=sid, PaymentDate=self.now,
                    Amount=float(amount), PaymentMethodID=1, EmployeeID=self.user, CashBoxID=self.box_for(1, amount))
        self.adjust("Suppliers", "SupplierID", sid, -dec(amount))

    # ------------------------------------------------------------- sales
    def sale(self, lines: List[Tuple[int, object]], customer=1, credit=False, paid=None,
             invoice_discount=0, note=None):                            # PostSaleFromCart
        prods = []
        noted = self._note_lines(note) if note else None
        for i, (pid, q) in enumerate(lines):
            price, avg, cat = self.c.execute("SELECT SellingPrice, AverageCost, VATCategory FROM Products "
                                             "WHERE ProductID = ?", (pid,)).fetchone()
            if noted:                                                    # the price and cost of the note line
                price, avg = noted[i]
            elif self.rep_price(self.session_rep(), pid) is not None:    # the rep's price list (AddLine)
                price = self.rep_price(self.session_rep(), pid)
            prods.append((pid, dec(q), dec(price), dec(avg), cat or "S"))
        out = P.calc([P.LineIn(q, price, D(0), VAT if cat == "S" else D(0)) for _, q, price, _, cat in prods],
                     dec(invoice_discount), True)
        tendered = (D(0) if credit else out.total) if paid is None else dec(paid)
        paid_amt, remaining, change = P.settle(out.total, tendered, credit)
        allow, limit, bal, system = self.c.execute(
            "SELECT AllowCredit, CreditLimit, CurrentBalance, IsSystem FROM Customers WHERE CustomerID = ?",
            (customer,)).fetchone()
        if (credit or remaining > 0) and (not allow or system):
            raise SimError(f"customer {customer} may not buy on credit")
        if (credit or remaining > 0) and dec(limit) > 0 and dec(bal) + remaining > dec(limit):
            raise SimError(f"credit limit of customer {customer}")
        rep = self.rep_for(customer)
        if self.rep_credit_problem(rep, remaining):
            raise SimError(f"credit limit of rep {rep}")
        needs: Dict[int, D] = {}
        for pid, q, *_ in prods:
            needs[pid] = needs.get(pid, D(0)) + q
        if not note:
            self.check_stock(needs)
        no = self.next_number("SALES_INVOICE")
        inv = self.insert("SalesInvoices", InvoiceNumber=no, InvoiceDate=self.now, CustomerID=customer,
                          EmployeeID=self.user, PaymentType="CREDIT" if credit else "CASH", PaymentMethodID=1,
                          SubTotal=float(out.subtotal), Discount=float(out.discount),
                          TaxableAmount=float(out.taxable), Tax=float(out.tax), TotalAmount=float(out.total),
                          PaidAmount=float(paid_amt), RemainingAmount=float(remaining),
                          AmountTendered=float(tendered), ChangeDue=float(change),
                          CashBoxID=self.box_for(1, paid_amt), SalesRepID=rep,
                          WarehouseID=self.one("SELECT WarehouseID FROM StockNotes WHERE StockNoteID = ?", note)
                          if note else self.warehouse())
        for i, ((pid, q, _, avg, cat), ln) in enumerate(zip(prods, out.lines)):
            self.insert("SalesInvoiceDetails", SalesInvoiceID=inv, LineNumber=i + 1, ProductID=pid,
                        Quantity=float(q), UnitPrice=float(ln.unit_price), Discount=float(ln.discount),
                        NetAmount=float(ln.net), VATCategory=cat, VATRate=float(VAT if cat == "S" else 0),
                        Tax=float(ln.tax), LineTotal=float(ln.total), UnitCost=float(avg))
            if not note:                                                 # the note took the goods out already
                self.apply_stock(pid, -q, TT["SALE"], avg, "SALE", inv, no)
        if note:
            self._mark_invoiced(note, "SalesInvoiceID", inv)
        if remaining:
            self.adjust("Customers", "CustomerID", customer, remaining)
        return inv

    def sales_return(self, inv, qty_by_line: Dict[int, object], cash_refund=True):   # PostSalesReturn
        customer = self.one("SELECT CustomerID FROM SalesInvoices WHERE SalesInvoiceID = ?", inv)
        if customer == 1:
            cash_refund = True
        rows, total_sum, tax_sum, disc_sum = [], D(0), D(0), D(0)
        for line_no, qty in qty_by_line.items():
            detail, pid, q, total, tax, unit, cost, cat = self.c.execute(
                "SELECT SalesDetailID, ProductID, Quantity, LineTotal, Tax, UnitPrice, UnitCost, VATCategory "
                "FROM SalesInvoiceDetails WHERE SalesInvoiceID = ? AND LineNumber = ?", (inv, line_no)).fetchone()
            prev = self.c.execute("SELECT Sum(Quantity), Sum(LineTotal), Sum(Tax) FROM SalesReturnDetails "
                                  "WHERE SalesDetailID = ?", (detail,)).fetchone()
            pq, pt, px = (dec(v) for v in prev)
            r_net, r_tax, r_total = P.return_amounts(dec(q), dec(total), dec(tax), pq, pt, px, dec(qty))
            disc = max(D(0), P.r2(dec(qty) * dec(unit)) - r_net)
            rows.append((detail, pid, dec(qty), dec(unit), disc, r_net, cat, r_tax, r_total, dec(cost)))
            total_sum += r_total
            tax_sum += r_tax
            disc_sum += disc
        refunded = total_sum if cash_refund else D(0)
        no = self.next_number("SALES_RETURN")
        wh = self.one("SELECT WarehouseID FROM SalesInvoices WHERE SalesInvoiceID = ?", inv) or self.warehouse()
        net_sum = total_sum - tax_sum
        ret = self.insert("SalesReturns", ReturnNumber=no, ReturnDate=self.now, SalesInvoiceID=inv,
                          CustomerID=customer, EmployeeID=self.user, Reason="DEMO",
                          RefundType="CASH" if cash_refund else "CREDIT", SubTotal=float(net_sum + disc_sum),
                          Discount=float(disc_sum), TaxableAmount=float(net_sum), Tax=float(tax_sum),
                          TotalAmount=float(total_sum), RefundedAmount=float(refunded),
                          CashBoxID=self.box_for(1, refunded), WarehouseID=wh)
        for detail, pid, qty, unit, disc, r_net, cat, r_tax, r_total, cost in rows:
            self.insert("SalesReturnDetails", SalesReturnID=ret, SalesDetailID=detail, ProductID=pid,
                        Quantity=float(qty), UnitPrice=float(unit), Discount=float(disc), NetAmount=float(r_net),
                        VATCategory=cat, VATRate=float(VAT if cat == "S" else 0), Tax=float(r_tax),
                        LineTotal=float(r_total), UnitCost=float(cost), ReturnToStock=1)
            self.apply_stock(pid, qty, TT["SALES_RETURN"], cost, "SALES_RETURN", ret, no, recalc=True, warehouse=wh)
        if refunded - total_sum:
            self.adjust("Customers", "CustomerID", customer, refunded - total_sum)
        return ret, total_sum

    def customer_payment(self, cid, amount):                            # PostCustomerPayment
        no = self.next_number("CUSTOMER_PAYMENT")
        self.insert("CustomerPayments", PaymentNumber=no, CustomerID=cid, PaymentDate=self.now,
                    Amount=float(amount), PaymentMethodID=1, EmployeeID=self.user, CashBoxID=self.box_for(1, amount))
        self.adjust("Customers", "CustomerID", cid, -dec(amount))

    # ------------------------------------------------------------- inventory
    def manual(self, pid, tt, qty, cost=None):                          # PostManualStock
        no = self.next_number("STOCK_ADJUST")
        if tt == TT["STOCK_OUT"]:
            self.check_stock({pid: dec(qty)})
            self.apply_stock(pid, -dec(qty), tt, self.avg(pid), "MANUAL", None, no)
        else:
            self.apply_stock(pid, dec(qty), tt, dec(cost) if cost is not None else self.avg(pid), "MANUAL", None,
                             no, recalc=True)

    def stock_count(self, category, actual_by_product):                 # CreateStockCount + PostStockCount
        no = self.next_number("STOCK_COUNT")
        cid = self.insert("StockCounts", CountNumber=no, CountDate=self.now, CategoryID=category, Status="OPEN",
                          EmployeeID=self.user)
        self.c.execute("INSERT INTO StockCountDetails (StockCountID, ProductID, SystemQuantity, ActualQuantity, "
                       "Difference, UnitCost, DifferenceValue) SELECT ?, ProductID, CurrentQuantity, NULL, 0, "
                       "AverageCost, 0 FROM Products WHERE IsActive = 1 AND CategoryID = ?", (cid, category))
        for pid, actual in actual_by_product.items():
            self.c.execute("UPDATE StockCountDetails SET ActualQuantity = ? WHERE StockCountID = ? AND ProductID = ?",
                           (float(actual), cid, pid))
        lines, value = 0, D(0)
        for detail, pid, actual in self.c.execute(
                "SELECT StockCountDetailID, ProductID, ActualQuantity FROM StockCountDetails "
                "WHERE StockCountID = ?", (cid,)).fetchall():
            sys_qty, cost = self.stock(pid), self.avg(pid)
            act = sys_qty if actual is None else dec(actual)
            diff = act - sys_qty
            val = P.r2(diff * cost)
            self.c.execute("UPDATE StockCountDetails SET SystemQuantity = ?, Difference = ?, UnitCost = ?, "
                           "DifferenceValue = ? WHERE StockCountDetailID = ?",
                           (float(sys_qty), float(diff), float(cost), float(val), detail))
            if diff:
                self.apply_stock(pid, diff, TT["ADJUSTMENT"], cost, "STOCK_COUNT", cid, no)
                lines += 1
                value += val
        self.c.execute("UPDATE StockCounts SET Status = 'POSTED' WHERE StockCountID = ?", (cid,))
        return cid, lines, value

    def expense(self, type_id, amount, tax, description, method=1):     # frmExpenses (data screen)
        no = self.next_number("EXPENSE")
        return self.insert("Expenses", ExpenseNumber=no, ExpenseDate=self.now[:10] + " 00:00:00",
                           ExpenseTypeID=type_id, Amount=float(amount), Tax=float(tax),
                           TotalAmount=float(dec(amount) + dec(tax)), PaymentMethodID=method,
                           Description=description, EmployeeID=self.user,
                           CashBoxID=self.box_for(method, dec(amount) + dec(tax)))
