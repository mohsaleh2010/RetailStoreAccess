Attribute VB_Name = "modPayroll"
'==============================================================================
' modPayroll  -  Retail Store Management System
'
' Monthly payroll (PayrollRuns + PayrollLines, screen frmPayroll, permission PAYROLL):
'   CreatePayroll   a draft for a month: a line for each active employee "on payroll"
'                   with his salary, allowances and the advance installment to deduct.
'   the draft is edited (overtime, additions, absence, advance, penalties); each line:
'     GOSI wage  = the insured wage of the employee (Employees.InsuredWage) when > 0, else
'                  Saudi Arabia: basic + housing; Egypt: basic + housing + the other allowances (docs/116);
'                  at least Settings.GosiMinWage, at most Settings.GosiMaxWage (0 = no limit)
'     employee   = citizen (IsSaudi): wage x GosiEmployeeRate; others: 0
'     employer   = wage x GosiEmployerRate (citizen) or GosiNonSaudiRate (others)
'     salary tax = Egypt only, not for an exempt employee (SalaryTaxExempt, docs/117): the monthly taxable
'                  (gross - absence - employee GOSI) x 12 - Settings.SalaryTaxExemption, rounded down to 10,
'                  taxed on the brackets of SalaryTaxBrackets, / 12
'     net        = gross - absence - advance - penalties - employee GOSI - salary tax
'   PostPayroll     the entry on the last day of the month (journal source PAYROLL):
'                   5500 salaries + 5510 allowances + 5520 employer GOSI against
'                   2320 GOSI payable + 1600 advances + 4200 penalties + 2310 net payable + 2340 salary tax.
'   PayPayroll      the payment from a bank or a cash box (PAYROLL_PAYMENT): 2310 against it.
' Advances: cash vouchers of category ADVANCE carry the employee (AdvanceEmployeeID);
' AdvanceBalance = given - paid back in cash - deducted in posted payrolls.
' Same amounts as tools/sim.py (Store.payroll_line).
'==============================================================================
Option Compare Database
Option Explicit

Private Function RunField(ByVal RunID As Long, ByVal FieldName As String) As Variant
    RunField = DbValue("SELECT " & FieldName & " FROM PayrollRuns WHERE PayrollRunID = " & RunID)
End Function

Private Function CanPayroll(ByVal Action As String) As String
    If Not HasPermission("PAYROLL") Then
        CanPayroll = "·«  „·ﬂ ’·«ÕÌ… „”Ì— «·—Ê« »."
    ElseIf Not CanScreenAction("frmPayroll", Action, True) Then
        CanPayroll = "·«  „·ﬂ Â–Â «·’·«ÕÌ… ›Ì ‘«‘… „”Ì— «·—Ê« »."
    End If
End Function

'------------------------------------------------------------------------------
' Amounts
'------------------------------------------------------------------------------
Public Function CalcPayLine(ByVal Basic As Currency, ByVal Housing As Currency, ByVal OtherAllow As Currency, _
                            ByVal Overtime As Currency, ByVal Additions As Currency, ByVal Absence As Currency, _
                            ByVal Advance As Currency, ByVal OtherDed As Currency, ByVal IsSaudi As Boolean, _
                            ByVal InsuredWage As Currency, ByVal TaxExempt As Boolean, _
                            ByRef Wage As Currency, ByRef GosiEE As Currency, ByRef GosiER As Currency, _
                            ByRef SalaryTax As Currency) As Currency
    ' Returns the net salary; Wage / GosiEE / GosiER / SalaryTax are filled.
    Wage = InsuranceWage(Basic, Housing, OtherAllow, InsuredWage, IsEgypt(), Nz(SettingValue("GosiMinWage"), 0), _
                         Nz(SettingValue("GosiMaxWage"), 45000))
    If IsSaudi Then
        GosiEE = Round(Wage * Nz(SettingValue("GosiEmployeeRate"), 0.0975), 2)
        GosiER = Round(Wage * Nz(SettingValue("GosiEmployerRate"), 0.1175), 2)
    Else
        GosiEE = 0
        GosiER = Round(Wage * Nz(SettingValue("GosiNonSaudiRate"), 0.02), 2)
    End If
    SalaryTax = 0
    If IsEgypt() And Not TaxExempt Then
        SalaryTax = MonthlySalaryTax(Basic + Housing + OtherAllow + Overtime + Additions - Absence - GosiEE)
    End If
    CalcPayLine = Basic + Housing + OtherAllow + Overtime + Additions - Absence - Advance - OtherDed - GosiEE - SalaryTax
End Function

Public Function MonthlySalaryTax(ByVal Taxable As Currency) As Currency
    ' The Egyptian salary tax of a month (docs/117): the taxable of the month (after the employee's insurance) x 12,
    ' less the personal exemption, rounded down to 10, taxed on the brackets, then / 12.
    Dim annual As Currency
    annual = Taxable * 12 - Nz(SettingValue("SalaryTaxExemption"), 20000)
    If annual <= 0 Then Exit Function
    annual = Int(annual / 10) * 10
    MonthlySalaryTax = Round(AnnualSalaryTax(annual) / 12, 2)
End Function

Public Function AnnualSalaryTax(ByVal Income As Currency) As Currency
    ' The tax of a yearly income on SalaryTaxBrackets in order (UpTo = 0 = the last, with no top). When the income is
    ' above the FlatAbove of a bracket, the brackets before it are dropped: the income up to its top is taxed at its
    ' rate (the last such bracket counts), then what is above at the following brackets.
    Dim rs As DAO.Recordset, tops() As Currency, rates() As Double, flats() As Currency, n As Long, i As Long
    Dim k As Long, lower As Currency, upper As Currency, tax As Double, lastRate As Double, hasLast As Boolean
    If Income <= 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT UpTo, TaxRate, FlatAbove FROM SalaryTaxBrackets ORDER BY UpTo", _
                                     dbOpenSnapshot, dbSeeChanges)
    Do Until rs.EOF
        If Nz(rs!UpTo, 0) > 0 Then
            n = n + 1
            ReDim Preserve tops(1 To n)
            ReDim Preserve rates(1 To n)
            ReDim Preserve flats(1 To n)
            tops(n) = rs!UpTo
            rates(n) = Nz(rs!TaxRate, 0)
            flats(n) = Nz(rs!FlatAbove, 0)
        Else
            hasLast = True
            lastRate = Nz(rs!TaxRate, 0)
        End If
        rs.MoveNext
    Loop
    rs.Close
    If hasLast Then
        n = n + 1
        ReDim Preserve tops(1 To n)
        ReDim Preserve rates(1 To n)
        ReDim Preserve flats(1 To n)
        tops(n) = 0
        rates(n) = lastRate
        flats(n) = 0
    End If
    If n = 0 Then Exit Function
    For i = 1 To n
        If flats(i) > 0 And Income > flats(i) Then k = i
    Next
    If k > 0 Then
        upper = Income
        If tops(k) > 0 And tops(k) < Income Then upper = tops(k)
        tax = upper * rates(k)
        lower = upper
    End If
    For i = k + 1 To n
        If Income > lower Then
            upper = Income
            If tops(i) > 0 And tops(i) < Income Then upper = tops(i)
            If upper > lower Then
                tax = tax + (upper - lower) * rates(i)
                lower = upper
            End If
        End If
    Next
    AnnualSalaryTax = Round(tax, 2)
End Function

Public Function InsuranceWage(ByVal Basic As Currency, ByVal Housing As Currency, ByVal OtherAllow As Currency, _
                              ByVal InsuredWage As Currency, ByVal FullWage As Boolean, ByVal MinWage As Currency, _
                              ByVal MaxWage As Currency) As Currency
    ' The wage the shares are taken on (docs/116): the insured wage of the employee when typed, else the salary
    ' (Egypt: basic + housing + the other fixed allowances; Saudi Arabia: basic + housing), between the limits.
    Dim w As Currency
    If InsuredWage > 0 Then
        w = InsuredWage
    ElseIf FullWage Then
        w = Basic + Housing + OtherAllow
    Else
        w = Basic + Housing
    End If
    If MinWage > 0 And w > 0 And w < MinWage Then w = MinWage
    If MaxWage > 0 And w > MaxWage Then w = MaxWage
    InsuranceWage = w
End Function

Public Function AdvanceBalance(ByVal EmployeeID As Long) As Currency
    ' Advances not paid back yet (posted payrolls only).
    AdvanceBalance = Nz(DbValue("SELECT AdvanceBalance FROM qryAdvanceTotals WHERE EmployeeID = " & EmployeeID), 0)
End Function

Private Sub SaveLineAmounts(ByVal rs As DAO.Recordset)
    ' Recomputes GOSI and the net of the current record of rs (inside its Edit / AddNew).
    Dim wage As Currency, ee As Currency, er As Currency, tax As Currency
    rs!NetPay = CalcPayLine(rs!Basic, rs!Housing, rs!OtherAllow, rs!Overtime, rs!Additions, rs!AbsenceDeduction, _
                            rs!AdvanceDeduction, rs!OtherDeduction, rs!IsSaudi, Nz(rs!InsuredWage, 0), _
                            Nz(rs!SalaryTaxExempt, False), wage, ee, er, tax)
    rs!GosiWage = wage
    rs!GosiEmployee = ee
    rs!GosiEmployer = er
    rs!SalaryTax = tax
End Sub

Private Sub AddLines(ByVal RunID As Long)
    ' A line for every active employee on payroll, with the advance installment.
    Dim db As DAO.Database, e As DAO.Recordset, l As DAO.Recordset, advance As Currency, room As Currency
    Dim wage As Currency, ee As Currency, er As Currency, tax As Currency
    Set db = CurrentDb
    Set e = db.OpenRecordset("SELECT * FROM Employees WHERE OnPayroll <> 0 AND IsActive <> 0 AND BasicSalary > 0 " & _
                             "ORDER BY EmployeeName", dbOpenSnapshot)
    Set l = db.OpenRecordset("PayrollLines", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    Do Until e.EOF
        l.AddNew
        l!PayrollRunID = RunID
        l!EmployeeID = e!EmployeeID
        l!EmployeeName = Left$(e!EmployeeName, 100)
        l!CostCenterID = e!CostCenterID
        l!IsSaudi = Nz(e!IsSaudi, False)
        l!InsuredWage = Nz(e!InsuredWage, 0)
        l!SalaryTaxExempt = Nz(e!SalaryTaxExempt, False)
        l!Basic = Nz(e!BasicSalary, 0)
        l!Housing = Nz(e!HousingAllowance, 0)
        l!OtherAllow = Nz(e!TransportAllowance, 0) + Nz(e!OtherAllowance, 0)
        l!Overtime = 0: l!Additions = 0: l!AbsenceDeduction = 0: l!OtherDeduction = 0
        ' the advance: the installment (or all of it), not more than the salary leaves
        advance = AdvanceBalance(e!EmployeeID)
        If Nz(e!AdvanceInstallment, 0) > 0 And advance > e!AdvanceInstallment Then advance = e!AdvanceInstallment
        room = CalcPayLine(l!Basic, l!Housing, l!OtherAllow, 0, 0, 0, 0, 0, l!IsSaudi, l!InsuredWage, l!SalaryTaxExempt, _
                           wage, ee, er, tax)
        If advance > room Then advance = room
        If advance < 0 Then advance = 0
        l!AdvanceDeduction = advance
        SaveLineAmounts l
        l.Update
        e.MoveNext
    Loop
    e.Close
    l.Close
End Sub

'------------------------------------------------------------------------------
' Draft, posting, payment
'------------------------------------------------------------------------------
Public Function CreatePayroll(ByVal AnyDayOfMonth As Date, ByRef RunID As Long) As String
    Dim m As Date, rs As DAO.Recordset
    RunID = 0
    CreatePayroll = CanPayroll("ADD")
    If Len(CreatePayroll) > 0 Then Exit Function
    m = MonthEnd(AnyDayOfMonth)                                      ' modAssets
    If Not IsNull(DbValue("SELECT PayrollRunID FROM PayrollRuns WHERE PayMonth = " & SqlDate(m))) Then
        CreatePayroll = "ÌÊÃœ „”Ì— ·‘Â— " & Format$(m, "yyyy/mm") & " »«·›⁄·."
        Exit Function
    End If
    If DateSerial(Year(m), Month(m), 1) > Date Then
        CreatePayroll = "·« Ìı‰‘√ „”Ì— ·‘Â— ·„ Ì»œ√."
        Exit Function
    End If
    If Nz(DbValue("SELECT COUNT(*) FROM Employees WHERE OnPayroll <> 0 AND IsActive <> 0 AND BasicSalary > 0"), 0) = 0 Then
        CreatePayroll = "·« ÌÊÃœ „ÊŸ›Ê‰ ›Ì „”Ì— «·—Ê« »: Õœ¯œ ´›Ì „”Ì— «·—Ê« »ª Ê«·—« » «·√”«”Ì ›Ì ‘«‘… «·„” Œœ„Ì‰."
        Exit Function
    End If
    CreatePayroll = ClosedPeriodProblem(m)
    If Len(CreatePayroll) > 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset("PayrollRuns", dbOpenDynaset, dbSeeChanges)
    rs.AddNew
    rs!RunNumber = NextNumber("PAYROLL")
    rs!PayMonth = m
    rs!Status = "DRAFT"
    rs!PaidAmount = 0
    rs!EmployeeID = CurrentUserID()
    rs.Update
    rs.Bookmark = rs.LastModified
    RunID = rs!PayrollRunID
    rs.Close
    AddLines RunID
    LogAction "PAYROLL_CREATE", "PayrollRuns", Format$(m, "yyyy-mm")
End Function

Public Function RebuildPayroll(ByVal RunID As Long) As String
    ' The draft again from the employees' data (the changes made in it are lost).
    RebuildPayroll = CanPayroll("EDIT")
    If Len(RebuildPayroll) = 0 And Nz(RunField(RunID, "Status"), "") <> "DRAFT" Then RebuildPayroll = "«·„”Ì— ·Ì” „”Êœ…."
    If Len(RebuildPayroll) > 0 Then Exit Function
    CurrentDb.Execute "DELETE FROM PayrollLines WHERE PayrollRunID = " & RunID, dbFailOnError + dbSeeChanges
    AddLines RunID
End Function

Public Function RecalcPayroll(ByVal RunID As Long) As String
    ' GOSI and net of every line of a draft (after the lines were edited).
    Dim rs As DAO.Recordset
    If Nz(RunField(RunID, "Status"), "") <> "DRAFT" Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM PayrollLines WHERE PayrollRunID = " & RunID, dbOpenDynaset, dbSeeChanges)
    Do Until rs.EOF
        rs.Edit
        SaveLineAmounts rs
        rs.Update
        rs.MoveNext
    Loop
    rs.Close
End Function

Public Function PayrollProblem(ByVal RunID As Long) As String
    ' The checks of a draft before posting ("" = fine).
    Dim rs As DAO.Recordset, p As String
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM PayrollLines WHERE PayrollRunID = " & RunID & " ORDER BY EmployeeName", _
                                     dbOpenSnapshot, dbSeeChanges)
    If rs.EOF Then p = "«·„”Ì— »·« √”ÿ—."
    Do Until rs.EOF Or Len(p) > 0
        If rs!Overtime < 0 Or rs!Additions < 0 Or rs!AbsenceDeduction < 0 Or rs!AdvanceDeduction < 0 Or rs!OtherDeduction < 0 Then
            p = rs!EmployeeName & ": «·„»«·€ ·«  ﬂÊ‰ ”«·»…."
        ElseIf rs!AbsenceDeduction > rs!Basic + rs!Housing Then
            p = rs!EmployeeName & ": Œ’„ «·€Ì«» √ﬂ»— „‰ «·√”«”Ì Ê«·”ﬂ‰."
        ElseIf rs!AdvanceDeduction > AdvanceBalance(rs!EmployeeID) Then
            p = rs!EmployeeName & ": Œ’„ «·”·›… √ﬂ»— „‰ —’Ìœ ”·›Â (" & Format$(AdvanceBalance(rs!EmployeeID), "#,##0.00") & ")."
        ElseIf rs!NetPay < 0 Then
            p = rs!EmployeeName & ": «·Œ’Ê„«  √ﬂ»— „‰ «·—« »."
        End If
        rs.MoveNext
    Loop
    rs.Close
    PayrollProblem = p
End Function

Public Function PostPayroll(ByVal RunID As Long) As String
    Dim pm As Variant
    PostPayroll = CanPayroll("EDIT")
    If Len(PostPayroll) > 0 Then Exit Function
    If Nz(RunField(RunID, "Status"), "") <> "DRAFT" Then
        PostPayroll = "«·„”Ì— €Ì— „ÊÃÊœ √Ê „—ÕÛ¯·."
        Exit Function
    End If
    pm = RunField(RunID, "PayMonth")
    RecalcPayroll RunID
    PostPayroll = PayrollProblem(RunID)
    If Len(PostPayroll) = 0 Then PostPayroll = ClosedPeriodProblem(pm)
    If Len(PostPayroll) > 0 Then Exit Function
    CurrentDb.Execute "UPDATE PayrollRuns SET Status = 'POSTED', EmployeeID = " & CurrentUserID() & _
                      " WHERE PayrollRunID = " & RunID, dbFailOnError + dbSeeChanges
    LogAction "PAYROLL_POST", "PayrollRuns", Format$(pm, "yyyy-mm")
    SyncJournal
End Function

Public Function UnpostPayroll(ByVal RunID As Long) As String
    UnpostPayroll = CanPayroll("EDIT")
    If Len(UnpostPayroll) > 0 Then Exit Function
    If Nz(RunField(RunID, "Status"), "") <> "POSTED" Then
        UnpostPayroll = "«·„”Ì— €Ì— „—ÕÛ¯·."
    ElseIf Nz(RunField(RunID, "PaidAmount"), 0) <> 0 Then
        UnpostPayroll = "«·„”Ì— „’—Ê›: √·€ˆ «·’—› √Ê·«."
    ElseIf Not IsNull(DbValue("SELECT TOP 1 PayrollRunID FROM PayrollRuns WHERE Status = 'POSTED' AND PayMonth > " & _
                              SqlDate(RunField(RunID, "PayMonth")))) Then
        UnpostPayroll = "ÌÊÃœ „”Ì— „—ÕÛ¯· »⁄œÂ: Œ’Ê„«  «·”·› ›ÌÂ  ⁄ „œ ⁄·Ï Â–« «·„”Ì—."
    Else
        UnpostPayroll = ClosedPeriodProblem(RunField(RunID, "PayMonth"))
    End If
    If Len(UnpostPayroll) > 0 Then Exit Function
    CurrentDb.Execute "UPDATE PayrollRuns SET Status = 'DRAFT' WHERE PayrollRunID = " & RunID, dbFailOnError + dbSeeChanges
    LogAction "PAYROLL_UNPOST", "PayrollRuns", CStr(RunID)
    SyncJournal
End Function

Public Function DeletePayroll(ByVal RunID As Long) As String
    DeletePayroll = CanPayroll("DELETE")
    If Len(DeletePayroll) = 0 And Nz(RunField(RunID, "Status"), "") <> "DRAFT" Then
        DeletePayroll = " ıÕ–› «·„”Êœ… ›ﬁÿ: √·€ˆ «· —ÕÌ· √Ê·«."
    End If
    If Len(DeletePayroll) > 0 Then Exit Function
    Dim auditBefore As Collection
    Set auditBefore = AuditSnapshot("PayrollRuns", "PayrollRunID", RunID)        ' the record as it was (modAudit)
    CurrentDb.Execute "DELETE FROM PayrollRuns WHERE PayrollRunID = " & RunID, dbFailOnError + dbSeeChanges       ' lines cascade
    AuditDeleted "PAYROLL_DELETE", "PayrollRuns", RunID, auditBefore
End Function

Public Function PayPayroll(ByVal RunID As Long, ByVal PaidDate As Variant, ByVal PaidFrom As String, _
                           ByVal BankID As Variant, ByVal CashBoxID As Variant) As String
    Dim net As Currency, pm As Date
    PayPayroll = CanPayroll("EDIT")
    If Len(PayPayroll) > 0 Then Exit Function
    If Nz(RunField(RunID, "Status"), "") <> "POSTED" Then
        PayPayroll = "—Õ¯· «·„”Ì— √Ê·«° À„ ”Ã¯· ’—›Â."
        Exit Function
    End If
    If Nz(RunField(RunID, "PaidAmount"), 0) <> 0 Then
        PayPayroll = "«·„”Ì— „’—Ê› »«·›⁄·."
        Exit Function
    End If
    net = Nz(DbValue("SELECT SumNet FROM qryPayrollTotals WHERE PayrollRunID = " & RunID), 0)
    pm = RunField(RunID, "PayMonth")
    If Not IsDate(PaidDate) Then
        PayPayroll = "«ﬂ »  «—ÌŒ «·’—›."
    ElseIf DateValue(PaidDate) > Date Then
        PayPayroll = " «—ÌŒ «·’—› »⁄œ «·ÌÊ„."
    ElseIf DateValue(PaidDate) < DateSerial(Year(pm), Month(pm), 1) Then
        PayPayroll = " «—ÌŒ «·’—› ﬁ»· ‘Â— «·„”Ì—."
    ElseIf PaidFrom = "BANK" Then
        If Nz(DbValue("SELECT COUNT(*) FROM Banks WHERE IsActive <> 0 AND BankID = " & CLng(Nz(BankID, 0))), 0) = 0 Then
            PayPayroll = "«Œ — «·»‰ﬂ."
        End If
    ElseIf PaidFrom = "CASHBOX" Then
        If IsNull(CashBoxID) Then
            PayPayroll = "«Œ — «·’‰œÊﬁ."
        ElseIf Not CanUseBox(CashBoxID) Then
            PayPayroll = BoxUseProblem(CashBoxID)
        ElseIf CashBoxBalance(CLng(CashBoxID), DateValue(PaidDate) + 1) < net Then
            PayPayroll = "—’Ìœ «·’‰œÊﬁ ›Ì " & GDate(PaidDate) & " √ﬁ· „‰ ’«›Ì «·—Ê« » (" & Format$(net, "#,##0.00") & ")."
        End If
    Else
        PayPayroll = "«Œ — «·’—› „‰ »‰ﬂ √Ê ’‰œÊﬁ."
    End If
    If Len(PayPayroll) = 0 Then PayPayroll = ClosedPeriodProblem(PaidDate)
    If Len(PayPayroll) > 0 Then Exit Function
    CurrentDb.Execute "UPDATE PayrollRuns SET PaidDate = " & SqlDate(DateValue(PaidDate)) & ", PaidFrom = " & SqlText(PaidFrom) & _
        ", BankID = " & IIf(PaidFrom = "BANK", CLng(Nz(BankID, 0)), "Null") & ", CashBoxID = " & _
        IIf(PaidFrom = "CASHBOX", CLng(Nz(CashBoxID, 0)), "Null") & ", PaidAmount = " & Str$(net) & _
        " WHERE PayrollRunID = " & RunID, dbFailOnError + dbSeeChanges
    LogAction "PAYROLL_PAY", "PayrollRuns", CStr(RunID), Format$(net, "0.00")
    SyncJournal
End Function

Public Function UndoPayrollPayment(ByVal RunID As Long) As String
    UndoPayrollPayment = CanPayroll("EDIT")
    If Len(UndoPayrollPayment) > 0 Then Exit Function
    If Nz(RunField(RunID, "PaidAmount"), 0) = 0 Then
        UndoPayrollPayment = "«·„”Ì— €Ì— „’—Ê›."
        Exit Function
    End If
    If Nz(DbValue("SELECT COUNT(*) FROM BankClearings WHERE SourceType = 'PAYROLL_PAYMENT' AND SourceID = " & RunID), 0) > 0 Then
        UndoPayrollPayment = "«·’—› „ÿ«»ﬁ ›Ì  ”ÊÌ… »‰ﬂÌ…: √·€ˆ „ÿ«»ﬁ Â √Ê·«."
        Exit Function
    End If
    UndoPayrollPayment = ClosedPeriodProblem(RunField(RunID, "PaidDate"))
    If Len(UndoPayrollPayment) > 0 Then Exit Function
    CurrentDb.Execute "UPDATE PayrollRuns SET PaidDate = Null, PaidFrom = Null, BankID = Null, CashBoxID = Null, " & _
                      "PaidAmount = 0 WHERE PayrollRunID = " & RunID, dbFailOnError + dbSeeChanges
    LogAction "PAYROLL_UNPAY", "PayrollRuns", CStr(RunID)
    SyncJournal
End Function

'------------------------------------------------------------------------------
' Screen frmPayroll (subform frmPayrollLines on PayrollLines)
'------------------------------------------------------------------------------
Private Function ShownRun(ByVal frm As Access.Form) As Long
    ShownRun = Nz(frm!txtRunID.Value, 0)
End Function

Public Sub PayrollLoad(ByVal frm As Access.Form)
    Dim last As Variant
    Calendar = vbCalGreg
    frm!txtMonth.Value = DateSerial(Year(Date), Month(Date), 1)
    frm!txtPaidDate.Value = Date
    frm!cboPaidFrom.Value = "BANK"
    frm!cboBank.Value = SettingValue("DefaultBankID")
    frm!txtGosiEE.Value = SettingValue("GosiEmployeeRate")
    frm!txtGosiER.Value = SettingValue("GosiEmployerRate")
    frm!txtGosiNonSaudi.Value = SettingValue("GosiNonSaudiRate")
    frm!txtGosiMin.Value = SettingValue("GosiMinWage")
    frm!txtGosiMax.Value = SettingValue("GosiMaxWage")
    frm!txtTaxExemption.Value = SettingValue("SalaryTaxExemption")
    last = DbValue("SELECT TOP 1 PayrollRunID FROM PayrollRuns ORDER BY PayMonth DESC")
    If Not IsNull(last) Then
        PayrollShow frm, CLng(last)
    Else
        PayrollShow frm, 0
    End If
End Sub

Public Sub PayrollShow(ByVal frm As Access.Form, ByVal RunID As Long)
    Dim status As String, draft As Boolean
    frm!txtRunID.Value = IIf(RunID = 0, Null, RunID)
    frm!cboRun.Requery
    frm!cboRun.Value = IIf(RunID = 0, Null, RunID)
    frm!subLines.Form.RecordSource = "SELECT * FROM PayrollLines WHERE PayrollRunID = " & RunID & " ORDER BY EmployeeName"
    status = Nz(RunField(RunID, "Status"), "")
    draft = (status = "DRAFT")
    frm!subLines.Form.AllowEdits = draft
    frm!btnRebuild.Enabled = draft
    frm!btnPost.Enabled = draft
    frm!btnDelete.Enabled = draft
    frm!btnUnpost.Enabled = (status = "POSTED")
    frm!btnPay.Enabled = (status = "POSTED")
    frm!btnUndoPay.Enabled = (status = "POSTED")
    PayrollTotals frm
End Sub

Public Sub PayrollTotals(ByVal frm As Access.Form)
    Dim id As Long, rs As DAO.Recordset, state As String
    id = ShownRun(frm)
    If id = 0 Then
        frm!lblState.Caption = Tr("«Œ — «·‘Â— À„ ´≈‰‘«¡ „”Ì— «·‘Â—ª.")
        frm!lblTotals.Caption = Tr(" ")
        Exit Sub
    End If
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM qryPayrollTotals WHERE PayrollRunID = " & id, dbOpenSnapshot)
    If Not rs.EOF Then
        frm!lblTotals.Caption = Tr(rs!LineCount & " „ÊŸ›   «·—Ê« » " & Format$(rs!SumSalaries, "#,##0.00") & "   «·»œ·«  " & _
            Format$(rs!SumAllowances, "#,##0.00") & "   Œ’„ «·”·› " & Format$(rs!SumAdvance, "#,##0.00") & "   «· √„Ì‰«  " & _
            Format$(rs!SumGosi, "#,##0.00") & "   «·÷—Ì»… " & Format$(rs!SumTax, "#,##0.00") & "   ’«›Ì «·—Ê« » " & Format$(rs!SumNet, "#,##0.00"))
    Else
        frm!lblTotals.Caption = Tr("«·„”Ì— »·« √”ÿ—.")
    End If
    rs.Close
    Select Case Nz(RunField(id, "Status"), "")
        Case "DRAFT"
            state = "„”Êœ… „”Ì— " & Format$(RunField(id, "PayMonth"), "yyyy/mm") & ": ⁄œ¯· «·≈÷«›Ì Ê«·Œ’Ê„«  À„ ´ —ÕÌ· «·„”Ì—ª."
        Case "POSTED"
            state = "„”Ì— " & Format$(RunField(id, "PayMonth"), "yyyy/mm") & " „—ÕÛ¯·"
            If Nz(RunField(id, "PaidAmount"), 0) <> 0 Then
                state = state & " Ê„’—Ê› ›Ì " & GDate(RunField(id, "PaidDate"))
            Else
                state = state & "° ·„ Ìı’—› »⁄œ"
            End If
    End Select
    frm!lblState.Caption = Tr(state)
End Sub

Public Sub PayrollLineChanged(ByVal lines As Access.Form)
    ' The subform: GOSI and net of the line as its amounts are typed.
    Dim wage As Currency, ee As Currency, er As Currency, tax As Currency
    If lines.NewRecord Then Exit Sub
    lines!NetPay.Value = CalcPayLine(Nz(lines!Basic.Value, 0), Nz(lines!Housing.Value, 0), Nz(lines!OtherAllow.Value, 0), _
                                   Nz(lines!Overtime.Value, 0), Nz(lines!Additions.Value, 0), Nz(lines!AbsenceDeduction.Value, 0), _
                                   Nz(lines!AdvanceDeduction.Value, 0), Nz(lines!OtherDeduction.Value, 0), _
                                   Nz(lines!IsSaudi.Value, False), Nz(lines!InsuredWage.Value, 0), _
                                   Nz(lines!SalaryTaxExempt.Value, False), wage, ee, er, tax)
    lines!GosiWage.Value = wage
    lines!GosiEmployee.Value = ee
    lines!GosiEmployer.Value = er
    lines!SalaryTax.Value = tax
    If lines.Dirty Then lines.Dirty = False
    PayrollTotals lines.Parent
End Sub

Public Sub PayrollPick(ByVal frm As Access.Form)
    If Not IsNull(frm!cboRun.Value) Then PayrollShow frm, CLng(frm!cboRun.Value)
End Sub

Public Sub PayrollCreate(ByVal frm As Access.Form)
    Dim id As Long, msg As String
    If Not IsDate(frm!txtMonth.Value) Then
        ShowWarning "«Œ — «·‘Â—."
        Exit Sub
    End If
    msg = CreatePayroll(DateValue(frm!txtMonth.Value), id)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    PayrollShow frm, id
End Sub

Private Sub PayrollDone(ByVal frm As Access.Form, ByVal Msg As String, ByVal Success As String)
    If Len(Msg) > 0 Then
        ShowWarning Msg
    Else
        ShowInfo Success
    End If
    PayrollShow frm, ShownRun(frm)
End Sub

Public Sub PayrollRebuild(ByVal frm As Access.Form)
    If ShownRun(frm) = 0 Then Exit Sub
    If Not AskYesNo("≈⁄«œ… ≈‰‘«¡ √”ÿ— «·„”Ì— „‰ »Ì«‰«  «·„ÊŸ›Ì‰ø  ÷Ì⁄ «· ⁄œÌ·«  «·„ﬂ Ê»… ›ÌÂ.") Then Exit Sub
    PayrollDone frm, RebuildPayroll(ShownRun(frm)), " „  ≈⁄«œ… ≈‰‘«¡ «·√”ÿ—."
End Sub

Public Sub PayrollPost(ByVal frm As Access.Form)
    If ShownRun(frm) = 0 Then Exit Sub
    If Not AskYesNo(" —ÕÌ· «·„”Ì— Ê≈‰‘«¡ ﬁÌœ «·—Ê« »ø") Then Exit Sub
    PayrollDone frm, PostPayroll(ShownRun(frm)), " „  —ÕÌ· «·„”Ì—."
End Sub

Public Sub PayrollUnpost(ByVal frm As Access.Form)
    If ShownRun(frm) = 0 Then Exit Sub
    If Not AskYesNo("≈·€«¡  —ÕÌ· «·„”Ì— ÊÕ–› ﬁÌœÂø") Then Exit Sub
    PayrollDone frm, UnpostPayroll(ShownRun(frm)), "⁄«œ «·„”Ì— „”Êœ…."
End Sub

Public Sub PayrollDelete(ByVal frm As Access.Form)
    Dim msg As String
    If ShownRun(frm) = 0 Then Exit Sub
    If Not AskYesNo("Õ–› „”Êœ… «·„”Ì—ø") Then Exit Sub
    msg = DeletePayroll(ShownRun(frm))
    If Len(msg) > 0 Then
        ShowWarning msg
    Else
        PayrollShow frm, 0
    End If
End Sub

Public Sub PayrollPay(ByVal frm As Access.Form)
    If ShownRun(frm) = 0 Then Exit Sub
    PayrollDone frm, PayPayroll(ShownRun(frm), frm!txtPaidDate.Value, Nz(frm!cboPaidFrom.Value, ""), frm!cboBank.Value, _
                                frm!cboBox.Value), " „  ”ÃÌ· ’—› «·—Ê« »."
End Sub

Public Sub PayrollUndoPay(ByVal frm As Access.Form)
    If ShownRun(frm) = 0 Then Exit Sub
    If Not AskYesNo("≈·€«¡ ’—› «·—Ê« » ÊÕ–› ﬁÌœÂø") Then Exit Sub
    PayrollDone frm, UndoPayrollPayment(ShownRun(frm)), " „ ≈·€«¡ «·’—›."
End Sub

Public Sub SaveGosiRates(ByVal frm As Access.Form)
    ' The GOSI rates of the coming payrolls (a posted payroll keeps its amounts).
    Dim v As Variant
    If Len(CanPayroll("EDIT")) > 0 Then
        ShowWarning CanPayroll("EDIT")
        Exit Sub
    End If
    For Each v In Array(frm!txtGosiEE.Value, frm!txtGosiER.Value, frm!txtGosiNonSaudi.Value)
        If Not IsNumeric(v) Then
            ShowWarning "«ﬂ » «·‰”» «·À·«À."
            Exit Sub
        End If
        If v < 0 Or v >= 1 Then
            ShowWarning "«·‰”»… »Ì‰ 0% Ê 100%."
            Exit Sub
        End If
    Next
    If Not IsNumeric(frm!txtGosiMax.Value) Or Nz(frm!txtGosiMax.Value, 0) < 0 Then
        ShowWarning "«ﬂ » «·Õœ «·√⁄·Ï ··√Ã— «·Œ«÷⁄ (0 = »·« Õœ)."
        Exit Sub
    End If
    If Not IsNumeric(frm!txtGosiMin.Value) Or Nz(frm!txtGosiMin.Value, 0) < 0 Then
        ShowWarning "«ﬂ » «·Õœ «·√œ‰Ï ·√Ã— «·«‘ —«ﬂ (0 = »·« Õœ)."
        Exit Sub
    End If
    If Nz(frm!txtGosiMax.Value, 0) > 0 And Nz(frm!txtGosiMin.Value, 0) > Nz(frm!txtGosiMax.Value, 0) Then
        ShowWarning "«·Õœ «·√œ‰Ï ·√Ã— «·«‘ —«ﬂ √ﬂ»— „‰ «·Õœ «·√⁄·Ï."
        Exit Sub
    End If
    If Not IsNumeric(frm!txtTaxExemption.Value) Or Nz(frm!txtTaxExemption.Value, 0) < 0 Then
        ShowWarning "«ﬂ » «·≈⁄›«¡ «·‘Œ’Ì «·”‰ÊÌ ·÷—Ì»… ﬂ”» «·⁄„·."
        Exit Sub
    End If
    CurrentDb.Execute "UPDATE Settings SET GosiEmployeeRate = " & Str$(frm!txtGosiEE.Value) & ", GosiEmployerRate = " & _
                      Str$(frm!txtGosiER.Value) & ", GosiNonSaudiRate = " & Str$(frm!txtGosiNonSaudi.Value) & _
                      ", GosiMaxWage = " & Str$(frm!txtGosiMax.Value) & ", GosiMinWage = " & Str$(frm!txtGosiMin.Value) & _
                      ", SalaryTaxExemption = " & Str$(frm!txtTaxExemption.Value) & _
                      " WHERE SettingID = 1", dbFailOnError + dbSeeChanges
    LogAction "GOSI_RATES", "Settings"
    ShowInfo " „ Õ›Ÿ ‰”» «· √„Ì‰« .  ıÿ»Û¯ﬁ ⁄·Ï «·„”Êœ«  ⁄‰œ  ⁄œÌ·Â« √Ê  —ÕÌ·Â«."
End Sub

Public Sub PrintPayroll(ByVal frm As Access.Form)
    If ShownRun(frm) = 0 Then Exit Sub
    SetQueryParam "PayrollRunID", ShownRun(frm)
    LogAction "REPORT", "PAYROLL", CStr(ShownRun(frm))
    OpenReportOrQuery "rptPayroll", "PayrollSheetQuery", "", "‘Â— " & Format$(RunField(ShownRun(frm), "PayMonth"), "yyyy/mm")
End Sub

'------------------------------------------------------------------------------
' Cash voucher of an employee advance (modCash.SaveCashVoucher)
'------------------------------------------------------------------------------
Public Function AdvanceEmployeeProblem(ByVal VoucherType As String, ByVal Category As String, _
                                       ByVal EmployeeID As Variant, ByVal Amount As Currency) As String
    If Category <> "ADVANCE" Then Exit Function
    If IsNull(EmployeeID) Then
        AdvanceEmployeeProblem = "«Œ — «·„ÊŸ› ’«Õ» «·”·›…."
    ElseIf VoucherType = "IN" And Amount > AdvanceBalance(CLng(EmployeeID)) Then
        AdvanceEmployeeProblem = "«·„»·€ √ﬂ»— „‰ —’Ìœ ”·› «·„ÊŸ› (" & Format$(AdvanceBalance(CLng(EmployeeID)), "#,##0.00") & ")."
    End If
End Function

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckPay(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
                     ByRef report As String)
    If ok Then
        passed = passed + 1
        Debug.Print "[OK] " & Title
    Else
        failed = failed + 1
        report = report & "- " & Title & vbCrLf
        Debug.Print "[X]  " & Title
    End If
End Sub

Public Function TestPayroll() As Boolean
    Dim passed As Long, failed As Long, report As String, msg As String, ws As DAO.Workspace, inTrans As Boolean
    Dim emp As Long, runID As Long, box As Long, voucher As Long, wage As Currency, ee As Currency, er As Currency
    Dim net As Currency, pm As Date, adv As Currency, tax As Currency, v As Variant
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    Debug.Print "=== TestPayroll  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    pm = DateSerial(Year(Date), Month(Date), 0)                      ' last month
    If ClosedThroughDate() >= pm Or Not IsNull(DbValue("SELECT PayrollRunID FROM PayrollRuns WHERE PayMonth = " & _
                                                          SqlDate(pm))) Then
        Debug.Print "[--] ··‘Â— «·„«÷Ì „”Ì— √Ê «·› —… „ﬁ›·…"
        GoTo Undo
    End If
    CheckPay InsuranceWage(5000, 1250, 500, 0, False, 0, 45000) = 6250 And InsuranceWage(5000, 1250, 500, 0, True, 0, 0) = 6750 And _
             InsuranceWage(5000, 1250, 500, 4000, True, 0, 0) = 4000 And InsuranceWage(1500, 0, 0, 0, True, 2700, 16700) = 2700 And _
             InsuranceWage(20000, 0, 0, 0, True, 2700, 16700) = 16700 And InsuranceWage(0, 0, 0, 0, True, 2700, 0) = 0, _
             "√Ã— «·«‘ —«ﬂ: «·”⁄ÊœÌ… Ê„’— Ê«·√Ã— «·„”ÃÛ¯· Ê«·Õœ«‰", passed, failed, report
    If Not IsEgypt() And Nz(SettingValue("GosiMinWage"), 0) = 0 Then
        net = CalcPayLine(5000, 1250, 500, 0, 0, 0, 0, 0, True, 0, False, wage, ee, er, tax)
        CheckPay wage = 6250 And ee = Round(6250 * Nz(SettingValue("GosiEmployeeRate"), 0), 2) And net = 6750 - ee And tax = 0, _
                 "«· √„Ì‰«  ··„Ê«ÿ‰ Ê’«›Ì «·—« »", passed, failed, report
    End If
    net = CalcPayLine(50000, 0, 0, 0, 0, 0, 0, 0, False, 0, True, wage, ee, er, tax)
    CheckPay (wage = Nz(SettingValue("GosiMaxWage"), 45000) Or Nz(SettingValue("GosiMaxWage"), 45000) = 0) And ee = 0, _
             "€Ì— «·„Ê«ÿ‰ Ê«·Õœ «·√⁄·Ï ··√Ã—", passed, failed, report
    ' the brackets of law 7 / 2024 (docs/117), put back inside the transaction
    CurrentDb.Execute "DELETE FROM SalaryTaxBrackets", dbFailOnError + dbSeeChanges
    For Each v In Array("40000, 0, 0", "55000, 0.1, 600000", "70000, 0.15, 700000", "200000, 0.2, 800000", _
                        "400000, 0.225, 900000", "1200000, 0.25, 1200000", "0, 0.275, 0")
        CurrentDb.Execute "INSERT INTO SalaryTaxBrackets (UpTo, TaxRate, FlatAbove) VALUES (" & v & ")", dbFailOnError + dbSeeChanges
    Next
    CheckPay AnnualSalaryTax(30000) = 0 And AnnualSalaryTax(100000) = 9750 And AnnualSalaryTax(650000) = 141250 And _
             AnnualSalaryTax(1500000) = 382500, "÷—Ì»… ﬂ”» «·⁄„· ⁄·Ï «·‘—«∆Õ Ê≈·€«¡ „« ﬁ»·Â«", passed, failed, report
    CurrentDb.Execute "UPDATE Settings SET SalaryTaxExemption = 20000 WHERE SettingID = 1", dbFailOnError + dbSeeChanges
    CheckPay MonthlySalaryTax(10000) = 812.5 And MonthlySalaryTax(2000) = 0, "÷—Ì»… «·‘Â—: «·≈⁄›«¡ «·‘Œ’Ì À„ «·‘—«∆Õ / 12", _
             passed, failed, report

    CurrentDb.Execute "UPDATE Employees SET OnPayroll = False", dbFailOnError + dbSeeChanges
    emp = CurrentUserID()
    CurrentDb.Execute "UPDATE Employees SET OnPayroll = True, BasicSalary = 4000, HousingAllowance = 1000, " & _
                      "TransportAllowance = 400, OtherAllowance = 0, IsSaudi = True, SalaryTaxExempt = True, AdvanceInstallment = 500, InsuredWage = 5000 " & _
                      "WHERE EmployeeID = " & emp, dbFailOnError + dbSeeChanges
    box = Nz(DbValue("SELECT Min(CashBoxID) FROM CashBoxes WHERE IsActive <> 0"), 0)
    adv = AdvanceBalance(emp)
    CurrentDb.Execute "INSERT INTO CashVouchers (VoucherNumber, VoucherDate, VoucherType, CashBoxID, Category, Amount, " & _
        "Description, EmployeeID, AdvanceEmployeeID) VALUES ('TEST-ADV', " & SqlDate(pm - 10) & ", 'OUT', " & box & _
        ", 'ADVANCE', 1200, 'TEST', " & emp & ", " & emp & ")", dbFailOnError + dbSeeChanges
    CheckPay AdvanceBalance(emp) = adv + 1200, "”·›… «·„ÊŸ› „‰ ”‰œ «·’—›", passed, failed, report
    msg = CreatePayroll(pm, runID)
    CheckPay Len(msg) = 0 And runID > 0 And Nz(DbValue("SELECT COUNT(*) FROM PayrollLines WHERE PayrollRunID = " & runID), 0) = 1 And _
             Nz(DbValue("SELECT AdvanceDeduction FROM PayrollLines WHERE PayrollRunID = " & runID), 0) = 500, _
             "„”Êœ… «·„”Ì— »ﬁ”ÿ «·”·›… " & msg, passed, failed, report
    CurrentDb.Execute "UPDATE PayrollLines SET AdvanceDeduction = 999999 WHERE PayrollRunID = " & runID, dbFailOnError + dbSeeChanges
    RecalcPayroll runID
    CheckPay Len(PostPayroll(runID)) > 0, "·« ÌıŒ’„ √ﬂÀ— „‰ —’Ìœ «·”·›", passed, failed, report
    CurrentDb.Execute "UPDATE PayrollLines SET AdvanceDeduction = 500, Overtime = 100 WHERE PayrollRunID = " & runID, dbFailOnError + dbSeeChanges
    msg = PostPayroll(runID)
    net = Nz(DbValue("SELECT SumNet FROM qryPayrollTotals WHERE PayrollRunID = " & runID), 0)
    CheckPay Len(msg) = 0 And net = 4000 + 1000 + 400 + 100 - 500 - Round(InsuranceWage(0, 0, 0, 5000, False, Nz(SettingValue("GosiMinWage"), 0), _
             Nz(SettingValue("GosiMaxWage"), 45000)) * Nz(SettingValue("GosiEmployeeRate"), 0), 2) And AdvanceBalance(emp) = adv + 700 And _
             Not IsNull(DbValue("SELECT EntryID FROM JournalEntries WHERE SourceType = 'PAYROLL' AND SourceID = " & runID)), _
             " —ÕÌ· «·„”Ì—: «·’«›Ì ÊŒ’„ «·”·›… Ê«·ﬁÌœ " & msg, passed, failed, report
    CheckPay Len(DeletePayroll(runID)) > 0, "·« ÌıÕ–› „”Ì— „—ÕÛ¯·", passed, failed, report
    CurrentDb.Execute "INSERT INTO CashVouchers (VoucherNumber, VoucherDate, VoucherType, CashBoxID, Category, Amount, " & _
        "Description, EmployeeID) VALUES ('TEST-CIN', " & SqlDate(pm) & ", 'IN', " & box & ", 'OTHER', " & Str$(net) & _
        ", 'TEST', " & emp & ")", dbFailOnError + dbSeeChanges
    msg = PayPayroll(runID, Date, "CASHBOX", Null, box)
    CheckPay Len(msg) = 0 And Not IsNull(DbValue("SELECT EntryID FROM JournalEntries WHERE SourceType = 'PAYROLL_PAYMENT' " & _
             "AND SourceID = " & runID)), "’—› «·—Ê« » „‰ «·’‰œÊﬁ " & msg, passed, failed, report
    CheckPay Len(UnpostPayroll(runID)) > 0, "·« Ìı·€Ï  —ÕÌ· „”Ì— „’—Ê›", passed, failed, report
    msg = UndoPayrollPayment(runID) & UnpostPayroll(runID)
    CheckPay Len(msg) = 0 And AdvanceBalance(emp) = adv + 1200 And _
             IsNull(DbValue("SELECT EntryID FROM JournalEntries WHERE SourceType LIKE 'PAYROLL*' AND SourceID = " & runID)), _
             "≈·€«¡ «·’—› Ê«· —ÕÌ· ÌÕ–› «·ﬁÌœÌ‰ " & msg, passed, failed, report
    CheckPay Nz(DbValue("SELECT COUNT(*) FROM JournalEntries WHERE TotalDebit <> TotalCredit"), 0) = 0, _
             "ﬂ· «·ﬁÌÊœ „ Ê«“‰…", passed, failed, report
Undo:
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckPay False, "Œÿ√: " & Err.Description, passed, failed, report
    If inTrans Then ws.Rollback
Done:
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  «·—Ê« » ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestPayroll"
        TestPayroll = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & report, vbExclamation + MSG_RTL, "TestPayroll"
    End If
End Function
