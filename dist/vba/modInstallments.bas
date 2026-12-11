Attribute VB_Name = "modInstallments"
'==============================================================================
' modInstallments  -  Retail Store Management System
'
' Instalment sales (docs/115, module 12 of docs/69). The same rules live in Python
' (tools/installment_reference.py) and C# (RetailStore.Domain/Sales/InstallmentSchedule.cs,
' RetailStore.Data/Services/InstallmentService.cs).
'   A plan (InstallmentPlans) splits what is left on a credit sales invoice (RemainingAmount) into
'   InstallmentCount instalments (InstallmentLines): each = the amount / the count rounded down to the
'   cent, the last one takes the rest; the first falls on FirstDueDate, the next ones every IntervalMonths
'   months after it (DateAdd "m" from the first date, the end of a short month kept).
'   The paid part of a plan = what was linked to its invoice (CustomerAllocations) and its returns, paying
'   the instalments in their order (qryInstallmentStatus); an instalment is late when its due date has
'   passed and something of it is left. Collecting = a customer receipt voucher (PostCustomerPayment)
'   linked at once to the invoice (AllocatePayment), so no new journal source: the entries stay those of
'   the invoice and of the voucher.
'   The plan sets the due date of the invoice to its last instalment (the aging and the credit block of
'   modSales do not count the whole invoice late); deleting the plan puts the old due date back.
'==============================================================================
Option Compare Database
Option Explicit

Public Const INSTALLMENT_MAX_COUNT As Long = 120

'------------------------------------------------------------------------------
' The schedule
'------------------------------------------------------------------------------
Public Function InstallmentAmount(ByVal Financed As Currency, ByVal Count As Long, ByVal No As Long) As Currency
    ' The amount of instalment No (1 .. Count): the amount / the count rounded down to the cent; the last one
    ' takes what is left.
    Dim part As Currency
    part = CCur(Int(CDbl(Financed * 100) / Count)) / 100
    If No < Count Then
        InstallmentAmount = part
    Else
        InstallmentAmount = Financed - part * (Count - 1)
    End If
End Function

Public Function InstallmentDueDate(ByVal FirstDue As Date, ByVal No As Long, ByVal IntervalMonths As Long) As Date
    InstallmentDueDate = DateAdd("m", (No - 1) * IntervalMonths, DateValue(FirstDue))
End Function

'------------------------------------------------------------------------------
' A new plan
'------------------------------------------------------------------------------
Public Function InstallmentPlanProblem(ByVal InvoiceID As Long, ByVal Count As Long, ByVal FirstDue As Variant, _
                                       ByVal IntervalMonths As Long) As String
    Dim rs As DAO.Recordset, invNo As String, remaining As Currency, invDate As Date, free As Currency
    If Not CanScreenAction("frmInstallments", "ADD", True) Then
        InstallmentPlanProblem = "·«  „·ﬂ ’·«ÕÌ… «·≈÷«›… ›Ì ‘«‘… «·»Ì⁄ »«· ﬁ”Ìÿ."
        Exit Function
    End If
    Set rs = CurrentDb.OpenRecordset("SELECT InvoiceNumber, InvoiceDate, RemainingAmount FROM SalesInvoices " & _
                                     "WHERE SalesInvoiceID = " & InvoiceID, dbOpenSnapshot)
    If rs.EOF Then
        rs.Close
        InstallmentPlanProblem = "«Œ — ›« Ê—… «·»Ì⁄."
        Exit Function
    End If
    invNo = rs!InvoiceNumber
    invDate = rs!InvoiceDate
    remaining = rs!RemainingAmount
    rs.Close
    free = Nz(DbValue("SELECT Free FROM qryCustomerInvoiceFree WHERE InvoiceID = " & InvoiceID), 0)
    If Not IsNull(DbValue("SELECT PlanID FROM InstallmentPlans WHERE SalesInvoiceID = " & InvoiceID)) Then
        InstallmentPlanProblem = "··›« Ê—… ´" & invNo & "ª ÃœÊ· √ﬁ”«ÿ „‰ ﬁ»·."
    ElseIf remaining <= 0 Then
        InstallmentPlanProblem = "«·›« Ê—… ´" & invNo & "ª ·Ì” ⁄·ÌÂ« „ »ﬁÚ ¬Ã· Ìıﬁ”Û¯ÿ."
    ElseIf free <= 0 Then
        InstallmentPlanProblem = "«·›« Ê—… ´" & invNo & "ª ”ıœˆ¯œ  ﬂ·Â«° ›·« Ì»ﬁÏ „« Ìıﬁ”Û¯ÿ."
    ElseIf Count < 1 Or Count > INSTALLMENT_MAX_COUNT Then
        InstallmentPlanProblem = "⁄œœ «·√ﬁ”«ÿ „‰ 1 ≈·Ï 120."
    ElseIf IntervalMonths < 1 Or IntervalMonths > 12 Then
        InstallmentPlanProblem = "«·› —… »Ì‰ «·√ﬁ”«ÿ „‰ 1 ≈·Ï 12 ‘Â—«."
    ElseIf Not IsDate(FirstDue) Then
        InstallmentPlanProblem = "√œŒ·  «—ÌŒ √Ê· ﬁ”ÿ."
    ElseIf remaining * 100 < Count Then
        InstallmentPlanProblem = "„»·€ «·ﬁ”ÿ √ﬁ· „‰ 0.01: ﬁ·¯· ⁄œœ «·√ﬁ”«ÿ."
    End If
    If Len(InstallmentPlanProblem) > 0 Then Exit Function
    If DateValue(FirstDue) < DateValue(invDate) Then InstallmentPlanProblem = " «—ÌŒ √Ê· ﬁ”ÿ ·« Ì”»ﬁ  «—ÌŒ «·›« Ê—…."
End Function

Public Function CreateInstallmentPlan(ByVal InvoiceID As Long, ByVal Count As Long, ByVal FirstDue As Variant, _
                                      ByVal IntervalMonths As Long, ByVal Notes As String, ByRef NewPlanID As Long) As String
    Dim db As DAO.Database, ws As DAO.Workspace, rs As DAO.Recordset, inTrans As Boolean, i As Long
    Dim financed As Currency, customer As Long, oldDue As Variant, lastDue As Date, before As Collection
    NewPlanID = 0
    CreateInstallmentPlan = InstallmentPlanProblem(InvoiceID, Count, FirstDue, IntervalMonths)
    If Len(CreateInstallmentPlan) > 0 Then Exit Function
    On Error GoTo EH
    Set db = CurrentDb
    financed = DbValue("SELECT RemainingAmount FROM SalesInvoices WHERE SalesInvoiceID = " & InvoiceID)
    customer = DbValue("SELECT CustomerID FROM SalesInvoices WHERE SalesInvoiceID = " & InvoiceID)
    oldDue = DbValue("SELECT DueDate FROM SalesInvoices WHERE SalesInvoiceID = " & InvoiceID)
    lastDue = InstallmentDueDate(DateValue(FirstDue), Count, IntervalMonths)
    Set before = AuditSnapshot("SalesInvoices", "SalesInvoiceID", InvoiceID)
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    Set rs = db.OpenRecordset("InstallmentPlans", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    rs.AddNew
    rs!SalesInvoiceID = InvoiceID
    rs!CustomerID = customer
    rs!PlanDate = Date
    rs!FinancedAmount = financed
    rs!InstallmentCount = Count
    rs!FirstDueDate = DateValue(FirstDue)
    rs!IntervalMonths = IntervalMonths
    rs!OldDueDate = oldDue
    rs!Notes = IIf(Len(Notes) = 0, Null, Left$(Notes, 255))
    rs!EmployeeID = CurrentUserID()
    rs.Update
    rs.Bookmark = rs.LastModified
    NewPlanID = rs!PlanID
    rs.Close
    Set rs = db.OpenRecordset("InstallmentLines", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    For i = 1 To Count
        rs.AddNew
        rs!PlanID = NewPlanID
        rs!InstallmentNo = i
        rs!DueDate = InstallmentDueDate(DateValue(FirstDue), i, IntervalMonths)
        rs!Amount = InstallmentAmount(financed, Count, i)
        rs.Update
    Next
    rs.Close
    db.Execute "UPDATE SalesInvoices SET DueDate = " & SqlDate(lastDue) & " WHERE SalesInvoiceID = " & InvoiceID, _
               dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    AuditEdited "INSTALLMENT_PLAN", "SalesInvoices", "SalesInvoiceID", InvoiceID, before
    LogAction "INSTALLMENT_PLAN", "InstallmentPlans", CStr(NewPlanID), Count & " x " & Format$(financed, "0.00")
    Exit Function
EH:
    CreateInstallmentPlan = " ⁄–¯— Õ›Ÿ ÃœÊ· «·√ﬁ”«ÿ: " & Err.Description
    NewPlanID = 0
    If inTrans Then ws.Rollback
End Function

Public Function DeleteInstallmentPlan(ByVal PlanID As Long) As String
    ' The schedule goes; the vouchers collected stay linked to the invoice. The invoice gets its old due date back.
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, invoiceID As Variant, oldDue As Variant
    Dim auditBefore As Collection, invBefore As Collection
    If Not CanScreenAction("frmInstallments", "DELETE", True) Then
        DeleteInstallmentPlan = "·«  „·ﬂ ’·«ÕÌ… «·Õ–› ›Ì ‘«‘… «·»Ì⁄ »«· ﬁ”Ìÿ."
        Exit Function
    End If
    invoiceID = DbValue("SELECT SalesInvoiceID FROM InstallmentPlans WHERE PlanID = " & PlanID)
    If IsNull(invoiceID) Then
        DeleteInstallmentPlan = "«Œ — ÃœÊ· «·√ﬁ”«ÿ."
        Exit Function
    End If
    On Error GoTo EH
    oldDue = DbValue("SELECT OldDueDate FROM InstallmentPlans WHERE PlanID = " & PlanID)
    Set auditBefore = AuditSnapshot("InstallmentPlans", "PlanID", PlanID)
    Set invBefore = AuditSnapshot("SalesInvoices", "SalesInvoiceID", invoiceID)
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    db.Execute "DELETE FROM InstallmentLines WHERE PlanID = " & PlanID, dbFailOnError + dbSeeChanges
    db.Execute "DELETE FROM InstallmentPlans WHERE PlanID = " & PlanID, dbFailOnError + dbSeeChanges
    If IsNull(oldDue) Then
        db.Execute "UPDATE SalesInvoices SET DueDate = Null WHERE SalesInvoiceID = " & invoiceID, dbFailOnError + dbSeeChanges
    Else
        db.Execute "UPDATE SalesInvoices SET DueDate = " & SqlDate(oldDue) & " WHERE SalesInvoiceID = " & invoiceID, _
                   dbFailOnError + dbSeeChanges
    End If
    ws.CommitTrans
    inTrans = False
    AuditDeleted "INSTALLMENT_DELETE", "InstallmentPlans", PlanID, auditBefore
    AuditEdited "INSTALLMENT_DELETE", "SalesInvoices", "SalesInvoiceID", invoiceID, invBefore
    Exit Function
EH:
    DeleteInstallmentPlan = " ⁄–¯— Õ–› ÃœÊ· «·√ﬁ”«ÿ: " & Err.Description
    If inTrans Then ws.Rollback
End Function

'------------------------------------------------------------------------------
' Collecting
'------------------------------------------------------------------------------
Public Function InstallmentPlanLeft(ByVal PlanID As Long) As Currency
    ' What is left of the plan: its amount less the paid part.
    InstallmentPlanLeft = Nz(DbValue("SELECT FinancedAmount - PaidAmount FROM qryInstallmentPlanPaid WHERE PlanID = " & _
                                     PlanID), 0)
End Function

Public Function InstallmentDueNow(ByVal PlanID As Long) As Currency
    ' The amount proposed: what is left of the instalments due today or before, else of the next instalment.
    InstallmentDueNow = Nz(DbValue("SELECT Sum(LeftPart) FROM qryInstallmentStatus WHERE PlanID = " & PlanID & _
                                   " AND LeftPart > 0 AND DueDate <= " & SqlDate(Date)), 0)
    If InstallmentDueNow = 0 Then
        InstallmentDueNow = Nz(DbValue("SELECT TOP 1 LeftPart FROM qryInstallmentStatus WHERE PlanID = " & PlanID & _
                                       " AND LeftPart > 0 ORDER BY InstallmentNo"), 0)
    End If
End Function

Public Function InstallmentCollectProblem(ByVal PlanID As Long, ByVal Amount As Currency) As String
    Dim invoiceID As Variant, room As Currency, free As Currency
    If Not CanScreenAction("frmInstallments", "ADD", True) Then
        InstallmentCollectProblem = "·«  „·ﬂ ’·«ÕÌ… «·≈÷«›… ›Ì ‘«‘… «·»Ì⁄ »«· ﬁ”Ìÿ."
        Exit Function
    End If
    If Not HasPermission("CUSTOMER_PAYMENTS") Then
        InstallmentCollectProblem = "·«  „·ﬂ ’·«ÕÌ… ”‰œ«  «·ﬁ»÷."
        Exit Function
    End If
    invoiceID = DbValue("SELECT SalesInvoiceID FROM InstallmentPlans WHERE PlanID = " & PlanID)
    If IsNull(invoiceID) Then
        InstallmentCollectProblem = "«Œ — ÃœÊ· «·√ﬁ”«ÿ."
        Exit Function
    End If
    room = InstallmentPlanLeft(PlanID)
    free = Nz(DbValue("SELECT Free FROM qryCustomerInvoiceFree WHERE InvoiceID = " & invoiceID), 0)
    If free < room Then room = free
    If room <= 0 Then
        InstallmentCollectProblem = "√ﬁ”«ÿ Â–« «·ÃœÊ· ”ıœˆ¯œ  ﬂ·Â«."
    ElseIf Amount <= 0 Then
        InstallmentCollectProblem = "«·„»·€ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—."
    ElseIf Amount > room Then
        InstallmentCollectProblem = "«·»«ﬁÌ „‰ √ﬁ”«ÿ «·ÃœÊ· " & Format$(room, "#,##0.00") & " ›ﬁÿ."
    End If
End Function

Public Function CollectInstallment(ByVal PlanID As Long, ByVal Amount As Currency, ByVal PaymentMethodID As Long, _
                                   ByRef NewPaymentID As Long) As String
    ' A receipt voucher for the instalments, linked at once to the invoice of the plan.
    Dim invoiceID As Long, customer As Long, invNo As String, msg As String
    NewPaymentID = 0
    CollectInstallment = InstallmentCollectProblem(PlanID, Amount)
    If Len(CollectInstallment) > 0 Then Exit Function
    If PaymentMethodID <= 0 Then
        CollectInstallment = "«Œ — ÿ—Ìﬁ… «·œ›⁄."
        Exit Function
    End If
    invoiceID = DbValue("SELECT SalesInvoiceID FROM InstallmentPlans WHERE PlanID = " & PlanID)
    customer = DbValue("SELECT CustomerID FROM InstallmentPlans WHERE PlanID = " & PlanID)
    invNo = Nz(DbValue("SELECT InvoiceNumber FROM SalesInvoices WHERE SalesInvoiceID = " & invoiceID), "")
    msg = PostCustomerPayment(customer, Amount, PaymentMethodID, "√ﬁ”«ÿ «·›« Ê—… " & invNo, NewPaymentID)
    If Len(msg) > 0 Then
        CollectInstallment = msg
        Exit Function
    End If
    msg = AllocatePayment("C", NewPaymentID, invoiceID, Amount)
    If Len(msg) > 0 Then
        CollectInstallment = "”ıÃˆ¯· ”‰œ «·ﬁ»÷ Ê·„ Ìı—»ÿ »«·›« Ê—…: " & msg
        Exit Function
    End If
    LogAction "INSTALLMENT_PAY", "InstallmentPlans", CStr(PlanID), Format$(Amount, "0.00")
End Function

'------------------------------------------------------------------------------
' The late instalments
'------------------------------------------------------------------------------
Public Function LateInstallmentCount() As Long
    LateInstallmentCount = Nz(DbValue("SELECT Count(*) FROM InstallmentLateQuery"), 0)
End Function

Public Function InstallmentsLateAlert() As Boolean
    ' Once per session, after the application opens, to who may open the instalments: offers the late ones.
    Dim n As Long
    On Error Resume Next
    If TempVars("InstallmentsAlertShown") = True Then Exit Function
    TempVars.Add "InstallmentsAlertShown", True
    If Not HasPermission("INSTALLMENTS") Then Exit Function
    n = LateInstallmentCount()
    On Error GoTo 0
    If n = 0 Then Exit Function
    InstallmentsLateAlert = True
    If AskYesNo(" ‰»ÌÂ «·√ﬁ”«ÿ: ÌÊÃœ " & n & " ﬁ”ÿ „ √Œ— ⁄·Ï «·⁄„·«¡ ·„ Ìı”œÛ¯œ." & vbCrLf & _
                "Â·  —Ìœ › Õ ‘«‘… «·»Ì⁄ »«· ﬁ”Ìÿø") Then
        OpenScreen "frmInstallments", 0, "LATE"
    End If
End Function

'------------------------------------------------------------------------------
' Screen frmInstallments (OpenArgs "LATE" = the late plans, else a customer id)
'------------------------------------------------------------------------------
Private Function InsMoney(ByVal Value As Variant) As String
    InsMoney = Format$(Nz(Value, 0), "#,##0.00")
End Function

Public Sub InstallmentsLoad(ByVal frm As Access.Form)
    Dim args As String
    Calendar = vbCalGreg
    args = Nz(frm.OpenArgs, "")
    frm!cboShow.Value = IIf(args = "LATE", "LATE", "OPEN")
    If IsNumeric(args) And Len(args) > 0 Then frm!cboCustomer.Value = CLng(args)
    frm!txtCount.Value = 12
    frm!txtInterval.Value = 1
    frm!txtFirstDue.Value = DateAdd("m", 1, Date)
    frm!cboMethod.Value = Nz(DbValue("SELECT TOP 1 PaymentMethodID FROM PaymentMethods WHERE IsActive <> 0 ORDER BY SortOrder"), Null)
    InstallmentsRefresh frm
End Sub

Public Sub InstallmentsRefresh(ByVal frm As Access.Form)
    Dim where As String, choice As String
    choice = Nz(frm!cboShow.Value, "OPEN")
    Select Case choice
        Case "LATE": where = "LateCount > 0"
        Case "DONE": where = "LeftAmount <= 0"
        Case "ALL": where = "1 = 1"
        Case Else: where = "LeftAmount > 0"
    End Select
    If Not IsNull(frm!cboCustomer.Value) Then where = where & " AND CustomerID = " & frm!cboCustomer.Value
    frm!lstPlans.RowSource = Tr("SELECT PlanID, InvoiceNumber AS [«·›« Ê—…], CustomerName AS [«·⁄„Ì·], " & _
        "Format(InvoiceDate, 'yyyy/mm/dd') AS [ «—ÌŒ «·›« Ê—…], Format(FinancedAmount, '#,##0.00') AS [„»·€ «· ﬁ”Ìÿ], " & _
        "InstallmentCount AS [«·√ﬁ”«ÿ], Format(PaidAmount, '#,##0.00') AS [«·„”œÛ¯œ], " & _
        "Format(LeftAmount, '#,##0.00') AS [«·»«ﬁÌ], Format(LateAmount, '#,##0.00') AS [«·„ √Œ—], " & _
        "Format(NextDue, 'yyyy/mm/dd') AS [√ﬁ—» «” Õﬁ«ﬁ], StatusName AS [Õ«·… «·ÃœÊ·] FROM InstallmentPlanQuery " & _
        "WHERE " & where & " ORDER BY LateAmount DESC, NextDue, PlanID DESC")
    frm!lstLines.RowSource = Tr("")
    frm!lblTotals.Caption = Tr("«·√ﬁ”«ÿ «·„ √Œ—… " & LateInstallmentCount() & "   »„»·€ " & _
        InsMoney(DbValue("SELECT Sum(LeftPart) FROM InstallmentLateQuery")) & "   «·»«ﬁÌ „‰ ﬂ· «·Ãœ«Ê· " & _
        InsMoney(DbValue("SELECT Sum(LeftAmount) FROM InstallmentPlanQuery")))
    frm!txtPayAmount.Value = Null
End Sub

Public Sub InstallmentsPlanPicked(ByVal frm As Access.Form)
    If IsNull(frm!lstPlans.Value) Then
        frm!lstLines.RowSource = Tr("")
        Exit Sub
    End If
    frm!lstLines.RowSource = Tr("SELECT InstallmentLineID, InstallmentNo AS [«·ﬁ”ÿ], " & _
        "Format(DueDate, 'yyyy/mm/dd') AS [«·«” Õﬁ«ﬁ], Format(Amount, '#,##0.00') AS [„»·€ «·ﬁ”ÿ], " & _
        "Format(PaidPart, '#,##0.00') AS [«·„”œÛ¯œ], Format(LeftPart, '#,##0.00') AS [«·»«ﬁÌ], " & _
        "IIf(LeftPart > 0 And DueDate < {TODAY}, DateDiff('d', DueDate, {TODAY}), 0) AS [√Ì«„ «· √ŒÌ—], " & _
        "IIf(LeftPart <= 0, '„”œÛ¯œ', IIf(DueDate < {TODAY}, '„ √Œ—', IIf(DueDate = {TODAY}, '„” Õﬁ «·ÌÊ„', 'ﬁ«œ„'))) " & _
        "AS [Õ«·… «·ﬁ”ÿ] FROM qryInstallmentStatus WHERE PlanID = " & frm!lstPlans.Value & " ORDER BY InstallmentNo")
    frm!lstLines.RowSource = Replace(frm!lstLines.RowSource, "{TODAY}", SqlDate(Date))
    frm!txtPayAmount.Value = InstallmentDueNow(frm!lstPlans.Value)
End Sub

Private Function PickedPlan(ByVal frm As Access.Form) As Long
    PickedPlan = Nz(frm!lstPlans.Value, 0)
    If PickedPlan = 0 Then ShowWarning "«Œ — ÃœÊ· «·√ﬁ”«ÿ „‰ «·ﬁ«∆„…."
End Function

Public Sub InstallmentsCreate(ByVal frm As Access.Form)
    Dim invoiceID As Variant, msg As String, planID As Long
    If Len(Nz(frm!txtInvoiceNo.Value, "")) = 0 Then
        ShowWarning "«ﬂ » —ﬁ„ «·›« Ê—… «·¬Ã·…."
        Exit Sub
    End If
    invoiceID = DbValue("SELECT SalesInvoiceID FROM SalesInvoices WHERE InvoiceNumber = " & SqlText(Trim$(frm!txtInvoiceNo.Value)))
    If IsNull(invoiceID) Then
        ShowWarning "·«  ÊÃœ ›« Ê—… »Ì⁄ »«·—ﬁ„ ´" & Trim$(frm!txtInvoiceNo.Value) & "ª."
        Exit Sub
    End If
    msg = CreateInstallmentPlan(invoiceID, CLng(Nz(frm!txtCount.Value, 0)), frm!txtFirstDue.Value, _
                                CLng(Nz(frm!txtInterval.Value, 0)), "", planID)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    frm!txtInvoiceNo.Value = Null
    frm!cboCustomer.RowSource = frm!cboCustomer.RowSource
    frm!cboShow.Value = "ALL"
    InstallmentsRefresh frm
    frm!lstPlans.Value = planID
    InstallmentsPlanPicked frm
End Sub

Public Sub InstallmentsCollect(ByVal frm As Access.Form)
    Dim planID As Long, msg As String, payID As Long
    planID = PickedPlan(frm)
    If planID = 0 Then Exit Sub
    msg = CollectInstallment(planID, CCur(Nz(frm!txtPayAmount.Value, 0)), CLng(Nz(frm!cboMethod.Value, 0)), payID)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo " „  Õ’Ì· " & InsMoney(frm!txtPayAmount.Value) & " »”‰œ «·ﬁ»÷ " & _
             Nz(DbValue("SELECT PaymentNumber FROM CustomerPayments WHERE PaymentID = " & payID), "") & "."
    InstallmentsRefresh frm
    frm!lstPlans.Value = planID
    InstallmentsPlanPicked frm
End Sub

Public Sub InstallmentsDelete(ByVal frm As Access.Form)
    Dim planID As Long, msg As String
    planID = PickedPlan(frm)
    If planID = 0 Then Exit Sub
    If Not AskYesNo("Õ–› ÃœÊ· «·√ﬁ”«ÿø ”‰œ«  «·ﬁ»÷ «·„Õ’Û¯·…  »ﬁÏ „—»Êÿ… »«·›« Ê—….") Then Exit Sub
    msg = DeleteInstallmentPlan(planID)
    If Len(msg) > 0 Then ShowWarning msg
    InstallmentsRefresh frm
End Sub

Public Sub InstallmentsReport(ByVal frm As Access.Form, ByVal LateOnly As Boolean)
    OpenScreen "frmReportCenter", 0, IIf(LateOnly, "INSTALLMENTS_LATE", "INSTALLMENTS")
End Sub

Public Sub InstallmentsStatement(ByVal frm As Access.Form)
    Dim planID As Long
    planID = PickedPlan(frm)
    If planID > 0 Then PrintPartyStatement "C", DbValue("SELECT CustomerID FROM InstallmentPlans WHERE PlanID = " & planID)
End Sub

Public Sub InstallmentsAllocation(ByVal frm As Access.Form)
    Dim planID As Long
    planID = PickedPlan(frm)
    If planID > 0 Then OpenScreen "frmAllocation", 0, "C|" & DbValue("SELECT CustomerID FROM InstallmentPlans WHERE PlanID = " & planID)
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckIns(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
                     ByRef Report As String)
    If ok Then
        passed = passed + 1
        Debug.Print "[OK] " & Title
    Else
        failed = failed + 1
        Report = Report & "- " & Title & vbCrLf
        Debug.Print "[X]  " & Title
    End If
End Sub

Public Function TestInstallments() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim customer As Long, invoiceID As Long, planID As Long, payID As Long, methodID As Long
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    Debug.Print "=== TestInstallments  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckIns InstallmentAmount(900, 4, 1) = 225 And InstallmentAmount(900, 4, 4) = 225, "900 ⁄·Ï 4 √ﬁ”«ÿ = 225", _
             passed, failed, Report
    CheckIns InstallmentAmount(1000, 3, 1) = 333.33 And InstallmentAmount(1000, 3, 3) = 333.34, _
             "1000 ⁄·Ï 3: «·√ŒÌ— Ì√Œ– «·»«ﬁÌ", passed, failed, Report
    CheckIns InstallmentDueDate(DateSerial(2026, 1, 31), 2, 1) = DateSerial(2026, 2, 28) And _
             InstallmentDueDate(DateSerial(2026, 1, 31), 3, 1) = DateSerial(2026, 3, 31), _
             "¬Œ— «·‘Â— Ì»ﬁÏ ¬Œ— «·‘Â—", passed, failed, Report

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    CurrentDb.Execute "INSERT INTO Customers (CustomerName, AllowCredit, CreditLimit, CurrentBalance, Notes) VALUES " & _
                      "('TEST ⁄„Ì· «· ﬁ”Ìÿ', True, 0, 900, 'TEST')", dbFailOnError + dbSeeChanges
    customer = DbValue("SELECT CustomerID FROM Customers WHERE CustomerName = 'TEST ⁄„Ì· «· ﬁ”Ìÿ'")
    CurrentDb.Execute "INSERT INTO SalesInvoices (InvoiceNumber, InvoiceDate, CustomerID, EmployeeID, PaymentType, " & _
                      "SubTotal, TaxableAmount, TotalAmount, PaidAmount, RemainingAmount) VALUES ('TEST-INS-1', " & _
                      SqlDate(Date - 70) & ", " & customer & ", " & CurrentUserID() & ", 'CREDIT', 1000, 1000, 1000, " & _
                      "100, 900)", dbFailOnError + dbSeeChanges
    invoiceID = DbValue("SELECT SalesInvoiceID FROM SalesInvoices WHERE InvoiceNumber = 'TEST-INS-1'")
    CheckIns Len(InstallmentPlanProblem(invoiceID, 0, Date, 1)) > 0, "⁄œœ √ﬁ”«ÿ ’›— „—›Ê÷", passed, failed, Report
    CheckIns Len(InstallmentPlanProblem(invoiceID, 3, Date - 80, 1)) > 0, "√Ê· ﬁ”ÿ ﬁ»· «·›« Ê—… „—›Ê÷", _
             passed, failed, Report
    msg = CreateInstallmentPlan(invoiceID, 3, Date - 40, 1, "TEST", planID)
    CheckIns Len(msg) = 0 And planID > 0 And Nz(DbValue("SELECT Sum(Amount) FROM InstallmentLines WHERE PlanID = " & _
             planID), 0) = 900, "ÃœÊ· 3 √ﬁ”«ÿ »„Ã„Ê⁄ 900 " & msg, passed, failed, Report
    CheckIns Nz(DbValue("SELECT DueDate FROM SalesInvoices WHERE SalesInvoiceID = " & invoiceID), 0) = _
             InstallmentDueDate(Date - 40, 3, 1), "«” Õﬁ«ﬁ «·›« Ê—… = ¬Œ— ﬁ”ÿ", passed, failed, Report
    CheckIns Len(InstallmentPlanProblem(invoiceID, 3, Date, 1)) > 0, "ÃœÊ· À«‰Ú ··›« Ê—… „—›Ê÷", passed, failed, Report
    CheckIns Nz(DbValue("SELECT LateCount FROM InstallmentPlanQuery WHERE PlanID = " & planID), 0) >= 1, _
             "«·ﬁ”ÿ «·√Ê· „ √Œ—", passed, failed, Report

    methodID = Nz(DbValue("SELECT TOP 1 PaymentMethodID FROM PaymentMethods WHERE IsActive <> 0 ORDER BY SortOrder"), 1)
    msg = CollectInstallment(planID, 400, methodID, payID)
    CheckIns Len(msg) = 0 And payID > 0 And Nz(DbValue("SELECT PaidAmount FROM qryInstallmentPlanPaid WHERE PlanID = " & _
             planID), 0) = 400, " Õ’Ì· 400 »”‰œ „—»Êÿ »«·›« Ê—… " & msg, passed, failed, Report
    CheckIns Nz(DbValue("SELECT LeftPart FROM qryInstallmentStatus WHERE PlanID = " & planID & " AND InstallmentNo = 1"), -1) = 0 _
             And Nz(DbValue("SELECT PaidPart FROM qryInstallmentStatus WHERE PlanID = " & planID & _
             " AND InstallmentNo = 2"), -1) = 100, "«·„”œÛ¯œ Ì”œœ «·√ﬁ”«ÿ » — Ì»Â«", passed, failed, Report
    CheckIns Len(InstallmentCollectProblem(planID, 600)) > 0 And Len(InstallmentCollectProblem(planID, 500)) = 0, _
             "·« ÌıÕ’Û¯· √ﬂÀ— „‰ «·»«ﬁÌ (500)", passed, failed, Report

    msg = DeleteInstallmentPlan(planID)
    CheckIns Len(msg) = 0 And IsNull(DbValue("SELECT DueDate FROM SalesInvoices WHERE SalesInvoiceID = " & invoiceID)) And _
             IsNull(DbValue("SELECT PlanID FROM InstallmentPlans WHERE PlanID = " & planID)), _
             "Õ–› «·ÃœÊ· Ì⁄Ìœ «” Õﬁ«ﬁ «·›« Ê—… " & msg, passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckIns False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  «·»Ì⁄ »«· ﬁ”Ìÿ ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestInstallments"
        TestInstallments = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, _
                "TestInstallments"
    End If
End Function
