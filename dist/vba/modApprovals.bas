Attribute VB_Name = "modApprovals"
'==============================================================================
' modApprovals  -  Retail Store Management System
'
' The multi-level approval workflow (docs/125, module 18 of docs/69). The same rules live in Python
' (tools/approval_reference.py) and C# (RetailStore.Data/Services/ApprovalService.cs).
'   The levels (ApprovalRules): for each kind - PURCHASE_ORDER, DISCOUNT, EXPENSE - a level is needed by a request whose
'   amount is not below its MinAmount, and is decided by a user of its role; the needed levels are decided in the
'   order of their number. No level needed = no approval. Changed only with the permission APPROVALS.
'   The requests (ApprovalRequests, sequence APR-, with their levels frozen in ApprovalSteps): made by the gate
'   ApprovalGate when a document needs an approval - approving a purchase order (modPurchaseOrders, its total), a sale
'   whose discount is above the user's limit (modSales.CheckDiscountAllowed: the discount value and rate, the
'   customer), a cash expense voucher (modCash.PostCashVoucher: its amount and type). PENDING -> each level decided in
'   turn by a user of its role who did not ask for it (DecideApproval) -> APPROVED, or REJECTED with a reason;
'   CancelApproval by its owner or APPROVALS. An approved request is used once, inside the transaction of the
'   document it covers (MarkApprovalUsed: USED with the number of the document).
' Screen frmApprovals (dashboard header, every user), the alert after login (ApprovalAlert), report APPROVAL_REQUESTS.
'==============================================================================
Option Compare Database
Option Explicit

Private Const APPROVAL_TYPES As String = ";PURCHASE_ORDER;DISCOUNT;EXPENSE;"
Private Const MONEY_TOLERANCE As Double = 0.005
Private Const RATE_TOLERANCE As Double = 0.00005

'------------------------------------------------------------------------------
' The rules
'------------------------------------------------------------------------------
Public Function ApprovalTypeOk(ByVal DocType As Variant) As Boolean
    If IsNull(DocType) Then Exit Function
    ApprovalTypeOk = (InStr(APPROVAL_TYPES, ";" & CStr(DocType) & ";") > 0 And Len(CStr(DocType)) > 0)
End Function

Public Function ApprovalUserRole() As Long
    ApprovalUserRole = Nz(DbValue("SELECT RoleID FROM Employees WHERE EmployeeID = " & CurrentUserID()), 0)
End Function

Public Function ApprovalLevelCount(ByVal DocType As String, ByVal Amount As Currency) As Long
    ' The levels a request of this kind and amount needs (the active rules whose MinAmount is not above it).
    Dim rs As DAO.Recordset
    Dim sql As String
    sql = "SELECT MinAmount FROM ApprovalRules WHERE IsActive <> 0 AND DocType = " & SqlText(DocType)
    Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)
    Do Until rs.EOF
        If CDbl(rs!MinAmount) <= CDbl(Amount) + MONEY_TOLERANCE Then ApprovalLevelCount = ApprovalLevelCount + 1
        rs.MoveNext
    Loop
    rs.Close
End Function

Public Function ApprovalMatches(ByVal ReqType As String, ByVal ReqAmount As Currency, ByVal ReqPercent As Double, _
                                ByVal ReqCustomer As Variant, ByVal ReqExpenseType As Variant, ByVal ReqDocID As Variant, _
                                ByVal ReqBy As Long, ByVal DocType As String, ByVal UserID As Long, ByVal Amount As Currency, _
                                ByVal Pct As Double, ByVal CustomerID As Long, ByVal ExpenseTypeID As Long, _
                                ByVal DocID As Long) As Boolean
    ' Whether a request covers this document: a purchase order by its id and total; a discount of the same user, rate and
    ' value not above it, for its customer or any; an expense of the same user and type, not above it.
    If ReqType <> DocType Then Exit Function
    If CDbl(ReqAmount) < CDbl(Amount) - MONEY_TOLERANCE Then Exit Function
    If DocType = "PURCHASE_ORDER" Then
        ApprovalMatches = (Nz(ReqDocID, 0) = DocID)
        Exit Function
    End If
    If ReqBy <> UserID Then Exit Function
    If DocType = "DISCOUNT" Then
        If ReqPercent < Pct - RATE_TOLERANCE Then Exit Function
        If IsNull(ReqCustomer) Then
            ApprovalMatches = True
        Else
            ApprovalMatches = (CLng(ReqCustomer) = CustomerID)
        End If
    Else
        ApprovalMatches = (Nz(ReqExpenseType, 0) = ExpenseTypeID)
    End If
End Function

Public Function ApprovalRuleProblem(ByVal RuleID As Long, ByVal DocType As Variant, ByVal LevelNo As Variant, _
                                    ByVal MinAmount As Variant, ByVal RoleID As Variant) As String
    If Not HasPermission("APPROVALS") Then
        ApprovalRuleProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… ”Ì— «·«⁄ „«œ."
    ElseIf Not ApprovalTypeOk(DocType) Then
        ApprovalRuleProblem = "«Œ — ‰Ê⁄ «·ÿ·» (√„— ‘—«¡° Œ’„° „’—Ê›)."
    ElseIf Not HrIntIn(LevelNo, 1, 9) Then
        ApprovalRuleProblem = "«·„” ÊÏ „‰ 1 ≈·Ï 9."
    ElseIf Not HrAmountOk(MinAmount) Then
        ApprovalRuleProblem = "Õœ «·„»·€ ·« ÌﬂÊ‰ ”«·»«."
    ElseIf Nz(DbValue("SELECT COUNT(*) FROM Roles WHERE RoleID = " & Val(Nz(RoleID, 0))), 0) = 0 Then
        ApprovalRuleProblem = "«Œ — œÊ— «·„⁄ „ˆœ."
    ElseIf Nz(DbValue("SELECT COUNT(*) FROM ApprovalRules WHERE DocType = " & SqlText(DocType) & " AND LevelNo = " & _
                      CLng(LevelNo) & " AND RuleID <> " & RuleID), 0) > 0 Then
        ApprovalRuleProblem = "Â–« «·„” ÊÏ „⁄—¯› ·Â–« «·‰Ê⁄ „‰ ﬁ»·."
    End If
End Function

Public Function DecideProblem(ByVal RequestID As Long, ByVal Approve As Boolean, ByVal Comment As Variant) As String
    Dim st As String, lvl As Long
    st = Nz(DbValue("SELECT Status FROM ApprovalRequests WHERE RequestID = " & RequestID), "")
    lvl = Nz(DbValue("SELECT CurrentLevel FROM ApprovalRequests WHERE RequestID = " & RequestID), 0)
    If st <> "PENDING" Then
        DecideProblem = "«·ÿ·» ·Ì” »«‰ Ÿ«— «·«⁄ „«œ."
    ElseIf Nz(DbValue("SELECT RequestedBy FROM ApprovalRequests WHERE RequestID = " & RequestID), 0) = CurrentUserID() Then
        DecideProblem = "·« Ì⁄ „œ ’«Õ» «·ÿ·» ÿ·»Â."
    ElseIf Nz(DbValue("SELECT RoleID FROM ApprovalSteps WHERE RequestID = " & RequestID & " AND LevelNo = " & lvl), -1) <> _
           ApprovalUserRole() Then
        DecideProblem = "«·ﬁ—«— ›Ì Â–« «·„” ÊÏ ·œÊ— ¬Œ—."
    ElseIf Not Approve And Len(Trim$(Nz(Comment, ""))) = 0 Then
        DecideProblem = "«ﬂ » ”»» «·—›÷."
    End If
End Function

Public Function CancelProblem(ByVal RequestID As Long) As String
    Dim st As String
    st = Nz(DbValue("SELECT Status FROM ApprovalRequests WHERE RequestID = " & RequestID), "")
    If st <> "PENDING" And st <> "APPROVED" Then
        CancelProblem = "Ìı·€Ï «·ÿ·» «·„⁄·¯ﬁ° √Ê «·„⁄ „œ ﬁ»· «” ⁄„«·Â."
    ElseIf Nz(DbValue("SELECT RequestedBy FROM ApprovalRequests WHERE RequestID = " & RequestID), 0) <> CurrentUserID() And _
           Not HasPermission("APPROVALS") Then
        CancelProblem = "Ì·€Ì «·ÿ·» ’«Õ»Â √Ê „‰ Ì„·ﬂ ’·«ÕÌ… ”Ì— «·«⁄ „«œ."
    End If
End Function

'------------------------------------------------------------------------------
' The levels
'------------------------------------------------------------------------------
Public Function SaveApprovalRule(ByVal RuleID As Long, ByVal DocType As Variant, ByVal LevelNo As Variant, _
                                 ByVal MinAmount As Variant, ByVal RoleID As Variant, ByVal IsActive As Boolean, _
                                 ByVal Notes As Variant, ByRef NewRuleID As Long) As String
    Dim rs As DAO.Recordset, before As Collection, msg As String
    NewRuleID = 0
    msg = ApprovalRuleProblem(RuleID, DocType, LevelNo, MinAmount, RoleID)
    If Len(msg) > 0 Then
        SaveApprovalRule = msg
        Exit Function
    End If
    If RuleID > 0 Then
        Set before = AuditSnapshot("ApprovalRules", "RuleID", RuleID)
        Set rs = CurrentDb.OpenRecordset("SELECT * FROM ApprovalRules WHERE RuleID = " & RuleID, dbOpenDynaset, dbSeeChanges)
        If rs.EOF Then
            rs.Close
            SaveApprovalRule = "«Œ — «·„” ÊÏ."
            Exit Function
        End If
        rs.Edit
    Else
        Set rs = CurrentDb.OpenRecordset("ApprovalRules", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
        rs.AddNew
    End If
    rs!DocType = CStr(DocType)
    rs!LevelNo = CLng(LevelNo)
    rs!MinAmount = CCur(Nz(MinAmount, 0))
    rs!RoleID = CLng(RoleID)
    rs!IsActive = IsActive
    If Len(Trim$(Nz(Notes, ""))) > 0 Then
        rs!Notes = Left$(Trim$(Notes), 100)
    Else
        rs!Notes = Null
    End If
    rs.Update
    rs.Bookmark = rs.LastModified
    NewRuleID = rs!RuleID
    rs.Close
    If RuleID > 0 Then
        AuditEdited "APPROVAL_RULE_EDIT", "ApprovalRules", "RuleID", RuleID, before
    Else
        LogAction "APPROVAL_RULE_ADD", "ApprovalRules", CStr(NewRuleID), CStr(DocType) & " L" & CLng(LevelNo)
    End If
End Function

Public Function DeleteApprovalRule(ByVal RuleID As Long) As String
    ' The requests keep their levels (ApprovalSteps): only the next requests change.
    Dim auditBefore As Collection
    If Not HasPermission("APPROVALS") Then
        DeleteApprovalRule = "·Ì”  ·œÌﬂ ’·«ÕÌ… ”Ì— «·«⁄ „«œ."
        Exit Function
    End If
    Set auditBefore = AuditSnapshot("ApprovalRules", "RuleID", RuleID)
    CurrentDb.Execute "DELETE FROM ApprovalRules WHERE RuleID = " & RuleID, dbFailOnError + dbSeeChanges
    AuditDeleted "APPROVAL_RULE_DELETE", "ApprovalRules", RuleID, auditBefore
End Function

'------------------------------------------------------------------------------
' The gate: what a document does when it may need an approval
'------------------------------------------------------------------------------
Private Function CreateApprovalRequest(ByVal DocType As String, ByVal Amount As Currency, ByVal Pct As Double, _
                                       ByVal CustomerID As Long, ByVal ExpenseTypeID As Long, ByVal DocID As Long, _
                                       ByVal DocNumber As String, ByVal Description As String) As String
    ' The request and its levels frozen from the rules of today, in one transaction. Returns its number.
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, rs As DAO.Recordset, rules As DAO.Recordset
    Dim reqNo As String, reqID As Long, firstLvl As Long, n As Long
    On Error GoTo EH
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    reqNo = NextNumber("APPROVAL")
    Set rules = db.OpenRecordset("SELECT LevelNo, RoleID, MinAmount FROM ApprovalRules WHERE IsActive <> 0 AND DocType = " & _
                                 SqlText(DocType) & " ORDER BY LevelNo", dbOpenSnapshot)
    Set rs = db.OpenRecordset("ApprovalRequests", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    rs.AddNew
    rs!RequestNumber = reqNo
    rs!DocType = DocType
    If DocID > 0 Then rs!DocID = DocID
    If Len(DocNumber) > 0 Then rs!DocNumber = Left$(DocNumber, 20)
    rs!Amount = Amount
    rs!DiscountPercent = Pct
    If CustomerID > 0 Then rs!CustomerID = CustomerID
    If ExpenseTypeID > 0 Then rs!ExpenseTypeID = ExpenseTypeID
    If Len(Trim$(Description)) > 0 Then rs!Description = Left$(Trim$(Description), 255)
    rs!Status = "PENDING"
    rs!CurrentLevel = 0
    rs!LevelCount = 0
    rs!RequestedBy = CurrentUserID()
    rs!RequestedAt = Now
    rs.Update
    rs.Bookmark = rs.LastModified
    reqID = rs!RequestID
    rs.Close
    Set rs = db.OpenRecordset("ApprovalSteps", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    Do Until rules.EOF
        If CDbl(rules!MinAmount) <= CDbl(Amount) + MONEY_TOLERANCE Then
            rs.AddNew
            rs!RequestID = reqID
            rs!LevelNo = rules!LevelNo
            rs!RoleID = rules!RoleID
            rs!Decision = "PENDING"
            rs.Update
            If firstLvl = 0 Then firstLvl = rules!LevelNo
            n = n + 1
        End If
        rules.MoveNext
    Loop
    rs.Close
    rules.Close
    db.Execute "UPDATE ApprovalRequests SET CurrentLevel = " & firstLvl & ", LevelCount = " & n & " WHERE RequestID = " & reqID, _
               dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    LogAction "APPROVAL_REQUEST", "ApprovalRequests", reqNo, DocType & " Amount=" & Amount
    CreateApprovalRequest = reqNo
    Exit Function
EH:
    If inTrans Then ws.Rollback
    Err.Raise Err.Number, "CreateApprovalRequest", Err.Description
End Function

Public Function ApprovalGate(ByVal DocType As String, ByVal Amount As Currency, ByVal Pct As Double, ByVal CustomerID As Long, _
                             ByVal ExpenseTypeID As Long, ByVal DocID As Long, ByVal DocNumber As String, _
                             ByVal Description As String, ByRef RequestID As Long) As String
    ' "" and RequestID = 0: no approval needed; "" and RequestID > 0: an approved request to use (MarkApprovalUsed inside the
    ' document's transaction); otherwise the message: a pending request covers it, or a new one was sent.
    Dim rs As DAO.Recordset, waiting As String, uid As Long
    RequestID = 0
    If ApprovalLevelCount(DocType, Amount) = 0 Then Exit Function
    uid = CurrentUserID()
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM ApprovalRequests WHERE Status In ('APPROVED', 'PENDING') AND DocType = " & _
                                     SqlText(DocType) & " ORDER BY RequestID", dbOpenSnapshot)
    Do Until rs.EOF
        If ApprovalMatches(rs!DocType, rs!Amount, rs!DiscountPercent, rs!CustomerID, rs!ExpenseTypeID, rs!DocID, rs!RequestedBy, _
                           DocType, uid, Amount, Pct, CustomerID, ExpenseTypeID, DocID) Then
            If rs!Status = "APPROVED" Then
                RequestID = rs!RequestID
                rs.Close
                Exit Function
            ElseIf Len(waiting) = 0 Then
                waiting = rs!RequestNumber
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
    If Len(waiting) > 0 Then
        ApprovalGate = "ÿ·» «·«⁄ „«œ" & " " & waiting & " »«‰ Ÿ«— «·ﬁ—«—∫ √⁄œ «·„Õ«Ê·… »⁄œ «⁄ „«œÂ."
    Else
        ApprovalGate = "ÌÕ «Ã Â–« «⁄ „«œ«: √ı—”· ÿ·» «·«⁄ „«œ" & " " & _
                       CreateApprovalRequest(DocType, Amount, Pct, CustomerID, ExpenseTypeID, DocID, DocNumber, Description) & _
                       "∫ √⁄œ «·„Õ«Ê·… »⁄œ «⁄ „«œÂ."
    End If
End Function

Public Sub MarkApprovalUsed(ByVal db As DAO.Database, ByVal RequestID As Long, ByVal DocNumber As String)
    ' Inside the transaction of the document: the approved request is used once.
    db.Execute "UPDATE ApprovalRequests SET Status = 'USED', UsedDocNumber = " & SqlText(Left$(DocNumber, 20)) & _
               ", UsedAt = " & SqlNow() & " WHERE RequestID = " & RequestID & " AND Status = 'APPROVED'", dbFailOnError + dbSeeChanges
    If db.RecordsAffected = 0 Then Err.Raise vbObjectError + 1251, "MarkApprovalUsed", "ÿ·» «·«⁄ „«œ ·„ Ì⁄œ „⁄ „œ«."
End Sub

'------------------------------------------------------------------------------
' The decisions
'------------------------------------------------------------------------------
Public Function DecideApproval(ByVal RequestID As Long, ByVal Approve As Boolean, ByVal Comment As Variant) As String
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, msg As String, lvl As Long, nextLvl As Long
    Dim reqNo As String, newStatus As String
    msg = DecideProblem(RequestID, Approve, Comment)
    If Len(msg) > 0 Then
        DecideApproval = msg
        Exit Function
    End If
    On Error GoTo EH
    lvl = DbValue("SELECT CurrentLevel FROM ApprovalRequests WHERE RequestID = " & RequestID)
    reqNo = DbValue("SELECT RequestNumber FROM ApprovalRequests WHERE RequestID = " & RequestID)
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    db.Execute "UPDATE ApprovalSteps SET Decision = " & SqlText(IIf(Approve, "APPROVED", "REJECTED")) & ", DecidedBy = " & _
               CurrentUserID() & ", DecidedAt = " & SqlNow() & ", Comment = " & SqlText(Left$(Trim$(Nz(Comment, "")), 255)) & _
               " WHERE RequestID = " & RequestID & " AND LevelNo = " & lvl, dbFailOnError + dbSeeChanges
    If Approve Then
        nextLvl = Nz(DbValue("SELECT Min(LevelNo) FROM ApprovalSteps WHERE RequestID = " & RequestID & " AND LevelNo > " & lvl), 0)
        If nextLvl > 0 Then
            newStatus = "PENDING"
        Else
            newStatus = "APPROVED"
        End If
    Else
        newStatus = "REJECTED"
    End If
    db.Execute "UPDATE ApprovalRequests SET Status = " & SqlText(newStatus) & ", CurrentLevel = " & nextLvl & ", DecidedAt = " & _
               SqlNow() & " WHERE RequestID = " & RequestID & " AND Status = 'PENDING' AND CurrentLevel = " & lvl, _
               dbFailOnError + dbSeeChanges
    If db.RecordsAffected = 0 Then Err.Raise vbObjectError + 1252, "DecideApproval", "«·ÿ·» ·Ì” »«‰ Ÿ«— «·«⁄ „«œ."
    ws.CommitTrans
    inTrans = False
    LogAction IIf(Approve, "APPROVAL_APPROVE", "APPROVAL_REJECT"), "ApprovalRequests", reqNo, "L" & lvl & " -> " & newStatus
    Exit Function
EH:
    DecideApproval = " ⁄–— Õ›Ÿ «·ﬁ—«—: " & Err.Description
    If inTrans Then ws.Rollback
End Function

Public Function CancelApproval(ByVal RequestID As Long) As String
    Dim before As Collection, msg As String
    msg = CancelProblem(RequestID)
    If Len(msg) > 0 Then
        CancelApproval = msg
        Exit Function
    End If
    Set before = AuditSnapshot("ApprovalRequests", "RequestID", RequestID)
    CurrentDb.Execute "UPDATE ApprovalRequests SET Status = 'CANCELLED', CurrentLevel = 0, DecidedAt = " & SqlNow() & _
                      " WHERE RequestID = " & RequestID, dbFailOnError + dbSeeChanges
    AuditEdited "APPROVAL_CANCEL", "ApprovalRequests", "RequestID", RequestID, before
End Function

Public Function ApprovalWaitingCount() As Long
    ' The requests waiting for the decision of the user: his role at their current level, not his own.
    ApprovalWaitingCount = Nz(DbValue("SELECT COUNT(*) FROM ApprovalListQuery WHERE Status = 'PENDING' AND WaitingRoleID = " & _
                                      ApprovalUserRole() & " AND RequestedBy <> " & CurrentUserID()), 0)
End Function

Public Function ApprovalAlert() As Boolean
    ' Once per session, after the application opens: the requests waiting for the user's decision.
    Dim n As Long
    On Error Resume Next
    If TempVars("ApprovalAlertShown") = True Then Exit Function
    TempVars.Add "ApprovalAlertShown", True
    n = ApprovalWaitingCount()
    On Error GoTo 0
    If n = 0 Then Exit Function
    ApprovalAlert = True
    If AskYesNo("«·«⁄ „«œ« : ÌÊÃœ " & n & " ÿ·» «⁄ „«œ »«‰ Ÿ«— ﬁ—«—ﬂ." & vbCrLf & "Â·  —Ìœ ⁄—÷Â«ø") Then
        OpenScreen "frmApprovals"
    End If
End Function

'------------------------------------------------------------------------------
' Screen frmApprovals
'------------------------------------------------------------------------------
Private Function ApprovalMoney(ByVal Value As Variant) As String
    ApprovalMoney = Format$(Nz(Value, 0), "#,##0.00")
End Function

Public Sub ApprovalsLoad(ByVal frm As Access.Form)
    Dim canRules As Boolean
    Calendar = vbCalGreg
    frm!cboRole.RowSource = Tr("SELECT RoleID, RoleName FROM [@Roles] ORDER BY RoleID")
    canRules = HasPermission("APPROVALS")
    frm!btnRuleNew.Enabled = canRules
    frm!btnRuleSave.Enabled = canRules
    frm!btnRuleDelete.Enabled = canRules
    If ApprovalWaitingCount() > 0 Then
        frm!cboView.Value = "TODO"
    Else
        frm!cboView.Value = "MINE"
    End If
    ApprovalsRefresh frm
    ApprovalRuleNew frm
End Sub

Public Sub ApprovalsRefresh(ByVal frm As Access.Form)
    Dim cond As String, mode As String
    mode = Nz(frm!cboView.Value, "TODO")
    If mode = "ALL" And Not HasPermission("APPROVALS") Then
        mode = "MINE"
        frm!cboView.Value = mode
    End If
    Select Case mode
        Case "MINE": cond = " WHERE RequestedBy = " & CurrentUserID()
        Case "ALL": cond = ""
        Case Else: cond = " WHERE Status = 'PENDING' AND WaitingRoleID = " & ApprovalUserRole() & " AND RequestedBy <> " & CurrentUserID()
    End Select
    frm!lstRequests.RowSource = Tr("SELECT RequestID, RequestNumber AS [—ﬁ„ «·ÿ·»], DocTypeName AS [‰Ê⁄ «·«⁄ „«œ], " & _
        "DocNumber AS [«·„” ‰œ], Format(Amount, '#,##0.00') AS [„»·€ «·ÿ·»], RequesterName AS [’«Õ» «·ÿ·»], " & _
        "StatusName AS [Õ«·… «·ÿ·»], WaitingRoleName AS [Ì‰ Ÿ— œÊ—], Format(RequestedAt, 'yyyy/mm/dd hh:nn') AS [Êﬁ  «·ÿ·»], " & _
        "Description AS [»Ì«‰ «·ÿ·»] FROM ApprovalListQuery") & cond & " ORDER BY RequestID DESC"
    frm!lstRequests.Value = Null
    frm!lstSteps.RowSource = Tr("SELECT LevelNo AS [«·„” ÊÏ], RoleName AS [œÊ— «·„⁄ „ˆœ], DecisionName AS [«·ﬁ—«—], " & _
        "DeciderName AS [ﬁ——Â], Format(DecidedAt, 'yyyy/mm/dd hh:nn') AS [Êﬁ  «·ﬁ—«—], Comment AS [ ⁄·Ìﬁ «·„⁄ „ˆœ] " & _
        "FROM ApprovalStepQuery WHERE RequestID = 0")
    frm!txtComment.Value = Null
    frm!lblInfo.Caption = Tr("»«‰ Ÿ«— ﬁ—«—ﬂ: " & ApprovalWaitingCount())
    frm!lstRules.RowSource = Tr("SELECT RuleID, DocTypeName AS [‰Ê⁄ «·«⁄ „«œ], LevelNo AS [«·„” ÊÏ], " & _
        "Format(MinAmount, '#,##0.00') AS [Ì·“„ „‰ „»·€], RoleName AS [œÊ— «·„⁄ „ˆœ], IIf(IsActive <> 0, '‰⁄„', '·«') AS [‰‘ÿ], " & _
        "Notes AS [„·«ÕŸ«  «·„” ÊÏ] FROM ApprovalRuleQuery ORDER BY DocType, LevelNo")
End Sub

Public Sub ApprovalPick(ByVal frm As Access.Form)
    Dim id As Long, info As String, rs As DAO.Recordset
    id = Nz(frm!lstRequests.Value, 0)
    frm!lstSteps.RowSource = Tr("SELECT LevelNo AS [«·„” ÊÏ], RoleName AS [œÊ— «·„⁄ „ˆœ], DecisionName AS [«·ﬁ—«—], " & _
        "DeciderName AS [ﬁ——Â], Format(DecidedAt, 'yyyy/mm/dd hh:nn') AS [Êﬁ  «·ﬁ—«—], Comment AS [ ⁄·Ìﬁ «·„⁄ „ˆœ] " & _
        "FROM ApprovalStepQuery WHERE RequestID = " & id & " ORDER BY LevelNo")
    If id = 0 Then Exit Sub
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM ApprovalRequests WHERE RequestID = " & id, dbOpenSnapshot)
    If Not rs.EOF Then
        info = rs!RequestNumber & "   " & ApprovalMoney(rs!Amount) & " " & CurrencyWord()
        If rs!DocType = "DISCOUNT" Then
            info = info & "   " & "‰”»… «·Œ’„" & " " & Format$(rs!DiscountPercent, "0.0%")
            If Not IsNull(rs!CustomerID) Then
                info = info & "   " & Nz(DbValue(Tr("SELECT CustomerName FROM [@Customers] WHERE CustomerID = " & rs!CustomerID)), "")
            End If
        ElseIf rs!DocType = "EXPENSE" And Not IsNull(rs!ExpenseTypeID) Then
            info = info & "   " & Nz(DbValue(Tr("SELECT ExpenseTypeName FROM [@ExpenseTypes] WHERE ExpenseTypeID = " & rs!ExpenseTypeID)), "")
        End If
        If Not IsNull(rs!UsedDocNumber) Then info = info & "   " & "«” ı⁄„· ›Ì" & " " & rs!UsedDocNumber
    End If
    rs.Close
    frm!lblInfo.Caption = Tr(info)
End Sub

Public Sub ApprovalDecide(ByVal frm As Access.Form, ByVal Approve As Boolean)
    Dim msg As String
    If IsNull(frm!lstRequests.Value) Then
        ShowWarning "«Œ — «·ÿ·»."
        Exit Sub
    End If
    msg = DecideApproval(frm!lstRequests.Value, Approve, frm!txtComment.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ApprovalsRefresh frm
End Sub

Public Sub ApprovalCancel(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstRequests.Value) Then
        ShowWarning "«Œ — «·ÿ·»."
        Exit Sub
    End If
    If Not AskYesNo("≈·€«¡ ÿ·» «·«⁄ „«œ «·„Œ «—ø") Then Exit Sub
    msg = CancelApproval(frm!lstRequests.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ApprovalsRefresh frm
End Sub

Public Sub ApprovalRuleNew(ByVal frm As Access.Form)
    frm!lstRules.Value = Null
    frm!cboRuleType.Value = Null
    frm!txtLevel.Value = 1
    frm!txtMinAmount.Value = 0
    frm!cboRole.Value = Null
    frm!chkActive.Value = True
    frm!txtRuleNotes.Value = Null
End Sub

Public Sub ApprovalRulePick(ByVal frm As Access.Form)
    Dim rs As DAO.Recordset
    If IsNull(frm!lstRules.Value) Then Exit Sub
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM ApprovalRules WHERE RuleID = " & frm!lstRules.Value, dbOpenSnapshot)
    If Not rs.EOF Then
        frm!cboRuleType.Value = rs!DocType
        frm!txtLevel.Value = rs!LevelNo
        frm!txtMinAmount.Value = rs!MinAmount
        frm!cboRole.Value = rs!RoleID
        frm!chkActive.Value = rs!IsActive
        frm!txtRuleNotes.Value = rs!Notes
    End If
    rs.Close
End Sub

Public Sub ApprovalRuleSave(ByVal frm As Access.Form)
    Dim msg As String, id As Long
    msg = SaveApprovalRule(Nz(frm!lstRules.Value, 0), frm!cboRuleType.Value, frm!txtLevel.Value, frm!txtMinAmount.Value, _
                           frm!cboRole.Value, Nz(frm!chkActive.Value, False), frm!txtRuleNotes.Value, id)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ApprovalsRefresh frm
    ApprovalRuleNew frm
End Sub

Public Sub ApprovalRuleDelete(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstRules.Value) Then
        ShowWarning "«Œ — «·„” ÊÏ."
        Exit Sub
    End If
    If Not AskYesNo("Õ–› „” ÊÏ «·«⁄ „«œ «·„Œ «—ø «·ÿ·»«  «·”«»ﬁ…  »ﬁÏ »„” ÊÌ« Â«.") Then Exit Sub
    msg = DeleteApprovalRule(frm!lstRules.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ApprovalsRefresh frm
    ApprovalRuleNew frm
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckApproval(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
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

Private Function TestEmployee(ByVal UserName As String, ByVal RoleID As Long) As Long
    CurrentDb.Execute "INSERT INTO Employees (EmployeeName, Username, RoleID, IsActive) VALUES ('TEST " & UserName & "', '" & _
                      UserName & "', " & RoleID & ", True)", dbFailOnError + dbSeeChanges
    TestEmployee = DbValue("SELECT EmployeeID FROM Employees WHERE Username = '" & UserName & "'")
End Function

Public Function TestApprovals() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim selfID As Long, mgr As Long, adm As Long, r1 As Long, r2 As Long, reqID As Long, used As Long, expType As Long
    Calendar = vbCalGreg
    EnsureTestUser
    selfID = CurrentUserID()
    g_SilentMode = True
    Debug.Print "=== TestApprovals  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckApproval ApprovalMatches("DISCOUNT", 50, 0.1, Null, Null, Null, 7, "DISCOUNT", 7, 40, 0.08, 3, 0, 0) And _
                  Not ApprovalMatches("DISCOUNT", 50, 0.1, 4, Null, Null, 7, "DISCOUNT", 7, 40, 0.08, 3, 0, 0) And _
                  Not ApprovalMatches("DISCOUNT", 50, 0.1, Null, Null, Null, 8, "DISCOUNT", 7, 40, 0.08, 3, 0, 0) And _
                  Not ApprovalMatches("DISCOUNT", 50, 0.05, Null, Null, Null, 7, "DISCOUNT", 7, 40, 0.08, 3, 0, 0), _
                  "Œ’„ „⁄ „œ: ‰›” «·„” Œœ„ Ê‰”»… ÊﬁÌ„… ·«  “Ìœ«‰ Ê⁄„Ì·Â √Ê √Ì ⁄„Ì·", passed, failed, Report
    CheckApproval ApprovalMatches("PURCHASE_ORDER", 900, 0, Null, Null, 12, 7, "PURCHASE_ORDER", 9, 900, 0, 0, 0, 12) And _
                  Not ApprovalMatches("PURCHASE_ORDER", 900, 0, Null, Null, 12, 7, "PURCHASE_ORDER", 9, 901, 0, 0, 0, 12), _
                  "√„— «·‘—«¡ »„⁄—¯›Â Ê„»·€Â", passed, failed, Report

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    CurrentDb.Execute "DELETE FROM ApprovalRules", dbFailOnError + dbSeeChanges
    mgr = TestEmployee("test_apr_mgr", 2)
    adm = TestEmployee("test_apr_adm", 1)
    expType = Nz(DbValue("SELECT Min(ExpenseTypeID) FROM ExpenseTypes"), 0)
    ' the levels
    CheckApproval Len(SaveApprovalRule(0, "EXPENSE", 0, 0, 2, True, Null, r1)) > 0, "«·„” ÊÏ „‰ 1 ≈·Ï 9", passed, failed, Report
    msg = SaveApprovalRule(0, "EXPENSE", 1, 100, 2, True, Null, r1)
    CheckApproval Len(msg) = 0 And r1 > 0, "«·„” ÊÏ «·√Ê· " & msg, passed, failed, Report
    msg = SaveApprovalRule(0, "EXPENSE", 2, 1000, 1, True, Null, r2)
    CheckApproval Len(msg) = 0 And r2 > 0, "«·„” ÊÏ «·À«‰Ì " & msg, passed, failed, Report
    CheckApproval Len(SaveApprovalRule(0, "EXPENSE", 2, 500, 2, True, Null, reqID)) > 0, "«·„” ÊÏ ·« Ì ﬂ—— ··‰Ê⁄", passed, failed, Report
    CheckApproval ApprovalLevelCount("EXPENSE", 50) = 0 And ApprovalLevelCount("EXPENSE", 500) = 1 And _
                  ApprovalLevelCount("EXPENSE", 1500) = 2 And ApprovalLevelCount("DISCOUNT", 1500) = 0, "«·„” ÊÌ«  «··«“„… »«·„»·€", _
                  passed, failed, Report
    ' the gate
    msg = ApprovalGate("EXPENSE", 50, 0, 0, expType, 0, "", "", reqID)
    CheckApproval Len(msg) = 0 And reqID = 0, "„»·€  Õ  «·Õœ ·« ÌÕ «Ã «⁄ „«œ«", passed, failed, Report
    msg = ApprovalGate("EXPENSE", 1500, 0, 0, expType, 0, "", "TEST ≈ÌÃ«—", reqID)
    CheckApproval InStr(msg, "√ı—”· ÿ·» «·«⁄ „«œ") > 0 And reqID = 0, "≈—”«· ÿ·» «·«⁄ „«œ", passed, failed, Report
    reqID = Nz(DbValue("SELECT Max(RequestID) FROM ApprovalRequests"), 0)
    CheckApproval DbValue("SELECT LevelCount FROM ApprovalRequests WHERE RequestID = " & reqID) = 2 And _
                  DbValue("SELECT CurrentLevel FROM ApprovalRequests WHERE RequestID = " & reqID) = 1, "„” ÊÌ«  «·ÿ·»", passed, failed, Report
    msg = ApprovalGate("EXPENSE", 1500, 0, 0, expType, 0, "", "", used)
    CheckApproval InStr(msg, "»«‰ Ÿ«— «·ﬁ—«—") > 0 And used = 0, "«·ÿ·» «·„⁄·¯ﬁ ·« Ì ﬂ——", passed, failed, Report
    ' the decisions
    CheckApproval DecideApproval(reqID, True, Null) = "·« Ì⁄ „œ ’«Õ» «·ÿ·» ÿ·»Â.", "’«Õ» «·ÿ·» ·« Ì⁄ „œÂ", passed, failed, Report
    TempVars.Add "UserID", adm
    CheckApproval DecideApproval(reqID, True, Null) = "«·ﬁ—«— ›Ì Â–« «·„” ÊÏ ·œÊ— ¬Œ—.", "«·„” ÊÏ ·œÊ—Â", passed, failed, Report
    TempVars.Add "UserID", mgr
    CheckApproval DecideApproval(reqID, False, " ") = "«ﬂ » ”»» «·—›÷.", "”»» «·—›÷ ·«“„", passed, failed, Report
    msg = DecideApproval(reqID, True, "„Ê«›ﬁ")
    CheckApproval Len(msg) = 0 And DbValue("SELECT CurrentLevel FROM ApprovalRequests WHERE RequestID = " & reqID) = 2 And _
                  DbValue("SELECT Status FROM ApprovalRequests WHERE RequestID = " & reqID) = "PENDING", "«⁄ „«œ «·„” ÊÏ «·√Ê· " & msg, _
                  passed, failed, Report
    CheckApproval Len(DecideApproval(reqID, True, Null)) > 0, "«·„œÌ— ·« Ì⁄ „œ «·„” ÊÏ «·À«‰Ì", passed, failed, Report
    TempVars.Add "UserID", adm
    msg = DecideApproval(reqID, True, Null)
    CheckApproval Len(msg) = 0 And DbValue("SELECT Status FROM ApprovalRequests WHERE RequestID = " & reqID) = "APPROVED", _
                  "«⁄ „«œ «·„” ÊÏ «·√ŒÌ— " & msg, passed, failed, Report
    TempVars.Add "UserID", selfID
    msg = ApprovalGate("EXPENSE", 1500, 0, 0, expType, 0, "", "", used)
    CheckApproval Len(msg) = 0 And used = reqID, "«·ÿ·» «·„⁄ „œ Ì„—", passed, failed, Report
    MarkApprovalUsed CurrentDb, reqID, "TEST-1"
    CheckApproval DbValue("SELECT Status FROM ApprovalRequests WHERE RequestID = " & reqID) = "USED", "Ìı” ⁄„· «·«⁄ „«œ „—…", _
                  passed, failed, Report
    CheckApproval CancelApproval(reqID) = "Ìı·€Ï «·ÿ·» «·„⁄·¯ﬁ° √Ê «·„⁄ „œ ﬁ»· «” ⁄„«·Â.", "«·„” ⁄„· ·« Ìı·€Ï", passed, failed, Report
    msg = ApprovalGate("EXPENSE", 1500, 0, 0, expType, 0, "", "", used)
    CheckApproval InStr(msg, "√ı—”· ÿ·» «·«⁄ „«œ") > 0 And used = 0, "»⁄œ «” ⁄„«·Â Ì·“„ ÿ·» ÃœÌœ", passed, failed, Report
    used = Nz(DbValue("SELECT Max(RequestID) FROM ApprovalRequests"), 0)
    TempVars.Add "UserID", mgr
    CheckApproval Len(CancelApproval(used)) > 0, "Ì·€Ì «·ÿ·» ’«Õ»Â", passed, failed, Report
    TempVars.Add "UserID", selfID
    msg = CancelApproval(used)
    CheckApproval Len(msg) = 0 And DbValue("SELECT Status FROM ApprovalRequests WHERE RequestID = " & used) = "CANCELLED", _
                  "≈·€«¡ «·ÿ·» " & msg, passed, failed, Report
    TempVars.Add "UserID", mgr
    CheckApproval DecideApproval(used, True, Null) = "«·ÿ·» ·Ì” »«‰ Ÿ«— «·«⁄ „«œ.", "«·„·€Ï ·« Ìı⁄ „œ", passed, failed, Report
    TempVars.Add "UserID", selfID
    msg = DeleteApprovalRule(r2)
    CheckApproval Len(msg) = 0 And ApprovalLevelCount("EXPENSE", 1500) = 1 And _
                  Nz(DbValue("SELECT COUNT(*) FROM ApprovalSteps WHERE RequestID = " & reqID), 0) = 2, "Õ–› «·„” ÊÏ ·« Ì€Ì¯— «·ÿ·»«  " & msg, _
                  passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckApproval False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    TempVars.Add "UserID", selfID
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  ”Ì— «·«⁄ „«œ ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestApprovals"
        TestApprovals = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, "TestApprovals"
    End If
End Function
