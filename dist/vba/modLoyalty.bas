Attribute VB_Name = "modLoyalty"
'==============================================================================
' modLoyalty  -  Retail Store Management System
'
' Loyalty points and gift cards (docs/118, module 9 of docs/69). The same rules live in Python
' (tools/loyalty_reference.py) and C# (RetailStore.Data/Services/LoyaltyService.cs).
'   Points: every sales invoice of a registered customer (not the cash customer of the settings, not a gift
'   card customer) dated from Settings.LoyaltyStartDate earns Int((its total - its returns) / LoyaltyEarnAmount)
'   points, kept in one EARN row of LoyaltyMoves per invoice (SyncLoyalty, run when the screen opens and before
'   a redemption); the amount of a point used is kept on the row (EarnAmount), so a change of the settings does
'   not reprice old invoices, and a later return lowers the points of its invoice.
'   Redeeming = a coupon of docs/114 (Coupons, sequence LP-) for one use, worth points x LoyaltyPointValue,
'   valid LoyaltyCouponDays days, with that value as its least invoice; the cashier types it at the POS. A REDEEM
'   row takes the points off. A redemption whose coupon was not used can be cancelled.
'   A gift card = a customer of its own (GiftCards.CustomerID, credit allowed up to 0.01) and a cash receipt voucher
'   on it (PostCustomerPayment): its balance is the credit balance of that customer, spent at the POS by a credit
'   sale to it; the credit limit stops a sale above what is left. No journal source of its own: the entries are those
'   of the voucher and of the sales.
'==============================================================================
Option Compare Database
Option Explicit

Private Const LOYALTY_FORM As String = "frmLoyalty"

'------------------------------------------------------------------------------
' The rules
'------------------------------------------------------------------------------
Public Function LoyaltyOn() As Boolean
    LoyaltyOn = (Nz(SettingValue("LoyaltyEnabled"), 0) <> 0)
End Function

Public Function InvoicePoints(ByVal Total As Currency, ByVal Returned As Currency, ByVal EarnAmount As Currency) As Long
    ' The points of an invoice: Int((total - returns) / the amount of a point), never below 0.
    Dim net As Variant
    If EarnAmount <= 0 Then Exit Function
    net = CDec(Total) - CDec(Returned)
    If net <= 0 Then Exit Function
    InvoicePoints = Int(net / CDec(EarnAmount))
End Function

Public Function LoyaltyExcluded(ByVal CustomerID As Long) As Boolean
    ' The cash customer of the settings and the customers of gift cards earn no points.
    If CustomerID = Nz(SettingValue("DefaultCustomerID"), 1) Then
        LoyaltyExcluded = True
    Else
        LoyaltyExcluded = Not IsNull(DbValue("SELECT GiftCardID FROM GiftCards WHERE CustomerID = " & CustomerID))
    End If
End Function

Public Function LoyaltyBalance(ByVal CustomerID As Long) As Long
    LoyaltyBalance = Nz(DbValue("SELECT Sum(Points) FROM LoyaltyMoves WHERE CustomerID = " & CustomerID), 0)
End Function

Public Function GiftCardName(ByVal Code As String, ByVal Holder As String) As String
    Holder = Trim$(Holder)
    GiftCardName = "»ÿ«ﬁ… ÂœÌ… " & Code
    If Len(Holder) > 0 Then GiftCardName = GiftCardName & " - " & Holder
End Function

'------------------------------------------------------------------------------
' The points of the invoices
'------------------------------------------------------------------------------
Public Function SyncLoyalty() As Long
    ' Adds the EARN row of each new invoice and follows the returns of the old ones; the number of rows changed.
    Dim db As DAO.Database, rs As DAO.Recordset, sql As String, earn As Currency, defaultEarn As Currency
    Dim pts As Long, start As Variant
    If Not LoyaltyOn() Then Exit Function
    Set db = CurrentDb
    defaultEarn = Nz(SettingValue("LoyaltyEarnAmount"), 0)
    start = SettingValue("LoyaltyStartDate")
    sql = "SELECT h.SalesInvoiceID, h.CustomerID, h.InvoiceDate, h.TotalAmount, r.SumReturned, m.MoveID, m.Points, " & _
          "m.EarnAmount FROM (SalesInvoices AS h LEFT JOIN qryLoyaltyReturns AS r ON h.SalesInvoiceID = r.SalesInvoiceID) " & _
          "LEFT JOIN LoyaltyMoves AS m ON h.SalesInvoiceID = m.SalesInvoiceID " & _
          "WHERE h.CustomerID <> " & Nz(SettingValue("DefaultCustomerID"), 1) & _
          " AND h.CustomerID Not In (SELECT CustomerID FROM GiftCards)"
    If IsDate(start) Then sql = sql & " AND h.InvoiceDate >= " & SqlDate(DateValue(start))
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot, dbSeeChanges)
    Do While Not rs.EOF
        If IsNull(rs!MoveID) Then
            pts = InvoicePoints(Nz(rs!TotalAmount, 0), Nz(rs!SumReturned, 0), defaultEarn)
            If pts > 0 Then
                db.Execute "INSERT INTO LoyaltyMoves (CustomerID, MoveDate, MoveType, SalesInvoiceID, Points, EarnAmount, " & _
                           "Notes) VALUES (" & rs!CustomerID & ", " & SqlDate(rs!InvoiceDate) & ", 'EARN', " & _
                           rs!SalesInvoiceID & ", " & pts & ", " & Str$(defaultEarn) & ", Null)", dbFailOnError + dbSeeChanges
                SyncLoyalty = SyncLoyalty + 1
            End If
        Else
            earn = Nz(rs!EarnAmount, 0)
            If earn <= 0 Then earn = defaultEarn
            pts = InvoicePoints(Nz(rs!TotalAmount, 0), Nz(rs!SumReturned, 0), earn)
            If pts <> Nz(rs!Points, 0) Then
                db.Execute "UPDATE LoyaltyMoves SET Points = " & pts & " WHERE MoveID = " & rs!MoveID, _
                           dbFailOnError + dbSeeChanges
                SyncLoyalty = SyncLoyalty + 1
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
End Function

'------------------------------------------------------------------------------
' Redeeming and adjusting
'------------------------------------------------------------------------------
Public Function RedeemProblem(ByVal CustomerID As Long, ByVal Points As Long) As String
    Dim minRedeem As Long, balance As Long
    If Not CanScreenAction(LOYALTY_FORM, "ADD", True) Then
        RedeemProblem = "·«  „·ﬂ ’·«ÕÌ… «·≈÷«›… ›Ì ‘«‘… ‰ﬁ«ÿ «·Ê·«¡."
        Exit Function
    End If
    If Not LoyaltyOn() Then
        RedeemProblem = "‰ﬁ«ÿ «·Ê·«¡ €Ì— „›⁄Û¯·…: ›⁄¯·Â« „‰ ‘«‘… ‰ﬁ«ÿ «·Ê·«¡ Ê»ÿ«ﬁ«  «·Âœ«Ì«."
    ElseIf CustomerID <= 0 Then
        RedeemProblem = "«Œ — «·⁄„Ì·."
    ElseIf LoyaltyExcluded(CustomerID) Then
        RedeemProblem = "·«  ıÕ”» ‰ﬁ«ÿ ··⁄„Ì· «·‰ﬁœÌ Ê·« ·⁄„Ì· »ÿ«ﬁ… ÂœÌ…."
    ElseIf Points <= 0 Then
        RedeemProblem = "«ﬂ » ⁄œœ «·‰ﬁ«ÿ."
    End If
    If Len(RedeemProblem) > 0 Then Exit Function
    minRedeem = Nz(SettingValue("LoyaltyMinRedeem"), 1)
    balance = LoyaltyBalance(CustomerID)
    If Points < minRedeem Then
        RedeemProblem = "√ﬁ· ⁄œœ Ìı” »œ· " & minRedeem & " ‰ﬁÿ…."
    ElseIf Points > balance Then
        RedeemProblem = "«·‰ﬁ«ÿ √ﬂ»— „‰ —’Ìœ «·⁄„Ì· (" & balance & " ‰ﬁÿ…)."
    ElseIf Nz(SettingValue("LoyaltyPointValue"), 0) <= 0 Then
        RedeemProblem = "ﬁÌ„… «·‰ﬁÿ… ’›—: «ﬂ »Â« ›Ì ≈⁄œ«œ«  ‰ﬁ«ÿ «·Ê·«¡."
    End If
End Function

Public Function RedeemPoints(ByVal CustomerID As Long, ByVal Points As Long, ByRef CouponCode As String) As String
    ' A one-use coupon worth Points x the value of a point, and a REDEEM row that takes the points off.
    Dim db As DAO.Database, ws As DAO.Workspace, rs As DAO.Recordset, inTrans As Boolean
    Dim pointValue As Currency, amount As Currency, couponID As Long, days As Long, couponName As String
    CouponCode = ""
    SyncLoyalty
    RedeemPoints = RedeemProblem(CustomerID, Points)
    If Len(RedeemPoints) > 0 Then Exit Function
    On Error GoTo EH
    pointValue = SettingValue("LoyaltyPointValue")
    amount = Round(CDec(Points) * CDec(pointValue), 2)
    days = Nz(SettingValue("LoyaltyCouponDays"), 30)
    couponName = Left$("«” »œ«· ‰ﬁ«ÿ " & Nz(DbValue(Tr("SELECT c.CustomerName FROM [@Customers] AS c WHERE c.CustomerID = " & CustomerID)), ""), 100)
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    CouponCode = NextNumber("LOYALTY_COUPON")
    Set rs = db.OpenRecordset("Coupons", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    rs.AddNew
    rs!CouponCode = CouponCode
    rs!CouponName = couponName
    rs!DiscountPercent = 0
    rs!DiscountAmount = amount
    rs!MinInvoice = amount
    rs!MaxUses = 1
    rs!ValidFrom = Date
    rs!ValidTo = Date + days
    rs!IsActive = True
    rs!Notes = "LOYALTY"
    rs.Update
    rs.Bookmark = rs.LastModified
    couponID = rs!CouponID
    rs.Close
    Set rs = db.OpenRecordset("LoyaltyMoves", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    rs.AddNew
    rs!CustomerID = CustomerID
    rs!MoveDate = Now()
    rs!MoveType = "REDEEM"
    rs!Points = -Points
    rs!PointValue = pointValue
    rs!CouponID = couponID
    rs!EmployeeID = CurrentUserID()
    rs.Update
    rs.Close
    ws.CommitTrans
    inTrans = False
    LogAction "LOYALTY_REDEEM", "LoyaltyMoves", CStr(CustomerID), Points & " = " & CouponCode
    Exit Function
EH:
    RedeemPoints = " ⁄–¯— «” »œ«· «·‰ﬁ«ÿ: " & Err.Description
    CouponCode = ""
    If inTrans Then ws.Rollback
End Function

Public Function AdjustProblem(ByVal CustomerID As Long, ByVal Points As Long, ByVal Notes As String) As String
    Dim balance As Long
    If Not CanScreenAction(LOYALTY_FORM, "EDIT", True) Then
        AdjustProblem = "·«  „·ﬂ ’·«ÕÌ… «· ⁄œÌ· ›Ì ‘«‘… ‰ﬁ«ÿ «·Ê·«¡."
        Exit Function
    End If
    If Not LoyaltyOn() Then
        AdjustProblem = "‰ﬁ«ÿ «·Ê·«¡ €Ì— „›⁄Û¯·…: ›⁄¯·Â« „‰ ‘«‘… ‰ﬁ«ÿ «·Ê·«¡ Ê»ÿ«ﬁ«  «·Âœ«Ì«."
    ElseIf CustomerID <= 0 Then
        AdjustProblem = "«Œ — «·⁄„Ì·."
    ElseIf LoyaltyExcluded(CustomerID) Then
        AdjustProblem = "·«  ıÕ”» ‰ﬁ«ÿ ··⁄„Ì· «·‰ﬁœÌ Ê·« ·⁄„Ì· »ÿ«ﬁ… ÂœÌ…."
    ElseIf Points = 0 Then
        AdjustProblem = "«ﬂ » ⁄œœ «·‰ﬁ«ÿ."
    ElseIf Len(Trim$(Notes)) = 0 Then
        AdjustProblem = "«ﬂ » ”»»  ⁄œÌ· «·‰ﬁ«ÿ ›Ì «·„·«ÕŸ« ."
    End If
    If Len(AdjustProblem) > 0 Then Exit Function
    balance = LoyaltyBalance(CustomerID)
    If balance + Points < 0 Then AdjustProblem = "«·‰ﬁ«ÿ √ﬂ»— „‰ —’Ìœ «·⁄„Ì· (" & balance & " ‰ﬁÿ…)."
End Function

Public Function AdjustPoints(ByVal CustomerID As Long, ByVal Points As Long, ByVal Notes As String) As String
    SyncLoyalty
    AdjustPoints = AdjustProblem(CustomerID, Points, Notes)
    If Len(AdjustPoints) > 0 Then Exit Function
    On Error GoTo EH
    CurrentDb.Execute "INSERT INTO LoyaltyMoves (CustomerID, MoveDate, MoveType, Points, Notes, EmployeeID) VALUES (" & _
                      CustomerID & ", " & SqlNow() & ", 'ADJUST', " & Points & ", " & SqlText(Left$(Trim$(Notes), 255)) & _
                      ", " & CurrentUserID() & ")", dbFailOnError + dbSeeChanges
    LogAction "LOYALTY_ADJUST", "LoyaltyMoves", CStr(CustomerID), Points & " " & Trim$(Notes)
    Exit Function
EH:
    AdjustPoints = " ⁄–¯—  ⁄œÌ· «·‰ﬁ«ÿ: " & Err.Description
End Function

Public Function CancelRedemption(ByVal MoveID As Long) As String
    ' Only a redemption whose coupon was not used: the move and its coupon go, the points come back.
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, couponID As Variant
    Dim auditBefore As Collection, couponBefore As Collection
    If Not CanScreenAction(LOYALTY_FORM, "DELETE", True) Then
        CancelRedemption = "·«  „·ﬂ ’·«ÕÌ… «·Õ–› ›Ì ‘«‘… ‰ﬁ«ÿ «·Ê·«¡."
        Exit Function
    End If
    If Nz(DbValue("SELECT MoveType FROM LoyaltyMoves WHERE MoveID = " & MoveID), "") <> "REDEEM" Then
        CancelRedemption = "«Œ — Õ—ﬂ… «” »œ«· „‰ Õ—ﬂ«  «·⁄„Ì·."
        Exit Function
    End If
    couponID = DbValue("SELECT CouponID FROM LoyaltyMoves WHERE MoveID = " & MoveID)
    If Not IsNull(couponID) Then
        If CouponUses(couponID) > 0 Then
            CancelRedemption = "«” ı⁄„· ﬂÊ»Ê‰ Â–« «·«” »œ«· ›Ì ›« Ê—…° ›·« Ìı·€Ï."
            Exit Function
        End If
    End If
    On Error GoTo EH
    Set auditBefore = AuditSnapshot("LoyaltyMoves", "MoveID", MoveID)
    If Not IsNull(couponID) Then Set couponBefore = AuditSnapshot("Coupons", "CouponID", couponID)
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    db.Execute "DELETE FROM LoyaltyMoves WHERE MoveID = " & MoveID, dbFailOnError + dbSeeChanges
    If Not IsNull(couponID) Then db.Execute "DELETE FROM Coupons WHERE CouponID = " & couponID, dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    AuditDeleted "LOYALTY_DELETE", "LoyaltyMoves", MoveID, auditBefore
    If Not IsNull(couponID) Then AuditDeleted "LOYALTY_DELETE", "Coupons", couponID, couponBefore
    Exit Function
EH:
    CancelRedemption = " ⁄–¯— ≈·€«¡ «·«” »œ«·: " & Err.Description
    If inTrans Then ws.Rollback
End Function

'------------------------------------------------------------------------------
' Gift cards
'------------------------------------------------------------------------------
Public Function GiftCardProblem(ByVal Amount As Currency, ByVal PaymentMethodID As Long) As String
    If Not CanScreenAction(LOYALTY_FORM, "ADD", True) Then
        GiftCardProblem = "·«  „·ﬂ ’·«ÕÌ… «·≈÷«›… ›Ì ‘«‘… ‰ﬁ«ÿ «·Ê·«¡."
    ElseIf Not HasPermission("CUSTOMER_PAYMENTS") Then
        GiftCardProblem = "·«  „·ﬂ ’·«ÕÌ… ”‰œ«  «·ﬁ»÷."
    ElseIf Amount <= 0 Then
        GiftCardProblem = "«ﬂ » ﬁÌ„… «·»ÿ«ﬁ…."
    ElseIf PaymentMethodID <= 0 Then
        GiftCardProblem = "«Œ — ÿ—Ìﬁ… «·œ›⁄."
    End If
End Function

Public Function CreateGiftCard(ByVal Amount As Currency, ByVal Holder As String, ByVal PaymentMethodID As Long, _
                               ByVal Notes As String, ByRef CardCode As String) As String
    ' A customer of the card, a cash receipt voucher on it (its credit balance = the card), then the card.
    Dim db As DAO.Database, ws As DAO.Workspace, rs As DAO.Recordset, inTrans As Boolean, msg As String
    Dim customer As Long, payID As Long, oldSilent As Boolean, oldAnswer As Boolean
    CardCode = ""
    CreateGiftCard = GiftCardProblem(Amount, PaymentMethodID)
    If Len(CreateGiftCard) > 0 Then Exit Function
    On Error GoTo EH
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    CardCode = NextNumber("GIFT_CARD")
    Set rs = db.OpenRecordset("Customers", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    rs.AddNew
    rs!CustomerName = Left$(GiftCardName(CardCode, Holder), 150)
    rs!AllowCredit = True
    rs!CreditLimit = 0.01
    rs!CurrentBalance = 0
    rs!Notes = "GIFT_CARD"
    rs.Update
    rs.Bookmark = rs.LastModified
    customer = rs!CustomerID
    rs.Close
    oldSilent = g_SilentMode
    oldAnswer = g_AutoAnswer
    g_SilentMode = True                       ' the voucher is above the balance on purpose: no question
    g_AutoAnswer = True
    msg = PostCustomerPayment(customer, Amount, PaymentMethodID, "»ÿ«ﬁ… ÂœÌ… " & CardCode, payID)
    g_SilentMode = oldSilent
    g_AutoAnswer = oldAnswer
    If Len(msg) > 0 Then
        ws.Rollback
        inTrans = False
        CreateGiftCard = msg
        CardCode = ""
        Exit Function
    End If
    Set rs = db.OpenRecordset("GiftCards", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    rs.AddNew
    rs!CardCode = CardCode
    rs!CustomerID = customer
    rs!Amount = Amount
    If Len(Trim$(Holder)) > 0 Then rs!HolderName = Left$(Trim$(Holder), 100)
    If Len(Trim$(Notes)) > 0 Then rs!Notes = Left$(Trim$(Notes), 255)
    rs!PaymentID = payID
    rs!EmployeeID = CurrentUserID()
    rs.Update
    rs.Close
    ws.CommitTrans
    inTrans = False
    LogAction "GIFT_CARD", "GiftCards", CardCode, Format$(Amount, "0.00")
    Exit Function
EH:
    CreateGiftCard = " ⁄–¯— Õ›Ÿ »ÿ«ﬁ… «·ÂœÌ…: " & Err.Description
    CardCode = ""
    g_SilentMode = oldSilent
    g_AutoAnswer = oldAnswer
    If inTrans Then ws.Rollback
End Function

'------------------------------------------------------------------------------
' The settings
'------------------------------------------------------------------------------
Public Function LoyaltySettingsProblem(ByVal EarnAmount As Variant, ByVal PointValue As Variant, _
                                       ByVal MinRedeem As Variant, ByVal CouponDays As Variant) As String
    If Not CanScreenAction(LOYALTY_FORM, "EDIT", True) Then
        LoyaltySettingsProblem = "·«  „·ﬂ ’·«ÕÌ… «· ⁄œÌ· ›Ì ‘«‘… ‰ﬁ«ÿ «·Ê·«¡."
    ElseIf Nz(EarnAmount, 0) <= 0 Then
        LoyaltySettingsProblem = "„»·€ «·‰ﬁÿ… ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—"
    ElseIf Nz(PointValue, 0) < 0 Then
        LoyaltySettingsProblem = "ﬁÌ„… «·‰ﬁÿ… ·«  ﬂÊ‰ ”«·»…."
    ElseIf Nz(MinRedeem, 0) < 1 Then
        LoyaltySettingsProblem = "√ﬁ· ⁄œœ ··«” »œ«· ‰ﬁÿ… Ê«Õœ…"
    ElseIf Nz(CouponDays, 0) < 1 Then
        LoyaltySettingsProblem = "’·«ÕÌ… «·ﬂÊ»Ê‰ ÌÊ„ Ê«Õœ ⁄·Ï «·√ﬁ·"
    End If
End Function

'------------------------------------------------------------------------------
' Screen frmLoyalty (OpenArgs = a customer id)
'------------------------------------------------------------------------------
Private Function LoyMoney(ByVal Value As Variant) As String
    LoyMoney = Format$(Nz(Value, 0), "#,##0.00")
End Function

Public Sub LoyaltyLoad(ByVal frm As Access.Form)
    Dim args As String
    Calendar = vbCalGreg
    frm!chkLoyaltyOn.Value = LoyaltyOn()
    frm!txtEarnAmount.Value = Nz(SettingValue("LoyaltyEarnAmount"), 10)
    frm!txtPointValue.Value = Nz(SettingValue("LoyaltyPointValue"), 0)
    frm!txtMinRedeem.Value = Nz(SettingValue("LoyaltyMinRedeem"), 100)
    frm!txtCouponDays.Value = Nz(SettingValue("LoyaltyCouponDays"), 30)
    frm!txtStartDate.Value = SettingValue("LoyaltyStartDate")
    frm!cboMethod.Value = Nz(DbValue("SELECT TOP 1 PaymentMethodID FROM PaymentMethods WHERE IsActive <> 0 ORDER BY SortOrder"), Null)
    args = Nz(frm.OpenArgs, "")
    If IsNumeric(args) And Len(args) > 0 Then frm!cboCustomer.Value = CLng(args)
    SyncLoyalty
    LoyaltyRefresh frm
    If Not IsNull(frm!cboCustomer.Value) Then LoyaltyCustomerPicked frm, False
End Sub

Public Sub LoyaltyRefresh(ByVal frm As Access.Form)
    frm!lstCustomers.RowSource = Tr("SELECT CustomerID, CustomerName AS [«·⁄„Ì·], Earned AS [«·‰ﬁ«ÿ «·„ﬂ ”»…], " & _
        "Redeemed AS [«·‰ﬁ«ÿ «·„” »œ·…], Points AS [—’Ìœ «·‰ﬁ«ÿ] FROM LoyaltyBalanceQuery ORDER BY Points DESC, CustomerName")
    frm!lstCards.RowSource = Tr("SELECT GiftCardID, CardCode AS [ﬂÊœ «·»ÿ«ﬁ…], HolderName AS [’«Õ» «·»ÿ«ﬁ…], " & _
        "Format(CreatedAt, 'yyyy/mm/dd') AS [ «—ÌŒ «·»Ì⁄], Format(Amount, '#,##0.00') AS [ﬁÌ„… «·»ÿ«ﬁ…], " & _
        "Format(CardBalance, '#,##0.00') AS [«·—’Ìœ «·»«ﬁÌ] FROM GiftCardQuery ORDER BY GiftCardID DESC")
    Dim totals As String
    totals = "—’Ìœ ‰ﬁ«ÿ «·⁄„·«¡ " & Nz(DbValue("SELECT Sum(Points) FROM LoyaltyMoves"), 0) & _
        " ‰ﬁÿ… »ﬁÌ„… " & LoyMoney(DbValue("SELECT Sum(PointsValue) FROM LoyaltyBalanceQuery")) & _
        "   —’Ìœ »ÿ«ﬁ«  «·Âœ«Ì« " & LoyMoney(DbValue("SELECT Sum(CardBalance) FROM GiftCardQuery"))
    If Not LoyaltyOn() Then totals = totals & "   («·‰ﬁ«ÿ €Ì— „›⁄Û¯·…)"
    frm!lblTotals.Caption = Tr(totals)
End Sub

Public Sub LoyaltyCustomerPicked(ByVal frm As Access.Form, ByVal FromList As Boolean)
    Dim customer As Variant
    If FromList Then frm!cboCustomer.Value = frm!lstCustomers.Value
    customer = frm!cboCustomer.Value
    If IsNull(customer) Then
        frm!lstMoves.RowSource = Tr("")
        Exit Sub
    End If
    frm!lstMoves.RowSource = Tr("SELECT m.MoveID, Format(m.MoveDate, 'yyyy/mm/dd') AS [ «—ÌŒ «·Õ—ﬂ…], " & _
        "IIf(m.MoveType = 'EARN', 'ﬂ”»', IIf(m.MoveType = 'REDEEM', '«” »œ«· «·‰ﬁ«ÿ', ' ⁄œÌ·')) AS [‰Ê⁄ «·Õ—ﬂ…], " & _
        "m.Points AS [⁄œœ «·‰ﬁ«ÿ], IIf(m.MoveType = 'EARN', h.InvoiceNumber, cp.CouponCode) AS [«·„” ‰œ], " & _
        "m.Notes AS [«·»Ì«‰] FROM (LoyaltyMoves AS m LEFT JOIN SalesInvoices AS h ON m.SalesInvoiceID = h.SalesInvoiceID) " & _
        "LEFT JOIN Coupons AS cp ON m.CouponID = cp.CouponID WHERE m.CustomerID = " & customer & _
        " ORDER BY m.MoveDate DESC, m.MoveID DESC")
    frm!txtPoints.Value = LoyaltyBalance(customer)
End Sub

Private Function PickedCustomer(ByVal frm As Access.Form) As Long
    PickedCustomer = Nz(frm!cboCustomer.Value, 0)
End Function

Public Sub LoyaltyRedeem(ByVal frm As Access.Form)
    Dim msg As String, code As String, customer As Long
    customer = PickedCustomer(frm)
    msg = RedeemPoints(customer, CLng(Nz(frm!txtPoints.Value, 0)), code)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "ﬂÊ»Ê‰ «·«” »œ«· " & code & " »ﬁÌ„… " & _
             LoyMoney(DbValue("SELECT DiscountAmount FROM Coupons WHERE CouponCode = " & SqlText(code))) & _
             ": Ìﬂ »Â «·ﬂ«‘Ì— ›Ì Œ«‰… «·ﬂÊ»Ê‰."
    LoyaltyRefresh frm
    LoyaltyCustomerPicked frm, False
End Sub

Public Sub LoyaltyAdjust(ByVal frm As Access.Form)
    Dim msg As String
    msg = AdjustPoints(PickedCustomer(frm), CLng(Nz(frm!txtPoints.Value, 0)), Nz(frm!txtAdjustNote.Value, ""))
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    frm!txtAdjustNote.Value = Null
    LoyaltyRefresh frm
    LoyaltyCustomerPicked frm, False
End Sub

Public Sub LoyaltyCancelRedeem(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstMoves.Value) Then
        ShowWarning "«Œ — Õ—ﬂ… «” »œ«· „‰ Õ—ﬂ«  «·⁄„Ì·."
        Exit Sub
    End If
    If Not AskYesNo("≈·€«¡ «·«” »œ«· ÊÕ–› ﬂÊ»Ê‰Âø  ⁄Êœ «·‰ﬁ«ÿ ·—’Ìœ «·⁄„Ì·.") Then Exit Sub
    msg = CancelRedemption(frm!lstMoves.Value)
    If Len(msg) > 0 Then ShowWarning msg
    LoyaltyRefresh frm
    LoyaltyCustomerPicked frm, False
End Sub

Public Sub LoyaltyNewCard(ByVal frm As Access.Form)
    Dim msg As String, code As String
    msg = CreateGiftCard(CCur(Nz(frm!txtCardAmount.Value, 0)), Nz(frm!txtHolder.Value, ""), CLng(Nz(frm!cboMethod.Value, 0)), _
                         "", code)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "»ÿ«ﬁ… «·ÂœÌ… " & code & " »ﬁÌ„… " & LoyMoney(frm!txtCardAmount.Value) & _
             ":  ı’—› »»Ì⁄ ¬Ã· ⁄·Ï ⁄„Ì·Â« ´" & code & "ª ›Ì ‰ﬁÿ… «·»Ì⁄."
    frm!txtCardAmount.Value = Null
    frm!txtHolder.Value = Null
    LoyaltyRefresh frm
End Sub

Public Sub LoyaltySaveSettings(ByVal frm As Access.Form)
    Dim msg As String, db As DAO.Database
    msg = LoyaltySettingsProblem(frm!txtEarnAmount.Value, frm!txtPointValue.Value, frm!txtMinRedeem.Value, _
                                 frm!txtCouponDays.Value)
    If Len(msg) = 0 Then
        If Len(Nz(frm!txtStartDate.Value, "")) > 0 And Not IsDate(frm!txtStartDate.Value) Then msg = "«ﬂ »  «—ÌŒ« ’ÕÌÕ«."
    End If
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    Set db = CurrentDb
    db.Execute "UPDATE Settings SET LoyaltyEnabled = " & IIf(Nz(frm!chkLoyaltyOn.Value, False), "True", "False") & _
               ", LoyaltyEarnAmount = " & Str$(CDbl(frm!txtEarnAmount.Value)) & _
               ", LoyaltyPointValue = " & Str$(CDbl(frm!txtPointValue.Value)) & _
               ", LoyaltyMinRedeem = " & CLng(frm!txtMinRedeem.Value) & _
               ", LoyaltyCouponDays = " & CLng(frm!txtCouponDays.Value) & " WHERE SettingID = 1", dbFailOnError + dbSeeChanges
    If IsDate(frm!txtStartDate.Value) Then
        db.Execute "UPDATE Settings SET LoyaltyStartDate = " & SqlDate(DateValue(frm!txtStartDate.Value)) & _
                   " WHERE SettingID = 1", dbFailOnError + dbSeeChanges
    Else
        db.Execute "UPDATE Settings SET LoyaltyStartDate = Null WHERE SettingID = 1", dbFailOnError + dbSeeChanges
    End If
    LogAction "LOYALTY_SETTINGS", "Settings", "1", Format$(frm!txtEarnAmount.Value, "0.00") & " / " & _
              Format$(frm!txtPointValue.Value, "0.0000")
    SyncLoyalty
    ShowInfo "Õı›Ÿ  ≈⁄œ«œ«  ‰ﬁ«ÿ «·Ê·«¡."
    LoyaltyRefresh frm
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckLoy(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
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

Public Function TestLoyalty() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim customer As Long, invoiceID As Long, code As String, methodID As Long, card As Long, moveID As Long
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    Debug.Print "=== TestLoyalty  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckLoy InvoicePoints(99.99, 0, 10) = 9 And InvoicePoints(250, 50, 10) = 20 And InvoicePoints(100, 100, 10) = 0, _
             "‰ﬁ«ÿ «·›« Ê—… = «·’ÕÌÕ „‰ («·’«›Ì / „»·€ «·‰ﬁÿ…)", passed, failed, Report
    CheckLoy InvoicePoints(57, 0, 2.5) = 22 And InvoicePoints(100, 0, 0) = 0, "„»·€ ‰ﬁÿ… ﬂ”—Ì √Ê ’›—", passed, failed, Report

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    CurrentDb.Execute "UPDATE Settings SET LoyaltyEnabled = True, LoyaltyEarnAmount = 10, LoyaltyPointValue = 0.1, " & _
                      "LoyaltyMinRedeem = 100, LoyaltyCouponDays = 30, LoyaltyStartDate = Null WHERE SettingID = 1", _
                      dbFailOnError + dbSeeChanges
    CurrentDb.Execute "INSERT INTO Customers (CustomerName, AllowCredit, CreditLimit, CurrentBalance, Notes) VALUES " & _
                      "('TEST ⁄„Ì· «·Ê·«¡', True, 0, 0, 'TEST')", dbFailOnError + dbSeeChanges
    customer = DbValue("SELECT CustomerID FROM Customers WHERE CustomerName = 'TEST ⁄„Ì· «·Ê·«¡'")
    CurrentDb.Execute "INSERT INTO SalesInvoices (InvoiceNumber, InvoiceDate, CustomerID, EmployeeID, PaymentType, " & _
                      "SubTotal, TaxableAmount, TotalAmount, PaidAmount, RemainingAmount) VALUES ('TEST-LOY-1', " & _
                      SqlDate(Date) & ", " & customer & ", " & CurrentUserID() & ", 'CASH', 2505, 2505, 2505, 2505, 0)", _
                      dbFailOnError + dbSeeChanges
    invoiceID = DbValue("SELECT SalesInvoiceID FROM SalesInvoices WHERE InvoiceNumber = 'TEST-LOY-1'")
    SyncLoyalty
    CheckLoy LoyaltyBalance(customer) = 250, "›« Ê—… 2505  ﬂ”» 250 ‰ﬁÿ…", passed, failed, Report
    CheckLoy SyncLoyalty() = 0, "«·„“«„‰… „—… À«‰Ì… ·«  ﬂ—— «·‰ﬁ«ÿ", passed, failed, Report
    CheckLoy Len(RedeemProblem(customer, 50)) > 0, "√ﬁ· „‰ Õœ «·«” »œ«· „—›Ê÷", passed, failed, Report
    CheckLoy Len(RedeemProblem(customer, 300)) > 0, "√ﬂÀ— „‰ «·—’Ìœ „—›Ê÷", passed, failed, Report
    msg = RedeemPoints(customer, 200, code)
    CheckLoy Len(msg) = 0 And Len(code) > 0 And Nz(DbValue("SELECT DiscountAmount FROM Coupons WHERE CouponCode = " & _
             SqlText(code)), 0) = 20 And LoyaltyBalance(customer) = 50, "«” »œ«· 200 ‰ﬁÿ… »ﬂÊ»Ê‰ 20 " & msg, _
             passed, failed, Report
    CheckLoy Len(AdjustProblem(customer, -60, "TEST")) > 0 And Len(AdjustProblem(customer, 10, "")) > 0, _
             "«· ⁄œÌ· ÌÕ «Ã ”»»« Ê·« Ì‰“· «·—’Ìœ  Õ  «·’›—", passed, failed, Report
    msg = AdjustPoints(customer, 15, "TEST")
    CheckLoy Len(msg) = 0 And LoyaltyBalance(customer) = 65, " ⁄œÌ· ÌœÊÌ +15 " & msg, passed, failed, Report
    moveID = Nz(DbValue("SELECT MoveID FROM LoyaltyMoves WHERE MoveType = 'REDEEM' AND CustomerID = " & customer), 0)
    msg = CancelRedemption(moveID)
    CheckLoy Len(msg) = 0 And LoyaltyBalance(customer) = 265 And IsNull(DbValue("SELECT CouponID FROM Coupons WHERE " & _
             "CouponCode = " & SqlText(code))), "≈·€«¡ «·«” »œ«· Ì⁄Ìœ «·‰ﬁ«ÿ ÊÌÕ–› «·ﬂÊ»Ê‰ " & msg, passed, failed, Report
    CurrentDb.Execute "INSERT INTO SalesReturns (ReturnNumber, ReturnDate, SalesInvoiceID, CustomerID, EmployeeID, Reason, " & _
                      "RefundType, SubTotal, TaxableAmount, TotalAmount) VALUES ('TEST-LOYR-1', " & SqlDate(Date) & ", " & _
                      invoiceID & ", " & customer & ", " & CurrentUserID() & ", 'TEST', 'CASH', 1000, 1000, 1000)", _
                      dbFailOnError + dbSeeChanges
    SyncLoyalty
    CheckLoy LoyaltyBalance(customer) = 165, "«·„— Ã⁄ (1000) Ì‰ﬁ’ ‰ﬁ«ÿ ›« Ê— Â ≈·Ï 150", passed, failed, Report

    methodID = Nz(DbValue("SELECT TOP 1 PaymentMethodID FROM PaymentMethods WHERE IsActive <> 0 ORDER BY SortOrder"), 1)
    CheckLoy Len(GiftCardProblem(0, methodID)) > 0, "»ÿ«ﬁ… »·« ﬁÌ„… „—›Ê÷…", passed, failed, Report
    msg = CreateGiftCard(300, "TEST ’«Õ» «·»ÿ«ﬁ…", methodID, "TEST", code)
    card = Nz(DbValue("SELECT CustomerID FROM GiftCards WHERE CardCode = " & SqlText(code)), 0)
    CheckLoy Len(msg) = 0 And card > 0 And Nz(DbValue("SELECT CurrentBalance FROM Customers WHERE CustomerID = " & card), 0) = -300 _
             And Nz(DbValue("SELECT CardBalance FROM GiftCardQuery WHERE CustomerID = " & card), 0) = 300, _
             "»ÿ«ﬁ… ÂœÌ… 300 = —’Ìœ œ«∆‰ ·⁄„Ì·Â« " & msg, passed, failed, Report
    CheckLoy LoyaltyExcluded(card) And Len(RedeemProblem(card, 100)) > 0, "⁄„Ì· «·»ÿ«ﬁ… ·« Ìﬂ”» ‰ﬁ«ÿ«", passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckLoy False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  ‰ﬁ«ÿ «·Ê·«¡ Ê»ÿ«ﬁ«  «·Âœ«Ì« ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestLoyalty"
        TestLoyalty = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, _
                "TestLoyalty"
    End If
End Function
