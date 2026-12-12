Attribute VB_Name = "modLandedCost"
'==============================================================================
' modLandedCost  -  Retail Store Management System
'
' Landed costs (docs/122, module 6 of docs/69). The same rules live in Python (tools/landed_cost_reference.py)
' and C# (RetailStore.Data/Services/LandedCostService.cs).
'   A document (LandedCosts, sequence LC-) is the invoice of a service supplier (the shipper, the clearing
'   agent, the customs) on one purchase invoice, in its currency (fx_fields): its charges (LandedCostCharges:
'   freight, customs, clearance, insurance, other) and an input VAT that is not a cost.
'   AllocateLandedCost spreads the charges over the lines of the purchase invoice whose product tracks stock,
'   by value (NetAmount) or by quantity (pieces = Quantity x UnitFactor): every line but the last gets its
'   share rounded to 2 decimals, the last one the rest (LandedCostLines).
'   PostLandedCost, line after line: on hand = the pieces in the warehouses where the product has a positive
'   quantity; the stock part = the share when on hand >= the pieces bought, 0 without stock, else share x
'   on hand / pieces; the new average = average + stock part / on hand (4 decimals), carried by two moves per
'   warehouse (type 15, reference LANDED_COST: out at the old average, in at the new one), so the value of the
'   moves stays the value of the stock. The rest of the share went with the pieces already sold: cost of sales.
'   The total (charges + VAT) is added to the balance of the service supplier.
'   Its entry (qryJournalLandedCost): the stock of each warehouse by its moves, 5100 the rest, 1500 the VAT,
'   2100 the total. UnpostLandedCost only while no product of it moved since (the last one first).
' Screen frmLandedCosts (button on frmPurchaseView), reports LANDED_COSTS and LANDED_COST_ITEMS.
'==============================================================================
Option Compare Database
Option Explicit

Public Const TT_LANDED_COST As Long = 15

'------------------------------------------------------------------------------
' The rules
'------------------------------------------------------------------------------
Public Function LandedStockPart(ByVal Share As Currency, ByVal Pieces As Currency, ByVal OnHand As Currency) As Currency
    ' The part of a share that stays on the stock still on hand; the rest goes to the cost of sales.
    If OnHand <= 0 Then
        LandedStockPart = 0
    ElseIf OnHand >= Pieces Then
        LandedStockPart = Share
    Else
        LandedStockPart = RoundMoney(CDec(Share) * CDec(OnHand) / CDec(Pieces), 2)
    End If
End Function

Public Function LandedNewAverage(ByVal AvgCost As Currency, ByVal Part As Currency, ByVal OnHand As Currency) As Currency
    If OnHand <= 0 Or Part = 0 Then
        LandedNewAverage = AvgCost
    Else
        LandedNewAverage = RoundMoney(CDec(AvgCost) + CDec(Part) / CDec(OnHand), 4)
    End If
End Function

Public Function LandedStatus(ByVal LandedCostID As Long) As String
    LandedStatus = Nz(DbValue("SELECT Status FROM LandedCosts WHERE LandedCostID = " & LandedCostID), "")
End Function

Private Function SupplierIsActive(ByVal SupplierID As Variant) As Boolean
    If IsNull(SupplierID) Then Exit Function
    If Not IsNumeric(SupplierID) Then Exit Function
    SupplierIsActive = Nz(DbValue("SELECT COUNT(*) FROM Suppliers WHERE IsActive <> 0 AND SupplierID = " & CLng(SupplierID)), 0) > 0
End Function

Private Function PurchaseExists(ByVal PurchaseInvoiceID As Variant) As Boolean
    If IsNull(PurchaseInvoiceID) Then Exit Function
    If Not IsNumeric(PurchaseInvoiceID) Then Exit Function
    PurchaseExists = Nz(DbValue("SELECT COUNT(*) FROM PurchaseInvoices WHERE PurchaseInvoiceID = " & CLng(PurchaseInvoiceID)), 0) > 0
End Function

Private Function AmountOf(ByVal Amount As Variant) As Currency
    If IsNull(Amount) Then Exit Function
    If Not IsNumeric(Amount) Then Exit Function
    AmountOf = CCur(Amount)
End Function

Private Function LandedRate(ByVal LandedCostID As Long) As Double
    LandedRate = Nz(DbValue("SELECT ExchangeRate FROM LandedCosts WHERE LandedCostID = " & LandedCostID), 1)
End Function

Private Function LandedForeignTax(ByVal LandedCostID As Long) As Currency
    ' The VAT in the currency of the document: its foreign total less the foreign charges.
    LandedForeignTax = Nz(DbValue("SELECT ForeignAmount FROM LandedCosts WHERE LandedCostID = " & LandedCostID), 0) - _
                       Nz(DbValue("SELECT Sum(ForeignAmount) FROM LandedCostCharges WHERE LandedCostID = " & LandedCostID), 0)
End Function

Private Sub LandedTotals(ByVal LandedCostID As Long, ByVal ForeignTax As Currency)
    Dim charges As Currency, foreignCharges As Currency
    charges = Nz(DbValue("SELECT Sum(Amount) FROM LandedCostCharges WHERE LandedCostID = " & LandedCostID), 0)
    foreignCharges = Nz(DbValue("SELECT Sum(ForeignAmount) FROM LandedCostCharges WHERE LandedCostID = " & LandedCostID), 0)
    CurrentDb.Execute "UPDATE LandedCosts SET ChargesAmount = " & Str$(CDbl(charges)) & ", TotalAmount = " & Str$(CDbl(charges)) & _
                      " + Tax, ForeignAmount = " & Str$(CDbl(foreignCharges + ForeignTax)) & " WHERE LandedCostID = " & LandedCostID, _
                      dbFailOnError + dbSeeChanges
End Sub

'------------------------------------------------------------------------------
' The document and its charges
'------------------------------------------------------------------------------
Public Function LandedHeaderProblem(ByVal PurchaseInvoiceID As Variant, ByVal SupplierID As Variant, ByVal Method As String, _
                                    ByVal CurrencyCode As Variant, ByVal Rate As Variant, ByVal ForeignTax As Variant) As String
    If Not HasPermission("LANDED_COSTS") Then
        LandedHeaderProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ…  ﬂ«·Ì› «·«” Ì—«œ."
    ElseIf Not PurchaseExists(PurchaseInvoiceID) Then
        LandedHeaderProblem = "«Œ — ›« Ê—… «·‘—«¡."
    ElseIf Not SupplierIsActive(SupplierID) Then
        LandedHeaderProblem = "«Œ — „Ê—œ «·Œœ„… («·‘«Õ‰ √Ê «·„Œ·¯’ √Ê «·Ã„«—ﬂ)."
    ElseIf Method <> "VALUE" And Method <> "QTY" Then
        LandedHeaderProblem = "«Œ — ÿ—Ìﬁ… «· Ê“Ì⁄: »«·ﬁÌ„… √Ê »«·ﬂ„Ì…."
    Else
        LandedHeaderProblem = CurrencyProblem(CurrencyCode, Rate)
        If Len(LandedHeaderProblem) = 0 And AmountOf(ForeignTax) < 0 Then LandedHeaderProblem = "«·÷—Ì»… ·«  ﬂÊ‰ ”«·»…."
    End If
End Function

Public Function SaveLandedCost(ByVal LandedCostID As Long, ByVal PurchaseInvoiceID As Variant, ByVal SupplierID As Variant, _
                               ByVal SupplierInvoiceNo As String, ByVal Method As String, ByVal CurrencyCode As Variant, _
                               ByVal Rate As Variant, ByVal ForeignTax As Variant, ByVal Notes As String, _
                               ByRef SavedID As Long) As String
    ' A new draft (LandedCostID = 0) or a draft changed; the charges are converted again at the rate.
    Dim rs As DAO.Recordset, r As Double, curCode As String
    SavedID = 0
    SaveLandedCost = LandedHeaderProblem(PurchaseInvoiceID, SupplierID, Method, CurrencyCode, Rate, ForeignTax)
    If Len(SaveLandedCost) = 0 And LandedCostID > 0 Then
        If LandedStatus(LandedCostID) <> "DRAFT" Then SaveLandedCost = "«·„” ‰œ €Ì— „ÊÃÊœ √Ê  „  —ÕÌ·Â."
    End If
    If Len(SaveLandedCost) > 0 Then Exit Function
    curCode = Trim$(Nz(CurrencyCode, ""))
    If IsBaseCurrency(curCode) Then
        r = 1
    Else
        r = CDbl(Rate)
    End If
    If LandedCostID = 0 Then
        Set rs = CurrentDb.OpenRecordset("LandedCosts", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
        rs.AddNew
        rs!CostNumber = NextNumber("LANDED_COST")
        rs!CostDate = Now
        rs!Status = "DRAFT"
        rs!ChargesAmount = 0
        rs!EmployeeID = CurrentUserID()
    Else
        Set rs = CurrentDb.OpenRecordset("SELECT * FROM LandedCosts WHERE LandedCostID = " & LandedCostID, dbOpenDynaset, _
                                         dbSeeChanges)
        rs.Edit
    End If
    rs!PurchaseInvoiceID = CLng(PurchaseInvoiceID)
    rs!SupplierID = CLng(SupplierID)
    rs!SupplierInvoiceNo = IIf(Len(Trim$(SupplierInvoiceNo)) = 0, Null, Left$(Trim$(SupplierInvoiceNo), 30))
    rs!Method = Method
    rs!CurrencyCode = curCode
    rs!ExchangeRate = r
    rs!Tax = ToBase(AmountOf(ForeignTax), r)
    rs!TotalAmount = rs!ChargesAmount + rs!Tax
    rs!Notes = IIf(Len(Trim$(Notes)) = 0, Null, Left$(Trim$(Notes), 255))
    rs.Update
    rs.Bookmark = rs.LastModified
    SavedID = rs!LandedCostID
    rs.Close
    CurrentDb.Execute "UPDATE LandedCostCharges SET Amount = Round(ForeignAmount * " & Str$(r) & ", 2) WHERE LandedCostID = " & _
                      SavedID, dbFailOnError + dbSeeChanges
    LandedTotals SavedID, AmountOf(ForeignTax)
    AllocateLandedCost SavedID
    If LandedCostID = 0 Then
        LogAction "LANDED_COST_NEW", "LandedCosts", CStr(SavedID)
    Else
        LogAction "LANDED_COST_EDIT", "LandedCosts", CStr(SavedID)
    End If
End Function

Public Function LandedChargeProblem(ByVal LandedCostID As Long, ByVal ChargeType As Variant, ByVal ForeignAmount As Variant) As String
    If Not HasPermission("LANDED_COSTS") Then
        LandedChargeProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ…  ﬂ«·Ì› «·«” Ì—«œ."
    ElseIf LandedStatus(LandedCostID) <> "DRAFT" Then
        LandedChargeProblem = "«·„” ‰œ €Ì— „ÊÃÊœ √Ê  „  —ÕÌ·Â."
    ElseIf InStr(1, "|FREIGHT|CUSTOMS|CLEARANCE|INSURANCE|OTHER|", "|" & Nz(ChargeType, "") & "|") = 0 Or Len(Nz(ChargeType, "")) = 0 Then
        LandedChargeProblem = "«Œ — ‰Ê⁄ «· ﬂ·›…."
    ElseIf AmountOf(ForeignAmount) <= 0 Then
        LandedChargeProblem = "«·„»·€ √ﬂ»— „‰ ’›—."
    End If
End Function

Public Function AddLandedCharge(ByVal LandedCostID As Long, ByVal ChargeType As Variant, ByVal Description As String, _
                                ByVal ForeignAmount As Variant) As String
    Dim ftax As Currency, amt As Currency
    AddLandedCharge = LandedChargeProblem(LandedCostID, ChargeType, ForeignAmount)
    If Len(AddLandedCharge) > 0 Then Exit Function
    ftax = LandedForeignTax(LandedCostID)
    amt = ToBase(AmountOf(ForeignAmount), LandedRate(LandedCostID))
    CurrentDb.Execute "INSERT INTO LandedCostCharges (LandedCostID, ChargeType, Description, ForeignAmount, Amount) VALUES (" & _
                      LandedCostID & ", " & SqlText(ChargeType) & ", " & IIf(Len(Trim$(Description)) = 0, "Null", _
                      SqlText(Left$(Trim$(Description), 100))) & ", " & Str$(CDbl(AmountOf(ForeignAmount))) & ", " & _
                      Str$(CDbl(amt)) & ")", dbFailOnError + dbSeeChanges
    LandedTotals LandedCostID, ftax
    AllocateLandedCost LandedCostID
End Function

Public Function RemoveLandedCharge(ByVal ChargeID As Long) As String
    Dim doc As Long, ftax As Currency
    doc = Nz(DbValue("SELECT LandedCostID FROM LandedCostCharges WHERE ChargeID = " & ChargeID), 0)
    If Not HasPermission("LANDED_COSTS") Then
        RemoveLandedCharge = "·Ì”  ·œÌﬂ ’·«ÕÌ…  ﬂ«·Ì› «·«” Ì—«œ."
    ElseIf LandedStatus(doc) <> "DRAFT" Then
        RemoveLandedCharge = "«·„” ‰œ €Ì— „ÊÃÊœ √Ê  „  —ÕÌ·Â."
    End If
    If Len(RemoveLandedCharge) > 0 Then Exit Function
    ftax = LandedForeignTax(doc)
    CurrentDb.Execute "DELETE FROM LandedCostCharges WHERE ChargeID = " & ChargeID, dbFailOnError + dbSeeChanges
    LandedTotals doc, ftax
    AllocateLandedCost doc
End Function

'------------------------------------------------------------------------------
' The share of each line of the purchase invoice
'------------------------------------------------------------------------------
Private Function LinesSql(ByVal LandedCostID As Long) As String
    LinesSql = "SELECT d.PurchaseDetailID, d.ProductID, d.Quantity * d.UnitFactor AS Pieces, d.NetAmount " & _
               "FROM (PurchaseInvoiceDetails AS d INNER JOIN Products AS p ON d.ProductID = p.ProductID) " & _
               "INNER JOIN LandedCosts AS l ON d.PurchaseInvoiceID = l.PurchaseInvoiceID WHERE l.LandedCostID = " & _
               LandedCostID & " AND p.TrackStock <> 0 ORDER BY d.LineNumber, d.PurchaseDetailID"
End Function

Public Function LandedAllocProblem(ByVal LandedCostID As Long) As String
    Dim n As Long, whole As Currency
    n = Nz(DbValue("SELECT Count(*) FROM (" & LinesSql(LandedCostID) & ")"), 0)
    If Nz(DbValue("SELECT Method FROM LandedCosts WHERE LandedCostID = " & LandedCostID), "VALUE") = "QTY" Then
        whole = Nz(DbValue("SELECT Sum(Pieces) FROM (" & LinesSql(LandedCostID) & ")"), 0)
    Else
        whole = Nz(DbValue("SELECT Sum(NetAmount) FROM (" & LinesSql(LandedCostID) & ")"), 0)
    End If
    If n = 0 Then
        LandedAllocProblem = "·«  ÊÃœ ›Ì ›« Ê—… «·‘—«¡ √’‰«›   «»⁄ «·„Œ“Ê‰."
    ElseIf whole <= 0 Then
        If Nz(DbValue("SELECT Method FROM LandedCosts WHERE LandedCostID = " & LandedCostID), "VALUE") = "QTY" Then
            LandedAllocProblem = "·«  ÊÃœ ›Ì ›« Ê—… «·‘—«¡ √’‰«›   «»⁄ «·„Œ“Ê‰."
        Else
            LandedAllocProblem = "ﬁÌ„… √’‰«› ›« Ê—… «·‘—«¡ ’›—: Ê“¯⁄ »«·ﬂ„Ì…."
        End If
    End If
End Function

Public Function AllocateLandedCost(ByVal LandedCostID As Long) As String
    ' The share of each line (a draft): every line but the last rounded to 2 decimals, the last one the rest.
    Dim db As DAO.Database, rs As DAO.Recordset, total As Currency, whole As Currency, given As Currency
    Dim n As Long, i As Long, byQty As Boolean, share As Currency, weight As Currency
    If LandedStatus(LandedCostID) <> "DRAFT" Then Exit Function
    Set db = CurrentDb
    db.Execute "DELETE FROM LandedCostLines WHERE LandedCostID = " & LandedCostID, dbFailOnError + dbSeeChanges
    AllocateLandedCost = LandedAllocProblem(LandedCostID)
    If Len(AllocateLandedCost) > 0 Then Exit Function
    byQty = (Nz(DbValue("SELECT Method FROM LandedCosts WHERE LandedCostID = " & LandedCostID), "VALUE") = "QTY")
    total = Nz(DbValue("SELECT ChargesAmount FROM LandedCosts WHERE LandedCostID = " & LandedCostID), 0)
    If byQty Then
        whole = Nz(DbValue("SELECT Sum(Pieces) FROM (" & LinesSql(LandedCostID) & ")"), 0)
    Else
        whole = Nz(DbValue("SELECT Sum(NetAmount) FROM (" & LinesSql(LandedCostID) & ")"), 0)
    End If
    n = Nz(DbValue("SELECT Count(*) FROM (" & LinesSql(LandedCostID) & ")"), 0)
    Set rs = db.OpenRecordset(LinesSql(LandedCostID), dbOpenSnapshot)
    Do Until rs.EOF
        i = i + 1
        If byQty Then
            weight = rs!Pieces
        Else
            weight = rs!NetAmount
        End If
        If i = n Then
            share = total - given
        Else
            share = RoundMoney(CDec(total) * CDec(weight) / CDec(whole), 2)
            given = given + share
        End If
        db.Execute "INSERT INTO LandedCostLines (LandedCostID, LineNumber, PurchaseDetailID, ProductID, Pieces, LineValue, " & _
                   "Allocated, OnHandQty, StockPart, CostPart, AvgBefore, AvgAfter) VALUES (" & LandedCostID & ", " & i & ", " & _
                   rs!PurchaseDetailID & ", " & rs!ProductID & ", " & Str$(CDbl(rs!Pieces)) & ", " & Str$(CDbl(rs!NetAmount)) & _
                   ", " & Str$(CDbl(share)) & ", 0, 0, 0, 0, 0)", dbFailOnError + dbSeeChanges
        rs.MoveNext
    Loop
    rs.Close
End Function

'------------------------------------------------------------------------------
' Posting, unposting, deleting
'------------------------------------------------------------------------------
Public Function LandedPostProblem(ByVal LandedCostID As Long) As String
    If Not HasPermission("LANDED_COSTS") Then
        LandedPostProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ…  ﬂ«·Ì› «·«” Ì—«œ."
    ElseIf LandedStatus(LandedCostID) <> "DRAFT" Then
        LandedPostProblem = "«·„” ‰œ €Ì— „ÊÃÊœ √Ê  „  —ÕÌ·Â."
    ElseIf Not SupplierIsActive(DbValue("SELECT SupplierID FROM LandedCosts WHERE LandedCostID = " & LandedCostID)) Then
        LandedPostProblem = "«Œ — „Ê—œ «·Œœ„… («·‘«Õ‰ √Ê «·„Œ·¯’ √Ê «·Ã„«—ﬂ)."
    ElseIf Nz(DbValue("SELECT Count(*) FROM LandedCostCharges WHERE LandedCostID = " & LandedCostID), 0) = 0 Then
        LandedPostProblem = "√÷›  ﬂ«·Ì› «·‘Õ‰ √Ê «·Ã„«—ﬂ √Ê «· Œ·Ì’ √Ê·«."
    Else
        LandedPostProblem = ClosedPeriodProblem(Date)
        If Len(LandedPostProblem) = 0 Then LandedPostProblem = LandedAllocProblem(LandedCostID)
    End If
End Function

Public Function PostLandedCost(ByVal LandedCostID As Long) As String
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, rs As DAO.Recordset, wh As DAO.Recordset
    Dim mv As DAO.Recordset, msg As String, docNo As String, purchaseNo As String, product As Long
    Dim avgCost As Currency, newAvg As Currency, part As Currency, onHand As Currency, moved As Currency
    Dim whIDs() As Long, whQtys() As Currency, k As Long, n As Long, curQty As Currency
    msg = LandedPostProblem(LandedCostID)
    If Len(msg) > 0 Then
        PostLandedCost = msg
        Exit Function
    End If
    docNo = DbValue("SELECT CostNumber FROM LandedCosts WHERE LandedCostID = " & LandedCostID)
    purchaseNo = Nz(DbValue("SELECT h.InvoiceNumber FROM PurchaseInvoices AS h INNER JOIN LandedCosts AS l ON " & _
                            "h.PurchaseInvoiceID = l.PurchaseInvoiceID WHERE l.LandedCostID = " & LandedCostID), "")
    On Error GoTo EH
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    msg = AllocateLandedCost(LandedCostID)
    If Len(msg) > 0 Then
        ws.Rollback
        inTrans = False
        PostLandedCost = msg
        Exit Function
    End If
    Set rs = db.OpenRecordset("SELECT * FROM LandedCostLines WHERE LandedCostID = " & LandedCostID & " ORDER BY LineNumber", _
                              dbOpenDynaset, dbSeeChanges)
    Do Until rs.EOF
        product = rs!ProductID
        avgCost = Nz(DbValue("SELECT AverageCost FROM Products WHERE ProductID = " & product), 0)
        curQty = Nz(DbValue("SELECT CurrentQuantity FROM Products WHERE ProductID = " & product), 0)
        n = 0
        onHand = 0
        Set wh = db.OpenRecordset("SELECT WarehouseID, Sum(Quantity) AS Qty FROM InventoryTransactions WHERE ProductID = " & _
                                  product & " GROUP BY WarehouseID HAVING Sum(Quantity) > 0 ORDER BY WarehouseID", dbOpenSnapshot)
        Do Until wh.EOF
            ReDim Preserve whIDs(0 To n)
            ReDim Preserve whQtys(0 To n)
            whIDs(n) = wh!WarehouseID
            whQtys(n) = wh!Qty
            onHand = onHand + wh!Qty
            n = n + 1
            wh.MoveNext
        Loop
        wh.Close
        part = LandedStockPart(rs!Allocated, rs!Pieces, onHand)
        newAvg = LandedNewAverage(avgCost, part, onHand)
        moved = 0
        If newAvg <> avgCost Then
            Set mv = db.OpenRecordset("InventoryTransactions", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
            For k = 0 To n - 1
                mv.AddNew
                mv!TransactionDate = Now
                mv!ProductID = product
                mv!TransactionTypeID = TT_LANDED_COST
                mv!Quantity = -whQtys(k)
                mv!UnitCost = avgCost
                mv!QuantityAfter = curQty
                mv!ReferenceType = "LANDED_COST"
                mv!ReferenceID = LandedCostID
                mv!ReferenceNumber = docNo
                mv!EmployeeID = CurrentUserID()
                mv!Notes = Left$(" ﬂ«·Ì› «” Ì—«œ ⁄·Ï " & purchaseNo, 255)
                mv!WarehouseID = whIDs(k)
                mv.Update
                mv.AddNew
                mv!TransactionDate = Now
                mv!ProductID = product
                mv!TransactionTypeID = TT_LANDED_COST
                mv!Quantity = whQtys(k)
                mv!UnitCost = newAvg
                mv!QuantityAfter = curQty
                mv!ReferenceType = "LANDED_COST"
                mv!ReferenceID = LandedCostID
                mv!ReferenceNumber = docNo
                mv!EmployeeID = CurrentUserID()
                mv!Notes = Left$(" ﬂ«·Ì› «” Ì—«œ ⁄·Ï " & purchaseNo, 255)
                mv!WarehouseID = whIDs(k)
                mv.Update
                moved = moved + whQtys(k) * (newAvg - avgCost)
            Next k
            mv.Close
            db.Execute "UPDATE Products SET AverageCost = " & Str$(CDbl(newAvg)) & ", UpdatedAt = " & SqlNow() & _
                       " WHERE ProductID = " & product, dbFailOnError + dbSeeChanges
        End If
        moved = RoundMoney(moved, 2)
        rs.Edit
        rs!OnHandQty = onHand
        rs!AvgBefore = avgCost
        rs!AvgAfter = newAvg
        rs!StockPart = moved
        rs!CostPart = rs!Allocated - moved
        rs.Update
        rs.MoveNext
    Loop
    rs.Close
    AdjustBalance db, "Suppliers", "SupplierID", DbValue("SELECT SupplierID FROM LandedCosts WHERE LandedCostID = " & LandedCostID), _
                  Nz(DbValue("SELECT TotalAmount FROM LandedCosts WHERE LandedCostID = " & LandedCostID), 0)
    db.Execute "UPDATE LandedCosts SET Status = 'POSTED', CostDate = " & SqlNow() & ", PostedAt = " & SqlNow() & _
               " WHERE LandedCostID = " & LandedCostID, dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    LogAction "LANDED_COST_POST", "LandedCosts", docNo, purchaseNo
    Exit Function
EH:
    PostLandedCost = " ⁄–—  —ÕÌ·  ﬂ«·Ì› «·«” Ì—«œ: " & Err.Description & " (" & Err.Number & ")"
    If inTrans Then ws.Rollback
End Function

Public Function LandedMovedProduct(ByVal LandedCostID As Long) As String
    ' The name of a product of the document that moved (or whose average changed) since it was posted; "" = none.
    Dim rs As DAO.Recordset, lastMove As Long
    Set rs = CurrentDb.OpenRecordset("SELECT x.ProductID, x.AvgBefore, x.AvgAfter FROM LandedCostLines AS x WHERE x.LandedCostID = " & _
                                     LandedCostID & " ORDER BY x.LineNumber DESC", dbOpenSnapshot)
    Do Until rs.EOF
        If rs!AvgAfter <> rs!AvgBefore Then
            lastMove = Nz(DbValue("SELECT Max(TransactionID) FROM InventoryTransactions WHERE ReferenceType = 'LANDED_COST' AND " & _
                                  "ReferenceID = " & LandedCostID & " AND ProductID = " & rs!ProductID), 0)
            If Nz(DbValue("SELECT Count(*) FROM InventoryTransactions WHERE ProductID = " & rs!ProductID & _
                          " AND TransactionID > " & lastMove), 0) > 0 Or _
               Nz(DbValue("SELECT AverageCost FROM Products WHERE ProductID = " & rs!ProductID), 0) <> _
               Nz(DbValue("SELECT TOP 1 AvgAfter FROM LandedCostLines WHERE LandedCostID = " & LandedCostID & " AND ProductID = " & _
                          rs!ProductID & " ORDER BY LineNumber DESC"), 0) Then
                LandedMovedProduct = Nz(DbValue("SELECT ProductName FROM Products WHERE ProductID = " & rs!ProductID), "")
                Exit Do
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
End Function

Public Function LandedUnpostProblem(ByVal LandedCostID As Long) As String
    Dim prodName As String
    If Not HasPermission("LANDED_COSTS") Then
        LandedUnpostProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ…  ﬂ«·Ì› «·«” Ì—«œ."
    ElseIf LandedStatus(LandedCostID) <> "POSTED" Then
        LandedUnpostProblem = "«·„” ‰œ ·Ì” „ı—ÕÛ¯·«."
    Else
        LandedUnpostProblem = ClosedPeriodProblem(DbValue("SELECT CostDate FROM LandedCosts WHERE LandedCostID = " & LandedCostID))
        If Len(LandedUnpostProblem) = 0 Then
            prodName = LandedMovedProduct(LandedCostID)
            If Len(prodName) > 0 Then
                LandedUnpostProblem = " Õ—¯ﬂ «·’‰› " & prodName & " »⁄œ  —ÕÌ·  ﬂ«·Ì› «·«” Ì—«œ ⁄·ÌÂ° ›·« Ìı·€Ï  —ÕÌ·Â«."
            End If
        End If
    End If
End Function

Public Function UnpostLandedCost(ByVal LandedCostID As Long) As String
    ' The averages go back (the last line first), the moves are deleted, the supplier balance goes back; a draft again.
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, rs As DAO.Recordset, before As Collection
    UnpostLandedCost = LandedUnpostProblem(LandedCostID)
    If Len(UnpostLandedCost) > 0 Then Exit Function
    On Error GoTo EH
    Set before = AuditSnapshot("LandedCosts", "LandedCostID", LandedCostID)
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    Set rs = db.OpenRecordset("SELECT ProductID, AvgBefore, AvgAfter FROM LandedCostLines WHERE LandedCostID = " & LandedCostID & _
                              " ORDER BY LineNumber DESC", dbOpenSnapshot)
    Do Until rs.EOF
        If rs!AvgAfter <> rs!AvgBefore Then
            db.Execute "UPDATE Products SET AverageCost = " & Str$(CDbl(rs!AvgBefore)) & ", UpdatedAt = " & SqlNow() & _
                       " WHERE ProductID = " & rs!ProductID, dbFailOnError + dbSeeChanges
        End If
        rs.MoveNext
    Loop
    rs.Close
    db.Execute "DELETE FROM InventoryTransactions WHERE ReferenceType = 'LANDED_COST' AND ReferenceID = " & LandedCostID, _
               dbFailOnError + dbSeeChanges
    AdjustBalance db, "Suppliers", "SupplierID", DbValue("SELECT SupplierID FROM LandedCosts WHERE LandedCostID = " & LandedCostID), _
                  -Nz(DbValue("SELECT TotalAmount FROM LandedCosts WHERE LandedCostID = " & LandedCostID), 0)
    db.Execute "UPDATE LandedCosts SET Status = 'DRAFT', PostedAt = Null WHERE LandedCostID = " & LandedCostID, _
               dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    AuditEdited "LANDED_COST_UNPOST", "LandedCosts", "LandedCostID", LandedCostID, before
    AllocateLandedCost LandedCostID
    Exit Function
EH:
    UnpostLandedCost = " ⁄–— ≈·€«¡ «· —ÕÌ·: " & Err.Description & " (" & Err.Number & ")"
    If inTrans Then ws.Rollback
End Function

Public Function DeleteLandedCost(ByVal LandedCostID As Long) As String
    Dim auditBefore As Collection
    If Not HasPermission("LANDED_COSTS") Then
        DeleteLandedCost = "·Ì”  ·œÌﬂ ’·«ÕÌ…  ﬂ«·Ì› «·«” Ì—«œ."
    ElseIf LandedStatus(LandedCostID) <> "DRAFT" Then
        DeleteLandedCost = "ÌıÕ–› «·„” ‰œ €Ì— «·„—ÕÛ¯· ›ﬁÿ. √·€ˆ  —ÕÌ·Â √Ê·«."
    End If
    If Len(DeleteLandedCost) > 0 Then Exit Function
    Set auditBefore = AuditSnapshot("LandedCosts", "LandedCostID", LandedCostID)
    CurrentDb.Execute "DELETE FROM LandedCostLines WHERE LandedCostID = " & LandedCostID, dbFailOnError + dbSeeChanges
    CurrentDb.Execute "DELETE FROM LandedCostCharges WHERE LandedCostID = " & LandedCostID, dbFailOnError + dbSeeChanges
    CurrentDb.Execute "DELETE FROM LandedCosts WHERE LandedCostID = " & LandedCostID, dbFailOnError + dbSeeChanges
    AuditDeleted "LANDED_COST_DELETE", "LandedCosts", LandedCostID, auditBefore
End Function

'------------------------------------------------------------------------------
' Screen frmLandedCosts (OpenArgs = "P" + a purchase invoice id)
'------------------------------------------------------------------------------
Public Sub LandedLoad(ByVal frm As Access.Form)
    Dim args As String, doc As Long
    Calendar = vbCalGreg
    frm!cboSupplier.RowSource = Tr("SELECT s.SupplierID, s.SupplierName FROM [@Suppliers] AS s WHERE s.IsActive <> 0 " & _
                                   "ORDER BY s.SupplierName")
    LandedRefreshList frm
    LandedNew frm
    args = Nz(frm.OpenArgs, "")
    If Left$(args, 1) = "P" And IsNumeric(Mid$(args, 2)) Then
        frm!cboPurchase.Value = CLng(Mid$(args, 2))
        doc = Nz(DbValue("SELECT Max(LandedCostID) FROM LandedCosts WHERE PurchaseInvoiceID = " & CLng(Mid$(args, 2))), 0)
        If doc > 0 Then
            frm!lstDocs.Value = doc
            LandedShow frm
        End If
    End If
End Sub

Public Sub LandedRefreshList(ByVal frm As Access.Form)
    frm!lstDocs.RowSource = Tr("SELECT LandedCostID, CostNumber AS [—ﬁ„ «·„” ‰œ], Format(CostDate, 'yyyy/mm/dd') AS [ «—ÌŒ «·„” ‰œ], " & _
        "PurchaseNumber AS [›« Ê—… «·‘—«¡], SupplierName AS [„Ê—œ «·Œœ„…], StatusName AS [Õ«·… «·„” ‰œ], " & _
        "ChargesAmount AS [«· ﬂ«·Ì› «·„Ê“⁄…], TotalAmount AS [«·„” Õﬁ ··„Ê—œ] FROM LandedCostListQuery ORDER BY LandedCostID DESC")
End Sub

Public Sub LandedNew(ByVal frm As Access.Form)
    frm!lstDocs.Value = Null
    frm!cboSupplier.Value = Null
    frm!txtSupplierInv.Value = Null
    frm!cboMethod.Value = "VALUE"
    frm!cboCurrency.Value = BaseCurrency()
    CurrencyPicked frm
    frm!txtTax.Value = 0
    frm!txtNotes.Value = Null
    LandedRefreshDetail frm
End Sub

Private Sub LandedRefreshDetail(ByVal frm As Access.Form)
    Dim doc As Long, info As String
    doc = Nz(frm!lstDocs.Value, 0)
    frm!lstCharges.RowSource = Tr("SELECT ChargeID, ChargeTypeName AS [‰Ê⁄ «· ﬂ·›…], Description AS [»Ì«‰ «· ﬂ·›…], " & _
        "ForeignAmount AS [«·„»·€ »⁄„·… «·„” ‰œ] FROM LandedCostChargeQuery WHERE LandedCostID = " & doc & " ORDER BY ChargeID")
    frm!lstLines.RowSource = Tr("SELECT LineID, ProductName AS [«·’‰›], Pieces AS [«·ﬁÿ⁄ «·„‘ —«…], Allocated AS [«·‰’Ì»], " & _
        "PerPiece AS [··ﬁÿ⁄…], OnHandQty AS [«·—’Ìœ], AvgBefore AS [«·„ Ê”ÿ ﬁ»·], AvgAfter AS [«·„ Ê”ÿ »⁄œ] " & _
        "FROM LandedCostLineQuery WHERE LandedCostID = " & doc & " ORDER BY LineNumber")
    If doc = 0 Then
        info = "„” ‰œ ÃœÌœ: «Œ — ›« Ê—… «·‘—«¡ Ê„Ê—œ «·Œœ„… À„ «Õ›Ÿ «·„”Êœ… Ê√÷› «· ﬂ«·Ì›"
    Else
        info = Nz(DbValue("SELECT CostNumber FROM LandedCosts WHERE LandedCostID = " & doc), "") & "   " & _
               Nz(DbValue("SELECT StatusName FROM LandedCostListQuery WHERE LandedCostID = " & doc), "") & "   «· ﬂ«·Ì› " & _
               Format$(Nz(DbValue("SELECT ChargesAmount FROM LandedCosts WHERE LandedCostID = " & doc), 0), "#,##0.00") & _
               "   «·≈Ã„«·Ì " & Format$(Nz(DbValue("SELECT TotalAmount FROM LandedCosts WHERE LandedCostID = " & doc), 0), "#,##0.00") & _
               " " & CurrencyWord()
    End If
    frm!lblDocInfo.Caption = Tr(info)
End Sub

Public Sub LandedShow(ByVal frm As Access.Form)
    Dim doc As Long, rs As DAO.Recordset
    doc = Nz(frm!lstDocs.Value, 0)
    If doc = 0 Then
        LandedRefreshDetail frm
        Exit Sub
    End If
    If LandedStatus(doc) = "DRAFT" Then AllocateLandedCost doc
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM LandedCosts WHERE LandedCostID = " & doc, dbOpenSnapshot)
    If Not rs.EOF Then
        frm!cboPurchase.Value = rs!PurchaseInvoiceID
        frm!cboSupplier.Value = rs!SupplierID
        frm!txtSupplierInv.Value = rs!SupplierInvoiceNo
        frm!cboMethod.Value = rs!Method
        frm!cboCurrency.Value = Nz(rs!CurrencyCode, BaseCurrency())
        frm!txtRate.Value = rs!ExchangeRate
        frm!txtTax.Value = LandedForeignTax(doc)
        frm!txtNotes.Value = rs!Notes
    End If
    rs.Close
    LandedRefreshDetail frm
End Sub

Public Sub LandedSave(ByVal frm As Access.Form)
    Dim msg As String, id As Long
    msg = SaveLandedCost(Nz(frm!lstDocs.Value, 0), frm!cboPurchase.Value, frm!cboSupplier.Value, Nz(frm!txtSupplierInv.Value, ""), _
                         Nz(frm!cboMethod.Value, ""), frm!cboCurrency.Value, frm!txtRate.Value, Nz(frm!txtTax.Value, 0), _
                         Nz(frm!txtNotes.Value, ""), id)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    LandedRefreshList frm
    frm!lstDocs.Value = id
    LandedShow frm
End Sub

Public Sub LandedAddCharge(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstDocs.Value) Then
        ShowWarning "«Õ›Ÿ «·„”Êœ… √Ê·«."
        Exit Sub
    End If
    msg = AddLandedCharge(frm!lstDocs.Value, frm!cboChargeType.Value, Nz(frm!txtChargeDesc.Value, ""), frm!txtChargeAmount.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    frm!txtChargeDesc.Value = Null
    frm!txtChargeAmount.Value = Null
    LandedAfterChange frm
End Sub

Public Sub LandedRemoveCharge(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstCharges.Value) Then
        ShowWarning "«Œ — »‰œ« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    msg = RemoveLandedCharge(frm!lstCharges.Value)
    If Len(msg) > 0 Then ShowWarning msg
    LandedAfterChange frm
End Sub

Private Sub LandedAfterChange(ByVal frm As Access.Form)
    Dim doc As Long
    doc = Nz(frm!lstDocs.Value, 0)
    LandedRefreshList frm
    If doc > 0 Then frm!lstDocs.Value = doc
    LandedShow frm
End Sub

Public Sub LandedPost(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstDocs.Value) Then
        ShowWarning "«Œ — „” ‰œ« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo(" —ÕÌ·  ﬂ«·Ì› «·«” Ì—«œ Ê Õ„Ì·Â« ⁄·Ï  ﬂ·›… √’‰«› ›« Ê—… «·‘—«¡ø") Then Exit Sub
    msg = PostLandedCost(frm!lstDocs.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    SyncJournal
    ShowInfo "—ıÕˆ¯·   ﬂ«·Ì› «·«” Ì—«œ ÊÊı“ˆ¯⁄  ⁄·Ï «·√’‰«›."
    LandedAfterChange frm
End Sub

Public Sub LandedUnpost(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstDocs.Value) Then
        ShowWarning "«Œ — „” ‰œ« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("≈·€«¡  —ÕÌ·  ﬂ«·Ì› «·«” Ì—«œ Ê≈—Ã«⁄ „ Ê”ÿ «· ﬂ·›…ø") Then Exit Sub
    msg = UnpostLandedCost(frm!lstDocs.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    SyncJournal
    LandedAfterChange frm
End Sub

Public Sub LandedDelete(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstDocs.Value) Then
        ShowWarning "«Œ — „” ‰œ« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("Õ–› „”Êœ…  ﬂ«·Ì› «·«” Ì—«œ «·„Œ «—…ø") Then Exit Sub
    msg = DeleteLandedCost(frm!lstDocs.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    LandedRefreshList frm
    LandedNew frm
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckLc(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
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

Public Function TestLandedCost() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim product As Long, supplier As Long, invoiceID As Long, doc As Long, balance0 As Currency
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    Debug.Print "=== TestLandedCost  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckLc LandedStockPart(40, 20, 10) = 20 And LandedStockPart(40, 20, 25) = 40 And LandedStockPart(40, 20, 0) = 0, _
            "‰’Ì» «·„Œ“Ê‰: ﬂ·Â √Ê »‰”»… «·—’Ìœ √Ê ·« ‘Ì¡", passed, failed, Report
    CheckLc LandedNewAverage(5, 20, 10) = 7 And LandedNewAverage(5, 0, 10) = 5, "«·„ Ê”ÿ «·ÃœÌœ", passed, failed, Report

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    CurrentDb.Execute "INSERT INTO Products (ProductCode, Barcode, ProductName, CategoryID, UnitID, SellingPrice, " & _
                      "PurchasePrice, CurrentQuantity, AverageCost) VALUES ('TEST-LC-P', 'TEST-LC-1', 'TEST ’‰› „” Ê—œ', " & _
                      Nz(DbValue("SELECT Min(CategoryID) FROM Categories"), 1) & ", " & Nz(DbValue("SELECT Min(UnitID) FROM Units"), 1) & _
                      ", 10, 5, 10, 5)", dbFailOnError + dbSeeChanges
    product = DbValue("SELECT ProductID FROM Products WHERE ProductCode = 'TEST-LC-P'")
    CurrentDb.Execute "INSERT INTO InventoryTransactions (TransactionDate, ProductID, TransactionTypeID, Quantity, UnitCost, " & _
                      "QuantityAfter, ReferenceType, WarehouseID) VALUES (" & SqlNow() & ", " & product & ", 5, 10, 5, 10, 'MANUAL', 1)", _
                      dbFailOnError + dbSeeChanges
    CurrentDb.Execute "INSERT INTO Suppliers (SupplierName, CurrentBalance, IsActive) VALUES ('TEST ‘«Õ‰', 0, True)", _
                      dbFailOnError + dbSeeChanges
    supplier = DbValue("SELECT SupplierID FROM Suppliers WHERE SupplierName = 'TEST ‘«Õ‰'")
    CurrentDb.Execute "INSERT INTO PurchaseInvoices (InvoiceNumber, InvoiceDate, SupplierID, EmployeeID, PaymentType, SubTotal, " & _
                      "TaxableAmount, TotalAmount, PaidAmount, RemainingAmount, WarehouseID) VALUES ('TEST-LC-1', " & SqlNow() & _
                      ", " & supplier & ", " & CurrentUserID() & ", 'CREDIT', 100, 100, 100, 0, 100, 1)", dbFailOnError + dbSeeChanges
    invoiceID = DbValue("SELECT PurchaseInvoiceID FROM PurchaseInvoices WHERE InvoiceNumber = 'TEST-LC-1'")
    CurrentDb.Execute "INSERT INTO PurchaseInvoiceDetails (PurchaseInvoiceID, LineNumber, ProductID, Quantity, UnitCost, Discount, " & _
                      "NetAmount, VATRate, Tax, LineTotal, UnitFactor) VALUES (" & invoiceID & ", 1, " & product & _
                      ", 20, 5, 0, 100, 0, 0, 100, 1)", dbFailOnError + dbSeeChanges
    CheckLc Len(LandedHeaderProblem(Null, supplier, "VALUE", BaseCurrency(), 1, 0)) > 0 And _
            Len(LandedHeaderProblem(invoiceID, supplier, "X", BaseCurrency(), 1, 0)) > 0, "›« Ê—… «·‘—«¡ Ê«·ÿ—Ìﬁ… „ÿ·Ê» «‰", _
            passed, failed, Report
    msg = SaveLandedCost(0, invoiceID, supplier, "F-1", "VALUE", BaseCurrency(), 1, 6, "TEST", doc)
    CheckLc Len(msg) = 0 And doc > 0, "„”Êœ…  ﬂ«·Ì› " & msg, passed, failed, Report
    CheckLc Len(LandedPostProblem(doc)) > 0, "·«  —ÕÌ· »·«  ﬂ«·Ì›", passed, failed, Report
    CheckLc Len(AddLandedCharge(doc, "FREIGHT", "TEST", 0)) > 0, "«·„»·€ √ﬂ»— „‰ ’›—", passed, failed, Report
    msg = AddLandedCharge(doc, "FREIGHT", "TEST ‘Õ‰", 40)
    CheckLc Len(msg) = 0 And Nz(DbValue("SELECT TotalAmount FROM LandedCosts WHERE LandedCostID = " & doc), 0) = 46, _
            "≈÷«›… «·‘Õ‰ Ê«·≈Ã„«·Ì „⁄ «·÷—Ì»… " & msg, passed, failed, Report
    balance0 = DbValue("SELECT CurrentBalance FROM Suppliers WHERE SupplierID = " & supplier)
    msg = PostLandedCost(doc)
    CheckLc Len(msg) = 0 And LandedStatus(doc) = "POSTED", "«· —ÕÌ· " & msg, passed, failed, Report
    CheckLc Nz(DbValue("SELECT AverageCost FROM Products WHERE ProductID = " & product), 0) = 7, _
            "‰’› «· ﬂ·›… ⁄·Ï «·—’Ìœ: «·„ Ê”ÿ „‰ 5 ≈·Ï 7", passed, failed, Report
    CheckLc Nz(DbValue("SELECT CostPart FROM LandedCostLines WHERE LandedCostID = " & doc), 0) = 20, _
            "‰’Ì» «·ﬁÿ⁄ «·„»Ì⁄… ⁄·Ï  ﬂ·›… «·„»Ì⁄« ", passed, failed, Report
    CheckLc Nz(DbValue("SELECT Sum(Quantity * UnitCost) FROM InventoryTransactions WHERE ProductID = " & product), 0) = 70, _
            "ﬁÌ„… Õ—ﬂ«  «·’‰› = «·—’Ìœ »«·„ Ê”ÿ «·ÃœÌœ", passed, failed, Report
    CheckLc DbValue("SELECT CurrentBalance FROM Suppliers WHERE SupplierID = " & supplier) = balance0 + 46, _
            "«·≈Ã„«·Ì ⁄·Ï —’Ìœ „Ê—œ «·Œœ„…", passed, failed, Report
    CheckLc Len(DeleteLandedCost(doc)) > 0, "«·„—ÕÛ¯· ·« ÌıÕ–›", passed, failed, Report
    msg = UnpostLandedCost(doc)
    CheckLc Len(msg) = 0 And Nz(DbValue("SELECT AverageCost FROM Products WHERE ProductID = " & product), 0) = 5 And _
            DbValue("SELECT CurrentBalance FROM Suppliers WHERE SupplierID = " & supplier) = balance0 And _
            Nz(DbValue("SELECT Count(*) FROM InventoryTransactions WHERE ReferenceType = 'LANDED_COST' AND ReferenceID = " & doc), 0) = 0, _
            "≈·€«¡ «· —ÕÌ· Ì—Ã⁄ «·„ Ê”ÿ Ê«·—’Ìœ " & msg, passed, failed, Report
    msg = DeleteLandedCost(doc)
    CheckLc Len(msg) = 0 And LandedStatus(doc) = "", "Õ–› «·„”Êœ… " & msg, passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckLc False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«   ﬂ«·Ì› «·«” Ì—«œ ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestLandedCost"
        TestLandedCost = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, "TestLandedCost"
    End If
End Function
