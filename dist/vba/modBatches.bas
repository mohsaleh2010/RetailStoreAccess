Attribute VB_Name = "modBatches"
'==============================================================================
' modBatches  -  Retail Store Management System
'
' Batches and expiry dates (docs/121, module 5 of docs/69). The same rules live in Python
' (tools/batch_reference.py) and C# (RetailStore.Data/Services/BatchService.cs).
'   A product marked Products.HasExpiry has batches (ProductBatches) in each warehouse: a batch number, an
'   expiry date, an optional production date and the day it was received (the date of the purchase invoice when
'   one is chosen, else today). The quantity of a batch is the sum of its moves (BatchMoves):
'     RECEIVE   +  a receipt (ReceiveBatch); the same number again in the warehouse adds to it (same expiry only)
'     SALE      -  written by SyncBatches after the sale, never by the sale posting: each sales line of a tracked
'                  product takes its pieces (Quantity x UnitFactor) from the batches of the warehouse of the invoice
'                  received on or before its day and not expired on it, the first expiry first (FEFO)
'     RETURN    +  a sales return line put back in stock goes back to the batches its sale line took from,
'                  the latest expiry first (SyncBatches)
'     WRITE_OFF -  a stock issue voucher to the waste party (modStockDocs, journal STOCK_ISSUE) for a batch, or for
'                  every expired batch of a warehouse
'     ADJUST    +- with a reason, never below zero
'     TRANSFER  -  then +, to the same batch number in another warehouse (after a stock transfer)
'   SyncBatches runs when the screen opens, before each operation that reads a quantity and before the batch reports.
'   The pieces a sale could not take from a batch stay in BatchesMissingQuery until one is recorded.
'==============================================================================
Option Compare Database
Option Explicit

Private Const BATCHES_FORM As String = "frmBatches"

'------------------------------------------------------------------------------
' The rules
'------------------------------------------------------------------------------
Public Function BatchDaysLeft(ByVal ExpiryDate As Date, ByVal OnDate As Date) As Long
    BatchDaysLeft = DateDiff("d", DateValue(OnDate), DateValue(ExpiryDate))
End Function

Public Function BatchExpiryState(ByVal Remaining As Currency, ByVal ExpiryDate As Date, ByVal OnDate As Date, _
                                 ByVal AlertDays As Long) As String
    ' EMPTY, EXPIRED (the day after its expiry), NEAR (within the alert days of the product) or OK.
    Dim daysLeft As Long
    If Remaining <= 0 Then
        BatchExpiryState = "EMPTY"
        Exit Function
    End If
    daysLeft = BatchDaysLeft(ExpiryDate, OnDate)
    If daysLeft < 0 Then
        BatchExpiryState = "EXPIRED"
    ElseIf daysLeft <= AlertDays Then
        BatchExpiryState = "NEAR"
    Else
        BatchExpiryState = "OK"
    End If
End Function

Public Function BatchRemaining(ByVal BatchID As Long) As Currency
    BatchRemaining = Nz(DbValue("SELECT Sum(Quantity) FROM BatchMoves WHERE BatchID = " & BatchID), 0)
End Function

Public Function BatchQtyText(ByVal Qty As Currency) As String
    BatchQtyText = Trim$(Str$(CDbl(Qty)))
End Function

Public Function BatchOverText(ByVal Remaining As Currency) As String
    BatchOverText = "«·ﬂ„Ì… √ﬂ»— „‰ —’Ìœ «· ‘€Ì·… (" & BatchQtyText(Remaining) & ")."
End Function

Public Function BatchIDOf(ByVal ProductID As Long, ByVal WarehouseID As Long, ByVal BatchNo As String) As Long
    BatchIDOf = Nz(DbValue("SELECT BatchID FROM ProductBatches WHERE ProductID = " & ProductID & " AND WarehouseID = " & _
                           WarehouseID & " AND BatchNo = " & SqlText(Trim$(BatchNo))), 0)
End Function

Public Function WastePartyID() As Long
    ' The waste party of the stock vouchers (StockParties type WASTE) that a write-off issues to.
    WastePartyID = Nz(DbValue("SELECT Min(StockPartyID) FROM StockParties WHERE PartyType = 'WASTE' AND IsActive <> 0"), 0)
End Function

Private Function BatchActionProblem(ByVal Action As String) As String
    If CanScreenAction(BATCHES_FORM, Action, True) Then Exit Function
    Select Case Action
        Case "DELETE"
            BatchActionProblem = "·«  „·ﬂ ’·«ÕÌ… «·Õ–› ›Ì ‘«‘… «· ‘€Ì·« ."
        Case "EDIT"
            BatchActionProblem = "·«  „·ﬂ ’·«ÕÌ… «· ⁄œÌ· ›Ì ‘«‘… «· ‘€Ì·« ."
        Case Else
            BatchActionProblem = "·«  „·ﬂ ’·«ÕÌ… «·≈÷«›… ›Ì ‘«‘… «· ‘€Ì·« ."
    End Select
End Function

Private Function BatchExists(ByVal BatchID As Long) As Boolean
    BatchExists = Not IsNull(DbValue("SELECT BatchID FROM ProductBatches WHERE BatchID = " & BatchID))
End Function

Private Function QtyOf(ByVal Qty As Variant) As Currency
    ' A quantity typed: 0 when it is not a number.
    If IsNull(Qty) Then Exit Function
    If Not IsNumeric(Qty) Then Exit Function
    QtyOf = CCur(Qty)
End Function

'------------------------------------------------------------------------------
' The settings of a product
'------------------------------------------------------------------------------
Public Function BatchSettingsProblem(ByVal ProductID As Long, ByVal AlertDays As Variant) As String
    BatchSettingsProblem = BatchActionProblem("EDIT")
    If Len(BatchSettingsProblem) > 0 Then Exit Function
    If ProductID <= 0 Then
        BatchSettingsProblem = "«Œ — «·’‰›."
    ElseIf Not IsNumeric(Nz(AlertDays, 0)) Then
        BatchSettingsProblem = "√Ì«„ «· ‰»ÌÂ ·«  ﬂÊ‰ ”«·»…"
    ElseIf Nz(AlertDays, 0) < 0 Or Nz(AlertDays, 0) <> Int(Nz(AlertDays, 0)) Then
        BatchSettingsProblem = "√Ì«„ «· ‰»ÌÂ ·«  ﬂÊ‰ ”«·»…"
    End If
End Function

Public Function SaveBatchSettings(ByVal ProductID As Long, ByVal HasExpiry As Boolean, ByVal AlertDays As Variant) As String
    Dim auditBefore As Collection, flag As String
    SaveBatchSettings = BatchSettingsProblem(ProductID, AlertDays)
    If Len(SaveBatchSettings) > 0 Then Exit Function
    On Error GoTo EH
    flag = "False"
    If HasExpiry Then flag = "True"
    Set auditBefore = AuditSnapshot("Products", "ProductID", ProductID)
    CurrentDb.Execute "UPDATE Products SET HasExpiry = " & flag & ", ExpiryAlertDays = " & CLng(Nz(AlertDays, 0)) & _
                      " WHERE ProductID = " & ProductID, dbFailOnError + dbSeeChanges
    AuditEdited "EDIT", "Products", "ProductID", ProductID, auditBefore
    Exit Function
EH:
    SaveBatchSettings = " ⁄–¯— Õ›Ÿ ≈⁄œ«œ«  «·’‰›: " & Err.Description
End Function

'------------------------------------------------------------------------------
' Receiving a batch
'------------------------------------------------------------------------------
Public Function ReceiveBatchProblem(ByVal ProductID As Long, ByVal WarehouseID As Variant, ByVal BatchNo As String, _
                                    ByVal ExpiryDate As Variant, ByVal ProductionDate As Variant, ByVal Qty As Variant, _
                                    ByVal PurchaseInvoiceID As Long) As String
    Dim existing As Long, oldExpiry As Variant
    ReceiveBatchProblem = BatchActionProblem("ADD")
    If Len(ReceiveBatchProblem) > 0 Then Exit Function
    BatchNo = Trim$(BatchNo)
    If ProductID <= 0 Then
        ReceiveBatchProblem = "«Œ — «·’‰›."
        Exit Function
    End If
    If Nz(DbValue("SELECT HasExpiry FROM Products WHERE ProductID = " & ProductID), 0) = 0 Then
        ReceiveBatchProblem = "«·’‰› ·« Ìı  »⁄ »«· ‘€Ì·…: ⁄·¯„ ´Ìı  »⁄ »«· ‘€Ì·… Ê «—ÌŒ «·«‰ Â«¡ª ›Ì ‘«‘… «· ‘€Ì·« ."
        Exit Function
    End If
    If Not WarehouseIsActive(WarehouseID) Then
        ReceiveBatchProblem = "«Œ — «·„Œ“‰."
        Exit Function
    End If
    If Len(BatchNo) = 0 Then
        ReceiveBatchProblem = "«ﬂ » —ﬁ„ «· ‘€Ì·…."
        Exit Function
    End If
    If Len(BatchNo) > 30 Then
        ReceiveBatchProblem = "—ﬁ„ «· ‘€Ì·… √ÿÊ· „‰ 30 Õ—›«."
        Exit Function
    End If
    If Not IsDate(ExpiryDate) Then
        ReceiveBatchProblem = "«ﬂ »  «—ÌŒ «·«‰ Â«¡."
        Exit Function
    End If
    If IsDate(ProductionDate) Then
        If DateValue(ProductionDate) > DateValue(ExpiryDate) Then
            ReceiveBatchProblem = " «—ÌŒ «·≈‰ «Ã »⁄œ  «—ÌŒ «·«‰ Â«¡."
            Exit Function
        End If
    End If
    If QtyOf(Qty) <= 0 Then
        ReceiveBatchProblem = "«·ﬂ„Ì… √ﬂ»— „‰ ’›—."
        Exit Function
    End If
    existing = BatchIDOf(ProductID, CLng(WarehouseID), BatchNo)
    If existing > 0 Then
        oldExpiry = DbValue("SELECT ExpiryDate FROM ProductBatches WHERE BatchID = " & existing)
        If DateValue(oldExpiry) <> DateValue(ExpiryDate) Then
            ReceiveBatchProblem = "«· ‘€Ì·… „”Ã·… „‰ ﬁ»· ›Ì Â–« «·„Œ“‰ » «—ÌŒ «‰ Â«¡ ¬Œ—: " & GDate(oldExpiry)
            Exit Function
        End If
    End If
    If PurchaseInvoiceID > 0 Then
        If IsNull(DbValue("SELECT TOP 1 ProductID FROM PurchaseInvoiceDetails WHERE PurchaseInvoiceID = " & _
                          PurchaseInvoiceID & " AND ProductID = " & ProductID)) Then
            ReceiveBatchProblem = "«·’‰› ·Ì” ›Ì ›« Ê—… «·‘—«¡ «·„Œ «—…."
        End If
    End If
End Function

Public Function ReceiveBatch(ByVal ProductID As Long, ByVal WarehouseID As Variant, ByVal BatchNo As String, _
                             ByVal ExpiryDate As Variant, ByVal ProductionDate As Variant, ByVal Qty As Variant, _
                             ByVal PurchaseInvoiceID As Long, ByRef BatchID As Long) As String
    ' A new batch (received on the date of the purchase invoice, else today) or more of the same one, and its RECEIVE move.
    Dim db As DAO.Database, ws As DAO.Workspace, rs As DAO.Recordset, inTrans As Boolean, receivedDay As Date
    BatchID = 0
    ReceiveBatch = ReceiveBatchProblem(ProductID, WarehouseID, BatchNo, ExpiryDate, ProductionDate, Qty, PurchaseInvoiceID)
    If Len(ReceiveBatch) > 0 Then Exit Function
    BatchNo = Trim$(BatchNo)
    receivedDay = Date
    If PurchaseInvoiceID > 0 Then
        receivedDay = DateValue(DbValue("SELECT InvoiceDate FROM PurchaseInvoices WHERE PurchaseInvoiceID = " & PurchaseInvoiceID))
    End If
    On Error GoTo EH
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    BatchID = BatchIDOf(ProductID, CLng(WarehouseID), BatchNo)
    If BatchID = 0 Then
        Set rs = db.OpenRecordset("ProductBatches", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
        rs.AddNew
        rs!ProductID = ProductID
        rs!WarehouseID = CLng(WarehouseID)
        rs!BatchNo = BatchNo
        rs!ExpiryDate = DateValue(ExpiryDate)
        If IsDate(ProductionDate) Then rs!ProductionDate = DateValue(ProductionDate)
        rs!ReceivedDate = receivedDay
        If PurchaseInvoiceID > 0 Then rs!PurchaseInvoiceID = PurchaseInvoiceID
        rs!EmployeeID = CurrentUserID()
        rs.Update
        rs.Bookmark = rs.LastModified
        BatchID = rs!BatchID
        rs.Close
    End If
    db.Execute "INSERT INTO BatchMoves (BatchID, MoveType, MoveDate, Quantity, EmployeeID) VALUES (" & BatchID & _
               ", 'RECEIVE', " & SqlNow() & ", " & Str$(CDbl(QtyOf(Qty))) & ", " & CurrentUserID() & ")", _
               dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    LogAction "BATCH_RECEIVE", "ProductBatches", CStr(BatchID), BatchNo & " x " & BatchQtyText(QtyOf(Qty))
    Exit Function
EH:
    ReceiveBatch = " ⁄–¯— Õ›Ÿ «· ‘€Ì·…: " & Err.Description
    BatchID = 0
    If inTrans Then ws.Rollback
End Function

'------------------------------------------------------------------------------
' The sales and returns taken from the batches (FEFO)
'------------------------------------------------------------------------------
Public Function SyncBatches() As Long
    ' Writes the SALE moves of the sales lines not yet taken from batches (the first expiry first) and the RETURN moves
    ' of the return lines put back in stock; drops the moves of lines that no longer exist. The number of moves changed.
    Dim db As DAO.Database, rs As DAO.Recordset, bs As DAO.Recordset, need As Currency, take As Currency
    Dim onDay As Date, leftQty As Currency, returned As Currency
    Set db = CurrentDb
    db.Execute "DELETE FROM BatchMoves WHERE MoveType = 'SALE' AND SalesDetailID Not In " & _
               "(SELECT SalesDetailID FROM SalesInvoiceDetails)", dbFailOnError + dbSeeChanges
    SyncBatches = db.RecordsAffected
    db.Execute "DELETE FROM BatchMoves WHERE MoveType = 'RETURN' AND ReturnDetailID Not In " & _
               "(SELECT ReturnDetailID FROM SalesReturnDetails WHERE ReturnToStock <> 0)", dbFailOnError + dbSeeChanges
    SyncBatches = SyncBatches + db.RecordsAffected

    Set rs = db.OpenRecordset("SELECT SalesDetailID, ProductID, WarehouseID, InvoiceDate, Pieces, TakenQty " & _
                              "FROM qryBatchSaleLines WHERE Pieces > TakenQty ORDER BY InvoiceDate, SalesDetailID", _
                              dbOpenSnapshot, dbSeeChanges)
    Do Until rs.EOF
        need = CCur(rs!Pieces) - CCur(rs!TakenQty)
        onDay = DateValue(rs!InvoiceDate)
        Set bs = db.OpenRecordset("SELECT BatchID, Remaining FROM qryBatchState WHERE ProductID = " & rs!ProductID & _
                                  " AND WarehouseID = " & rs!WarehouseID & " AND Remaining > 0 AND ReceivedDate <= " & _
                                  SqlDate(onDay) & " AND ExpiryDate >= " & SqlDate(onDay) & " ORDER BY ExpiryDate, BatchID", _
                                  dbOpenSnapshot, dbSeeChanges)
        Do Until bs.EOF
            If need <= 0 Then Exit Do
            take = CCur(bs!Remaining)
            If take > need Then take = need
            db.Execute "INSERT INTO BatchMoves (BatchID, MoveType, MoveDate, Quantity, SalesDetailID) VALUES (" & _
                       bs!BatchID & ", 'SALE', " & SqlDate(rs!InvoiceDate) & ", " & Str$(-CDbl(take)) & ", " & _
                       rs!SalesDetailID & ")", dbFailOnError + dbSeeChanges
            SyncBatches = SyncBatches + 1
            need = need - take
            bs.MoveNext
        Loop
        bs.Close
        rs.MoveNext
    Loop
    rs.Close

    Set rs = db.OpenRecordset("SELECT r.ReturnDetailID, r.SalesDetailID, sr.ReturnDate, r.Quantity * r.UnitFactor AS Pieces, " & _
                              "Nz(k.BackQty, 0) AS BackQty FROM (SalesReturnDetails AS r INNER JOIN SalesReturns AS sr ON " & _
                              "r.SalesReturnID = sr.SalesReturnID) LEFT JOIN qryBatchReturnBack AS k ON r.ReturnDetailID = " & _
                              "k.ReturnDetailID WHERE r.ReturnToStock <> 0 AND r.SalesDetailID In (SELECT SalesDetailID FROM " & _
                              "BatchMoves WHERE MoveType = 'SALE') ORDER BY sr.ReturnDate, r.ReturnDetailID", dbOpenSnapshot)
    Do Until rs.EOF
        need = CCur(rs!Pieces) - CCur(rs!BackQty)
        If need > 0 Then
            Set bs = db.OpenRecordset("SELECT m.BatchID, b.ExpiryDate, 0 - Sum(m.Quantity) AS TakenQty FROM BatchMoves AS m " & _
                                      "INNER JOIN ProductBatches AS b ON m.BatchID = b.BatchID WHERE m.MoveType = 'SALE' AND " & _
                                      "m.SalesDetailID = " & rs!SalesDetailID & " GROUP BY m.BatchID, b.ExpiryDate " & _
                                      "ORDER BY b.ExpiryDate DESC, m.BatchID DESC", dbOpenSnapshot)
            Do Until bs.EOF
                If need <= 0 Then Exit Do
                returned = Nz(DbValue("SELECT Sum(m.Quantity) FROM BatchMoves AS m INNER JOIN SalesReturnDetails AS r ON " & _
                                      "m.ReturnDetailID = r.ReturnDetailID WHERE m.MoveType = 'RETURN' AND m.BatchID = " & _
                                      bs!BatchID & " AND r.SalesDetailID = " & rs!SalesDetailID), 0)
                leftQty = CCur(bs!TakenQty) - returned
                If leftQty > 0 Then
                    take = leftQty
                    If take > need Then take = need
                    db.Execute "INSERT INTO BatchMoves (BatchID, MoveType, MoveDate, Quantity, ReturnDetailID) VALUES (" & _
                               bs!BatchID & ", 'RETURN', " & SqlDate(rs!ReturnDate) & ", " & Str$(CDbl(take)) & ", " & _
                               rs!ReturnDetailID & ")", dbFailOnError + dbSeeChanges
                    SyncBatches = SyncBatches + 1
                    need = need - take
                End If
                bs.MoveNext
            Loop
            bs.Close
        End If
        rs.MoveNext
    Loop
    rs.Close
End Function

Public Function BatchReportSyncs(ByVal ReportKey As String) As Boolean
    ' The reports of the report centre that read the batch quantities: SyncBatches first (modScreens.PrepareReport).
    BatchReportSyncs = (ReportKey = "BATCH_STOCK" Or ReportKey = "NEAR_EXPIRY" Or ReportKey = "BATCHES_MISSING")
End Function

'------------------------------------------------------------------------------
' Adjusting, moving to another warehouse, deleting
'------------------------------------------------------------------------------
Public Function AdjustBatchProblem(ByVal BatchID As Long, ByVal Qty As Variant, ByVal Reason As String) As String
    Dim remaining As Currency
    AdjustBatchProblem = BatchActionProblem("EDIT")
    If Len(AdjustBatchProblem) > 0 Then Exit Function
    If Not BatchExists(BatchID) Then
        AdjustBatchProblem = "«Œ —  ‘€Ì·… „‰ «·ﬁ«∆„…."
        Exit Function
    End If
    If QtyOf(Qty) = 0 Then
        AdjustBatchProblem = "«ﬂ » ﬂ„Ì… «· ”ÊÌ…: „ÊÃ»… ··“Ì«œ… Ê”«·»… ··‰ﬁ’."
        Exit Function
    End If
    If Len(Trim$(Reason)) = 0 Then
        AdjustBatchProblem = "«ﬂ » ”»» «· ”ÊÌ…."
        Exit Function
    End If
    remaining = BatchRemaining(BatchID)
    If remaining + QtyOf(Qty) < 0 Then AdjustBatchProblem = BatchOverText(remaining)
End Function

Public Function AdjustBatch(ByVal BatchID As Long, ByVal Qty As Variant, ByVal Reason As String) As String
    SyncBatches
    AdjustBatch = AdjustBatchProblem(BatchID, Qty, Reason)
    If Len(AdjustBatch) > 0 Then Exit Function
    On Error GoTo EH
    CurrentDb.Execute "INSERT INTO BatchMoves (BatchID, MoveType, MoveDate, Quantity, Notes, EmployeeID) VALUES (" & BatchID & _
                      ", 'ADJUST', " & SqlNow() & ", " & Str$(CDbl(QtyOf(Qty))) & ", " & SqlText(Left$(Trim$(Reason), 255)) & _
                      ", " & CurrentUserID() & ")", dbFailOnError + dbSeeChanges
    LogAction "BATCH_ADJUST", "ProductBatches", CStr(BatchID), BatchQtyText(QtyOf(Qty)) & " " & Trim$(Reason)
    Exit Function
EH:
    AdjustBatch = " ⁄–¯— Õ›Ÿ «· ”ÊÌ…: " & Err.Description
End Function

Public Function TransferBatchProblem(ByVal BatchID As Long, ByVal ToWarehouseID As Variant, ByVal Qty As Variant) As String
    Dim fromWh As Long, remaining As Currency, target As Long, product As Long, batchNo As String
    TransferBatchProblem = BatchActionProblem("EDIT")
    If Len(TransferBatchProblem) > 0 Then Exit Function
    If Not BatchExists(BatchID) Then
        TransferBatchProblem = "«Œ —  ‘€Ì·… „‰ «·ﬁ«∆„…."
        Exit Function
    End If
    If Not WarehouseIsActive(ToWarehouseID) Then
        TransferBatchProblem = "«Œ — «·„Œ“‰."
        Exit Function
    End If
    fromWh = DbValue("SELECT WarehouseID FROM ProductBatches WHERE BatchID = " & BatchID)
    If CLng(ToWarehouseID) = fromWh Then
        TransferBatchProblem = "«Œ — „Œ“‰« €Ì— „Œ“‰ «· ‘€Ì·…."
        Exit Function
    End If
    If QtyOf(Qty) <= 0 Then
        TransferBatchProblem = "«·ﬂ„Ì… √ﬂ»— „‰ ’›—."
        Exit Function
    End If
    remaining = BatchRemaining(BatchID)
    If QtyOf(Qty) > remaining Then
        TransferBatchProblem = BatchOverText(remaining)
        Exit Function
    End If
    product = DbValue("SELECT ProductID FROM ProductBatches WHERE BatchID = " & BatchID)
    batchNo = DbValue("SELECT BatchNo FROM ProductBatches WHERE BatchID = " & BatchID)
    target = BatchIDOf(product, CLng(ToWarehouseID), batchNo)
    If target > 0 Then
        If DbValue("SELECT ExpiryDate FROM ProductBatches WHERE BatchID = " & target) <> _
           DbValue("SELECT ExpiryDate FROM ProductBatches WHERE BatchID = " & BatchID) Then
            TransferBatchProblem = "«· ‘€Ì·… „”Ã·… „‰ ﬁ»· ›Ì Â–« «·„Œ“‰ » «—ÌŒ «‰ Â«¡ ¬Œ—: " & _
                                   GDate(DbValue("SELECT ExpiryDate FROM ProductBatches WHERE BatchID = " & target))
        End If
    End If
End Function

Public Function TransferBatch(ByVal BatchID As Long, ByVal ToWarehouseID As Variant, ByVal Qty As Variant, _
                              ByRef NewBatchID As Long) As String
    ' The quantity leaves the batch and enters the same batch number in the other warehouse (made when missing).
    Dim db As DAO.Database, ws As DAO.Workspace, rs As DAO.Recordset, src As DAO.Recordset, inTrans As Boolean
    Dim fromName As String, toName As String, batchText As String, productOf As Long, expiryOf As Date, madeOn As Variant
    NewBatchID = 0
    SyncBatches
    TransferBatch = TransferBatchProblem(BatchID, ToWarehouseID, Qty)
    If Len(TransferBatch) > 0 Then Exit Function
    On Error GoTo EH
    Set db = CurrentDb
    Set src = db.OpenRecordset("SELECT ProductID, WarehouseID, BatchNo, ExpiryDate, ProductionDate FROM ProductBatches " & _
                               "WHERE BatchID = " & BatchID, dbOpenSnapshot, dbSeeChanges)
    fromName = WarehouseName(src!WarehouseID)
    toName = WarehouseName(ToWarehouseID)
    productOf = src!ProductID
    batchText = src!BatchNo
    expiryOf = src!ExpiryDate
    madeOn = src!ProductionDate
    src.Close
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    NewBatchID = BatchIDOf(productOf, CLng(ToWarehouseID), batchText)
    If NewBatchID = 0 Then
        Set rs = db.OpenRecordset("ProductBatches", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
        rs.AddNew
        rs!ProductID = productOf
        rs!WarehouseID = CLng(ToWarehouseID)
        rs!BatchNo = batchText
        rs!ExpiryDate = expiryOf
        If Not IsNull(madeOn) Then rs!ProductionDate = madeOn
        rs!ReceivedDate = Date
        rs!Notes = Left$("‰ıﬁ·  „‰ „Œ“‰ " & fromName, 255)
        rs!EmployeeID = CurrentUserID()
        rs.Update
        rs.Bookmark = rs.LastModified
        NewBatchID = rs!BatchID
        rs.Close
    End If
    db.Execute "INSERT INTO BatchMoves (BatchID, MoveType, MoveDate, Quantity, Notes, EmployeeID) VALUES (" & BatchID & _
               ", 'TRANSFER', " & SqlNow() & ", " & Str$(-CDbl(QtyOf(Qty))) & ", " & SqlText(Left$("≈·Ï „Œ“‰ " & toName, 255)) & _
               ", " & CurrentUserID() & ")", dbFailOnError + dbSeeChanges
    db.Execute "INSERT INTO BatchMoves (BatchID, MoveType, MoveDate, Quantity, Notes, EmployeeID) VALUES (" & NewBatchID & _
               ", 'TRANSFER', " & SqlNow() & ", " & Str$(CDbl(QtyOf(Qty))) & ", " & SqlText(Left$("„‰ „Œ“‰ " & fromName, 255)) & _
               ", " & CurrentUserID() & ")", dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    LogAction "BATCH_TRANSFER", "ProductBatches", CStr(BatchID), "-> " & NewBatchID & " x " & BatchQtyText(QtyOf(Qty))
    Exit Function
EH:
    TransferBatch = " ⁄–¯— ‰ﬁ· «· ‘€Ì·…: " & Err.Description
    NewBatchID = 0
    If inTrans Then ws.Rollback
End Function

Public Function DeleteBatchProblem(ByVal BatchID As Long) As String
    DeleteBatchProblem = BatchActionProblem("DELETE")
    If Len(DeleteBatchProblem) > 0 Then Exit Function
    If Not BatchExists(BatchID) Then
        DeleteBatchProblem = "«Œ —  ‘€Ì·… „‰ «·ﬁ«∆„…."
    ElseIf Not IsNull(DbValue("SELECT TOP 1 MoveID FROM BatchMoves WHERE BatchID = " & BatchID & " AND MoveType <> 'RECEIVE'")) Then
        DeleteBatchProblem = "·· ‘€Ì·… Õ—ﬂ«  €Ì— «·«” ·«„° ›·«  ıÕ–›: ”Êˆ¯Â« √Ê √ ·›Â«."
    End If
End Function

Public Function DeleteBatch(ByVal BatchID As Long) As String
    ' A batch typed by mistake: only its receipts; they go with it.
    Dim auditBefore As Collection
    SyncBatches
    DeleteBatch = DeleteBatchProblem(BatchID)
    If Len(DeleteBatch) > 0 Then Exit Function
    On Error GoTo EH
    Set auditBefore = AuditSnapshot("ProductBatches", "BatchID", BatchID)
    CurrentDb.Execute "DELETE FROM BatchMoves WHERE BatchID = " & BatchID, dbFailOnError + dbSeeChanges
    CurrentDb.Execute "DELETE FROM ProductBatches WHERE BatchID = " & BatchID, dbFailOnError + dbSeeChanges
    AuditDeleted "BATCH_DELETE", "ProductBatches", BatchID, auditBefore
    Exit Function
EH:
    DeleteBatch = " ⁄–¯— Õ–› «· ‘€Ì·…: " & Err.Description
End Function

'------------------------------------------------------------------------------
' Writing off: a stock issue voucher to the waste party (modStockDocs)
'------------------------------------------------------------------------------
Public Function WriteOffBatchProblem(ByVal BatchID As Long, ByVal Qty As Variant) As String
    Dim remaining As Currency
    WriteOffBatchProblem = BatchActionProblem("EDIT")
    If Len(WriteOffBatchProblem) > 0 Then Exit Function
    If Not BatchExists(BatchID) Then
        WriteOffBatchProblem = "«Œ —  ‘€Ì·… „‰ «·ﬁ«∆„…."
        Exit Function
    End If
    If QtyOf(Qty) <= 0 Then
        WriteOffBatchProblem = "«·ﬂ„Ì… √ﬂ»— „‰ ’›—."
        Exit Function
    End If
    remaining = BatchRemaining(BatchID)
    If QtyOf(Qty) > remaining Then
        WriteOffBatchProblem = BatchOverText(remaining)
    ElseIf WastePartyID() = 0 Then
        WriteOffBatchProblem = "·«  ÊÃœ ÃÂ… Â«·ﬂ ‰‘ÿ…: √÷›Â« ›Ì ÃÂ«  «·’—› Ê«·«” ·«„ «·„Œ“‰Ì."
    End If
End Function

Public Function WriteOffExpiredProblem(ByVal WarehouseID As Variant) As String
    WriteOffExpiredProblem = BatchActionProblem("EDIT")
    If Len(WriteOffExpiredProblem) > 0 Then Exit Function
    If Not WarehouseIsActive(WarehouseID) Then
        WriteOffExpiredProblem = "«Œ — «·„Œ“‰."
    ElseIf Nz(DbValue("SELECT Count(*) FROM qryBatchState WHERE WarehouseID = " & CLng(WarehouseID) & _
                      " AND Remaining > 0 AND ExpiryDate < " & SqlDate(Date)), 0) = 0 Then
        WriteOffExpiredProblem = "·«  ÊÃœ  ‘€Ì·«  „‰ ÂÌ… ·Â« —’Ìœ ›Ì Â–« «·„Œ“‰."
    ElseIf WastePartyID() = 0 Then
        WriteOffExpiredProblem = "·«  ÊÃœ ÃÂ… Â«·ﬂ ‰‘ÿ…: √÷›Â« ›Ì ÃÂ«  «·’—› Ê«·«” ·«„ «·„Œ“‰Ì."
    End If
End Function

Private Function WriteOffList(ByVal WarehouseID As Long, ByRef ids() As Long, ByRef qtys() As Currency, ByVal n As Long, _
                              ByVal Notes As String, ByRef DocNumber As String) As String
    ' One issue voucher (a line per batch) posted at the average cost, then a WRITE_OFF move per batch, all or nothing.
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, docID As Long, i As Long, msg As String
    Dim product As Long
    DocNumber = ""
    On Error GoTo EH
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    msg = CreateStockDocument("ISSUE", WarehouseID, WastePartyID(), Notes, docID)
    If Len(msg) = 0 Then
        For i = 0 To n - 1
            product = DbValue("SELECT ProductID FROM ProductBatches WHERE BatchID = " & ids(i))
            db.Execute "INSERT INTO StockDocumentLines (StockDocumentID, ProductID, Quantity, UnitCost) VALUES (" & docID & _
                       ", " & product & ", " & Str$(CDbl(qtys(i))) & ", 0)", dbFailOnError + dbSeeChanges
        Next i
        msg = PostStockDocument(docID)
    End If
    If Len(msg) > 0 Then
        ws.Rollback
        inTrans = False
        WriteOffList = msg
        Exit Function
    End If
    DocNumber = Nz(DbValue("SELECT DocNumber FROM StockDocuments WHERE StockDocumentID = " & docID), "")
    For i = 0 To n - 1
        db.Execute "INSERT INTO BatchMoves (BatchID, MoveType, MoveDate, Quantity, StockDocumentID, Notes, EmployeeID) VALUES (" & _
                   ids(i) & ", 'WRITE_OFF', " & SqlNow() & ", " & Str$(-CDbl(qtys(i))) & ", " & docID & ", " & _
                   SqlText(Left$(Notes, 255)) & ", " & CurrentUserID() & ")", dbFailOnError + dbSeeChanges
    Next i
    ws.CommitTrans
    inTrans = False
    LogAction "BATCH_WRITE_OFF", "StockDocuments", DocNumber, n & ""
    Exit Function
EH:
    WriteOffList = " ⁄–¯— ≈ ·«› «· ‘€Ì·« : " & Err.Description
    DocNumber = ""
    If inTrans Then ws.Rollback
End Function

Public Function WriteOffBatch(ByVal BatchID As Long, ByVal Qty As Variant, ByVal Reason As String, _
                              ByRef DocNumber As String) As String
    Dim ids(0 To 0) As Long, qtys(0 To 0) As Currency, note As String
    DocNumber = ""
    SyncBatches
    WriteOffBatch = WriteOffBatchProblem(BatchID, Qty)
    If Len(WriteOffBatch) > 0 Then Exit Function
    ids(0) = BatchID
    qtys(0) = QtyOf(Qty)
    note = "≈ ·«› «· ‘€Ì·… " & DbValue("SELECT BatchNo FROM ProductBatches WHERE BatchID = " & BatchID)
    If Len(Trim$(Reason)) > 0 Then note = note & ": " & Trim$(Reason)
    WriteOffBatch = WriteOffList(DbValue("SELECT WarehouseID FROM ProductBatches WHERE BatchID = " & BatchID), ids, qtys, 1, _
                                 note, DocNumber)
End Function

Public Function WriteOffExpired(ByVal WarehouseID As Variant, ByRef DocNumber As String, ByRef BatchCount As Long) As String
    ' Every batch of the warehouse expired before today that still has a quantity, in one voucher.
    Dim rs As DAO.Recordset, ids() As Long, qtys() As Currency, n As Long
    DocNumber = ""
    BatchCount = 0
    SyncBatches
    WriteOffExpired = WriteOffExpiredProblem(WarehouseID)
    If Len(WriteOffExpired) > 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT BatchID, Remaining FROM qryBatchState WHERE WarehouseID = " & CLng(WarehouseID) & _
                                     " AND Remaining > 0 AND ExpiryDate < " & SqlDate(Date) & _
                                     " ORDER BY ProductID, ExpiryDate, BatchID", dbOpenSnapshot)
    Do Until rs.EOF
        ReDim Preserve ids(0 To n)
        ReDim Preserve qtys(0 To n)
        ids(n) = rs!BatchID
        qtys(n) = rs!Remaining
        n = n + 1
        rs.MoveNext
    Loop
    rs.Close
    WriteOffExpired = WriteOffList(CLng(WarehouseID), ids, qtys, n, "≈ ·«› «· ‘€Ì·«  «·„‰ ÂÌ… Õ Ï " & GDate(Date), DocNumber)
    If Len(WriteOffExpired) = 0 Then BatchCount = n
End Function

'------------------------------------------------------------------------------
' Screen frmBatches (OpenArgs = a product id)
'------------------------------------------------------------------------------
Public Sub BatchesLoad(ByVal frm As Access.Form)
    Dim args As String
    Calendar = vbCalGreg
    frm!cboWarehouse.RowSource = WarehouseRows()
    frm!cboToWarehouse.RowSource = WarehouseRows()
    frm!cboWarehouse.Value = CurrentWarehouseID()
    args = Nz(frm.OpenArgs, "")
    If IsNumeric(args) And Len(args) > 0 Then
        If CLng(args) > 0 Then frm!cboProduct.Value = CLng(args)
    End If
    SyncBatches
    BatchesProductPicked frm
End Sub

Public Sub BatchesProductPicked(ByVal frm As Access.Form)
    Dim product As Long, info As String
    product = Nz(frm!cboProduct.Value, 0)
    frm!lstBatches.RowSource = Tr("SELECT BatchID, BatchNo AS [—ﬁ„ «· ‘€Ì·…], WarehouseName AS [«·„Œ“‰], " & _
        "Format(ExpiryDate, 'yyyy/mm/dd') AS [ «—ÌŒ «·«‰ Â«¡], DaysLeft AS [«·√Ì«„ Õ Ï «·«‰ Â«¡], " & _
        "Remaining AS [—’Ìœ «· ‘€Ì·…], StateName AS [Õ«·… «· ‘€Ì·…], PurchaseNumber AS [›« Ê—… «·‘—«¡] FROM BatchListQuery " & _
        "WHERE ProductID = " & product & " ORDER BY IIf(Remaining > 0, 0, 1), ExpiryDate, BatchID")
    frm!cboPurchase.RowSource = Tr("SELECT PurchaseInvoiceID, InvoiceNumber FROM PurchaseInvoices WHERE PurchaseInvoiceID In " & _
        "(SELECT PurchaseInvoiceID FROM PurchaseInvoiceDetails WHERE ProductID = " & product & ") ORDER BY PurchaseInvoiceID DESC")
    If product > 0 Then
        info = "«·—’Ìœ ›Ì «· ‘€Ì·«  " & BatchQtyText(Nz(DbValue("SELECT Sum(Remaining) FROM qryBatchState WHERE Remaining > 0 " & _
               "AND ProductID = " & product), 0)) & "   „‰ ÂÚ " & BatchQtyText(Nz(DbValue("SELECT Sum(Remaining) FROM " & _
               "qryBatchState WHERE Remaining > 0 AND DaysLeft < 0 AND ProductID = " & product), 0)) & "   ﬁ—» «·«‰ Â«¡ " & _
               BatchQtyText(Nz(DbValue("SELECT Sum(Remaining) FROM qryBatchState WHERE Remaining > 0 AND DaysLeft >= 0 AND " & _
               "DaysLeft <= AlertDays AND ProductID = " & product), 0))
    Else
        info = "«Œ — «·’‰›"
    End If
    frm!lblProductInfo.Caption = Tr(info)
    frm!chkHasExpiry.Value = (Nz(DbValue("SELECT HasExpiry FROM Products WHERE ProductID = " & product), 0) <> 0)
    frm!txtAlertDays.Value = Nz(DbValue("SELECT ExpiryAlertDays FROM Products WHERE ProductID = " & product), 30)
    BatchesRefreshMoves frm
End Sub

Public Sub BatchesRefreshMoves(ByVal frm As Access.Form)
    frm!lstMoves.RowSource = Tr("SELECT MoveID, Format(MoveDate, 'yyyy/mm/dd') AS [ «—ÌŒ «·Õ—ﬂ…], MoveName AS [‰Ê⁄ «·Õ—ﬂ…], " & _
        "Quantity AS [ﬂ„Ì… «·Õ—ﬂ…], DocRef AS [«·„” ‰œ], Notes AS [„·«ÕŸ«  «·Õ—ﬂ…] FROM BatchMoveQuery WHERE BatchID = " & _
        Nz(frm!lstBatches.Value, 0) & " ORDER BY MoveDate DESC, MoveID DESC")
End Sub

Public Sub BatchesSaveProduct(ByVal frm As Access.Form)
    Dim msg As String
    msg = SaveBatchSettings(Nz(frm!cboProduct.Value, 0), Nz(frm!chkHasExpiry.Value, False), frm!txtAlertDays.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "Õı›Ÿ  ≈⁄œ«œ«  «·’‰›."
    BatchesProductPicked frm
End Sub

Public Sub BatchesReceive(ByVal frm As Access.Form)
    Dim msg As String, id As Long
    msg = ReceiveBatch(Nz(frm!cboProduct.Value, 0), frm!cboWarehouse.Value, Nz(frm!txtBatchNo.Value, ""), frm!txtExpiry.Value, _
                       frm!txtProduction.Value, frm!txtQty.Value, Nz(frm!cboPurchase.Value, 0), id)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "”ıÃˆ¯·  «· ‘€Ì·… " & Trim$(Nz(frm!txtBatchNo.Value, "")) & " ›Ì «·„Œ“‰."
    frm!txtBatchNo.Value = Null
    frm!txtQty.Value = Null
    SyncBatches
    BatchesProductPicked frm
    frm!lstBatches.Value = id
    BatchesRefreshMoves frm
End Sub

Public Sub BatchesAdjust(ByVal frm As Access.Form)
    Dim msg As String
    msg = AdjustBatch(Nz(frm!lstBatches.Value, 0), frm!txtMoveQty.Value, Nz(frm!txtReason.Value, ""))
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    frm!txtMoveQty.Value = Null
    frm!txtReason.Value = Null
    BatchesProductPicked frm
End Sub

Public Sub BatchesTransfer(ByVal frm As Access.Form)
    Dim msg As String, id As Long
    msg = TransferBatch(Nz(frm!lstBatches.Value, 0), frm!cboToWarehouse.Value, frm!txtMoveQty.Value, id)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    frm!txtMoveQty.Value = Null
    BatchesProductPicked frm
End Sub

Public Sub BatchesWriteOff(ByVal frm As Access.Form)
    Dim msg As String, num As String
    If IsNull(frm!lstBatches.Value) Then
        ShowWarning "«Œ —  ‘€Ì·… „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("≈ ·«› «·ﬂ„Ì… „‰ «· ‘€Ì·… «·„Œ «—… »”‰œ ’—› ·ÃÂ… «·Â«·ﬂø") Then Exit Sub
    msg = WriteOffBatch(frm!lstBatches.Value, frm!txtMoveQty.Value, Nz(frm!txtReason.Value, ""), num)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "√ı ·›  «·ﬂ„Ì… »”‰œ «·’—› " & num & "."
    frm!txtMoveQty.Value = Null
    frm!txtReason.Value = Null
    BatchesProductPicked frm
End Sub

Public Sub BatchesWriteOffExpired(ByVal frm As Access.Form)
    Dim msg As String, num As String, n As Long
    If Not AskYesNo("≈ ·«› ﬂ· «· ‘€Ì·«  «·„‰ ÂÌ… «· Ì ·Â« —’Ìœ ›Ì «·„Œ“‰ «·„Œ «— »”‰œ ’—› Ê«Õœ ·ÃÂ… «·Â«·ﬂø") Then Exit Sub
    msg = WriteOffExpired(frm!cboWarehouse.Value, num, n)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "√ı ·›  " & n & "  ‘€Ì·… „‰ ÂÌ… »”‰œ «·’—› " & num & "."
    BatchesProductPicked frm
End Sub

Public Sub BatchesDelete(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstBatches.Value) Then
        ShowWarning "«Œ —  ‘€Ì·… „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("Õ–› «· ‘€Ì·… «·„Œ «—… Ê«” ·«„Â«ø") Then Exit Sub
    msg = DeleteBatch(frm!lstBatches.Value)
    If Len(msg) > 0 Then ShowWarning msg
    BatchesProductPicked frm
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckBat(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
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

Public Function TestBatches() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim product As Long, customer As Long, invoiceID As Long, detailID As Long, returnID As Long
    Dim b1 As Long, b2 As Long, b0 As Long, num As String, n As Long
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    Debug.Print "=== TestBatches  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckBat BatchExpiryState(5, Date - 1, Date, 30) = "EXPIRED" And BatchExpiryState(5, Date + 30, Date, 30) = "NEAR" _
             And BatchExpiryState(5, Date + 31, Date, 30) = "OK" And BatchExpiryState(0, Date - 1, Date, 30) = "EMPTY", _
             "Õ«·… «· ‘€Ì·…: „‰ ÂÌ… Êﬁ—» «·«‰ Â«¡ Ê”«—Ì… Ê‰›œ ", passed, failed, Report

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    CurrentDb.Execute "INSERT INTO Products (ProductCode, Barcode, ProductName, CategoryID, UnitID, SellingPrice, " & _
                      "PurchasePrice, CurrentQuantity, AverageCost, HasExpiry, ExpiryAlertDays) VALUES ('TEST-BAT-P', " & _
                      "'TEST-BAT-1', 'TEST Õ·Ì»', " & Nz(DbValue("SELECT Min(CategoryID) FROM Categories"), 1) & ", " & _
                      Nz(DbValue("SELECT Min(UnitID) FROM Units"), 1) & ", 10, 6, 12, 6, True, 30)", _
                      dbFailOnError + dbSeeChanges
    product = DbValue("SELECT ProductID FROM Products WHERE ProductCode = 'TEST-BAT-P'")
    CheckBat Len(ReceiveBatchProblem(product, 1, "", Date + 10, Null, 5, 0)) > 0, "—ﬁ„ «· ‘€Ì·… „ÿ·Ê»", passed, failed, Report
    CheckBat Len(ReceiveBatchProblem(product, 1, "B1", Date + 10, Date + 11, 5, 0)) > 0, "«·≈‰ «Ã »⁄œ «·«‰ Â«¡ „—›Ê÷", _
             passed, failed, Report
    msg = ReceiveBatch(product, 1, "TB-1", Date + 10, Null, 5, 0, b1)
    If Len(msg) = 0 Then msg = ReceiveBatch(product, 1, "TB-2", Date + 100, Null, 5, 0, b2)
    If Len(msg) = 0 Then msg = ReceiveBatch(product, 1, "TB-0", Date - 1, Null, 2, 0, b0)
    CheckBat Len(msg) = 0 And b1 > 0 And b2 > 0 And b0 > 0 And BatchRemaining(b1) = 5, "«” ·«„ À·«À  ‘€Ì·«  " & msg, _
             passed, failed, Report
    CheckBat Len(ReceiveBatchProblem(product, 1, "tb-1", Date + 20, Null, 1, 0)) > 0, _
             "‰›” «· ‘€Ì·… » «—ÌŒ «‰ Â«¡ ¬Œ— „—›Ê÷…", passed, failed, Report

    CurrentDb.Execute "INSERT INTO Customers (CustomerName, AllowCredit, CreditLimit, CurrentBalance, Notes) VALUES " & _
                      "('TEST ⁄„Ì· «· ‘€Ì·« ', True, 0, 0, 'TEST')", dbFailOnError + dbSeeChanges
    customer = DbValue("SELECT CustomerID FROM Customers WHERE CustomerName = 'TEST ⁄„Ì· «· ‘€Ì·« '")
    CurrentDb.Execute "INSERT INTO SalesInvoices (InvoiceNumber, InvoiceDate, CustomerID, EmployeeID, PaymentType, " & _
                      "SubTotal, TaxableAmount, TotalAmount, PaidAmount, RemainingAmount, WarehouseID) VALUES ('TEST-BAT-1', " & _
                      SqlNow() & ", " & customer & ", " & CurrentUserID() & ", 'CASH', 70, 70, 70, 70, 0, 1)", _
                      dbFailOnError + dbSeeChanges
    invoiceID = DbValue("SELECT SalesInvoiceID FROM SalesInvoices WHERE InvoiceNumber = 'TEST-BAT-1'")
    CurrentDb.Execute "INSERT INTO SalesInvoiceDetails (SalesInvoiceID, LineNumber, ProductID, Quantity, UnitPrice, " & _
                      "Discount, NetAmount, Tax, LineTotal, UnitCost, UnitFactor) VALUES (" & invoiceID & ", 1, " & product & _
                      ", 7, 10, 0, 70, 0, 70, 6, 1)", dbFailOnError + dbSeeChanges
    detailID = DbValue("SELECT SalesDetailID FROM SalesInvoiceDetails WHERE SalesInvoiceID = " & invoiceID)
    SyncBatches
    CheckBat BatchRemaining(b1) = 0 And BatchRemaining(b2) = 3 And BatchRemaining(b0) = 2, _
             "«·»Ì⁄ Ì√Œ– „‰ «·√ﬁ—» «‰ Â«¡ ÊÌ —ﬂ «·„‰ ÂÌ…", passed, failed, Report
    CheckBat SyncBatches() = 0, "«·„“«„‰… „—… À«‰Ì… ·«  ﬂ—— «·Õ—ﬂ« ", passed, failed, Report

    CurrentDb.Execute "INSERT INTO SalesReturns (ReturnNumber, ReturnDate, SalesInvoiceID, CustomerID, EmployeeID, " & _
                      "Reason, SubTotal, TotalAmount) VALUES ('TEST-BAT-R', " & SqlNow() & ", " & invoiceID & ", " & customer & _
                      ", " & CurrentUserID() & ", 'TEST', 30, 30)", dbFailOnError + dbSeeChanges
    returnID = DbValue("SELECT SalesReturnID FROM SalesReturns WHERE ReturnNumber = 'TEST-BAT-R'")
    CurrentDb.Execute "INSERT INTO SalesReturnDetails (SalesReturnID, SalesDetailID, ProductID, Quantity, UnitPrice, " & _
                      "NetAmount, LineTotal, UnitCost, ReturnToStock, UnitFactor) VALUES (" & returnID & ", " & detailID & _
                      ", " & product & ", 3, 10, 30, 30, 6, True, 1)", dbFailOnError + dbSeeChanges
    SyncBatches
    CheckBat BatchRemaining(b2) = 5 And BatchRemaining(b1) = 1, "«·„— Ã⁄ Ì⁄Êœ · ‘€Ì·«  «·»Ì⁄ «·√»⁄œ «‰ Â«¡ √Ê·«", _
             passed, failed, Report

    CheckBat Len(AdjustBatchProblem(b1, -2, "TEST")) > 0 And Len(AdjustBatchProblem(b1, 1, "")) > 0, _
             "«· ”ÊÌ… »”»» Ê·«  ‰“·  Õ  «·’›—", passed, failed, Report
    msg = AdjustBatch(b1, -1, "TEST  «·›")
    CheckBat Len(msg) = 0 And BatchRemaining(b1) = 0, " ”ÊÌ… »«·‰ﬁ’ " & msg, passed, failed, Report
    CheckBat Len(DeleteBatchProblem(b1)) > 0, "·«  ıÕ–›  ‘€Ì·… ·Â« Õ—ﬂ«  €Ì— «·«” ·«„", passed, failed, Report
    CheckBat Len(WriteOffBatchProblem(b2, 6)) > 0, "·« ≈ ·«› √ﬂÀ— „‰ —’Ìœ «· ‘€Ì·…", passed, failed, Report
    If WastePartyID() > 0 And HasPermission("STOCK_DOCS") And AvailableQty(product, 1) >= 2 Then
        msg = WriteOffExpired(1, num, n)
        CheckBat Len(msg) = 0 And n >= 1 And BatchRemaining(b0) = 0 And Len(num) > 0 And _
                 Nz(DbValue("SELECT Status FROM StockDocuments WHERE DocNumber = " & SqlText(num)), "") = "POSTED", _
                 "≈ ·«› «·„‰ ÂÌ… »”‰œ ’—› „—ÕÛ¯· " & msg, passed, failed, Report
    End If
    msg = DeleteBatch(b2)
    CheckBat Len(msg) > 0, " ‘€Ì·… »Ì⁄ „‰Â« ·«  ıÕ–›", passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckBat False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  «· ‘€Ì·«  Ê Ê«—ÌŒ «·«‰ Â«¡ ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, _
                "TestBatches"
        TestBatches = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, _
                "TestBatches"
    End If
End Function
