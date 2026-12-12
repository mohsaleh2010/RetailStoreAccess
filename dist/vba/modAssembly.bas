Attribute VB_Name = "modAssembly"
'==============================================================================
' modAssembly  -  Retail Store Management System
'
' Assembly and simple manufacturing (docs/123, module 13 of docs/69). The same rules live in Python
' (tools/assembly_reference.py) and C# (RetailStore.Data/Services/AssemblyService.cs).
'   The bill of materials of a product (ProductComponents): each component (a product that tracks stock, never
'   the product itself nor a product made with it) and its quantity for one piece, in its smallest unit.
'   An assembly order (AssemblyOrders, sequence ASM-): a product, a quantity and a warehouse. While it is a draft
'   its lines (AssemblyLines) are built again from the bill of materials: the quantity of a line = the quantity
'   for one piece x the quantity (4 decimals), its cost = the quantity x the average cost (2 decimals, an estimate).
'   PostAssembly, in one transaction: each component leaves the warehouse at its average cost (move type 16
'   ASSEMBLY_ISSUE), the product enters it (type 17 ASSEMBLY_RECEIPT, reference ASSEMBLY) at the cost of one piece
'   = the components cost / the quantity (4 decimals), which updates its average. The value stays in the stock of
'   the same warehouse, so the order has no journal entry. Issuing more than the free stock follows
'   CheckStockAvailable (the setting or an administrator's approval).
'   UnpostAssembly: the product leaves again and the components come back at the cost of their moves (each
'   average taken back with WeightedAverage), the moves are deleted and the order is a draft again.
' Screen frmAssembly (button on frmInventory), reports ASSEMBLY_ORDERS and PRODUCT_COMPONENTS.
'==============================================================================
Option Compare Database
Option Explicit

Public Const TT_ASSEMBLY_ISSUE As Long = 16
Public Const TT_ASSEMBLY_RECEIPT As Long = 17

'------------------------------------------------------------------------------
' The rules
'------------------------------------------------------------------------------
Public Function AssemblyLineQty(ByVal QtyPer As Currency, ByVal Quantity As Currency) As Currency
    AssemblyLineQty = RoundMoney(CDec(QtyPer) * CDec(Quantity), 4)
End Function

Public Function AssemblyUnitCost(ByVal ComponentsCost As Currency, ByVal Quantity As Currency) As Currency
    If Quantity <= 0 Then
        AssemblyUnitCost = 0
    Else
        AssemblyUnitCost = RoundMoney(CDec(ComponentsCost) / CDec(Quantity), 4)
    End If
End Function

Public Function AssemblyStatus(ByVal AssemblyID As Long) As String
    AssemblyStatus = Nz(DbValue("SELECT Status FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID), "")
End Function

Public Function AssemblyProductOk(ByVal ProductID As Variant) As Boolean
    ' The assembled product: an active product that tracks stock.
    If IsNull(ProductID) Then Exit Function
    If Not IsNumeric(ProductID) Then Exit Function
    AssemblyProductOk = Nz(DbValue("SELECT COUNT(*) FROM Products WHERE TrackStock <> 0 AND IsActive <> 0 AND ProductID = " & _
                                   CLng(ProductID)), 0) > 0
End Function

Public Function AssemblyComponentOk(ByVal ComponentID As Variant) As Boolean
    If IsNull(ComponentID) Then Exit Function
    If Not IsNumeric(ComponentID) Then Exit Function
    AssemblyComponentOk = Nz(DbValue("SELECT COUNT(*) FROM Products WHERE TrackStock <> 0 AND ProductID = " & CLng(ComponentID)), 0) > 0
End Function

Public Function BomCount(ByVal ProductID As Long) As Long
    BomCount = Nz(DbValue("SELECT COUNT(*) FROM ProductComponents AS c INNER JOIN Products AS p ON c.ComponentID = p.ProductID " & _
                          "WHERE c.ProductID = " & ProductID), 0)
End Function

Public Function BomContains(ByVal ProductID As Long, ByVal TargetID As Long, Optional ByVal Depth As Long = 0) As Boolean
    ' True when TargetID is a component of ProductID, or of one of its components (any level).
    Dim rs As DAO.Recordset, found As Boolean
    If Depth > 20 Then
        BomContains = True                                ' a chain this deep is refused as a loop
        Exit Function
    End If
    Set rs = CurrentDb.OpenRecordset("SELECT ComponentID FROM ProductComponents WHERE ProductID = " & ProductID, dbOpenSnapshot)
    Do Until rs.EOF Or found
        If rs!ComponentID = TargetID Then
            found = True
        ElseIf BomContains(rs!ComponentID, TargetID, Depth + 1) Then
            found = True
        End If
        rs.MoveNext
    Loop
    rs.Close
    BomContains = found
End Function

Public Function BomCost(ByVal ProductID As Long) As Currency
    ' The estimated cost of one piece: the components at their average cost.
    BomCost = Nz(DbValue("SELECT Sum(Round(c.Quantity * p.AverageCost, 2)) FROM ProductComponents AS c INNER JOIN Products AS p " & _
                         "ON c.ComponentID = p.ProductID WHERE c.ProductID = " & ProductID), 0)
End Function

Public Function BuildableQty(ByVal ProductID As Long, ByVal WarehouseID As Long) As Currency
    ' How many pieces the free stock of the warehouse can make: the smallest whole number of every component.
    Dim rs As DAO.Recordset, free As Currency, n As Currency, first As Boolean
    first = True
    Set rs = CurrentDb.OpenRecordset("SELECT ComponentID, Quantity FROM ProductComponents WHERE ProductID = " & ProductID, dbOpenSnapshot)
    Do Until rs.EOF
        free = AvailableQty(rs!ComponentID, WarehouseID) - ReservedQty(rs!ComponentID, WarehouseID, 0)
        If free <= 0 Then
            n = 0
        Else
            n = Int(CDec(free) / CDec(rs!Quantity))
        End If
        If first Or n < BuildableQty Then BuildableQty = n
        first = False
        rs.MoveNext
    Loop
    rs.Close
End Function

'------------------------------------------------------------------------------
' The bill of materials
'------------------------------------------------------------------------------
Public Function ComponentProblem(ByVal ProductID As Variant, ByVal ComponentID As Variant, ByVal Qty As Variant) As String
    If Not HasPermission("ASSEMBLY") Then
        ComponentProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «· Ã„Ì⁄ Ê«· ’‰Ì⁄."
    ElseIf Not AssemblyProductOk(ProductID) Then
        ComponentProblem = "«Œ — «·’‰› «·„Ã„Û¯⁄ (’‰› Ì «»⁄ «·„Œ“Ê‰)."
    ElseIf Not AssemblyComponentOk(ComponentID) Then
        ComponentProblem = "«Œ — «·„ﬂÊ¯‰ (’‰› Ì «»⁄ «·„Œ“Ê‰)."
    ElseIf CLng(ComponentID) = CLng(ProductID) Then
        ComponentProblem = "·« ÌﬂÊ‰ «·’‰› „ﬂÊ¯‰« ·‰›”Â."
    ElseIf BomContains(CLng(ComponentID), CLng(ProductID)) Then
        ComponentProblem = "«·„ﬂÊ¯‰ ÌœŒ· ›Ì  Ã„Ì⁄Â «·’‰› «·„Ã„Û¯⁄ ‰›”Â° ›·« ÌﬂÊ‰ „ﬂÊ¯‰« ·Â."
    ElseIf Not IsNumeric(Nz(Qty, "")) Then
        ComponentProblem = "ﬂ„Ì… «·„ﬂÊ¯‰ √ﬂ»— „‰ ’›—."
    ElseIf CCur(Qty) <= 0 Then
        ComponentProblem = "ﬂ„Ì… «·„ﬂÊ¯‰ √ﬂ»— „‰ ’›—."
    End If
End Function

Public Function SetProductComponent(ByVal ProductID As Variant, ByVal ComponentID As Variant, ByVal Qty As Variant, _
                                    Optional ByVal Notes As String = "") As String
    ' A new component of the product, or the quantity of one already there.
    Dim lineID As Long
    SetProductComponent = ComponentProblem(ProductID, ComponentID, Qty)
    If Len(SetProductComponent) > 0 Then Exit Function
    lineID = Nz(DbValue("SELECT ComponentLineID FROM ProductComponents WHERE ProductID = " & CLng(ProductID) & _
                      " AND ComponentID = " & CLng(ComponentID)), 0)
    If lineID = 0 Then
        CurrentDb.Execute "INSERT INTO ProductComponents (ProductID, ComponentID, Quantity, Notes) VALUES (" & CLng(ProductID) & _
                          ", " & CLng(ComponentID) & ", " & Str$(CDbl(CCur(Qty))) & ", " & _
                          IIf(Len(Trim$(Notes)) = 0, "Null", SqlText(Left$(Trim$(Notes), 100))) & ")", dbFailOnError + dbSeeChanges
        LogAction "BOM_ADD", "ProductComponents", CStr(ProductID), "Component=" & ComponentID & " Qty=" & Qty
    Else
        CurrentDb.Execute "UPDATE ProductComponents SET Quantity = " & Str$(CDbl(CCur(Qty))) & ", Notes = " & _
                          IIf(Len(Trim$(Notes)) = 0, "Null", SqlText(Left$(Trim$(Notes), 100))) & " WHERE ComponentLineID = " & lineID, _
                          dbFailOnError + dbSeeChanges
        LogAction "BOM_EDIT", "ProductComponents", CStr(ProductID), "Component=" & ComponentID & " Qty=" & Qty
    End If
End Function

Public Function RemoveProductComponent(ByVal ComponentLineID As Long) As String
    Dim auditBefore As Collection
    If Not HasPermission("ASSEMBLY") Then
        RemoveProductComponent = "·Ì”  ·œÌﬂ ’·«ÕÌ… «· Ã„Ì⁄ Ê«· ’‰Ì⁄."
        Exit Function
    End If
    If Nz(DbValue("SELECT COUNT(*) FROM ProductComponents WHERE ComponentLineID = " & ComponentLineID), 0) = 0 Then Exit Function
    Set auditBefore = AuditSnapshot("ProductComponents", "ComponentLineID", ComponentLineID)
    CurrentDb.Execute "DELETE FROM ProductComponents WHERE ComponentLineID = " & ComponentLineID, dbFailOnError + dbSeeChanges
    AuditDeleted "BOM_DELETE", "ProductComponents", ComponentLineID, auditBefore
End Function

'------------------------------------------------------------------------------
' The assembly order
'------------------------------------------------------------------------------
Public Function AssemblyHeaderProblem(ByVal ProductID As Variant, ByVal Qty As Variant, ByVal WarehouseID As Variant) As String
    If Not HasPermission("ASSEMBLY") Then
        AssemblyHeaderProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «· Ã„Ì⁄ Ê«· ’‰Ì⁄."
    ElseIf Not AssemblyProductOk(ProductID) Then
        AssemblyHeaderProblem = "«Œ — «·’‰› «·„Ã„Û¯⁄ (’‰› Ì «»⁄ «·„Œ“Ê‰)."
    ElseIf BomCount(CLng(ProductID)) = 0 Then
        AssemblyHeaderProblem = "⁄—¯› „ﬂÊ‰«  «·’‰› √Ê·«."
    ElseIf Not IsNumeric(Nz(Qty, "")) Then
        AssemblyHeaderProblem = "«·ﬂ„Ì… «·„ÿ·Ê»  Ã„Ì⁄Â« √ﬂ»— „‰ ’›—."
    ElseIf CCur(Qty) <= 0 Then
        AssemblyHeaderProblem = "«·ﬂ„Ì… «·„ÿ·Ê»  Ã„Ì⁄Â« √ﬂ»— „‰ ’›—."
    Else
        AssemblyHeaderProblem = WarehouseProblem(WarehouseID)
    End If
End Function

Public Sub BuildAssemblyLines(ByVal AssemblyID As Long)
    ' A draft: its lines again from the bill of materials, with the cost at today's averages (an estimate).
    Dim db As DAO.Database, rs As DAO.Recordset, product As Long, q As Currency, i As Long, lineQty As Currency
    Dim lineCost As Currency, total As Currency
    If AssemblyStatus(AssemblyID) <> "DRAFT" Then Exit Sub
    Set db = CurrentDb
    product = DbValue("SELECT ProductID FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID)
    q = DbValue("SELECT Quantity FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID)
    db.Execute "DELETE FROM AssemblyLines WHERE AssemblyID = " & AssemblyID, dbFailOnError + dbSeeChanges
    Set rs = db.OpenRecordset("SELECT c.ComponentID, c.Quantity, p.AverageCost FROM ProductComponents AS c INNER JOIN Products AS p " & _
                              "ON c.ComponentID = p.ProductID WHERE c.ProductID = " & product & " ORDER BY c.ComponentLineID", dbOpenSnapshot)
    Do Until rs.EOF
        i = i + 1
        lineQty = AssemblyLineQty(rs!Quantity, q)
        lineCost = RoundMoney(CDec(lineQty) * CDec(rs!AverageCost), 2)
        total = total + lineCost
        db.Execute "INSERT INTO AssemblyLines (AssemblyID, LineNumber, ComponentID, QtyPer, Quantity, UnitCost, LineCost) VALUES (" & _
                   AssemblyID & ", " & i & ", " & rs!ComponentID & ", " & Str$(CDbl(rs!Quantity)) & ", " & Str$(CDbl(lineQty)) & _
                   ", " & Str$(CDbl(rs!AverageCost)) & ", " & Str$(CDbl(lineCost)) & ")", dbFailOnError + dbSeeChanges
        rs.MoveNext
    Loop
    rs.Close
    db.Execute "UPDATE AssemblyOrders SET ComponentsCost = " & Str$(CDbl(total)) & ", UnitCost = " & _
               Str$(CDbl(AssemblyUnitCost(total, q))) & " WHERE AssemblyID = " & AssemblyID, dbFailOnError + dbSeeChanges
End Sub

Public Function SaveAssemblyOrder(ByVal AssemblyID As Long, ByVal ProductID As Variant, ByVal Qty As Variant, _
                                  ByVal WarehouseID As Variant, ByVal Notes As String, ByRef SavedID As Long) As String
    ' A new draft (AssemblyID = 0) or a draft changed; its lines are built again.
    Dim rs As DAO.Recordset
    SavedID = 0
    SaveAssemblyOrder = AssemblyHeaderProblem(ProductID, Qty, WarehouseID)
    If Len(SaveAssemblyOrder) = 0 And AssemblyID > 0 Then
        If AssemblyStatus(AssemblyID) <> "DRAFT" Then SaveAssemblyOrder = "√„— «· Ã„Ì⁄ €Ì— „ÊÃÊœ √Ê  „  —ÕÌ·Â."
    End If
    If Len(SaveAssemblyOrder) > 0 Then Exit Function
    If AssemblyID = 0 Then
        Set rs = CurrentDb.OpenRecordset("AssemblyOrders", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
        rs.AddNew
        rs!AssemblyNumber = NextNumber("ASSEMBLY")
        rs!AssemblyDate = Now
        rs!Status = "DRAFT"
        rs!ComponentsCost = 0
        rs!UnitCost = 0
        rs!EmployeeID = CurrentUserID()
    Else
        Set rs = CurrentDb.OpenRecordset("SELECT * FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID, dbOpenDynaset, dbSeeChanges)
        rs.Edit
    End If
    rs!ProductID = CLng(ProductID)
    rs!Quantity = CCur(Qty)
    rs!WarehouseID = CLng(WarehouseID)
    rs!Notes = IIf(Len(Trim$(Notes)) = 0, Null, Left$(Trim$(Notes), 255))
    rs.Update
    rs.Bookmark = rs.LastModified
    SavedID = rs!AssemblyID
    rs.Close
    BuildAssemblyLines SavedID
    If AssemblyID = 0 Then
        LogAction "ASSEMBLY_NEW", "AssemblyOrders", CStr(SavedID)
    Else
        LogAction "ASSEMBLY_EDIT", "AssemblyOrders", CStr(SavedID)
    End If
End Function

'------------------------------------------------------------------------------
' Posting, unposting, deleting
'------------------------------------------------------------------------------
Public Function AssemblyPostProblem(ByVal AssemblyID As Long) As String
    Dim product As Variant
    If Not HasPermission("ASSEMBLY") Then
        AssemblyPostProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «· Ã„Ì⁄ Ê«· ’‰Ì⁄."
    ElseIf AssemblyStatus(AssemblyID) <> "DRAFT" Then
        AssemblyPostProblem = "√„— «· Ã„Ì⁄ €Ì— „ÊÃÊœ √Ê  „  —ÕÌ·Â."
    Else
        product = DbValue("SELECT ProductID FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID)
        If Not AssemblyProductOk(product) Then
            AssemblyPostProblem = "«Œ — «·’‰› «·„Ã„Û¯⁄ (’‰› Ì «»⁄ «·„Œ“Ê‰)."
        ElseIf BomCount(CLng(product)) = 0 Then
            AssemblyPostProblem = "⁄—¯› „ﬂÊ‰«  «·’‰› √Ê·«."
        Else
            AssemblyPostProblem = WarehouseProblem(DbValue("SELECT WarehouseID FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID))
            If Len(AssemblyPostProblem) = 0 Then AssemblyPostProblem = ClosedPeriodProblem(Date)
        End If
    End If
End Function

Public Function PostAssembly(ByVal AssemblyID As Long) As String
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, rs As DAO.Recordset, msg As String
    Dim docNo As String, product As Long, q As Currency, wh As Long, prodName As String
    Dim n As Long, ids() As Long, qtys() As Currency, cost As Currency, lineCost As Currency, total As Currency
    msg = AssemblyPostProblem(AssemblyID)
    If Len(msg) > 0 Then
        PostAssembly = msg
        Exit Function
    End If
    BuildAssemblyLines AssemblyID
    product = DbValue("SELECT ProductID FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID)
    q = DbValue("SELECT Quantity FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID)
    wh = DbValue("SELECT WarehouseID FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID)
    docNo = DbValue("SELECT AssemblyNumber FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID)
    prodName = Nz(DbValue("SELECT ProductName FROM Products WHERE ProductID = " & product), "")
    Set rs = CurrentDb.OpenRecordset("SELECT ComponentID, Quantity FROM AssemblyLines WHERE AssemblyID = " & AssemblyID, dbOpenSnapshot)
    Do Until rs.EOF
        ReDim Preserve ids(0 To n)
        ReDim Preserve qtys(0 To n)
        ids(n) = rs!ComponentID
        qtys(n) = rs!Quantity
        n = n + 1
        rs.MoveNext
    Loop
    rs.Close
    msg = CheckStockAvailable(ids, qtys, n, "’—› „ﬂÊ‰«  «· Ã„Ì⁄", wh)
    If Len(msg) > 0 Then
        PostAssembly = msg
        Exit Function
    End If

    On Error GoTo EH
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    Set rs = db.OpenRecordset("SELECT LineID, ComponentID, Quantity, UnitCost, LineCost FROM AssemblyLines WHERE AssemblyID = " & _
                              AssemblyID & " ORDER BY LineNumber", dbOpenDynaset, dbSeeChanges)
    Do Until rs.EOF
        cost = Nz(DbValue("SELECT AverageCost FROM Products WHERE ProductID = " & rs!ComponentID), 0)
        lineCost = RoundMoney(CDec(rs!Quantity) * CDec(cost), 2)
        total = total + lineCost
        rs.Edit
        rs!UnitCost = cost
        rs!LineCost = lineCost
        rs.Update
        ApplyStockMovement db, rs!ComponentID, -rs!Quantity, TT_ASSEMBLY_ISSUE, cost, "ASSEMBLY", AssemblyID, docNo, _
                           Left$(" Ã„Ì⁄ " & prodName, 255), False, wh
        rs.MoveNext
    Loop
    rs.Close
    cost = AssemblyUnitCost(total, q)
    ApplyStockMovement db, product, q, TT_ASSEMBLY_RECEIPT, cost, "ASSEMBLY", AssemblyID, docNo, "", True, wh
    db.Execute "UPDATE AssemblyOrders SET Status = 'POSTED', ComponentsCost = " & Str$(CDbl(total)) & ", UnitCost = " & _
               Str$(CDbl(cost)) & ", AssemblyDate = " & SqlNow() & ", PostedAt = " & SqlNow() & " WHERE AssemblyID = " & AssemblyID, _
               dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    LogAction "ASSEMBLY_POST", "AssemblyOrders", docNo, "Product=" & product & " Qty=" & q & " Warehouse=" & wh
    Exit Function
EH:
    PostAssembly = " ⁄–—  —ÕÌ· √„— «· Ã„Ì⁄: " & Err.Description & " (" & Err.Number & ")"
    If inTrans Then ws.Rollback
End Function

Public Function AssemblyUnpostProblem(ByVal AssemblyID As Long) As String
    If Not HasPermission("ASSEMBLY") Then
        AssemblyUnpostProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «· Ã„Ì⁄ Ê«· ’‰Ì⁄."
    ElseIf AssemblyStatus(AssemblyID) <> "POSTED" Then
        AssemblyUnpostProblem = "√„— «· Ã„Ì⁄ ·Ì” „ı—ÕÛ¯·«."
    Else
        AssemblyUnpostProblem = ClosedPeriodProblem(DbValue("SELECT AssemblyDate FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID))
    End If
End Function

Public Function UnpostAssembly(ByVal AssemblyID As Long) As String
    ' The product leaves the warehouse again, the components come back; each average is taken back with
    ' WeightedAverage of the opposite quantity at the cost of its move. The order is a draft again.
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, rs As DAO.Recordset, cur As DAO.Recordset
    Dim before As Collection, ids(0 To 0) As Long, qtys(0 To 0) As Currency, wh As Long
    UnpostAssembly = AssemblyUnpostProblem(AssemblyID)
    If Len(UnpostAssembly) > 0 Then Exit Function
    ids(0) = DbValue("SELECT ProductID FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID)
    qtys(0) = DbValue("SELECT Quantity FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID)
    wh = DbValue("SELECT WarehouseID FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID)
    UnpostAssembly = CheckStockAvailable(ids, qtys, 1, "≈·€«¡  —ÕÌ· √„— «· Ã„Ì⁄", wh)
    If Len(UnpostAssembly) > 0 Then Exit Function

    On Error GoTo EH
    Set before = AuditSnapshot("AssemblyOrders", "AssemblyID", AssemblyID)
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    Set rs = db.OpenRecordset("SELECT ProductID, Quantity, UnitCost FROM InventoryTransactions WHERE ReferenceType = 'ASSEMBLY' " & _
                              "AND ReferenceID = " & AssemblyID & " ORDER BY TransactionID DESC", dbOpenSnapshot)
    Do Until rs.EOF
        Set cur = db.OpenRecordset("SELECT ProductID, CurrentQuantity, AverageCost, UpdatedAt FROM Products WHERE ProductID = " & _
                                   rs!ProductID, dbOpenDynaset, dbSeeChanges)
        cur.Edit
        cur!AverageCost = WeightedAverage(cur!CurrentQuantity, cur!AverageCost, -rs!Quantity, rs!UnitCost)
        cur!CurrentQuantity = cur!CurrentQuantity - rs!Quantity
        cur!UpdatedAt = Now
        cur.Update
        cur.Close
        rs.MoveNext
    Loop
    rs.Close
    db.Execute "DELETE FROM InventoryTransactions WHERE ReferenceType = 'ASSEMBLY' AND ReferenceID = " & AssemblyID, _
               dbFailOnError + dbSeeChanges
    db.Execute "UPDATE AssemblyOrders SET Status = 'DRAFT', PostedAt = Null WHERE AssemblyID = " & AssemblyID, _
               dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    AuditEdited "ASSEMBLY_UNPOST", "AssemblyOrders", "AssemblyID", AssemblyID, before
    BuildAssemblyLines AssemblyID
    Exit Function
EH:
    UnpostAssembly = " ⁄–— ≈·€«¡ «· —ÕÌ·: " & Err.Description & " (" & Err.Number & ")"
    If inTrans Then ws.Rollback
End Function

Public Function DeleteAssembly(ByVal AssemblyID As Long) As String
    Dim auditBefore As Collection
    If Not HasPermission("ASSEMBLY") Then
        DeleteAssembly = "·Ì”  ·œÌﬂ ’·«ÕÌ… «· Ã„Ì⁄ Ê«· ’‰Ì⁄."
    ElseIf AssemblyStatus(AssemblyID) <> "DRAFT" Then
        DeleteAssembly = "ÌıÕ–› √„— «· Ã„Ì⁄ €Ì— «·„—ÕÛ¯· ›ﬁÿ. √·€ˆ  —ÕÌ·Â √Ê·«."
    End If
    If Len(DeleteAssembly) > 0 Then Exit Function
    Set auditBefore = AuditSnapshot("AssemblyOrders", "AssemblyID", AssemblyID)
    CurrentDb.Execute "DELETE FROM AssemblyLines WHERE AssemblyID = " & AssemblyID, dbFailOnError + dbSeeChanges
    CurrentDb.Execute "DELETE FROM AssemblyOrders WHERE AssemblyID = " & AssemblyID, dbFailOnError + dbSeeChanges
    AuditDeleted "ASSEMBLY_DELETE", "AssemblyOrders", AssemblyID, auditBefore
End Function

'------------------------------------------------------------------------------
' Screen frmAssembly (OpenArgs = a product id)
'------------------------------------------------------------------------------
Public Sub AssemblyLoad(ByVal frm As Access.Form)
    Dim args As String
    Calendar = vbCalGreg
    frm!cboWarehouse.RowSource = Tr("SELECT w.WarehouseID, w.WarehouseName FROM [@Warehouses] AS w WHERE w.IsActive <> 0 " & _
                                    "ORDER BY w.WarehouseID")
    AssemblyRefreshList frm
    args = Nz(frm.OpenArgs, "")
    If IsNumeric(args) And Len(args) > 0 Then
        If CLng(args) > 0 Then frm!cboProduct.Value = CLng(args)
    End If
    AssemblyNew frm
End Sub

Public Sub AssemblyRefreshList(ByVal frm As Access.Form)
    frm!lstOrders.RowSource = Tr("SELECT AssemblyID, AssemblyNumber AS [—ﬁ„ «·√„—], Format(AssemblyDate, 'yyyy/mm/dd') AS [ «—ÌŒ «·√„—], " & _
        "ProductName AS [«·’‰› «·„Ã„Û¯⁄], Quantity AS [«·ﬂ„Ì… «·„Ã„Û¯⁄…], WarehouseName AS [«·„Œ“‰], StatusName AS [Õ«·… «·√„—], " & _
        "ComponentsCost AS [ ﬂ·›… «·„ﬂÊ‰« ] FROM AssemblyListQuery ORDER BY AssemblyID DESC")
End Sub

Public Sub AssemblyRefreshBom(ByVal frm As Access.Form)
    Dim product As Long, wh As Long, info As String
    product = Nz(frm!cboProduct.Value, 0)
    wh = Nz(frm!cboWarehouse.Value, CurrentWarehouseID())
    frm!lstComponents.RowSource = Tr("SELECT ComponentLineID, ComponentCode AS [ﬂÊœ «·„ﬂÊ¯‰], ComponentName AS [«·„ﬂÊ¯‰], " & _
        "UnitName AS [«·ÊÕœ…], Quantity AS [«·ﬂ„Ì… ·ﬁÿ⁄…], AverageCost AS [„ Ê”ÿ «· ﬂ·›…], EstCost AS [«· ﬂ·›… «· ﬁœÌ—Ì…], " & _
        "ComponentStock AS [—’Ìœ «·„ﬂÊ¯‰] FROM ProductComponentQuery WHERE ProductID = " & product & " ORDER BY ComponentLineID")
    If product = 0 Then
        info = "«Œ — «·’‰› «·„Ã„Û¯⁄ ·⁄—÷ „ﬂÊ‰« Â"
    ElseIf BomCount(product) = 0 Then
        info = "·„  ı⁄—Û¯› „ﬂÊ‰«  ·Â–« «·’‰› »⁄œ: √÷› ﬂ· „ﬂÊ¯‰ Êﬂ„Ì Â ·ﬁÿ⁄… Ê«Õœ…"
    Else
        info = " ﬂ·›… «·ﬁÿ⁄… «· ﬁœÌ—Ì… " & Format$(BomCost(product), "#,##0.00") & " " & CurrencyWord() & _
               "   Ì„ﬂ‰  Ã„Ì⁄ " & BuildableQty(product, wh) & " ﬁÿ⁄… „‰ —’Ìœ «·„Œ“‰"
    End If
    frm!lblBomInfo.Caption = Tr(info)
End Sub

Public Sub AssemblyProductChanged(ByVal frm As Access.Form)
    AssemblyRefreshBom frm
End Sub

Public Sub AssemblyPickComponent(ByVal frm As Access.Form)
    Dim lineID As Long
    lineID = Nz(frm!lstComponents.Value, 0)
    If lineID = 0 Then Exit Sub
    frm!cboComponent.Value = DbValue("SELECT ComponentID FROM ProductComponents WHERE ComponentLineID = " & lineID)
    frm!txtCompQty.Value = DbValue("SELECT Quantity FROM ProductComponents WHERE ComponentLineID = " & lineID)
End Sub

Public Sub AssemblySetComponent(ByVal frm As Access.Form)
    Dim msg As String
    msg = SetProductComponent(frm!cboProduct.Value, frm!cboComponent.Value, frm!txtCompQty.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    frm!cboComponent.Value = Null
    frm!txtCompQty.Value = Null
    AssemblyRefreshBom frm
End Sub

Public Sub AssemblyRemoveComponent(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstComponents.Value) Then
        ShowWarning "«Œ — „ﬂÊ¯‰« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("Õ–› «·„ﬂÊ¯‰ «·„Œ «— „‰ „ﬂÊ‰«  «·’‰›ø") Then Exit Sub
    msg = RemoveProductComponent(frm!lstComponents.Value)
    If Len(msg) > 0 Then ShowWarning msg
    AssemblyRefreshBom frm
End Sub

Public Sub AssemblyNew(ByVal frm As Access.Form)
    frm!lstOrders.Value = Null
    frm!cboWarehouse.Value = CurrentWarehouseID()
    frm!txtQty.Value = Null
    frm!txtNotes.Value = Null
    AssemblyRefreshDetail frm
    AssemblyRefreshBom frm
End Sub

Private Sub AssemblyRefreshDetail(ByVal frm As Access.Form)
    Dim doc As Long, info As String
    doc = Nz(frm!lstOrders.Value, 0)
    frm!lstLines.RowSource = Tr("SELECT LineID, ComponentName AS [«·„ﬂÊ¯‰], QtyPer AS [«·ﬂ„Ì… ·ﬁÿ⁄…], Quantity AS [«·ﬂ„Ì… «·„’—Ê›…], " & _
        "UnitCost AS [„ Ê”ÿ «· ﬂ·›…], LineCost AS [ ﬂ·›… «·”ÿ—] FROM AssemblyLineQuery WHERE AssemblyID = " & doc & _
        " ORDER BY LineNumber")
    If doc = 0 Then
        info = "√„— ÃœÌœ: «Œ — «·’‰› Ê«·„Œ“‰ Ê«·ﬂ„Ì… À„ «Õ›Ÿ «·„”Êœ…"
    Else
        info = Nz(DbValue("SELECT AssemblyNumber FROM AssemblyOrders WHERE AssemblyID = " & doc), "") & "   " & _
               Nz(DbValue("SELECT StatusName FROM AssemblyListQuery WHERE AssemblyID = " & doc), "") & "    ﬂ·›… «·ﬁÿ⁄… " & _
               Format$(Nz(DbValue("SELECT UnitCost FROM AssemblyOrders WHERE AssemblyID = " & doc), 0), "#,##0.00##") & " " & CurrencyWord()
    End If
    frm!lblOrderInfo.Caption = Tr(info)
End Sub

Public Sub AssemblyShow(ByVal frm As Access.Form)
    Dim doc As Long, rs As DAO.Recordset
    doc = Nz(frm!lstOrders.Value, 0)
    If doc = 0 Then
        AssemblyRefreshDetail frm
        Exit Sub
    End If
    If AssemblyStatus(doc) = "DRAFT" Then BuildAssemblyLines doc
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM AssemblyOrders WHERE AssemblyID = " & doc, dbOpenSnapshot)
    If Not rs.EOF Then
        frm!cboProduct.Value = rs!ProductID
        frm!cboWarehouse.Value = rs!WarehouseID
        frm!txtQty.Value = rs!Quantity
        frm!txtNotes.Value = rs!Notes
    End If
    rs.Close
    AssemblyRefreshDetail frm
    AssemblyRefreshBom frm
End Sub

Public Sub AssemblySave(ByVal frm As Access.Form)
    Dim msg As String, id As Long
    msg = SaveAssemblyOrder(Nz(frm!lstOrders.Value, 0), frm!cboProduct.Value, frm!txtQty.Value, frm!cboWarehouse.Value, _
                            Nz(frm!txtNotes.Value, ""), id)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    AssemblyAfterChange frm, id
End Sub

Private Sub AssemblyAfterChange(ByVal frm As Access.Form, ByVal doc As Long)
    AssemblyRefreshList frm
    If doc > 0 Then frm!lstOrders.Value = doc
    AssemblyShow frm
End Sub

Public Sub AssemblyPost(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstOrders.Value) Then
        ShowWarning "«Œ — √„—  Ã„Ì⁄ „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo(" —ÕÌ· √„— «· Ã„Ì⁄: ’—› «·„ﬂÊ‰«  „‰ «·„Œ“‰ Ê«” ·«„ «·’‰› »„Ã„Ê⁄  ﬂ·› Â«ø") Then Exit Sub
    msg = PostAssembly(frm!lstOrders.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "—ıÕˆ¯· √„— «· Ã„Ì⁄: ’ı—›  «·„ﬂÊ‰«  Ê«” ı·„ «·’‰›."
    AssemblyAfterChange frm, frm!lstOrders.Value
End Sub

Public Sub AssemblyUnpost(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstOrders.Value) Then
        ShowWarning "«Œ — √„—  Ã„Ì⁄ „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("≈·€«¡  —ÕÌ· √„— «· Ã„Ì⁄: ≈Œ—«Ã «·’‰› Ê≈—Ã«⁄ «·„ﬂÊ‰«  ≈·Ï «·„Œ“‰ø") Then Exit Sub
    msg = UnpostAssembly(frm!lstOrders.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    AssemblyAfterChange frm, frm!lstOrders.Value
End Sub

Public Sub AssemblyDelete(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstOrders.Value) Then
        ShowWarning "«Œ — √„—  Ã„Ì⁄ „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("Õ–› „”Êœ… √„— «· Ã„Ì⁄ «·„Œ «—ø") Then Exit Sub
    msg = DeleteAssembly(frm!lstOrders.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    AssemblyRefreshList frm
    AssemblyNew frm
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckAsm(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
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

Private Function AsmTestProduct(ByVal Code As String, ByVal ProdName As String, ByVal Qty As Currency, ByVal AvgCost As Currency) As Long
    CurrentDb.Execute "INSERT INTO Products (ProductCode, Barcode, ProductName, CategoryID, UnitID, SellingPrice, PurchasePrice, " & _
                      "CurrentQuantity, AverageCost) VALUES (" & SqlText(Code) & ", " & SqlText(Code) & ", " & SqlText(ProdName) & ", " & _
                      Nz(DbValue("SELECT Min(CategoryID) FROM Categories"), 1) & ", " & Nz(DbValue("SELECT Min(UnitID) FROM Units"), 1) & _
                      ", 100, " & Str$(CDbl(AvgCost)) & ", " & Str$(CDbl(Qty)) & ", " & Str$(CDbl(AvgCost)) & ")", dbFailOnError + dbSeeChanges
    AsmTestProduct = DbValue("SELECT ProductID FROM Products WHERE ProductCode = " & SqlText(Code))
    If Qty > 0 Then
        CurrentDb.Execute "INSERT INTO InventoryTransactions (TransactionDate, ProductID, TransactionTypeID, Quantity, UnitCost, " & _
                          "QuantityAfter, ReferenceType, WarehouseID) VALUES (" & SqlNow() & ", " & AsmTestProduct & ", 5, " & _
                          Str$(CDbl(Qty)) & ", " & Str$(CDbl(AvgCost)) & ", " & Str$(CDbl(Qty)) & ", 'MANUAL', 1)", dbFailOnError + dbSeeChanges
    End If
End Function

Public Function TestAssembly() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim kit As Long, partA As Long, partB As Long, doc As Long
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    Debug.Print "=== TestAssembly  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckAsm AssemblyLineQty(2, 3) = 6 And AssemblyLineQty(0.25, 3) = 0.75, "ﬂ„Ì… «·”ÿ— = «·ﬂ„Ì… ·ﬁÿ⁄… x «·ﬂ„Ì…", passed, failed, Report
    CheckAsm AssemblyUnitCost(100, 3) = 33.3333 And AssemblyUnitCost(10, 0) = 0, " ﬂ·›… «·ﬁÿ⁄… »√—»⁄ „‰«“·", passed, failed, Report

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    kit = AsmTestProduct("TEST-ASM-K", "TEST ÿﬁ„", 0, 0)
    partA = AsmTestProduct("TEST-ASM-A", "TEST „ﬂÊ¯‰ √", 10, 4)
    partB = AsmTestProduct("TEST-ASM-B", "TEST „ﬂÊ¯‰ »", 10, 1.5)
    CheckAsm Len(SetProductComponent(kit, kit, 1)) > 0, "«·’‰› ·« ÌﬂÊ‰ „ﬂÊ¯‰« ·‰›”Â", passed, failed, Report
    CheckAsm Len(SetProductComponent(kit, partA, 0)) > 0, "ﬂ„Ì… «·„ﬂÊ¯‰ √ﬂ»— „‰ ’›—", passed, failed, Report
    msg = SetProductComponent(kit, partA, 2)
    If Len(msg) = 0 Then msg = SetProductComponent(kit, partB, 1)
    CheckAsm Len(msg) = 0 And BomCount(kit) = 2, "„ﬂÊ‰«  «·ÿﬁ„ " & msg, passed, failed, Report
    CheckAsm Len(SetProductComponent(partA, kit, 1)) > 0, "·« Õ·ﬁ…: «·ÿﬁ„ ·« ÌﬂÊ‰ „ﬂÊ¯‰« ·„ﬂÊ¯‰Â", passed, failed, Report
    CheckAsm BomCost(kit) = 9.5 And BuildableQty(kit, 1) = 5, "«· ﬂ·›… «· ﬁœÌ—Ì… 9.5 Ê Ã„Ì⁄ 5 ﬁÿ⁄ „„ﬂ‰", passed, failed, Report
    CheckAsm Len(SaveAssemblyOrder(0, kit, 0, 1, "", doc)) > 0, "«·ﬂ„Ì… «·„ÿ·Ê»  Ã„Ì⁄Â« √ﬂ»— „‰ ’›—", passed, failed, Report
    msg = SaveAssemblyOrder(0, kit, 3, 1, "TEST", doc)
    CheckAsm Len(msg) = 0 And doc > 0 And Nz(DbValue("SELECT Count(*) FROM AssemblyLines WHERE AssemblyID = " & doc), 0) = 2, _
             "„”Êœ… √„— «· Ã„Ì⁄ Ê√”ÿ—Â« " & msg, passed, failed, Report
    msg = PostAssembly(doc)
    CheckAsm Len(msg) = 0 And AssemblyStatus(doc) = "POSTED", "«· —ÕÌ· " & msg, passed, failed, Report
    CheckAsm DbValue("SELECT CurrentQuantity FROM Products WHERE ProductID = " & partA) = 4 And _
             DbValue("SELECT CurrentQuantity FROM Products WHERE ProductID = " & partB) = 7, "’—› «·„ﬂÊ‰« ", passed, failed, Report
    CheckAsm DbValue("SELECT CurrentQuantity FROM Products WHERE ProductID = " & kit) = 3 And _
             DbValue("SELECT AverageCost FROM Products WHERE ProductID = " & kit) = 9.5 And _
             DbValue("SELECT ComponentsCost FROM AssemblyOrders WHERE AssemblyID = " & doc) = 28.5, _
             "«” ·«„ «·ÿﬁ„ »„Ã„Ê⁄  ﬂ·›… «·„ﬂÊ‰« ", passed, failed, Report
    CheckAsm Nz(DbValue("SELECT Sum(Quantity * UnitCost) FROM InventoryTransactions WHERE ReferenceType = 'ASSEMBLY' AND " & _
                        "ReferenceID = " & doc), 1) = 0, "ﬁÌ„… «·„Œ“‰ ·«   €Ì—", passed, failed, Report
    CheckAsm Len(DeleteAssembly(doc)) > 0, "«·„—ÕÛ¯· ·« ÌıÕ–›", passed, failed, Report
    msg = UnpostAssembly(doc)
    CheckAsm Len(msg) = 0 And AssemblyStatus(doc) = "DRAFT" And DbValue("SELECT CurrentQuantity FROM Products WHERE ProductID = " & kit) = 0 And _
             DbValue("SELECT CurrentQuantity FROM Products WHERE ProductID = " & partA) = 10 And _
             DbValue("SELECT AverageCost FROM Products WHERE ProductID = " & partA) = 4, "≈·€«¡ «· —ÕÌ· Ì—Ã⁄ «·√—’œ… " & msg, _
             passed, failed, Report
    msg = DeleteAssembly(doc)
    CheckAsm Len(msg) = 0 And AssemblyStatus(doc) = "", "Õ–› «·„”Êœ… " & msg, passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckAsm False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  «· Ã„Ì⁄ Ê«· ’‰Ì⁄ ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestAssembly"
        TestAssembly = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, "TestAssembly"
    End If
End Function
