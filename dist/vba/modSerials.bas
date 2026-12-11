Attribute VB_Name = "modSerials"
'==============================================================================
' modSerials  -  Retail Store Management System
'
' Serial numbers, warranty and repairs (docs/119, module 10 of docs/69). The same rules live in Python
' (tools/serial_reference.py) and C# (RetailStore.Data/Services/SerialService.cs).
'   A product marked Products.HasSerial has one row of ProductSerials per piece. The serials are received
'   (typed or scanned, one per line, all or nothing, optionally with the purchase invoice that brought them:
'   the product must be on it), then linked to a sales invoice that has the product: each becomes SOLD to the
'   customer of the invoice on its date, and its warranty ends Products.WarrantyMonths months later (0 = none).
'   The serials of an invoice never pass the pieces of the product on it (Quantity x UnitFactor). A serial that
'   comes back (a sales return) is put back in stock with a note. Only a serial in stock without repairs is deleted.
'   The serials are not part of the sale posting: the POS, the web and the devices sell as before, and the screen
'   lists the invoices whose pieces have no serials yet (SerialsMissingQuery).
'   A repair request (SerialRepairs, sequence RPR-) is OPEN -> DONE (result and cost) -> DELIVERED; it is in the
'   warranty when the serial was sold and its warranty has not ended on the day the request is opened.
'   No journal entry: a repair paid by the customer is a sale of a service product.
'==============================================================================
Option Compare Database
Option Explicit

Private Const SERIALS_FORM As String = "frmSerials"

'------------------------------------------------------------------------------
' The rules
'------------------------------------------------------------------------------
Public Function SerialList(ByVal SerialsText As String) As Collection
    ' The serials typed: one per line, spaces around them dropped, empty lines skipped.
    Dim parts() As String, i As Long, one As String
    Set SerialList = New Collection
    SerialsText = Replace(Replace(SerialsText, vbCrLf, vbLf), vbCr, vbLf)
    parts = Split(SerialsText, vbLf)
    For i = LBound(parts) To UBound(parts)
        one = Trim$(Replace(parts(i), vbTab, " "))
        If Len(one) > 0 Then SerialList.Add one
    Next i
End Function

Public Function SerialDuplicate(ByVal Serials As Collection) As String
    ' The first serial typed twice (letters compared without case), else "".
    Dim i As Long, j As Long
    For i = 1 To Serials.Count
        For j = i + 1 To Serials.Count
            If StrComp(Serials(i), Serials(j), vbTextCompare) = 0 Then
                SerialDuplicate = Serials(i)
                Exit Function
            End If
        Next j
    Next i
End Function

Public Function WarrantyEnd(ByVal SaleDate As Date, ByVal Months As Long) As Variant
    ' The last day of the warranty: the sale date plus the months of the product, Null without a warranty.
    If Months <= 0 Then
        WarrantyEnd = Null
    Else
        WarrantyEnd = DateAdd("m", Months, DateValue(SaleDate))
    End If
End Function

Public Function InWarrantyOn(ByVal WarrantyUntil As Variant, ByVal OnDate As Date) As Boolean
    If IsNull(WarrantyUntil) Then Exit Function
    InWarrantyOn = (DateValue(OnDate) <= DateValue(WarrantyUntil))
End Function

Public Function SerialPiecesLeft(ByVal InvoiceID As Long, ByVal ProductID As Long) As Double
    ' The pieces of the product on the invoice that have no serial yet.
    Dim pieces As Double, linked As Long
    pieces = Nz(DbValue("SELECT Sum(Quantity * UnitFactor) FROM SalesInvoiceDetails WHERE SalesInvoiceID = " & InvoiceID & _
                        " AND ProductID = " & ProductID), 0)
    linked = Nz(DbValue("SELECT Count(*) FROM ProductSerials WHERE SalesInvoiceID = " & InvoiceID & _
                        " AND ProductID = " & ProductID), 0)
    SerialPiecesLeft = pieces - linked
    If SerialPiecesLeft < 0 Then SerialPiecesLeft = 0
End Function

Public Function SerialSettingsProblem(ByVal ProductID As Long, ByVal WarrantyMonths As Variant) As String
    ' The two settings of a product kept on this screen: tracked by serial, and its warranty.
    If Not CanScreenAction(SERIALS_FORM, "EDIT", True) Then
        SerialSettingsProblem = "·«  „·ﬂ ’·«ÕÌ… «· ⁄œÌ· ›Ì ‘«‘… «·√—ﬁ«„ «· ”·”·Ì…."
    ElseIf ProductID <= 0 Then
        SerialSettingsProblem = "«Œ — «·’‰›."
    ElseIf Not IsNumeric(Nz(WarrantyMonths, 0)) Then
        SerialSettingsProblem = "„œ… «·÷„«‰ ·«  ﬂÊ‰ ”«·»…"
    ElseIf Nz(WarrantyMonths, 0) < 0 Or Nz(WarrantyMonths, 0) <> Int(Nz(WarrantyMonths, 0)) Then
        SerialSettingsProblem = "„œ… «·÷„«‰ ·«  ﬂÊ‰ ”«·»…"
    End If
End Function

Public Function SaveSerialSettings(ByVal ProductID As Long, ByVal HasSerial As Boolean, ByVal WarrantyMonths As Variant) As String
    Dim auditBefore As Collection, flag As String
    SaveSerialSettings = SerialSettingsProblem(ProductID, WarrantyMonths)
    If Len(SaveSerialSettings) > 0 Then Exit Function
    On Error GoTo EH
    flag = "False"
    If HasSerial Then flag = "True"
    Set auditBefore = AuditSnapshot("Products", "ProductID", ProductID)
    CurrentDb.Execute "UPDATE Products SET HasSerial = " & flag & ", WarrantyMonths = " & CLng(Nz(WarrantyMonths, 0)) & _
                      " WHERE ProductID = " & ProductID, dbFailOnError + dbSeeChanges
    AuditEdited "EDIT", "Products", "ProductID", ProductID, auditBefore
    Exit Function
EH:
    SaveSerialSettings = " ⁄–¯— Õ›Ÿ ≈⁄œ«œ«  «·’‰›: " & Err.Description
End Function

Private Function SerialIDOf(ByVal ProductID As Long, ByVal SerialNo As String) As Long
    SerialIDOf = Nz(DbValue("SELECT SerialID FROM ProductSerials WHERE ProductID = " & ProductID & _
                            " AND SerialNo = " & SqlText(SerialNo)), 0)
End Function

'------------------------------------------------------------------------------
' Receiving the serials of a product
'------------------------------------------------------------------------------
Public Function ReceiveSerialsProblem(ByVal ProductID As Long, ByVal SerialsText As String, _
                                      ByVal PurchaseInvoiceID As Long) As String
    Dim serials As Collection, i As Long, one As String
    If Not CanScreenAction(SERIALS_FORM, "ADD", True) Then
        ReceiveSerialsProblem = "·«  „·ﬂ ’·«ÕÌ… «·≈÷«›… ›Ì ‘«‘… «·√—ﬁ«„ «· ”·”·Ì…."
        Exit Function
    End If
    If ProductID <= 0 Then
        ReceiveSerialsProblem = "«Œ — «·’‰›."
        Exit Function
    End If
    If Nz(DbValue("SELECT HasSerial FROM Products WHERE ProductID = " & ProductID), 0) = 0 Then
        ReceiveSerialsProblem = "«·’‰› ·« Ìı  »⁄ »«·—ﬁ„ «· ”·”·Ì: ⁄·¯„ ´Ìı  »⁄ »«·—ﬁ„ «· ”·”·Ìª ›Ì ‘«‘… «·√—ﬁ«„ «· ”·”·Ì…."
        Exit Function
    End If
    Set serials = SerialList(SerialsText)
    If serials.Count = 0 Then
        ReceiveSerialsProblem = "«ﬂ » «·√—ﬁ«„ «· ”·”·Ì…: —ﬁ„ ›Ì ﬂ· ”ÿ—."
        Exit Function
    End If
    For i = 1 To serials.Count
        one = serials(i)
        If Len(one) > 50 Then
            ReceiveSerialsProblem = "«·—ﬁ„ «· ”·”·Ì √ÿÊ· „‰ 50 Õ—›«: " & one
            Exit Function
        End If
    Next i
    one = SerialDuplicate(serials)
    If Len(one) > 0 Then
        ReceiveSerialsProblem = "«·—ﬁ„ „ﬂ—— ›Ì «·ﬁ«∆„…: " & one
        Exit Function
    End If
    For i = 1 To serials.Count
        If SerialIDOf(ProductID, serials(i)) > 0 Then
            ReceiveSerialsProblem = "«·—ﬁ„ „”Ã· „‰ ﬁ»· ·Â–« «·’‰›: " & serials(i)
            Exit Function
        End If
    Next i
    If PurchaseInvoiceID > 0 Then
        If IsNull(DbValue("SELECT TOP 1 ProductID FROM PurchaseInvoiceDetails WHERE PurchaseInvoiceID = " & _
                          PurchaseInvoiceID & " AND ProductID = " & ProductID)) Then
            ReceiveSerialsProblem = "«·’‰› ·Ì” ›Ì ›« Ê—… «·‘—«¡ «·„Œ «—…."
        End If
    End If
End Function

Public Function ReceiveSerials(ByVal ProductID As Long, ByVal SerialsText As String, ByVal PurchaseInvoiceID As Long, _
                               ByRef Added As Long) As String
    Dim db As DAO.Database, ws As DAO.Workspace, rs As DAO.Recordset, inTrans As Boolean, serials As Collection
    Dim i As Long
    Added = 0
    ReceiveSerials = ReceiveSerialsProblem(ProductID, SerialsText, PurchaseInvoiceID)
    If Len(ReceiveSerials) > 0 Then Exit Function
    Set serials = SerialList(SerialsText)
    On Error GoTo EH
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    Set rs = db.OpenRecordset("ProductSerials", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    For i = 1 To serials.Count
        rs.AddNew
        rs!ProductID = ProductID
        rs!SerialNo = serials(i)
        rs!Status = "IN_STOCK"
        If PurchaseInvoiceID > 0 Then rs!PurchaseInvoiceID = PurchaseInvoiceID
        rs!ReceivedDate = Now()
        rs!EmployeeID = CurrentUserID()
        rs.Update
    Next i
    rs.Close
    ws.CommitTrans
    inTrans = False
    Added = serials.Count
    LogAction "SERIAL_RECEIVE", "ProductSerials", CStr(ProductID), Added & ""
    Exit Function
EH:
    ReceiveSerials = " ⁄–¯— Õ›Ÿ «·√—ﬁ«„ «· ”·”·Ì…: " & Err.Description
    Added = 0
    If inTrans Then ws.Rollback
End Function

'------------------------------------------------------------------------------
' Linking serials to a sales invoice
'------------------------------------------------------------------------------
Public Function SellSerialsProblem(ByVal InvoiceID As Long, ByVal ProductID As Long, ByVal SerialsText As String) As String
    Dim serials As Collection, i As Long, one As String, id As Long, piecesLeft As Double
    If Not CanScreenAction(SERIALS_FORM, "EDIT", True) Then
        SellSerialsProblem = "·«  „·ﬂ ’·«ÕÌ… «· ⁄œÌ· ›Ì ‘«‘… «·√—ﬁ«„ «· ”·”·Ì…."
        Exit Function
    End If
    If ProductID <= 0 Then
        SellSerialsProblem = "«Œ — «·’‰›."
        Exit Function
    End If
    If InvoiceID <= 0 Then
        SellSerialsProblem = "«Œ — ›« Ê—… «·»Ì⁄."
        Exit Function
    End If
    If IsNull(DbValue("SELECT TOP 1 ProductID FROM SalesInvoiceDetails WHERE SalesInvoiceID = " & InvoiceID & _
                      " AND ProductID = " & ProductID)) Then
        SellSerialsProblem = "«·’‰› ·Ì” ›Ì ›« Ê—… «·»Ì⁄ «·„Œ «—…."
        Exit Function
    End If
    Set serials = SerialList(SerialsText)
    If serials.Count = 0 Then
        SellSerialsProblem = "«ﬂ » «·√—ﬁ«„ «· ”·”·Ì…: —ﬁ„ ›Ì ﬂ· ”ÿ—."
        Exit Function
    End If
    one = SerialDuplicate(serials)
    If Len(one) > 0 Then
        SellSerialsProblem = "«·—ﬁ„ „ﬂ—— ›Ì «·ﬁ«∆„…: " & one
        Exit Function
    End If
    For i = 1 To serials.Count
        one = serials(i)
        id = SerialIDOf(ProductID, one)
        If id = 0 Then
            SellSerialsProblem = "«·—ﬁ„ €Ì— „”Ã· ·Â–« «·’‰›: " & one
            Exit Function
        End If
        If Nz(DbValue("SELECT Status FROM ProductSerials WHERE SerialID = " & id), "") <> "IN_STOCK" Then
            SellSerialsProblem = "«·—ﬁ„ „»«⁄ „‰ ﬁ»·: " & one
            Exit Function
        End If
    Next i
    piecesLeft = SerialPiecesLeft(InvoiceID, ProductID)
    If serials.Count > piecesLeft Then
        SellSerialsProblem = "⁄œœ «·√—ﬁ«„ √ﬂ»— „‰ ﬁÿ⁄ «·’‰› «·»«ﬁÌ… »·« √—ﬁ«„ ›Ì «·›« Ê—… (" & piecesLeft & ")."
    End If
End Function

Public Function SellSerials(ByVal InvoiceID As Long, ByVal ProductID As Long, ByVal SerialsText As String, _
                            ByRef Linked As Long) As String
    Dim db As DAO.Database, ws As DAO.Workspace, inTrans As Boolean, serials As Collection, i As Long
    Dim saleDate As Date, customer As Long, months As Long, untilDay As Variant, untilSql As String
    Linked = 0
    SellSerials = SellSerialsProblem(InvoiceID, ProductID, SerialsText)
    If Len(SellSerials) > 0 Then Exit Function
    Set serials = SerialList(SerialsText)
    On Error GoTo EH
    saleDate = DateValue(DbValue("SELECT InvoiceDate FROM SalesInvoices WHERE SalesInvoiceID = " & InvoiceID))
    customer = Nz(DbValue("SELECT CustomerID FROM SalesInvoices WHERE SalesInvoiceID = " & InvoiceID), 0)
    months = Nz(DbValue("SELECT WarrantyMonths FROM Products WHERE ProductID = " & ProductID), 0)
    untilDay = WarrantyEnd(saleDate, months)
    untilSql = "Null"
    If Not IsNull(untilDay) Then untilSql = SqlDate(untilDay)
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    For i = 1 To serials.Count
        db.Execute "UPDATE ProductSerials SET Status = 'SOLD', SalesInvoiceID = " & InvoiceID & ", SoldDate = " & _
                   SqlDate(saleDate) & ", CustomerID = " & customer & ", WarrantyUntil = " & untilSql & _
                   " WHERE SerialID = " & SerialIDOf(ProductID, serials(i)) & " AND Status = 'IN_STOCK'", _
                   dbFailOnError + dbSeeChanges
        If db.RecordsAffected <> 1 Then Err.Raise vbObjectError + 119, , "«·—ﬁ„ „»«⁄ „‰ ﬁ»·: " & serials(i)
    Next i
    ws.CommitTrans
    inTrans = False
    Linked = serials.Count
    LogAction "SERIAL_SELL", "ProductSerials", CStr(InvoiceID), ProductID & " x " & Linked
    Exit Function
EH:
    SellSerials = " ⁄–¯— —»ÿ «·√—ﬁ«„ »«·›« Ê—…: " & Err.Description
    Linked = 0
    If inTrans Then ws.Rollback
End Function

'------------------------------------------------------------------------------
' Back in stock, delete
'------------------------------------------------------------------------------
Private Function OpenRepairOf(ByVal SerialID As Long) As Boolean
    OpenRepairOf = Not IsNull(DbValue("SELECT TOP 1 RepairID FROM SerialRepairs WHERE SerialID = " & SerialID & _
                                      " AND Status <> 'DELIVERED'"))
End Function

Public Function ReturnSerialProblem(ByVal SerialID As Long) As String
    If Not CanScreenAction(SERIALS_FORM, "EDIT", True) Then
        ReturnSerialProblem = "·«  „·ﬂ ’·«ÕÌ… «· ⁄œÌ· ›Ì ‘«‘… «·√—ﬁ«„ «· ”·”·Ì…."
    ElseIf IsNull(DbValue("SELECT SerialID FROM ProductSerials WHERE SerialID = " & SerialID)) Then
        ReturnSerialProblem = "«Œ — —ﬁ„«  ”·”·Ì« „‰ «·ﬁ«∆„…."
    ElseIf Nz(DbValue("SELECT Status FROM ProductSerials WHERE SerialID = " & SerialID), "") <> "SOLD" Then
        ReturnSerialProblem = "«·—ﬁ„ ›Ì «·„Œ“Ê‰ „‰ ﬁ»·."
    ElseIf OpenRepairOf(SerialID) Then
        ReturnSerialProblem = "··—ﬁ„ ÿ·» ’Ì«‰… ·„ Ìı”·Û¯„ »⁄œ."
    End If
End Function

Public Function ReturnSerial(ByVal SerialID As Long, ByVal Notes As String) As String
    ' A serial that came back: in stock again, the sale left in the note.
    Dim auditBefore As Collection, note As String
    ReturnSerial = ReturnSerialProblem(SerialID)
    If Len(ReturnSerial) > 0 Then Exit Function
    On Error GoTo EH
    note = "√ı—Ã⁄ „‰ «·›« Ê—… " & Nz(DbValue("SELECT h.InvoiceNumber FROM ProductSerials AS s INNER JOIN SalesInvoices AS h " & _
           "ON s.SalesInvoiceID = h.SalesInvoiceID WHERE s.SerialID = " & SerialID), "")
    If Len(Trim$(Notes)) > 0 Then note = note & ": " & Trim$(Notes)
    Set auditBefore = AuditSnapshot("ProductSerials", "SerialID", SerialID)
    CurrentDb.Execute "UPDATE ProductSerials SET Status = 'IN_STOCK', SalesInvoiceID = Null, SoldDate = Null, " & _
                      "CustomerID = Null, WarrantyUntil = Null, Notes = " & SqlText(Left$(note, 255)) & _
                      " WHERE SerialID = " & SerialID, dbFailOnError + dbSeeChanges
    AuditEdited "SERIAL_RETURN", "ProductSerials", "SerialID", SerialID, auditBefore
    Exit Function
EH:
    ReturnSerial = " ⁄–¯— ≈—Ã«⁄ «·—ﬁ„ ··„Œ“Ê‰: " & Err.Description
End Function

Public Function DeleteSerialProblem(ByVal SerialID As Long) As String
    If Not CanScreenAction(SERIALS_FORM, "DELETE", True) Then
        DeleteSerialProblem = "·«  „·ﬂ ’·«ÕÌ… «·Õ–› ›Ì ‘«‘… «·√—ﬁ«„ «· ”·”·Ì…."
    ElseIf IsNull(DbValue("SELECT SerialID FROM ProductSerials WHERE SerialID = " & SerialID)) Then
        DeleteSerialProblem = "«Œ — —ﬁ„«  ”·”·Ì« „‰ «·ﬁ«∆„…."
    ElseIf Nz(DbValue("SELECT Status FROM ProductSerials WHERE SerialID = " & SerialID), "") <> "IN_STOCK" Then
        DeleteSerialProblem = "·« ÌıÕ–› —ﬁ„ „»«⁄: √—Ã⁄Â ··„Œ“Ê‰ √Ê·«."
    ElseIf Not IsNull(DbValue("SELECT TOP 1 RepairID FROM SerialRepairs WHERE SerialID = " & SerialID)) Then
        DeleteSerialProblem = "··—ﬁ„ ÿ·»«  ’Ì«‰…° ›·« ÌıÕ–›."
    End If
End Function

Public Function DeleteSerial(ByVal SerialID As Long) As String
    Dim auditBefore As Collection
    DeleteSerial = DeleteSerialProblem(SerialID)
    If Len(DeleteSerial) > 0 Then Exit Function
    On Error GoTo EH
    Set auditBefore = AuditSnapshot("ProductSerials", "SerialID", SerialID)
    CurrentDb.Execute "DELETE FROM ProductSerials WHERE SerialID = " & SerialID, dbFailOnError + dbSeeChanges
    AuditDeleted "SERIAL_DELETE", "ProductSerials", SerialID, auditBefore
    Exit Function
EH:
    DeleteSerial = " ⁄–¯— Õ–› «·—ﬁ„: " & Err.Description
End Function

'------------------------------------------------------------------------------
' Repairs
'------------------------------------------------------------------------------
Public Function OpenRepairProblem(ByVal SerialID As Long, ByVal Problem As String) As String
    If Not CanScreenAction(SERIALS_FORM, "ADD", True) Then
        OpenRepairProblem = "·«  „·ﬂ ’·«ÕÌ… «·≈÷«›… ›Ì ‘«‘… «·√—ﬁ«„ «· ”·”·Ì…."
    ElseIf IsNull(DbValue("SELECT SerialID FROM ProductSerials WHERE SerialID = " & SerialID)) Then
        OpenRepairProblem = "«Œ — —ﬁ„«  ”·”·Ì« „‰ «·ﬁ«∆„…."
    ElseIf Len(Trim$(Problem)) = 0 Then
        OpenRepairProblem = "«ﬂ » «·⁄ÿ·."
    ElseIf OpenRepairOf(SerialID) Then
        OpenRepairProblem = "··—ﬁ„ ÿ·» ’Ì«‰… ·„ Ìı”·Û¯„ »⁄œ."
    End If
End Function

Public Function OpenRepair(ByVal SerialID As Long, ByVal Problem As String, ByRef RepairNumber As String) As String
    Dim db As DAO.Database, ws As DAO.Workspace, rs As DAO.Recordset, inTrans As Boolean, inside As Boolean
    RepairNumber = ""
    OpenRepair = OpenRepairProblem(SerialID, Problem)
    If Len(OpenRepair) > 0 Then Exit Function
    On Error GoTo EH
    If Nz(DbValue("SELECT Status FROM ProductSerials WHERE SerialID = " & SerialID), "") = "SOLD" Then
        inside = InWarrantyOn(DbValue("SELECT WarrantyUntil FROM ProductSerials WHERE SerialID = " & SerialID), Date)
    End If
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    RepairNumber = NextNumber("SERIAL_REPAIR")
    Set rs = db.OpenRecordset("SerialRepairs", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    rs.AddNew
    rs!RepairNumber = RepairNumber
    rs!SerialID = SerialID
    rs!ReceivedDate = Now()
    rs!Problem = Left$(Trim$(Problem), 255)
    rs!InWarranty = inside
    rs!Status = "OPEN"
    rs!Cost = 0
    rs!EmployeeID = CurrentUserID()
    rs.Update
    rs.Close
    ws.CommitTrans
    inTrans = False
    LogAction "SERIAL_REPAIR", "SerialRepairs", RepairNumber, IIf(inside, "IN", "OUT")
    Exit Function
EH:
    OpenRepair = " ⁄–¯— Õ›Ÿ ÿ·» «·’Ì«‰…: " & Err.Description
    RepairNumber = ""
    If inTrans Then ws.Rollback
End Function

Private Function RepairStatus(ByVal RepairID As Long) As String
    RepairStatus = Nz(DbValue("SELECT Status FROM SerialRepairs WHERE RepairID = " & RepairID), "")
End Function

Public Function FinishRepairProblem(ByVal RepairID As Long, ByVal Result As String, ByVal Cost As Currency) As String
    If Not CanScreenAction(SERIALS_FORM, "EDIT", True) Then
        FinishRepairProblem = "·«  „·ﬂ ’·«ÕÌ… «· ⁄œÌ· ›Ì ‘«‘… «·√—ﬁ«„ «· ”·”·Ì…."
    ElseIf Len(RepairStatus(RepairID)) = 0 Then
        FinishRepairProblem = "«Œ — ÿ·» ’Ì«‰… „‰ «·ﬁ«∆„…."
    ElseIf RepairStatus(RepairID) <> "OPEN" Then
        FinishRepairProblem = "«·ÿ·» ·Ì” „› ÊÕ«."
    ElseIf Len(Trim$(Result)) = 0 Then
        FinishRepairProblem = "«ﬂ » ‰ ÌÃ… «·≈’·«Õ."
    ElseIf Cost < 0 Then
        FinishRepairProblem = "«· ﬂ·›… ·«  ﬂÊ‰ ”«·»…."
    End If
End Function

Public Function FinishRepair(ByVal RepairID As Long, ByVal Result As String, ByVal Cost As Currency) As String
    Dim auditBefore As Collection
    FinishRepair = FinishRepairProblem(RepairID, Result, Cost)
    If Len(FinishRepair) > 0 Then Exit Function
    On Error GoTo EH
    Set auditBefore = AuditSnapshot("SerialRepairs", "RepairID", RepairID)
    CurrentDb.Execute "UPDATE SerialRepairs SET Status = 'DONE', Result = " & SqlText(Left$(Trim$(Result), 255)) & _
                      ", Cost = " & Str$(CDbl(Cost)) & ", DoneDate = " & SqlNow() & " WHERE RepairID = " & RepairID, _
                      dbFailOnError + dbSeeChanges
    AuditEdited "SERIAL_REPAIR_DONE", "SerialRepairs", "RepairID", RepairID, auditBefore
    Exit Function
EH:
    FinishRepair = " ⁄–¯— Õ›Ÿ ‰ ÌÃ… «·≈’·«Õ: " & Err.Description
End Function

Public Function DeliverRepairProblem(ByVal RepairID As Long) As String
    If Not CanScreenAction(SERIALS_FORM, "EDIT", True) Then
        DeliverRepairProblem = "·«  „·ﬂ ’·«ÕÌ… «· ⁄œÌ· ›Ì ‘«‘… «·√—ﬁ«„ «· ”·”·Ì…."
    ElseIf Len(RepairStatus(RepairID)) = 0 Then
        DeliverRepairProblem = "«Œ — ÿ·» ’Ì«‰… „‰ «·ﬁ«∆„…."
    ElseIf RepairStatus(RepairID) <> "DONE" Then
        DeliverRepairProblem = "”·ˆ¯„ «·ÿ·» »⁄œ ≈‰Â«¡ «·≈’·«Õ."
    End If
End Function

Public Function DeliverRepair(ByVal RepairID As Long) As String
    Dim auditBefore As Collection
    DeliverRepair = DeliverRepairProblem(RepairID)
    If Len(DeliverRepair) > 0 Then Exit Function
    On Error GoTo EH
    Set auditBefore = AuditSnapshot("SerialRepairs", "RepairID", RepairID)
    CurrentDb.Execute "UPDATE SerialRepairs SET Status = 'DELIVERED', DeliveredDate = " & SqlNow() & _
                      " WHERE RepairID = " & RepairID, dbFailOnError + dbSeeChanges
    AuditEdited "SERIAL_REPAIR_DELIVER", "SerialRepairs", "RepairID", RepairID, auditBefore
    Exit Function
EH:
    DeliverRepair = " ⁄–¯—  ”·Ì„ «·ÿ·»: " & Err.Description
End Function

Public Function DeleteRepairProblem(ByVal RepairID As Long) As String
    If Not CanScreenAction(SERIALS_FORM, "DELETE", True) Then
        DeleteRepairProblem = "·«  „·ﬂ ’·«ÕÌ… «·Õ–› ›Ì ‘«‘… «·√—ﬁ«„ «· ”·”·Ì…."
    ElseIf Len(RepairStatus(RepairID)) = 0 Then
        DeleteRepairProblem = "«Œ — ÿ·» ’Ì«‰… „‰ «·ﬁ«∆„…."
    ElseIf RepairStatus(RepairID) <> "OPEN" Then
        DeleteRepairProblem = "·« ÌıÕ–› ≈·« ÿ·» „› ÊÕ."
    End If
End Function

Public Function DeleteRepair(ByVal RepairID As Long) As String
    Dim auditBefore As Collection
    DeleteRepair = DeleteRepairProblem(RepairID)
    If Len(DeleteRepair) > 0 Then Exit Function
    On Error GoTo EH
    Set auditBefore = AuditSnapshot("SerialRepairs", "RepairID", RepairID)
    CurrentDb.Execute "DELETE FROM SerialRepairs WHERE RepairID = " & RepairID, dbFailOnError + dbSeeChanges
    AuditDeleted "SERIAL_REPAIR_DELETE", "SerialRepairs", RepairID, auditBefore
    Exit Function
EH:
    DeleteRepair = " ⁄–¯— Õ–› ÿ·» «·’Ì«‰…: " & Err.Description
End Function

'------------------------------------------------------------------------------
' Screen frmSerials (OpenArgs = a product id)
'------------------------------------------------------------------------------
Public Sub SerialsLoad(ByVal frm As Access.Form)
    Dim args As String
    Calendar = vbCalGreg
    args = Nz(frm.OpenArgs, "")
    If IsNumeric(args) And Len(args) > 0 Then
        If CLng(args) > 0 Then frm!cboProduct.Value = CLng(args)
    End If
    SerialsProductPicked frm
End Sub

Public Sub SerialsProductPicked(ByVal frm As Access.Form)
    Dim product As Long, info As String
    product = Nz(frm!cboProduct.Value, 0)
    frm!lstSerials.RowSource = Tr("SELECT SerialID, SerialNo AS [«·—ﬁ„ «· ”·”·Ì], StatusName AS [Õ«·… «·—ﬁ„], " & _
        "SaleNumber AS [›« Ê—… «·»Ì⁄], CustomerName AS [«·⁄„Ì·], Format(SoldDate, 'yyyy/mm/dd') AS [ «—ÌŒ «·»Ì⁄], " & _
        "Format(WarrantyUntil, 'yyyy/mm/dd') AS [«·÷„«‰ Õ Ï], WarrantyState AS [Õ«·… «·÷„«‰] FROM SerialListQuery " & _
        "WHERE ProductID = " & product & " ORDER BY Status, SerialNo")
    frm!cboInvoice.RowSource = Tr("SELECT SalesInvoiceID, InvoiceNumber FROM SalesInvoices WHERE SalesInvoiceID In " & _
        "(SELECT SalesInvoiceID FROM SalesInvoiceDetails WHERE ProductID = " & product & ") ORDER BY SalesInvoiceID DESC")
    If product > 0 Then
        info = "›Ì «·„Œ“Ê‰ " & Nz(DbValue("SELECT Count(*) FROM ProductSerials WHERE Status = 'IN_STOCK' AND ProductID = " & _
               product), 0) & "   „»«⁄ " & Nz(DbValue("SELECT Count(*) FROM ProductSerials WHERE Status = 'SOLD' AND " & _
               "ProductID = " & product), 0) & "   «·÷„«‰ " & _
               Nz(DbValue("SELECT WarrantyMonths FROM Products WHERE ProductID = " & product), 0) & " ‘Â—"
    Else
        info = "«Œ — «·’‰›"
    End If
    frm!lblProductInfo.Caption = Tr(info)
    frm!chkHasSerial.Value = (Nz(DbValue("SELECT HasSerial FROM Products WHERE ProductID = " & product), 0) <> 0)
    frm!txtWarrantyMonths.Value = Nz(DbValue("SELECT WarrantyMonths FROM Products WHERE ProductID = " & product), 0)
    SerialsRefreshRepairs frm
End Sub

Public Sub SerialsSaveProduct(ByVal frm As Access.Form)
    Dim msg As String
    msg = SaveSerialSettings(Nz(frm!cboProduct.Value, 0), Nz(frm!chkHasSerial.Value, False), frm!txtWarrantyMonths.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "Õı›Ÿ  ≈⁄œ«œ«  «·’‰›."
    SerialsProductPicked frm
End Sub

Public Sub SerialsRefreshRepairs(ByVal frm As Access.Form)
    Dim filterSql As String
    If Not IsNull(frm!lstSerials.Value) Then
        filterSql = " WHERE SerialID = " & frm!lstSerials.Value
    ElseIf Nz(frm!cboProduct.Value, 0) > 0 Then
        filterSql = " WHERE SerialID In (SELECT SerialID FROM ProductSerials WHERE ProductID = " & frm!cboProduct.Value & ")"
    End If
    frm!lstRepairs.RowSource = Tr("SELECT RepairID, RepairNumber AS [—ﬁ„ «·ÿ·»], Format(ReceivedDate, 'yyyy/mm/dd') AS " & _
        "[ «—ÌŒ «·«” ·«„], SerialNo AS [«·—ﬁ„ «· ”·”·Ì], CustomerName AS [«·⁄„Ì·], Problem AS [«·⁄ÿ·], " & _
        "WarrantyText AS [«·÷„«‰], StatusName AS [Õ«·… «·ÿ·»], Format(Cost, '#,##0.00') AS [ ﬂ·›… «·≈’·«Õ] " & _
        "FROM SerialRepairQuery" & filterSql & " ORDER BY ReceivedDate DESC, RepairID DESC")
End Sub

Public Sub SerialsReceive(ByVal frm As Access.Form)
    Dim msg As String, added As Long
    msg = ReceiveSerials(Nz(frm!cboProduct.Value, 0), Nz(frm!txtSerials.Value, ""), Nz(frm!cboPurchase.Value, 0), added)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "”ıÃˆ¯· " & added & " —ﬁ„  ”·”·Ì ›Ì «·„Œ“Ê‰."
    frm!txtSerials.Value = Null
    SerialsProductPicked frm
End Sub

Public Sub SerialsSell(ByVal frm As Access.Form)
    Dim msg As String, linked As Long
    msg = SellSerials(Nz(frm!cboInvoice.Value, 0), Nz(frm!cboProduct.Value, 0), Nz(frm!txtSerials.Value, ""), linked)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "—ı»ÿ " & linked & " —ﬁ„  ”·”·Ì »«·›« Ê—… Ê»œ√ ÷„«‰Â."
    frm!txtSerials.Value = Null
    SerialsProductPicked frm
End Sub

Public Sub SerialsFind(ByVal frm As Access.Form)
    Dim serialNo As String, id As Variant, state As String
    serialNo = Trim$(Nz(frm!txtFind.Value, ""))
    If Len(serialNo) = 0 Then
        ShowWarning "«ﬂ » «·—ﬁ„ «· ”·”·Ì."
        Exit Sub
    End If
    id = DbValue("SELECT TOP 1 SerialID FROM ProductSerials WHERE SerialNo = " & SqlText(serialNo) & " ORDER BY SerialID DESC")
    If IsNull(id) Then
        ShowWarning "·« ÌÊÃœ —ﬁ„  ”·”·Ì »Â–« «·—ﬁ„."
        Exit Sub
    End If
    frm!cboProduct.Value = DbValue("SELECT ProductID FROM ProductSerials WHERE SerialID = " & id)
    SerialsProductPicked frm
    frm!lstSerials.Value = id
    SerialsRefreshRepairs frm
    state = Nz(DbValue("SELECT WarrantyState FROM SerialListQuery WHERE SerialID = " & id), "")
    If Len(state) = 0 Then state = "›Ì «·„Œ“Ê‰"
    ShowInfo serialNo & ": " & state & "  " & Nz(DbValue("SELECT Format(WarrantyUntil, 'yyyy/mm/dd') FROM ProductSerials " & _
             "WHERE SerialID = " & id), "")
End Sub

Public Sub SerialsReturn(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstSerials.Value) Then
        ShowWarning "«Œ — —ﬁ„«  ”·”·Ì« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("≈—Ã«⁄ «·—ﬁ„ ··„Œ“Ê‰ Ê›ﬂ —»ÿÂ »›« Ê—… «·»Ì⁄ø") Then Exit Sub
    msg = ReturnSerial(frm!lstSerials.Value, Nz(frm!txtSerialNote.Value, ""))
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    frm!txtSerialNote.Value = Null
    SerialsProductPicked frm
End Sub

Public Sub SerialsDelete(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstSerials.Value) Then
        ShowWarning "«Œ — —ﬁ„«  ”·”·Ì« „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("Õ–› «·—ﬁ„ «· ”·”·Ì «·„Œ «—ø") Then Exit Sub
    msg = DeleteSerial(frm!lstSerials.Value)
    If Len(msg) > 0 Then ShowWarning msg
    SerialsProductPicked frm
End Sub

Public Sub SerialsOpenRepair(ByVal frm As Access.Form)
    Dim msg As String, num As String
    msg = OpenRepair(Nz(frm!lstSerials.Value, 0), Nz(frm!txtProblem.Value, ""), num)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    If Nz(DbValue("SELECT InWarranty FROM SerialRepairs WHERE RepairNumber = " & SqlText(num)), 0) <> 0 Then
        ShowInfo "ÿ·» «·’Ì«‰… " & num & ": œ«Œ· «·÷„«‰."
    Else
        ShowInfo "ÿ·» «·’Ì«‰… " & num & ": Œ«—Ã «·÷„«‰."
    End If
    frm!txtProblem.Value = Null
    SerialsRefreshRepairs frm
End Sub

Public Sub SerialsFinishRepair(ByVal frm As Access.Form)
    Dim msg As String
    msg = FinishRepair(Nz(frm!lstRepairs.Value, 0), Nz(frm!txtResult.Value, ""), CCur(Nz(frm!txtCost.Value, 0)))
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    frm!txtResult.Value = Null
    frm!txtCost.Value = Null
    SerialsRefreshRepairs frm
End Sub

Public Sub SerialsDeliverRepair(ByVal frm As Access.Form)
    Dim msg As String
    msg = DeliverRepair(Nz(frm!lstRepairs.Value, 0))
    If Len(msg) > 0 Then ShowWarning msg
    SerialsRefreshRepairs frm
End Sub

Public Sub SerialsDeleteRepair(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstRepairs.Value) Then
        ShowWarning "«Œ — ÿ·» ’Ì«‰… „‰ «·ﬁ«∆„…."
        Exit Sub
    End If
    If Not AskYesNo("Õ–› ÿ·» «·’Ì«‰… «·„Œ «—ø") Then Exit Sub
    msg = DeleteRepair(frm!lstRepairs.Value)
    If Len(msg) > 0 Then ShowWarning msg
    SerialsRefreshRepairs frm
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckSer(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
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

Public Function TestSerials() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim product As Long, customer As Long, invoiceID As Long, n As Long, serialID As Long, num As String
    Dim repairID As Long
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    Debug.Print "=== TestSerials  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckSer SerialList("A1" & vbCrLf & "  A2 " & vbCrLf & vbCrLf & "A3").Count = 3, "—ﬁ„ ›Ì ﬂ· ”ÿ— Ê«·›«—€ Ìı —ﬂ", _
             passed, failed, Report
    CheckSer SerialDuplicate(SerialList("ab1" & vbLf & "AB1")) = "ab1", "«·„ﬂ—— »·« ›—ﬁ »Ì‰ «·Õ—Ê› «·ﬂ»Ì—… Ê«·’€Ì—…", _
             passed, failed, Report
    CheckSer WarrantyEnd(DateSerial(2026, 1, 31), 1) = DateSerial(2026, 2, 28) And IsNull(WarrantyEnd(Date, 0)), _
             "‰Â«Ì… «·÷„«‰ =  «—ÌŒ «·»Ì⁄ + «·‘ÂÊ—", passed, failed, Report

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    CurrentDb.Execute "INSERT INTO Products (ProductCode, Barcode, ProductName, CategoryID, UnitID, SellingPrice, " & _
                      "PurchasePrice, CurrentQuantity, AverageCost, HasSerial, WarrantyMonths) VALUES ('TEST-SER-P', " & _
                      "'TEST-SER-1', 'TEST ÃÊ«·', " & Nz(DbValue("SELECT Min(CategoryID) FROM Categories"), 1) & ", " & _
                      Nz(DbValue("SELECT Min(UnitID) FROM Units"), 1) & ", 1000, 800, 0, 0, True, 12)", _
                      dbFailOnError + dbSeeChanges
    product = DbValue("SELECT ProductID FROM Products WHERE ProductCode = 'TEST-SER-P'")
    CheckSer Len(ReceiveSerialsProblem(product, "", 0)) > 0, "«·«” ·«„ »·« √—ﬁ«„ „—›Ê÷", passed, failed, Report
    msg = ReceiveSerials(product, "TS-001" & vbCrLf & "TS-002" & vbCrLf & "TS-003", 0, n)
    CheckSer Len(msg) = 0 And n = 3, "«” ·«„ À·«À… √—ﬁ«„ " & msg, passed, failed, Report
    CheckSer Len(ReceiveSerialsProblem(product, "TS-004" & vbCrLf & "ts-001", 0)) > 0, _
             "—ﬁ„ „”Ã· „‰ ﬁ»· Ì—›÷ «·œ›⁄… ﬂ·Â«", passed, failed, Report

    CurrentDb.Execute "INSERT INTO Customers (CustomerName, AllowCredit, CreditLimit, CurrentBalance, Notes) VALUES " & _
                      "('TEST ⁄„Ì· «·÷„«‰', True, 0, 0, 'TEST')", dbFailOnError + dbSeeChanges
    customer = DbValue("SELECT CustomerID FROM Customers WHERE CustomerName = 'TEST ⁄„Ì· «·÷„«‰'")
    CurrentDb.Execute "INSERT INTO SalesInvoices (InvoiceNumber, InvoiceDate, CustomerID, EmployeeID, PaymentType, " & _
                      "SubTotal, TaxableAmount, TotalAmount, PaidAmount, RemainingAmount) VALUES ('TEST-SER-1', " & _
                      SqlDate(Date) & ", " & customer & ", " & CurrentUserID() & ", 'CASH', 2000, 2000, 2000, 2000, 0)", _
                      dbFailOnError + dbSeeChanges
    invoiceID = DbValue("SELECT SalesInvoiceID FROM SalesInvoices WHERE InvoiceNumber = 'TEST-SER-1'")
    CurrentDb.Execute "INSERT INTO SalesInvoiceDetails (SalesInvoiceID, LineNumber, ProductID, Quantity, UnitPrice, " & _
                      "Discount, NetAmount, Tax, LineTotal, UnitCost, UnitFactor) VALUES (" & invoiceID & ", 1, " & product & _
                      ", 2, 1000, 0, 2000, 0, 2000, 800, 1)", dbFailOnError + dbSeeChanges
    CheckSer Len(SellSerialsProblem(invoiceID, product, "TS-001" & vbCrLf & "TS-002" & vbCrLf & "TS-003")) > 0, _
             "À·«À… √—ﬁ«„ ·ﬁÿ⁄ Ì‰ „—›Ê÷…", passed, failed, Report
    CheckSer Len(SellSerialsProblem(invoiceID, product, "TS-999")) > 0, "—ﬁ„ €Ì— „”Ã· „—›Ê÷", passed, failed, Report
    msg = SellSerials(invoiceID, product, "TS-001" & vbCrLf & "TS-002", n)
    serialID = Nz(DbValue("SELECT SerialID FROM ProductSerials WHERE SerialNo = 'TS-001' AND ProductID = " & product), 0)
    CheckSer Len(msg) = 0 And n = 2 And Nz(DbValue("SELECT Status FROM ProductSerials WHERE SerialID = " & serialID), "") = "SOLD" _
             And Nz(DbValue("SELECT CustomerID FROM ProductSerials WHERE SerialID = " & serialID), 0) = customer _
             And DbValue("SELECT WarrantyUntil FROM ProductSerials WHERE SerialID = " & serialID) = DateAdd("m", 12, Date), _
             "»Ì⁄ —ﬁ„Ì‰: „»«⁄ ··⁄„Ì· Ê÷„«‰Â 12 ‘Â—« " & msg, passed, failed, Report
    CheckSer SerialPiecesLeft(invoiceID, product) = 0 And Len(SellSerialsProblem(invoiceID, product, "TS-003")) > 0, _
             "·« √—ﬁ«„ √ﬂÀ— „‰ ﬁÿ⁄ «·›« Ê—…", passed, failed, Report
    CheckSer Nz(DbValue("SELECT Count(*) FROM SerialsMissingQuery WHERE SalesInvoiceID = " & invoiceID), 0) = 0, _
             "«·›« Ê—… «·„ﬂ „·… ·Ì”  ›Ì  ﬁ—Ì— «·ﬁÿ⁄ »·« √—ﬁ«„", passed, failed, Report
    CheckSer Len(DeleteSerialProblem(serialID)) > 0, "·« ÌıÕ–› —ﬁ„ „»«⁄", passed, failed, Report

    msg = OpenRepair(serialID, "TEST «·‘«‘… ·«  ⁄„·", num)
    repairID = Nz(DbValue("SELECT RepairID FROM SerialRepairs WHERE RepairNumber = " & SqlText(num)), 0)
    CheckSer Len(msg) = 0 And repairID > 0 And Nz(DbValue("SELECT InWarranty FROM SerialRepairs WHERE RepairID = " & _
             repairID), 0) <> 0, "ÿ·» ’Ì«‰… œ«Œ· «·÷„«‰ " & msg, passed, failed, Report
    CheckSer Len(OpenRepairProblem(serialID, "TEST")) > 0 And Len(ReturnSerialProblem(serialID)) > 0, _
             "·« ÿ·» À«‰Ú Ê·« ≈—Ã«⁄ ﬁ»·  ”·Ì„ «·ÿ·»", passed, failed, Report
    CheckSer Len(DeliverRepairProblem(repairID)) > 0 And Len(FinishRepairProblem(repairID, "", 0)) > 0, _
             "«· ”·Ì„ »⁄œ «·≈’·«Õ Ê«·‰ ÌÃ… „ÿ·Ê»…", passed, failed, Report
    msg = FinishRepair(repairID, "TEST  €ÌÌ— «·‘«‘…", 0)
    If Len(msg) = 0 Then msg = DeliverRepair(repairID)
    CheckSer Len(msg) = 0 And Nz(DbValue("SELECT Status FROM SerialRepairs WHERE RepairID = " & repairID), "") = "DELIVERED", _
             "≈‰Â«¡ «·≈’·«Õ À„ «· ”·Ì„ " & msg, passed, failed, Report
    msg = ReturnSerial(serialID, "TEST")
    CheckSer Len(msg) = 0 And Nz(DbValue("SELECT Status FROM ProductSerials WHERE SerialID = " & serialID), "") = "IN_STOCK" _
             And SerialPiecesLeft(invoiceID, product) = 1, "≈—Ã«⁄ «·—ﬁ„ ··„Œ“Ê‰ Ì›ﬂ —»ÿÂ " & msg, passed, failed, Report
    CheckSer Len(DeleteSerialProblem(serialID)) > 0, "—ﬁ„ ·Â ÿ·»«  ’Ì«‰… ·« ÌıÕ–›", passed, failed, Report
    msg = DeleteSerial(Nz(DbValue("SELECT SerialID FROM ProductSerials WHERE SerialNo = 'TS-003' AND ProductID = " & product), 0))
    CheckSer Len(msg) = 0 And Nz(DbValue("SELECT Count(*) FROM ProductSerials WHERE ProductID = " & product), 0) = 2, _
             "Õ–› —ﬁ„ ›Ì «·„Œ“Ê‰ " & msg, passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckSer False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  «·√—ﬁ«„ «· ”·”·Ì… Ê«·÷„«‰ ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, _
                "TestSerials"
        TestSerials = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, _
                "TestSerials"
    End If
End Function
