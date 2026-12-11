Attribute VB_Name = "modPOS"
'==============================================================================
' modPOS  -  Retail Store Management System (Phase 6)
'
' Behaviour of the sales screens:
'   frmPOS + frmPOSLines            point of sale (cart in local table tmpPOSLines)
'   frmSalesReturn + frmReturnLines credit note (lines in local table tmpReturnLines)
'   frmCustomerPayment              receipt voucher
'   frmSalesInvoice                 read-only invoice view (search, reprint, return)
' The cart tables live in the front-end file, so every cashier PC has its own.
' EnsureLocalTables also creates the Phase 7 purchase working tables.
' Calculations and posting are in modSales.
'==============================================================================
Option Compare Database
Option Explicit

' 2 = acViewPreview shows the invoice first; 0 = acViewNormal prints immediately.
' After saving, Settings.InvoicePrintMode decides (SavePrintView): DIRECT, PREVIEW or NONE.
Public Const POS_PRINT_VIEW As Integer = 2

'------------------------------------------------------------------------------
' Local working tables
'------------------------------------------------------------------------------
Public Sub EnsureLocalTables()
    If Not LocalTableExists("tmpPOSLines") Then
        CurrentDb.Execute "CREATE TABLE tmpPOSLines (LineNo COUNTER CONSTRAINT pkPOSLines PRIMARY KEY, " & _
            "ProductID LONG, ProductCode TEXT(30), ProductName TEXT(150), Quantity CURRENCY, " & _
            "UnitPrice CURRENCY, LineDiscount CURRENCY, LineTotal CURRENCY, Available CURRENCY)", dbFailOnError
    End If
    If Not LocalFieldExists("tmpPOSLines", "LineNote") Then         ' cafÈ: size and options of the line
        CurrentDb.Execute "ALTER TABLE tmpPOSLines ADD COLUMN LineNote TEXT(100)", dbFailOnError
    End If
    If Not LocalFieldExists("tmpPOSLines", "UnitID") Then           ' the unit of the line (docs/72)
        CurrentDb.Execute "ALTER TABLE tmpPOSLines ADD COLUMN UnitID LONG, UnitFactor CURRENCY", dbFailOnError
    End If
    If Not LocalFieldExists("tmpPOSLines", "ListPrice") Then        ' the price the program gave the line (docs/73)
        CurrentDb.Execute "ALTER TABLE tmpPOSLines ADD COLUMN ListPrice CURRENCY", dbFailOnError
    End If
    If Not LocalFieldExists("tmpPOSLines", "PromoDiscount") Then    ' the promotion of the line (docs/114)
        CurrentDb.Execute "ALTER TABLE tmpPOSLines ADD COLUMN PromoDiscount CURRENCY, PromotionID LONG", dbFailOnError
    End If
    If Not LocalTableExists("tmpReturnLines") Then
        CurrentDb.Execute "CREATE TABLE tmpReturnLines (SalesDetailID LONG CONSTRAINT pkReturnLines " & _
            "PRIMARY KEY, ProductID LONG, ProductName TEXT(150), SoldQty CURRENCY, ReturnedQty CURRENCY, " & _
            "AvailableQty CURRENCY, ReturnQty CURRENCY, ReturnToStock BIT, ReturnAmount CURRENCY)", dbFailOnError
    End If
    ' Phase 10: permissions of the role being edited in frmRoles
    If Not LocalTableExists("tmpRolePermissions") Then
        CurrentDb.Execute "CREATE TABLE tmpRolePermissions (PermissionKey TEXT(50) CONSTRAINT pkRolePerm PRIMARY KEY, " & _
            "PermissionName TEXT(100), ModuleName TEXT(50), SortOrder INTEGER, Granted BIT)", dbFailOnError
    End If
    ' the account statement shown in frmLedger, with the balance after each line
    If Not LocalTableExists("tmpLedger") Then
        CurrentDb.Execute "CREATE TABLE tmpLedger (LineNo COUNTER CONSTRAINT pkLedger PRIMARY KEY, EntryRef LONG, " & _
            "DateText TEXT(10), EntryNo TEXT(20), KindName TEXT(50), DocNo TEXT(20), Details TEXT(255), " & _
            "SubName TEXT(100), DebitText TEXT(20), CreditText TEXT(20), BalanceText TEXT(30))", dbFailOnError
    End If
    ' lines of the manual journal entry being written (frmManualEntry)
    If Not LocalTableExists("tmpManualLines") Then
        CurrentDb.Execute "CREATE TABLE tmpManualLines (LineNo COUNTER CONSTRAINT pkManualLines PRIMARY KEY, " & _
            "AccountCode LONG, Debit CURRENCY, Credit CURRENCY, LineText TEXT(150))", dbFailOnError
    End If
    If Not LocalFieldExists("tmpManualLines", "LineCenter") Then        ' the cost centre of each line
        CurrentDb.Execute "ALTER TABLE tmpManualLines ADD COLUMN LineCenter LONG", dbFailOnError
    End If
    ' the screens of the user being edited in frmUserScreens
    If Not LocalTableExists("tmpUserScreens") Then
        CurrentDb.Execute "CREATE TABLE tmpUserScreens (ScreenName TEXT(64) CONSTRAINT pkUserScreens PRIMARY KEY, " & _
            "ScreenTitle TEXT(100), ModuleName TEXT(50), SortOrder INTEGER, HasAdd BIT, HasEdit BIT, HasDelete BIT, " & _
            "CanOpen BIT, CanAdd BIT, CanEdit BIT, CanDelete BIT, ActionsNote TEXT(60))", dbFailOnError
    End If
    ' the names and English names being edited in frmEnglishNames (modEnglishNames)
    If Not LocalTableExists("tmpEnglishNames") Then
        CurrentDb.Execute "CREATE TABLE tmpEnglishNames (LineNo COUNTER CONSTRAINT pkEnglishNames PRIMARY KEY, " & _
            "TableName TEXT(30), TableTitle TEXT(60), KeyValue LONG, ArabicName TEXT(255), EnglishName TEXT(255), " & _
            "OldEnglish TEXT(255), MaxLen INTEGER)", dbFailOnError
    End If
    ' the open documents of each customer / supplier by age (modAging, frmAging, rptAging)
    If Not LocalTableExists("tmpAging") Then
        CurrentDb.Execute "CREATE TABLE tmpAging (LineNo COUNTER CONSTRAINT pkAging PRIMARY KEY, PartyKind TEXT(1), " & _
            "PartyID LONG, PartyName TEXT(150), DocType TEXT(10), DocTypeName TEXT(30), DocID LONG, DocNo TEXT(30), " & _
            "DocDate DATETIME, DueDate DATETIME, DaysLate LONG, OpenAmount CURRENCY, NotDue CURRENCY, Days30 CURRENCY, " & _
            "Days60 CURRENCY, Days90 CURRENCY, Over90 CURRENCY, Credit CURRENCY, AsOfDate DATETIME)", dbFailOnError
    End If
    ' Phase 7: purchase invoice lines and purchase return lines
    If Not LocalTableExists("tmpPurchaseLines") Then
        CurrentDb.Execute "CREATE TABLE tmpPurchaseLines (LineNo COUNTER CONSTRAINT pkPurchaseLines PRIMARY KEY, " & _
            "ProductID LONG, ProductCode TEXT(30), ProductName TEXT(150), Quantity CURRENCY, UnitCost CURRENCY, " & _
            "LineDiscount CURRENCY, LineTotal CURRENCY, SellingPrice CURRENCY, NewSellingPrice CURRENCY)", dbFailOnError
    End If
    If Not LocalFieldExists("tmpPurchaseLines", "UnitID") Then      ' the unit of the line (docs/72)
        CurrentDb.Execute "ALTER TABLE tmpPurchaseLines ADD COLUMN UnitID LONG, UnitFactor CURRENCY", dbFailOnError
    End If
    If Not LocalTableExists("tmpPurchaseReturnLines") Then
        CurrentDb.Execute "CREATE TABLE tmpPurchaseReturnLines (PurchaseDetailID LONG CONSTRAINT pkPurchaseReturnLines " & _
            "PRIMARY KEY, ProductID LONG, ProductName TEXT(150), BoughtQty CURRENCY, ReturnedQty CURRENCY, " & _
            "AvailableQty CURRENCY, InStock CURRENCY, ReturnQty CURRENCY, ReturnAmount CURRENCY)", dbFailOnError
    End If
End Sub

Public Function HasControl(ByVal frm As Access.Form, ByVal ControlName As String) As Boolean
    Dim ctl As Access.Control
    On Error Resume Next
    Set ctl = frm.Controls(ControlName)
    HasControl = Not ctl Is Nothing
End Function

Private Function LocalFieldExists(ByVal TableName As String, ByVal FieldName As String) As Boolean
    ' Keep CurrentDb in a variable: a chained CurrentDb.TableDefs(...).Fields is released
    ' while it is being read (error 3420 "Object invalid or no longer set").
    Dim db As DAO.Database, fld As DAO.Field
    Set db = CurrentDb
    For Each fld In db.TableDefs(TableName).Fields
        If StrComp(fld.Name, FieldName, vbTextCompare) = 0 Then
            LocalFieldExists = True
            Exit Function
        End If
    Next
End Function

Public Function CtlText(ByVal frm As Access.Form, ByVal ControlName As String) As String
    ' Value of an optional control ("" when the screen does not have it).
    On Error Resume Next
    CtlText = Nz(frm.Controls(ControlName).Value, "")
End Function

Private Function LocalTableExists(ByVal TableName As String) As Boolean
    Dim db As DAO.Database, tdf As DAO.TableDef
    Set db = CurrentDb
    For Each tdf In db.TableDefs
        If StrComp(tdf.Name, TableName, vbTextCompare) = 0 And Len(tdf.Connect) = 0 Then
            LocalTableExists = True
            Exit Function
        End If
    Next
End Function

'==============================================================================
' Point of sale
'==============================================================================
Public Sub POSLoad(ByVal frm As Access.Form)
    Calendar = vbCalGreg
    EnsureLocalTables
    If DCount("*", "tmpPOSLines") > 0 Then
        If Not AskYesNo(" ÊÃœ ›« Ê—… €Ì— „ﬂ „·… „‰ Ã·”… ”«»ﬁ…. Â·  —Ìœ «” ﬂ„«·Â«ø") Then
            CurrentDb.Execute "DELETE FROM tmpPOSLines", dbFailOnError + dbSeeChanges
        End If
    End If
    ResetSaleHeader frm
    RecalcPOS frm
    SafeFocus frm!txtBarcode
End Sub

Public Sub ResetSaleHeader(ByVal frm As Access.Form)
    frm!cboCustomer.Value = Nz(SettingValue("DefaultCustomerID"), 1)
    frm!cboPaymentType.Value = "CASH"
    frm!cboPaymentMethod.Value = 1
    frm!txtInvoiceDiscount.Value = 0
    If HasControl(frm, "txtCoupon") Then frm.Controls("txtCoupon").Value = Null         ' modPromotions
    frm!txtTendered.Value = Null
    frm!txtNotes.Value = Null
    frm!txtQty.Value = 1
    CustomerChanged frm
    If HasControl(frm, "txtOrderType") Then ResetTouchOrder frm      ' modTouchPOS
End Sub

Public Sub POSKeyDown(ByVal frm As Access.Form, ByRef KeyCode As Integer, ByVal Shift As Integer)
    Select Case KeyCode
        Case vbKeyF9:  KeyCode = 0: SavePOS frm, False
        Case vbKeyF12: KeyCode = 0: SavePOS frm, True
        Case vbKeyF5:  KeyCode = 0: NewSale frm
        Case vbKeyF4:  KeyCode = 0: SafeFocus frm!cboProduct
        Case vbKeyF8:  KeyCode = 0: SafeFocus frm!txtTendered
        Case vbKeyF2:  KeyCode = 0: SafeFocus frm!txtBarcode
        Case vbKeyEscape
            KeyCode = 0
            DoCmd.Close acForm, frm.Name
    End Select
End Sub

Public Sub BarcodeKeyDown(ByVal frm As Access.Form, ByRef KeyCode As Integer)
    ' Scanners send the code followed by Enter.
    Dim code As String
    If KeyCode <> vbKeyReturn Then Exit Sub
    KeyCode = 0
    code = Trim$(frm!txtBarcode.Text)
    frm!txtBarcode.Text = ""
    If Len(code) > 0 Then ScanCode frm, code
End Sub

Public Function ScanCode(ByVal frm As Access.Form, ByVal Code As String) As Boolean
    ' "3*6281234567890" adds 3 units. Matches the barcode or the product code, or the barcode of a unit of a
    ' product (a carton, modProductUnits): the line is then in that unit.
    Dim qty As Currency, pid As Long, unit As Variant, p As Long, msg As String
    qty = Nz(frm!txtQty.Value, 1)
    p = InStr(Code, "*")
    If p > 1 Then
        If IsNumeric(Left$(Code, p - 1)) Then qty = CCur(Left$(Code, p - 1))
        Code = Mid$(Code, p + 1)
    End If
    If Not FindProductCode(Code, pid, unit) Then
        If ScaleLine(Code, CartCustomerID(frm), pid, qty, msg) Then         ' a scale label (modScale, docs/86)
            If Len(msg) > 0 Then
                Beep
                SetPOSStatus frm, msg, CLR_DANGER
                Exit Function
            End If
            AddLine frm, pid, qty
            frm!txtQty.Value = 1
            ScanCode = True
            Exit Function
        End If
        Beep
        SetPOSStatus frm, "·„ Ì „ «·⁄ÀÊ— ⁄·Ï „‰ Ã »«·»«—ﬂÊœ √Ê «·ﬂÊœ: " & Code, CLR_DANGER
        Exit Function
    End If
    If qty <= 0 Then qty = 1
    AddLine frm, pid, qty, unit
    frm!txtQty.Value = 1
    ScanCode = True
End Function

Public Sub ProductPicked(ByVal frm As Access.Form)
    If IsNull(frm!cboProduct.Value) Then Exit Sub
    AddLine frm, CLng(frm!cboProduct.Value), Nz(frm!txtQty.Value, 1)
    frm!cboProduct.Value = Null
    frm!txtQty.Value = 1
    SafeFocus frm!txtBarcode
End Sub

Public Sub AddLine(ByVal frm As Access.Form, ByVal ProductID As Long, ByVal Qty As Currency, _
                   Optional ByVal UnitID As Variant)
    ' UnitID: a bigger unit of the product (modProductUnits); Null = its smallest unit.
    Dim rs As DAO.Recordset, p As DAO.Recordset, total As Currency, available As Currency, factor As Currency
    available = AvailableQty(ProductID)                     ' in the warehouse of the user (modWarehouses)
    If IsMissing(UnitID) Then UnitID = Null
    UnitID = LineUnitID(ProductID, UnitID)
    factor = UnitFactorOf(ProductID, UnitID)
    If factor <= 0 Then
        UnitID = Null
        factor = 1
    End If
    Set p = CurrentDb.OpenRecordset("SELECT ProductCode, ProductName, SellingPrice, CurrentQuantity " & _
                                    "FROM Products WHERE ProductID = " & ProductID, dbOpenSnapshot)
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM tmpPOSLines WHERE ProductID = " & ProductID & _
                                     " AND LineDiscount = 0 AND LineNote Is Null AND " & _
                                     IIf(IsNull(UnitID), "UnitID Is Null", "UnitID = " & Nz(UnitID, 0)), _
                                     dbOpenDynaset, dbSeeChanges)
    If rs.EOF Then
        rs.AddNew
        rs!ProductID = ProductID
        rs!ProductCode = p!ProductCode
        rs!ProductName = p!ProductName
        rs!Quantity = Qty
        ' the customer's price list, the rep's, the unit's price (modPriceLists, modProductUnits)
        rs!UnitPrice = UnitSalePrice(ProductID, UnitID, CartCustomerID(frm))
        rs!ListPrice = rs!UnitPrice
        rs!LineDiscount = 0
        rs!PromoDiscount = 0
        rs!UnitID = UnitID
        rs!UnitFactor = factor
    Else
        rs.Edit
        rs!Quantity = rs!Quantity + Qty
    End If
    rs!Available = available
    total = rs!Quantity
    rs.Update
    rs.Close
    RecalcPOS frm
    If total * factor > available And ProductTracksStock(ProductID) Then
        SetPOSStatus frm, " ‰»ÌÂ: «·ﬂ„Ì… «·„ Ê›—… „‰ ´" & p!ProductName & "ª ÂÌ " & available, CLR_WARNING
    Else
        SetPOSStatus frm, " „  ≈÷«›…: " & p!ProductName & "  (" & total & " " & UnitNameOf(ProductID, UnitID) & ")", CLR_SUCCESS
    End If
    p.Close
End Sub

Public Function CartCustomerID(ByVal frm As Access.Form) As Long
    ' The customer of the sale on the screen (0 = none), whose price list prices the cart (modPriceLists).
    If HasControl(frm, "cboCustomer") Then CartCustomerID = Nz(frm!cboCustomer.Value, 0)
End Function

Public Sub RepriceCart(ByVal frm As Access.Form)
    ' The customer changed: the lines still at the price the program gave them take his price (his price list,
    ' docs/73); a price the cashier typed stays.
    Dim rs As DAO.Recordset, price As Currency, cust As Long, n As Long
    cust = CartCustomerID(frm)
    Set rs = CurrentDb.OpenRecordset("SELECT ProductID, UnitID, UnitPrice, ListPrice FROM tmpPOSLines " & _
                                     "WHERE UnitPrice = ListPrice", dbOpenDynaset, dbSeeChanges)
    Do Until rs.EOF
        price = UnitSalePrice(rs!ProductID, rs!UnitID, cust)
        If price <> rs!UnitPrice Then
            rs.Edit
            rs!UnitPrice = price
            rs!ListPrice = price
            rs.Update
            n = n + 1
        End If
        rs.MoveNext
    Loop
    rs.Close
    If n > 0 Then
        RecalcPOS frm
        SetPOSStatus frm, " €Ì¯— ”⁄— " & n & " ”ÿ— Õ”» ﬁ«∆„… √”⁄«— «·⁄„Ì·", CLR_SUCCESS
    End If
End Sub

Public Sub LineChanged(ByVal sf As Access.Form, ByVal FieldName As String)
    ' AfterUpdate of Quantity / UnitPrice / LineDiscount / UnitID in frmPOSLines.
    Dim price As Variant, factor As Currency, cust As Long
    cust = CartCustomerID(sf.Parent)
    If Nz(sf!Quantity.Value, 0) <= 0 Then
        ShowWarning "«·ﬂ„Ì… ÌÃ» √‰  ﬂÊ‰ √ﬂ»— „‰ ’›—."
        sf!Quantity.Value = 1
    End If
    If Nz(sf!LineDiscount.Value, 0) < 0 Then sf!LineDiscount.Value = 0
    If FieldName = "UnitID" Then                        ' another unit of the product: its factor and price
        factor = UnitFactorOf(sf!ProductID.Value, sf!UnitID.Value)
        If factor <= 0 Then
            ShowWarning "Â–Â «·ÊÕœ… ·Ì”  „‰ ÊÕœ«  «·’‰›. ⁄—¯›Â« „‰ ´ÊÕœ«  «·’‰›ª ›Ì ‘«‘… «·„‰ Ã« ."
            sf!UnitID.Value = Null
            factor = 1
        End If
        sf!UnitID.Value = LineUnitID(sf!ProductID.Value, sf!UnitID.Value)
        sf!UnitFactor.Value = factor
        sf!UnitPrice.Value = UnitSalePrice(sf!ProductID.Value, sf!UnitID.Value, cust)
        sf!ListPrice.Value = sf!UnitPrice.Value
    ElseIf FieldName = "UnitPrice" And IsCustomerListPrice(cust, sf!ProductID.Value, sf!UnitID.Value, _
                                                           Nz(sf!UnitPrice.Value, 0)) Then
        ' the price of the customer's price list (modPriceLists): not a price change
    ElseIf FieldName = "UnitPrice" And Nz(sf!UnitFactor.Value, 1) <> 1 Then
        If Not IsListedUnitPrice(sf!ProductID.Value, sf!UnitID.Value, Nz(sf!UnitPrice.Value, 0)) And _
           Not HasPermission("PRICE_OVERRIDE") Then
            ShowWarning "·«  „·ﬂ ’·«ÕÌ…  ⁄œÌ· ”⁄— «·»Ì⁄."
            sf!UnitPrice.Value = UnitSalePrice(sf!ProductID.Value, sf!UnitID.Value, cust)
        End If
    ElseIf FieldName = "UnitPrice" Then
        price = DLookup("SellingPrice", "Products", "ProductID = " & sf!ProductID.Value)
        If Nz(sf!UnitPrice.Value, 0) <> price And Not IsSessionRepPrice(sf!ProductID.Value, Nz(sf!UnitPrice.Value, 0)) _
           And Not HasPermission("PRICE_OVERRIDE") Then
            ShowWarning "·«  „·ﬂ ’·«ÕÌ…  ⁄œÌ· ”⁄— «·»Ì⁄."
            sf!UnitPrice.Value = UnitSalePrice(sf!ProductID.Value, Null, cust)
        End If
    End If
    If sf.Dirty Then sf.Dirty = False
    RecalcPOS sf.Parent
End Sub

Public Sub RemoveCurrentLine(ByVal sf As Access.Form)
    If sf.NewRecord Or IsNull(sf!LineNo.Value) Then Exit Sub
    CurrentDb.Execute "DELETE FROM tmpPOSLines WHERE LineNo = " & sf!LineNo.Value, dbFailOnError + dbSeeChanges
    RecalcPOS sf.Parent
    SetPOSStatus sf.Parent, " „ Õ–› «·”ÿ—", CLR_MUTED
End Sub

Public Sub RecalcPOS(ByVal frm As Access.Form)
    ' Recalculates every line and the totals with the same engine used for posting.
    Dim rs As DAO.Recordset, msg As String, i As Long, n As Long, rate As Currency, vatRate As Currency
    Dim total As Currency, tendered As Currency, couponBase As Currency, couponMsg As String, couponID As Long
    Dim couponDisc As Currency
    vatRate = Nz(SettingValue("VATRate"), 0.15)
    ApplyCartPromotions                                 ' the promotions of today (modPromotions)
    CalcReset
    ' read through a snapshot of the join, write through the cart table alone (same order)
    Set rs = CurrentDb.OpenRecordset("SELECT t.LineNo, t.Quantity, t.UnitPrice, t.LineDiscount, t.PromoDiscount, " & _
                                     "p.VATCategory FROM tmpPOSLines AS t LEFT JOIN Products AS p ON t.ProductID = p.ProductID " & _
                                     "ORDER BY t.LineNo", dbOpenSnapshot)
    Do Until rs.EOF
        If Nz(rs!VATCategory, "S") = "S" Then rate = vatRate Else rate = 0
        CalcAddLine Nz(rs!Quantity, 0), Nz(rs!UnitPrice, 0), Nz(rs!LineDiscount, 0) + Nz(rs!PromoDiscount, 0), rate
        couponBase = couponBase + PromoLineRoom(Nz(rs!Quantity, 0), Nz(rs!UnitPrice, 0), Nz(rs!LineDiscount, 0)) - _
                     Nz(rs!PromoDiscount, 0)
        n = n + 1
        rs.MoveNext
    Loop
    rs.Close
    If n > 0 And Len(Trim$(CtlText(frm, "txtCoupon"))) > 0 Then
        couponMsg = CouponProblem(CtlText(frm, "txtCoupon"), couponBase, Date, couponID, couponDisc)
    End If
    If n > 0 Then msg = CalcRun(Nz(frm!txtInvoiceDiscount.Value, 0) + couponDisc, Nz(SettingValue("PricesIncludeVAT"), True))
    If n > 0 And Len(msg) = 0 Then
        Set rs = CurrentDb.OpenRecordset("SELECT LineNo, LineTotal FROM tmpPOSLines ORDER BY LineNo", dbOpenDynaset, dbSeeChanges)
        For i = 0 To n - 1
            rs.Edit
            rs!LineTotal = CalcLine(i, "TOTAL")
            rs.Update
            rs.MoveNext
        Next
        rs.Close
    End If
    frm!subLines.Form.Requery

    If n = 0 Or Len(msg) > 0 Then
        frm!lblSubTotal.Caption = Tr("0.00")
        frm!lblDiscount.Caption = Tr("0.00")
        frm!lblTax.Caption = Tr("0.00")
        frm!lblTotal.Caption = Tr("0.00")
        frm!lblChange.Caption = Tr(" ")
        frm!lblItems.Caption = Tr(n & " ’‰›")
        If Len(msg) > 0 Then SetPOSStatus frm, msg, CLR_DANGER
        Exit Sub
    End If
    total = CalcTotal("TOTAL")
    frm!lblSubTotal.Caption = Tr(Format$(CalcTotal("SUBTOTAL"), "#,##0.00"))
    frm!lblDiscount.Caption = Tr(Format$(CalcTotal("DISCOUNT"), "#,##0.00"))
    frm!lblTax.Caption = Tr(Format$(CalcTotal("TAX"), "#,##0.00"))
    frm!lblTotal.Caption = Tr(Format$(total, "#,##0.00"))
    frm!lblItems.Caption = Tr(n & " ’‰›")
    If Len(couponMsg) > 0 Then SetPOSStatus frm, couponMsg, CLR_WARNING
    If IsNull(frm!txtTendered.Value) Then
        frm!lblChange.Caption = Tr(" ")
    Else
        tendered = frm!txtTendered.Value
        If frm!cboPaymentType.Value = "CREDIT" Then
            frm!lblChange.Caption = Tr("⁄·Ï «·Õ”«»: " & Format$(total - tendered, "#,##0.00"))
            frm!lblChange.ForeColor = CLR_WARNING
        ElseIf tendered >= total Then
            frm!lblChange.Caption = Tr("«·»«ﬁÌ ··⁄„Ì·: " & Format$(tendered - total, "#,##0.00"))
            frm!lblChange.ForeColor = CLR_SUCCESS
        Else
            frm!lblChange.Caption = Tr("‰«ﬁ’: " & Format$(total - tendered, "#,##0.00"))
            frm!lblChange.ForeColor = CLR_DANGER
        End If
    End If
End Sub

Public Sub CustomerChanged(ByVal frm As Access.Form)
    Dim rs As DAO.Recordset
    If IsNull(frm!cboCustomer.Value) Then frm!cboCustomer.Value = Nz(SettingValue("DefaultCustomerID"), 1)
    Set rs = CurrentDb.OpenRecordset("SELECT CurrentBalance, CreditLimit, AllowCredit FROM Customers " & _
                                     "WHERE CustomerID = " & frm!cboCustomer.Value, dbOpenSnapshot)
    If rs.EOF Then
        frm!lblCustomerInfo.Caption = Tr(" ")
    ElseIf frm!cboCustomer.Value = Nz(SettingValue("DefaultCustomerID"), 1) Then
        frm!lblCustomerInfo.Caption = Tr("»Ì⁄ ‰ﬁœÌ")
        frm!cboPaymentType.Value = "CASH"
    Else
        frm!lblCustomerInfo.Caption = Tr("«·—’Ìœ: " & Format$(rs!CurrentBalance, "#,##0.00") & _
            IIf(rs!CreditLimit > 0, "   Õœ «·«∆ „«‰: " & Format$(rs!CreditLimit, "#,##0.00"), "") & _
            IIf(rs!AllowCredit, "", "   (€Ì— „”„ÊÕ »«·¬Ã·)"))
        If Not rs!AllowCredit Then frm!cboPaymentType.Value = "CASH"
    End If
    rs.Close
    RepriceCart frm                                     ' his price list (modPriceLists)
End Sub

Public Sub PaymentTypeChanged(ByVal frm As Access.Form)
    If frm!cboPaymentType.Value = "CREDIT" Then
        If frm!cboCustomer.Value = Nz(SettingValue("DefaultCustomerID"), 1) Then
            ShowWarning "«·»Ì⁄ «·¬Ã· ÌÕ «Ã ⁄„Ì·« „”Ã·«. «Œ — «·⁄„Ì· √Ê·«."
            frm!cboPaymentType.Value = "CASH"
            SafeFocus frm!cboCustomer
        End If
    End If
    RecalcPOS frm
End Sub

Public Sub PaymentMethodChanged(ByVal frm As Access.Form)
    ' Card / transfer: the exact total is paid.
    If Nz(frm!cboPaymentMethod.Value, 1) <> 1 And frm!cboPaymentType.Value = "CASH" Then
        frm!txtTendered.Value = CalcTotal("TOTAL")
    End If
    RecalcPOS frm
End Sub

Public Function SavePOS(ByVal frm As Access.Form, ByVal PrintAfter As Boolean) As Boolean
    Dim msg As String, newID As Long, invNo As String, change As Currency
    If Not CanScreenAction(frm.Name, "ADD") Then Exit Function      ' frmUserScreens
    If frm!subLines.Form.Dirty Then frm!subLines.Form.Dirty = False
    If HasControl(frm, "txtOrderType") Then          ' restaurant / cafÈ touch screen
        msg = TouchOrderProblem(frm)
        If Len(msg) = 0 Then
            msg = PostSaleFromCart(Nz(frm!cboCustomer.Value, 1), Nz(frm!cboPaymentType.Value, "CASH"), _
                                   frm!cboPaymentMethod.Value, Nz(frm!txtInvoiceDiscount.Value, 0), _
                                   frm!txtTendered.Value, Nz(frm!txtNotes.Value, ""), newID, _
                                   CtlText(frm, "txtOrderType"), CtlText(frm, "cboTable"), _
                                   CtlText(frm, "txtDeliveryPhone"), CtlText(frm, "txtDeliveryAddress"), _
                                   CtlText(frm, "txtOrderName"), CouponCode:=CtlText(frm, "txtCoupon"))
        End If
    Else
        msg = PostSaleFromCart(Nz(frm!cboCustomer.Value, 1), Nz(frm!cboPaymentType.Value, "CASH"), _
                               frm!cboPaymentMethod.Value, Nz(frm!txtInvoiceDiscount.Value, 0), _
                               frm!txtTendered.Value, Nz(frm!txtNotes.Value, ""), newID, _
                               CouponCode:=CtlText(frm, "txtCoupon"))
    End If
    If Len(msg) > 0 Then
        SetPOSStatus frm, msg, CLR_DANGER
        ShowWarning msg
        Exit Function
    End If
    invNo = DLookup("InvoiceNumber", "SalesInvoices", "SalesInvoiceID = " & newID)
    change = DLookup("ChangeDue", "SalesInvoices", "SalesInvoiceID = " & newID)
    CurrentDb.Execute "DELETE FROM tmpPOSLines", dbFailOnError + dbSeeChanges
    ResetSaleHeader frm
    RecalcPOS frm
    SetPOSStatus frm, " „ Õ›Ÿ «·›« Ê—… " & invNo & IIf(change > 0, "  -  «·»«ﬁÌ ··⁄„Ì·: " & _
                 Format$(change, "#,##0.00"), ""), CLR_SUCCESS
    frm!lblLastInvoice.Caption = Tr(invNo)
    If PrintAfter Then PrintAfterSave "SALE", newID
    SafeFocus frm!txtBarcode
    SavePOS = True
End Function

Public Sub NewSale(ByVal frm As Access.Form)
    If DCount("*", "tmpPOSLines") > 0 Then
        If Not AskYesNo("Â·  —Ìœ ≈·€«¡ «·›« Ê—… «·Õ«·Ì… Ê«·»œ¡ »›« Ê—… ÃœÌœ…ø") Then Exit Sub
    End If
    CurrentDb.Execute "DELETE FROM tmpPOSLines", dbFailOnError + dbSeeChanges
    ResetSaleHeader frm
    RecalcPOS frm
    SetPOSStatus frm, "›« Ê—… ÃœÌœ…", CLR_MUTED
    SafeFocus frm!txtBarcode
End Sub

Public Function POSUnload(ByVal frm As Access.Form) As Boolean
    POSUnload = True
    If DCount("*", "tmpPOSLines") > 0 Then
        POSUnload = AskYesNo("«·›« Ê—… «·Õ«·Ì… ·„  ıÕ›Ÿ (” »ﬁÏ „Õ›ÊŸ… „ƒﬁ « ·Â–« «·ÃÂ«“). Â·  —Ìœ «·Œ—ÊÃø")
    End If
End Function

Public Sub ReprintLast(ByVal frm As Access.Form)
    Dim id As Variant
    id = DLookup("SalesInvoiceID", "SalesInvoices", "InvoiceNumber = " & SqlText(Nz(frm!lblLastInvoice.Caption, "")))
    If IsNull(id) Then id = DMax("SalesInvoiceID", "SalesInvoices", "EmployeeID = " & CurrentUserID())
    If IsNull(id) Then
        ShowInfo "·«  ÊÃœ ›« Ê—… ”«»ﬁ…."
    Else
        PrintSalesDocument "SALE", CLng(id), False, ReprintView()
    End If
End Sub

Private Sub SetPOSStatus(ByVal frm As Access.Form, ByVal Text As String, ByVal Color As Long)
    frm!lblStatus.Caption = Tr(IIf(Len(Text) = 0, " ", Text))
    frm!lblStatus.ForeColor = Color
End Sub

'==============================================================================
' Sales return (credit note)
'==============================================================================
Public Sub ReturnLoad(ByVal frm As Access.Form)
    Calendar = vbCalGreg
    EnsureLocalTables
    CurrentDb.Execute "DELETE FROM tmpReturnLines", dbFailOnError + dbSeeChanges
    frm!subReturnLines.Form.Requery
    frm!txtInvoiceID.Value = Null
    If Not IsNull(frm.OpenArgs) Then LoadInvoiceForReturn frm, CLng(frm.OpenArgs)
End Sub

Public Sub ReturnFindInvoice(ByVal frm As Access.Form)
    Dim id As Variant
    id = DLookup("SalesInvoiceID", "SalesInvoices", "InvoiceNumber = " & SqlText(Trim$(Nz(frm!txtInvoiceNo.Value, ""))))
    If IsNull(id) Then
        ShowWarning "·«  ÊÃœ ›« Ê—… »Â–« «·—ﬁ„."
        Exit Sub
    End If
    LoadInvoiceForReturn frm, CLng(id)
End Sub

Public Sub LoadInvoiceForReturn(ByVal frm As Access.Form, ByVal SalesInvoiceID As Long)
    Dim rs As DAO.Recordset
    CurrentDb.Execute "DELETE FROM tmpReturnLines", dbFailOnError + dbSeeChanges
    CurrentDb.Execute Tr("INSERT INTO tmpReturnLines (SalesDetailID, ProductID, ProductName, SoldQty, ReturnedQty, " & _
        "AvailableQty, ReturnQty, ReturnToStock, ReturnAmount) " & _
        "SELECT d.SalesDetailID, d.ProductID, p.ProductName & IIf(d.UnitID Is Null, '', ' - ' & u.UnitName), " & _
        "d.Quantity, CCur(Nz(r.QtyReturned, 0)), d.Quantity - CCur(Nz(r.QtyReturned, 0)), 0, True, 0 " & _
        "FROM ((SalesInvoiceDetails AS d INNER JOIN Products AS p ON d.ProductID = p.ProductID) " & _
        "LEFT JOIN qrySalesReturnedQty AS r ON d.SalesDetailID = r.SalesDetailID) " & _
        "LEFT JOIN [@Units] AS u ON d.UnitID = u.UnitID " & _
        "WHERE d.SalesInvoiceID = " & SalesInvoiceID), dbFailOnError + dbSeeChanges
    Set rs = CurrentDb.OpenRecordset(Tr("SELECT h.*, c.CustomerName FROM SalesInvoices AS h INNER JOIN [@Customers] " & _
                                     "AS c ON h.CustomerID = c.CustomerID WHERE h.SalesInvoiceID = " & _
                                     SalesInvoiceID), dbOpenSnapshot)
    frm!txtInvoiceID.Value = SalesInvoiceID
    frm!txtInvoiceNo.Value = rs!InvoiceNumber
    frm!lblInvoiceInfo.Caption = Tr("«· «—ÌŒ: " & Format$(rs!InvoiceDate, "yyyy/mm/dd hh:nn") & "    «·⁄„Ì·: " & _
        rs!CustomerName & "    «·≈Ã„«·Ì: " & Format$(rs!TotalAmount, "#,##0.00") & "    «·‰Ê⁄: " & _
        IIf(rs!PaymentType = "CREDIT", "¬Ã·", "‰ﬁœÌ"))
    If rs!CustomerID = Nz(SettingValue("DefaultCustomerID"), 1) Then
        frm!cboRefundType.Value = "CASH"
        frm!cboRefundType.Locked = True
    Else
        frm!cboRefundType.Locked = False
        frm!cboRefundType.Value = IIf(rs!PaymentType = "CREDIT", "CREDIT", "CASH")
    End If
    rs.Close
    frm!subReturnLines.Form.Requery
    RecalcReturn frm
End Sub

Public Sub ReturnLineChanged(ByVal sf As Access.Form)
    If Nz(sf!ReturnQty.Value, 0) < 0 Then sf!ReturnQty.Value = 0
    If Nz(sf!ReturnQty.Value, 0) > Nz(sf!AvailableQty.Value, 0) Then
        ShowWarning "«·ﬂ„Ì… «·„— Ã⁄… √ﬂ»— „‰ «·„ «Õ ··≈—Ã«⁄ (" & sf!AvailableQty.Value & ")."
        sf!ReturnQty.Value = sf!AvailableQty.Value
    End If
    If sf.Dirty Then sf.Dirty = False
    RecalcReturn sf.Parent
End Sub

Public Sub ReturnAll(ByVal frm As Access.Form)
    CurrentDb.Execute "UPDATE tmpReturnLines SET ReturnQty = AvailableQty", dbFailOnError + dbSeeChanges
    RecalcReturn frm
End Sub

Public Sub RecalcReturn(ByVal frm As Access.Form)
    ' Shows the credit-note value of each line with the same rule used for posting.
    Dim rs As DAO.Recordset, d As DAO.Recordset, total As Currency, net As Currency, tax As Currency
    Dim lineTotal As Currency, msg As String
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM tmpReturnLines", dbOpenDynaset, dbSeeChanges)
    Do Until rs.EOF
        lineTotal = 0
        If Nz(rs!ReturnQty, 0) > 0 Then
            Set d = CurrentDb.OpenRecordset("SELECT d.Quantity, d.LineTotal, d.Tax, CCur(Nz(r.QtyReturned, 0)) AS PQ, " & _
                "(SELECT CCur(Nz(Sum(LineTotal), 0)) FROM SalesReturnDetails WHERE SalesDetailID = d.SalesDetailID) AS PT, " & _
                "(SELECT CCur(Nz(Sum(Tax), 0)) FROM SalesReturnDetails WHERE SalesDetailID = d.SalesDetailID) AS PX " & _
                "FROM SalesInvoiceDetails AS d LEFT JOIN qrySalesReturnedQty AS r ON d.SalesDetailID = r.SalesDetailID " & _
                "WHERE d.SalesDetailID = " & rs!SalesDetailID, dbOpenSnapshot)
            msg = ReturnAmounts(d!Quantity, d!LineTotal, d!Tax, d!PQ, d!PT, d!PX, rs!ReturnQty, net, tax, lineTotal)
            d.Close
            If Len(msg) > 0 Then lineTotal = 0
        End If
        rs.Edit
        rs!ReturnAmount = lineTotal
        rs.Update
        total = total + lineTotal
        rs.MoveNext
    Loop
    rs.Close
    frm!subReturnLines.Form.Requery
    frm!lblReturnTotal.Caption = Tr(Format$(total, "#,##0.00"))
End Sub

Public Function SaveReturn(ByVal frm As Access.Form, ByVal PrintAfter As Boolean) As Boolean
    Dim msg As String, newID As Long, retNo As String
    If Not CanScreenAction(frm.Name, "ADD") Then Exit Function      ' frmUserScreens
    If IsNull(frm!txtInvoiceID.Value) Then
        ShowWarning "«Œ — «·›« Ê—… «·√’·Ì… √Ê·«."
        Exit Function
    End If
    If frm!subReturnLines.Form.Dirty Then frm!subReturnLines.Form.Dirty = False
    msg = PostSalesReturn(frm!txtInvoiceID.Value, Nz(frm!txtReason.Value, ""), Nz(frm!cboRefundType.Value, "CASH"), _
                          frm!cboPaymentMethod.Value, newID)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Function
    End If
    retNo = DLookup("ReturnNumber", "SalesReturns", "SalesReturnID = " & newID)
    ShowInfo " „ Õ›Ÿ «·„— Ã⁄ " & retNo & "  »ﬁÌ„… " & Format$(DLookup("TotalAmount", "SalesReturns", _
             "SalesReturnID = " & newID), "#,##0.00")
    If PrintAfter Then PrintAfterSave "RETURN", newID
    LoadInvoiceForReturn frm, frm!txtInvoiceID.Value
    frm!txtReason.Value = Null
    SaveReturn = True
End Function

'==============================================================================
' Receipt voucher
'==============================================================================
Public Sub PaymentLoad(ByVal frm As Access.Form)
    If Not IsNull(frm.OpenArgs) Then frm!cboCustomer.Value = CLng(frm.OpenArgs)
    frm!cboPaymentMethod.Value = 1
    CurrencyReset frm                                       ' modCurrency
    PaymentCustomerChanged frm
End Sub

Public Sub PaymentCustomerChanged(ByVal frm As Access.Form)
    If IsNull(frm!cboCustomer.Value) Then
        frm!lblBalance.Caption = Tr(" ")
    Else
        frm!lblBalance.Caption = Tr("«·—’Ìœ «·„” Õﬁ: " & Format$(Nz(DLookup("CurrentBalance", "Customers", _
                                 "CustomerID = " & frm!cboCustomer.Value), 0), "#,##0.00"))
    End If
End Sub

Public Function SavePayment(ByVal frm As Access.Form, Optional ByVal PrintAfter As Boolean = False) As Boolean
    Dim msg As String, newID As Long, code As String, fx As Double
    If Not CanScreenAction(frm.Name, "ADD") Then Exit Function      ' frmUserScreens
    If IsNull(frm!cboCustomer.Value) Then
        ShowWarning "«Œ — «·⁄„Ì·."
        Exit Function
    End If
    msg = CurrencyChoice(frm, code, fx)                             ' modCurrency
    If Len(msg) = 0 Then
        msg = PostCustomerPayment(frm!cboCustomer.Value, Nz(frm!txtAmount.Value, 0), Nz(frm!cboPaymentMethod.Value, 1), _
                                  Nz(frm!txtNotes.Value, ""), newID, code, fx)
    End If
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Function
    End If
    ShowInfo " „ Õ›Ÿ ”‰œ «·ﬁ»÷ " & DLookup("PaymentNumber", "CustomerPayments", "PaymentID = " & newID) & _
             IIf(IsBaseCurrency(code), "", vbCrLf & CurrencyNote(code, fx, Nz(frm!txtAmount.Value, 0)))
    If PrintAfter Then PrintVoucher "RECEIPT", newID
    frm!txtAmount.Value = Null
    frm!txtNotes.Value = Null
    PaymentCustomerChanged frm
    SavePayment = True
End Function

'==============================================================================
' Invoice view
'==============================================================================
Public Sub InvoiceViewLoad(ByVal frm As Access.Form)
    Dim rs As DAO.Recordset, id As Long
    Calendar = vbCalGreg
    If IsNull(frm.OpenArgs) Then
        ShowWarning "·„  ıÕœœ «·›« Ê—…."
        Exit Sub
    End If
    id = CLng(frm.OpenArgs)
    Set rs = CurrentDb.OpenRecordset(Tr("SELECT h.*, c.CustomerName, e.EmployeeName FROM (SalesInvoices AS h " & _
        "INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID) INNER JOIN Employees AS e " & _
        "ON h.EmployeeID = e.EmployeeID WHERE h.SalesInvoiceID = " & id), dbOpenSnapshot)
    If rs.EOF Then
        ShowWarning "«·›« Ê—… €Ì— „ÊÃÊœ…."
        Exit Sub
    End If
    frm!txtInvoiceID.Value = id
    frm!lblTitle.Caption = Tr("›« Ê—… " & rs!InvoiceNumber)
    frm!lblHeader.Caption = Tr("«· «—ÌŒ: " & Format$(rs!InvoiceDate, "yyyy/mm/dd hh:nn") & "    «·⁄„Ì·: " & _
        rs!CustomerName & "    «·ﬂ«‘Ì—: " & rs!EmployeeName & "    " & IIf(rs!PaymentType = "CREDIT", "¬Ã·", "‰ﬁœÌ") & _
        "    " & IIf(rs!InvoiceSubType = "STANDARD", "›« Ê—… ÷—Ì»Ì…", "›« Ê—… ÷—Ì»Ì… „»”ÿ…"))
    frm!lblTotals.Caption = Tr("ﬁ»· «·÷—Ì»…: " & Format$(rs!TaxableAmount, "#,##0.00") & "    «·÷—Ì»…: " & _
        Format$(rs!Tax, "#,##0.00") & "    «·≈Ã„«·Ì: " & Format$(rs!TotalAmount, "#,##0.00") & _
        "    «·„œ›Ê⁄: " & Format$(rs!PaidAmount, "#,##0.00") & "    «·„ »ﬁÌ: " & Format$(rs!RemainingAmount, "#,##0.00"))
    rs.Close
    frm!lstLines.RowSource = Tr("SELECT d.LineNumber AS [#], p.ProductName AS [«·’‰›], d.Quantity AS [ﬂ„Ì… «·’‰›], " & _
        "d.UnitPrice AS [«·”⁄— »œÊ‰ ÷—Ì»…], d.Discount AS [Œ’„ «·”ÿ—], d.Tax AS [«·÷—Ì»…], d.LineTotal AS [«·≈Ã„«·Ì] " & _
        "FROM SalesInvoiceDetails AS d INNER JOIN Products AS p ON d.ProductID = p.ProductID " & _
        "WHERE d.SalesInvoiceID = " & id & " ORDER BY d.LineNumber")
    frm!lstReturns.RowSource = Tr("SELECT ReturnNumber AS [«·„— Ã⁄], ReturnDate AS [«· «—ÌŒ], TotalAmount AS [«·ﬁÌ„…], " & _
        "r.Reason AS [”»» «·≈—Ã«⁄] FROM SalesReturns AS r WHERE SalesInvoiceID = " & id & " ORDER BY ReturnDate")
End Sub

'==============================================================================
' Printing
'==============================================================================
Public Function SavePrintView() As Integer
    ' Settings.InvoicePrintMode: what saving a sales invoice / return does.
    '   DIRECT  = print straight to the printer (no preview)
    '   PREVIEW = open the print preview
    '   NONE    = do not print (reprint later from the screen)  -> returns -1
    Select Case Nz(SettingValue("InvoicePrintMode"), "PREVIEW")
        Case "DIRECT": SavePrintView = acViewNormal
        Case "NONE": SavePrintView = -1
        Case Else: SavePrintView = POS_PRINT_VIEW
    End Select
End Function

Public Function ReprintView() As Integer
    ' A reprint the user asked for always prints: directly when the setting says so, else preview.
    If SavePrintView() = acViewNormal Then ReprintView = acViewNormal Else ReprintView = POS_PRINT_VIEW
End Function

Public Sub PrintAfterSave(ByVal DocKind As String, ByVal DocID As Long)
    Dim v As Integer
    v = SavePrintView()
    If v >= 0 Then PrintSalesDocument DocKind, DocID, False, v
End Sub

Public Sub PrintSalesDocument(ByVal DocKind As String, ByVal DocID As Long, Optional ByVal ForceA4 As Boolean = False, _
                              Optional ByVal PrintView As Integer = POS_PRINT_VIEW)
    Dim rpt As String, subType As String
    If DocKind = "SALE" Then
        subType = Nz(DLookup("InvoiceSubType", "SalesInvoices", "SalesInvoiceID = " & DocID), "SIMPLIFIED")
    Else
        subType = Nz(DLookup("InvoiceSubType", "SalesReturns", "SalesReturnID = " & DocID), "SIMPLIFIED")
    End If
    ' B2B (standard) invoices show the buyer details: always A4.
    If ForceA4 Or subType = "STANDARD" Then rpt = "rptSalesInvoiceA4" Else rpt = "rptSalesReceipt"
    If Not ReportExists(rpt) Then
        ShowWarning " ﬁ—Ì— «·ÿ»«⁄… €Ì— „ÊÃÊœ: " & rpt & vbCrLf & "‘€¯· BuildReports."
        Exit Sub
    End If
    On Error GoTo PrintFailed
    DoCmd.OpenReport rpt, PrintView, , "[DocKind] = '" & DocKind & "' AND [DocID] = " & DocID
    Exit Sub
PrintFailed:
    ' 2501 = printing cancelled by the user. The document is saved either way.
    If Err.Number <> 2501 Then ShowWarning " „ «·Õ›Ÿ ·ﬂ‰  ⁄–¯—  «·ÿ»«⁄…: " & Err.Description & vbCrLf & _
        " √ﬂœ „‰ «·ÿ«»⁄… «·«› —«÷Ì…° ÊÌ„ﬂ‰ﬂ ≈⁄«œ… «·ÿ»«⁄… ·«Õﬁ«."
End Sub

Public Sub DrawDocumentQR(ByVal rpt As Access.Report, ByVal DocKind As Variant, ByVal DocID As Variant, _
                          ByVal LeftTwips As Long, ByVal TopTwips As Long, ByVal SizeTwips As Long)
    ' Called from the Print event of the totals section of the invoice reports.
    Dim qr As Variant
    If IsNull(DocID) Then Exit Sub
    If DocKind = "RETURN" Then
        qr = DLookup("QRCodeData", "SalesReturns", "SalesReturnID = " & DocID)
    Else
        qr = DLookup("QRCodeData", "SalesInvoices", "SalesInvoiceID = " & DocID)
    End If
    If Not IsNull(qr) Then DrawQR rpt, CStr(qr), LeftTwips, TopTwips, SizeTwips
End Sub
