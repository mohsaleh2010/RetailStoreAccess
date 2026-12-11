Attribute VB_Name = "modVariants"
'==============================================================================
' modVariants  -  Retail Store Management System
'
' Sizes and colours (docs/120, module 11 of docs/69). The same rules live in Python (tools/variant_reference.py) and
' C# (RetailStore.Data/Services/VariantService.cs).
'   A product may be a model with variants, another may have none and stays as it is. The sizes and the colours typed
'   (separated by a comma, an Arabic comma or a line; a repeat dropped) make one product per size x colour (or per
'   size, or per colour, when only one list is typed). Each variant is a product of its own - its own code (the model
'   code + -01, -02 ...), barcode, stock, average cost and price - named "model - size - colour", with the category,
'   unit, prices, VAT category, supplier and the serial / warranty settings of the model, and keeps ParentProductID,
'   VariantSize and VariantColor. A pair the model already has is skipped. The model becomes HasVariants and
'   inactive, so the POS, the web, the devices and every report sell and count the variants with no change.
'   A product with stock cannot become a model; a variant cannot have variants.
'==============================================================================
Option Compare Database
Option Explicit

Private Const VARIANTS_FORM As String = "frmProductVariants"

'------------------------------------------------------------------------------
' The rules
'------------------------------------------------------------------------------
Public Function VariantValues(ByVal ValuesText As String) As Collection
    ' The sizes or colours typed: split on a comma, an Arabic comma or a line; trimmed; a repeat (without case) dropped.
    Dim parts() As String, i As Long, one As String, j As Long, seen As Boolean
    Set VariantValues = New Collection
    ValuesText = Replace(Replace(Replace(ValuesText, vbCr, vbLf), ChrW(&H60C), ","), vbLf, ",")
    parts = Split(ValuesText, ",")
    For i = LBound(parts) To UBound(parts)
        one = Trim$(Replace(parts(i), vbTab, " "))
        If Len(one) > 0 Then
            seen = False
            For j = 1 To VariantValues.Count
                If StrComp(VariantValues(j), one, vbTextCompare) = 0 Then seen = True
            Next j
            If Not seen Then VariantValues.Add one
        End If
    Next i
End Function

Public Function VariantName(ByVal ModelName As String, ByVal SizeText As String, ByVal ColorText As String) As String
    VariantName = ModelName
    If Len(SizeText) > 0 Then VariantName = VariantName & " - " & SizeText
    If Len(ColorText) > 0 Then VariantName = VariantName & " - " & ColorText
    VariantName = Left$(VariantName, 150)
End Function

Public Function VariantCode(ByVal ModelCode As String, ByVal n As Long) As String
    Dim suffix As String
    suffix = "-" & Format$(n, "00")
    VariantCode = Left$(ModelCode, 30 - Len(suffix)) & suffix
End Function

Private Function VariantPairs(ByVal Sizes As Collection, ByVal Colors As Collection) As Collection
    ' Every size x colour, sizes first; one list alone gives its values with the other part empty.
    Dim i As Long, j As Long
    Set VariantPairs = New Collection
    If Sizes.Count > 0 And Colors.Count > 0 Then
        For i = 1 To Sizes.Count
            For j = 1 To Colors.Count
                VariantPairs.Add Array(Sizes(i), Colors(j))
            Next j
        Next i
    ElseIf Sizes.Count > 0 Then
        For i = 1 To Sizes.Count
            VariantPairs.Add Array(Sizes(i), "")
        Next i
    Else
        For j = 1 To Colors.Count
            VariantPairs.Add Array("", Colors(j))
        Next j
    End If
End Function

Private Function VariantExists(ByVal ModelID As Long, ByVal SizeText As String, ByVal ColorText As String) As Boolean
    VariantExists = Not IsNull(DbValue("SELECT TOP 1 ProductID FROM Products WHERE ParentProductID = " & ModelID & _
                    " AND Nz(VariantSize, '') = " & SqlText(SizeText) & " AND Nz(VariantColor, '') = " & SqlText(ColorText)))
End Function

Private Function NewPairs(ByVal ModelID As Long, ByVal SizesText As String, ByVal ColorsText As String) As Collection
    Dim pairs As Collection, i As Long
    Set NewPairs = New Collection
    Set pairs = VariantPairs(VariantValues(SizesText), VariantValues(ColorsText))
    For i = 1 To pairs.Count
        If Not VariantExists(ModelID, pairs(i)(0), pairs(i)(1)) Then NewPairs.Add pairs(i)
    Next i
End Function

'------------------------------------------------------------------------------
' Making the variants
'------------------------------------------------------------------------------
Public Function GenerateVariantsProblem(ByVal ModelID As Long, ByVal SizesText As String, ByVal ColorsText As String) As String
    Dim sizes As Collection, colors As Collection, i As Long
    If Not CanScreenAction(VARIANTS_FORM, "ADD", True) Then
        GenerateVariantsProblem = "·«  „·ﬂ ’·«ÕÌ… «·≈÷«›… ›Ì ‘«‘… «·„ﬁ«”«  Ê«·√·Ê«‰."
        Exit Function
    End If
    If IsNull(DbValue("SELECT ProductID FROM Products WHERE ProductID = " & ModelID)) Then
        GenerateVariantsProblem = "«Œ — «·’‰›."
        Exit Function
    End If
    If Not IsNull(DbValue("SELECT ParentProductID FROM Products WHERE ProductID = " & ModelID)) Then
        GenerateVariantsProblem = "Â–« «·’‰› „ﬁ«” √Ê ·Ê‰ ·„ÊœÌ· ¬Œ—: «Œ — «·„ÊœÌ· ‰›”Â."
        Exit Function
    End If
    Set sizes = VariantValues(SizesText)
    Set colors = VariantValues(ColorsText)
    If sizes.Count = 0 And colors.Count = 0 Then
        GenerateVariantsProblem = "«ﬂ » «·„ﬁ«”«  √Ê «·√·Ê«‰: „›’Ê·… »›«’·… √Ê ”ÿ— ·ﬂ· „‰Â«."
        Exit Function
    End If
    For i = 1 To sizes.Count
        If Len(sizes(i)) > 20 Then
            GenerateVariantsProblem = "«·„ﬁ«” √ÿÊ· „‰ 20 Õ—›«: " & sizes(i)
            Exit Function
        End If
    Next i
    For i = 1 To colors.Count
        If Len(colors(i)) > 30 Then
            GenerateVariantsProblem = "«··Ê‰ √ÿÊ· „‰ 30 Õ—›«: " & colors(i)
            Exit Function
        End If
    Next i
    If Nz(DbValue("SELECT HasVariants FROM Products WHERE ProductID = " & ModelID), 0) = 0 Then
        If Nz(DbValue("SELECT CurrentQuantity FROM Products WHERE ProductID = " & ModelID), 0) <> 0 Then
            GenerateVariantsProblem = "··’‰› —’Ìœ ›Ì «·„Œ“Ê‰:  ı⁄„· «·„ﬁ«”«  Ê«·√·Ê«‰ ·’‰› »·« —’Ìœ° ›«·„ÊœÌ· ·« Ìı»«⁄."
            Exit Function
        End If
    End If
    If NewPairs(ModelID, SizesText, ColorsText).Count = 0 Then
        GenerateVariantsProblem = "ﬂ· Â–Â «·„ﬁ«”«  Ê«·√·Ê«‰ „ÊÃÊœ… ··„ÊœÌ·."
    End If
End Function

Public Function GenerateVariants(ByVal ModelID As Long, ByVal SizesText As String, ByVal ColorsText As String, _
                                 ByRef Created As Long) As String
    ' One product per new size x colour with the settings of the model, then the model inactive, in one transaction.
    Dim db As DAO.Database, ws As DAO.Workspace, rsModel As DAO.Recordset, rs As DAO.Recordset, inTrans As Boolean
    Dim pairs As Collection, i As Long, n As Long, code As String
    Created = 0
    GenerateVariants = GenerateVariantsProblem(ModelID, SizesText, ColorsText)
    If Len(GenerateVariants) > 0 Then Exit Function
    Set pairs = NewPairs(ModelID, SizesText, ColorsText)
    On Error GoTo EH
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    Set rsModel = db.OpenRecordset("SELECT * FROM Products WHERE ProductID = " & ModelID, dbOpenSnapshot, dbSeeChanges)
    Set rs = db.OpenRecordset("Products", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    For i = 1 To pairs.Count
        Do
            n = n + 1
            code = VariantCode(rsModel!ProductCode, n)
        Loop Until IsNull(DbValue("SELECT ProductID FROM Products WHERE ProductCode = " & SqlText(code)))
        rs.AddNew
        rs!ProductCode = code
        rs!ProductName = VariantName(rsModel!ProductName, pairs(i)(0), pairs(i)(1))
        If Len(Nz(rsModel!ProductNameEn, "")) > 0 Then rs!ProductNameEn = VariantName(rsModel!ProductNameEn, pairs(i)(0), pairs(i)(1))
        rs!CategoryID = rsModel!CategoryID
        rs!UnitID = rsModel!UnitID
        rs!PurchasePrice = Nz(rsModel!PurchasePrice, 0)
        rs!AverageCost = 0
        rs!SellingPrice = Nz(rsModel!SellingPrice, 0)
        rs!VATCategory = rsModel!VATCategory
        rs!CurrentQuantity = 0
        rs!MinimumQuantity = 0
        rs!SupplierID = rsModel!SupplierID
        rs!IsActive = True
        rs!TrackStock = rsModel!TrackStock
        rs!HasSerial = rsModel!HasSerial
        rs!WarrantyMonths = Nz(rsModel!WarrantyMonths, 0)
        rs!ParentProductID = ModelID
        If Len(pairs(i)(0)) > 0 Then rs!VariantSize = pairs(i)(0)
        If Len(pairs(i)(1)) > 0 Then rs!VariantColor = pairs(i)(1)
        rs.Update
    Next i
    rs.Close
    rsModel.Close
    db.Execute "UPDATE Products SET HasVariants = True, IsActive = False, UpdatedAt = " & SqlNow() & _
               " WHERE ProductID = " & ModelID, dbFailOnError + dbSeeChanges
    ws.CommitTrans
    inTrans = False
    Created = pairs.Count
    LogAction "PRODUCT_VARIANTS", "Products", CStr(ModelID), Created & ""
    Exit Function
EH:
    GenerateVariants = " ⁄–¯— ≈‰‘«¡ «·„ﬁ«”«  Ê«·√·Ê«‰: " & Err.Description
    Created = 0
    If inTrans Then ws.Rollback
End Function

'------------------------------------------------------------------------------
' One price for every variant
'------------------------------------------------------------------------------
Public Function VariantPriceProblem(ByVal ModelID As Long, ByVal Price As Currency) As String
    If Not CanScreenAction(VARIANTS_FORM, "EDIT", True) Then
        VariantPriceProblem = "·«  „·ﬂ ’·«ÕÌ… «· ⁄œÌ· ›Ì ‘«‘… «·„ﬁ«”«  Ê«·√·Ê«‰."
    ElseIf IsNull(DbValue("SELECT ProductID FROM Products WHERE ProductID = " & ModelID)) Then
        VariantPriceProblem = "«Œ — «·’‰›."
    ElseIf IsNull(DbValue("SELECT TOP 1 ProductID FROM Products WHERE ParentProductID = " & ModelID)) Then
        VariantPriceProblem = "«·’‰› ·Ì” ·Â „ﬁ«”«  Ê√·Ê«‰."
    ElseIf Price <= 0 Then
        VariantPriceProblem = "«ﬂ » ”⁄— «·»Ì⁄."
    End If
End Function

Public Function ApplyVariantPrice(ByVal ModelID As Long, ByVal Price As Currency) As String
    ApplyVariantPrice = VariantPriceProblem(ModelID, Price)
    If Len(ApplyVariantPrice) > 0 Then Exit Function
    On Error GoTo EH
    CurrentDb.Execute "UPDATE Products SET SellingPrice = " & Str$(CDbl(Price)) & ", UpdatedAt = " & SqlNow() & _
                      " WHERE ProductID = " & ModelID & " OR ParentProductID = " & ModelID, dbFailOnError + dbSeeChanges
    LogAction "VARIANT_PRICE", "Products", CStr(ModelID), Format$(Price, "0.00")
    Exit Function
EH:
    ApplyVariantPrice = " ⁄–¯—  ÿ»Ìﬁ «·”⁄—: " & Err.Description
End Function

'------------------------------------------------------------------------------
' Screen frmProductVariants (OpenArgs = a product id; a variant opens its model)
'------------------------------------------------------------------------------
Public Sub VariantsLoad(ByVal frm As Access.Form)
    Dim args As String, product As Long, parentID As Variant
    Calendar = vbCalGreg
    args = Nz(frm.OpenArgs, "")
    If IsNumeric(args) And Len(args) > 0 Then
        product = CLng(args)
        If product > 0 Then
            parentID = DbValue("SELECT ParentProductID FROM Products WHERE ProductID = " & product)
            If Not IsNull(parentID) Then product = parentID
            frm!cboModel.Value = product
        End If
    End If
    VariantsModelPicked frm
End Sub

Public Sub VariantsModelPicked(ByVal frm As Access.Form)
    Dim model As Long, info As String
    model = Nz(frm!cboModel.Value, 0)
    frm!lstVariants.RowSource = Tr("SELECT ProductID, ProductCode AS [«·ﬂÊœ], ProductName AS [«”„ «·’‰›], VariantSize AS " & _
        "[«·„ﬁ«”], VariantColor AS [«··Ê‰], CurrentQuantity AS [«·—’Ìœ], Format(SellingPrice, '#,##0.00') AS [”⁄— «·»Ì⁄], " & _
        "IIf(IsActive <> 0, '‰‘ÿ', '€Ì— ‰‘ÿ') AS [«·Õ«·…] FROM VariantStockQuery WHERE ModelID = " & model & _
        " ORDER BY VariantSize, VariantColor")
    If model > 0 Then
        info = "ﬂÊœ «·„ÊœÌ· " & Nz(DbValue("SELECT ProductCode FROM Products WHERE ProductID = " & model), "") & _
               "   «·„ﬁ«”«  Ê«·√·Ê«‰ " & Nz(DbValue("SELECT Count(*) FROM Products WHERE ParentProductID = " & model), 0) & _
               "   «·—’Ìœ " & Nz(DbValue("SELECT Sum(CurrentQuantity) FROM Products WHERE ParentProductID = " & model), 0)
        frm!txtPrice.Value = Nz(DbValue("SELECT SellingPrice FROM Products WHERE ProductID = " & model), Null)
    Else
        info = "«Œ — «·’‰›"
    End If
    frm!lblModelInfo.Caption = Tr(info)
End Sub

Public Sub VariantsGenerate(ByVal frm As Access.Form)
    Dim msg As String, created As Long
    msg = GenerateVariants(Nz(frm!cboModel.Value, 0), Nz(frm!txtSizes.Value, ""), Nz(frm!txtColors.Value, ""), created)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "√ı‰‘∆ " & created & " ’‰› »„ﬁ«”« Â Ê√·Ê«‰Â° Ê«·„ÊœÌ· ’«— €Ì— ‰‘ÿ."
    frm!txtSizes.Value = Null
    frm!txtColors.Value = Null
    VariantsModelPicked frm
End Sub

Public Sub VariantsApplyPrice(ByVal frm As Access.Form)
    Dim msg As String
    msg = ApplyVariantPrice(Nz(frm!cboModel.Value, 0), CCur(Nz(frm!txtPrice.Value, 0)))
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "ÿı»ˆ¯ﬁ «·”⁄— ⁄·Ï «·„ÊœÌ· Êﬂ· „ﬁ«”« Â Ê√·Ê«‰Â."
    VariantsModelPicked frm
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckVar(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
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

Public Function TestVariants() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim model As Long, n As Long, variantID As Long, plain As Long
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    Debug.Print "=== TestVariants  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckVar VariantValues("S, M" & vbCrLf & "m" & ChrW(&H60C) & " L ").Count = 3, "›«’·… √Ê ›«’·… ⁄—»Ì… √Ê ”ÿ— Ê«·„ﬂ—— Ìı —ﬂ", _
             passed, failed, Report
    CheckVar VariantName("ﬁ„Ì’", "M", "") = "ﬁ„Ì’ - M" And VariantCode("TS", 3) = "TS-03", "«·«”„ Ê«·ﬂÊœ", passed, failed, Report

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    CurrentDb.Execute "INSERT INTO Products (ProductCode, ProductName, CategoryID, UnitID, SellingPrice, PurchasePrice, " & _
                      "CurrentQuantity, AverageCost) VALUES ('TEST-VAR', 'TEST ﬁ„Ì’', " & _
                      Nz(DbValue("SELECT Min(CategoryID) FROM Categories"), 1) & ", " & _
                      Nz(DbValue("SELECT Min(UnitID) FROM Units"), 1) & ", 100, 60, 0, 0)", dbFailOnError + dbSeeChanges
    model = DbValue("SELECT ProductID FROM Products WHERE ProductCode = 'TEST-VAR'")
    CurrentDb.Execute "INSERT INTO Products (ProductCode, ProductName, CategoryID, UnitID, SellingPrice, PurchasePrice, " & _
                      "CurrentQuantity, AverageCost) VALUES ('TEST-VAR-PLAIN', 'TEST ’‰› »·« „ﬁ«”« ', " & _
                      Nz(DbValue("SELECT Min(CategoryID) FROM Categories"), 1) & ", " & _
                      Nz(DbValue("SELECT Min(UnitID) FROM Units"), 1) & ", 10, 6, 5, 6)", dbFailOnError + dbSeeChanges
    plain = DbValue("SELECT ProductID FROM Products WHERE ProductCode = 'TEST-VAR-PLAIN'")
    CheckVar Len(GenerateVariantsProblem(model, "", "")) > 0, "»·« „ﬁ«”«  Ê·« √·Ê«‰ „—›Ê÷", passed, failed, Report
    CheckVar Len(GenerateVariantsProblem(plain, "S", "")) > 0, "’‰› ·Â —’Ìœ ·« Ì’Ì— „ÊœÌ·«", passed, failed, Report
    msg = GenerateVariants(model, "S, M", "√Õ„—" & vbCrLf & "√“—ﬁ", n)
    CheckVar Len(msg) = 0 And n = 4 And Nz(DbValue("SELECT Count(*) FROM Products WHERE ParentProductID = " & model), 0) = 4, _
             "„ﬁ«”«‰ ◊ ·Ê‰«‰ = 4 √’‰«› " & msg, passed, failed, Report
    CheckVar Nz(DbValue("SELECT ProductName FROM Products WHERE ProductCode = 'TEST-VAR-01'"), "") = "TEST ﬁ„Ì’ - S - √Õ„—" _
             And Nz(DbValue("SELECT SellingPrice FROM Products WHERE ProductCode = 'TEST-VAR-04'"), 0) = 100, _
             "«”„ «·„ﬁ«” Ê«··Ê‰ Ê”⁄— «·„ÊœÌ·", passed, failed, Report
    CheckVar Nz(DbValue("SELECT IsActive FROM Products WHERE ProductID = " & model), True) = False And _
             Nz(DbValue("SELECT HasVariants FROM Products WHERE ProductID = " & model), False) <> False, _
             "«·„ÊœÌ· ’«— €Ì— ‰‘ÿ Ê·Â „ﬁ«”« ", passed, failed, Report
    msg = GenerateVariants(model, "S, L", "√Õ„—", n)
    CheckVar Len(msg) = 0 And n = 1 And Nz(DbValue("SELECT VariantSize FROM Products WHERE ProductCode = 'TEST-VAR-05'"), "") = "L", _
             "«·„ÊÃÊœ ·« Ì ﬂ—— Ê«·ÃœÌœ »«·ﬂÊœ «· «·Ì " & msg, passed, failed, Report
    CheckVar Len(GenerateVariantsProblem(model, "S", "√Õ„—")) > 0, "ﬂ· «·„ÿ·Ê» „ÊÃÊœ „—›Ê÷", passed, failed, Report
    variantID = DbValue("SELECT ProductID FROM Products WHERE ProductCode = 'TEST-VAR-01'")
    CheckVar Len(GenerateVariantsProblem(variantID, "XL", "")) > 0, "«·„ﬁ«” ·« ÌﬂÊ‰ „ÊœÌ·«", passed, failed, Report
    CheckVar Len(VariantPriceProblem(plain, 50)) > 0 And Len(VariantPriceProblem(model, 0)) > 0, _
             "«·”⁄— ·„ÊœÌ· ·Â „ﬁ«”«  Ê»”⁄— √ﬂ»— „‰ ’›—", passed, failed, Report
    msg = ApplyVariantPrice(model, 120)
    CheckVar Len(msg) = 0 And Nz(DbValue("SELECT Count(*) FROM Products WHERE ParentProductID = " & model & _
             " AND SellingPrice = 120"), 0) = 5, "”⁄— Ê«Õœ ·ﬂ· «·„ﬁ«”«  " & msg, passed, failed, Report
    CheckVar Nz(DbValue("SELECT Count(*) FROM VariantStockQuery WHERE ModelID = " & model), 0) = 5 And _
             IsNull(DbValue("SELECT ModelID FROM VariantStockQuery WHERE ProductID = " & plain)), _
             " ﬁ—Ì— «·√—’œ… ··„ÊœÌ· ›ﬁÿ", passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckVar False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  «·„ﬁ«”«  Ê«·√·Ê«‰ ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestVariants"
        TestVariants = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, _
                "TestVariants"
    End If
End Function
