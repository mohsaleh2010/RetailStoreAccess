Attribute VB_Name = "modBuildForms"
'==============================================================================
' modBuildForms  -  Retail Store Management System (Phase 5: Forms)
'
' GENERATED FILE - do not edit by hand.
' Source of truth: tools/forms.py  ->  python3 tools/generate.py
'
' Public procedures (run from the Immediate window, Ctrl+G):
'   BuildForms     (re)creates every screen. Existing screens with the same
'                  names are replaced - do not edit the generated screens by hand.
'   TestForms      opens every screen and runs the screen tests through the
'                  screens themselves; test records are removed afterwards.
'
' Requires: modCommon, modStartup, modForms, modScreens, modAppData,
'           modQueryParams, and Phases 2-4 (tables, relationships, queries).
'
' If the screens appear mirrored (labels on the wrong side of the inputs),
' set MIRROR_LAYOUT = True below and run BuildForms again.
' The interface language of this file (modLang.UiLanguage) decides the
' direction: an English file is left-to-right and every screen is mirrored;
' captions, lists, record sources and the screen code are translated by Tr.
'==============================================================================
Option Compare Database
Option Explicit

Private Const MIRROR_LAYOUT As Boolean = False
Private Const EP As String = "[Event Procedure]"
Private Const FORM_NAMES As String = "frmMain,frmProducts,frmCustomers,frmSuppliers,frmExpenses,frmCurrencies,frmCurrencyRates,frmSalesReps,frmRepTargets,frmRouteStops,frmRepPrices,frmRecurring,frmUsers,frmCostCenters,frmEmployeePay,frmCategories,frmUnits,frmProductUnits,frmPriceLists,frmPromotions,frmCoupons,frmSalaryTaxBrackets,frmPriceListItems,frmExpenseTypes,frmCashBoxes,frmCashBoxUsers,frmWarehouses,frmStockParties,frmBanks," & _
    "frmAccounts,frmSettings,frmLabelSettings,frmSearch,frmReportCenter,frmPOSLines,frmPOS,frmReturnLines,frmSalesReturn,frmCustomerPayment,frmSalesInvoice,frmPurchaseLines,frmPurchaseInvoice,frmPurchaseReturnLines,frmPurchaseReturn,frmSupplierPayment,frmPurchaseView,frmInventory,frmStockCountLines,frmStockCount,frmStockTransferLines,frmStockTransfer,frmStockDocumentLines,frmStockDocument," & _
    "frmStockNoteLines,frmStockNote,frmLogin,frmChangePassword,frmRolePermLines,frmRoles,frmUserScreenLines,frmUserScreens,frmActivation,frmBackup,frmLabelLines,frmBarcodeLabels,frmTouchLines,frmTouchPOS,frmTouchPay,frmCafePOS,frmCafeItem,frmTreasury,frmCashVoucher,frmCashClosing,frmCashTransfers,frmJournal,frmJournalEntry,frmManualLines,frmManualEntry,frmLedger,frmFinancials,frmPeriodClosing," & _
    "frmFiscalPeriods,frmVatReturn,frmAging,frmAllocation,frmBankTx,frmBankRecon,frmCheques,frmAssets,frmDepreciation,frmAssetChanges,frmPayrollLines,frmPayroll,frmBudgetLines,frmBudget,frmAccounting,frmAuditLog,frmCommissionLines,frmCommissions,frmEnglishNameLines,frmEnglishNames,frmEInvoices,frmZatcaSetup,frmEtaSetup,frmOpeningAccountLines,frmOpeningCustomers,frmOpeningSuppliers,frmOpeningBoxes," & _
    "frmOpeningBanks,frmOpeningStock,frmOpeningBalances,frmSalesOrderLines,frmSalesOrder,frmPurchaseOrderLines,frmPurchaseOrder,frmQuotationLines,frmQuotation,frmRepDay,frmRepVisits,frmSqlServer,frmOfficeSync,frmInstallments,frmLoyalty,frmSerials,frmBatches,frmLandedCosts,frmAssembly,frmHR,frmAttendance,frmMyAttendance,frmApprovals,frmAttachments,frmMessages,frmMessageSettings,frmProductVariants"

Private m_frm As Access.Form
Private m_tmpName As String
Private m_width As Long
Private m_built As Long
Private m_failed As Long
Private m_passed As Long
Private m_report As String
Private m_warnings As String

'------------------------------------------------------------------------------
' Public entry points
'------------------------------------------------------------------------------
Public Function BuildForms() As Boolean
    On Error GoTo EH
    m_built = 0: m_failed = 0: m_report = "": m_warnings = ""
    Debug.Print "=== BuildForms  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    CloseAllForms
    EnsureLocalTables                      ' tmp* working tables of the sales and purchase screens (modPOS)
    DoCmd.Echo False, "جاري بناء الشاشات..."
    BuildAllForms
    DoCmd.Echo True
    Application.RefreshDatabaseWindow
    Debug.Print "--- تم بناء: " & m_built & " | فشل: " & m_failed
    If Len(m_warnings) > 0 Then Debug.Print "تنبيهات:" & vbCrLf & m_warnings

    If m_failed = 0 Then
        MsgBox "تم بناء الشاشات بنجاح (" & m_built & " شاشة)." & vbCrLf & vbCrLf & _
               "الخطوة التالية: شغّل TestForms ثم افتح frmMain", vbInformation + MSG_RTL, "BuildForms"
        BuildForms = True
    Else
        MsgBox "فشل بناء " & m_failed & " شاشة:" & vbCrLf & vbCrLf & Left$(m_report, 900), _
               vbExclamation + MSG_RTL, "BuildForms"
    End If
    Exit Function
EH:
    DoCmd.Echo True
    MsgBox "خطأ " & Err.Number & ": " & Err.Description, vbCritical + MSG_RTL, "BuildForms"
End Function

Public Function TestForms() As Boolean
    Dim f As Variant, lastLog As Long
    m_passed = 0: m_failed = 0: m_report = ""
    Debug.Print "=== TestForms  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    Calendar = vbCalGreg
    CloseAllForms
    lastLog = Nz(DMax("LogID", "AuditLog"), 0)
    EnsureTestUser                         ' run as the administrator when nobody is logged in
    g_SilentMode = True
    g_AutoAnswer = True

    For Each f In Split(FORM_NAMES, ",")
        CheckFormOpens CStr(f)
    Next
    TestHelpers
    TestProductScreen
    TestCustomerScreen
    TestExpenseScreen
    TestSearch
    TestReportCenter

    CleanUpTestData lastLog
    g_SilentMode = False
    Debug.Print "--- نجح: " & m_passed & " | فشل: " & m_failed
    If m_failed = 0 Then
        TestMsg "جميع اختبارات الشاشات ناجحة (" & m_passed & " اختبارًا)." & vbCrLf & _
               "تم حذف بيانات الاختبار.", vbInformation + MSG_RTL, "TestForms"
        TestForms = True
    Else
        TestMsg "نجح " & m_passed & " وفشل " & m_failed & ":" & vbCrLf & vbCrLf & _
               Left$(m_report, 900), vbExclamation + MSG_RTL, "TestForms"
    End If
    Exit Function

EH:
    Dim errText As String
    errText = "خطأ غير متوقع " & Err.Number & ": " & Err.Description
    Debug.Print errText
    On Error Resume Next
    CloseAllForms
    CleanUpTestData lastLog
    g_SilentMode = False
    TestMsg errText, vbCritical + MSG_RTL, "TestForms"
End Function

'------------------------------------------------------------------------------
' Form building helpers
'------------------------------------------------------------------------------
Private Sub StartForm(ByVal FinalName As String, ByVal Caption As String, ByVal RecordSource As String, _
                      ByVal FormWidth As Long, ByVal FormHeight As Long, ByVal IsPopup As Boolean, _
                      ByVal AllowAdd As Boolean, ByVal AllowEdit As Boolean, ByVal TagText As String)
    If FormExists(FinalName) Then DoCmd.DeleteObject acForm, FinalName
    Set m_frm = CreateForm()
    m_tmpName = m_frm.Name
    m_width = FormWidth
    SetFormProp "Orientation", IIf(UiEnglish(), 0, 1)     ' right-to-left, or left-to-right in English
    m_frm.Caption = Tr(Caption)
    m_frm.RecordSource = Tr(RecordSource)
    m_frm.DefaultView = 0                        ' single form
    m_frm.RecordSelectors = False
    m_frm.NavigationButtons = False
    m_frm.DividingLines = False
    m_frm.ScrollBars = 0
    m_frm.AutoCenter = True
    m_frm.AutoResize = True
    m_frm.PopUp = IsPopup
    m_frm.Modal = IsPopup
    m_frm.BorderStyle = IIf(IsPopup, 3, 2)       ' dialog / sizable
    m_frm.ShortcutMenu = False
    m_frm.KeyPreview = True
    m_frm.Cycle = 1                              ' Tab stays on the current record
    m_frm.AllowAdditions = AllowAdd
    m_frm.AllowEdits = AllowEdit
    m_frm.AllowDeletions = False                 ' deleting goes through the Delete button
    m_frm.Tag = Tr(TagText)                      ' the list query of a data screen has captions
    SetFormProp "AllowDatasheetView", False
    SetFormProp "AllowLayoutView", False
    m_frm.Width = FormWidth
    m_frm.Section(acDetail).Height = FormHeight
    m_frm.Section(acDetail).BackColor = CLR_BACKGROUND
    m_frm.HasModule = True
End Sub

Private Sub FinishForm(ByVal FinalName As String, ByVal Code As String)
    Dim mdl As Access.Module, i As Long, hasExplicit As Boolean
    Set mdl = m_frm.Module
    For i = 1 To mdl.CountOfDeclarationLines
        If Trim$(mdl.Lines(i, 1)) = "Option Explicit" Then hasExplicit = True
    Next
    If Not hasExplicit Then mdl.InsertLines mdl.CountOfDeclarationLines + 1, "Option Explicit"
    mdl.AddFromString Tr(Code)
    DoCmd.Close acForm, m_tmpName, acSaveYes
    DoCmd.Rename FinalName, acForm, m_tmpName
    m_built = m_built + 1
    Debug.Print "  + " & FinalName
End Sub

Private Sub AbortForm(ByVal FinalName As String, ByVal ErrNumber As Long, ByVal ErrText As String)
    Fail FinalName & ": خطأ " & ErrNumber & " - " & ErrText
    On Error Resume Next
    DoCmd.Close acForm, m_tmpName, acSaveNo
End Sub

Private Function NewCtl(ByVal CtlType As AcControlType, ByVal CtlName As String, ByVal L As Long, _
                     ByVal T As Long, ByVal W As Long, ByVal H As Long, _
                     Optional ByVal ParentName As String = "", _
                     Optional ByVal ColumnName As String = "") As Access.Control
    Dim x As Long
    If MirrorLayout() Then x = m_width - L - W Else x = L
    Set NewCtl = CreateControl(m_tmpName, CtlType, acDetail, ParentName, ColumnName, x, T, W, H)
    NewCtl.Name = CtlName
End Function

Private Function AddRect(ByVal CtlName As String, ByVal L As Long, ByVal T As Long, ByVal W As Long, _
                         ByVal H As Long, ByVal Color As Long) As Access.Control
    Dim c As Access.Control
    Set c = NewCtl(acRectangle, CtlName, L, T, W, H)
    c.BackStyle = 1
    c.BackColor = Color
    c.BorderStyle = 0
    c.SpecialEffect = 0
    Set AddRect = c
End Function

Private Function AddLabel(ByVal CtlName As String, ByVal Caption As String, ByVal L As Long, _
                          ByVal T As Long, ByVal W As Long, ByVal H As Long, ByVal FontSize As Integer, _
                          ByVal Bold As Boolean, ByVal Color As Long, ByVal ParentName As String, _
                          ByVal TextAlign As Integer) As Access.Control
    Dim c As Access.Control
    Set c = NewCtl(acLabel, CtlName, L, T, W, H, ParentName)
    If Len(Caption) = 0 Then Caption = " "          ' empty labels are deleted by Access
    c.Caption = Tr(Caption)
    c.FontName = FONT_NAME
    c.FontSize = FontSize
    c.FontBold = Bold
    c.ForeColor = Color
    c.BackStyle = 0
    c.TextAlign = UiAlign(TextAlign)
    Set AddLabel = c
End Function

Private Function AddIcon(ByVal CtlName As String, ByVal Glyph As String, ByVal L As Long, _
                         ByVal T As Long, ByVal W As Long, ByVal H As Long, ByVal FontSize As Integer, _
                         ByVal Bold As Boolean, ByVal Color As Long, ByVal ParentName As String, _
                         ByVal TextAlign As Integer) As Access.Control
    Dim c As Access.Control
    Set c = AddLabel(CtlName, Glyph, L, T, W, H, FontSize, Bold, Color, ParentName, 2)
    c.FontName = ICON_FONT
    Set AddIcon = c
End Function

Private Sub StyleInput(ByVal c As Access.Control)
    c.FontName = FONT_NAME
    c.FontSize = 11
    c.ForeColor = CLR_TEXT
    c.BackColor = CLR_SURFACE
    c.BorderStyle = 1
    c.BorderColor = CLR_BORDER
    c.SpecialEffect = 0
End Sub

Private Function AddText(ByVal CtlName As String, ByVal Source As String, ByVal L As Long, _
                         ByVal T As Long, ByVal W As Long, ByVal H As Long) As Access.Control
    Dim c As Access.Control
    Set c = NewCtl(acTextBox, CtlName, L, T, W, H, "", Source)
    StyleInput c
    Set AddText = c
End Function

Private Function AddCombo(ByVal CtlName As String, ByVal Source As String, ByVal L As Long, _
                          ByVal T As Long, ByVal W As Long, ByVal H As Long, ByVal Rows As String, _
                          ByVal ColumnCount As Integer, ByVal ColumnWidths As String) As Access.Control
    Dim c As Access.Control
    Set c = NewCtl(acComboBox, CtlName, L, T, W, H, "", Source)
    StyleInput c
    If UCase$(Left$(Rows, 6)) = "SELECT" Then
        c.RowSourceType = "Table/Query"
    Else
        c.RowSourceType = "Value List"
    End If
    c.RowSource = Tr(Rows)
    c.ColumnCount = ColumnCount
    c.ColumnWidths = ColumnWidths
    c.BoundColumn = 1
    c.LimitToList = True
    c.ListRows = 12
    SetCtlProp c, "AllowValueListEdits", False
    Set AddCombo = c
End Function

Private Function AddCheck(ByVal CtlName As String, ByVal Source As String, ByVal L As Long, _
                          ByVal T As Long) As Access.Control
    Set AddCheck = NewCtl(acCheckBox, CtlName, L, T, 284, 284, "", Source)
End Function

Private Function AddList(ByVal CtlName As String, ByVal L As Long, ByVal T As Long, ByVal W As Long, _
                         ByVal H As Long, ByVal ColumnCount As Integer, ByVal ColumnWidths As String, _
                         ByVal ColumnHeads As Boolean) As Access.Control
    Dim c As Access.Control
    Set c = NewCtl(acListBox, CtlName, L, T, W, H)
    StyleInput c
    c.FontSize = 10
    c.RowSourceType = "Table/Query"
    c.ColumnCount = ColumnCount
    If Len(ColumnWidths) > 0 Then c.ColumnWidths = ColumnWidths
    c.ColumnHeads = ColumnHeads
    c.BoundColumn = 1
    Set AddList = c
End Function

Private Function AddImage(ByVal CtlName As String, ByVal L As Long, ByVal T As Long, ByVal W As Long, _
                          ByVal H As Long) As Access.Control
    ' Picture loaded at run time (product / category images on the touch screens), scaled to fit.
    Dim c As Access.Control
    Set c = NewCtl(acImage, CtlName, L, T, W, H)
    c.SizeMode = 3                                   ' acOLESizeZoom
    c.BorderStyle = 0
    c.BackStyle = 0
    c.PictureType = 1                                ' linked
    Set AddImage = c
End Function

Private Function AddSubform(ByVal CtlName As String, ByVal SourceObject As String, ByVal L As Long, _
                            ByVal T As Long, ByVal W As Long, ByVal H As Long) As Access.Control
    Dim c As Access.Control
    Set c = NewCtl(acSubform, CtlName, L, T, W, H)
    c.SourceObject = SourceObject
    c.BorderStyle = 1
    c.BorderColor = CLR_BORDER
    c.SpecialEffect = 0
    Set AddSubform = c
End Function

Private Function AddButton(ByVal CtlName As String, ByVal Caption As String, ByVal L As Long, _
                           ByVal T As Long, ByVal W As Long, ByVal H As Long, _
                           ByVal Style As String) As Access.Control
    Dim c As Access.Control, back As Long, hover As Long, fore As Long
    Set c = NewCtl(acCommandButton, CtlName, L, T, W, H)
    c.Caption = Tr(Caption)
    c.FontName = FONT_NAME
    c.FontSize = IIf(Style = "nav", 12, 11)
    c.FontBold = True
    Select Case Style
        Case "primary": back = CLR_ACCENT: hover = CLR_ACCENT_HOVER: fore = CLR_SURFACE
        Case "danger":  back = CLR_DANGER: hover = CLR_DANGER_HOVER: fore = CLR_SURFACE
        Case "nav":     back = CLR_PRIMARY: hover = CLR_PRIMARY_HOVER: fore = CLR_SIDEBAR_TEXT
        Case Else:      back = CLR_SECONDARY: hover = CLR_SECONDARY_HOVER: fore = CLR_TEXT
    End Select
    ' Modern button colours (Access 2010+); older versions keep the system look.
    SetCtlProp c, "UseTheme", True
    SetCtlProp c, "BackColor", back
    SetCtlProp c, "HoverColor", hover
    SetCtlProp c, "PressedColor", CLR_PRIMARY_PRESSED
    SetCtlProp c, "ForeColor", fore
    SetCtlProp c, "HoverForeColor", IIf(Style = "secondary", CLR_TEXT, CLR_SURFACE)
    SetCtlProp c, "PressedForeColor", CLR_SURFACE
    SetCtlProp c, "BorderStyle", 0
    SetCtlProp c, "CursorOnHover", 1
    Set AddButton = c
End Function

Private Sub SetCtlProp(ByVal c As Access.Control, ByVal PropName As String, ByVal Value As Variant)
    On Error Resume Next
    If PropName = "TextAlign" Then Value = UiAlign(Value)
    c.Properties(PropName).Value = Tr(Value)
    If Err.Number <> 0 Then
        m_warnings = m_warnings & "  " & m_tmpName & "." & c.Name & "." & PropName & _
                     ": " & Err.Description & vbCrLf
    End If
End Sub

Private Function MirrorLayout() As Boolean
    ' The design is right-to-left; an English file mirrors every screen.
    MirrorLayout = (MIRROR_LAYOUT Xor UiEnglish())
End Function

Private Sub SetFormProp(ByVal PropName As String, ByVal Value As Variant)
    On Error Resume Next
    m_frm.Properties(PropName).Value = Value
    If Err.Number <> 0 Then m_warnings = m_warnings & "  form." & PropName & ": " & Err.Description & vbCrLf
End Sub

Private Sub CloseAllForms()
    Dim i As Long
    For i = Forms.Count - 1 To 0 Step -1
        DoCmd.Close acForm, Forms(i).Name, acSaveNo
    Next
End Sub

'------------------------------------------------------------------------------
' Tests
'------------------------------------------------------------------------------
Private Sub CheckFormOpens(ByVal FormName As String)
    Dim frm As Access.Form, ctl As Access.Control, rs As DAO.Recordset
    On Error GoTo EH
    ' frmCafeItem shows the drink chosen on frmCafePOS: give it one
    If FormName = "frmCafeItem" Then TempVars.Add "CafeItemID", Nz(DMin("ProductID", "Products", "IsActive <> 0"), 0)
    DoCmd.OpenForm FormName, acNormal, , , , acHidden
    If Not CurrentProject.AllForms(FormName).IsLoaded Then
        ' a dialog that closes itself when it has nothing to show (no product yet)
        Record True, "الشاشة " & FormName & " تفتح وتُغلق نفسها لعدم وجود بيانات تعرضها"
        Exit Sub
    End If
    Set frm = Forms(FormName)
    For Each ctl In frm.Controls
        If ctl.ControlType = acComboBox Or ctl.ControlType = acListBox Then
            If ctl.RowSourceType = "Table/Query" And Len(ctl.RowSource) > 0 Then
                Set rs = CurrentDb.OpenRecordset(ctl.RowSource, dbOpenSnapshot)
                rs.Close
            End If
        End If
    Next
    DoCmd.Close acForm, FormName, acSaveNo
    Record True, "الشاشة " & FormName & " تفتح وكل قوائمها تعمل"
    Exit Sub
EH:
    Record False, "الشاشة " & FormName & ": خطأ " & Err.Number & " - " & Err.Description
    On Error Resume Next
    DoCmd.Close acForm, FormName, acSaveNo
End Sub

Private Sub TestHelpers()
    Call Record(RoundMoney(2.345) = 2.35, "تقريب 2.345 = 2.35 (وليس 2.34 كما في Round)")
    Call Record(RoundMoney(2.344) = 2.34, "تقريب 2.344 = 2.34")
    Call Record(RoundMoney(-2.345) = -2.35, "تقريب -2.345 = -2.35")
    Call Record(RoundMoney(149.999, 2) = 150, "تقريب 149.999 = 150")
    Call Record(LikePattern("a'b*") = "'*a''b[*]*'", "تهريب نص البحث")
    Call Record(SqlDate(DateSerial(2026, 3, 15) + TimeSerial(14, 5, 9)) = "#2026-03-15 14:05:09#", _
                "صيغة التاريخ في SQL")
End Sub

Private Sub TestProductScreen()
    Dim frm As Access.Form, code As String, seqBefore As Long
    seqBefore = DLookup("NextValue", "Sequences", "SequenceName = 'PRODUCT_CODE'")
    DoCmd.OpenForm "frmProducts", acNormal, , , , acHidden
    Set frm = Forms("frmProducts")

    FormAction frm, "NEW"
    frm!ProductName.Value = "TEST-UI منتج"
    frm!Barcode.Value = "TESTUI0001"
    frm!PurchasePrice.Value = 7
    frm!SellingPrice.Value = 11.5
    Call Record(SaveRecord(frm), "حفظ منتج جديد من شاشة المنتجات")
    code = Nz(DLookup("ProductCode", "Products", "Barcode = 'TESTUI0001'"), "")
    Call Record(code Like "P#####", "توليد كود المنتج تلقائيًا (" & code & ")")
    Call Record(Nz(DLookup("AverageCost", "Products", "Barcode = 'TESTUI0001'"), -1) = 7, _
                "متوسط التكلفة لمنتج جديد = سعر الشراء")
    Call Record(Nz(DLookup("CurrentQuantity", "Products", "Barcode = 'TESTUI0001'"), -1) = 0, _
                "الكمية الابتدائية = 0")

    FormAction frm, "NEW"
    frm!ProductName.Value = "TEST-UI منتج 2"
    frm!Barcode.Value = "TESTUI0001"
    Call Record(Not SaveRecord(frm), "رفض باركود مكرر برسالة واضحة")
    frm.Undo

    FormAction frm, "NEW"
    frm!Barcode.Value = "TESTUI0002"
    Call Record(Not SaveRecord(frm), "رفض منتج بدون اسم")
    frm.Undo

    frm!txtSearch.Value = "TESTUI0001"
    RefreshList frm
    Call Record(frm!lstItems.ListCount = 2, "البحث في قائمة المنتجات بالباركود")
    DoCmd.Close acForm, "frmProducts", acSaveNo
    CurrentDb.Execute "UPDATE [Sequences] SET [NextValue] = " & seqBefore & _
                      " WHERE [SequenceName] = 'PRODUCT_CODE'", dbFailOnError + dbSeeChanges
End Sub

Private Sub TestCustomerScreen()
    Dim frm As Access.Form, id As Variant
    DoCmd.OpenForm "frmCustomers", acNormal, , , , acHidden
    Set frm = Forms("frmCustomers")

    FormAction frm, "NEW"
    frm!CustomerName.Value = "TEST-UI عميل"
    frm!Mobile.Value = "0500000000"
    frm!Email.Value = "abc"
    Call Record(Not SaveRecord(frm), "رفض بريد إلكتروني غير صحيح")
    frm!Email.Value = "test@example.com"
    frm!OpeningBalance.Value = 75
    Call Record(SaveRecord(frm), "حفظ عميل برصيد افتتاحي")
    id = DLookup("CustomerID", "Customers", "CustomerName = 'TEST-UI عميل'")
    Call Record(Nz(DLookup("CurrentBalance", "Customers", "CustomerID = " & Nz(id, 0)), -1) = 75, _
                "الرصيد الحالي = الرصيد الافتتاحي")
    Call Record(DCount("*", "IntegrityCheckQuery", "IssueCode = 'CUSTOMER_BALANCE'") = 0, _
                "رصيد العميل مطابق لفحص السلامة")

    DoCmd.Close acForm, "frmCustomers", acSaveNo
    DoCmd.OpenForm "frmCustomers", acNormal, , , , acHidden, 1
    Set frm = Forms("frmCustomers")
    Call Record(frm!CustomerID.Value = 1, "فتح الشاشة على سجل محدد (العميل النقدي)")
    FormAction frm, "DELETE"
    Call Record(DCount("*", "Customers", "CustomerID = 1") = 1, "منع حذف العميل النقدي")
    DoCmd.Close acForm, "frmCustomers", acSaveNo
End Sub

Private Sub TestExpenseScreen()
    Dim frm As Access.Form, seqBefore As Long, num As String
    seqBefore = DLookup("NextValue", "Sequences", "SequenceName = 'EXPENSE'")
    DoCmd.OpenForm "frmExpenses", acNormal, , , , acHidden
    Set frm = Forms("frmExpenses")
    FormAction frm, "NEW"
    frm!ExpenseTypeID.Value = 2
    frm!Amount.Value = 100
    frm!Description.Value = "TEST-UI مصروف"
    CalcExpenseVat frm
    Call Record(frm!Tax.Value = 15 And frm!TotalAmount.Value = 115, "حساب ضريبة المصروف 15% والإجمالي")
    Call Record(SaveRecord(frm), "حفظ مصروف")
    num = Nz(DLookup("ExpenseNumber", "Expenses", "Description = 'TEST-UI مصروف'"), "")
    Call Record(num Like "EXP-######", "ترقيم المصروف تلقائيًا (" & num & ")")
    Call Record(Nz(DLookup("EmployeeID", "Expenses", "Description = 'TEST-UI مصروف'"), 0) = CurrentUserID(), _
                "تسجيل الموظف الحالي على المصروف")
    DoCmd.Close acForm, "frmExpenses", acSaveNo
    CurrentDb.Execute "UPDATE [Sequences] SET [NextValue] = " & seqBefore & _
                      " WHERE [SequenceName] = 'EXPENSE'", dbFailOnError + dbSeeChanges
End Sub

Private Sub TestSearch()
    Dim frm As Access.Form, kind As Variant
    DoCmd.OpenForm "frmSearch", acNormal, , , , acHidden
    Set frm = Forms("frmSearch")
    For Each kind In Array("PRODUCT", "CUSTOMER", "SUPPLIER", "SALE", "PURCHASE")
        frm!cboKind.Value = kind
        SearchKindChanged frm
        frm!txtText.Value = Null
        RunSearch frm
        Call Record(Left$(frm!lstResults.RowSource, 6) = "SELECT", "البحث في " & kind & " يعمل")
    Next
    frm!cboKind.Value = "PRODUCT"
    SearchKindChanged frm
    frm!txtText.Value = "TESTUI0001"
    RunSearch frm
    Call Record(frm!lstResults.ListCount = 2, "البحث المتقدم بالباركود يجد المنتج")
    frm!txtText.Value = "TEST-UI"
    RunSearch frm
    Call Record(frm!lstResults.ListCount = 2, "البحث المتقدم بجزء من الاسم")
    frm!cboKind.Value = "CUSTOMER"
    SearchKindChanged frm
    frm!txtText.Value = "0500000000"
    RunSearch frm
    Call Record(frm!lstResults.ListCount = 2, "البحث عن عميل برقم الجوال")
    DoCmd.Close acForm, "frmSearch", acSaveNo
End Sub

Private Sub TestReportCenter()
    Dim frm As Access.Form, i As Long, r As Variant, missing As String
    For i = 1 To ReportCount()
        r = ReportRow(i)
        If Not QueryExists(CStr(r(2))) Then missing = missing & " " & r(2)
    Next
    Call Record(Len(missing) = 0, "كل استعلامات مركز التقارير موجودة" & missing)
    DoCmd.OpenForm "frmReportCenter", acNormal, , , , acHidden
    Set frm = Forms("frmReportCenter")
    Call Record(frm!lstReports.ListCount = ReportCount(), "قائمة التقارير (" & ReportCount() & ")")
    frm!lstReports.Value = "CUSTOMER_STATEMENT"
    ReportSelected frm
    Call Record(frm!cboCustomer.Enabled And Not frm!cboSupplier.Enabled And frm!txtFrom.Enabled, _
                "كشف حساب عميل يطلب الفترة والعميل فقط")
    frm!lstReports.Value = "STOCK"
    ReportSelected frm
    Call Record(Not frm!txtFrom.Enabled And Not frm!cboCustomer.Enabled, _
                "تقرير المخزون لا يطلب فترة")
    DoCmd.Close acForm, "frmReportCenter", acSaveNo
End Sub

Private Sub CleanUpTestData(ByVal LastLogID As Long)
    On Error Resume Next
    CloseAllForms
    CurrentDb.Execute "DELETE FROM [Products] WHERE [Barcode] Like 'TESTUI*'", dbSeeChanges
    CurrentDb.Execute "DELETE FROM [Customers] WHERE [CustomerName] = 'TEST-UI عميل'", dbSeeChanges
    CurrentDb.Execute "DELETE FROM [Expenses] WHERE [Description] = 'TEST-UI مصروف'", dbSeeChanges
    CurrentDb.Execute "DELETE FROM [AuditLog] WHERE [LogID] > " & LastLogID, dbSeeChanges
End Sub

Private Function QueryExists(ByVal QueryName As String) As Boolean
    Dim db As DAO.Database, qdf As DAO.QueryDef
    Set db = CurrentDb
    For Each qdf In db.QueryDefs
        If StrComp(qdf.Name, QueryName, vbTextCompare) = 0 Then
            QueryExists = True
            Exit Function
        End If
    Next
End Function

Private Sub Record(ByVal Passed As Boolean, ByVal Label As String)
    If Passed Then
        m_passed = m_passed + 1
        Debug.Print "[OK] " & Label
    Else
        Fail Label
    End If
End Sub

Private Sub Fail(ByVal Msg As String)
    m_failed = m_failed + 1
    m_report = m_report & "- " & Msg & vbCrLf
    Debug.Print "[X] " & Msg
End Sub

'------------------------------------------------------------------------------
' Generated: one procedure per screen
'------------------------------------------------------------------------------
Private Sub BuildAllForms()
    BuildForm_frmMain
    BuildForm_frmProducts
    BuildForm_frmCustomers
    BuildForm_frmSuppliers
    BuildForm_frmExpenses
    BuildForm_frmCurrencies
    BuildForm_frmCurrencyRates
    BuildForm_frmSalesReps
    BuildForm_frmRepTargets
    BuildForm_frmRouteStops
    BuildForm_frmRepPrices
    BuildForm_frmRecurring
    BuildForm_frmUsers
    BuildForm_frmCostCenters
    BuildForm_frmEmployeePay
    BuildForm_frmCategories
    BuildForm_frmUnits
    BuildForm_frmProductUnits
    BuildForm_frmPriceLists
    BuildForm_frmPromotions
    BuildForm_frmCoupons
    BuildForm_frmSalaryTaxBrackets
    BuildForm_frmPriceListItems
    BuildForm_frmExpenseTypes
    BuildForm_frmCashBoxes
    BuildForm_frmCashBoxUsers
    BuildForm_frmWarehouses
    BuildForm_frmStockParties
    BuildForm_frmBanks
    BuildForm_frmAccounts
    BuildForm_frmSettings
    BuildForm_frmLabelSettings
    BuildForm_frmSearch
    BuildForm_frmReportCenter
    BuildForm_frmPOSLines
    BuildForm_frmPOS
    BuildForm_frmReturnLines
    BuildForm_frmSalesReturn
    BuildForm_frmCustomerPayment
    BuildForm_frmSalesInvoice
    BuildForm_frmPurchaseLines
    BuildForm_frmPurchaseInvoice
    BuildForm_frmPurchaseReturnLines
    BuildForm_frmPurchaseReturn
    BuildForm_frmSupplierPayment
    BuildForm_frmPurchaseView
    BuildForm_frmInventory
    BuildForm_frmStockCountLines
    BuildForm_frmStockCount
    BuildForm_frmStockTransferLines
    BuildForm_frmStockTransfer
    BuildForm_frmStockDocumentLines
    BuildForm_frmStockDocument
    BuildForm_frmStockNoteLines
    BuildForm_frmStockNote
    BuildForm_frmLogin
    BuildForm_frmChangePassword
    BuildForm_frmRolePermLines
    BuildForm_frmRoles
    BuildForm_frmUserScreenLines
    BuildForm_frmUserScreens
    BuildForm_frmActivation
    BuildForm_frmBackup
    BuildForm_frmLabelLines
    BuildForm_frmBarcodeLabels
    BuildForm_frmTouchLines
    BuildForm_frmTouchPOS
    BuildForm_frmTouchPay
    BuildForm_frmCafePOS
    BuildForm_frmCafeItem
    BuildForm_frmTreasury
    BuildForm_frmCashVoucher
    BuildForm_frmCashClosing
    BuildForm_frmCashTransfers
    BuildForm_frmJournal
    BuildForm_frmJournalEntry
    BuildForm_frmManualLines
    BuildForm_frmManualEntry
    BuildForm_frmLedger
    BuildForm_frmFinancials
    BuildForm_frmPeriodClosing
    BuildForm_frmFiscalPeriods
    BuildForm_frmVatReturn
    BuildForm_frmAging
    BuildForm_frmAllocation
    BuildForm_frmBankTx
    BuildForm_frmBankRecon
    BuildForm_frmCheques
    BuildForm_frmAssets
    BuildForm_frmDepreciation
    BuildForm_frmAssetChanges
    BuildForm_frmPayrollLines
    BuildForm_frmPayroll
    BuildForm_frmBudgetLines
    BuildForm_frmBudget
    BuildForm_frmAccounting
    BuildForm_frmAuditLog
    BuildForm_frmCommissionLines
    BuildForm_frmCommissions
    BuildForm_frmEnglishNameLines
    BuildForm_frmEnglishNames
    BuildForm_frmEInvoices
    BuildForm_frmZatcaSetup
    BuildForm_frmEtaSetup
    BuildForm_frmOpeningAccountLines
    BuildForm_frmOpeningCustomers
    BuildForm_frmOpeningSuppliers
    BuildForm_frmOpeningBoxes
    BuildForm_frmOpeningBanks
    BuildForm_frmOpeningStock
    BuildForm_frmOpeningBalances
    BuildForm_frmSalesOrderLines
    BuildForm_frmSalesOrder
    BuildForm_frmPurchaseOrderLines
    BuildForm_frmPurchaseOrder
    BuildForm_frmQuotationLines
    BuildForm_frmQuotation
    BuildForm_frmRepDay
    BuildForm_frmRepVisits
    BuildForm_frmSqlServer
    BuildForm_frmOfficeSync
    BuildForm_frmInstallments
    BuildForm_frmLoyalty
    BuildForm_frmSerials
    BuildForm_frmBatches
    BuildForm_frmLandedCosts
    BuildForm_frmAssembly
    BuildForm_frmHR
    BuildForm_frmAttendance
    BuildForm_frmMyAttendance
    BuildForm_frmApprovals
    BuildForm_frmAttachments
    BuildForm_frmMessages
    BuildForm_frmMessageSettings
    BuildForm_frmProductVariants
End Sub

Private Sub BuildForm_frmMain()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmMain", "نظام إدارة المحل", "", 18994, 9634, False, False, False, _
              ""
    SetFormProp "TimerInterval", 300000
    Set c = AddRect("boxSidebar", 0, 0, 3515, 9634, CLR_PRIMARY)
    Set c = AddIcon("icoApp", ChrW(&HE80F), 227, 255, 567, 567, 22, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblAppTitle", "نظام إدارة المحل", 850, 227, 2551, 425, 15, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblStoreName", " ", 850, 652, 2551, 312, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddIcon("icoSales", ChrW(&HE7BF), 255, 1361, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavSales", "المبيعات", 850, 1349, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavSales", "المبيعات", 142, 1304, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmPOS"
    c.OnClick = EP
    Set c = AddIcon("icoPurchases", ChrW(&HE896), 255, 1871, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavPurchases", "المشتريات", 850, 1859, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavPurchases", "المشتريات", 142, 1814, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmPurchaseInvoice"
    c.OnClick = EP
    Set c = AddIcon("icoInventory", ChrW(&HE7B8), 255, 2381, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavInventory", "المخزون", 850, 2369, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavInventory", "المخزون", 142, 2324, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmInventory"
    c.OnClick = EP
    Set c = AddIcon("icoProducts", ChrW(&HE8EC), 255, 2891, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavProducts", "المنتجات", 850, 2879, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavProducts", "المنتجات", 142, 2834, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmProducts"
    c.OnClick = EP
    Set c = AddIcon("icoCustomers", ChrW(&HE716), 255, 3401, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavCustomers", "العملاء", 850, 3389, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavCustomers", "العملاء", 142, 3344, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmCustomers"
    c.OnClick = EP
    Set c = AddIcon("icoSuppliers", ChrW(&HE77B), 255, 3911, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavSuppliers", "الموردون", 850, 3899, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavSuppliers", "الموردون", 142, 3854, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmSuppliers"
    c.OnClick = EP
    Set c = AddIcon("icoExpenses", ChrW(&HE8C7), 255, 4421, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavExpenses", "المصروفات", 850, 4409, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavExpenses", "المصروفات", 142, 4364, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmExpenses"
    c.OnClick = EP
    Set c = AddIcon("icoTreasury", ChrW(&HE825), 255, 4931, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavTreasury", "الخزينة", 850, 4919, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavTreasury", "الخزينة", 142, 4874, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmTreasury"
    c.OnClick = EP
    Set c = AddIcon("icoAccounting", ChrW(&HE8F1), 255, 5441, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavAccounting", "المحاسبة والمالية", 850, 5429, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavAccounting", "المحاسبة والمالية", 142, 5384, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmAccounting"
    c.OnClick = EP
    Set c = AddIcon("icoStockCount", ChrW(&HE8EF), 255, 5951, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavStockCount", "الجرد", 850, 5939, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavStockCount", "الجرد", 142, 5894, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmStockCount"
    c.OnClick = EP
    Set c = AddIcon("icoReports", ChrW(&HE8A5), 255, 6461, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavReports", "التقارير", 850, 6449, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavReports", "التقارير", 142, 6404, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmReportCenter"
    c.OnClick = EP
    Set c = AddIcon("icoSearch", ChrW(&HE721), 255, 6971, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavSearch", "البحث", 850, 6959, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavSearch", "البحث", 142, 6914, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmSearch"
    c.OnClick = EP
    Set c = AddIcon("icoSettings", ChrW(&HE713), 255, 7481, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavSettings", "الإعدادات", 850, 7469, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavSettings", "الإعدادات", 142, 7424, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmSettings"
    c.OnClick = EP
    Set c = AddIcon("icoUsers", ChrW(&HE8D7), 255, 7991, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavUsers", "المستخدمون", 850, 7979, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavUsers", "المستخدمون", 142, 7934, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmUsers"
    c.OnClick = EP
    Set c = AddIcon("icoBackup", ChrW(&HE8B7), 255, 8501, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavBackup", "نسخة احتياطية", 850, 8489, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavBackup", "نسخة احتياطية", 142, 8444, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmBackup"
    c.OnClick = EP
    Set c = AddIcon("icoLogout", ChrW(&HE7E8), 255, 9011, 454, 369, 13, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblNavLogout", "تسجيل الخروج", 850, 8999, 2438, 380, 12, True, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNavLogout", "تسجيل الخروج", 142, 8954, 3231, 471, "nav")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddLabel("lblWelcome", "لوحة التحكم", 11736, 284, 6804, 539, 20, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblToday", " ", 11736, 879, 6804, 340, 11, False, CLR_MUTED, "", 3)
    Set c = AddButton("btnRefresh", "تحديث", 3969, 340, 1361, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnChangePassword", "كلمة المرور", 5443, 340, 1531, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSalesChart", "الشاشات", 7087, 340, 1644, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnMyAttendance", "حضوري", 8845, 340, 1247, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnApprovals", "الاعتمادات", 10206, 340, 1418, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblUpdated", " ", 10546, 907, 1077, 312, 9, False, CLR_MUTED, "", 1)
    Set c = AddLabel("lblUser", " ", 3969, 879, 6520, 340, 11, False, CLR_MUTED, "", 1)
    Set c = AddRect("boxTile1", 15066, 1418, 3472, 1361, CLR_SURFACE)
    Set c = AddRect("boxKpiIcon1", 17461, 1645, 907, 907, RGB(67, 160, 71))
    Set c = AddIcon("icoKpi1", ChrW(&HE7BF), 17461, 1787, 907, 624, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileTitle1", "مبيعات اليوم", 15236, 1503, 2111, 312, 10, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue1", "-", 15236, 1815, 2111, 567, 20, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub1", " ", 15236, 2410, 2111, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxTile2", 11367, 1418, 3472, 1361, CLR_SURFACE)
    Set c = AddRect("boxKpiIcon2", 13762, 1645, 907, 907, RGB(30, 136, 229))
    Set c = AddIcon("icoKpi2", ChrW(&HE8A5), 13762, 1787, 907, 624, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileTitle2", "مبيعات الشهر", 11537, 1503, 2111, 312, 10, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue2", "-", 11537, 1815, 2111, 567, 20, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub2", " ", 11537, 2410, 2111, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxTile3", 7668, 1418, 3472, 1361, CLR_SURFACE)
    Set c = AddRect("boxKpiIcon3", 10063, 1645, 907, 907, RGB(229, 57, 53))
    Set c = AddIcon("icoKpi3", ChrW(&HE8C7), 10063, 1787, 907, 624, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileTitle3", "صافي ربح الشهر (تقريبي)", 7838, 1503, 2111, 312, 10, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue3", "-", 7838, 1815, 2111, 567, 20, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub3", " ", 7838, 2410, 2111, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxTile4", 3969, 1418, 3472, 1361, CLR_SURFACE)
    Set c = AddRect("boxKpiIcon4", 6364, 1645, 907, 907, RGB(251, 140, 0))
    Set c = AddIcon("icoKpi4", ChrW(&HE7B8), 6364, 1787, 907, 624, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileTitle4", "منتجات منخفضة المخزون", 4139, 1503, 2111, 312, 10, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue4", "-", 4139, 1815, 2111, 567, 20, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub4", " ", 4139, 2410, 2111, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxNavSales", 15066, 2948, 3472, 992, RGB(67, 160, 71))
    Set c = AddIcon("icoTileSales", ChrW(&HE7BF), 15066, 3016, 3472, 482, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileSales", "المبيعات", 15066, 3515, 3472, 352, 12, True, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileSales", "المبيعات", 15066, 2948, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmPOS"
    c.OnClick = EP
    Set c = AddRect("boxNavPurchases", 11367, 2948, 3472, 992, RGB(30, 136, 229))
    Set c = AddIcon("icoTilePurchases", ChrW(&HE896), 11367, 3016, 3472, 482, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTilePurchases", "المشتريات", 11367, 3515, 3472, 352, 12, True, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTilePurchases", "المشتريات", 11367, 2948, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmPurchaseInvoice"
    c.OnClick = EP
    Set c = AddRect("boxNavInventory", 7668, 2948, 3472, 992, RGB(251, 140, 0))
    Set c = AddIcon("icoTileInventory", ChrW(&HE7B8), 7668, 3016, 3472, 482, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileInventory", "المخزون", 7668, 3515, 3472, 352, 12, True, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileInventory", "المخزون", 7668, 2948, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmInventory"
    c.OnClick = EP
    Set c = AddRect("boxNavProducts", 3969, 2948, 3472, 992, RGB(142, 36, 170))
    Set c = AddIcon("icoTileProducts", ChrW(&HE8EC), 3969, 3016, 3472, 482, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileProducts", "المنتجات", 3969, 3515, 3472, 352, 12, True, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileProducts", "المنتجات", 3969, 2948, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmProducts"
    c.OnClick = EP
    Set c = AddRect("boxNavCustomers", 15066, 4082, 3472, 992, RGB(229, 57, 53))
    Set c = AddIcon("icoTileCustomers", ChrW(&HE716), 15066, 4150, 3472, 482, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileCustomers", "العملاء", 15066, 4649, 3472, 352, 12, True, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileCustomers", "العملاء", 15066, 4082, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmCustomers"
    c.OnClick = EP
    Set c = AddRect("boxNavSuppliers", 11367, 4082, 3472, 992, RGB(57, 73, 171))
    Set c = AddIcon("icoTileSuppliers", ChrW(&HE77B), 11367, 4150, 3472, 482, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileSuppliers", "الموردون", 11367, 4649, 3472, 352, 12, True, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileSuppliers", "الموردون", 11367, 4082, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmSuppliers"
    c.OnClick = EP
    Set c = AddRect("boxNavExpenses", 7668, 4082, 3472, 992, RGB(0, 137, 123))
    Set c = AddIcon("icoTileExpenses", ChrW(&HE8C7), 7668, 4150, 3472, 482, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileExpenses", "المصروفات", 7668, 4649, 3472, 352, 12, True, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileExpenses", "المصروفات", 7668, 4082, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmExpenses"
    c.OnClick = EP
    Set c = AddRect("boxNavReports", 3969, 4082, 3472, 992, RGB(216, 27, 96))
    Set c = AddIcon("icoTileReports", ChrW(&HE8A5), 3969, 4150, 3472, 482, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileReports", "التقارير", 3969, 4649, 3472, 352, 12, True, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileReports", "التقارير", 3969, 4082, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmReportCenter"
    c.OnClick = EP
    Set c = AddRect("boxNavSettings", 15066, 5216, 3472, 992, RGB(232, 236, 243))
    Set c = AddIcon("icoTileSettings", ChrW(&HE713), 15066, 5284, 3472, 482, 22, False, CLR_PRIMARY, "", 2)
    Set c = AddLabel("lblTileSettings", "الإعدادات", 15066, 5783, 3472, 352, 12, True, CLR_TEXT, "", 2)
    Set c = AddButton("btnTileSettings", "الإعدادات", 15066, 5216, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmSettings"
    c.OnClick = EP
    Set c = AddRect("boxNavUsers", 11367, 5216, 3472, 992, RGB(232, 236, 243))
    Set c = AddIcon("icoTileUsers", ChrW(&HE8D7), 11367, 5284, 3472, 482, 22, False, CLR_PRIMARY, "", 2)
    Set c = AddLabel("lblTileUsers", "المستخدمون", 11367, 5783, 3472, 352, 12, True, CLR_TEXT, "", 2)
    Set c = AddButton("btnTileUsers", "المستخدمون", 11367, 5216, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmUsers"
    c.OnClick = EP
    Set c = AddRect("boxNavTreasury", 7668, 5216, 3472, 992, RGB(0, 121, 107))
    Set c = AddIcon("icoTileTreasury", ChrW(&HE825), 7668, 5284, 3472, 482, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileTreasury", "الخزينة", 7668, 5783, 3472, 352, 12, True, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileTreasury", "الخزينة", 7668, 5216, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmTreasury"
    c.OnClick = EP
    Set c = AddRect("boxNavAccounting", 3969, 5216, 3472, 992, RGB(31, 58, 95))
    Set c = AddIcon("icoTileAccounting", ChrW(&HE8F1), 3969, 5284, 3472, 482, 22, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileAccounting", "المحاسبة والمالية", 3969, 5783, 3472, 352, 12, True, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileAccounting", "المحاسبة والمالية", 3969, 5216, 3472, 992, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmAccounting"
    c.OnClick = EP
    Set c = AddRect("boxChartDay", 11367, 2948, 7171, 3260, CLR_SURFACE)
    Set c = AddLabel("lblChartDayTitle", "المبيعات اليومية: آخر 30 يومًا", 11537, 3033, 6831, 312, 10, True, CLR_TEXT, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblChartDayTotal", " ", 11537, 3345, 6831, 284, 9, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddRect("boxChartDayAxis", 11594, 5839, 6717, 17, CLR_MUTED)
    Set c = AddRect("boxDayBar1", 18115, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar2", 17891, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar3", 17667, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar4", 17443, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar5", 17219, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar6", 16996, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar7", 16772, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar8", 16548, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar9", 16324, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar10", 16100, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar11", 15876, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar12", 15652, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar13", 15428, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar14", 15204, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar15", 14980, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar16", 14757, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar17", 14533, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar18", 14309, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar19", 14085, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar20", 13861, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar21", 13637, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar22", 13413, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar23", 13189, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar24", 12965, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar25", 12741, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar26", 12518, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar27", 12294, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar28", 12070, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar29", 11846, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddRect("boxDayBar30", 11622, 3657, 167, 2182, RGB(67, 160, 71))
    Set c = AddLabel("lblChartDayFirst", " ", 14953, 5884, 3358, 284, 8, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblChartDayLast", " ", 11594, 5884, 3358, 284, 8, False, CLR_MUTED, "", 1)
    Set c = AddRect("boxChartMonth", 3969, 2948, 7171, 3260, CLR_SURFACE)
    Set c = AddLabel("lblChartMonthTitle", "المبيعات الشهرية: آخر 12 شهرًا", 4139, 3033, 6831, 312, 10, True, CLR_TEXT, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblChartMonthTotal", " ", 4139, 3345, 6831, 284, 9, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddRect("boxChartMonthAxis", 4196, 5839, 6717, 17, CLR_MUTED)
    Set c = AddRect("boxMonthBar1", 10423, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar2", 9863, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar3", 9304, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar4", 8744, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar5", 8184, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar6", 7624, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar7", 7065, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar8", 6505, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar9", 5945, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar10", 5385, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar11", 4826, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddRect("boxMonthBar12", 4266, 3657, 419, 2182, RGB(30, 136, 229))
    Set c = AddLabel("lblChartMonthFirst", " ", 7555, 5884, 3358, 284, 8, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblChartMonthLast", " ", 4196, 5884, 3358, 284, 8, False, CLR_MUTED, "", 1)
    Set c = AddRect("boxTile5", 15066, 6378, 3472, 1049, CLR_SURFACE)
    Set c = AddLabel("lblTileTitle5", "ديون العملاء", 15236, 6435, 3132, 284, 9, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue5", "-", 15236, 6730, 3132, 408, 15, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub5", " ", 15236, 7143, 3132, 255, 8, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxTile6", 11367, 6378, 3472, 1049, CLR_SURFACE)
    Set c = AddLabel("lblTileTitle6", "مستحقات الموردين", 11537, 6435, 3132, 284, 9, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue6", "-", 11537, 6730, 3132, 408, 15, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub6", " ", 11537, 7143, 3132, 255, 8, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxTile7", 7668, 6378, 3472, 1049, CLR_SURFACE)
    Set c = AddLabel("lblTileTitle7", "قيمة المخزون بالتكلفة", 7838, 6435, 3132, 284, 9, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue7", "-", 7838, 6730, 3132, 408, 15, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub7", " ", 7838, 7143, 3132, 255, 8, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxTile8", 3969, 6378, 3472, 1049, CLR_SURFACE)
    Set c = AddLabel("lblTileTitle8", "مصروفات الشهر", 4139, 6435, 3132, 284, 9, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue8", "-", 4139, 6730, 3132, 408, 15, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub8", " ", 4139, 7143, 3132, 255, 8, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxTile9", 15066, 7569, 3472, 1049, CLR_SURFACE)
    Set c = AddLabel("lblTileTitle9", "هامش الربح الإجمالي (الشهر)", 15236, 7626, 3132, 284, 9, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue9", "-", 15236, 7921, 3132, 408, 15, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub9", " ", 15236, 8334, 3132, 255, 8, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxTile10", 11367, 7569, 3472, 1049, CLR_SURFACE)
    Set c = AddLabel("lblTileTitle10", "دوران المخزون (12 شهرًا)", 11537, 7626, 3132, 284, 9, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue10", "-", 11537, 7921, 3132, 408, 15, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub10", " ", 11537, 8334, 3132, 255, 8, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxTile11", 7668, 7569, 3472, 1049, CLR_SURFACE)
    Set c = AddLabel("lblTileTitle11", "متوسط فترة التحصيل", 7838, 7626, 3132, 284, 9, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue11", "-", 7838, 7921, 3132, 408, 15, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub11", " ", 7838, 8334, 3132, 255, 8, False, CLR_MUTED, "", 0)
    Set c = AddRect("boxTile12", 3969, 7569, 3472, 1049, CLR_SURFACE)
    Set c = AddLabel("lblTileTitle12", "نسبة السيولة (التداول)", 4139, 7626, 3132, 284, 9, False, CLR_MUTED, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileValue12", "-", 4139, 7921, 3132, 408, 15, True, CLR_PRIMARY, "", 0)
    c.OnClick = EP
    Set c = AddLabel("lblTileSub12", " ", 4139, 8334, 3132, 255, 8, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblIntegrity", " ", 3969, 9180, 14571, 312, 10, True, CLR_MUTED, "", 0)
    m_frm.OnOpen = EP
    m_frm.OnLoad = EP
    m_frm.OnActivate = EP
    m_frm.OnTimer = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Open(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not MainOpen(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    MainLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Activate()" & vbCrLf
    s = s & "    DashboardActivate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Timer()" & vbCrLf
    s = s & "    DashboardRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavSales_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPOS"", 6" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavPurchases_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPurchaseInvoice"", 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavInventory_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmInventory"", 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavProducts_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmProducts"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavCustomers_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCustomers"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavSuppliers_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSuppliers"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavExpenses_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmExpenses"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavTreasury_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmTreasury"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavAccounting_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAccounting"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavStockCount_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmStockCount"", 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavReports_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavSearch_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSearch"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavSettings_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSettings"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavUsers_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmUsers"", 10" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavBackup_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmBackup"", 10" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNavLogout_Click()" & vbCrLf
    s = s & "    LogoutUser" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRefresh_Click()" & vbCrLf
    s = s & "    DashboardRefresh Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnChangePassword_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmChangePassword"", 10" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSalesChart_Click()" & vbCrLf
    s = s & "    DashboardToggleView Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnMyAttendance_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmMyAttendance""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnApprovals_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmApprovals""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileSales_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPOS"", 6" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTilePurchases_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPurchaseInvoice"", 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileInventory_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmInventory"", 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileProducts_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmProducts"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileCustomers_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCustomers"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileSuppliers_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSuppliers"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileExpenses_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmExpenses"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileReports_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileSettings_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSettings"", 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileUsers_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmUsers"", 10" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileTreasury_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmTreasury"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileAccounting_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAccounting"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblChartDayTitle_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""DAYS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblChartDayTotal_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""DAYS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblChartMonthTitle_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""MONTHS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblChartMonthTotal_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""MONTHS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle1_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""TODAY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue1_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""TODAY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle2_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""MONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue2_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""MONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle3_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""PROFIT""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue3_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""PROFIT""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle4_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""LOW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue4_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""LOW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle5_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""DEBT""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue5_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""DEBT""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle6_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""DUE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue6_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""DUE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle7_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""STOCK""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue7_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""STOCK""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle8_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""EXPENSES""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue8_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""EXPENSES""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle9_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""MARGIN""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue9_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""MARGIN""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle10_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""TURNOVER""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue10_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""TURNOVER""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle11_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""COLLECTION""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue11_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""COLLECTION""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileTitle12_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""LIQUIDITY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lblTileValue12_Click()" & vbCrLf
    s = s & "    DashboardTileClick ""LIQUIDITY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxSidebar,0,0,3515,9634,0,0,0,1000;lblWelcome,11736,284,6804,539,1000,0,0,0;lblToday,11736,879,6804,340,1000,0,0,0;boxTile1,15066,1418,3472,1361,750,250,0,0;boxKpiIcon1,17461,1645,907,907,750,250,0,0;icoKpi1,17461,1787,907,624,750,250,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblTileTitle1,15236,1503,2111,312,750,250,0,0;lblTileValue1,15236,1815,2111,567,750,250,0,0;lblTileSub1,15236,2410,2111,284,750,250,0,0;boxTile2,11367,1418,3472,1361,500,250,0,0;boxKpiIcon2,13762,1645,907,907,500,250,0,0;icoKpi2,13762,1787,907,624,500,250,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblTileTitle2,11537,1503,2111,312,500,250,0,0;lblTileValue2,11537,1815,2111,567,500,250,0,0;lblTileSub2,11537,2410,2111,284,500,250,0,0;boxTile3,7668,1418,3472,1361,250,250,0,0;boxKpiIcon3,10063,1645,907,907,250,250,0,0;icoKpi3,10063,1787,907,624,250,250,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblTileTitle3,7838,1503,2111,312,250,250,0,0;lblTileValue3,7838,1815,2111,567,250,250,0,0;lblTileSub3,7838,2410,2111,284,250,250,0,0;boxTile4,3969,1418,3472,1361,0,250,0,0;boxKpiIcon4,6364,1645,907,907,0,250,0,0;icoKpi4,6364,1787,907,624,0,250,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblTileTitle4,4139,1503,2111,312,0,250,0,0;lblTileValue4,4139,1815,2111,567,0,250,0,0;lblTileSub4,4139,2410,2111,284,0,250,0,0;boxNavSales,15066,2948,3472,992,750,250,0,333;icoTileSales,15066,3016,3472,482,750,250,0,333;lblTileSales,15066,3515,3472,352,750,250,0,333""" & vbCrLf
    s = s & "    spec = spec & "";btnTileSales,15066,2948,3472,992,750,250,0,333;boxNavPurchases,11367,2948,3472,992,500,250,0,333;icoTilePurchases,11367,3016,3472,482,500,250,0,333;lblTilePurchases,11367,3515,3472,352,500,250,0,333;btnTilePurchases,11367,2948,3472,992,500,250,0,333;boxNavInventory,7668,2948,3472,992,250,250,0,333""" & vbCrLf
    s = s & "    spec = spec & "";icoTileInventory,7668,3016,3472,482,250,250,0,333;lblTileInventory,7668,3515,3472,352,250,250,0,333;btnTileInventory,7668,2948,3472,992,250,250,0,333;boxNavProducts,3969,2948,3472,992,0,250,0,333;icoTileProducts,3969,3016,3472,482,0,250,0,333;lblTileProducts,3969,3515,3472,352,0,250,0,333""" & vbCrLf
    s = s & "    spec = spec & "";btnTileProducts,3969,2948,3472,992,0,250,0,333;boxNavCustomers,15066,4082,3472,992,750,250,333,333;icoTileCustomers,15066,4150,3472,482,750,250,333,333;lblTileCustomers,15066,4649,3472,352,750,250,333,333;btnTileCustomers,15066,4082,3472,992,750,250,333,333;boxNavSuppliers,11367,4082,3472,992,500,250,333,333""" & vbCrLf
    s = s & "    spec = spec & "";icoTileSuppliers,11367,4150,3472,482,500,250,333,333;lblTileSuppliers,11367,4649,3472,352,500,250,333,333;btnTileSuppliers,11367,4082,3472,992,500,250,333,333;boxNavExpenses,7668,4082,3472,992,250,250,333,333;icoTileExpenses,7668,4150,3472,482,250,250,333,333;lblTileExpenses,7668,4649,3472,352,250,250,333,333""" & vbCrLf
    s = s & "    spec = spec & "";btnTileExpenses,7668,4082,3472,992,250,250,333,333;boxNavReports,3969,4082,3472,992,0,250,333,333;icoTileReports,3969,4150,3472,482,0,250,333,333;lblTileReports,3969,4649,3472,352,0,250,333,333;btnTileReports,3969,4082,3472,992,0,250,333,333;boxNavSettings,15066,5216,3472,992,750,250,666,333""" & vbCrLf
    s = s & "    spec = spec & "";icoTileSettings,15066,5284,3472,482,750,250,666,333;lblTileSettings,15066,5783,3472,352,750,250,666,333;btnTileSettings,15066,5216,3472,992,750,250,666,333;boxNavUsers,11367,5216,3472,992,500,250,666,333;icoTileUsers,11367,5284,3472,482,500,250,666,333;lblTileUsers,11367,5783,3472,352,500,250,666,333""" & vbCrLf
    s = s & "    spec = spec & "";btnTileUsers,11367,5216,3472,992,500,250,666,333;boxNavTreasury,7668,5216,3472,992,250,250,666,333;icoTileTreasury,7668,5284,3472,482,250,250,666,333;lblTileTreasury,7668,5783,3472,352,250,250,666,333;btnTileTreasury,7668,5216,3472,992,250,250,666,333;boxNavAccounting,3969,5216,3472,992,0,250,666,333""" & vbCrLf
    s = s & "    spec = spec & "";icoTileAccounting,3969,5284,3472,482,0,250,666,333;lblTileAccounting,3969,5783,3472,352,0,250,666,333;btnTileAccounting,3969,5216,3472,992,0,250,666,333;boxChartDay,11367,2948,7171,3260,500,500,0,1000;lblChartDayTitle,11537,3033,6831,312,511,476,0,0;lblChartDayTotal,11537,3345,6831,284,511,476,0,0""" & vbCrLf
    s = s & "    spec = spec & "";boxChartDayAxis,11594,5839,6717,17,515,468,1000,0;boxDayBar1,18115,3657,167,2182,970,11,1000,0;boxDayBar2,17891,3657,167,2182,954,11,1000,0;boxDayBar3,17667,3657,167,2182,939,11,1000,0;boxDayBar4,17443,3657,167,2182,923,11,1000,0;boxDayBar5,17219,3657,167,2182,908,11,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";boxDayBar6,16996,3657,167,2182,892,11,1000,0;boxDayBar7,16772,3657,167,2182,876,11,1000,0;boxDayBar8,16548,3657,167,2182,861,11,1000,0;boxDayBar9,16324,3657,167,2182,845,11,1000,0;boxDayBar10,16100,3657,167,2182,830,11,1000,0;boxDayBar11,15876,3657,167,2182,814,11,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";boxDayBar12,15652,3657,167,2182,798,11,1000,0;boxDayBar13,15428,3657,167,2182,783,11,1000,0;boxDayBar14,15204,3657,167,2182,767,11,1000,0;boxDayBar15,14980,3657,167,2182,751,11,1000,0;boxDayBar16,14757,3657,167,2182,736,11,1000,0;boxDayBar17,14533,3657,167,2182,720,11,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";boxDayBar18,14309,3657,167,2182,705,11,1000,0;boxDayBar19,14085,3657,167,2182,689,11,1000,0;boxDayBar20,13861,3657,167,2182,673,11,1000,0;boxDayBar21,13637,3657,167,2182,658,11,1000,0;boxDayBar22,13413,3657,167,2182,642,11,1000,0;boxDayBar23,13189,3657,167,2182,627,11,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";boxDayBar24,12965,3657,167,2182,611,11,1000,0;boxDayBar25,12741,3657,167,2182,595,11,1000,0;boxDayBar26,12518,3657,167,2182,580,11,1000,0;boxDayBar27,12294,3657,167,2182,564,11,1000,0;boxDayBar28,12070,3657,167,2182,549,11,1000,0;boxDayBar29,11846,3657,167,2182,533,11,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";boxDayBar30,11622,3657,167,2182,517,11,1000,0;lblChartDayFirst,14953,5884,3358,284,750,234,1000,0;lblChartDayLast,11594,5884,3358,284,515,234,1000,0;boxChartMonth,3969,2948,7171,3260,0,500,0,1000;lblChartMonthTitle,4139,3033,6831,312,11,476,0,0;lblChartMonthTotal,4139,3345,6831,284,11,476,0,0""" & vbCrLf
    s = s & "    spec = spec & "";boxChartMonthAxis,4196,5839,6717,17,15,468,1000,0;boxMonthBar1,10423,3657,419,2182,450,29,1000,0;boxMonthBar2,9863,3657,419,2182,410,29,1000,0;boxMonthBar3,9304,3657,419,2182,371,29,1000,0;boxMonthBar4,8744,3657,419,2182,332,29,1000,0;boxMonthBar5,8184,3657,419,2182,293,29,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";boxMonthBar6,7624,3657,419,2182,254,29,1000,0;boxMonthBar7,7065,3657,419,2182,215,29,1000,0;boxMonthBar8,6505,3657,419,2182,176,29,1000,0;boxMonthBar9,5945,3657,419,2182,137,29,1000,0;boxMonthBar10,5385,3657,419,2182,98,29,1000,0;boxMonthBar11,4826,3657,419,2182,59,29,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";boxMonthBar12,4266,3657,419,2182,20,29,1000,0;lblChartMonthFirst,7555,5884,3358,284,250,234,1000,0;lblChartMonthLast,4196,5884,3358,284,15,234,1000,0;boxTile5,15066,6378,3472,1049,750,250,1000,0;lblTileTitle5,15236,6435,3132,284,750,250,1000,0;lblTileValue5,15236,6730,3132,408,750,250,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblTileSub5,15236,7143,3132,255,750,250,1000,0;boxTile6,11367,6378,3472,1049,500,250,1000,0;lblTileTitle6,11537,6435,3132,284,500,250,1000,0;lblTileValue6,11537,6730,3132,408,500,250,1000,0;lblTileSub6,11537,7143,3132,255,500,250,1000,0;boxTile7,7668,6378,3472,1049,250,250,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblTileTitle7,7838,6435,3132,284,250,250,1000,0;lblTileValue7,7838,6730,3132,408,250,250,1000,0;lblTileSub7,7838,7143,3132,255,250,250,1000,0;boxTile8,3969,6378,3472,1049,0,250,1000,0;lblTileTitle8,4139,6435,3132,284,0,250,1000,0;lblTileValue8,4139,6730,3132,408,0,250,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblTileSub8,4139,7143,3132,255,0,250,1000,0;boxTile9,15066,7569,3472,1049,750,250,1000,0;lblTileTitle9,15236,7626,3132,284,750,250,1000,0;lblTileValue9,15236,7921,3132,408,750,250,1000,0;lblTileSub9,15236,8334,3132,255,750,250,1000,0;boxTile10,11367,7569,3472,1049,500,250,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblTileTitle10,11537,7626,3132,284,500,250,1000,0;lblTileValue10,11537,7921,3132,408,500,250,1000,0;lblTileSub10,11537,8334,3132,255,500,250,1000,0;boxTile11,7668,7569,3472,1049,250,250,1000,0;lblTileTitle11,7838,7626,3132,284,250,250,1000,0;lblTileValue11,7838,7921,3132,408,250,250,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblTileSub11,7838,8334,3132,255,250,250,1000,0;boxTile12,3969,7569,3472,1049,0,250,1000,0;lblTileTitle12,4139,7626,3132,284,0,250,1000,0;lblTileValue12,4139,7921,3132,408,0,250,1000,0;lblTileSub12,4139,8334,3132,255,0,250,1000,0;lblIntegrity,3969,9180,14571,312,0,1000,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 18994, 9634, 0, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "    SalesChartLayout Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmMain", s
    Exit Sub
EH:
    AbortForm "frmMain", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmProducts()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmProducts", "المنتجات", "SELECT * FROM Products", 15309, 10914, True, True, True, _
              "KIND=LIST|TABLE=Products|PK=ProductID|LIST=SELECT t.ProductID, t.ProductCode AS [الكود], t.ProductName AS [المنتج], t.CurrentQuantity AS [الكمية] FROM Products AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.ProductName|SEARCH=t.ProductName,t.ProductCode,t.Barcode,t.ProductNameEn|ACTIVE=t.IsActive|SEQ=PRODUCT_CODE:ProductCode|UNIQUE=ProductCode,Barcode"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8EC), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المنتجات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "إضافة وتعديل الأصناف والأسعار", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnItemCard", "كارت الصنف", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnProductUnits", "وحدات الصنف", 7937, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPriceLists", "قوائم الأسعار", 9751, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPromotions", "عروض الخصم", 11565, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 7625, 4, "0;1134;2778;850", True)
    c.AfterUpdate = EP
    Set c = AddText("ProductCode", "ProductCode", 7201, 1701, 2948, 425)
    SetCtlProp c, "ControlTipText", "يُولَّد تلقائيًا إذا تُرك فارغًا"
    SetCtlProp c, "StatusBarText", "يُولَّد تلقائيًا إذا تُرك فارغًا"
    Set c = AddLabel("lblProductCode", "كود المنتج", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "ProductCode", 0)
    Set c = AddText("Barcode", "Barcode", 12134, 1701, 2948, 425)
    Set c = AddLabel("lblBarcode", "الباركود", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "Barcode", 0)
    Set c = AddText("ProductName", "ProductName", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblProductName", "اسم المنتج *", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "ProductName", 0)
    Set c = AddText("ProductNameEn", "ProductNameEn", 7201, 2835, 7881, 425)
    Set c = AddLabel("lblProductNameEn", "الاسم بالإنجليزية", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "ProductNameEn", 0)
    Set c = AddCombo("CategoryID", "CategoryID", 7201, 3402, 2948, 425, "SELECT c.CategoryID, c.CategoryName FROM [@Categories] AS c ORDER BY c.CategoryName", 2, "0;3402")
    Set c = AddLabel("lblCategoryID", "التصنيف", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "CategoryID", 0)
    Set c = AddCombo("UnitID", "UnitID", 12134, 3402, 2948, 425, "SELECT u.UnitID, u.UnitName FROM [@Units] AS u ORDER BY u.UnitName", 2, "0;3402")
    Set c = AddLabel("lblUnitID", "الوحدة", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "UnitID", 0)
    Set c = AddCombo("SupplierID", "SupplierID", 7201, 3969, 2948, 425, "SELECT s.SupplierID, s.SupplierName FROM [@Suppliers] AS s ORDER BY s.SupplierName", 2, "0;3402")
    Set c = AddLabel("lblSupplierID", "المورد الافتراضي", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "SupplierID", 0)
    Set c = AddCombo("VATCategory", "VATCategory", 12134, 3969, 2948, 425, "S;خاضع للضريبة 15%;Z;نسبة صفرية;E;معفى من الضريبة", 2, "0;2552")
    c.AfterUpdate = EP
    Set c = AddLabel("lblVATCategory", "الفئة الضريبية", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "VATCategory", 0)
    Set c = AddText("SellingPrice", "SellingPrice", 7201, 4536, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblSellingPrice", "سعر البيع", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "SellingPrice", 0)
    Set c = AddText("PurchasePrice", "PurchasePrice", 12134, 4536, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblPurchasePrice", "آخر سعر شراء", 10376, 4536, 1701, 425, 10, False, CLR_MUTED, "PurchasePrice", 0)
    Set c = AddLabel("lblPriceInfo", " ", 5443, 5103, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddText("AverageCost", "AverageCost", 7201, 5670, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblAverageCost", "متوسط التكلفة", 5443, 5670, 1701, 425, 10, False, CLR_MUTED, "AverageCost", 0)
    Set c = AddText("CurrentQuantity", "CurrentQuantity", 12134, 5670, 2948, 425)
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "ControlTipText", "الكمية تتغير فقط من المشتريات والمبيعات والجرد"
    SetCtlProp c, "StatusBarText", "الكمية تتغير فقط من المشتريات والمبيعات والجرد"
    Set c = AddLabel("lblCurrentQuantity", "الكمية الحالية", 10376, 5670, 1701, 425, 10, False, CLR_MUTED, "CurrentQuantity", 0)
    Set c = AddText("MinimumQuantity", "MinimumQuantity", 7201, 6237, 2948, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblMinimumQuantity", "حد إعادة الطلب", 5443, 6237, 1701, 425, 10, False, CLR_MUTED, "MinimumQuantity", 0)
    Set c = AddText("ProductLocation", "ProductLocation", 12134, 6237, 2948, 425)
    Set c = AddLabel("lblProductLocation", "مكان المنتج", 10376, 6237, 1701, 425, 10, False, CLR_MUTED, "ProductLocation", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 6889)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 6804, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddText("ReorderQuantity", "ReorderQuantity", 12134, 6804, 2948, 425)
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "ControlTipText", "اقتراح الشراء؛ 0 = ما يرفع الرصيد لضعف الحد"
    SetCtlProp c, "StatusBarText", "اقتراح الشراء؛ 0 = ما يرفع الرصيد لضعف الحد"
    Set c = AddLabel("lblReorderQuantity", "كمية إعادة الطلب", 10376, 6804, 1701, 425, 10, False, CLR_MUTED, "ReorderQuantity", 0)
    Set c = AddCheck("TrackStock", "TrackStock", 7201, 7456)
    SetCtlProp c, "ControlTipText", "ألغِ العلامة للوجبات والمشروبات التي تُحضَّر عند الطلب: تُباع بلا رصيد"
    SetCtlProp c, "StatusBarText", "ألغِ العلامة للوجبات والمشروبات التي تُحضَّر عند الطلب: تُباع بلا رصيد"
    Set c = AddLabel("lblTrackStock", "يتابع المخزون", 5443, 7371, 1701, 425, 10, False, CLR_MUTED, "TrackStock", 0)
    Set c = AddText("SizePriceM", "SizePriceM", 12134, 7371, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "الكافيه: سعر البيع = الصغير؛ سعر الوسط أو الكبير يجعل للمشروب أحجامًا"
    SetCtlProp c, "StatusBarText", "الكافيه: سعر البيع = الصغير؛ سعر الوسط أو الكبير يجعل للمشروب أحجامًا"
    Set c = AddLabel("lblSizePriceM", "سعر الحجم الوسط", 10376, 7371, 1701, 425, 10, False, CLR_MUTED, "SizePriceM", 0)
    Set c = AddText("SizePriceL", "SizePriceL", 7201, 7938, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblSizePriceL", "سعر الحجم الكبير", 5443, 7938, 1701, 425, 10, False, CLR_MUTED, "SizePriceL", 0)
    Set c = AddText("ImagePath", "ImagePath", 12134, 7938, 1644, 425)
    SetCtlProp c, "ControlTipText", "صورة الزر في شاشة اللمس: مسار كامل أو اسم ملف في مجلد الصور"
    SetCtlProp c, "StatusBarText", "صورة الزر في شاشة اللمس: مسار كامل أو اسم ملف في مجلد الصور"
    Set c = AddLabel("lblImagePath", "صورة المنتج", 10376, 7938, 1701, 425, 10, False, CLR_MUTED, "ImagePath", 0)
    Set c = AddButton("btnBrowseImage", "استعراض", 13835, 7938, 1247, 425, "secondary")
    c.OnClick = EP
    Set c = AddText("EtaItemType", "EtaItemType", 7201, 8505, 2948, 425)
    SetCtlProp c, "ControlTipText", "مصر: EGS أو GS1 (فارغ = EGS)"
    SetCtlProp c, "StatusBarText", "مصر: EGS أو GS1 (فارغ = EGS)"
    Set c = AddLabel("lblEtaItemType", "مصر: نوع كود الصنف", 5443, 8505, 1701, 425, 10, False, CLR_MUTED, "EtaItemType", 0)
    Set c = AddText("EtaItemCode", "EtaItemCode", 12134, 8505, 2948, 425)
    SetCtlProp c, "ControlTipText", "مصر: كود الصنف المسجّل في بوابة المصلحة"
    SetCtlProp c, "StatusBarText", "مصر: كود الصنف المسجّل في بوابة المصلحة"
    Set c = AddLabel("lblEtaItemCode", "مصر: كود الصنف لدى المصلحة", 10376, 8505, 1701, 425, 10, False, CLR_MUTED, "EtaItemCode", 0)
    Set c = AddText("Notes", "Notes", 7201, 9072, 7881, 907)
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 9072, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 10234, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnItemCard_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""ITEM_CARD|"" & Nz(Me!ProductID, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProductUnits_Click()" & vbCrLf
    s = s & "    OpenProductUnits Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPriceLists_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPriceLists""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPromotions_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPromotions""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub VATCategory_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""VATCategory""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub SellingPrice_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""SellingPrice""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBrowseImage_Click()" & vbCrLf
    s = s & "    BrowseFile Me, ""ImagePath""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmProducts", s
    Exit Sub
EH:
    AbortForm "frmProducts", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCustomers()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCustomers", "العملاء", "SELECT * FROM Customers", 15309, 10914, True, True, True, _
              "KIND=LIST|TABLE=Customers|PK=CustomerID|LIST=SELECT t.CustomerID, t.CustomerName AS [العميل], t.Mobile AS [رقم الجوال], t.CurrentBalance AS [الرصيد] FROM [@Customers] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.CustomerName|SEARCH=t.CustomerName,t.CustomerNameEn,t.Mobile,t.Phone,t.VATNumber|ACTIVE=t.IsActive"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "العملاء", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "بيانات العملاء وأرصدتهم", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnPayment", "سند قبض", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStatement", "كشف حساب", 7937, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAging", "أعمار الديون", 9751, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAllocate", "ربط السداد", 11565, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 7625, 4, "0;2495;1361;907", True)
    c.AfterUpdate = EP
    Set c = AddText("CustomerName", "CustomerName", 7201, 1701, 7881, 425)
    Set c = AddLabel("lblCustomerName", "اسم العميل *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "CustomerName", 0)
    Set c = AddText("CustomerNameEn", "CustomerNameEn", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblCustomerNameEn", "الاسم بالإنجليزية", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "CustomerNameEn", 0)
    Set c = AddText("Mobile", "Mobile", 7201, 2835, 2948, 425)
    Set c = AddLabel("lblMobile", "الجوال", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "Mobile", 0)
    Set c = AddText("Phone", "Phone", 12134, 2835, 2948, 425)
    Set c = AddLabel("lblPhone", "الهاتف", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "Phone", 0)
    Set c = AddText("Email", "Email", 7201, 3402, 2948, 425)
    Set c = AddLabel("lblEmail", "البريد الإلكتروني", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "Email", 0)
    Set c = AddText("VATNumber", "VATNumber", 12134, 3402, 2948, 425)
    SetCtlProp c, "ControlTipText", "للعملاء المنشآت (فاتورة ضريبية)"
    SetCtlProp c, "StatusBarText", "للعملاء المنشآت (فاتورة ضريبية)"
    Set c = AddLabel("lblVATNumber", "الرقم الضريبي", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "VATNumber", 0)
    Set c = AddText("CRNumber", "CRNumber", 7201, 3969, 2948, 425)
    Set c = AddLabel("lblCRNumber", "السجل التجاري", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "CRNumber", 0)
    Set c = AddText("City", "City", 12134, 3969, 2948, 425)
    Set c = AddLabel("lblCity", "المدينة", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "City", 0)
    Set c = AddText("District", "District", 7201, 4536, 2948, 425)
    Set c = AddLabel("lblDistrict", "الحي", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "District", 0)
    Set c = AddText("StreetName", "StreetName", 12134, 4536, 2948, 425)
    Set c = AddLabel("lblStreetName", "الشارع", 10376, 4536, 1701, 425, 10, False, CLR_MUTED, "StreetName", 0)
    Set c = AddText("BuildingNo", "BuildingNo", 7201, 5103, 2948, 425)
    Set c = AddLabel("lblBuildingNo", "رقم المبنى", 5443, 5103, 1701, 425, 10, False, CLR_MUTED, "BuildingNo", 0)
    Set c = AddText("PostalCode", "PostalCode", 12134, 5103, 2948, 425)
    Set c = AddLabel("lblPostalCode", "الرمز البريدي", 10376, 5103, 1701, 425, 10, False, CLR_MUTED, "PostalCode", 0)
    Set c = AddText("Address", "Address", 7201, 5670, 7881, 425)
    Set c = AddLabel("lblAddress", "العنوان", 5443, 5670, 1701, 425, 10, False, CLR_MUTED, "Address", 0)
    Set c = AddText("NationalID", "NationalID", 7201, 6237, 2948, 425)
    SetCtlProp c, "ControlTipText", "مصر: يُطلب في الإيصال 150 ألف جنيه أو أكثر"
    SetCtlProp c, "StatusBarText", "مصر: يُطلب في الإيصال 150 ألف جنيه أو أكثر"
    Set c = AddLabel("lblNationalID", "رقم الهوية / الرقم القومي", 5443, 6237, 1701, 425, 10, False, CLR_MUTED, "NationalID", 0)
    Set c = AddText("OpeningBalance", "OpeningBalance", 12134, 6237, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "يُقفل بعد أول عملية"
    SetCtlProp c, "StatusBarText", "يُقفل بعد أول عملية"
    Set c = AddLabel("lblOpeningBalance", "الرصيد الافتتاحي", 10376, 6237, 1701, 425, 10, False, CLR_MUTED, "OpeningBalance", 0)
    Set c = AddText("CurrentBalance", "CurrentBalance", 7201, 6804, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblCurrentBalance", "الرصيد الحالي", 5443, 6804, 1701, 425, 10, False, CLR_MUTED, "CurrentBalance", 0)
    Set c = AddCheck("AllowCredit", "AllowCredit", 12134, 6889)
    Set c = AddLabel("lblAllowCredit", "يسمح بالبيع الآجل", 10376, 6804, 1701, 425, 10, False, CLR_MUTED, "AllowCredit", 0)
    Set c = AddText("CreditLimit", "CreditLimit", 7201, 7371, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "0 = بدون حد"
    SetCtlProp c, "StatusBarText", "0 = بدون حد"
    Set c = AddLabel("lblCreditLimit", "حد الائتمان", 5443, 7371, 1701, 425, 10, False, CLR_MUTED, "CreditLimit", 0)
    Set c = AddText("PaymentTermsDays", "PaymentTermsDays", 12134, 7371, 2948, 425)
    SetCtlProp c, "ControlTipText", "استحقاق الفاتورة الآجلة = تاريخها + هذه المدة"
    SetCtlProp c, "StatusBarText", "استحقاق الفاتورة الآجلة = تاريخها + هذه المدة"
    Set c = AddLabel("lblPaymentTermsDays", "مدة السداد (يوم)", 10376, 7371, 1701, 425, 10, False, CLR_MUTED, "PaymentTermsDays", 0)
    Set c = AddCombo("SalesRepID", "SalesRepID", 7201, 7938, 2948, 425, "SELECT s.SalesRepID, s.RepName FROM [@SalesReps] AS s WHERE s.IsActive <> 0 ORDER BY s.RepName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "تُنسب له فواتير العميل وتحصيلاته"
    SetCtlProp c, "StatusBarText", "تُنسب له فواتير العميل وتحصيلاته"
    Set c = AddLabel("lblSalesRepID", "المندوب", 5443, 7938, 1701, 425, 10, False, CLR_MUTED, "SalesRepID", 0)
    Set c = AddCombo("PriceListID", "PriceListID", 12134, 7938, 2948, 425, "SELECT l.PriceListID, l.ListName FROM [@PriceLists] AS l WHERE l.IsActive <> 0 ORDER BY l.ListName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "جملة / موزع؛ فارغ = سعر البيع المعتاد"
    SetCtlProp c, "StatusBarText", "جملة / موزع؛ فارغ = سعر البيع المعتاد"
    Set c = AddLabel("lblPriceListID", "قائمة الأسعار", 10376, 7938, 1701, 425, 10, False, CLR_MUTED, "PriceListID", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 8590)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 8505, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblBalanceNote", "الرصيد الموجب = مبلغ مستحق على العميل", 10376, 8505, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("Notes", "Notes", 7201, 9072, 7881, 907)
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 9072, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 10234, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayment_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCustomerPayment"", 6, Me!CustomerID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStatement_Click()" & vbCrLf
    s = s & "    PrintPartyStatement ""C"", Me!CustomerID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAging_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAging"", 0, ""C|"" & Me!CustomerID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAllocate_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAllocation"", 0, ""C|"" & Me!CustomerID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCustomers", s
    Exit Sub
EH:
    AbortForm "frmCustomers", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSuppliers()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSuppliers", "الموردون", "SELECT * FROM Suppliers", 15309, 9213, True, True, True, _
              "KIND=LIST|TABLE=Suppliers|PK=SupplierID|LIST=SELECT t.SupplierID, t.SupplierName AS [المورد], t.Mobile AS [رقم الجوال], t.CurrentBalance AS [الرصيد] FROM [@Suppliers] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.SupplierName|SEARCH=t.SupplierName,t.SupplierNameEn,t.ContactPerson,t.Mobile,t.VATNumber|ACTIVE=t.IsActive"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE77B), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الموردون", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "بيانات الموردين وأرصدتهم", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnPayment", "سند صرف", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStatement", "كشف حساب", 7937, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAging", "أعمار الديون", 9751, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAllocate", "ربط السداد", 11565, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 5924, 4, "0;2495;1361;907", True)
    c.AfterUpdate = EP
    Set c = AddText("SupplierName", "SupplierName", 7201, 1701, 7881, 425)
    Set c = AddLabel("lblSupplierName", "اسم المورد *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "SupplierName", 0)
    Set c = AddText("SupplierNameEn", "SupplierNameEn", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblSupplierNameEn", "الاسم بالإنجليزية", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "SupplierNameEn", 0)
    Set c = AddText("ContactPerson", "ContactPerson", 7201, 2835, 2948, 425)
    Set c = AddLabel("lblContactPerson", "الشخص المسؤول", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "ContactPerson", 0)
    Set c = AddText("Mobile", "Mobile", 12134, 2835, 2948, 425)
    Set c = AddLabel("lblMobile", "الجوال", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "Mobile", 0)
    Set c = AddText("Phone", "Phone", 7201, 3402, 2948, 425)
    Set c = AddLabel("lblPhone", "الهاتف", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "Phone", 0)
    Set c = AddText("Email", "Email", 12134, 3402, 2948, 425)
    Set c = AddLabel("lblEmail", "البريد الإلكتروني", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "Email", 0)
    Set c = AddText("VATNumber", "VATNumber", 7201, 3969, 2948, 425)
    Set c = AddLabel("lblVATNumber", "الرقم الضريبي", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "VATNumber", 0)
    Set c = AddText("CRNumber", "CRNumber", 12134, 3969, 2948, 425)
    Set c = AddLabel("lblCRNumber", "السجل التجاري", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "CRNumber", 0)
    Set c = AddText("City", "City", 7201, 4536, 2948, 425)
    Set c = AddLabel("lblCity", "المدينة", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "City", 0)
    Set c = AddLabel("lblSupplierNote", " ", 10376, 4536, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("Address", "Address", 7201, 5103, 7881, 425)
    Set c = AddLabel("lblAddress", "العنوان", 5443, 5103, 1701, 425, 10, False, CLR_MUTED, "Address", 0)
    Set c = AddText("OpeningBalance", "OpeningBalance", 7201, 5670, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "يُقفل بعد أول عملية"
    SetCtlProp c, "StatusBarText", "يُقفل بعد أول عملية"
    Set c = AddLabel("lblOpeningBalance", "الرصيد الافتتاحي", 5443, 5670, 1701, 425, 10, False, CLR_MUTED, "OpeningBalance", 0)
    Set c = AddText("CurrentBalance", "CurrentBalance", 12134, 5670, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblCurrentBalance", "الرصيد الحالي", 10376, 5670, 1701, 425, 10, False, CLR_MUTED, "CurrentBalance", 0)
    Set c = AddText("PaymentTermsDays", "PaymentTermsDays", 7201, 6237, 2948, 425)
    SetCtlProp c, "ControlTipText", "استحقاق فاتورة الشراء الآجلة = تاريخها + هذه المدة"
    SetCtlProp c, "StatusBarText", "استحقاق فاتورة الشراء الآجلة = تاريخها + هذه المدة"
    Set c = AddLabel("lblPaymentTermsDays", "مدة السداد (يوم)", 5443, 6237, 1701, 425, 10, False, CLR_MUTED, "PaymentTermsDays", 0)
    Set c = AddCombo("CurrencyCode", "CurrencyCode", 12134, 6237, 2948, 425, "SELECT c.CurrencyCode, c.CurrencyCode & '  ' & c.CurrencyName AS CurrencyLabel FROM [@Currencies] AS c WHERE c.IsActive <> 0 ORDER BY c.SortOrder, c.CurrencyCode", 2, "680;2268")
    SetCtlProp c, "ControlTipText", "تُقترح في فواتيره وسنداته"
    SetCtlProp c, "StatusBarText", "تُقترح في فواتيره وسنداته"
    Set c = AddLabel("lblCurrencyCode", "عملة التعامل", 10376, 6237, 1701, 425, 10, False, CLR_MUTED, "CurrencyCode", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 6889)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 6804, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblBalanceNote", "الرصيد الموجب = مبلغ مستحق للمورد (بعملة البرنامج دائمًا)", 10376, 6804, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("Notes", "Notes", 7201, 7371, 7881, 907)
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 7371, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 8533, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayment_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSupplierPayment"", 7, Me!SupplierID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStatement_Click()" & vbCrLf
    s = s & "    PrintPartyStatement ""S"", Me!SupplierID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAging_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAging"", 0, ""S|"" & Me!SupplierID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAllocate_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAllocation"", 0, ""S|"" & Me!SupplierID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSuppliers", s
    Exit Sub
EH:
    AbortForm "frmSuppliers", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmExpenses()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmExpenses", "المصروفات", "SELECT * FROM Expenses", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=Expenses|PK=ExpenseID|LIST=SELECT t.ExpenseID, t.ExpenseNumber AS [الرقم], t.ExpenseDate AS [التاريخ], x.ExpenseTypeName AS [النوع], t.TotalAmount AS [المبلغ] FROM Expenses AS t INNER JOIN [@ExpenseTypes] AS x ON t.ExpenseTypeID = x.ExpenseTypeID WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.ExpenseDate DESC, t.ExpenseID DESC|SEARCH=t.ExpenseNumber,t.Description,x.ExpenseTypeName,t.SupplierInvoiceRef|SEQ=EXPENSE:ExpenseNumber|UNIQUE=ExpenseNumber"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8C7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المصروفات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تسجيل مصروفات المحل", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnExpenseTypes", "أنواع المصروفات", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnTreasury", "الخزينة", 7937, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddList("lstItems", 227, 2551, 4990, 5387, 5, "0;1134;1191;1474;964", True)
    c.AfterUpdate = EP
    Set c = AddText("ExpenseNumber", "ExpenseNumber", 7201, 1701, 2948, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "ControlTipText", "يُولَّد عند الحفظ"
    SetCtlProp c, "StatusBarText", "يُولَّد عند الحفظ"
    Set c = AddLabel("lblExpenseNumber", "رقم المصروف", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "ExpenseNumber", 0)
    Set c = AddText("ExpenseDate", "ExpenseDate", 12134, 1701, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    c.AfterUpdate = EP
    Set c = AddLabel("lblExpenseDate", "تاريخ المصروف", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "ExpenseDate", 0)
    Set c = AddCombo("CurrencyCode", "CurrencyCode", 7201, 2268, 2948, 425, "SELECT c.CurrencyCode, c.CurrencyCode & '  ' & c.CurrencyName AS CurrencyLabel FROM [@Currencies] AS c WHERE c.IsActive <> 0 ORDER BY c.SortOrder, c.CurrencyCode", 2, "680;2268")
    SetCtlProp c, "ControlTipText", "المصروف بعملة أخرى: اكتب مبلغه بها"
    SetCtlProp c, "StatusBarText", "المصروف بعملة أخرى: اكتب مبلغه بها"
    c.AfterUpdate = EP
    Set c = AddLabel("lblCurrencyCode", "العملة", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "CurrencyCode", 0)
    Set c = AddText("ExchangeRate", "ExchangeRate", 12134, 2268, 2948, 425)
    SetCtlProp c, "Format", "0.00%"
    SetCtlProp c, "ControlTipText", "قيمة وحدة واحدة بعملة البرنامج"
    SetCtlProp c, "StatusBarText", "قيمة وحدة واحدة بعملة البرنامج"
    c.AfterUpdate = EP
    Set c = AddLabel("lblExchangeRate", "معامل التحويل", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "ExchangeRate", 0)
    Set c = AddText("ForeignAmount", "ForeignAmount", 7201, 2835, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblForeignAmount", "المبلغ بالعملة (بدون الضريبة)", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "ForeignAmount", 0)
    Set c = AddText("ForeignTax", "ForeignTax", 12134, 2835, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblForeignTax", "الضريبة بالعملة", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "ForeignTax", 0)
    Set c = AddCombo("ExpenseTypeID", "ExpenseTypeID", 7201, 3402, 1644, 425, "SELECT x.ExpenseTypeID, x.ExpenseTypeName FROM [@ExpenseTypes] AS x ORDER BY x.ExpenseTypeName", 2, "0;3402")
    Set c = AddLabel("lblExpenseTypeID", "نوع المصروف *", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "ExpenseTypeID", 0)
    Set c = AddButton("btnNewType", "نوع جديد", 8902, 3402, 1247, 425, "secondary")
    c.OnClick = EP
    Set c = AddCombo("PaymentMethodID", "PaymentMethodID", 12134, 3402, 2948, 425, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p ORDER BY p.SortOrder", 2, "0;3402")
    c.AfterUpdate = EP
    Set c = AddLabel("lblPaymentMethodID", "طريقة الدفع", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "PaymentMethodID", 0)
    Set c = AddText("Amount", "Amount", 7201, 3969, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblAmount", "المبلغ قبل الضريبة", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "Amount", 0)
    Set c = AddText("Tax", "Tax", 12134, 3969, 1644, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblTax", "ضريبة المدخلات", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "Tax", 0)
    Set c = AddButton("btnCalcVat", "احسب 15%", 13835, 3969, 1247, 425, "secondary")
    c.OnClick = EP
    Set c = AddText("TotalAmount", "TotalAmount", 7201, 4536, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblTotalAmount", "الإجمالي", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "TotalAmount", 0)
    Set c = AddText("SupplierInvoiceRef", "SupplierInvoiceRef", 12134, 4536, 2948, 425)
    Set c = AddLabel("lblSupplierInvoiceRef", "رقم فاتورة المصروف", 10376, 4536, 1701, 425, 10, False, CLR_MUTED, "SupplierInvoiceRef", 0)
    Set c = AddCombo("CashBoxID", "CashBoxID", 7201, 5103, 2948, 425, "SELECT b.CashBoxID, b.BoxName FROM [@CashBoxes] AS b ORDER BY b.BoxType DESC, b.BoxName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "المصروف النقدي يُخصم من هذا الصندوق (يُختار صندوقك تلقائيًا)"
    SetCtlProp c, "StatusBarText", "المصروف النقدي يُخصم من هذا الصندوق (يُختار صندوقك تلقائيًا)"
    Set c = AddLabel("lblCashBoxID", "صُرف من صندوق", 5443, 5103, 1701, 425, 10, False, CLR_MUTED, "CashBoxID", 0)
    Set c = AddCombo("BankID", "BankID", 12134, 5103, 2948, 425, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "التحويل البنكي يُخصم من هذا البنك (البنك الافتراضي تلقائيًا)"
    SetCtlProp c, "StatusBarText", "التحويل البنكي يُخصم من هذا البنك (البنك الافتراضي تلقائيًا)"
    Set c = AddLabel("lblBankID", "البنك", 10376, 5103, 1701, 425, 10, False, CLR_MUTED, "BankID", 0)
    Set c = AddCombo("CostCenterID", "CostCenterID", 7201, 5670, 2948, 425, "SELECT c.CostCenterID, c.CenterName FROM [@CostCenters] AS c WHERE c.IsActive <> 0 ORDER BY c.CenterCode", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "فارغ = مركز المستخدم أو المركز الافتراضي"
    SetCtlProp c, "StatusBarText", "فارغ = مركز المستخدم أو المركز الافتراضي"
    Set c = AddLabel("lblCostCenterID", "مركز التكلفة", 5443, 5670, 1701, 425, 10, False, CLR_MUTED, "CostCenterID", 0)
    Set c = AddText("Description", "Description", 7201, 6237, 7881, 907)
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    Set c = AddLabel("lblDescription", "الوصف", 5443, 6237, 1701, 425, 10, False, CLR_MUTED, "Description", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 7399, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnExpenseTypes_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmExpenseTypes""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTreasury_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmTreasury""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub ExpenseDate_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""ExpenseDate""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub CurrencyCode_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""CurrencyCode""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub ExchangeRate_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""ExchangeRate""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub ForeignAmount_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""ForeignAmount""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub ForeignTax_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""ForeignTax""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNewType_Click()" & vbCrLf
    s = s & "    AddExpenseType Me, ""ExpenseTypeID""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub PaymentMethodID_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""PaymentMethodID""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Amount_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""Amount""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Tax_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""Tax""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCalcVat_Click()" & vbCrLf
    s = s & "    CalcExpenseVat Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmExpenses", s
    Exit Sub
EH:
    AbortForm "frmExpenses", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCurrencies()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCurrencies", "العملات", "SELECT * FROM Currencies", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=Currencies|PK=CurrencyCode|LIST=SELECT t.CurrencyCode, t.CurrencyCode AS [الرمز], t.CurrencyName AS [العملة] FROM [@Currencies] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.SortOrder, t.CurrencyCode|SEARCH=t.CurrencyCode,t.CurrencyName,t.CurrencyNameEn|ACTIVE=t.IsActive|UNIQUE=CurrencyCode,CurrencyName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "العملات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "عملات التعامل؛ كل المبالغ تُحفظ بعملة البرنامج (حسب دولة التشغيل في الإعدادات)", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnRates", "أسعار العملات", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 3, "0;907;3856", True)
    c.AfterUpdate = EP
    Set c = AddText("CurrencyCode", "CurrencyCode", 7201, 1701, 2948, 425)
    SetCtlProp c, "ControlTipText", "3 أحرف (ISO) مثل USD"
    SetCtlProp c, "StatusBarText", "3 أحرف (ISO) مثل USD"
    Set c = AddLabel("lblCurrencyCode", "رمز العملة *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "CurrencyCode", 0)
    Set c = AddText("CurrencyName", "CurrencyName", 12134, 1701, 2948, 425)
    Set c = AddLabel("lblCurrencyName", "اسم العملة *", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "CurrencyName", 0)
    Set c = AddText("CurrencyNameEn", "CurrencyNameEn", 7201, 2268, 2948, 425)
    Set c = AddLabel("lblCurrencyNameEn", "اسم العملة بالإنجليزية", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "CurrencyNameEn", 0)
    Set c = AddText("Symbol", "Symbol", 12134, 2268, 2948, 425)
    Set c = AddLabel("lblSymbol", "الرمز المختصر", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "Symbol", 0)
    Set c = AddText("DecimalPlaces", "DecimalPlaces", 7201, 2835, 2948, 425)
    Set c = AddLabel("lblDecimalPlaces", "عدد الخانات العشرية", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "DecimalPlaces", 0)
    Set c = AddText("SortOrder", "SortOrder", 12134, 2835, 2948, 425)
    Set c = AddLabel("lblSortOrder", "الترتيب", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "SortOrder", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 3487)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblCurrencyNote", "المعامل = قيمة وحدة واحدة من العملة بعملة البرنامج؛ يُسجَّل لكل تاريخ في «أسعار العملات»", 10376, 3402, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 4082, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRates_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCurrencyRates"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCurrencies", s
    Exit Sub
EH:
    AbortForm "frmCurrencies", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCurrencyRates()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCurrencyRates", "أسعار العملات", "SELECT * FROM CurrencyRates", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=CurrencyRates|PK=CurrencyRateID|LIST=SELECT t.CurrencyRateID, t.CurrencyCode AS [العملة], t.RateDate AS [التاريخ], t.Rate AS [معامل التحويل] FROM CurrencyRates AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.RateDate DESC, t.CurrencyCode|SEARCH=t.CurrencyCode,t.Notes"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "أسعار العملات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "معامل كل عملة في تاريخ؛ المستند يأخذ آخر سعر في تاريخه أو قبله", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddList("lstItems", 227, 2551, 4990, 5387, 4, "0;1021;1474;1247", True)
    c.AfterUpdate = EP
    Set c = AddCombo("CurrencyCode", "CurrencyCode", 7201, 1701, 2948, 425, "SELECT c.CurrencyCode, c.CurrencyCode & '  ' & c.CurrencyName AS CurrencyLabel FROM [@Currencies] AS c WHERE c.IsActive <> 0 ORDER BY c.SortOrder, c.CurrencyCode", 2, "680;2268")
    Set c = AddLabel("lblCurrencyCode", "العملة *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "CurrencyCode", 0)
    Set c = AddText("RateDate", "RateDate", 12134, 1701, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblRateDate", "التاريخ", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "RateDate", 0)
    Set c = AddText("Rate", "Rate", 7201, 2268, 2948, 425)
    SetCtlProp c, "Format", "0.00%"
    SetCtlProp c, "ControlTipText", "مثال: الدولار 3.75"
    SetCtlProp c, "StatusBarText", "مثال: الدولار 3.75"
    Set c = AddLabel("lblRate", "المعامل", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "Rate", 0)
    Set c = AddText("Notes", "Notes", 12134, 2268, 2948, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblRateNote", "لكل عملة سعر واحد في اليوم؛ عملة البرنامج لا تحتاج سعرًا", 5443, 2835, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 3515, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCurrencyRates", s
    Exit Sub
EH:
    AbortForm "frmCurrencyRates", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSalesReps()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSalesReps", "المندوبين", "SELECT * FROM SalesReps", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=SalesReps|PK=SalesRepID|LIST=SELECT t.SalesRepID, t.RepCode AS [الكود], t.RepName AS [المندوب], t.Region AS [المنطقة / خط السير] FROM [@SalesReps] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.RepName|SEARCH=t.RepCode,t.RepName,t.RepNameEn,t.Mobile,t.Region|ACTIVE=t.IsActive|SEQ=SALES_REP:RepCode|UNIQUE=RepCode,RepName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المندوبين", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "مندوبو المبيعات: عملاؤهم ونسبة عمولتهم ومركز تكلفتهم", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnTargets", "الأهداف", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCommissions", "العمولات", 7937, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnRepReport", "أداء المندوبين", 9751, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnOrders", "طلبيات العملاء", 11565, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 4, "0;1021;2381;1361", True)
    c.AfterUpdate = EP
    Set c = AddText("RepCode", "RepCode", 7201, 1701, 2948, 425)
    SetCtlProp c, "ControlTipText", "يُولَّد تلقائيًا إذا تُرك فارغًا"
    SetCtlProp c, "StatusBarText", "يُولَّد تلقائيًا إذا تُرك فارغًا"
    Set c = AddLabel("lblRepCode", "كود المندوب", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "RepCode", 0)
    Set c = AddText("Mobile", "Mobile", 12134, 1701, 2948, 425)
    Set c = AddLabel("lblMobile", "الجوال", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "Mobile", 0)
    Set c = AddText("RepName", "RepName", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblRepName", "اسم المندوب *", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "RepName", 0)
    Set c = AddText("RepNameEn", "RepNameEn", 7201, 2835, 7881, 425)
    Set c = AddLabel("lblRepNameEn", "الاسم بالإنجليزية", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "RepNameEn", 0)
    Set c = AddCombo("EmployeeID", "EmployeeID", 7201, 3402, 2948, 425, "SELECT EmployeeID, EmployeeName FROM Employees WHERE IsActive <> 0 ORDER BY EmployeeName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "مبيعات هذا المستخدم لعميل بلا مندوب تُنسب للمندوب"
    SetCtlProp c, "StatusBarText", "مبيعات هذا المستخدم لعميل بلا مندوب تُنسب للمندوب"
    Set c = AddLabel("lblEmployeeID", "مستخدم البرنامج", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "EmployeeID", 0)
    Set c = AddText("Region", "Region", 12134, 3402, 2948, 425)
    Set c = AddLabel("lblRegion", "المنطقة / خط السير", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "Region", 0)
    Set c = AddText("CommissionRate", "CommissionRate", 7201, 3969, 2948, 425)
    SetCtlProp c, "Format", "0.00%"
    SetCtlProp c, "ControlTipText", "مثال: 2% تُكتب 0.02"
    SetCtlProp c, "StatusBarText", "مثال: 2% تُكتب 0.02"
    Set c = AddLabel("lblCommissionRate", "نسبة العمولة", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "CommissionRate", 0)
    Set c = AddCombo("CommissionBase", "CommissionBase", 12134, 3969, 2948, 425, "SALES;صافي المبيعات (بدون الضريبة);COLLECTION;التحصيل", 2, "0;2552")
    Set c = AddLabel("lblCommissionBase", "أساس العمولة", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "CommissionBase", 0)
    Set c = AddCombo("CostCenterID", "CostCenterID", 7201, 4536, 2948, 425, "SELECT c.CostCenterID, c.CenterName FROM [@CostCenters] AS c WHERE c.IsActive <> 0 ORDER BY c.CenterCode", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "مركز قيد عمولته"
    SetCtlProp c, "StatusBarText", "مركز قيد عمولته"
    Set c = AddLabel("lblCostCenterID", "مركز التكلفة", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "CostCenterID", 0)
    Set c = AddCheck("IsActive", "IsActive", 12134, 4621)
    Set c = AddLabel("lblIsActive", "نشط", 10376, 4536, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddText("CreditLimit", "CreditLimit", 7201, 5103, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "مجموع أرصدة عملائه في البيع الآجل؛ 0 = بلا حد"
    SetCtlProp c, "StatusBarText", "مجموع أرصدة عملائه في البيع الآجل؛ 0 = بلا حد"
    Set c = AddLabel("lblCreditLimit", "حد ائتمان عملاء المندوب", 5443, 5103, 1701, 425, 10, False, CLR_MUTED, "CreditLimit", 0)
    Set c = AddText("MaxDiscountPercent", "MaxDiscountPercent", 12134, 5103, 2948, 425)
    SetCtlProp c, "Format", "0.00%"
    SetCtlProp c, "ControlTipText", "حين يبيع هو أو يُباع باسمه؛ 0 = حد المستخدم"
    SetCtlProp c, "StatusBarText", "حين يبيع هو أو يُباع باسمه؛ 0 = حد المستخدم"
    Set c = AddLabel("lblMaxDiscountPercent", "أقصى خصم للمندوب", 10376, 5103, 1701, 425, 10, False, CLR_MUTED, "MaxDiscountPercent", 0)
    Set c = AddLabel("lblRepInfo", " ", 5443, 5670, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddText("Notes", "Notes", 7201, 6237, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 6237, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 6917, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTargets_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmRepTargets"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCommissions_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCommissions"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRepReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""REP_PERFORMANCE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOrders_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSalesOrder""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSalesReps", s
    Exit Sub
EH:
    AbortForm "frmSalesReps", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmRepTargets()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmRepTargets", "أهداف المندوبين", "SELECT * FROM SalesRepTargets", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=SalesRepTargets|PK=TargetID|LIST=SELECT t.TargetID, s.RepName AS [المندوب], t.TargetYear & '/' & t.TargetMonth AS [الشهر], t.TargetAmount AS [الهدف] FROM SalesRepTargets AS t INNER JOIN [@SalesReps] AS s ON t.SalesRepID = s.SalesRepID WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.TargetYear DESC, t.TargetMonth DESC, s.RepName|SEARCH=s.RepName,s.RepNameEn,s.RepCode"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "أهداف المندوبين", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الهدف الشهري لصافي مبيعات كل مندوب (بدون الضريبة)", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddList("lstItems", 227, 2551, 4990, 5387, 4, "0;2268;1134;1361", True)
    c.AfterUpdate = EP
    Set c = AddCombo("SalesRepID", "SalesRepID", 7201, 1701, 2948, 425, "SELECT s.SalesRepID, s.RepName FROM [@SalesReps] AS s WHERE s.IsActive <> 0 ORDER BY s.RepName", 2, "0;3402")
    Set c = AddLabel("lblSalesRepID", "المندوب *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "SalesRepID", 0)
    Set c = AddText("TargetYear", "TargetYear", 12134, 1701, 2948, 425)
    Set c = AddLabel("lblTargetYear", "السنة *", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "TargetYear", 0)
    Set c = AddText("TargetMonth", "TargetMonth", 7201, 2268, 2948, 425)
    Set c = AddLabel("lblTargetMonth", "الشهر", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "TargetMonth", 0)
    Set c = AddText("TargetAmount", "TargetAmount", 12134, 2268, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblTargetAmount", "الهدف", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "TargetAmount", 0)
    Set c = AddLabel("lblTargetNote", "لكل مندوب هدف واحد في الشهر؛ تقرير «أداء المندوبين» يقارن الفعلي بالهدف", 5443, 2835, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 3515, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmRepTargets", s
    Exit Sub
EH:
    AbortForm "frmRepTargets", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmRouteStops()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmRouteStops", "خط سير المندوبين", "SELECT * FROM RouteStops", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=RouteStops|PK=RouteStopID|LIST=SELECT t.RouteStopID, s.RepName AS [المندوب], IIf(t.VisitWeekday = 1, 'الأحد', IIf(t.VisitWeekday = 2, 'الاثنين', IIf(t.VisitWeekday = 3, 'الثلاثاء', IIf(t.VisitWeekday = 4, 'الأربعاء', IIf(t.VisitWeekday = 5, 'الخميس', IIf(t.VisitWeekday = 6, 'الجمعة', 'السبت')))))) AS [يوم الزيارة], t.StopOrder AS [الترتيب], c.CustomerName AS [العميل] FROM (RouteStops AS t INNER JOIN [@SalesReps] AS s ON t.SalesRepID = s.SalesRepID) INNER JOIN [@Customers] AS c ON t.CustomerID = c.CustomerID WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY s.RepName, t.VisitWeekday, t.StopOrder, c.CustomerName|SEARCH=s.RepName,s.RepNameEn,c.CustomerName,c.CustomerNameEn|ACTIVE=t.IsActive"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "خط سير المندوبين", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "أيام زيارة كل عميل لكل مندوب: منها تُنشأ خطة زيارات اليوم", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 5, "0;1701;1021;680;2041", True)
    c.AfterUpdate = EP
    Set c = AddCombo("SalesRepID", "SalesRepID", 7201, 1701, 2948, 425, "SELECT s.SalesRepID, s.RepName FROM [@SalesReps] AS s WHERE s.IsActive <> 0 ORDER BY s.RepName", 2, "0;3402")
    Set c = AddLabel("lblSalesRepID", "المندوب *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "SalesRepID", 0)
    Set c = AddCombo("CustomerID", "CustomerID", 12134, 1701, 2948, 425, "SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c ORDER BY c.CustomerName", 2, "0;3402")
    Set c = AddLabel("lblCustomerID", "العميل *", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "CustomerID", 0)
    Set c = AddCombo("VisitWeekday", "VisitWeekday", 7201, 2268, 2948, 425, "1;الأحد;2;الاثنين;3;الثلاثاء;4;الأربعاء;5;الخميس;6;الجمعة;7;السبت", 2, "0;1701")
    Set c = AddLabel("lblVisitWeekday", "يوم الزيارة", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "VisitWeekday", 0)
    Set c = AddText("StopOrder", "StopOrder", 12134, 2268, 2948, 425)
    SetCtlProp c, "ControlTipText", "ترتيب العميل في خط سير ذلك اليوم"
    SetCtlProp c, "StatusBarText", "ترتيب العميل في خط سير ذلك اليوم"
    Set c = AddLabel("lblStopOrder", "الترتيب في خط السير", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "StopOrder", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 2920)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddText("Notes", "Notes", 7201, 3402, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblRouteNote", "يزور المندوب العميل في هذا اليوم من كل أسبوع؛ لعدة أيام أضف سطرًا لكل يوم", 5443, 3969, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 4649, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmRouteStops", s
    Exit Sub
EH:
    AbortForm "frmRouteStops", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmRepPrices()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmRepPrices", "أسعار المندوبين", "SELECT * FROM RepPrices", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=RepPrices|PK=RepPriceID|LIST=SELECT t.RepPriceID, s.RepName AS [المندوب], p.ProductName AS [الصنف], t.UnitPrice AS [سعر المندوب] FROM (RepPrices AS t INNER JOIN [@SalesReps] AS s ON t.SalesRepID = s.SalesRepID) INNER JOIN Products AS p ON t.ProductID = p.ProductID WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY s.RepName, p.ProductName|SEARCH=s.RepName,s.RepNameEn,p.ProductName,p.ProductCode"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "أسعار المندوبين", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "قائمة أسعار المندوب: سعر خاص للصنف حين يبيع المندوب أو يُباع باسمه", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddList("lstItems", 227, 2551, 4990, 5387, 4, "0;1814;2268;1021", True)
    c.AfterUpdate = EP
    Set c = AddCombo("SalesRepID", "SalesRepID", 7201, 1701, 2948, 425, "SELECT s.SalesRepID, s.RepName FROM [@SalesReps] AS s WHERE s.IsActive <> 0 ORDER BY s.RepName", 2, "0;3402")
    Set c = AddLabel("lblSalesRepID", "المندوب *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "SalesRepID", 0)
    Set c = AddCombo("ProductID", "ProductID", 12134, 1701, 2948, 425, "SELECT ProductID, ProductName & ' (' & ProductCode & ')' AS Item FROM Products ORDER BY ProductName", 2, "0;3969")
    Set c = AddLabel("lblProductID", "الصنف *", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "ProductID", 0)
    Set c = AddText("UnitPrice", "UnitPrice", 7201, 2268, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "شامل الضريبة كسعر البيع في نقطة البيع"
    SetCtlProp c, "StatusBarText", "شامل الضريبة كسعر البيع في نقطة البيع"
    Set c = AddLabel("lblUnitPrice", "سعر البيع للمندوب", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "UnitPrice", 0)
    Set c = AddLabel("lblRepPriceNote", "يحل محل سعر البيع في الفاتورة والطلبية؛ تغييره في الفاتورة يحتاج صلاحية تعديل السعر", 10376, 2268, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 2948, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmRepPrices", s
    Exit Sub
EH:
    AbortForm "frmRepPrices", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmRecurring()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmRecurring", "المصروفات المتكررة", "SELECT * FROM RecurringExpenses", 15309, 8646, True, True, True, _
              "KIND=LIST|TABLE=RecurringExpenses|PK=RecurringID|LIST=SELECT t.RecurringID, t.RecurringName AS [المصروف], IIf(t.Frequency = 'MONTHLY', 'شهري', IIf(t.Frequency = 'QUARTERLY', 'ربع سنوي', 'سنوي')) AS [مدة التكرار], t.Amount + t.Tax AS [المبلغ مع الضريبة], t.NextDueDate AS [المستحق] FROM RecurringExpenses AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.NextDueDate, t.RecurringName|SEARCH=t.RecurringName,t.Description|ACTIVE=t.IsActive|UNIQUE=RecurringName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8C7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المصروفات المتكررة", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الإيجار والكهرباء والاشتراكات: يُنشأ المصروف تلقائيًا في تاريخ استحقاقه", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnCreateDue", "إنشاء المستحق الآن", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnExpenses", "المصروفات", 7937, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 5357, 5, "0;1928;907;907;1134", True)
    c.AfterUpdate = EP
    Set c = AddText("RecurringName", "RecurringName", 7201, 1701, 7881, 425)
    Set c = AddLabel("lblRecurringName", "اسم المصروف *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "RecurringName", 0)
    Set c = AddCombo("ExpenseTypeID", "ExpenseTypeID", 7201, 2268, 2948, 425, "SELECT x.ExpenseTypeID, x.ExpenseTypeName FROM [@ExpenseTypes] AS x ORDER BY x.ExpenseTypeName", 2, "0;3402")
    Set c = AddLabel("lblExpenseTypeID", "نوع المصروف *", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "ExpenseTypeID", 0)
    Set c = AddCombo("PaymentMethodID", "PaymentMethodID", 12134, 2268, 2948, 425, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p ORDER BY p.SortOrder", 2, "0;3402")
    Set c = AddLabel("lblPaymentMethodID", "طريقة الدفع *", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "PaymentMethodID", 0)
    Set c = AddText("Amount", "Amount", 7201, 2835, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblAmount", "المبلغ قبل الضريبة", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "Amount", 0)
    Set c = AddText("Tax", "Tax", 12134, 2835, 1644, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblTax", "ضريبة المدخلات", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "Tax", 0)
    Set c = AddButton("btnCalcVat", "احسب 15%", 13835, 2835, 1247, 425, "secondary")
    c.OnClick = EP
    Set c = AddCombo("Frequency", "Frequency", 7201, 3402, 2948, 425, "MONTHLY;شهري;QUARTERLY;كل 3 أشهر;YEARLY;سنوي", 2, "0;2268")
    Set c = AddLabel("lblFrequency", "التكرار", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "Frequency", 0)
    Set c = AddText("DueDay", "DueDay", 12134, 3402, 2948, 425)
    SetCtlProp c, "ControlTipText", "من 1 إلى 28 (يوم الإيجار مثلًا)"
    SetCtlProp c, "StatusBarText", "من 1 إلى 28 (يوم الإيجار مثلًا)"
    Set c = AddLabel("lblDueDay", "يوم الاستحقاق", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "DueDay", 0)
    Set c = AddText("StartDate", "StartDate", 7201, 3969, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblStartDate", "يبدأ من", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "StartDate", 0)
    Set c = AddText("EndDate", "EndDate", 12134, 3969, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "ControlTipText", "فارغ = بلا نهاية"
    SetCtlProp c, "StatusBarText", "فارغ = بلا نهاية"
    Set c = AddLabel("lblEndDate", "ينتهي في", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "EndDate", 0)
    Set c = AddText("NextDueDate", "NextDueDate", 7201, 4536, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "ControlTipText", "يحسبه البرنامج"
    SetCtlProp c, "StatusBarText", "يحسبه البرنامج"
    Set c = AddLabel("lblNextDueDate", "الاستحقاق التالي", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "NextDueDate", 0)
    Set c = AddText("LastCreatedDate", "LastCreatedDate", 12134, 4536, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblLastCreatedDate", "آخر مصروف أُنشئ", 10376, 4536, 1701, 425, 10, False, CLR_MUTED, "LastCreatedDate", 0)
    Set c = AddCombo("CashBoxID", "CashBoxID", 7201, 5103, 2948, 425, "SELECT b.CashBoxID, b.BoxName FROM [@CashBoxes] AS b ORDER BY b.BoxType DESC, b.BoxName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "للدفع النقدي؛ فارغ = صندوق من يُنشئ المصروف"
    SetCtlProp c, "StatusBarText", "للدفع النقدي؛ فارغ = صندوق من يُنشئ المصروف"
    Set c = AddLabel("lblCashBoxID", "من صندوق", 5443, 5103, 1701, 425, 10, False, CLR_MUTED, "CashBoxID", 0)
    Set c = AddCombo("BankID", "BankID", 12134, 5103, 2948, 425, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "للتحويل البنكي؛ فارغ = البنك الافتراضي"
    SetCtlProp c, "StatusBarText", "للتحويل البنكي؛ فارغ = البنك الافتراضي"
    Set c = AddLabel("lblBankID", "من بنك", 10376, 5103, 1701, 425, 10, False, CLR_MUTED, "BankID", 0)
    Set c = AddCombo("CostCenterID", "CostCenterID", 7201, 5670, 2948, 425, "SELECT c.CostCenterID, c.CenterName FROM [@CostCenters] AS c WHERE c.IsActive <> 0 ORDER BY c.CenterCode", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "فارغ = مركز من يُنشئ المصروف"
    SetCtlProp c, "StatusBarText", "فارغ = مركز من يُنشئ المصروف"
    Set c = AddLabel("lblCostCenterID", "مركز التكلفة", 5443, 5670, 1701, 425, 10, False, CLR_MUTED, "CostCenterID", 0)
    Set c = AddCheck("IsActive", "IsActive", 12134, 5755)
    Set c = AddLabel("lblIsActive", "نشط", 10376, 5670, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblRecurringInfo", " ", 5443, 6237, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddText("Description", "Description", 7201, 6804, 7881, 907)
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    Set c = AddLabel("lblDescription", "الوصف", 5443, 6804, 1701, 425, 10, False, CLR_MUTED, "Description", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 7966, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCreateDue_Click()" & vbCrLf
    s = s & "    RecurringCreateNow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnExpenses_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmExpenses""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCalcVat_Click()" & vbCrLf
    s = s & "    CalcExpenseVat Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmRecurring", s
    Exit Sub
EH:
    AbortForm "frmRecurring", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmUsers()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmUsers", "المستخدمون", "SELECT * FROM Employees", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=Employees|PK=EmployeeID|LIST=SELECT t.EmployeeID, t.Username AS [المستخدم], t.EmployeeName AS [الاسم], r.RoleName AS [الدور] FROM Employees AS t INNER JOIN [@Roles] AS r ON t.RoleID = r.RoleID WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.EmployeeName|SEARCH=t.EmployeeName,t.Username,t.Mobile|ACTIVE=t.IsActive|UNIQUE=Username"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المستخدمون", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الموظفون وأسماء الدخول والأدوار", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSetPassword", "كلمة المرور", 4649, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnUnlock", "فك القفل", 6463, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnRoles", "صلاحيات الأدوار", 8277, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnUserScreens", "صلاحيات الشاشات", 10091, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAuditLog", "سجل التدقيق", 11905, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 4, "0;1361;2155;1247", True)
    c.AfterUpdate = EP
    Set c = AddText("EmployeeName", "EmployeeName", 7201, 1701, 7881, 425)
    Set c = AddLabel("lblEmployeeName", "اسم الموظف *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "EmployeeName", 0)
    Set c = AddText("Username", "Username", 7201, 2268, 2948, 425)
    SetCtlProp c, "ControlTipText", "بدون مسافات، 3 أحرف على الأقل"
    SetCtlProp c, "StatusBarText", "بدون مسافات، 3 أحرف على الأقل"
    Set c = AddLabel("lblUsername", "اسم المستخدم *", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "Username", 0)
    Set c = AddCombo("RoleID", "RoleID", 12134, 2268, 2948, 425, "SELECT r.RoleID, r.RoleName FROM [@Roles] AS r ORDER BY r.RoleID", 2, "0;2268")
    Set c = AddLabel("lblRoleID", "الدور *", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "RoleID", 0)
    Set c = AddText("JobTitle", "JobTitle", 7201, 2835, 2948, 425)
    Set c = AddLabel("lblJobTitle", "المسمى الوظيفي", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "JobTitle", 0)
    Set c = AddText("Mobile", "Mobile", 12134, 2835, 2948, 425)
    Set c = AddLabel("lblMobile", "الجوال", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "Mobile", 0)
    Set c = AddText("MaxDiscountPercent", "MaxDiscountPercent", 7201, 3402, 2948, 425)
    SetCtlProp c, "Format", "0.00%"
    SetCtlProp c, "ControlTipText", "أقصى خصم بدون موافقة (مثال 5%)"
    SetCtlProp c, "StatusBarText", "أقصى خصم بدون موافقة (مثال 5%)"
    Set c = AddLabel("lblMaxDiscountPercent", "أقصى نسبة خصم", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "MaxDiscountPercent", 0)
    Set c = AddCheck("IsActive", "IsActive", 12134, 3487)
    Set c = AddLabel("lblIsActive", "نشط", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddCombo("CashBoxID", "CashBoxID", 7201, 3969, 2948, 425, "SELECT b.CashBoxID, b.BoxName FROM [@CashBoxes] AS b ORDER BY b.BoxType DESC, b.BoxName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "نقدية مبيعات المستخدم وسنداته تدخل هذا الصندوق؛ فارغ = أول صندوق كاشير"
    SetCtlProp c, "StatusBarText", "نقدية مبيعات المستخدم وسنداته تدخل هذا الصندوق؛ فارغ = أول صندوق كاشير"
    Set c = AddLabel("lblCashBoxID", "صندوق النقدية", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "CashBoxID", 0)
    Set c = AddLabel("lblCashBoxNote", "المدير المسؤول عن الخزينة: اختر له الخزينة الرئيسية", 10376, 3969, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddCombo("WarehouseID", "WarehouseID", 7201, 4536, 2948, 425, "SELECT w.WarehouseID, w.WarehouseName FROM [@Warehouses] AS w WHERE w.IsActive <> 0 ORDER BY w.WarehouseID", 2, "0;2835")
    SetCtlProp c, "ControlTipText", "مبيعات المستخدم ومشترياته وحركاته من هذا المخزن؛ فارغ = المخزن الرئيسي"
    SetCtlProp c, "StatusBarText", "مبيعات المستخدم ومشترياته وحركاته من هذا المخزن؛ فارغ = المخزن الرئيسي"
    Set c = AddLabel("lblWarehouseID", "مخزن المستخدم", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "WarehouseID", 0)
    Set c = AddCheck("MustChangePassword", "MustChangePassword", 12134, 4621)
    Set c = AddLabel("lblMustChangePassword", "يجب تغيير كلمة المرور", 10376, 4536, 1701, 425, 10, False, CLR_MUTED, "MustChangePassword", 0)
    Set c = AddText("LastLoginAt", "LastLoginAt", 7201, 5103, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblLastLoginAt", "آخر دخول", 5443, 5103, 1701, 425, 10, False, CLR_MUTED, "LastLoginAt", 0)
    Set c = AddText("FailedLoginCount", "FailedLoginCount", 12134, 5103, 2948, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblFailedLoginCount", "محاولات الدخول الفاشلة", 10376, 5103, 1701, 425, 10, False, CLR_MUTED, "FailedLoginCount", 0)
    Set c = AddText("LockedUntil", "LockedUntil", 7201, 5670, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblLockedUntil", "مقفل حتى", 5443, 5670, 1701, 425, 10, False, CLR_MUTED, "LockedUntil", 0)
    Set c = AddLabel("lblPasswordState", " ", 10376, 5670, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("Notes", "Notes", 7201, 6237, 7881, 907)
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 6237, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 7399, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSetPassword_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmChangePassword"", 10, Me!EmployeeID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnlock_Click()" & vbCrLf
    s = s & "    UnlockUser Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRoles_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmRoles"", 10" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUserScreens_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmUserScreens"", 10" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAuditLog_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAuditLog"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmUsers", s
    Exit Sub
EH:
    AbortForm "frmUsers", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCostCenters()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCostCenters", "مراكز التكلفة", "SELECT * FROM CostCenters", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=CostCenters|PK=CostCenterID|LIST=SELECT t.CostCenterID, t.CenterCode AS [الرمز], t.CenterName AS [المركز], IIf(t.IsDefault, 'افتراضي', '') AS [الحالة] FROM [@CostCenters] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.CenterCode|SEARCH=t.CenterCode,t.CenterName,t.CenterNameEn|ACTIVE=t.IsActive|UNIQUE=CenterCode,CenterName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "مراكز التكلفة", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الفروع والأقسام: تُوزَّع عليها الإيرادات والمصروفات", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 4, "0;1021;2835;907", True)
    c.AfterUpdate = EP
    Set c = AddText("CenterCode", "CenterCode", 7201, 1701, 2948, 425)
    Set c = AddLabel("lblCenterCode", "رمز المركز *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "CenterCode", 0)
    Set c = AddText("CenterName", "CenterName", 12134, 1701, 2948, 425)
    Set c = AddLabel("lblCenterName", "اسم المركز *", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "CenterName", 0)
    Set c = AddText("CenterNameEn", "CenterNameEn", 7201, 2268, 2948, 425)
    Set c = AddLabel("lblCenterNameEn", "الاسم بالإنجليزية", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "CenterNameEn", 0)
    Set c = AddCheck("IsDefault", "IsDefault", 12134, 2353)
    SetCtlProp c, "ControlTipText", "لمن لا مركز له من المستخدمين"
    SetCtlProp c, "StatusBarText", "لمن لا مركز له من المستخدمين"
    Set c = AddLabel("lblIsDefault", "المركز الافتراضي", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "IsDefault", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 2920)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblCenterNote", "مركز الموظف من شاشة رواتب الموظفين؛ المستندات القديمة «غير موزعة»", 10376, 2835, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("Notes", "Notes", 7201, 3402, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 4082, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCostCenters", s
    Exit Sub
EH:
    AbortForm "frmCostCenters", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmEmployeePay()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmEmployeePay", "رواتب الموظفين", "SELECT * FROM Employees", 15309, 8222, True, False, True, _
              "KIND=LIST|TABLE=Employees|PK=EmployeeID|LIST=SELECT t.EmployeeID, t.EmployeeName AS [الموظف], IIf(t.OnPayroll, 'نعم', '') AS [في المسير], t.BasicSalary AS [الأساسي] FROM Employees AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.EmployeeName|SEARCH=t.EmployeeName,t.NationalID|ACTIVE=t.IsActive"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "رواتب الموظفين", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الراتب والبدلات والتأمينات وقسط السلفة لكل موظف", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnSave", "حفظ", 227, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 1701, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPayroll", "مسير الرواتب", 3175, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnTaxBrackets", "شرائح الضريبة", 4989, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 4, "0;2608;1021;1134", True)
    c.AfterUpdate = EP
    Set c = AddText("EmployeeName", "EmployeeName", 7201, 1701, 7881, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblEmployeeName", "اسم الموظف", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "EmployeeName", 0)
    Set c = AddCheck("OnPayroll", "OnPayroll", 7201, 2353)
    Set c = AddLabel("lblOnPayroll", "في مسير الرواتب", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "OnPayroll", 0)
    Set c = AddCheck("IsSaudi", "IsSaudi", 12134, 2353)
    Set c = AddLabel("lblIsSaudi", "مواطن (التأمينات بحصتي الموظف والمنشأة)", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "IsSaudi", 0)
    Set c = AddText("BasicSalary", "BasicSalary", 7201, 2835, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblBasicSalary", "الراتب الأساسي", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "BasicSalary", 0)
    Set c = AddText("HousingAllowance", "HousingAllowance", 12134, 2835, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblHousingAllowance", "بدل السكن", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "HousingAllowance", 0)
    Set c = AddText("TransportAllowance", "TransportAllowance", 7201, 3402, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblTransportAllowance", "بدل النقل", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "TransportAllowance", 0)
    Set c = AddText("OtherAllowance", "OtherAllowance", 12134, 3402, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblOtherAllowance", "بدلات أخرى", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "OtherAllowance", 0)
    Set c = AddText("AdvanceInstallment", "AdvanceInstallment", 7201, 3969, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "0 = يُخصم كل رصيد السلف في أول مسير"
    SetCtlProp c, "StatusBarText", "0 = يُخصم كل رصيد السلف في أول مسير"
    Set c = AddLabel("lblAdvanceInstallment", "قسط السلفة الشهري", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "AdvanceInstallment", 0)
    Set c = AddText("InsuredWage", "InsuredWage", 12134, 3969, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "0 = من الراتب؛ مصر: الأجر المسجَّل في التأمينات"
    SetCtlProp c, "StatusBarText", "0 = من الراتب؛ مصر: الأجر المسجَّل في التأمينات"
    Set c = AddLabel("lblInsuredWage", "أجر الاشتراك في التأمينات", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "InsuredWage", 0)
    Set c = AddCheck("SalaryTaxExempt", "SalaryTaxExempt", 7201, 4621)
    SetCtlProp c, "ControlTipText", "مصر: لا تُحسب عليه ضريبة كسب العمل"
    SetCtlProp c, "StatusBarText", "مصر: لا تُحسب عليه ضريبة كسب العمل"
    Set c = AddLabel("lblSalaryTaxExempt", "معفى من ضريبة كسب العمل", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "SalaryTaxExempt", 0)
    Set c = AddText("HireDate", "HireDate", 12134, 4536, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblHireDate", "تاريخ التعيين", 10376, 4536, 1701, 425, 10, False, CLR_MUTED, "HireDate", 0)
    Set c = AddText("NationalID", "NationalID", 7201, 5103, 2948, 425)
    Set c = AddLabel("lblNationalID", "رقم الهوية / الإقامة", 5443, 5103, 1701, 425, 10, False, CLR_MUTED, "NationalID", 0)
    Set c = AddText("IBAN", "IBAN", 12134, 5103, 2948, 425)
    Set c = AddLabel("lblIBAN", "آيبان الموظف", 10376, 5103, 1701, 425, 10, False, CLR_MUTED, "IBAN", 0)
    Set c = AddCombo("CostCenterID", "CostCenterID", 7201, 5670, 2948, 425, "SELECT c.CostCenterID, c.CenterName FROM [@CostCenters] AS c WHERE c.IsActive <> 0 ORDER BY c.CenterCode", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "مبيعاته ومسير راتبه على هذا المركز"
    SetCtlProp c, "StatusBarText", "مبيعاته ومسير راتبه على هذا المركز"
    Set c = AddLabel("lblCostCenterID", "مركز التكلفة", 5443, 5670, 1701, 425, 10, False, CLR_MUTED, "CostCenterID", 0)
    Set c = AddLabel("lblPayNote", "التأمينات على أجر الاشتراك (0 = من الراتب): المواطن بحصتي الموظف والمنشأة، وغيره بحصة المنشأة", 10376, 5670, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 6350, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayroll_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPayroll"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTaxBrackets_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSalaryTaxBrackets""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmEmployeePay", s
    Exit Sub
EH:
    AbortForm "frmEmployeePay", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCategories()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCategories", "التصنيفات", "SELECT * FROM Categories", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=Categories|PK=CategoryID|LIST=SELECT t.CategoryID, t.CategoryName AS [التصنيف] FROM [@Categories] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.CategoryName|SEARCH=t.CategoryName,t.Description|ACTIVE=t.IsActive|UNIQUE=CategoryName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8FD), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "التصنيفات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تصنيفات المنتجات", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 2, "0;4763", True)
    c.AfterUpdate = EP
    Set c = AddText("CategoryName", "CategoryName", 7201, 1701, 7881, 425)
    Set c = AddLabel("lblCategoryName", "اسم التصنيف *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "CategoryName", 0)
    Set c = AddText("CategoryNameEn", "CategoryNameEn", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblCategoryNameEn", "الاسم بالإنجليزية", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "CategoryNameEn", 0)
    Set c = AddText("Description", "Description", 7201, 2835, 7881, 907)
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    Set c = AddLabel("lblDescription", "الوصف", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "Description", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 3969)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 3884, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddText("SortOrder", "SortOrder", 12134, 3884, 2948, 425)
    SetCtlProp c, "ControlTipText", "ترتيب الزر في شاشة اللمس (الأصغر أولًا)"
    SetCtlProp c, "StatusBarText", "ترتيب الزر في شاشة اللمس (الأصغر أولًا)"
    Set c = AddLabel("lblSortOrder", "ترتيب العرض", 10376, 3884, 1701, 425, 10, False, CLR_MUTED, "SortOrder", 0)
    Set c = AddCheck("IsAddOn", "IsAddOn", 7201, 4536)
    SetCtlProp c, "ControlTipText", "الكافيه: أصناف هذه الفئة تظهر كإضافات للمشروب (حليب، شوت إضافي...)"
    SetCtlProp c, "StatusBarText", "الكافيه: أصناف هذه الفئة تظهر كإضافات للمشروب (حليب، شوت إضافي...)"
    Set c = AddLabel("lblIsAddOn", "فئة إضافات", 5443, 4451, 1701, 425, 10, False, CLR_MUTED, "IsAddOn", 0)
    Set c = AddCombo("TileColor", "TileColor", 12134, 4451, 2948, 425, "BLUE;أزرق;GREEN;أخضر;ORANGE;برتقالي;PURPLE;بنفسجي;RED;أحمر;INDIGO;نيلي;TEAL;فيروزي;PINK;وردي;BROWN;بني;GREY;رمادي", 2, "0;3402")
    Set c = AddLabel("lblTileColor", "لون الزر", 10376, 4451, 1701, 425, 10, False, CLR_MUTED, "TileColor", 0)
    Set c = AddText("ImagePath", "ImagePath", 7201, 5018, 1644, 425)
    SetCtlProp c, "ControlTipText", "صورة الزر في شاشة اللمس"
    SetCtlProp c, "StatusBarText", "صورة الزر في شاشة اللمس"
    Set c = AddLabel("lblImagePath", "صورة التصنيف", 5443, 5018, 1701, 425, 10, False, CLR_MUTED, "ImagePath", 0)
    Set c = AddButton("btnBrowseImage", "استعراض", 8902, 5018, 1247, 425, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblStatus", " ", 5443, 5698, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBrowseImage_Click()" & vbCrLf
    s = s & "    BrowseFile Me, ""ImagePath""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCategories", s
    Exit Sub
EH:
    AbortForm "frmCategories", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmUnits()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmUnits", "وحدات القياس", "SELECT * FROM Units", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=Units|PK=UnitID|LIST=SELECT t.UnitID, t.UnitName AS [الوحدة], t.ZatcaUnitCode AS [الرمز] FROM [@Units] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.UnitName|SEARCH=t.UnitName,t.ZatcaUnitCode|ACTIVE=t.IsActive|UNIQUE=UnitName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8FD), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "وحدات القياس", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "وحدات بيع المنتجات", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 3, "0;3062;1701", True)
    c.AfterUpdate = EP
    Set c = AddText("UnitName", "UnitName", 7201, 1701, 2948, 425)
    Set c = AddLabel("lblUnitName", "اسم الوحدة *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "UnitName", 0)
    Set c = AddText("UnitNameEn", "UnitNameEn", 12134, 1701, 2948, 425)
    Set c = AddLabel("lblUnitNameEn", "الاسم بالإنجليزية", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "UnitNameEn", 0)
    Set c = AddText("ZatcaUnitCode", "ZatcaUnitCode", 7201, 2268, 2948, 425)
    SetCtlProp c, "ControlTipText", "مثال: PCE للحبة، KGM للكيلو"
    SetCtlProp c, "StatusBarText", "مثال: PCE للحبة، KGM للكيلو"
    Set c = AddLabel("lblZatcaUnitCode", "رمز الوحدة (UN/ECE)", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "ZatcaUnitCode", 0)
    Set c = AddText("EtaUnitCode", "EtaUnitCode", 12134, 2268, 2948, 425)
    SetCtlProp c, "ControlTipText", "مصر: EA للحبة، KGM للكيلو"
    SetCtlProp c, "StatusBarText", "مصر: EA للحبة، KGM للكيلو"
    Set c = AddLabel("lblEtaUnitCode", "رمز الوحدة لدى مصلحة الضرائب المصرية", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "EtaUnitCode", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 2920)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 3515, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmUnits", s
    Exit Sub
EH:
    AbortForm "frmUnits", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmProductUnits()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmProductUnits", "وحدات الأصناف", "SELECT * FROM ProductUnits", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=ProductUnits|PK=ProductUnitID|LIST=SELECT t.ProductUnitID, p.ProductName AS [الصنف], u.UnitName AS [الوحدة], t.UnitFactor AS [العدد], t.Barcode AS [باركود الوحدة] FROM (ProductUnits AS t INNER JOIN Products AS p ON t.ProductID = p.ProductID) INNER JOIN [@Units] AS u ON t.UnitID = u.UnitID WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY p.ProductName, t.UnitFactor|SEARCH=p.ProductName,p.ProductCode,t.Barcode,p.ProductNameEn|ACTIVE=t.IsActive|UNIQUE=Barcode"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8FD), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "وحدات الأصناف", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "كرتونة أو علبة لها عدد من الوحدة الصغرى للصنف، وباركود وسعر: تُباع وتُشترى بها، والمخزون بالوحدة الصغرى", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 5, "0;2155;1021;680;1474", True)
    c.AfterUpdate = EP
    Set c = AddCombo("ProductID", "ProductID", 7201, 1701, 7881, 425, "SELECT ProductID, ProductName & ' (' & ProductCode & ')' AS Item FROM Products ORDER BY ProductName", 2, "0;3969")
    Set c = AddLabel("lblProductID", "الصنف *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "ProductID", 0)
    Set c = AddCombo("UnitID", "UnitID", 7201, 2268, 2948, 425, "SELECT u.UnitID, u.UnitName FROM [@Units] AS u ORDER BY u.UnitName", 2, "0;2268")
    Set c = AddLabel("lblUnitID", "الوحدة *", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "UnitID", 0)
    Set c = AddText("UnitFactor", "UnitFactor", 12134, 2268, 2948, 425)
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "ControlTipText", "كم حبة (الوحدة الصغرى للصنف) في هذه الوحدة؛ مثال: كرتونة = 24"
    SetCtlProp c, "StatusBarText", "كم حبة (الوحدة الصغرى للصنف) في هذه الوحدة؛ مثال: كرتونة = 24"
    Set c = AddLabel("lblUnitFactor", "عدد الوحدات الصغرى فيها *", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "UnitFactor", 0)
    Set c = AddText("Barcode", "Barcode", 7201, 2835, 2948, 425)
    SetCtlProp c, "ControlTipText", "يُمسح في نقطة البيع والمشتريات فيُضاف السطر بهذه الوحدة"
    SetCtlProp c, "StatusBarText", "يُمسح في نقطة البيع والمشتريات فيُضاف السطر بهذه الوحدة"
    Set c = AddLabel("lblBarcode", "باركود الوحدة", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "Barcode", 0)
    Set c = AddText("SellingPrice", "SellingPrice", 12134, 2835, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "شامل الضريبة كسعر الصنف؛ 0 = سعر الحبة × العدد"
    SetCtlProp c, "StatusBarText", "شامل الضريبة كسعر الصنف؛ 0 = سعر الحبة × العدد"
    Set c = AddLabel("lblSellingPrice", "سعر بيع الوحدة", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "SellingPrice", 0)
    Set c = AddText("PurchasePrice", "PurchasePrice", 7201, 3402, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "بدون ضريبة؛ 0 = آخر سعر شراء للحبة × العدد"
    SetCtlProp c, "StatusBarText", "بدون ضريبة؛ 0 = آخر سعر شراء للحبة × العدد"
    Set c = AddLabel("lblPurchasePrice", "سعر شراء الوحدة", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "PurchasePrice", 0)
    Set c = AddCheck("IsActive", "IsActive", 12134, 3487)
    Set c = AddLabel("lblIsActive", "نشط", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblUnitsNote", "الرصيد والتكلفة بالوحدة الصغرى؛ الفاتورة تحفظ كمية الوحدة وسعرها وعددها", 5443, 3969, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 4649, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmProductUnits", s
    Exit Sub
EH:
    AbortForm "frmProductUnits", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPriceLists()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPriceLists", "قوائم الأسعار", "SELECT * FROM PriceLists", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=PriceLists|PK=PriceListID|LIST=SELECT t.PriceListID, t.ListName AS [القائمة], t.DiscountPercent AS [خصم القائمة] FROM [@PriceLists] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.ListName|SEARCH=t.ListName,t.ListNameEn,t.Notes|ACTIVE=t.IsActive|UNIQUE=ListName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8FD), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "قوائم الأسعار", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تجزئة / جملة / موزع: تُسند القائمة للعميل فيُباع له بأسعارها في نقطة البيع والطلبيات", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnListItems", "أسعار القائمة", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 3, "0;3062;1701", True)
    c.AfterUpdate = EP
    Set c = AddText("ListName", "ListName", 7201, 1701, 7881, 425)
    Set c = AddLabel("lblListName", "اسم القائمة *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "ListName", 0)
    Set c = AddText("ListNameEn", "ListNameEn", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblListNameEn", "الاسم بالإنجليزية", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "ListNameEn", 0)
    Set c = AddText("DiscountPercent", "DiscountPercent", 7201, 2835, 2948, 425)
    SetCtlProp c, "Format", "0.00%"
    SetCtlProp c, "ControlTipText", "للأصناف التي ليس لها سعر في القائمة: سعر البيع ناقص هذه النسبة (0 = بلا خصم)"
    SetCtlProp c, "StatusBarText", "للأصناف التي ليس لها سعر في القائمة: سعر البيع ناقص هذه النسبة (0 = بلا خصم)"
    Set c = AddLabel("lblDiscountPercent", "خصم الأصناف غير المسعّرة فيها", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "DiscountPercent", 0)
    Set c = AddCheck("IsActive", "IsActive", 12134, 2920)
    Set c = AddLabel("lblIsActive", "نشط", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddText("Notes", "Notes", 7201, 3402, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblListNote", "تُسند القائمة للعميل من شاشة العملاء؛ أسعار الأصناف من زر «أسعار القائمة»", 5443, 3969, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 4649, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnListItems_Click()" & vbCrLf
    s = s & "    OpenPriceListItems Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPriceLists", s
    Exit Sub
EH:
    AbortForm "frmPriceLists", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPromotions()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPromotions", "العروض والخصومات", "SELECT * FROM Promotions", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=Promotions|PK=PromotionID|LIST=SELECT t.PromotionID, t.PromoName AS [العرض], IIf(t.PromoType = 'BUY_GET', 'اشترِ واحصل', 'نسبة خصم') AS [نوع العرض], t.ValidTo AS [ساري حتى] FROM Promotions AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.PromoName|SEARCH=t.PromoName,t.Notes|ACTIVE=t.IsActive|UNIQUE=PromoName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8FD), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "العروض والخصومات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "خصم لصنف أو تصنيف أو لكل الأصناف، واشترِ واحصل؛ يُطبّق في نقطة البيع العرض الساري يوم البيع", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnCoupons", "الكوبونات", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 4, "0;2495;1361;1021", True)
    c.AfterUpdate = EP
    Set c = AddText("PromoName", "PromoName", 7201, 1701, 7881, 425)
    Set c = AddLabel("lblPromoName", "اسم العرض *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "PromoName", 0)
    Set c = AddCombo("PromoType", "PromoType", 7201, 2268, 2948, 425, "PERCENT;نسبة خصم;BUY_GET;اشترِ واحصل", 2, "0;2835")
    Set c = AddLabel("lblPromoType", "نوع العرض", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "PromoType", 0)
    Set c = AddText("DiscountPercent", "DiscountPercent", 12134, 2268, 2948, 425)
    SetCtlProp c, "Format", "0.00%"
    SetCtlProp c, "ControlTipText", "نسبة الخصم: من قيمة السطر بعد خصمه"
    SetCtlProp c, "StatusBarText", "نسبة الخصم: من قيمة السطر بعد خصمه"
    Set c = AddLabel("lblDiscountPercent", "نسبة الخصم", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "DiscountPercent", 0)
    Set c = AddCombo("ProductID", "ProductID", 7201, 2835, 7881, 425, "SELECT ProductID, ProductName & ' (' & ProductCode & ')' AS Item FROM Products ORDER BY ProductName", 2, "0;3969")
    SetCtlProp c, "ControlTipText", "نسبة الخصم: صنف واحد؛ فارغ مع فراغ التصنيف = كل الأصناف. اشترِ واحصل: الصنف الذي يُشترى"
    SetCtlProp c, "StatusBarText", "نسبة الخصم: صنف واحد؛ فارغ مع فراغ التصنيف = كل الأصناف. اشترِ واحصل: الصنف الذي يُشترى"
    Set c = AddLabel("lblProductID", "الصنف", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "ProductID", 0)
    Set c = AddCombo("CategoryID", "CategoryID", 7201, 3402, 2948, 425, "SELECT c.CategoryID, c.CategoryName FROM [@Categories] AS c ORDER BY c.CategoryName", 2, "0;2835")
    SetCtlProp c, "ControlTipText", "نسبة الخصم فقط: أصناف التصنيف"
    SetCtlProp c, "StatusBarText", "نسبة الخصم فقط: أصناف التصنيف"
    Set c = AddLabel("lblCategoryID", "التصنيف", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "CategoryID", 0)
    Set c = AddText("MinQty", "MinQty", 12134, 3402, 2948, 425)
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "ControlTipText", "نسبة الخصم: أقل كمية في السطر بالوحدة الصغرى؛ 0 = أي كمية"
    SetCtlProp c, "StatusBarText", "نسبة الخصم: أقل كمية في السطر بالوحدة الصغرى؛ 0 = أي كمية"
    Set c = AddLabel("lblMinQty", "أقل كمية في السطر", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "MinQty", 0)
    Set c = AddText("BuyQty", "BuyQty", 7201, 3969, 2948, 425)
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "ControlTipText", "اشترِ واحصل: كمية الشراء بالوحدة الصغرى"
    SetCtlProp c, "StatusBarText", "اشترِ واحصل: كمية الشراء بالوحدة الصغرى"
    Set c = AddLabel("lblBuyQty", "كمية الشراء", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "BuyQty", 0)
    Set c = AddText("GetQty", "GetQty", 12134, 3969, 2948, 425)
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "ControlTipText", "كمية الهدية بالوحدة الصغرى"
    SetCtlProp c, "StatusBarText", "كمية الهدية بالوحدة الصغرى"
    Set c = AddLabel("lblGetQty", "كمية الهدية", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "GetQty", 0)
    Set c = AddCombo("GetProductID", "GetProductID", 7201, 4536, 7881, 425, "SELECT ProductID, ProductName & ' (' & ProductCode & ')' AS Item FROM Products ORDER BY ProductName", 2, "0;3969")
    SetCtlProp c, "ControlTipText", "فارغ = الهدية من الصنف نفسه"
    SetCtlProp c, "StatusBarText", "فارغ = الهدية من الصنف نفسه"
    Set c = AddLabel("lblGetProductID", "صنف الهدية", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "GetProductID", 0)
    Set c = AddText("GetPercent", "GetPercent", 7201, 5103, 2948, 425)
    SetCtlProp c, "Format", "0.00%"
    SetCtlProp c, "ControlTipText", "خصم الهدية: 100% = مجانًا"
    SetCtlProp c, "StatusBarText", "خصم الهدية: 100% = مجانًا"
    Set c = AddLabel("lblGetPercent", "خصم الهدية", 5443, 5103, 1701, 425, 10, False, CLR_MUTED, "GetPercent", 0)
    Set c = AddText("ValidFrom", "ValidFrom", 12134, 5103, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "ControlTipText", "فارغ = من الآن"
    SetCtlProp c, "StatusBarText", "فارغ = من الآن"
    Set c = AddLabel("lblValidFrom", "ساري من", 10376, 5103, 1701, 425, 10, False, CLR_MUTED, "ValidFrom", 0)
    Set c = AddText("ValidTo", "ValidTo", 7201, 5670, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "ControlTipText", "فارغ = بلا نهاية"
    SetCtlProp c, "StatusBarText", "فارغ = بلا نهاية"
    Set c = AddLabel("lblValidTo", "ساري حتى", 5443, 5670, 1701, 425, 10, False, CLR_MUTED, "ValidTo", 0)
    Set c = AddCheck("IsActive", "IsActive", 12134, 5755)
    Set c = AddLabel("lblIsActive", "نشط", 10376, 5670, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddText("Notes", "Notes", 7201, 6237, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 6237, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblPromoNote", "لكل سطر عرض واحد: الأكبر خصمًا؛ خصم العرض لا يُحسب من حد خصم الكاشير", 5443, 6804, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 7484, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCoupons_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCoupons""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPromotions", s
    Exit Sub
EH:
    AbortForm "frmPromotions", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCoupons()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCoupons", "كوبونات الخصم", "SELECT * FROM Coupons", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=Coupons|PK=CouponID|LIST=SELECT t.CouponID, t.CouponCode AS [الكود], t.CouponName AS [وصف الكوبون], t.ValidTo AS [ساري حتى] FROM Coupons AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.CouponCode|SEARCH=t.CouponCode,t.CouponName,t.Notes|ACTIVE=t.IsActive|UNIQUE=CouponCode"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8FD), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "كوبونات الخصم", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "كود يكتبه الكاشير فيُخصم من الفاتورة نسبة أو مبلغ، بحد أدنى وعدد مرات وفترة سريان", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 4, "0;1361;2495;1021", True)
    c.AfterUpdate = EP
    Set c = AddText("CouponCode", "CouponCode", 7201, 1701, 2948, 425)
    Set c = AddLabel("lblCouponCode", "كود الكوبون *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "CouponCode", 0)
    Set c = AddText("CouponName", "CouponName", 12134, 1701, 2948, 425)
    Set c = AddLabel("lblCouponName", "وصف الكوبون", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "CouponName", 0)
    Set c = AddText("DiscountPercent", "DiscountPercent", 7201, 2268, 2948, 425)
    SetCtlProp c, "Format", "0.00%"
    SetCtlProp c, "ControlTipText", "نسبة من الفاتورة بعد خصومات الأسطر والعروض"
    SetCtlProp c, "StatusBarText", "نسبة من الفاتورة بعد خصومات الأسطر والعروض"
    Set c = AddLabel("lblDiscountPercent", "نسبة الخصم", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "DiscountPercent", 0)
    Set c = AddText("DiscountAmount", "DiscountAmount", 12134, 2268, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "أو مبلغ ثابت (لا يزيد على الفاتورة)"
    SetCtlProp c, "StatusBarText", "أو مبلغ ثابت (لا يزيد على الفاتورة)"
    Set c = AddLabel("lblDiscountAmount", "مبلغ الخصم", 10376, 2268, 1701, 425, 10, False, CLR_MUTED, "DiscountAmount", 0)
    Set c = AddText("MinInvoice", "MinInvoice", 7201, 2835, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "0 = أي فاتورة"
    SetCtlProp c, "StatusBarText", "0 = أي فاتورة"
    Set c = AddLabel("lblMinInvoice", "أقل قيمة للفاتورة", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "MinInvoice", 0)
    Set c = AddText("MaxUses", "MaxUses", 12134, 2835, 2948, 425)
    SetCtlProp c, "ControlTipText", "0 = بلا حد"
    SetCtlProp c, "StatusBarText", "0 = بلا حد"
    Set c = AddLabel("lblMaxUses", "عدد مرات الاستعمال", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "MaxUses", 0)
    Set c = AddText("ValidFrom", "ValidFrom", 7201, 3402, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "ControlTipText", "فارغ = من الآن"
    SetCtlProp c, "StatusBarText", "فارغ = من الآن"
    Set c = AddLabel("lblValidFrom", "ساري من", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "ValidFrom", 0)
    Set c = AddText("ValidTo", "ValidTo", 12134, 3402, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "ControlTipText", "فارغ = بلا نهاية"
    SetCtlProp c, "StatusBarText", "فارغ = بلا نهاية"
    Set c = AddLabel("lblValidTo", "ساري حتى", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "ValidTo", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 4054)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddText("Notes", "Notes", 7201, 4536, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblCouponNote", "خصم الكوبون لا يُحسب من حد خصم الكاشير؛ كل فاتورة به تُحسب مرة", 5443, 5103, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 5783, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCoupons", s
    Exit Sub
EH:
    AbortForm "frmCoupons", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSalaryTaxBrackets()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSalaryTaxBrackets", "شرائح ضريبة كسب العمل", "SELECT * FROM SalaryTaxBrackets", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=SalaryTaxBrackets|PK=BracketID|LIST=SELECT t.BracketID, IIf(t.UpTo = 0, 'بلا حد', Format(t.UpTo, '#,##0')) AS [حتى دخل سنوي], Format(t.TaxRate, '0.0%') AS [نسبة الضريبة], t.FlatAbove AS [يُلغى ما قبلها فوق] FROM SalaryTaxBrackets AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.TaxRate, t.UpTo|SEARCH=t.Notes|UNIQUE=UpTo"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "شرائح ضريبة كسب العمل", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "شرائح الضريبة على المرتبات في مصر: الدخل السنوي بعد التأمينات والإعفاء الشخصي يُقسَّم عليها بالترتيب", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddList("lstItems", 227, 2551, 4990, 5387, 4, "0;1474;1134;1474", True)
    c.AfterUpdate = EP
    Set c = AddText("UpTo", "UpTo", 7201, 1701, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "0 = بلا حد أعلى (الشريحة الأخيرة)"
    SetCtlProp c, "StatusBarText", "0 = بلا حد أعلى (الشريحة الأخيرة)"
    Set c = AddLabel("lblUpTo", "حتى دخل سنوي", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "UpTo", 0)
    Set c = AddText("TaxRate", "TaxRate", 12134, 1701, 2948, 425)
    SetCtlProp c, "Format", "0.00%"
    Set c = AddLabel("lblTaxRate", "نسبة الضريبة", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "TaxRate", 0)
    Set c = AddText("FlatAbove", "FlatAbove", 7201, 2268, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "إذا زاد الدخل السنوي عليه حُسبت الضريبة من أول جنيه بنسبة هذه الشريحة؛ 0 = لا"
    SetCtlProp c, "StatusBarText", "إذا زاد الدخل السنوي عليه حُسبت الضريبة من أول جنيه بنسبة هذه الشريحة؛ 0 = لا"
    Set c = AddLabel("lblFlatAbove", "يُلغى ما قبلها إذا زاد الدخل على", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "FlatAbove", 0)
    Set c = AddText("Notes", "Notes", 7201, 2835, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblTaxNote", "مصر فقط: الدخل السنوي = (صافي الراتب الخاضع بعد التأمينات × 12) - الإعفاء الشخصي، مقربًا لأدنى 10", 5443, 3402, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 4082, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSalaryTaxBrackets", s
    Exit Sub
EH:
    AbortForm "frmSalaryTaxBrackets", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPriceListItems()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPriceListItems", "أسعار قوائم الأسعار", "SELECT * FROM PriceListItems", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=PriceListItems|PK=PriceListItemID|LIST=SELECT t.PriceListItemID, l.ListName AS [القائمة], p.ProductName AS [الصنف], u.UnitName AS [وحدة السعر], t.UnitPrice AS [سعر القائمة] FROM ((PriceListItems AS t INNER JOIN [@PriceLists] AS l ON t.PriceListID = l.PriceListID) INNER JOIN Products AS p ON t.ProductID = p.ProductID) LEFT JOIN [@Units] AS u ON t.UnitID = u.UnitID WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY l.ListName, p.ProductName, t.ValidFrom|SEARCH=l.ListName,p.ProductName,p.ProductCode,p.Barcode,p.ProductNameEn"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8FD), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "أسعار قوائم الأسعار", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "سعر الصنف في القائمة لكل وحدة، بتاريخ سريان؛ بين الأسعار السارية يُؤخذ الذي بدأ آخرًا", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddList("lstItems", 227, 2551, 4990, 5387, 5, "0;1247;1928;794;794", True)
    c.AfterUpdate = EP
    Set c = AddCombo("PriceListID", "PriceListID", 7201, 1701, 7881, 425, "SELECT l.PriceListID, l.ListName FROM [@PriceLists] AS l WHERE l.IsActive <> 0 ORDER BY l.ListName", 2, "0;3402")
    Set c = AddLabel("lblPriceListID", "قائمة الأسعار *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "PriceListID", 0)
    Set c = AddCombo("ProductID", "ProductID", 7201, 2268, 7881, 425, "SELECT ProductID, ProductName & ' (' & ProductCode & ')' AS Item FROM Products ORDER BY ProductName", 2, "0;3969")
    Set c = AddLabel("lblProductID", "الصنف *", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "ProductID", 0)
    Set c = AddCombo("UnitID", "UnitID", 7201, 2835, 2948, 425, "SELECT u.UnitID, u.UnitName FROM [@Units] AS u ORDER BY u.UnitName", 2, "0;2268")
    SetCtlProp c, "ControlTipText", "فارغ = الوحدة الصغرى؛ أو كرتونة من وحدات الصنف"
    SetCtlProp c, "StatusBarText", "فارغ = الوحدة الصغرى؛ أو كرتونة من وحدات الصنف"
    Set c = AddLabel("lblUnitID", "الوحدة", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "UnitID", 0)
    Set c = AddText("UnitPrice", "UnitPrice", 12134, 2835, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "شامل الضريبة كسعر الصنف"
    SetCtlProp c, "StatusBarText", "شامل الضريبة كسعر الصنف"
    Set c = AddLabel("lblUnitPrice", "السعر في القائمة", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "UnitPrice", 0)
    Set c = AddText("ValidFrom", "ValidFrom", 7201, 3402, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "ControlTipText", "فارغ = من البداية"
    SetCtlProp c, "StatusBarText", "فارغ = من البداية"
    Set c = AddLabel("lblValidFrom", "ساري من", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "ValidFrom", 0)
    Set c = AddText("ValidTo", "ValidTo", 12134, 3402, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    SetCtlProp c, "ControlTipText", "فارغ = بلا نهاية"
    SetCtlProp c, "StatusBarText", "فارغ = بلا نهاية"
    Set c = AddLabel("lblValidTo", "ساري حتى", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "ValidTo", 0)
    Set c = AddLabel("lblItemsNote", "سعر الحبة في القائمة يجعل سعر الكرتونة = سعرها × العدد، ما لم يكن للكرتونة سعر فيها", 5443, 3969, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 4649, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPriceListItems", s
    Exit Sub
EH:
    AbortForm "frmPriceListItems", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmExpenseTypes()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmExpenseTypes", "أنواع المصروفات", "SELECT * FROM ExpenseTypes", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=ExpenseTypes|PK=ExpenseTypeID|LIST=SELECT t.ExpenseTypeID, t.ExpenseTypeName AS [النوع] FROM [@ExpenseTypes] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.ExpenseTypeName|SEARCH=t.ExpenseTypeName|ACTIVE=t.IsActive|UNIQUE=ExpenseTypeName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8C7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "أنواع المصروفات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "قائمة أنواع المصروفات", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 2, "0;4763", True)
    c.AfterUpdate = EP
    Set c = AddText("ExpenseTypeName", "ExpenseTypeName", 7201, 1701, 7881, 425)
    Set c = AddLabel("lblExpenseTypeName", "نوع المصروف *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "ExpenseTypeName", 0)
    Set c = AddText("ExpenseTypeNameEn", "ExpenseTypeNameEn", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblExpenseTypeNameEn", "الاسم بالإنجليزية", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "ExpenseTypeNameEn", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 2920)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 3515, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmExpenseTypes", s
    Exit Sub
EH:
    AbortForm "frmExpenseTypes", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCashBoxes()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCashBoxes", "الصناديق", "SELECT * FROM CashBoxes", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=CashBoxes|PK=CashBoxID|LIST=SELECT t.CashBoxID, t.BoxName AS [الصندوق], IIf(t.BoxType = 'MAIN', 'خزينة', IIf(t.BoxType = 'CUSTODY', 'عهدة', 'كاشير')) AS [النوع] FROM [@CashBoxes] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.BoxType DESC, t.BoxName|SEARCH=t.BoxName,t.BoxNameEn,t.Notes|ACTIVE=t.IsActive|UNIQUE=BoxName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الصناديق", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الخزينة الرئيسية وصناديق الكاشير", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnTreasury", "الخزينة", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnBoxUsers", "أمناء الصناديق", 7937, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 3, "0;3175;1588", True)
    c.AfterUpdate = EP
    Set c = AddText("BoxName", "BoxName", 7201, 1701, 7881, 425)
    Set c = AddLabel("lblBoxName", "اسم الصندوق *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "BoxName", 0)
    Set c = AddText("BoxNameEn", "BoxNameEn", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblBoxNameEn", "الاسم بالإنجليزية", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "BoxNameEn", 0)
    Set c = AddCombo("BoxType", "BoxType", 7201, 2835, 2948, 425, "MAIN;خزينة رئيسية;CASHIER;صندوق كاشير;CUSTODY;عهدة مندوب", 2, "0;2835")
    Set c = AddLabel("lblBoxType", "النوع", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "BoxType", 0)
    Set c = AddCheck("IsActive", "IsActive", 12134, 2920)
    Set c = AddLabel("lblIsActive", "نشط", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddCombo("SalesRepID", "SalesRepID", 7201, 3402, 2948, 425, "SELECT s.SalesRepID, s.RepName FROM [@SalesReps] AS s WHERE s.IsActive <> 0 ORDER BY s.RepName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "لصندوق عهدة المندوب: مستخدم المندوب أمين عليه"
    SetCtlProp c, "StatusBarText", "لصندوق عهدة المندوب: مستخدم المندوب أمين عليه"
    Set c = AddLabel("lblSalesRepID", "المندوب صاحب العهدة", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "SalesRepID", 0)
    Set c = AddCheck("ConfirmReceipt", "ConfirmReceipt", 12134, 3487)
    SetCtlProp c, "ControlTipText", "التحويل إليه يبقى بالطريق حتى يستلمه أمينه"
    SetCtlProp c, "StatusBarText", "التحويل إليه يبقى بالطريق حتى يستلمه أمينه"
    Set c = AddLabel("lblConfirmReceipt", "التحويل إليه يحتاج تأكيد الاستلام", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "ConfirmReceipt", 0)
    Set c = AddText("OpeningBalance", "OpeningBalance", 7201, 3969, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "النقدية الموجودة في الصندوق عند بدء استخدام البرنامج"
    SetCtlProp c, "StatusBarText", "النقدية الموجودة في الصندوق عند بدء استخدام البرنامج"
    Set c = AddLabel("lblOpeningBalance", "الرصيد الافتتاحي", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "OpeningBalance", 0)
    Set c = AddText("OpeningDate", "OpeningDate", 12134, 3969, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblOpeningDate", "تاريخ الرصيد الافتتاحي", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "OpeningDate", 0)
    Set c = AddLabel("lblBoxNote", "الرصيد لا يُكتب يدويًا: يُحسب من المبيعات والسندات والمصروفات", 5443, 4536, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddText("Notes", "Notes", 7201, 5103, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 5103, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 5783, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTreasury_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmTreasury""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBoxUsers_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCashBoxUsers""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCashBoxes", s
    Exit Sub
EH:
    AbortForm "frmCashBoxes", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCashBoxUsers()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCashBoxUsers", "أمناء الصناديق", "SELECT * FROM CashBoxUsers", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=CashBoxUsers|PK=CashBoxUserID|LIST=SELECT t.CashBoxUserID, b.BoxName AS [الصندوق], e.EmployeeName AS [أمين الصندوق] FROM (CashBoxUsers AS t INNER JOIN [@CashBoxes] AS b ON t.CashBoxID = b.CashBoxID) INNER JOIN Employees AS e ON t.EmployeeID = e.EmployeeID WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY b.BoxName, e.EmployeeName|SEARCH=b.BoxName,e.EmployeeName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "أمناء الصناديق", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "من يصرف من كل صندوق ويصفّيه ويستلم التحويلات إليه", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnBoxes", "الصناديق", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddList("lstItems", 227, 2551, 4990, 5387, 3, "0;2608;2608", True)
    c.AfterUpdate = EP
    Set c = AddCombo("CashBoxID", "CashBoxID", 7201, 1701, 2948, 425, "SELECT b.CashBoxID, b.BoxName FROM [@CashBoxes] AS b ORDER BY b.BoxType DESC, b.BoxName", 2, "0;3402")
    Set c = AddLabel("lblCashBoxID", "الصندوق *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "CashBoxID", 0)
    Set c = AddCombo("EmployeeID", "EmployeeID", 12134, 1701, 2948, 425, "SELECT EmployeeID, EmployeeName FROM Employees WHERE IsActive <> 0 ORDER BY EmployeeName", 2, "0;3402")
    Set c = AddLabel("lblEmployeeID", "المستخدم *", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "EmployeeID", 0)
    Set c = AddLabel("lblBoxUsersNote", "صندوق بلا أمناء يصرف منه كل من له صلاحية الخزينة. وصلاحية «الصرف من كل الصناديق» تتجاوز الأمناء", 5443, 2268, 9639, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 2948, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBoxes_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCashBoxes""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCashBoxUsers", s
    Exit Sub
EH:
    AbortForm "frmCashBoxUsers", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmWarehouses()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmWarehouses", "المخازن", "SELECT * FROM Warehouses", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=Warehouses|PK=WarehouseID|LIST=SELECT t.WarehouseID, t.WarehouseCode AS [كود المخزن], t.WarehouseName AS [المخزن], IIf(t.WarehouseType = 'MAIN', 'رئيسي', IIf(t.WarehouseType = 'BRANCH', 'فرع', IIf(t.WarehouseType = 'VAN', 'سيارة مندوب', 'تحت التشغيل'))) AS [نوع المخزن] FROM [@Warehouses] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.WarehouseID|SEARCH=t.WarehouseCode,t.WarehouseName,t.WarehouseNameEn,t.Notes|ACTIVE=t.IsActive|UNIQUE=WarehouseName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7B8), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المخازن", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "المخزن الرئيسي والفروع وسيارات المندوبين وتحت التشغيل", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnInventory", "المخزون", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStockReport", "أرصدة المخازن", 7937, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnTransfers", "التحويل بين المخازن", 9751, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStockDocs", "سندات الصرف والاستلام", 11565, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 4, "0;1247;2381;1361", True)
    c.AfterUpdate = EP
    Set c = AddText("WarehouseCode", "WarehouseCode", 7201, 1701, 2948, 425)
    Set c = AddLabel("lblWarehouseCode", "كود المخزن", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "WarehouseCode", 0)
    Set c = AddCombo("WarehouseType", "WarehouseType", 12134, 1701, 2948, 425, "MAIN;مخزن رئيسي;BRANCH;مخزن فرع;VAN;سيارة مندوب;WIP;تحت التشغيل", 2, "0;2835")
    Set c = AddLabel("lblWarehouseType", "النوع", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "WarehouseType", 0)
    Set c = AddText("WarehouseName", "WarehouseName", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblWarehouseName", "اسم المخزن *", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "WarehouseName", 0)
    Set c = AddText("WarehouseNameEn", "WarehouseNameEn", 7201, 2835, 7881, 425)
    Set c = AddLabel("lblWarehouseNameEn", "الاسم بالإنجليزية", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "WarehouseNameEn", 0)
    Set c = AddCombo("KeeperID", "KeeperID", 7201, 3402, 2948, 425, "SELECT EmployeeID, EmployeeName FROM Employees WHERE IsActive <> 0 ORDER BY EmployeeName", 2, "0;3402")
    Set c = AddLabel("lblKeeperID", "أمين المخزن", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "KeeperID", 0)
    Set c = AddCombo("CostCenterID", "CostCenterID", 12134, 3402, 2948, 425, "SELECT c.CostCenterID, c.CenterName FROM [@CostCenters] AS c WHERE c.IsActive <> 0 ORDER BY c.CenterCode", 2, "0;3402")
    Set c = AddLabel("lblCostCenterID", "مركز التكلفة", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "CostCenterID", 0)
    Set c = AddCombo("SalesRepID", "SalesRepID", 7201, 3969, 2948, 425, "SELECT s.SalesRepID, s.RepName FROM [@SalesReps] AS s WHERE s.IsActive <> 0 ORDER BY s.RepName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "لمخزن سيارة المندوب"
    SetCtlProp c, "StatusBarText", "لمخزن سيارة المندوب"
    Set c = AddLabel("lblSalesRepID", "المندوب (سيارة)", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "SalesRepID", 0)
    Set c = AddCheck("ConfirmReceipt", "ConfirmReceipt", 12134, 4054)
    SetCtlProp c, "ControlTipText", "التحويل إليه يبقى بالطريق حتى يستلمه أمينه"
    SetCtlProp c, "StatusBarText", "التحويل إليه يبقى بالطريق حتى يستلمه أمينه"
    Set c = AddLabel("lblConfirmReceipt", "التحويل إليه يحتاج تأكيد الاستلام", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "ConfirmReceipt", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 4621)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblWarehouseNote", "رصيد الصنف في المخزن يُحسب من حركاته فيه. المستخدم يبيع ويشتري من مخزنه في شاشة المستخدمين، وبدونه من المخزن الرئيسي", 10376, 4536, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("Notes", "Notes", 7201, 5103, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 5103, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 5783, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnInventory_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmInventory""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""STOCK_WAREHOUSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTransfers_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmStockTransfer""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockDocs_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmStockDocument""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmWarehouses", s
    Exit Sub
EH:
    AbortForm "frmWarehouses", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmStockParties()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmStockParties", "جهات الصرف والاستلام المخزني", "SELECT * FROM StockParties", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=StockParties|PK=StockPartyID|LIST=SELECT t.StockPartyID, t.PartyCode AS [كود الجهة], t.PartyName AS [الجهة], IIf(t.PartyType = 'DEPARTMENT', 'قسم', IIf(t.PartyType = 'PRODUCTION', 'صالة إنتاج', IIf(t.PartyType = 'WASTE', 'هالك', 'أخرى'))) AS [نوع الجهة] FROM [@StockParties] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.PartyName|SEARCH=t.PartyCode,t.PartyName,t.PartyNameEn,t.Notes|ACTIVE=t.IsActive|UNIQUE=PartyName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7B8), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "جهات الصرف والاستلام المخزني", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الأقسام وصالات الإنتاج والهالك: يُصرف لها من المخزون أو يُستلم منها، ولكل جهة حسابها", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnStockDocs", "سندات الصرف والاستلام", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 4, "0;1247;2381;1361", True)
    c.AfterUpdate = EP
    Set c = AddText("PartyCode", "PartyCode", 7201, 1701, 2948, 425)
    Set c = AddLabel("lblPartyCode", "كود الجهة", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "PartyCode", 0)
    Set c = AddCombo("PartyType", "PartyType", 12134, 1701, 2948, 425, "DEPARTMENT;قسم;PRODUCTION;صالة إنتاج;WASTE;هالك;OTHER;أخرى", 2, "0;2835")
    Set c = AddLabel("lblPartyType", "النوع", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "PartyType", 0)
    Set c = AddText("PartyName", "PartyName", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblPartyName", "اسم الجهة *", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "PartyName", 0)
    Set c = AddText("PartyNameEn", "PartyNameEn", 7201, 2835, 7881, 425)
    Set c = AddLabel("lblPartyNameEn", "الاسم بالإنجليزية", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "PartyNameEn", 0)
    Set c = AddCombo("AccountCode", "AccountCode", 7201, 3402, 2948, 425, "SELECT a.AccountCode, a.AccountCode & '  ' & a.AccountName AS Account FROM [@Accounts] AS a WHERE a.IsPosting <> 0 AND a.IsActive <> 0 AND (a.AccountType = 'EXPENSE' OR a.AccountCode = 1420) ORDER BY a.TreeKey", 2, "0;3969")
    SetCtlProp c, "ControlTipText", "فارغ = حساب النوع: القسم 5640، الصالة 1420، الهالك 5250، أخرى 5900"
    SetCtlProp c, "StatusBarText", "فارغ = حساب النوع: القسم 5640، الصالة 1420، الهالك 5250، أخرى 5900"
    Set c = AddLabel("lblAccountCode", "الحساب (فارغ = حساب النوع)", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "AccountCode", 0)
    Set c = AddCombo("CostCenterID", "CostCenterID", 12134, 3402, 2948, 425, "SELECT c.CostCenterID, c.CenterName FROM [@CostCenters] AS c WHERE c.IsActive <> 0 ORDER BY c.CenterCode", 2, "0;3402")
    Set c = AddLabel("lblCostCenterID", "مركز التكلفة", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "CostCenterID", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 4054)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblPartyNote", "الصرف لجهة يحمّل حسابها بتكلفة الأصناف، والاستلام منها يعيدها للمخزون. العملاء والموردون لهم أذونات التسليم والاستلام مع الفواتير", 10376, 3969, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("Notes", "Notes", 7201, 4536, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 5216, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockDocs_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmStockDocument""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmStockParties", s
    Exit Sub
EH:
    AbortForm "frmStockParties", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmBanks()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmBanks", "البنوك", "SELECT * FROM Banks", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=Banks|PK=BankID|LIST=SELECT t.BankID, t.BankName AS [البنك], t.AccountNo AS [رقم الحساب] FROM [@Banks] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.BankName|SEARCH=t.BankName,t.BankNameEn,t.AccountNo,t.IBAN|ACTIVE=t.IsActive|UNIQUE=BankName"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "البنوك", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الحسابات البنكية للمحل وأرصدتها", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnBankTx", "الحركات البنكية", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnRecon", "التسوية البنكية", 7937, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStatement", "كشف حساب", 9751, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCheques", "الشيكات", 11565, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 3, "0;2948;1814", True)
    c.AfterUpdate = EP
    Set c = AddText("BankName", "BankName", 7201, 1701, 7881, 425)
    Set c = AddLabel("lblBankName", "اسم البنك / الحساب *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "BankName", 0)
    Set c = AddText("BankNameEn", "BankNameEn", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblBankNameEn", "الاسم بالإنجليزية", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "BankNameEn", 0)
    Set c = AddText("AccountNo", "AccountNo", 7201, 2835, 2948, 425)
    Set c = AddLabel("lblAccountNo", "رقم الحساب", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "AccountNo", 0)
    Set c = AddText("IBAN", "IBAN", 12134, 2835, 2948, 425)
    Set c = AddLabel("lblIBAN", "الآيبان", 10376, 2835, 1701, 425, 10, False, CLR_MUTED, "IBAN", 0)
    Set c = AddText("OpeningBalance", "OpeningBalance", 7201, 3402, 2948, 425)
    SetCtlProp c, "Format", "#,##0.00"
    SetCtlProp c, "ControlTipText", "رصيد الحساب في البنك عند بدء استخدام البرنامج"
    SetCtlProp c, "StatusBarText", "رصيد الحساب في البنك عند بدء استخدام البرنامج"
    Set c = AddLabel("lblOpeningBalance", "الرصيد الافتتاحي", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "OpeningBalance", 0)
    Set c = AddText("OpeningDate", "OpeningDate", 12134, 3402, 2948, 425)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblOpeningDate", "تاريخ الرصيد الافتتاحي", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "OpeningDate", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 4054)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddLabel("lblBankNote", "حساب البنك في الدليل = 120000 + رقمه، والرصيد من القيود", 10376, 3969, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("Notes", "Notes", 7201, 4536, 7881, 425)
    Set c = AddLabel("lblNotes", "ملاحظات", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "Notes", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 5216, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBankTx_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmBankTx"", 0, Me!BankID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRecon_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmBankRecon"", 0, Me!BankID" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStatement_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmLedger"", 0, 120000 + Nz(Me!BankID, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCheques_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCheques"", 0, ""IN""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmBanks", s
    Exit Sub
EH:
    AbortForm "frmBanks", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmAccounts()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmAccounts", "دليل الحسابات", "SELECT * FROM Accounts", 15309, 8222, True, True, True, _
              "KIND=LIST|TABLE=Accounts|PK=AccountCode|LIST=SELECT t.AccountCode, t.AccountCode AS [الرقم], Space((t.AccountLevel - 1) * 3) & t.AccountName AS [الحساب], IIf(t.IsPosting, 'فرعي', 'رئيسي') AS [النوع] FROM [@Accounts] AS t WHERE ({ACTIVE}) AND ({SEARCH}) ORDER BY t.TreeKey|SEARCH=t.AccountName,t.AccountNameEn|ACTIVE=t.IsActive|UNIQUE=AccountCode"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "دليل الحسابات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "شجرة الحسابات: الحسابات الرئيسية والفرعية", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnNew", "جديد", 227, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ", 1701, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 3175, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 4649, 1021, 1361, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnJournal", "قيود اليومية", 6123, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStatement", "كشف حساب", 7937, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnManual", "قيد يدوي", 9751, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCenters", "مراكز التكلفة", 11565, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSearch", "بحث (F3)", 227, 1701, 3118, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCount", " ", 3402, 1701, 1815, 284, 9, False, CLR_MUTED, "", 3)
    Set c = AddText("txtSearch", "", 227, 1985, 4990, 454)
    c.OnChange = EP
    Set c = AddCheck("chkShowInactive", "", 227, 2579)
    SetCtlProp c, "DefaultValue", "False"
    c.AfterUpdate = EP
    Set c = AddLabel("lblShowInactive", "إظهار غير النشط", 567, 2551, 2835, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstItems", 227, 3005, 4990, 4933, 4, "0;1021;3062;680", True)
    c.AfterUpdate = EP
    Set c = AddText("AccountCode", "AccountCode", 7201, 1701, 2948, 425)
    SetCtlProp c, "ControlTipText", "رقم جديد لا يتكرر؛ لا يتغير بعد الحفظ"
    SetCtlProp c, "StatusBarText", "رقم جديد لا يتكرر؛ لا يتغير بعد الحفظ"
    Set c = AddLabel("lblAccountCode", "رقم الحساب *", 5443, 1701, 1701, 425, 10, False, CLR_MUTED, "AccountCode", 0)
    Set c = AddCombo("ParentCode", "ParentCode", 12134, 1701, 2948, 425, "SELECT a.AccountCode, Space((a.AccountLevel - 1) * 3) & a.AccountName AS Account FROM [@Accounts] AS a WHERE a.IsPosting = 0 ORDER BY a.TreeKey", 2, "0;3969")
    SetCtlProp c, "ControlTipText", "الحساب الرئيسي الذي يتبعه (نوع الحساب يتبعه تلقائيًا)"
    SetCtlProp c, "StatusBarText", "الحساب الرئيسي الذي يتبعه (نوع الحساب يتبعه تلقائيًا)"
    c.AfterUpdate = EP
    Set c = AddLabel("lblParentCode", "الحساب الرئيسي", 10376, 1701, 1701, 425, 10, False, CLR_MUTED, "ParentCode", 0)
    Set c = AddText("AccountName", "AccountName", 7201, 2268, 7881, 425)
    Set c = AddLabel("lblAccountName", "اسم الحساب *", 5443, 2268, 1701, 425, 10, False, CLR_MUTED, "AccountName", 0)
    Set c = AddText("AccountNameEn", "AccountNameEn", 7201, 2835, 7881, 425)
    Set c = AddLabel("lblAccountNameEn", "الاسم بالإنجليزية", 5443, 2835, 1701, 425, 10, False, CLR_MUTED, "AccountNameEn", 0)
    Set c = AddCombo("AccountType", "AccountType", 7201, 3402, 2948, 425, "ASSET;أصول;LIABILITY;خصوم;EQUITY;حقوق ملكية;REVENUE;إيرادات;EXPENSE;مصروفات", 2, "0;2835")
    Set c = AddLabel("lblAccountType", "نوع الحساب *", 5443, 3402, 1701, 425, 10, False, CLR_MUTED, "AccountType", 0)
    Set c = AddCheck("IsPosting", "IsPosting", 12134, 3487)
    SetCtlProp c, "ControlTipText", "فرعي = تُكتب عليه القيود؛ رئيسي = يجمع حساباته التابعة فقط"
    SetCtlProp c, "StatusBarText", "فرعي = تُكتب عليه القيود؛ رئيسي = يجمع حساباته التابعة فقط"
    Set c = AddLabel("lblIsPosting", "حساب فرعي (يقبل القيود)", 10376, 3402, 1701, 425, 10, False, CLR_MUTED, "IsPosting", 0)
    Set c = AddCheck("IsActive", "IsActive", 7201, 4054)
    Set c = AddLabel("lblIsActive", "نشط", 5443, 3969, 1701, 425, 10, False, CLR_MUTED, "IsActive", 0)
    Set c = AddCheck("IsSystem", "IsSystem", 12134, 4054)
    SetCtlProp c, "Locked", True
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblIsSystem", "حساب أساسي في النظام", 10376, 3969, 1701, 425, 10, False, CLR_MUTED, "IsSystem", 0)
    Set c = AddText("AccountLevel", "AccountLevel", 7201, 4536, 2948, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblAccountLevel", "المستوى", 5443, 4536, 1701, 425, 10, False, CLR_MUTED, "AccountLevel", 0)
    Set c = AddLabel("lblAccountNote", "الحسابات الأساسية (المعلَّمة) تستخدمها القيود الآلية: لا تُحذف ولا يتغير نوعها. القيود اليدوية من زر «قيد يدوي».", 10376, 4536, 4706, 425, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblStatus", " ", 5443, 5216, 9639, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    FormAction Me, ""NEW""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    FormAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnJournal_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmJournal""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStatement_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmLedger"", 0, Me!AccountCode" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnManual_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmManualEntry""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCenters_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCostCenters""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_Change()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkShowInactive_AfterUpdate()" & vbCrLf
    s = s & "    RefreshList Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstItems_AfterUpdate()" & vbCrLf
    s = s & "    ListPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub ParentCode_AfterUpdate()" & vbCrLf
    s = s & "    FieldChanged Me, ""ParentCode""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmAccounts", s
    Exit Sub
EH:
    AbortForm "frmAccounts", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSettings()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSettings", "الإعدادات", "SELECT * FROM Settings WHERE SettingID = 1", 15309, 10999, True, False, True, _
              "KIND=SINGLE|TABLE=Settings|PK=SettingID"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE713), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الإعدادات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "بيانات المحل الضريبية وإعدادات التشغيل", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnSave", "حفظ", 227, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 1701, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCategories", "التصنيفات", 3175, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnUnits", "الوحدات", 4989, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnExpenseTypes", "أنواع المصروفات", 6803, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLabelSettings", "ملصقات الباركود", 8617, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnActivation", "تفعيل البرنامج", 10431, 1021, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddText("StoreName", "StoreName", 2552, 1701, 4989, 425)
    Set c = AddLabel("lblStoreName", "اسم المحل *", 227, 1701, 2268, 425, 10, False, CLR_MUTED, "StoreName", 0)
    Set c = AddText("StoreNameEn", "StoreNameEn", 10093, 1701, 3685, 425)
    Set c = AddLabel("lblStoreNameEn", "اسم المحل بالإنجليزية", 7768, 1701, 2268, 425, 10, False, CLR_MUTED, "StoreNameEn", 0)
    Set c = AddButton("btnEnglishNames", "باقي الأسماء", 13835, 1701, 1247, 425, "secondary")
    c.OnClick = EP
    Set c = AddCombo("CountryCode", "CountryCode", 2552, 2268, 3685, 425, "SA;المملكة العربية السعودية;EG;جمهورية مصر العربية", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "العملة والضريبة والرقم الضريبي والفاتورة الإلكترونية. تتغير قبل تسجيل أي عملية فقط"
    SetCtlProp c, "StatusBarText", "العملة والضريبة والرقم الضريبي والفاتورة الإلكترونية. تتغير قبل تسجيل أي عملية فقط"
    Set c = AddLabel("lblCountryCode", "دولة التشغيل", 227, 2268, 2268, 425, 10, False, CLR_MUTED, "CountryCode", 0)
    Set c = AddButton("btnEInvoices", "الفاتورة الإلكترونية", 6294, 2268, 1247, 425, "secondary")
    c.OnClick = EP
    Set c = AddText("VATNumber", "VATNumber", 10093, 2268, 4989, 425)
    SetCtlProp c, "ControlTipText", "15 رقمًا يبدأ وينتهي بـ 3"
    SetCtlProp c, "StatusBarText", "15 رقمًا يبدأ وينتهي بـ 3"
    Set c = AddLabel("lblVATNumber", "الرقم الضريبي", 7768, 2268, 2268, 425, 10, False, CLR_MUTED, "VATNumber", 0)
    Set c = AddText("CRNumber", "CRNumber", 2552, 2835, 4989, 425)
    Set c = AddLabel("lblCRNumber", "السجل التجاري", 227, 2835, 2268, 425, 10, False, CLR_MUTED, "CRNumber", 0)
    Set c = AddText("BuildingNo", "BuildingNo", 10093, 2835, 4989, 425)
    Set c = AddLabel("lblBuildingNo", "رقم المبنى", 7768, 2835, 2268, 425, 10, False, CLR_MUTED, "BuildingNo", 0)
    Set c = AddText("StreetName", "StreetName", 2552, 3402, 4989, 425)
    Set c = AddLabel("lblStreetName", "الشارع", 227, 3402, 2268, 425, 10, False, CLR_MUTED, "StreetName", 0)
    Set c = AddText("District", "District", 10093, 3402, 4989, 425)
    Set c = AddLabel("lblDistrict", "الحي", 7768, 3402, 2268, 425, 10, False, CLR_MUTED, "District", 0)
    Set c = AddText("City", "City", 2552, 3969, 4989, 425)
    Set c = AddLabel("lblCity", "المدينة", 227, 3969, 2268, 425, 10, False, CLR_MUTED, "City", 0)
    Set c = AddText("PostalCode", "PostalCode", 10093, 3969, 4989, 425)
    Set c = AddLabel("lblPostalCode", "الرمز البريدي", 7768, 3969, 2268, 425, 10, False, CLR_MUTED, "PostalCode", 0)
    Set c = AddText("AdditionalNo", "AdditionalNo", 2552, 4536, 4989, 425)
    Set c = AddLabel("lblAdditionalNo", "الرقم الإضافي", 227, 4536, 2268, 425, 10, False, CLR_MUTED, "AdditionalNo", 0)
    Set c = AddText("Phone", "Phone", 10093, 4536, 4989, 425)
    Set c = AddLabel("lblPhone", "الهاتف", 7768, 4536, 2268, 425, 10, False, CLR_MUTED, "Phone", 0)
    Set c = AddText("Email", "Email", 2552, 5103, 4989, 425)
    Set c = AddLabel("lblEmail", "البريد الإلكتروني", 227, 5103, 2268, 425, 10, False, CLR_MUTED, "Email", 0)
    Set c = AddText("VATRate", "VATRate", 10093, 5103, 4989, 425)
    SetCtlProp c, "Format", "0.00%"
    Set c = AddLabel("lblVATRate", "نسبة الضريبة", 7768, 5103, 2268, 425, 10, False, CLR_MUTED, "VATRate", 0)
    Set c = AddCheck("PricesIncludeVAT", "PricesIncludeVAT", 2552, 5755)
    Set c = AddLabel("lblPricesIncludeVAT", "الأسعار شاملة الضريبة", 227, 5670, 2268, 425, 10, False, CLR_MUTED, "PricesIncludeVAT", 0)
    Set c = AddCheck("AllowNegativeStock", "AllowNegativeStock", 10093, 5755)
    Set c = AddLabel("lblAllowNegativeStock", "السماح بالبيع بالسالب", 7768, 5670, 2268, 425, 10, False, CLR_MUTED, "AllowNegativeStock", 0)
    Set c = AddText("SlowMovingDays", "SlowMovingDays", 2552, 6237, 4989, 425)
    Set c = AddLabel("lblSlowMovingDays", "أيام عدم الحركة", 227, 6237, 2268, 425, 10, False, CLR_MUTED, "SlowMovingDays", 0)
    Set c = AddText("BackupFolder", "BackupFolder", 10093, 6237, 3685, 425)
    Set c = AddLabel("lblBackupFolder", "مجلد النسخ الاحتياطي", 7768, 6237, 2268, 425, 10, False, CLR_MUTED, "BackupFolder", 0)
    Set c = AddButton("btnBrowseBackup", "استعراض", 13835, 6237, 1247, 425, "secondary")
    c.OnClick = EP
    Set c = AddText("BackupKeepCount", "BackupKeepCount", 2552, 6804, 4989, 425)
    Set c = AddLabel("lblBackupKeepCount", "عدد النسخ المحتفظ بها", 227, 6804, 2268, 425, 10, False, CLR_MUTED, "BackupKeepCount", 0)
    Set c = AddText("LogoPath", "LogoPath", 10093, 6804, 3685, 425)
    Set c = AddLabel("lblLogoPath", "مسار الشعار", 7768, 6804, 2268, 425, 10, False, CLR_MUTED, "LogoPath", 0)
    Set c = AddButton("btnBrowseLogo", "استعراض", 13835, 6804, 1247, 425, "secondary")
    c.OnClick = EP
    Set c = AddText("ReceiptFooter", "ReceiptFooter", 2552, 7371, 4989, 425)
    Set c = AddLabel("lblReceiptFooter", "تذييل الفاتورة", 227, 7371, 2268, 425, 10, False, CLR_MUTED, "ReceiptFooter", 0)
    Set c = AddCombo("POSMode", "POSMode", 10093, 7371, 4989, 425, "RETAIL;المحلات (باركود);RESTAURANT;المطاعم (شاشة لمس);CAFE;الكافيهات (شاشة لمس)", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "الشاشة التي يفتحها زر المبيعات"
    SetCtlProp c, "StatusBarText", "الشاشة التي يفتحها زر المبيعات"
    Set c = AddLabel("lblPOSMode", "شاشة البيع", 7768, 7371, 2268, 425, 10, False, CLR_MUTED, "POSMode", 0)
    Set c = AddText("ImagesFolder", "ImagesFolder", 2552, 7938, 3685, 425)
    SetCtlProp c, "ControlTipText", "فارغ = مجلد Images بجانب ملف البيانات"
    SetCtlProp c, "StatusBarText", "فارغ = مجلد Images بجانب ملف البيانات"
    Set c = AddLabel("lblImagesFolder", "مجلد صور المنتجات", 227, 7938, 2268, 425, 10, False, CLR_MUTED, "ImagesFolder", 0)
    Set c = AddButton("btnBrowseImages", "استعراض", 6294, 7938, 1247, 425, "secondary")
    c.OnClick = EP
    Set c = AddCombo("InvoicePrintMode", "InvoicePrintMode", 10093, 7938, 4989, 425, "DIRECT;طباعة مباشرة بدون معاينة;PREVIEW;عرض معاينة الطباعة;NONE;بدون طباعة", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "عند حفظ فاتورة البيع أو المرتجع"
    SetCtlProp c, "StatusBarText", "عند حفظ فاتورة البيع أو المرتجع"
    Set c = AddLabel("lblInvoicePrintMode", "الطباعة عند حفظ الفاتورة", 7768, 7938, 2268, 425, 10, False, CLR_MUTED, "InvoicePrintMode", 0)
    Set c = AddText("CreditBlockDays", "CreditBlockDays", 2552, 8505, 4989, 425)
    SetCtlProp c, "ControlTipText", "0 = لا يتوقف البيع الآجل بسبب التأخير"
    SetCtlProp c, "StatusBarText", "0 = لا يتوقف البيع الآجل بسبب التأخير"
    Set c = AddLabel("lblCreditBlockDays", "إيقاف البيع الآجل لعميل متأخر أكثر من (يوم)", 227, 8505, 2268, 425, 10, False, CLR_MUTED, "CreditBlockDays", 0)
    Set c = AddCombo("DefaultBankID", "DefaultBankID", 10093, 8505, 4989, 425, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3402")
    SetCtlProp c, "ControlTipText", "التحويلات البنكية في الفواتير والسندات تُقيَّد فيه"
    SetCtlProp c, "StatusBarText", "التحويلات البنكية في الفواتير والسندات تُقيَّد فيه"
    Set c = AddLabel("lblDefaultBankID", "البنك الافتراضي للتحويلات البنكية", 7768, 8505, 2268, 425, 10, False, CLR_MUTED, "DefaultBankID", 0)
    Set c = AddLabel("lblStoreNameNote", " ", 227, 9072, 14855, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddCheck("AllowAdminCompanyName", "AllowAdminCompanyName", 2552, 9724)
    SetCtlProp c, "ControlTipText", "يظهر للمبرمج فقط"
    SetCtlProp c, "StatusBarText", "يظهر للمبرمج فقط"
    Set c = AddLabel("lblAllowAdminCompanyName", "السماح لمدير النظام بتغيير اسم المحل", 227, 9639, 2268, 425, 10, False, CLR_MUTED, "AllowAdminCompanyName", 0)
    Set c = AddLabel("lblStatus", " ", 227, 10319, 14855, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCategories_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCategories""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnits_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmUnits""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnExpenseTypes_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmExpenseTypes""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLabelSettings_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmLabelSettings""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnActivation_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmActivation"", 10" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnEnglishNames_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmEnglishNames""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnEInvoices_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmEInvoices""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBrowseBackup_Click()" & vbCrLf
    s = s & "    BrowseFolder Me, ""BackupFolder""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBrowseLogo_Click()" & vbCrLf
    s = s & "    BrowseFile Me, ""LogoPath""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBrowseImages_Click()" & vbCrLf
    s = s & "    BrowseFolder Me, ""ImagesFolder""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSettings", s
    Exit Sub
EH:
    AbortForm "frmSettings", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmLabelSettings()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmLabelSettings", "إعدادات ملصقات الباركود", "SELECT * FROM LabelSettings WHERE LabelSettingID = 1", 15309, 10432, True, False, True, _
              "KIND=SINGLE|TABLE=LabelSettings|PK=LabelSettingID"
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE713), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "إعدادات ملصقات الباركود", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "مقاس الملصق والورق والهوامش، وحجم الباركود، والنصوص أعلاه وأسفله", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnSave", "حفظ", 227, 1021, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "تراجع", 1701, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblInfoPaper", "الملصق والورق (بالمليمتر). مقاس ورق الطابعة نفسه يُضبط من إعدادات الطابعة في Windows", 227, 1701, 14855, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddCombo("PrinterName", "PrinterName", 2552, 2268, 4989, 425, "", 1, "4536")
    SetCtlProp c, "ControlTipText", "اتركه فارغًا للطباعة على الطابعة الافتراضية"
    SetCtlProp c, "StatusBarText", "اتركه فارغًا للطباعة على الطابعة الافتراضية"
    Set c = AddLabel("lblPrinterName", "طابعة الملصقات", 227, 2268, 2268, 425, 10, False, CLR_MUTED, "PrinterName", 0)
    Set c = AddText("LabelsAcross", "LabelsAcross", 10093, 2268, 4989, 425)
    SetCtlProp c, "ControlTipText", "1 لطابعة الملصقات، وأكثر لورق A4 فيه أعمدة ملصقات"
    SetCtlProp c, "StatusBarText", "1 لطابعة الملصقات، وأكثر لورق A4 فيه أعمدة ملصقات"
    Set c = AddLabel("lblLabelsAcross", "عدد الملصقات في الصف", 7768, 2268, 2268, 425, 10, False, CLR_MUTED, "LabelsAcross", 0)
    Set c = AddText("LabelWidth", "LabelWidth", 2552, 2835, 4989, 425)
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "ControlTipText", "مثال: 38 أو 40 أو 50"
    SetCtlProp c, "StatusBarText", "مثال: 38 أو 40 أو 50"
    Set c = AddLabel("lblLabelWidth", "عرض الملصق (مم)", 227, 2835, 2268, 425, 10, False, CLR_MUTED, "LabelWidth", 0)
    Set c = AddText("LabelHeight", "LabelHeight", 10093, 2835, 4989, 425)
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "ControlTipText", "مثال: 25 أو 30"
    SetCtlProp c, "StatusBarText", "مثال: 25 أو 30"
    Set c = AddLabel("lblLabelHeight", "ارتفاع الملصق (مم)", 7768, 2835, 2268, 425, 10, False, CLR_MUTED, "LabelHeight", 0)
    Set c = AddText("ColumnGap", "ColumnGap", 2552, 3402, 4989, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblColumnGap", "المسافة بين الأعمدة (مم)", 227, 3402, 2268, 425, 10, False, CLR_MUTED, "ColumnGap", 0)
    Set c = AddText("RowGap", "RowGap", 10093, 3402, 4989, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblRowGap", "المسافة بين الصفوف (مم)", 7768, 3402, 2268, 425, 10, False, CLR_MUTED, "RowGap", 0)
    Set c = AddText("MarginTop", "MarginTop", 2552, 3969, 4989, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblMarginTop", "الهامش العلوي (مم)", 227, 3969, 2268, 425, 10, False, CLR_MUTED, "MarginTop", 0)
    Set c = AddText("MarginBottom", "MarginBottom", 10093, 3969, 4989, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblMarginBottom", "الهامش السفلي (مم)", 7768, 3969, 2268, 425, 10, False, CLR_MUTED, "MarginBottom", 0)
    Set c = AddText("MarginRight", "MarginRight", 2552, 4536, 4989, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblMarginRight", "الهامش الأيمن (مم)", 227, 4536, 2268, 425, 10, False, CLR_MUTED, "MarginRight", 0)
    Set c = AddText("MarginLeft", "MarginLeft", 10093, 4536, 4989, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblMarginLeft", "الهامش الأيسر (مم)", 7768, 4536, 2268, 425, 10, False, CLR_MUTED, "MarginLeft", 0)
    Set c = AddLabel("lblInfoBar", "الباركود والنصوص", 227, 5103, 14855, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddText("BarHeight", "BarHeight", 2552, 5670, 4989, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblBarHeight", "ارتفاع الباركود (مم)", 227, 5670, 2268, 425, 10, False, CLR_MUTED, "BarHeight", 0)
    Set c = AddText("BarWidth", "BarWidth", 10093, 5670, 4989, 425)
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "ControlTipText", "0.25 مناسب لطابعات 203 نقطة/بوصة، وكبّره إذا صعبت القراءة"
    SetCtlProp c, "StatusBarText", "0.25 مناسب لطابعات 203 نقطة/بوصة، وكبّره إذا صعبت القراءة"
    Set c = AddLabel("lblBarWidth", "عرض أرفع خط (مم)", 7768, 5670, 2268, 425, 10, False, CLR_MUTED, "BarWidth", 0)
    Set c = AddCombo("TopLine1", "TopLine1", 2552, 6237, 4989, 425, "NONE;بدون;STORE;الاسم المختصر للمحل;NAME;اسم المنتج;PRICE;السعر;CODE;كود المنتج;BARCODE;رقم الباركود", 2, "0;3402")
    Set c = AddLabel("lblTopLine1", "السطر الأول أعلى الباركود", 227, 6237, 2268, 425, 10, False, CLR_MUTED, "TopLine1", 0)
    Set c = AddCombo("TopLine2", "TopLine2", 10093, 6237, 4989, 425, "NONE;بدون;STORE;الاسم المختصر للمحل;NAME;اسم المنتج;PRICE;السعر;CODE;كود المنتج;BARCODE;رقم الباركود", 2, "0;3402")
    Set c = AddLabel("lblTopLine2", "السطر الثاني أعلى الباركود", 7768, 6237, 2268, 425, 10, False, CLR_MUTED, "TopLine2", 0)
    Set c = AddCombo("BottomLine1", "BottomLine1", 2552, 6804, 4989, 425, "NONE;بدون;STORE;الاسم المختصر للمحل;NAME;اسم المنتج;PRICE;السعر;CODE;كود المنتج;BARCODE;رقم الباركود", 2, "0;3402")
    Set c = AddLabel("lblBottomLine1", "السطر الأول أسفل الباركود", 227, 6804, 2268, 425, 10, False, CLR_MUTED, "BottomLine1", 0)
    Set c = AddCombo("BottomLine2", "BottomLine2", 10093, 6804, 4989, 425, "NONE;بدون;STORE;الاسم المختصر للمحل;NAME;اسم المنتج;PRICE;السعر;CODE;كود المنتج;BARCODE;رقم الباركود", 2, "0;3402")
    Set c = AddLabel("lblBottomLine2", "السطر الثاني أسفل الباركود", 7768, 6804, 2268, 425, 10, False, CLR_MUTED, "BottomLine2", 0)
    Set c = AddText("ShortName", "ShortName", 2552, 7371, 4989, 425)
    SetCtlProp c, "ControlTipText", "مثال: النخبة. فارغ = اسم المحل من الإعدادات"
    SetCtlProp c, "StatusBarText", "مثال: النخبة. فارغ = اسم المحل من الإعدادات"
    Set c = AddLabel("lblShortName", "الاسم المختصر للمحل", 227, 7371, 2268, 425, 10, False, CLR_MUTED, "ShortName", 0)
    Set c = AddText("FontSize", "FontSize", 10093, 7371, 4989, 425)
    Set c = AddLabel("lblFontSize", "حجم الخط", 7768, 7371, 2268, 425, 10, False, CLR_MUTED, "FontSize", 0)
    Set c = AddLabel("lblInfoScale", "باركود الميزان: يقرؤه البيع في Access وبرنامج Windows", 227, 7938, 14855, 425, 10, True, CLR_ACCENT, "", 0)
    Set c = AddText("ScalePrefixes", "ScalePrefixes", 2552, 8505, 4989, 425)
    SetCtlProp c, "ControlTipText", "مثال: 20,21. فارغ = لا ميزان"
    SetCtlProp c, "StatusBarText", "مثال: 20,21. فارغ = لا ميزان"
    Set c = AddLabel("lblScalePrefixes", "بادئات باركود الميزان", 227, 8505, 2268, 425, 10, False, CLR_MUTED, "ScalePrefixes", 0)
    Set c = AddText("ScaleItemDigits", "ScaleItemDigits", 10093, 8505, 4989, 425)
    SetCtlProp c, "ControlTipText", "رمز الصنف في الميزان = كود الصنف"
    SetCtlProp c, "StatusBarText", "رمز الصنف في الميزان = كود الصنف"
    Set c = AddLabel("lblScaleItemDigits", "عدد أرقام رمز الصنف في باركود الميزان", 7768, 8505, 2268, 425, 10, False, CLR_MUTED, "ScaleItemDigits", 0)
    Set c = AddCombo("ScaleValueKind", "ScaleValueKind", 2552, 9072, 4989, 425, "WEIGHT;الوزن (بالجرام);PRICE;السعر (بالهللة أو القرش)", 2, "0;3402")
    Set c = AddLabel("lblScaleValueKind", "باركود الميزان يحمل", 227, 9072, 2268, 425, 10, False, CLR_MUTED, "ScaleValueKind", 0)
    Set c = AddLabel("lblStatus", " ", 227, 9752, 14855, 340, 10, True, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnCurrent = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    m_frm.OnError = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FormLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    FormCurrent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormBeforeUpdate(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    FormAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Error(DataErr As Integer, Response As Integer)" & vbCrLf
    s = s & "    Response = FormError(Me, DataErr)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    FormKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not FormUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    FormAction Me, ""SAVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    FormAction Me, ""UNDO""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    FormAction Me, ""CLOSE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmLabelSettings", s
    Exit Sub
EH:
    AbortForm "frmLabelSettings", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSearch()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSearch", "البحث المتقدم", "", 15309, 8675, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE721), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "البحث المتقدم", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "ابحث بالاسم أو الكود أو الباركود أو رقم الفاتورة أو الجوال", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboKind", "", 227, 1389, 2381, 454, "PRODUCT;المنتجات;CUSTOMER;العملاء;SUPPLIER;الموردون;SALE;فواتير البيع;PURCHASE;فواتير الشراء", 2, "0;2268")
    SetCtlProp c, "DefaultValue", """PRODUCT"""
    c.AfterUpdate = EP
    Set c = AddLabel("lblKind", "ابحث في", 227, 1077, 2381, 284, 9, False, CLR_MUTED, "cboKind", 0)
    Set c = AddText("txtText", "", 2778, 1389, 4876, 454)
    c.AfterUpdate = EP
    Set c = AddLabel("lblText", "كلمة البحث (اسم، كود، باركود، رقم، جوال)", 2778, 1077, 4876, 284, 9, False, CLR_MUTED, "txtText", 0)
    Set c = AddText("txtFrom", "", 7825, 1389, 1814, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFrom", "من تاريخ", 7825, 1077, 1814, 284, 9, False, CLR_MUTED, "txtFrom", 0)
    Set c = AddText("txtTo", "", 9809, 1389, 1814, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTo", "إلى تاريخ", 9809, 1077, 1814, 284, 9, False, CLR_MUTED, "txtTo", 0)
    Set c = AddButton("btnSearch", "بحث", 11794, 1372, 1361, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnClear", "مسح", 13268, 1372, 907, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "رجوع", 14175, 1372, 907, 482, "secondary")
    c.OnClick = EP
    Set c = AddList("lstResults", 227, 2098, 14855, 5897, 6, "", True)
    c.OnDblClick = EP
    Set c = AddLabel("lblCount", " ", 227, 8136, 14855, 340, 10, False, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    SearchLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboKind_AfterUpdate()" & vbCrLf
    s = s & "    SearchKindChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtText_AfterUpdate()" & vbCrLf
    s = s & "    RunSearch Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstResults_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    SearchOpen Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSearch_Click()" & vbCrLf
    s = s & "    RunSearch Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClear_Click()" & vbCrLf
    s = s & "    SearchClear Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,15309,850,0,1000,0,0;btnSearch,11794,1372,1361,482,1000,0,0,0;btnClear,13268,1372,907,482,1000,0,0,0;btnClose,14175,1372,907,482,1000,0,0,0;lstResults,227,2098,14855,5897,0,1000,0,1000;lblCount,227,8136,14855,340,0,1000,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 15309, 8675, -4422, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSearch", s
    Exit Sub
EH:
    AbortForm "frmSearch", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmReportCenter()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmReportCenter", "التقارير", "", 15309, 8675, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8A5), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "مركز التقارير", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "اختر التقرير ثم حدد الفترة أو العميل أو المنتج", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddList("lstReports", 227, 1077, 5103, 7314, 2, "0;4876", False)
    c.RowSourceType = "Value List"
    c.FontSize = 11
    c.AfterUpdate = EP
    c.OnDblClick = EP
    Set c = AddLabel("lblReportTitle", " ", 5670, 1077, 9412, 482, 16, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblNeeds", " ", 5670, 1588, 9412, 340, 10, False, CLR_MUTED, "", 0)
    Set c = AddText("txtFrom", "", 5670, 2325, 2268, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFrom", "من تاريخ", 5670, 2013, 2268, 284, 9, False, CLR_MUTED, "txtFrom", 0)
    Set c = AddText("txtTo", "", 8165, 2325, 2268, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTo", "إلى تاريخ", 8165, 2013, 2268, 284, 9, False, CLR_MUTED, "txtTo", 0)
    Set c = AddButton("btnToday", "اليوم", 5670, 2948, 1644, 425, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnThisMonth", "هذا الشهر", 7428, 2948, 1644, 425, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLastMonth", "الشهر الماضي", 9186, 2948, 1644, 425, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnThisYear", "هذه السنة", 10944, 2948, 1644, 425, "secondary")
    c.OnClick = EP
    Set c = AddCombo("cboCustomer", "", 5670, 3912, 4593, 454, "SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c ORDER BY c.CustomerName", 2, "0;4536")
    Set c = AddLabel("lblCustomer", "العميل", 5670, 3600, 4593, 284, 9, False, CLR_MUTED, "cboCustomer", 0)
    Set c = AddCombo("cboSupplier", "", 10490, 3912, 4593, 454, "SELECT s.SupplierID, s.SupplierName FROM [@Suppliers] AS s ORDER BY s.SupplierName", 2, "0;4536")
    Set c = AddLabel("lblSupplier", "المورد", 10490, 3600, 4593, 284, 9, False, CLR_MUTED, "cboSupplier", 0)
    Set c = AddCombo("cboProduct", "", 5670, 4734, 4593, 454, "SELECT ProductID, ProductName & ' (' & ProductCode & ')' AS Item FROM Products ORDER BY ProductName", 2, "0;4536")
    Set c = AddLabel("lblProduct", "المنتج", 5670, 4422, 4593, 284, 9, False, CLR_MUTED, "cboProduct", 0)
    Set c = AddCombo("cboCashBox", "", 10490, 4734, 4593, 454, "SELECT b.CashBoxID, b.BoxName FROM [@CashBoxes] AS b ORDER BY b.BoxType DESC, b.BoxName", 2, "0;4536")
    Set c = AddLabel("lblCashBox", "الخزينة / الصندوق", 10490, 4422, 4593, 284, 9, False, CLR_MUTED, "cboCashBox", 0)
    Set c = AddCombo("cboExpenseType", "", 5670, 5556, 4593, 454, "SELECT x.ExpenseTypeID, x.ExpenseTypeName FROM [@ExpenseTypes] AS x ORDER BY x.ExpenseTypeName", 2, "0;4536")
    Set c = AddLabel("lblExpenseType", "نوع المصروف", 5670, 5244, 4593, 284, 9, False, CLR_MUTED, "cboExpenseType", 0)
    Set c = AddCombo("cboWarehouse", "", 10490, 5556, 4593, 454, "SELECT w.WarehouseID, w.WarehouseName FROM [@Warehouses] AS w ORDER BY w.WarehouseID", 2, "0;4536")
    Set c = AddLabel("lblWarehouse", "المخزن", 10490, 5244, 4593, 284, 9, False, CLR_MUTED, "cboWarehouse", 0)
    Set c = AddButton("btnRun", "عرض التقرير", 5670, 6548, 2835, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPdf", "حفظ PDF", 8618, 6548, 1701, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnExcel", "تصدير Excel", 10433, 6548, 1701, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "رجوع", 13948, 6548, 1134, 567, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblPhaseNote", "يُعرض التقرير للمعاينة ومنها الطباعة. «حفظ PDF» و«تصدير Excel» يحفظان الملف في مجلد Reports بجانب ملف البرنامج.", 5670, 7342, 9412, 567, 9, False, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ReportCenterLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstReports_AfterUpdate()" & vbCrLf
    s = s & "    ReportSelected Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstReports_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    RunReport Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnToday_Click()" & vbCrLf
    s = s & "    SetQuickPeriod Me, ""TODAY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnThisMonth_Click()" & vbCrLf
    s = s & "    SetQuickPeriod Me, ""MONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLastMonth_Click()" & vbCrLf
    s = s & "    SetQuickPeriod Me, ""LASTMONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnThisYear_Click()" & vbCrLf
    s = s & "    SetQuickPeriod Me, ""YEAR""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRun_Click()" & vbCrLf
    s = s & "    RunReport Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPdf_Click()" & vbCrLf
    s = s & "    ExportReport Me, ""PDF""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnExcel_Click()" & vbCrLf
    s = s & "    ExportReport Me, ""XLSX""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,15309,850,0,1000,0,0;lstReports,227,1077,5103,7314,0,0,0,1000;lblReportTitle,5670,1077,9412,482,0,1000,0,0;lblNeeds,5670,1588,9412,340,0,1000,0,0;btnClose,13948,6548,1134,567,1000,0,0,0;lblPhaseNote,5670,7342,9412,567,0,1000,0,0""" & vbCrLf
    s = s & "    FitControls Me, 15309, 8675, -709, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmReportCenter", s
    Exit Sub
EH:
    AbortForm "frmReportCenter", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPOSLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPOSLines", "أسطر الفاتورة", "SELECT * FROM tmpPOSLines ORDER BY LineNo", 12020, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddText("LineNo", "LineNo", 28, 0, 567, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("ProductName", "ProductName", 623, 0, 2211, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddCombo("UnitID", "UnitID", 2862, 0, 1106, 425, "SELECT u.UnitID, u.UnitName FROM [@Units] AS u ORDER BY u.UnitName", 2, "0;1106")
    c.AfterUpdate = EP
    Set c = AddText("Quantity", "Quantity", 3996, 0, 1247, 425)
    SetCtlProp c, "Format", "#,##0.###"
    c.AfterUpdate = EP
    Set c = AddText("UnitPrice", "UnitPrice", 5271, 0, 1474, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("LineDiscount", "LineDiscount", 6773, 0, 1247, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("PromoDiscount", "PromoDiscount", 8048, 0, 879, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("LineTotal", "LineTotal", 8955, 0, 1588, 425)
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("Available", "Available", 10571, 0, 907, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 11506, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    s = ""
    s = s & "Private Sub Quantity_AfterUpdate()" & vbCrLf
    s = s & "    LineChanged Me, ""Quantity""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub UnitPrice_AfterUpdate()" & vbCrLf
    s = s & "    LineChanged Me, ""UnitPrice""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub LineDiscount_AfterUpdate()" & vbCrLf
    s = s & "    LineChanged Me, ""LineDiscount""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub UnitID_AfterUpdate()" & vbCrLf
    s = s & "    LineChanged Me, ""UnitID""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    RemoveCurrentLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPOSLines", s
    Exit Sub
EH:
    AbortForm "frmPOSLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPOS()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPOS", "نقطة البيع", "", 18994, 8675, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 18994, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7BF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "نقطة البيع", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "F9 حفظ  |  F12 حفظ وطباعة  |  F5 فاتورة جديدة  |  F4 بحث بالاسم  |  F8 المبلغ المدفوع  |  F2 الباركود", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtBarcode", "", 227, 1304, 4536, 567)
    c.FontSize = 16
    c.OnKeyDown = EP
    Set c = AddLabel("lblBarcode", "الباركود أو كود المنتج (Enter)", 227, 992, 4536, 284, 9, False, CLR_MUTED, "txtBarcode", 0)
    Set c = AddText("txtQty", "", 4933, 1304, 1134, 567)
    c.FontSize = 16
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "DefaultValue", "1"
    Set c = AddLabel("lblQty", "الكمية", 4933, 992, 1134, 284, 9, False, CLR_MUTED, "txtQty", 0)
    Set c = AddCombo("cboProduct", "", 6237, 1304, 6010, 567, "SELECT ProductID, ProductName & ' - ' & ProductCode AS Item, SellingPrice FROM Products WHERE IsActive <> 0 ORDER BY ProductName", 3, "0;4536;1134")
    c.FontSize = 13
    c.AfterUpdate = EP
    Set c = AddLabel("lblProduct", "أو ابحث باسم المنتج (F4)", 6237, 992, 6010, 284, 9, False, CLR_MUTED, "cboProduct", 0)
    Set c = AddLabel("lblCol1", "#", 255, 2041, 567, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الصنف", 850, 2041, 2211, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "الوحدة", 3089, 2041, 1106, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "الكمية", 4223, 2041, 1247, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "السعر", 5498, 2041, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "خصم السطر", 7000, 2041, 1247, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol7", "خصم العرض", 8275, 2041, 879, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol8", "الإجمالي", 9182, 2041, 1588, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol9", "المتوفر", 10798, 2041, 907, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmPOSLines", 227, 2410, 12020, 4706)
    Set c = AddLabel("lblStatus", " ", 227, 7229, 12020, 397, 11, True, CLR_MUTED, "", 0)
    Set c = AddButton("btnSave", "حفظ (F9)", 227, 7881, 1928, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSavePrint", "حفظ وطباعة (F12)", 2268, 7881, 2381, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnNewSale", "فاتورة جديدة (F5)", 4762, 7881, 2155, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnReturn", "مرتجع", 7030, 7881, 1474, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPayment", "سند قبض", 8617, 7881, 1474, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnReprint", "إعادة طباعة", 10204, 7881, 1588, 624, "secondary")
    c.OnClick = EP
    Set c = AddCombo("cboCustomer", "", 12474, 1304, 6294, 454, "SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c ORDER BY c.CustomerName", 2, "0;5670")
    c.AfterUpdate = EP
    Set c = AddLabel("lblCustomer", "العميل", 12474, 992, 6294, 284, 9, False, CLR_MUTED, "cboCustomer", 0)
    Set c = AddLabel("lblCustomerInfo", " ", 12474, 1786, 6294, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddCombo("cboPaymentType", "", 12474, 2438, 3033, 454, "CASH;نقدي;CREDIT;آجل", 2, "0;2835")
    c.AfterUpdate = EP
    Set c = AddLabel("lblPaymentType", "نوع البيع", 12474, 2126, 3033, 284, 9, False, CLR_MUTED, "cboPaymentType", 0)
    Set c = AddCombo("cboPaymentMethod", "", 15735, 2438, 3033, 454, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 ORDER BY p.SortOrder", 2, "0;2835")
    c.AfterUpdate = EP
    Set c = AddLabel("lblPaymentMethod", "طريقة الدفع", 15735, 2126, 3033, 284, 9, False, CLR_MUTED, "cboPaymentMethod", 0)
    Set c = AddText("txtInvoiceDiscount", "", 12474, 3260, 2013, 454)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblInvoiceDiscount", "خصم على الفاتورة", 12474, 2948, 2013, 284, 9, False, CLR_MUTED, "txtInvoiceDiscount", 0)
    Set c = AddText("txtCoupon", "", 14614, 3260, 2013, 454)
    c.AfterUpdate = EP
    Set c = AddLabel("lblCoupon", "كوبون الخصم", 14614, 2948, 2013, 284, 9, False, CLR_MUTED, "txtCoupon", 0)
    Set c = AddText("txtNotes", "", 16755, 3260, 2013, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 16755, 2948, 2013, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddRect("boxTotals", 12474, 3884, 6294, 2665, CLR_SURFACE)
    Set c = AddLabel("lblCapSubTotal", "المجموع قبل الخصم والضريبة", 12644, 3941, 3686, 340, 11, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblSubTotal", "0.00", 16386, 3941, 2211, 340, 12, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblCapDiscount", "الخصم", 12644, 4281, 3686, 340, 11, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblDiscount", "0.00", 16386, 4281, 2211, 340, 12, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblCapTax", "ضريبة القيمة المضافة", 12644, 4621, 3686, 340, 11, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblTax", "0.00", 16386, 4621, 2211, 340, 12, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblCapTotal", "الإجمالي شامل الضريبة", 12644, 4990, 5954, 340, 12, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblTotal", "0.00", 12644, 5330, 5954, 822, 34, True, CLR_ACCENT, "", 2)
    Set c = AddLabel("lblItems", " ", 12644, 6180, 5954, 312, 10, False, CLR_MUTED, "", 2)
    Set c = AddText("txtTendered", "", 12474, 6889, 6294, 567)
    c.FontSize = 16
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblTendered", "المبلغ المدفوع (F8) - اتركه فارغًا إذا دفع المبلغ بالضبط", 12474, 6577, 6294, 284, 9, False, CLR_MUTED, "txtTendered", 0)
    Set c = AddLabel("lblChange", " ", 12474, 7484, 6294, 369, 14, True, CLR_SUCCESS, "", 2)
    Set c = AddLabel("lblLastInvoiceCap", "آخر فاتورة:", 12474, 7995, 1701, 312, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblLastInvoice", " ", 14232, 7995, 2778, 312, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnClose", "إغلاق", 17067, 7881, 1701, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    POSLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    POSKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not POSUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtBarcode_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    BarcodeKeyDown Me, KeyCode" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboProduct_AfterUpdate()" & vbCrLf
    s = s & "    ProductPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCustomer_AfterUpdate()" & vbCrLf
    s = s & "    CustomerChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboPaymentType_AfterUpdate()" & vbCrLf
    s = s & "    PaymentTypeChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboPaymentMethod_AfterUpdate()" & vbCrLf
    s = s & "    PaymentMethodChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtInvoiceDiscount_AfterUpdate()" & vbCrLf
    s = s & "    RecalcPOS Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtCoupon_AfterUpdate()" & vbCrLf
    s = s & "    RecalcPOS Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtTendered_AfterUpdate()" & vbCrLf
    s = s & "    RecalcPOS Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SavePOS Me, False" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSavePrint_Click()" & vbCrLf
    s = s & "    SavePOS Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNewSale_Click()" & vbCrLf
    s = s & "    NewSale Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReturn_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSalesReturn"", 6" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayment_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCustomerPayment"", 6, Me!cboCustomer.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReprint_Click()" & vbCrLf
    s = s & "    ReprintLast Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,18994,850,0,1000,0,0;cboProduct,6237,1304,6010,567,0,1000,0,0;subLines,227,2410,12020,4706,0,1000,0,1000;lblStatus,227,7229,12020,397,0,1000,1000,0;btnSave,227,7881,1928,624,0,0,1000,0;btnSavePrint,2268,7881,2381,624,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnNewSale,4762,7881,2155,624,0,0,1000,0;btnReturn,7030,7881,1474,624,0,0,1000,0;btnPayment,8617,7881,1474,624,0,0,1000,0;btnReprint,10204,7881,1588,624,0,0,1000,0;cboCustomer,12474,1304,6294,454,1000,0,0,0;lblCustomer,12474,992,6294,284,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblCustomerInfo,12474,1786,6294,284,1000,0,0,0;cboPaymentType,12474,2438,3033,454,1000,0,0,0;lblPaymentType,12474,2126,3033,284,1000,0,0,0;cboPaymentMethod,15735,2438,3033,454,1000,0,0,0;lblPaymentMethod,15735,2126,3033,284,1000,0,0,0;txtInvoiceDiscount,12474,3260,2013,454,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblInvoiceDiscount,12474,2948,2013,284,1000,0,0,0;txtCoupon,14614,3260,2013,454,1000,0,0,0;lblCoupon,14614,2948,2013,284,1000,0,0,0;txtNotes,16755,3260,2013,454,1000,0,0,0;lblNotes,16755,2948,2013,284,1000,0,0,0;boxTotals,12474,3884,6294,2665,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblCapSubTotal,12644,3941,3686,340,1000,0,0,0;lblSubTotal,16386,3941,2211,340,1000,0,0,0;lblCapDiscount,12644,4281,3686,340,1000,0,0,0;lblDiscount,16386,4281,2211,340,1000,0,0,0;lblCapTax,12644,4621,3686,340,1000,0,0,0;lblTax,16386,4621,2211,340,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblCapTotal,12644,4990,5954,340,1000,0,0,0;lblTotal,12644,5330,5954,822,1000,0,0,0;lblItems,12644,6180,5954,312,1000,0,0,0;txtTendered,12474,6889,6294,567,1000,0,1000,0;lblTendered,12474,6577,6294,284,1000,0,1000,0;lblChange,12474,7484,6294,369,1000,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblLastInvoiceCap,12474,7995,1701,312,1000,0,1000,0;lblLastInvoice,14232,7995,2778,312,1000,0,1000,0;btnClose,17067,7881,1701,624,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 18994, 8675, 0, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPOS", s
    Exit Sub
EH:
    AbortForm "frmPOS", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmReturnLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmReturnLines", "أسطر المرتجع", "SELECT * FROM tmpReturnLines ORDER BY SalesDetailID", 14855, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddText("ProductName", "ProductName", 28, 0, 5103, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("SoldQty", "SoldQty", 5159, 0, 1474, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("ReturnedQty", "ReturnedQty", 6661, 0, 1474, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("AvailableQty", "AvailableQty", 8163, 0, 1474, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("ReturnQty", "ReturnQty", 9665, 0, 1588, 425)
    c.FontBold = True
    SetCtlProp c, "Format", "#,##0.###"
    c.AfterUpdate = EP
    Set c = AddCheck("ReturnToStock", "ReturnToStock", 11876, 68)
    c.AfterUpdate = EP
    Set c = AddText("ReturnAmount", "ReturnAmount", 12783, 0, 1928, 425)
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    s = ""
    s = s & "Private Sub ReturnQty_AfterUpdate()" & vbCrLf
    s = s & "    ReturnLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub ReturnToStock_AfterUpdate()" & vbCrLf
    s = s & "    ReturnLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmReturnLines", s
    Exit Sub
EH:
    AbortForm "frmReturnLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSalesReturn()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSalesReturn", "مرتجع مبيعات", "", 15309, 9639, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7BF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "مرتجع مبيعات (إشعار دائن)", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "اختر الفاتورة الأصلية ثم حدد الكميات المرتجعة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtInvoiceID", "", 14742, 57, 340, 227)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtInvoiceNo", "", 227, 1304, 2835, 454)
    c.FontSize = 12
    c.AfterUpdate = EP
    Set c = AddLabel("lblInvoiceNo", "رقم الفاتورة الأصلية", 227, 992, 2835, 284, 9, False, CLR_MUTED, "txtInvoiceNo", 0)
    Set c = AddButton("btnFind", "بحث", 3175, 1304, 1134, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblInvoiceInfo", " ", 4479, 1361, 10603, 397, 10, False, CLR_TEXT, "", 0)
    Set c = AddLabel("lblCol1", "الصنف", 255, 1956, 5103, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الكمية المباعة", 5386, 1956, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "مرتجع سابقًا", 6888, 1956, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "المتاح للإرجاع", 8390, 1956, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "الكمية المرتجعة", 9892, 1956, 1588, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "يعود للمخزون", 11508, 1956, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol7", "قيمة المرتجع", 13010, 1956, 1928, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subReturnLines", "frmReturnLines", 227, 2296, 14855, 4309)
    Set c = AddText("txtReason", "", 227, 7002, 6577, 454)
    Set c = AddLabel("lblReason", "سبب الإرجاع *", 227, 6690, 6577, 284, 9, False, CLR_MUTED, "txtReason", 0)
    Set c = AddCombo("cboRefundType", "", 6974, 7002, 3742, 454, "CASH;رد نقدي;CREDIT;خصم من رصيد العميل", 2, "0;3402")
    Set c = AddLabel("lblRefundType", "طريقة رد المبلغ", 6974, 6690, 3742, 284, 9, False, CLR_MUTED, "cboRefundType", 0)
    Set c = AddCombo("cboPaymentMethod", "", 10886, 7002, 4196, 454, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 ORDER BY p.SortOrder", 2, "0;3402")
    Set c = AddLabel("lblPaymentMethod", "طريقة الرد", 10886, 6690, 4196, 284, 9, False, CLR_MUTED, "cboPaymentMethod", 0)
    Set c = AddLabel("lblReturnTotalCap", "قيمة المرتجع:", 227, 7711, 2268, 454, 13, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblReturnTotal", "0.00", 2552, 7598, 3402, 624, 20, True, CLR_DANGER, "", 0)
    Set c = AddButton("btnReturnAll", "إرجاع الكل", 227, 8675, 1814, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSaveReturn", "حفظ المرتجع", 2154, 8675, 2041, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSaveReturnPrint", "حفظ وطباعة", 4308, 8675, 2041, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 8675, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ReturnLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtInvoiceNo_AfterUpdate()" & vbCrLf
    s = s & "    ReturnFindInvoice Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnFind_Click()" & vbCrLf
    s = s & "    ReturnFindInvoice Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReturnAll_Click()" & vbCrLf
    s = s & "    ReturnAll Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveReturn_Click()" & vbCrLf
    s = s & "    SaveReturn Me, False" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveReturnPrint_Click()" & vbCrLf
    s = s & "    SaveReturn Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSalesReturn", s
    Exit Sub
EH:
    AbortForm "frmSalesReturn", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCustomerPayment()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCustomerPayment", "سند قبض", "", 9072, 5783, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 9072, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "سند قبض", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تسجيل دفعة من عميل على حسابه", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboCustomer", "", 227, 1361, 8618, 454, "SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c WHERE c.IsSystem = 0 AND c.IsActive <> 0 ORDER BY c.CustomerName", 2, "0;5670")
    c.AfterUpdate = EP
    Set c = AddLabel("lblCustomer", "العميل", 227, 1049, 8618, 284, 9, False, CLR_MUTED, "cboCustomer", 0)
    Set c = AddLabel("lblBalance", " ", 227, 1871, 8618, 340, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtAmount", "", 227, 2608, 2495, 510)
    c.FontSize = 14
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblAmount", "المبلغ *", 227, 2296, 2495, 284, 9, False, CLR_MUTED, "txtAmount", 0)
    Set c = AddCombo("cboCurrency", "", 2835, 2608, 1474, 510, "SELECT c.CurrencyCode, c.CurrencyCode & '  ' & c.CurrencyName AS CurrencyLabel FROM [@Currencies] AS c WHERE c.IsActive <> 0 ORDER BY c.SortOrder, c.CurrencyCode", 2, "680;2268")
    SetCtlProp c, "ListWidth", "5.5cm"
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblCurrency", "العملة *", 2835, 2296, 1474, 284, 9, False, CLR_MUTED, "cboCurrency", 0)
    Set c = AddText("txtRate", "", 4422, 2608, 1361, 510)
    SetCtlProp c, "Format", "0.0000"
    Set c = AddLabel("lblRate", "المعامل", 4422, 2296, 1361, 284, 9, False, CLR_MUTED, "txtRate", 0)
    Set c = AddCombo("cboPaymentMethod", "", 5897, 2608, 2948, 510, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 ORDER BY p.SortOrder", 2, "0;3402")
    Set c = AddLabel("lblPaymentMethod", "طريقة الدفع", 5897, 2296, 2948, 284, 9, False, CLR_MUTED, "cboPaymentMethod", 0)
    Set c = AddText("txtNotes", "", 227, 3515, 8618, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 227, 3203, 8618, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnSave", "حفظ السند", 227, 4763, 1928, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSavePrint", "حفظ وطباعة", 2268, 4763, 1928, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 7371, 4763, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    PaymentLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCustomer_AfterUpdate()" & vbCrLf
    s = s & "    PaymentCustomerChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCurrency_AfterUpdate()" & vbCrLf
    s = s & "    CurrencyPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SavePayment Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSavePrint_Click()" & vbCrLf
    s = s & "    SavePayment Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCustomerPayment", s
    Exit Sub
EH:
    AbortForm "frmCustomerPayment", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSalesInvoice()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSalesInvoice", "فاتورة بيع", "", 15309, 8845, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7BF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "فاتورة بيع", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "عرض فقط - التصحيح يكون بمرتجع", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtInvoiceID", "", 14742, 57, 340, 227)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblHeader", " ", 227, 1021, 14855, 397, 10, False, CLR_TEXT, "", 0)
    Set c = AddList("lstLines", 227, 1531, 14855, 3742, 7, "567;5103;1418;1984;1418;1701;2268", True)
    Set c = AddLabel("lblReturnsCap", "المرتجعات على هذه الفاتورة", 227, 5386, 4536, 312, 10, True, CLR_MUTED, "", 0)
    Set c = AddList("lstReturns", 227, 5727, 14855, 1304, 4, "2268;2835;1984;6804", True)
    Set c = AddLabel("lblTotals", " ", 227, 7144, 14855, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnPrint", "طباعة", 227, 7881, 1588, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPrintA4", "طباعة A4", 1928, 7881, 1588, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnReturn", "مرتجع", 3629, 7881, 1474, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnMessage", "إرسال للعميل", 5216, 7881, 1814, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 7881, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    InvoiceViewLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintSalesDocument ""SALE"", Me!txtInvoiceID.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrintA4_Click()" & vbCrLf
    s = s & "    PrintSalesDocument ""SALE"", Me!txtInvoiceID.Value, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReturn_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSalesReturn"", 6, Me!txtInvoiceID.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnMessage_Click()" & vbCrLf
    s = s & "    OpenMessages ""INVOICE"", Me!txtInvoiceID.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSalesInvoice", s
    Exit Sub
EH:
    AbortForm "frmSalesInvoice", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPurchaseLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPurchaseLines", "أسطر فاتورة الشراء", "SELECT * FROM tmpPurchaseLines ORDER BY LineNo", 12020, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddText("LineNo", "LineNo", 28, 0, 510, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("ProductName", "ProductName", 566, 0, 2126, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddCombo("UnitID", "UnitID", 2720, 0, 1021, 425, "SELECT u.UnitID, u.UnitName FROM [@Units] AS u ORDER BY u.UnitName", 2, "0;1021")
    c.AfterUpdate = EP
    Set c = AddText("Quantity", "Quantity", 3769, 0, 1077, 425)
    SetCtlProp c, "Format", "#,##0.###"
    c.AfterUpdate = EP
    Set c = AddText("UnitCost", "UnitCost", 4874, 0, 1304, 425)
    SetCtlProp c, "Format", "#,##0.00##"
    c.AfterUpdate = EP
    Set c = AddText("LineDiscount", "LineDiscount", 6206, 0, 1077, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("LineTotal", "LineTotal", 7311, 0, 1418, 425)
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("SellingPrice", "SellingPrice", 8757, 0, 1247, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("NewSellingPrice", "NewSellingPrice", 10032, 0, 1361, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 11421, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    s = ""
    s = s & "Private Sub Quantity_AfterUpdate()" & vbCrLf
    s = s & "    PurLineChanged Me, ""Quantity""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub UnitCost_AfterUpdate()" & vbCrLf
    s = s & "    PurLineChanged Me, ""UnitCost""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub LineDiscount_AfterUpdate()" & vbCrLf
    s = s & "    PurLineChanged Me, ""LineDiscount""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub NewSellingPrice_AfterUpdate()" & vbCrLf
    s = s & "    PurLineChanged Me, ""NewSellingPrice""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub UnitID_AfterUpdate()" & vbCrLf
    s = s & "    PurLineChanged Me, ""UnitID""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    PurRemoveLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPurchaseLines", s
    Exit Sub
EH:
    AbortForm "frmPurchaseLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPurchaseInvoice()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPurchaseInvoice", "فاتورة مشتريات", "", 18994, 9242, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 18994, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE896), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "فاتورة مشتريات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "التكلفة بدون ضريبة  |  F9 حفظ  |  F5 فاتورة جديدة  |  F4 بحث بالاسم  |  F2 الباركود", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtBarcode", "", 227, 1304, 4536, 567)
    c.FontSize = 16
    c.OnKeyDown = EP
    Set c = AddLabel("lblBarcode", "الباركود أو كود المنتج (Enter)", 227, 992, 4536, 284, 9, False, CLR_MUTED, "txtBarcode", 0)
    Set c = AddText("txtQty", "", 4933, 1304, 1134, 567)
    c.FontSize = 16
    SetCtlProp c, "Format", "#,##0.###"
    SetCtlProp c, "DefaultValue", "1"
    Set c = AddLabel("lblQty", "الكمية", 4933, 992, 1134, 284, 9, False, CLR_MUTED, "txtQty", 0)
    Set c = AddCombo("cboProduct", "", 8108, 1304, 4139, 567, "SELECT ProductID, ProductName & ' - ' & ProductCode AS Item, PurchasePrice FROM Products WHERE IsActive <> 0 ORDER BY ProductName", 3, "0;3402;737")
    c.FontSize = 13
    c.AfterUpdate = EP
    Set c = AddLabel("lblProduct", "أو ابحث باسم المنتج (F4)", 8108, 992, 4139, 284, 9, False, CLR_MUTED, "cboProduct", 0)
    Set c = AddCombo("cboWarehouse", "", 6237, 1304, 1701, 567, "", 2, "0;1701")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblWarehouse", "المخزن المستلم", 6237, 992, 1701, 284, 9, False, CLR_MUTED, "cboWarehouse", 0)
    Set c = AddLabel("lblCol1", "#", 255, 2041, 510, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الصنف", 793, 2041, 2126, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "الوحدة", 2947, 2041, 1021, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "الكمية", 3996, 2041, 1077, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "تكلفة الوحدة", 5101, 2041, 1304, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "الخصم", 6433, 2041, 1077, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol7", "الإجمالي", 7538, 2041, 1418, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol8", "سعر البيع", 8984, 2041, 1247, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol9", "سعر بيع جديد", 10259, 2041, 1361, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmPurchaseLines", 227, 2410, 12020, 5273)
    Set c = AddLabel("lblStatus", " ", 227, 7796, 12020, 397, 11, True, CLR_MUTED, "", 0)
    Set c = AddButton("btnSave", "حفظ (F9)", 227, 8448, 1814, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnNewInvoice", "فاتورة جديدة (F5)", 2154, 8448, 2155, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnReturn", "مرتجع مشتريات", 4422, 8448, 1928, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPayment", "سند صرف", 6463, 8448, 1474, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnNewProduct", "منتج جديد", 8050, 8448, 1588, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLastInvoice", "آخر فاتورة", 9751, 8448, 1588, 624, "secondary")
    c.OnClick = EP
    Set c = AddCombo("cboSupplier", "", 12474, 1304, 6294, 454, "SELECT s.SupplierID, s.SupplierName FROM [@Suppliers] AS s WHERE s.IsActive <> 0 ORDER BY s.SupplierName", 2, "0;5670")
    c.AfterUpdate = EP
    Set c = AddLabel("lblSupplier", "المورد *", 12474, 992, 6294, 284, 9, False, CLR_MUTED, "cboSupplier", 0)
    Set c = AddLabel("lblSupplierInfo", " ", 12474, 1786, 6294, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("txtSupplierInvoiceNo", "", 12474, 2438, 3033, 454)
    Set c = AddLabel("lblSupplierInvoiceNo", "رقم فاتورة المورد", 12474, 2126, 3033, 284, 9, False, CLR_MUTED, "txtSupplierInvoiceNo", 0)
    Set c = AddText("txtInvoiceDate", "", 15735, 2438, 3033, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblInvoiceDate", "تاريخ الفاتورة", 15735, 2126, 3033, 284, 9, False, CLR_MUTED, "txtInvoiceDate", 0)
    Set c = AddCombo("cboPaymentType", "", 12474, 3260, 3033, 454, "CASH;نقدي;CREDIT;آجل", 2, "0;2835")
    c.AfterUpdate = EP
    Set c = AddLabel("lblPaymentType", "نوع الشراء", 12474, 2948, 3033, 284, 9, False, CLR_MUTED, "cboPaymentType", 0)
    Set c = AddCombo("cboPaymentMethod", "", 15735, 3260, 3033, 454, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 ORDER BY p.SortOrder", 2, "0;2835")
    Set c = AddLabel("lblPaymentMethod", "طريقة الدفع", 15735, 2948, 3033, 284, 9, False, CLR_MUTED, "cboPaymentMethod", 0)
    Set c = AddText("txtInvoiceDiscount", "", 12474, 4082, 3033, 454)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblInvoiceDiscount", "خصم على الفاتورة (بدون ضريبة)", 12474, 3770, 3033, 284, 9, False, CLR_MUTED, "txtInvoiceDiscount", 0)
    Set c = AddCheck("chkChargeVAT", "", 15735, 4167)
    c.AfterUpdate = EP
    Set c = AddLabel("lblChargeVAT", "المورد يحتسب الضريبة", 16104, 4082, 2664, 454, 10, False, CLR_TEXT, "chkChargeVAT", 0)
    Set c = AddText("txtNotes", "", 12474, 4905, 3033, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 12474, 4593, 3033, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddCombo("cboCurrency", "", 15735, 4905, 1474, 454, "SELECT c.CurrencyCode, c.CurrencyCode & '  ' & c.CurrencyName AS CurrencyLabel FROM [@Currencies] AS c WHERE c.IsActive <> 0 ORDER BY c.SortOrder, c.CurrencyCode", 2, "680;2268")
    SetCtlProp c, "ListWidth", "5.5cm"
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblCurrency", "العملة *", 15735, 4593, 1474, 284, 9, False, CLR_MUTED, "cboCurrency", 0)
    Set c = AddText("txtRate", "", 17322, 4905, 1445, 454)
    SetCtlProp c, "Format", "0.0000"
    Set c = AddLabel("lblRate", "المعامل", 17322, 4593, 1445, 284, 9, False, CLR_MUTED, "txtRate", 0)
    Set c = AddRect("boxTotals", 12474, 5443, 6294, 2126, CLR_SURFACE)
    Set c = AddLabel("lblCapSubTotal", "المجموع قبل الخصم والضريبة", 12644, 5500, 3686, 340, 11, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblSubTotal", "0.00", 16386, 5500, 2211, 340, 12, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblCapDiscount", "الخصم", 12644, 5840, 3686, 340, 11, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblDiscount", "0.00", 16386, 5840, 2211, 340, 12, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblCapTax", "ضريبة المدخلات", 12644, 6180, 3686, 340, 11, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblTax", "0.00", 16386, 6180, 2211, 340, 12, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblCapTotal", "الإجمالي شامل الضريبة", 12644, 6606, 2835, 340, 12, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblTotal", "0.00", 15536, 6520, 3062, 567, 24, True, CLR_ACCENT, "", 3)
    Set c = AddLabel("lblItems", " ", 12644, 7173, 5954, 340, 10, False, CLR_MUTED, "", 2)
    Set c = AddText("txtPaid", "", 12474, 7938, 3033, 510)
    c.FontSize = 13
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblPaid", "المدفوع للمورد الآن", 12474, 7626, 3033, 284, 9, False, CLR_MUTED, "txtPaid", 0)
    Set c = AddLabel("lblRemaining", " ", 15735, 7966, 3033, 454, 12, True, CLR_WARNING, "", 0)
    Set c = AddButton("btnLabels", "طباعة الباركود", 12474, 8448, 2268, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 17067, 8448, 1701, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnKeyDown = EP
    m_frm.OnUnload = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    PurchaseLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    PurchaseKeyDown Me, KeyCode, Shift" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not PurchaseUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtBarcode_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    PurBarcodeKeyDown Me, KeyCode" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboProduct_AfterUpdate()" & vbCrLf
    s = s & "    PurProductPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboSupplier_AfterUpdate()" & vbCrLf
    s = s & "    PurSupplierChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboPaymentType_AfterUpdate()" & vbCrLf
    s = s & "    PurPaymentTypeChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtInvoiceDiscount_AfterUpdate()" & vbCrLf
    s = s & "    RecalcPurchase Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkChargeVAT_AfterUpdate()" & vbCrLf
    s = s & "    RecalcPurchase Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtPaid_AfterUpdate()" & vbCrLf
    s = s & "    RecalcPurchase Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SavePurchase Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNewInvoice_Click()" & vbCrLf
    s = s & "    NewPurchase Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReturn_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPurchaseReturn"", 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayment_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSupplierPayment"", 7, Me!cboSupplier.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNewProduct_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmProducts""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLastInvoice_Click()" & vbCrLf
    s = s & "    PurShowLast Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCurrency_AfterUpdate()" & vbCrLf
    s = s & "    PurCurrencyPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLabels_Click()" & vbCrLf
    s = s & "    LabelsFromPurchaseScreen Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,18994,850,0,1000,0,0;cboProduct,8108,1304,4139,567,0,1000,0,0;subLines,227,2410,12020,5273,0,1000,0,1000;lblStatus,227,7796,12020,397,0,1000,1000,0;btnSave,227,8448,1814,624,0,0,1000,0;btnNewInvoice,2154,8448,2155,624,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnReturn,4422,8448,1928,624,0,0,1000,0;btnPayment,6463,8448,1474,624,0,0,1000,0;btnNewProduct,8050,8448,1588,624,0,0,1000,0;btnLastInvoice,9751,8448,1588,624,0,0,1000,0;cboSupplier,12474,1304,6294,454,1000,0,0,0;lblSupplier,12474,992,6294,284,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblSupplierInfo,12474,1786,6294,284,1000,0,0,0;txtSupplierInvoiceNo,12474,2438,3033,454,1000,0,0,0;lblSupplierInvoiceNo,12474,2126,3033,284,1000,0,0,0;txtInvoiceDate,15735,2438,3033,454,1000,0,0,0;lblInvoiceDate,15735,2126,3033,284,1000,0,0,0;cboPaymentType,12474,3260,3033,454,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblPaymentType,12474,2948,3033,284,1000,0,0,0;cboPaymentMethod,15735,3260,3033,454,1000,0,0,0;lblPaymentMethod,15735,2948,3033,284,1000,0,0,0;txtInvoiceDiscount,12474,4082,3033,454,1000,0,0,0;lblInvoiceDiscount,12474,3770,3033,284,1000,0,0,0;chkChargeVAT,15735,4167,284,284,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblChargeVAT,16104,4082,2664,454,1000,0,0,0;txtNotes,12474,4905,3033,454,1000,0,0,0;lblNotes,12474,4593,3033,284,1000,0,0,0;cboCurrency,15735,4905,1474,454,1000,0,0,0;lblCurrency,15735,4593,1474,284,1000,0,0,0;txtRate,17322,4905,1445,454,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblRate,17322,4593,1445,284,1000,0,0,0;boxTotals,12474,5443,6294,2126,1000,0,0,0;lblCapSubTotal,12644,5500,3686,340,1000,0,0,0;lblSubTotal,16386,5500,2211,340,1000,0,0,0;lblCapDiscount,12644,5840,3686,340,1000,0,0,0;lblDiscount,16386,5840,2211,340,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblCapTax,12644,6180,3686,340,1000,0,0,0;lblTax,16386,6180,2211,340,1000,0,0,0;lblCapTotal,12644,6606,2835,340,1000,0,0,0;lblTotal,15536,6520,3062,567,1000,0,0,0;lblItems,12644,7173,5954,340,1000,0,0,0;txtPaid,12474,7938,3033,510,1000,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblPaid,12474,7626,3033,284,1000,0,1000,0;lblRemaining,15735,7966,3033,454,1000,0,1000,0;btnLabels,12474,8448,2268,624,1000,0,1000,0;btnClose,17067,8448,1701,624,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 18994, 9242, 0, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPurchaseInvoice", s
    Exit Sub
EH:
    AbortForm "frmPurchaseInvoice", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPurchaseReturnLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPurchaseReturnLines", "أسطر مرتجع المشتريات", "SELECT * FROM tmpPurchaseReturnLines ORDER BY PurchaseDetailID", 14855, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddText("ProductName", "ProductName", 28, 0, 4536, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("BoughtQty", "BoughtQty", 4592, 0, 1418, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("ReturnedQty", "ReturnedQty", 6038, 0, 1418, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("AvailableQty", "AvailableQty", 7484, 0, 1418, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("InStock", "InStock", 8930, 0, 1418, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("ReturnQty", "ReturnQty", 10376, 0, 1588, 425)
    c.FontBold = True
    SetCtlProp c, "Format", "#,##0.###"
    c.AfterUpdate = EP
    Set c = AddText("ReturnAmount", "ReturnAmount", 11992, 0, 1928, 425)
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    s = ""
    s = s & "Private Sub ReturnQty_AfterUpdate()" & vbCrLf
    s = s & "    PurReturnLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPurchaseReturnLines", s
    Exit Sub
EH:
    AbortForm "frmPurchaseReturnLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPurchaseReturn()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPurchaseReturn", "مرتجع مشتريات", "", 15309, 9639, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE896), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "مرتجع مشتريات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "اختر فاتورة الشراء ثم حدد الكميات التي تعود للمورد", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtInvoiceID", "", 14742, 57, 340, 227)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtInvoiceNo", "", 227, 1304, 2835, 454)
    c.FontSize = 12
    c.AfterUpdate = EP
    Set c = AddLabel("lblInvoiceNo", "رقمنا (PUR-) أو رقم فاتورة المورد", 227, 992, 2835, 284, 9, False, CLR_MUTED, "txtInvoiceNo", 0)
    Set c = AddButton("btnFind", "بحث", 3175, 1304, 1134, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblInvoiceInfo", " ", 4479, 1361, 10603, 397, 10, False, CLR_TEXT, "", 0)
    Set c = AddLabel("lblCol1", "الصنف", 255, 1956, 4536, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الكمية المشتراة", 4819, 1956, 1418, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "مرتجع سابقًا", 6265, 1956, 1418, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "المتاح للإرجاع", 7711, 1956, 1418, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "الرصيد الحالي", 9157, 1956, 1418, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "الكمية المرتجعة", 10603, 1956, 1588, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol7", "قيمة المرتجع", 12219, 1956, 1928, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subReturnLines", "frmPurchaseReturnLines", 227, 2296, 14855, 4309)
    Set c = AddText("txtReason", "", 227, 7002, 6577, 454)
    Set c = AddLabel("lblReason", "سبب الإرجاع *", 227, 6690, 6577, 284, 9, False, CLR_MUTED, "txtReason", 0)
    Set c = AddCombo("cboRefundType", "", 6974, 7002, 3742, 454, "CREDIT;خصم من رصيد المورد;CASH;استرداد نقدي من المورد", 2, "0;3402")
    Set c = AddLabel("lblRefundType", "طريقة الاسترداد", 6974, 6690, 3742, 284, 9, False, CLR_MUTED, "cboRefundType", 0)
    Set c = AddCombo("cboPaymentMethod", "", 10886, 7002, 4196, 454, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 ORDER BY p.SortOrder", 2, "0;3402")
    Set c = AddLabel("lblPaymentMethod", "طريقة الاستلام", 10886, 6690, 4196, 284, 9, False, CLR_MUTED, "cboPaymentMethod", 0)
    Set c = AddLabel("lblReturnTotalCap", "قيمة المرتجع:", 227, 7711, 2268, 454, 13, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblReturnTotal", "0.00", 2552, 7598, 3402, 624, 20, True, CLR_DANGER, "", 0)
    Set c = AddButton("btnReturnAll", "إرجاع الكل", 227, 8675, 1814, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSaveReturn", "حفظ المرتجع", 2154, 8675, 2041, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSaveReturnPrint", "حفظ وطباعة", 4308, 8675, 2041, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 8675, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    PurReturnLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtInvoiceNo_AfterUpdate()" & vbCrLf
    s = s & "    PurReturnFind Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnFind_Click()" & vbCrLf
    s = s & "    PurReturnFind Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReturnAll_Click()" & vbCrLf
    s = s & "    PurReturnAll Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveReturn_Click()" & vbCrLf
    s = s & "    SavePurchaseReturn Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveReturnPrint_Click()" & vbCrLf
    s = s & "    SavePurchaseReturn Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPurchaseReturn", s
    Exit Sub
EH:
    AbortForm "frmPurchaseReturn", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSupplierPayment()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSupplierPayment", "سند صرف", "", 9072, 5783, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 9072, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE77B), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "سند صرف", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تسجيل دفعة لمورد من حسابه", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboSupplier", "", 227, 1361, 8618, 454, "SELECT s.SupplierID, s.SupplierName FROM [@Suppliers] AS s WHERE s.IsActive <> 0 ORDER BY s.SupplierName", 2, "0;5670")
    c.AfterUpdate = EP
    Set c = AddLabel("lblSupplier", "المورد", 227, 1049, 8618, 284, 9, False, CLR_MUTED, "cboSupplier", 0)
    Set c = AddLabel("lblBalance", " ", 227, 1871, 8618, 340, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtAmount", "", 227, 2608, 2495, 510)
    c.FontSize = 14
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblAmount", "المبلغ *", 227, 2296, 2495, 284, 9, False, CLR_MUTED, "txtAmount", 0)
    Set c = AddCombo("cboCurrency", "", 2835, 2608, 1474, 510, "SELECT c.CurrencyCode, c.CurrencyCode & '  ' & c.CurrencyName AS CurrencyLabel FROM [@Currencies] AS c WHERE c.IsActive <> 0 ORDER BY c.SortOrder, c.CurrencyCode", 2, "680;2268")
    SetCtlProp c, "ListWidth", "5.5cm"
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblCurrency", "العملة *", 2835, 2296, 1474, 284, 9, False, CLR_MUTED, "cboCurrency", 0)
    Set c = AddText("txtRate", "", 4422, 2608, 1361, 510)
    SetCtlProp c, "Format", "0.0000"
    Set c = AddLabel("lblRate", "المعامل", 4422, 2296, 1361, 284, 9, False, CLR_MUTED, "txtRate", 0)
    Set c = AddCombo("cboPaymentMethod", "", 5897, 2608, 2948, 510, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 ORDER BY p.SortOrder", 2, "0;3402")
    Set c = AddLabel("lblPaymentMethod", "طريقة الدفع", 5897, 2296, 2948, 284, 9, False, CLR_MUTED, "cboPaymentMethod", 0)
    Set c = AddText("txtNotes", "", 227, 3515, 8618, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 227, 3203, 8618, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnSave", "حفظ السند", 227, 4763, 1928, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSavePrint", "حفظ وطباعة", 2268, 4763, 1928, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 7371, 4763, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    SupplierPaymentLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboSupplier_AfterUpdate()" & vbCrLf
    s = s & "    SupplierPaymentChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCurrency_AfterUpdate()" & vbCrLf
    s = s & "    CurrencyPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SaveSupplierPayment Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSavePrint_Click()" & vbCrLf
    s = s & "    SaveSupplierPayment Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSupplierPayment", s
    Exit Sub
EH:
    AbortForm "frmSupplierPayment", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPurchaseView()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPurchaseView", "فاتورة شراء", "", 15309, 8845, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE896), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "فاتورة شراء", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "عرض فقط - التصحيح يكون بمرتجع مشتريات", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtInvoiceID", "", 14742, 57, 340, 227)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtSupplierID", "", 14345, 57, 340, 227)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblHeader", " ", 227, 1021, 14855, 397, 10, False, CLR_TEXT, "", 0)
    Set c = AddList("lstLines", 227, 1531, 14855, 3742, 7, "567;5103;1418;1984;1418;1701;2268", True)
    Set c = AddLabel("lblReturnsCap", "المرتجعات على هذه الفاتورة (نقر مزدوج للطباعة)", 227, 5386, 6804, 312, 10, True, CLR_MUTED, "", 0)
    Set c = AddList("lstReturns", 227, 5727, 14855, 1304, 5, "0;2268;2835;1984;6804", True)
    c.OnDblClick = EP
    Set c = AddLabel("lblTotals", " ", 227, 7144, 14855, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnPrint", "طباعة", 227, 7881, 1474, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReturn", "مرتجع", 1814, 7881, 1474, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPayment", "سند صرف", 3401, 7881, 1588, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLabels", "طباعة الباركود", 5102, 7881, 1928, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLandedCosts", "تكاليف الاستيراد", 7143, 7881, 1928, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAttachments", "المرفقات", 9184, 7881, 1474, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 7881, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    PurchaseViewLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstReturns_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    PrintPurchaseDocument ""RETURN"", Me!lstReturns.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintPurchaseDocument ""PURCHASE"", Me!txtInvoiceID.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReturn_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPurchaseReturn"", 7, Me!txtInvoiceID.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayment_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSupplierPayment"", 7, Me!txtSupplierID.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLabels_Click()" & vbCrLf
    s = s & "    LabelsForPurchase Me!txtInvoiceID.Value, Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLandedCosts_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmLandedCosts"", 0, ""P"" & Me!txtInvoiceID.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAttachments_Click()" & vbCrLf
    s = s & "    OpenAttachments ""PURCHASE"", Me!txtInvoiceID.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPurchaseView", s
    Exit Sub
EH:
    AbortForm "frmPurchaseView", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmInventory()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmInventory", "المخزون", "", 18994, 9355, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 18994, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7B8), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المخزون", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "أرصدة المنتجات وحركاتها، والرصيد الافتتاحي والإضافة والخصم اليدوي", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtSearch", "", 227, 1304, 3969, 454)
    c.AfterUpdate = EP
    Set c = AddLabel("lblSearch", "بحث بالاسم أو الكود أو الباركود", 227, 992, 3969, 284, 9, False, CLR_MUTED, "txtSearch", 0)
    Set c = AddCombo("cboCategory", "", 4366, 1304, 2608, 454, "SELECT c.CategoryID, c.CategoryName FROM [@Categories] AS c ORDER BY c.CategoryName", 2, "0;2552")
    c.AfterUpdate = EP
    Set c = AddLabel("lblCategory", "التصنيف", 4366, 992, 2608, 284, 9, False, CLR_MUTED, "cboCategory", 0)
    Set c = AddCheck("chkLowOnly", "", 7144, 1389)
    c.AfterUpdate = EP
    Set c = AddLabel("lblLowOnly", "منخفضة المخزون فقط", 7513, 1304, 2239, 454, 10, False, CLR_TEXT, "chkLowOnly", 0)
    Set c = AddButton("btnRefresh", "تحديث", 9866, 1287, 1134, 482, "secondary")
    c.OnClick = EP
    Set c = AddList("lstProducts", 227, 1984, 11680, 5613, 8, "0;1361;3686;1701;1134;1134;1247;1304", True)
    c.AfterUpdate = EP
    c.OnDblClick = EP
    Set c = AddLabel("lblInvTotals", " ", 227, 7711, 11680, 340, 10, True, CLR_MUTED, "", 0)
    Set c = AddButton("btnStockCount", "الجرد", 227, 8221, 1247, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPurchase", "فاتورة مشتريات", 1587, 8221, 2041, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPurchaseOrders", "أوامر الشراء", 3741, 8221, 1928, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStockReport", "تقرير المخزون", 5782, 8221, 1814, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLabels", "طباعة باركود", 7709, 8221, 1928, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnWarehouses", "المخازن", 9750, 8221, 1247, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnTransfer", "تحويل مخزني", 11110, 8221, 1701, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStockDocs", "صرف واستلام", 12924, 8221, 1701, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStockNotes", "الأذونات", 14738, 8221, 1247, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAssembly", "التجميع", 16098, 8221, 1247, 624, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblProductName", "اختر منتجًا من القائمة", 12134, 1304, 6634, 454, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblProductStock", " ", 12134, 1786, 6634, 340, 10, False, CLR_TEXT, "", 0)
    Set c = AddLabel("lblManualCap", "حركة يدوية على المنتج المحدد", 12134, 2268, 4593, 340, 11, True, CLR_MUTED, "", 0)
    Set c = AddButton("btnBatches", "التشغيلات والانتهاء", 16840, 2240, 1928, 369, "secondary")
    c.OnClick = EP
    Set c = AddCombo("cboMoveType", "", 12134, 2977, 3175, 454, "SELECT t.TransactionTypeID, t.TypeName FROM [@TransactionTypes] AS t WHERE t.IsManual <> 0 ORDER BY t.TransactionTypeID", 2, "0;2835")
    c.AfterUpdate = EP
    Set c = AddLabel("lblMoveType", "نوع الحركة", 12134, 2665, 3175, 284, 9, False, CLR_MUTED, "cboMoveType", 0)
    Set c = AddText("txtMoveQty", "", 15479, 2977, 1531, 454)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblMoveQty", "الكمية", 15479, 2665, 1531, 284, 9, False, CLR_MUTED, "txtMoveQty", 0)
    Set c = AddText("txtMoveCost", "", 17180, 2977, 1588, 454)
    SetCtlProp c, "Format", "#,##0.00##"
    Set c = AddLabel("lblMoveCost", "تكلفة الوحدة", 17180, 2665, 1588, 284, 9, False, CLR_MUTED, "txtMoveCost", 0)
    Set c = AddText("txtMoveNotes", "", 12134, 3799, 3062, 454)
    Set c = AddLabel("lblMoveNotes", "السبب / ملاحظات", 12134, 3487, 3062, 284, 9, False, CLR_MUTED, "txtMoveNotes", 0)
    Set c = AddCombo("cboWarehouse", "", 15309, 3799, 1758, 454, "", 2, "0;1701")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblWarehouse", "المخزن", 15309, 3487, 1758, 284, 9, False, CLR_MUTED, "cboWarehouse", 0)
    Set c = AddButton("btnPostMove", "حفظ الحركة", 17180, 3782, 1588, 482, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblMovesCap", "آخر حركات المنتج", 12134, 4451, 2552, 340, 11, True, CLR_MUTED, "", 0)
    Set c = AddButton("btnSerials", "الأرقام التسلسلية", 16840, 4394, 1928, 369, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnVariants", "المقاسات والألوان", 14799, 4394, 1928, 369, "secondary")
    c.OnClick = EP
    Set c = AddList("lstMoves", 12134, 4820, 6634, 3232, 5, "1474;1474;1021;1134;1361", True)
    Set c = AddButton("btnClose", "إغلاق", 17407, 8221, 1361, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    InventoryLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_AfterUpdate()" & vbCrLf
    s = s & "    InventoryRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCategory_AfterUpdate()" & vbCrLf
    s = s & "    InventoryRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkLowOnly_AfterUpdate()" & vbCrLf
    s = s & "    InventoryRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstProducts_AfterUpdate()" & vbCrLf
    s = s & "    InventoryProductPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstProducts_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    OpenScreen ""frmProducts"", 0, Me!lstProducts.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboMoveType_AfterUpdate()" & vbCrLf
    s = s & "    InventoryMoveTypeChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboWarehouse_AfterUpdate()" & vbCrLf
    s = s & "    InventoryProductPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRefresh_Click()" & vbCrLf
    s = s & "    InventoryRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockCount_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmStockCount"", 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPurchase_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPurchaseInvoice"", 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPurchaseOrders_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPurchaseOrder""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockReport_Click()" & vbCrLf
    s = s & "    OpenReportOrQuery ""rptStockBalance"", ""StockBalanceQuery"", """"" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLabels_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmBarcodeLabels"", 0, Me!lstProducts.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnWarehouses_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmWarehouses""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTransfer_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmStockTransfer""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockDocs_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmStockDocument""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockNotes_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmStockNote""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAssembly_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAssembly"", 0, Nz(Me!lstProducts.Value, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBatches_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmBatches"", 0, Nz(Me!lstProducts.Value, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPostMove_Click()" & vbCrLf
    s = s & "    PostInventoryMove Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSerials_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSerials"", 0, Nz(Me!lstProducts.Value, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnVariants_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmProductVariants"", 0, Nz(Me!lstProducts.Value, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,18994,850,0,1000,0,0;lstProducts,227,1984,11680,5613,0,1000,0,1000;lblInvTotals,227,7711,11680,340,0,1000,1000,0;btnStockCount,227,8221,1247,624,0,0,1000,0;btnPurchase,1587,8221,2041,624,0,0,1000,0;btnPurchaseOrders,3741,8221,1928,624,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnStockReport,5782,8221,1814,624,0,0,1000,0;btnLabels,7709,8221,1928,624,0,0,1000,0;btnWarehouses,9750,8221,1247,624,0,0,1000,0;btnTransfer,11110,8221,1701,624,0,0,1000,0;btnStockDocs,12924,8221,1701,624,1000,0,1000,0;btnStockNotes,14738,8221,1247,624,1000,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnAssembly,16098,8221,1247,624,1000,0,1000,0;lblProductName,12134,1304,6634,454,1000,0,0,0;lblProductStock,12134,1786,6634,340,1000,0,0,0;lblManualCap,12134,2268,4593,340,1000,0,0,0;btnBatches,16840,2240,1928,369,1000,0,0,0;cboMoveType,12134,2977,3175,454,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblMoveType,12134,2665,3175,284,1000,0,0,0;txtMoveQty,15479,2977,1531,454,1000,0,0,0;lblMoveQty,15479,2665,1531,284,1000,0,0,0;txtMoveCost,17180,2977,1588,454,1000,0,0,0;lblMoveCost,17180,2665,1588,284,1000,0,0,0;txtMoveNotes,12134,3799,3062,454,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblMoveNotes,12134,3487,3062,284,1000,0,0,0;cboWarehouse,15309,3799,1758,454,1000,0,0,0;lblWarehouse,15309,3487,1758,284,1000,0,0,0;btnPostMove,17180,3782,1588,482,1000,0,0,0;lblMovesCap,12134,4451,2552,340,1000,0,0,0;btnSerials,16840,4394,1928,369,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";btnVariants,14799,4394,1928,369,1000,0,0,0;lstMoves,12134,4820,6634,3232,1000,0,0,1000;btnClose,17407,8221,1361,624,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 18994, 9355, -1757, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmInventory", s
    Exit Sub
EH:
    AbortForm "frmInventory", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmStockCountLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmStockCountLines", "أسطر الجرد", "SELECT d.StockCountDetailID, d.StockCountID, d.ProductID, d.SystemQuantity, d.ActualQuantity, d.Difference, d.UnitCost, d.DifferenceValue, d.Notes, p.ProductCode, p.ProductName, p.Barcode FROM StockCountDetails AS d INNER JOIN Products AS p ON d.ProductID = p.ProductID WHERE d.StockCountID = 0 ORDER BY p.ProductName", 18541, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddText("ProductCode", "ProductCode", 28, 0, 1474, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("ProductName", "ProductName", 1530, 0, 4876, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("SystemQuantity", "SystemQuantity", 6434, 0, 1701, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("ActualQuantity", "ActualQuantity", 8163, 0, 1701, 425)
    c.FontBold = True
    SetCtlProp c, "Format", "#,##0.###"
    c.AfterUpdate = EP
    Set c = AddText("Difference", "Difference", 9892, 0, 1701, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("DifferenceValue", "DifferenceValue", 11621, 0, 1814, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("Notes", "Notes", 13463, 0, 4196, 425)
    s = ""
    s = s & "Private Sub ActualQuantity_AfterUpdate()" & vbCrLf
    s = s & "    CountLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmStockCountLines", s
    Exit Sub
EH:
    AbortForm "frmStockCountLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmStockCount()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmStockCount", "الجرد", "", 18994, 9355, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 18994, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8EF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الجرد", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "ابدأ جردًا، أدخل الكمية الفعلية أو امسح الباركود، ثم رحّل الفروقات", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboCount", "", 227, 1304, 5103, 454, "SELECT c.StockCountID, c.CountNumber, c.CountDate, IIf(c.Status = 'OPEN', 'مفتوح', IIf(c.Status = 'POSTED', 'مُرحّل', 'ملغى')) AS StatusName, w.WarehouseName FROM StockCounts AS c LEFT JOIN [@Warehouses] AS w ON c.WarehouseID = w.WarehouseID ORDER BY c.StockCountID DESC", 5, "0;1474;1588;1021;1474")
    SetCtlProp c, "ListWidth", "11.8cm"
    c.AfterUpdate = EP
    Set c = AddLabel("lblCount", "جلسة الجرد (الأحدث أولًا)", 227, 992, 5103, 284, 9, False, CLR_MUTED, "cboCount", 0)
    Set c = AddCombo("cboCategory", "", 5500, 1304, 2835, 454, "SELECT c.CategoryID, c.CategoryName FROM [@Categories] AS c ORDER BY c.CategoryName", 2, "0;2835")
    Set c = AddLabel("lblCategory", "تصنيف الجرد الجديد (فارغ = الكل)", 5500, 992, 2835, 284, 9, False, CLR_MUTED, "cboCategory", 0)
    Set c = AddCombo("cboWarehouse", "", 8505, 1304, 2041, 454, "", 2, "0;1984")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblWarehouse", "مخزن الجرد الجديد", 8505, 992, 2041, 284, 9, False, CLR_MUTED, "cboWarehouse", 0)
    Set c = AddButton("btnNewCount", "جرد جديد", 10716, 1287, 1701, 482, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblCountInfo", " ", 12587, 1304, 6180, 454, 10, True, CLR_TEXT, "", 0)
    Set c = AddText("txtCountBarcode", "", 227, 2183, 3969, 454)
    c.FontSize = 12
    c.OnKeyDown = EP
    Set c = AddLabel("lblCountBarcode", "امسح الباركود (يضيف 1) أو 3*الكود", 227, 1871, 3969, 284, 9, False, CLR_MUTED, "txtCountBarcode", 0)
    Set c = AddCheck("chkDiffOnly", "", 4366, 2268)
    c.AfterUpdate = EP
    Set c = AddLabel("lblDiffOnly", "الفروقات فقط", 4735, 2183, 1672, 454, 10, False, CLR_TEXT, "chkDiffOnly", 0)
    Set c = AddButton("btnRefreshSystem", "تحديث الكميات المسجلة", 6577, 2166, 2608, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblCol1", "الكود", 255, 2778, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "المنتج", 1757, 2778, 4876, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "الكمية المسجلة", 6661, 2778, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "الكمية الفعلية", 8390, 2778, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "الفرق", 10119, 2778, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "قيمة الفرق", 11848, 2778, 1814, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol7", "ملاحظات", 13690, 2778, 4196, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subCountLines", "frmStockCountLines", 227, 3118, 18541, 4394)
    Set c = AddLabel("lblCountSummary", " ", 227, 7626, 18541, 397, 11, True, CLR_MUTED, "", 0)
    Set c = AddButton("btnPostCount", "ترحيل الجرد", 227, 8221, 1928, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnCancelCount", "إلغاء الجرد", 2268, 8221, 1701, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnCountReport", "طباعة الجرد", 4082, 8221, 1928, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 17066, 8221, 1701, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    StockCountLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCount_AfterUpdate()" & vbCrLf
    s = s & "    StockCountPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtCountBarcode_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    CountBarcodeKeyDown Me, KeyCode" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkDiffOnly_AfterUpdate()" & vbCrLf
    s = s & "    CountFilterChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNewCount_Click()" & vbCrLf
    s = s & "    NewStockCount Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRefreshSystem_Click()" & vbCrLf
    s = s & "    CountRefreshSystem Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPostCount_Click()" & vbCrLf
    s = s & "    PostCountScreen Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCancelCount_Click()" & vbCrLf
    s = s & "    CancelCountScreen Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCountReport_Click()" & vbCrLf
    s = s & "    PrintStockCount Me!cboCount.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,18994,850,0,1000,0,0;lblCountInfo,12587,1304,6180,454,0,1000,0,0;subCountLines,227,3118,18541,4394,0,1000,0,1000;lblCountSummary,227,7626,18541,397,0,1000,1000,0;btnPostCount,227,8221,1928,624,0,0,1000,0;btnCancelCount,2268,8221,1701,624,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnCountReport,4082,8221,1928,624,0,0,1000,0;btnClose,17066,8221,1701,624,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 18994, 9355, -2919, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmStockCount", s
    Exit Sub
EH:
    AbortForm "frmStockCount", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmStockTransferLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmStockTransferLines", "أسطر التحويل", "SELECT * FROM StockTransferLines WHERE StockTransferID = 0", 11680, 425, False, True, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("ProductID", "ProductID", 28, 0, 5670, 425, "SELECT p.ProductID, p.ProductCode & '  ' & p.ProductName AS Item FROM Products AS p WHERE p.TrackStock <> 0 AND p.IsActive <> 0 ORDER BY p.ProductName", 2, "0;5557")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddText("Quantity", "Quantity", 5726, 0, 1701, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("UnitCost", "UnitCost", 7455, 0, 1701, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00##"
    Set c = AddText("txtValue", "=Nz([Quantity],0)*Nz([UnitCost],0)", 9184, 0, 1928, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 11140, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    TransferLineBeforeUpdate Me, Cancel" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    TransferLineAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    TransferRemoveLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmStockTransferLines", s
    Exit Sub
EH:
    AbortForm "frmStockTransferLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmStockTransfer()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmStockTransfer", "التحويل بين المخازن", "", 12134, 9299, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12134, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7B8), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "التحويل بين المخازن", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "مسودة بالأصناف، ثم «ترحيل»: تُخصم من المرسِل وتُضاف للمستلم، أو تبقى بالطريق حتى يستلمها", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboTransfer", "", 227, 1304, 6804, 454, "", 6, "0;1361;1247;1701;1701;1021")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblTransfer", "التحويل (الأحدث أولًا)", 227, 992, 6804, 284, 9, False, CLR_MUTED, "cboTransfer", 0)
    Set c = AddCombo("cboFrom", "", 227, 2155, 2381, 454, "", 2, "0;2268")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblFrom", "من مخزن", 227, 1843, 2381, 284, 9, False, CLR_MUTED, "cboFrom", 0)
    Set c = AddCombo("cboTo", "", 2722, 2155, 2381, 454, "", 2, "0;2268")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblTo", "إلى مخزن", 2722, 1843, 2381, 284, 9, False, CLR_MUTED, "cboTo", 0)
    Set c = AddText("txtNotes", "", 5216, 2155, 4536, 454)
    Set c = AddLabel("lblNotes", "ملاحظات التحويل الجديد", 5216, 1843, 4536, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnNew", "تحويل جديد", 9866, 2138, 2041, 482, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblInfo", " ", 227, 2778, 11680, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCol1", "الصنف", 255, 3260, 5670, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الكمية المحوَّلة", 5953, 3260, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "تكلفة الوحدة", 7682, 3260, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "قيمة السطر", 9411, 3260, 1928, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmStockTransferLines", 227, 3600, 11680, 4309)
    Set c = AddButton("btnSend", "ترحيل (إرسال)", 227, 8222, 2041, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReceive", "تأكيد الاستلام", 2381, 8222, 2041, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUnpost", "إلغاء الترحيل", 4535, 8222, 1928, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف المسودة", 6576, 8222, 1814, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 10433, 8222, 1474, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    TransferLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboTransfer_AfterUpdate()" & vbCrLf
    s = s & "    TransferShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    TransferNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSend_Click()" & vbCrLf
    s = s & "    TransferAction Me, ""SEND""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReceive_Click()" & vbCrLf
    s = s & "    TransferAction Me, ""RECEIVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnpost_Click()" & vbCrLf
    s = s & "    TransferAction Me, ""UNPOST""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    TransferAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmStockTransfer", s
    Exit Sub
EH:
    AbortForm "frmStockTransfer", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmStockDocumentLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmStockDocumentLines", "أسطر السند المخزني", "SELECT * FROM StockDocumentLines WHERE StockDocumentID = 0", 11680, 425, False, True, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("ProductID", "ProductID", 28, 0, 5670, 425, "SELECT p.ProductID, p.ProductCode & '  ' & p.ProductName AS Item FROM Products AS p WHERE p.TrackStock <> 0 AND p.IsActive <> 0 ORDER BY p.ProductName", 2, "0;5557")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddText("Quantity", "Quantity", 5726, 0, 1701, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("UnitCost", "UnitCost", 7455, 0, 1701, 425)
    SetCtlProp c, "Format", "#,##0.00##"
    Set c = AddText("txtValue", "=Nz([Quantity],0)*Nz([UnitCost],0)", 9184, 0, 1928, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 11140, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    StockDocLineBeforeUpdate Me, Cancel" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    StockDocLineAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    StockDocRemoveLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmStockDocumentLines", s
    Exit Sub
EH:
    AbortForm "frmStockDocumentLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmStockDocument()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmStockDocument", "سندات الصرف والاستلام المخزني", "", 12134, 9299, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12134, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7B8), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "سندات الصرف والاستلام المخزني", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "صرف أصناف لقسم أو صالة إنتاج أو للهالك، أو استلامها منهم: مسودة، ثم «ترحيل» يحرك المخزون والقيد", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboDoc", "", 227, 1304, 7938, 454, "", 7, "0;1361;1247;907;1928;1588;907")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblDoc", "السند (الأحدث أولًا)", 227, 992, 7938, 284, 9, False, CLR_MUTED, "cboDoc", 0)
    Set c = AddButton("btnParties", "الجهات", 9866, 1287, 2041, 482, "secondary")
    c.OnClick = EP
    Set c = AddCombo("cboType", "", 227, 2155, 1814, 454, "ISSUE;صرف لجهة;RECEIPT;استلام من جهة", 2, "0;1701")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblType", "نوع السند الجديد", 227, 1843, 1814, 284, 9, False, CLR_MUTED, "cboType", 0)
    Set c = AddCombo("cboWarehouse", "", 2155, 2155, 2041, 454, "", 2, "0;1928")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblWarehouse", "المخزن", 2155, 1843, 2041, 284, 9, False, CLR_MUTED, "cboWarehouse", 0)
    Set c = AddCombo("cboParty", "", 4309, 2155, 2495, 454, "", 2, "0;2381")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblParty", "الجهة", 4309, 1843, 2495, 284, 9, False, CLR_MUTED, "cboParty", 0)
    Set c = AddText("txtNotes", "", 6917, 2155, 2835, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 6917, 1843, 2835, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnNew", "سند جديد", 9866, 2138, 2041, 482, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblInfo", " ", 227, 2778, 11680, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCol1", "الصنف", 255, 3260, 5670, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الكمية", 5953, 3260, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "تكلفة الوحدة", 7682, 3260, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "قيمة السطر", 9411, 3260, 1928, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmStockDocumentLines", 227, 3600, 11680, 4309)
    Set c = AddButton("btnPost", "ترحيل", 227, 8222, 2041, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUnpost", "إلغاء الترحيل", 2381, 8222, 1928, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف المسودة", 4422, 8222, 1814, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 10433, 8222, 1474, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    StockDocLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboDoc_AfterUpdate()" & vbCrLf
    s = s & "    StockDocShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnParties_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmStockParties""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    StockDocNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPost_Click()" & vbCrLf
    s = s & "    StockDocAction Me, ""POST""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnpost_Click()" & vbCrLf
    s = s & "    StockDocAction Me, ""UNPOST""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    StockDocAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmStockDocument", s
    Exit Sub
EH:
    AbortForm "frmStockDocument", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmStockNoteLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmStockNoteLines", "أسطر إذن التسليم أو الاستلام", "SELECT * FROM StockNoteLines WHERE StockNoteID = 0", 11680, 425, False, True, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("ProductID", "ProductID", 28, 0, 4423, 425, "SELECT p.ProductID, p.ProductCode & '  ' & p.ProductName AS Item FROM Products AS p WHERE p.TrackStock <> 0 AND p.IsActive <> 0 ORDER BY p.ProductName", 2, "0;4309")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddText("Quantity", "Quantity", 4479, 0, 1474, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("UnitPrice", "UnitPrice", 5981, 0, 1701, 425)
    SetCtlProp c, "Format", "#,##0.00##"
    Set c = AddText("UnitCost", "UnitCost", 7710, 0, 1474, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00##"
    Set c = AddText("txtValue", "=Nz([Quantity],0)*Nz([UnitPrice],0)", 9212, 0, 1814, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 11054, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    StockNoteLineBeforeUpdate Me, Cancel" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    StockNoteLineAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    StockNoteRemoveLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmStockNoteLines", s
    Exit Sub
EH:
    AbortForm "frmStockNoteLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmStockNote()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmStockNote", "أذونات التسليم والاستلام", "", 12134, 10206, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12134, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7B8), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "أذونات التسليم والاستلام", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تسليم أصناف لعميل أو استلامها من مورد قبل الفاتورة: «ترحيل» يحرك المخزون، ثم «إنشاء الفاتورة» منه", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboNote", "", 227, 1304, 9412, 454, "", 7, "0;1361;1247;907;2608;1588;1474")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblNote", "الإذن (الأحدث أولًا)", 227, 992, 9412, 284, 9, False, CLR_MUTED, "cboNote", 0)
    Set c = AddCombo("cboType", "", 227, 2155, 2268, 454, "DELIVERY;إذن تسليم لعميل;RECEIPT;إذن استلام من مورد", 2, "0;2155")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblType", "نوع الإذن الجديد", 227, 1843, 2268, 284, 9, False, CLR_MUTED, "cboType", 0)
    Set c = AddCombo("cboWarehouse", "", 2608, 2155, 1928, 454, "", 2, "0;1814")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblWarehouse", "المخزن", 2608, 1843, 1928, 284, 9, False, CLR_MUTED, "cboWarehouse", 0)
    Set c = AddCombo("cboParty", "", 4649, 2155, 2608, 454, "", 2, "0;2495")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblParty", "العميل / المورد", 4649, 1843, 2608, 284, 9, False, CLR_MUTED, "cboParty", 0)
    Set c = AddText("txtNotes", "", 7371, 2155, 2381, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 7371, 1843, 2381, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnNew", "إذن جديد", 9866, 2138, 2041, 482, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblInfo", " ", 227, 2778, 11680, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCol1", "الصنف", 255, 3260, 4423, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الكمية", 4706, 3260, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "السعر في الفاتورة", 6208, 3260, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "التكلفة", 7937, 3260, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "قيمة السطر", 9439, 3260, 1814, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmStockNoteLines", 227, 3600, 11680, 3969)
    Set c = AddCombo("cboPayType", "", 227, 7995, 1701, 454, "CASH;نقدي;CREDIT;آجل", 2, "0;1588")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblPayType", "دفع الفاتورة", 227, 7683, 1701, 284, 9, False, CLR_MUTED, "cboPayType", 0)
    Set c = AddText("txtSupplierRef", "", 2041, 7995, 2268, 454)
    Set c = AddLabel("lblSupplierRef", "رقم فاتورة المورد", 2041, 7683, 2268, 284, 9, False, CLR_MUTED, "txtSupplierRef", 0)
    Set c = AddCheck("chkVat", "", 4423, 8080)
    Set c = AddLabel("lblVat", "بضريبة القيمة المضافة", 4792, 7995, 2012, 454, 10, False, CLR_TEXT, "chkVat", 0)
    Set c = AddButton("btnInvoice", "إنشاء الفاتورة", 6917, 7978, 2268, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPost", "ترحيل", 227, 9129, 2041, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUnpost", "إلغاء الترحيل", 2381, 9129, 1928, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف المسودة", 4422, 9129, 1814, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnOrder", "أصل الإذن", 6349, 9129, 1474, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 10433, 9129, 1474, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    StockNoteLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboNote_AfterUpdate()" & vbCrLf
    s = s & "    StockNoteShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboType_AfterUpdate()" & vbCrLf
    s = s & "    StockNoteTypeChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    StockNoteNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnInvoice_Click()" & vbCrLf
    s = s & "    StockNoteAction Me, ""INVOICE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPost_Click()" & vbCrLf
    s = s & "    StockNoteAction Me, ""POST""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnpost_Click()" & vbCrLf
    s = s & "    StockNoteAction Me, ""UNPOST""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    StockNoteAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOrder_Click()" & vbCrLf
    s = s & "    StockNoteOpenOrder Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmStockNote", s
    Exit Sub
EH:
    AbortForm "frmStockNote", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmLogin()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmLogin", "تسجيل الدخول", "", 9072, 5443, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 9072, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "تسجيل الدخول", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "نظام إدارة المحل", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblStoreName", " ", 227, 992, 8618, 425, 13, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtUsername", "", 227, 1758, 8618, 510)
    c.FontSize = 13
    c.OnKeyDown = EP
    Set c = AddLabel("lblUsername", "اسم المستخدم", 227, 1446, 8618, 284, 9, False, CLR_MUTED, "txtUsername", 0)
    Set c = AddText("txtPassword", "", 227, 2608, 8618, 510)
    c.FontSize = 13
    SetCtlProp c, "InputMask", "Password"
    c.OnKeyDown = EP
    Set c = AddLabel("lblPassword", "كلمة المرور", 227, 2296, 8618, 284, 9, False, CLR_MUTED, "txtPassword", 0)
    Set c = AddLabel("lblMessage", " ", 227, 3204, 8618, 680, 10, True, CLR_DANGER, "", 0)
    Set c = AddButton("btnLogin", "دخول", 227, 4196, 3062, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnExit", "خروج", 5783, 4196, 3062, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    LoginLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtUsername_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    LoginKeyDown Me, KeyCode, False" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtPassword_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    LoginKeyDown Me, KeyCode, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLogin_Click()" & vbCrLf
    s = s & "    DoLogin Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnExit_Click()" & vbCrLf
    s = s & "    LoginExit" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmLogin", s
    Exit Sub
EH:
    AbortForm "frmLogin", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmChangePassword()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmChangePassword", "كلمة المرور", "", 9072, 5897, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 9072, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "كلمة المرور", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تغيير أو تعيين كلمة المرور", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblFor", " ", 227, 992, 8618, 369, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtOld", "", 227, 1729, 8618, 482)
    c.FontSize = 12
    SetCtlProp c, "InputMask", "Password"
    Set c = AddLabel("lblOld", "كلمة المرور الحالية", 227, 1417, 8618, 284, 9, False, CLR_MUTED, "txtOld", 0)
    Set c = AddText("txtNew", "", 227, 2551, 8618, 482)
    c.FontSize = 12
    SetCtlProp c, "InputMask", "Password"
    Set c = AddLabel("lblNew", "كلمة المرور الجديدة", 227, 2239, 8618, 284, 9, False, CLR_MUTED, "txtNew", 0)
    Set c = AddText("txtConfirm", "", 227, 3373, 8618, 482)
    c.FontSize = 12
    SetCtlProp c, "InputMask", "Password"
    Set c = AddLabel("lblConfirm", "تأكيد كلمة المرور الجديدة", 227, 3061, 8618, 284, 9, False, CLR_MUTED, "txtConfirm", 0)
    Set c = AddCheck("chkMustChange", "", 227, 4196)
    Set c = AddLabel("lblMustChange", "يغيّرها المستخدم عند أول دخول (كلمة مؤقتة)", 596, 4111, 8249, 454, 10, False, CLR_TEXT, "chkMustChange", 0)
    Set c = AddLabel("lblRules", "6 أحرف على الأقل، ولا تساوي اسم المستخدم", 227, 4593, 8618, 312, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnSave", "حفظ", 227, 5103, 3062, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnCancel", "إلغاء", 5783, 5103, 3062, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ChangePasswordLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SaveChangedPassword Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCancel_Click()" & vbCrLf
    s = s & "    CancelChangePassword Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmChangePassword", s
    Exit Sub
EH:
    AbortForm "frmChangePassword", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmRolePermLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmRolePermLines", "صلاحيات الدور", "SELECT * FROM tmpRolePermissions ORDER BY SortOrder", 8392, 397, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddCheck("Granted", "Granted", 339, 68)
    Set c = AddText("PermissionName", "PermissionName", 963, 0, 5386, 397)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("ModuleName", "ModuleName", 6377, 0, 1928, 397)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    s = ""
    FinishForm "frmRolePermLines", s
    Exit Sub
EH:
    AbortForm "frmRolePermLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmRoles()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmRoles", "الأدوار والصلاحيات", "", 9072, 9072, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 9072, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الأدوار والصلاحيات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "حدد ما يستطيع كل دور فعله", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboRole", "", 227, 1304, 3969, 454, "SELECT r.RoleID, r.RoleName FROM [@Roles] AS r ORDER BY r.RoleID", 2, "0;3402")
    c.AfterUpdate = EP
    Set c = AddLabel("lblRole", "الدور", 227, 992, 3969, 284, 9, False, CLR_MUTED, "cboRole", 0)
    Set c = AddLabel("lblRoleInfo", " ", 4366, 1332, 4479, 397, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCol1", "ممنوحة", 255, 1956, 907, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الصلاحية", 1190, 1956, 5386, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "القسم", 6604, 1956, 1928, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subPermissions", "frmRolePermLines", 227, 2296, 8392, 5443)
    Set c = AddLabel("lblLockedNote", " ", 227, 7825, 8618, 340, 9, True, CLR_WARNING, "", 0)
    Set c = AddButton("btnSaveRole", "حفظ الصلاحيات", 227, 8278, 2155, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnAll", "تحديد الكل", 2495, 8278, 1701, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnNone", "إلغاء الكل", 4309, 8278, 1701, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 7371, 8278, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    RolesLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboRole_AfterUpdate()" & vbCrLf
    s = s & "    RolePicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveRole_Click()" & vbCrLf
    s = s & "    SaveRolePermissions Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAll_Click()" & vbCrLf
    s = s & "    RoleSelectAll Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNone_Click()" & vbCrLf
    s = s & "    RoleSelectAll Me, False" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmRoles", s
    Exit Sub
EH:
    AbortForm "frmRoles", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmUserScreenLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmUserScreenLines", "شاشات المستخدم", "SELECT * FROM tmpUserScreens ORDER BY SortOrder", 11113, 397, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddCheck("CanOpen", "CanOpen", 254, 68)
    c.AfterUpdate = EP
    Set c = AddText("ScreenTitle", "ScreenTitle", 793, 0, 3175, 397)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("ModuleName", "ModuleName", 3996, 0, 1361, 397)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddCheck("CanAdd", "CanAdd", 5781, 68)
    c.AfterUpdate = EP
    Set c = AddCheck("CanEdit", "CanEdit", 6745, 68)
    c.AfterUpdate = EP
    Set c = AddCheck("CanDelete", "CanDelete", 7567, 68)
    c.AfterUpdate = EP
    Set c = AddText("ActionsNote", "ActionsNote", 8134, 0, 2977, 397)
    c.FontSize = 9
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    s = ""
    s = s & "Private Sub CanOpen_AfterUpdate()" & vbCrLf
    s = s & "    UserScreenLineChanged Me, ""CanOpen""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub CanAdd_AfterUpdate()" & vbCrLf
    s = s & "    UserScreenLineChanged Me, ""CanAdd""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub CanEdit_AfterUpdate()" & vbCrLf
    s = s & "    UserScreenLineChanged Me, ""CanEdit""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub CanDelete_AfterUpdate()" & vbCrLf
    s = s & "    UserScreenLineChanged Me, ""CanDelete""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmUserScreenLines", s
    Exit Sub
EH:
    AbortForm "frmUserScreenLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmUserScreens()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmUserScreens", "صلاحيات الشاشات", "", 11567, 9866, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 11567, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "صلاحيات الشاشات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الشاشات التي يفتحها كل مستخدم، والإضافة والتعديل والحذف في كل شاشة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboUser", "", 227, 1304, 4536, 454, "SELECT e.EmployeeID, e.EmployeeName & '  (' & e.Username & ')', r.RoleName FROM Employees AS e INNER JOIN [@Roles] AS r ON e.RoleID = r.RoleID WHERE e.IsDeveloper = 0 ORDER BY e.EmployeeName", 3, "0;3402;1418")
    c.AfterUpdate = EP
    Set c = AddLabel("lblUser", "المستخدم", 227, 992, 4536, 284, 9, False, CLR_MUTED, "cboUser", 0)
    Set c = AddLabel("lblUserInfo", " ", 4933, 1332, 6407, 397, 9, False, CLR_MUTED, "", 0)
    Set c = AddCheck("chkCustom", "", 227, 1956)
    c.AfterUpdate = EP
    Set c = AddLabel("lblCustom", "صلاحيات شاشات خاصة بهذا المستخدم (بدل صلاحيات دوره)", 595, 1871, 10745, 454, 10, True, CLR_TEXT, "chkCustom", 0)
    Set c = AddLabel("lblCol1", "فتح", 255, 2438, 737, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الشاشة", 1020, 2438, 3175, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "القسم", 4223, 2438, 1361, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "إضافة / حفظ", 5612, 2438, 1077, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "تعديل", 6717, 2438, 794, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "حذف", 7539, 2438, 794, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol7", "ما ينطبق عليها", 8361, 2438, 2977, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subScreens", "frmUserScreenLines", 227, 2778, 11113, 5443)
    Set c = AddLabel("lblNote", " ", 227, 8278, 11113, 567, 9, True, CLR_WARNING, "", 0)
    Set c = AddButton("btnSaveScreens", "حفظ", 227, 9015, 1588, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnFromRole", "من صلاحيات الدور", 1928, 9015, 2155, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAll", "كل الشاشات", 4196, 9015, 1701, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnNone", "إلغاء الكل", 6010, 9015, 1588, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 9866, 9015, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    UserScreensLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboUser_AfterUpdate()" & vbCrLf
    s = s & "    UserScreensPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkCustom_AfterUpdate()" & vbCrLf
    s = s & "    UserScreensCustomChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveScreens_Click()" & vbCrLf
    s = s & "    SaveUserScreens Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnFromRole_Click()" & vbCrLf
    s = s & "    UserScreensFromRole Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAll_Click()" & vbCrLf
    s = s & "    UserScreensAll Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNone_Click()" & vbCrLf
    s = s & "    UserScreensAll Me, False" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmUserScreens", s
    Exit Sub
EH:
    AbortForm "frmUserScreens", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmActivation()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmActivation", "تفعيل البرنامج", "", 10773, 9979, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 10773, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE713), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "تفعيل البرنامج", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "يعمل البرنامج على الأجهزة المفعّلة فقط بكود من المبرمج", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblState", " ", 227, 1049, 10319, 454, 13, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtMachineID", "", 227, 1928, 5103, 510)
    c.FontSize = 14
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    Set c = AddLabel("lblMachineID", "رقم هذا الجهاز (أرسله للمبرمج)", 227, 1616, 5103, 284, 9, False, CLR_MUTED, "txtMachineID", 0)
    Set c = AddButton("btnCopyID", "نسخ الرقم", 5443, 1928, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddText("txtCode", "", 227, 2835, 5103, 510)
    c.FontSize = 14
    Set c = AddLabel("lblCode", "كود التفعيل", 227, 2523, 5103, 284, 9, False, CLR_MUTED, "txtCode", 0)
    Set c = AddButton("btnActivate", "تفعيل هذا الجهاز", 5443, 2835, 2495, 510, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblListCap", "الأجهزة المفعّلة", 227, 3572, 6804, 340, 10, True, CLR_MUTED, "", 0)
    Set c = AddList("lstMachines", 227, 3941, 10319, 2041, 4, "0;2835;3118;2268", True)
    c.RowSource = Tr("SELECT ActivationID, ComputerName AS [الجهاز], MachineID AS [رقم الجهاز], ActivatedAt AS [تاريخ التفعيل] FROM Activations ORDER BY ActivatedAt")
    Set c = AddButton("btnRemove", "إلغاء تفعيل الجهاز المحدد", 227, 6095, 3175, 510, "danger")
    c.OnClick = EP
    Set c = AddRect("boxDeveloper", 227, 6776, 10319, 2126, CLR_SURFACE)
    SetCtlProp c, "BorderColor", CLR_BORDER
    Set c = AddLabel("lblDevCap", "للمبرمج: توليد كود تفعيل لجهاز عميل", 397, 6861, 9979, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtForMachine", "", 397, 7569, 4196, 482)
    c.FontSize = 12
    Set c = AddLabel("lblForMachine", "رقم جهاز العميل", 397, 7257, 4196, 284, 9, False, CLR_MUTED, "txtForMachine", 0)
    Set c = AddButton("btnGenerate", "توليد الكود", 4706, 7569, 1701, 482, "primary")
    c.OnClick = EP
    Set c = AddText("txtGenerated", "", 6520, 7569, 3856, 482)
    c.FontSize = 12
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    Set c = AddLabel("lblGenerated", "كود التفعيل", 6520, 7257, 3856, 284, 9, False, CLR_MUTED, "txtGenerated", 0)
    Set c = AddButton("btnClose", "إغلاق", 9072, 9185, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ActivationLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCopyID_Click()" & vbCrLf
    s = s & "    CopyMachineID Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnActivate_Click()" & vbCrLf
    s = s & "    ActivateThisMachine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    RemoveSelectedActivation Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnGenerate_Click()" & vbCrLf
    s = s & "    GenerateActivationCode Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmActivation", s
    Exit Sub
EH:
    AbortForm "frmActivation", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmBackup()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmBackup", "النسخ الاحتياطي", "", 11340, 8392, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 11340, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8B7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "النسخ الاحتياطي", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "نسخة من ملف البيانات بالتاريخ والوقت، والاستعادة عند الحاجة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblDataFile", " ", 227, 1021, 10886, 340, 9, False, CLR_TEXT, "", 0)
    Set c = AddLabel("lblFolder", " ", 227, 1418, 7654, 340, 9, False, CLR_TEXT, "", 0)
    Set c = AddButton("btnChooseFolder", "تغيير المجلد", 7995, 1372, 1474, 425, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnOpenFolder", "فتح المجلد", 9639, 1372, 1474, 425, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblLast", " ", 227, 1871, 10886, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnBackupNow", "نسخة احتياطية الآن", 227, 2325, 3062, 624, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblListCap", "النسخ الموجودة (الأحدث أولًا)", 227, 3147, 6804, 340, 10, True, CLR_MUTED, "", 0)
    Set c = AddList("lstBackups", 227, 3515, 10886, 3686, 3, "5670;2835;1984", True)
    c.RowSourceType = "Value List"
    Set c = AddButton("btnRestore", "استعادة النسخة المحددة", 227, 7484, 3062, 567, "danger")
    c.OnClick = EP
    Set c = AddButton("btnDevMode", "وضع المطوّر", 3402, 7484, 2041, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSqlServer", "SQL Server", 5556, 7484, 1701, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnOfficeSync", "مهام المكتب", 7370, 7484, 1701, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 9639, 7484, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    BackupLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnChooseFolder_Click()" & vbCrLf
    s = s & "    BackupChooseFolder Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpenFolder_Click()" & vbCrLf
    s = s & "    BackupOpenFolder" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBackupNow_Click()" & vbCrLf
    s = s & "    BackupRun Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRestore_Click()" & vbCrLf
    s = s & "    BackupRestoreSelected Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDevMode_Click()" & vbCrLf
    s = s & "    DeveloperModeFromApp" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSqlServer_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSqlServer"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOfficeSync_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmOfficeSync"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmBackup", s
    Exit Sub
EH:
    AbortForm "frmBackup", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmLabelLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmLabelLines", "أسطر الملصقات", "", 10773, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddText("ProductName", "ProductName", 28, 0, 4876, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("LabelCode", "LabelCode", 4932, 0, 2495, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("Price", "Price", 7455, 0, 1361, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("Copies", "Copies", 8844, 0, 1361, 425)
    c.FontBold = True
    SetCtlProp c, "Format", "0"
    c.AfterUpdate = EP
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 10233, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    Set c = AddText("LineNo", "LineNo", 10716, 0, 28, 425)
    SetCtlProp c, "Visible", False
    m_frm.OnOpen = EP
    s = ""
    s = s & "Private Sub Form_Open(Cancel As Integer)" & vbCrLf
    s = s & "    LabelLinesOpen Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Copies_AfterUpdate()" & vbCrLf
    s = s & "    LabelCopiesChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    RemoveLabelLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmLabelLines", s
    Exit Sub
EH:
    AbortForm "frmLabelLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmBarcodeLabels()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmBarcodeLabels", "طباعة ملصقات الباركود", "", 11340, 8278, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 11340, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8EC), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "طباعة ملصقات الباركود", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "امسح الباركود أو اختر الصنف بالاسم، وحدد عدد الملصقات  |  Enter للإضافة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtBarcode", "", 227, 1304, 3402, 510)
    c.FontSize = 14
    c.OnKeyDown = EP
    Set c = AddLabel("lblBarcode", "الباركود أو كود المنتج (Enter)", 227, 992, 3402, 284, 9, False, CLR_MUTED, "txtBarcode", 0)
    Set c = AddText("txtCopies", "", 3799, 1304, 1247, 510)
    c.FontSize = 14
    SetCtlProp c, "Format", "0"
    SetCtlProp c, "DefaultValue", "1"
    Set c = AddLabel("lblCopies", "عدد الملصقات", 3799, 992, 1247, 284, 9, False, CLR_MUTED, "txtCopies", 0)
    Set c = AddCombo("cboProduct", "", 5216, 1304, 5897, 510, "SELECT ProductID, ProductName, SellingPrice FROM Products WHERE IsActive <> 0 ORDER BY ProductName", 3, "0;4536;1134")
    c.FontSize = 12
    c.AfterUpdate = EP
    Set c = AddLabel("lblProduct", "أو اختر المنتج بالاسم", 5216, 992, 5897, 284, 9, False, CLR_MUTED, "cboProduct", 0)
    Set c = AddLabel("lblCol1", "الصنف", 255, 2013, 4876, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الباركود المطبوع", 5159, 2013, 2495, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "السعر", 7682, 2013, 1361, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "عدد الملصقات", 9071, 2013, 1361, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmLabelLines", 227, 2381, 10886, 4309)
    Set c = AddLabel("lblStatus", " ", 227, 6804, 10886, 340, 11, True, CLR_MUTED, "", 0)
    Set c = AddButton("btnPreview", "معاينة", 227, 7428, 1588, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة", 1928, 7428, 1588, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnClear", "مسح القائمة", 3629, 7428, 1701, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSettings", "إعدادات الملصق", 5443, 7428, 1928, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 9639, 7428, 1474, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    LabelsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtBarcode_KeyDown(KeyCode As Integer, Shift As Integer)" & vbCrLf
    s = s & "    LabelBarcodeKeyDown Me, KeyCode" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboProduct_AfterUpdate()" & vbCrLf
    s = s & "    LabelProductPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPreview_Click()" & vbCrLf
    s = s & "    PrintLabels Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintLabels Me, False" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClear_Click()" & vbCrLf
    s = s & "    ClearLabels Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSettings_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmLabelSettings""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,11340,850,0,1000,0,0;cboProduct,5216,1304,5897,510,0,1000,0,0;subLines,227,2381,10886,4309,0,1000,0,1000;lblStatus,227,6804,10886,340,0,1000,1000,0;btnPreview,227,7428,1588,624,0,0,1000,0;btnPrint,1928,7428,1588,624,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnClear,3629,7428,1701,624,0,0,1000,0;btnSettings,5443,7428,1928,624,0,0,1000,0;btnClose,9639,7428,1474,624,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 11340, 8278, -2834, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmBarcodeLabels", s
    Exit Sub
EH:
    AbortForm "frmBarcodeLabels", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmTouchLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmTouchLines", "أسطر الطلب", "SELECT * FROM tmpPOSLines ORDER BY LineNo", 6237, 652, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 28, 17, 510, 618, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    Set c = AddText("LineTotal", "LineTotal", 566, 0, 1191, 652)
    c.FontSize = 12
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddButton("btnPlus", "+", 1785, 17, 567, 618, "secondary")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddText("Quantity", "Quantity", 2380, 0, 624, 652)
    c.FontSize = 16
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddButton("btnMinus", "-", 3032, 17, 567, 618, "secondary")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddText("ProductName", "ProductName", 3627, 0, 2495, 652)
    c.FontSize = 12
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    s = ""
    s = s & "Private Sub btnPlus_Click()" & vbCrLf
    s = s & "    TouchQtyStep Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnMinus_Click()" & vbCrLf
    s = s & "    TouchQtyStep Me, -1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    RemoveCurrentLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmTouchLines", s
    Exit Sub
EH:
    AbortForm "frmTouchLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmTouchPOS()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmTouchPOS", "نقطة بيع المطعم", "", 18994, 9299, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 18994, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7BF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "نقطة بيع المطعم", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "اختر الفئة ثم الصنف  |  + و - لتعديل الكمية  |  نقدي أو بطاقة للدفع", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnClose", "إغلاق", 17463, 170, 1361, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnReprint", "إعادة طباعة آخر فاتورة", 14685, 170, 2665, 510, "secondary")
    c.OnClick = EP
    Set c = AddText("txtBarcode", "", 9072, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtQty", "", 9270, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtInvoiceDiscount", "", 9468, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtTendered", "", 9666, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtNotes", "", 9864, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtOrderType", "", 10062, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddCombo("cboPaymentType", "", 10260, 57, 170, 170, "CASH;نقدي;CREDIT;آجل", 2, "0;2835")
    SetCtlProp c, "Visible", False
    Set c = AddCombo("cboPaymentMethod", "", 10458, 57, 170, 170, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 ORDER BY p.SortOrder", 2, "0;2835")
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblChange", " ", 10656, 57, 170, 170, 10, False, CLR_TEXT, "", 0)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblLastInvoice", " ", 10854, 57, 170, 170, 10, False, CLR_TEXT, "", 0)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblCustomerInfo", " ", 11052, 57, 170, 170, 10, False, CLR_TEXT, "", 0)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblOrderTitle", " ", 170, 936, 6237, 340, 13, True, CLR_PRIMARY, "", 3)
    Set c = AddButton("btnTypeDelivery", "توصيل", 170, 1304, 2041, 737, "secondary")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddButton("btnTypeTakeaway", "سفري", 2268, 1304, 2041, 737, "secondary")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddButton("btnTypeDineIn", "داخلي", 4366, 1304, 2041, 737, "secondary")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddCombo("cboTable", "", 3572, 2410, 2835, 567, "1;2;3;4;5;6;7;8;9;10;11;12;13;14;15;16;17;18;19;20;21;22;23;24;25;26;27;28;29;30;31;32;33;34;35;36;37;38;39;40", 1, "1701")
    c.FontSize = 16
    SetCtlProp c, "LimitToList", False
    c.AfterUpdate = EP
    Set c = AddLabel("lblTable", "رقم الطاولة", 3572, 2098, 2835, 284, 9, False, CLR_MUTED, "cboTable", 0)
    Set c = AddLabel("lblTakeaway", "طلب سفري: يُغلَّف ويُسلَّم للعميل", 170, 2410, 6237, 567, 14, True, CLR_MUTED, "", 2)
    Set c = AddCombo("cboCustomer", "", 3345, 2410, 3062, 482, "SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c ORDER BY c.CustomerName", 2, "0;5670")
    c.FontSize = 12
    c.AfterUpdate = EP
    Set c = AddLabel("lblCustomer", "العميل (اختياري)", 3345, 2098, 3062, 284, 9, False, CLR_MUTED, "cboCustomer", 0)
    Set c = AddText("txtDeliveryPhone", "", 170, 2410, 3062, 482)
    c.FontSize = 14
    Set c = AddLabel("lblDeliveryPhone", "جوال التوصيل *", 170, 2098, 3062, 284, 9, False, CLR_MUTED, "txtDeliveryPhone", 0)
    Set c = AddText("txtDeliveryAddress", "", 170, 3204, 6237, 454)
    c.FontSize = 12
    Set c = AddLabel("lblDeliveryAddress", "عنوان التوصيل *", 170, 2949, 6237, 227, 9, False, CLR_MUTED, "txtDeliveryAddress", 0)
    Set c = AddLabel("lblCol2", "الإجمالي", 736, 3742, 1191, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "الكمية", 2550, 3742, 624, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "الصنف", 3797, 3742, 2495, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmTouchLines", 170, 4054, 6237, 2552)
    Set c = AddRect("boxTotals", 170, 6691, 6237, 1134, CLR_SURFACE)
    Set c = AddLabel("lblCapSubTotal", "قبل الخصم والضريبة", 4309, 6748, 2041, 255, 10, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblSubTotal", "0.00", 2835, 6748, 1418, 255, 11, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblCapDiscount", "الخصم", 4309, 7032, 2041, 255, 10, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblDiscount", "0.00", 2835, 7032, 1418, 255, 11, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblCapTax", "ضريبة القيمة المضافة", 4309, 7316, 2041, 255, 10, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblTax", "0.00", 2835, 7316, 1418, 255, 11, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblItems", " ", 2835, 7598, 3515, 215, 9, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblCapTotal", "الإجمالي شامل الضريبة", 283, 6719, 2438, 255, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblTotal", "0.00", 283, 7003, 2438, 737, 26, True, CLR_ACCENT, "", 2)
    Set c = AddLabel("lblStatus", " ", 170, 7881, 6237, 284, 11, True, CLR_MUTED, "", 0)
    Set c = AddButton("btnPayCash", "نقدي", 3969, 8222, 2438, 907, "primary")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddButton("btnPayCard", "مدى / بطاقة", 1531, 8222, 2381, 907, "nav")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddButton("btnCancelOrder", "إلغاء", 170, 8222, 1304, 907, "danger")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddLabel("lblCategoryTitle", " ", 6577, 936, 9356, 340, 14, True, CLR_TEXT, "", 3)
    Set c = AddRect("boxProd1", 13699, 1304, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip1", 13699, 1304, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd1", 13869, 1474, 1892, 851)
    Set c = AddLabel("lblProd1", " ", 13756, 2353, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice1", " ", 13756, 2636, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd1", " ", 13699, 1304, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd2", 11325, 1304, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip2", 11325, 1304, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd2", 11495, 1474, 1892, 851)
    Set c = AddLabel("lblProd2", " ", 11382, 2353, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice2", " ", 11382, 2636, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd2", " ", 11325, 1304, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd3", 8951, 1304, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip3", 8951, 1304, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd3", 9121, 1474, 1892, 851)
    Set c = AddLabel("lblProd3", " ", 9008, 2353, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice3", " ", 9008, 2636, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd3", " ", 8951, 1304, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd4", 6577, 1304, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip4", 6577, 1304, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd4", 6747, 1474, 1892, 851)
    Set c = AddLabel("lblProd4", " ", 6634, 2353, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice4", " ", 6634, 2636, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd4", " ", 6577, 1304, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd5", 13699, 3033, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip5", 13699, 3033, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd5", 13869, 3203, 1892, 851)
    Set c = AddLabel("lblProd5", " ", 13756, 4082, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice5", " ", 13756, 4365, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd5", " ", 13699, 3033, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd6", 11325, 3033, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip6", 11325, 3033, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd6", 11495, 3203, 1892, 851)
    Set c = AddLabel("lblProd6", " ", 11382, 4082, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice6", " ", 11382, 4365, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd6", " ", 11325, 3033, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd7", 8951, 3033, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip7", 8951, 3033, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd7", 9121, 3203, 1892, 851)
    Set c = AddLabel("lblProd7", " ", 9008, 4082, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice7", " ", 9008, 4365, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd7", " ", 8951, 3033, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd8", 6577, 3033, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip8", 6577, 3033, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd8", 6747, 3203, 1892, 851)
    Set c = AddLabel("lblProd8", " ", 6634, 4082, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice8", " ", 6634, 4365, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd8", " ", 6577, 3033, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd9", 13699, 4762, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip9", 13699, 4762, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd9", 13869, 4932, 1892, 851)
    Set c = AddLabel("lblProd9", " ", 13756, 5811, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice9", " ", 13756, 6094, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd9", " ", 13699, 4762, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd10", 11325, 4762, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip10", 11325, 4762, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd10", 11495, 4932, 1892, 851)
    Set c = AddLabel("lblProd10", " ", 11382, 5811, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice10", " ", 11382, 6094, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd10", " ", 11325, 4762, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd11", 8951, 4762, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip11", 8951, 4762, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd11", 9121, 4932, 1892, 851)
    Set c = AddLabel("lblProd11", " ", 9008, 5811, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice11", " ", 9008, 6094, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd11", " ", 8951, 4762, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd12", 6577, 4762, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip12", 6577, 4762, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd12", 6747, 4932, 1892, 851)
    Set c = AddLabel("lblProd12", " ", 6634, 5811, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice12", " ", 6634, 6094, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd12", " ", 6577, 4762, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd13", 13699, 6491, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip13", 13699, 6491, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd13", 13869, 6661, 1892, 851)
    Set c = AddLabel("lblProd13", " ", 13756, 7540, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice13", " ", 13756, 7823, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd13", " ", 13699, 6491, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd14", 11325, 6491, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip14", 11325, 6491, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd14", 11495, 6661, 1892, 851)
    Set c = AddLabel("lblProd14", " ", 11382, 7540, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice14", " ", 11382, 7823, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd14", " ", 11325, 6491, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd15", 8951, 6491, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip15", 8951, 6491, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd15", 9121, 6661, 1892, 851)
    Set c = AddLabel("lblProd15", " ", 9008, 7540, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice15", " ", 9008, 7823, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd15", " ", 8951, 6491, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd16", 6577, 6491, 2232, 1616, CLR_SURFACE)
    Set c = AddRect("boxProdStrip16", 6577, 6491, 2232, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd16", 6747, 6661, 1892, 851)
    Set c = AddLabel("lblProd16", " ", 6634, 7540, 2119, 284, 11, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice16", " ", 6634, 7823, 2119, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd16", " ", 6577, 6491, 2232, 1616, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddButton("btnProdNext", "التالي", 6577, 8222, 1701, 907, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblProdPage", " ", 8391, 8477, 5727, 397, 12, False, CLR_MUTED, "", 2)
    Set c = AddButton("btnProdPrev", "السابق", 14232, 8222, 1701, 907, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblCatHeader", "الفئات", 16103, 936, 2722, 340, 14, True, CLR_TEXT, "", 3)
    Set c = AddRect("boxCat1", 16103, 1304, 2722, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat1", 18003, 1372, 737, 743)
    Set c = AddLabel("lblCat1", " ", 16188, 1531, 1730, 425, 13, False, CLR_SURFACE, "", 3)
    Set c = AddButton("btnCat1", " ", 16103, 1304, 2722, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxCat2", 16103, 2268, 2722, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat2", 18003, 2336, 737, 743)
    Set c = AddLabel("lblCat2", " ", 16188, 2495, 1730, 425, 13, False, CLR_SURFACE, "", 3)
    Set c = AddButton("btnCat2", " ", 16103, 2268, 2722, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxCat3", 16103, 3232, 2722, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat3", 18003, 3300, 737, 743)
    Set c = AddLabel("lblCat3", " ", 16188, 3459, 1730, 425, 13, False, CLR_SURFACE, "", 3)
    Set c = AddButton("btnCat3", " ", 16103, 3232, 2722, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxCat4", 16103, 4196, 2722, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat4", 18003, 4264, 737, 743)
    Set c = AddLabel("lblCat4", " ", 16188, 4423, 1730, 425, 13, False, CLR_SURFACE, "", 3)
    Set c = AddButton("btnCat4", " ", 16103, 4196, 2722, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxCat5", 16103, 5160, 2722, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat5", 18003, 5228, 737, 743)
    Set c = AddLabel("lblCat5", " ", 16188, 5387, 1730, 425, 13, False, CLR_SURFACE, "", 3)
    Set c = AddButton("btnCat5", " ", 16103, 5160, 2722, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxCat6", 16103, 6124, 2722, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat6", 18003, 6192, 737, 743)
    Set c = AddLabel("lblCat6", " ", 16188, 6351, 1730, 425, 13, False, CLR_SURFACE, "", 3)
    Set c = AddButton("btnCat6", " ", 16103, 6124, 2722, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxCat7", 16103, 7088, 2722, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat7", 18003, 7156, 737, 743)
    Set c = AddLabel("lblCat7", " ", 16188, 7315, 1730, 425, 13, False, CLR_SURFACE, "", 3)
    Set c = AddButton("btnCat7", " ", 16103, 7088, 2722, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddButton("btnCatDown", "التالية", 16103, 8222, 1304, 907, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCatUp", "السابقة", 17520, 8222, 1304, 907, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnUnload = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    TouchLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not POSUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboTable_AfterUpdate()" & vbCrLf
    s = s & "    TableChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCustomer_AfterUpdate()" & vbCrLf
    s = s & "    DeliveryCustomerChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReprint_Click()" & vbCrLf
    s = s & "    ReprintLast Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTypeDelivery_Click()" & vbCrLf
    s = s & "    SetOrderType Me, ""DELIVERY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTypeTakeaway_Click()" & vbCrLf
    s = s & "    SetOrderType Me, ""TAKEAWAY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTypeDineIn_Click()" & vbCrLf
    s = s & "    SetOrderType Me, ""DINE_IN""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayCash_Click()" & vbCrLf
    s = s & "    TouchPayCash Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayCard_Click()" & vbCrLf
    s = s & "    TouchPayCard Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCancelOrder_Click()" & vbCrLf
    s = s & "    NewSale Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd1_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd2_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 2" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd3_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 3" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd4_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 4" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd5_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd6_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 6" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd7_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd8_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 8" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd9_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 9" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd10_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 10" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd11_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 11" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd12_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 12" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd13_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 13" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd14_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 14" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd15_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 15" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd16_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 16" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProdNext_Click()" & vbCrLf
    s = s & "    ProductPage Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProdPrev_Click()" & vbCrLf
    s = s & "    ProductPage Me, -1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat1_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat2_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 2" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat3_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 3" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat4_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 4" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat5_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat6_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 6" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat7_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCatDown_Click()" & vbCrLf
    s = s & "    CategoryPage Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCatUp_Click()" & vbCrLf
    s = s & "    CategoryPage Me, -1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,18994,850,0,1000,0,0;btnClose,17463,170,1361,510,1000,0,0,0;btnReprint,14685,170,2665,510,1000,0,0,0;subLines,170,4054,6237,2552,0,0,0,1000;boxTotals,170,6691,6237,1134,0,0,1000,0;lblCapSubTotal,4309,6748,2041,255,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblSubTotal,2835,6748,1418,255,0,0,1000,0;lblCapDiscount,4309,7032,2041,255,0,0,1000,0;lblDiscount,2835,7032,1418,255,0,0,1000,0;lblCapTax,4309,7316,2041,255,0,0,1000,0;lblTax,2835,7316,1418,255,0,0,1000,0;lblItems,2835,7598,3515,215,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblCapTotal,283,6719,2438,255,0,0,1000,0;lblTotal,283,7003,2438,737,0,0,1000,0;lblStatus,170,7881,6237,284,0,0,1000,0;btnPayCash,3969,8222,2438,907,0,0,1000,0;btnPayCard,1531,8222,2381,907,0,0,1000,0;btnCancelOrder,170,8222,1304,907,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblCategoryTitle,6577,936,9356,340,0,1000,0,0;boxProd1,13699,1304,2232,1616,750,250,0,250;boxProdStrip1,13699,1304,2232,102,750,250,0,250;imgProd1,13869,1474,1892,851,750,250,0,250;lblProd1,13756,2353,2119,284,750,250,0,250;lblPrice1,13756,2636,2119,255,750,250,0,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd1,13699,1304,2232,1616,750,250,0,250;boxProd2,11325,1304,2232,1616,500,250,0,250;boxProdStrip2,11325,1304,2232,102,500,250,0,250;imgProd2,11495,1474,1892,851,500,250,0,250;lblProd2,11382,2353,2119,284,500,250,0,250;lblPrice2,11382,2636,2119,255,500,250,0,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd2,11325,1304,2232,1616,500,250,0,250;boxProd3,8951,1304,2232,1616,250,250,0,250;boxProdStrip3,8951,1304,2232,102,250,250,0,250;imgProd3,9121,1474,1892,851,250,250,0,250;lblProd3,9008,2353,2119,284,250,250,0,250;lblPrice3,9008,2636,2119,255,250,250,0,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd3,8951,1304,2232,1616,250,250,0,250;boxProd4,6577,1304,2232,1616,0,250,0,250;boxProdStrip4,6577,1304,2232,102,0,250,0,250;imgProd4,6747,1474,1892,851,0,250,0,250;lblProd4,6634,2353,2119,284,0,250,0,250;lblPrice4,6634,2636,2119,255,0,250,0,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd4,6577,1304,2232,1616,0,250,0,250;boxProd5,13699,3033,2232,1616,750,250,250,250;boxProdStrip5,13699,3033,2232,102,750,250,250,250;imgProd5,13869,3203,1892,851,750,250,250,250;lblProd5,13756,4082,2119,284,750,250,250,250;lblPrice5,13756,4365,2119,255,750,250,250,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd5,13699,3033,2232,1616,750,250,250,250;boxProd6,11325,3033,2232,1616,500,250,250,250;boxProdStrip6,11325,3033,2232,102,500,250,250,250;imgProd6,11495,3203,1892,851,500,250,250,250;lblProd6,11382,4082,2119,284,500,250,250,250;lblPrice6,11382,4365,2119,255,500,250,250,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd6,11325,3033,2232,1616,500,250,250,250;boxProd7,8951,3033,2232,1616,250,250,250,250;boxProdStrip7,8951,3033,2232,102,250,250,250,250;imgProd7,9121,3203,1892,851,250,250,250,250;lblProd7,9008,4082,2119,284,250,250,250,250;lblPrice7,9008,4365,2119,255,250,250,250,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd7,8951,3033,2232,1616,250,250,250,250;boxProd8,6577,3033,2232,1616,0,250,250,250;boxProdStrip8,6577,3033,2232,102,0,250,250,250;imgProd8,6747,3203,1892,851,0,250,250,250;lblProd8,6634,4082,2119,284,0,250,250,250;lblPrice8,6634,4365,2119,255,0,250,250,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd8,6577,3033,2232,1616,0,250,250,250;boxProd9,13699,4762,2232,1616,750,250,500,250;boxProdStrip9,13699,4762,2232,102,750,250,500,250;imgProd9,13869,4932,1892,851,750,250,500,250;lblProd9,13756,5811,2119,284,750,250,500,250;lblPrice9,13756,6094,2119,255,750,250,500,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd9,13699,4762,2232,1616,750,250,500,250;boxProd10,11325,4762,2232,1616,500,250,500,250;boxProdStrip10,11325,4762,2232,102,500,250,500,250;imgProd10,11495,4932,1892,851,500,250,500,250;lblProd10,11382,5811,2119,284,500,250,500,250;lblPrice10,11382,6094,2119,255,500,250,500,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd10,11325,4762,2232,1616,500,250,500,250;boxProd11,8951,4762,2232,1616,250,250,500,250;boxProdStrip11,8951,4762,2232,102,250,250,500,250;imgProd11,9121,4932,1892,851,250,250,500,250;lblProd11,9008,5811,2119,284,250,250,500,250;lblPrice11,9008,6094,2119,255,250,250,500,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd11,8951,4762,2232,1616,250,250,500,250;boxProd12,6577,4762,2232,1616,0,250,500,250;boxProdStrip12,6577,4762,2232,102,0,250,500,250;imgProd12,6747,4932,1892,851,0,250,500,250;lblProd12,6634,5811,2119,284,0,250,500,250;lblPrice12,6634,6094,2119,255,0,250,500,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd12,6577,4762,2232,1616,0,250,500,250;boxProd13,13699,6491,2232,1616,750,250,750,250;boxProdStrip13,13699,6491,2232,102,750,250,750,250;imgProd13,13869,6661,1892,851,750,250,750,250;lblProd13,13756,7540,2119,284,750,250,750,250;lblPrice13,13756,7823,2119,255,750,250,750,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd13,13699,6491,2232,1616,750,250,750,250;boxProd14,11325,6491,2232,1616,500,250,750,250;boxProdStrip14,11325,6491,2232,102,500,250,750,250;imgProd14,11495,6661,1892,851,500,250,750,250;lblProd14,11382,7540,2119,284,500,250,750,250;lblPrice14,11382,7823,2119,255,500,250,750,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd14,11325,6491,2232,1616,500,250,750,250;boxProd15,8951,6491,2232,1616,250,250,750,250;boxProdStrip15,8951,6491,2232,102,250,250,750,250;imgProd15,9121,6661,1892,851,250,250,750,250;lblProd15,9008,7540,2119,284,250,250,750,250;lblPrice15,9008,7823,2119,255,250,250,750,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd15,8951,6491,2232,1616,250,250,750,250;boxProd16,6577,6491,2232,1616,0,250,750,250;boxProdStrip16,6577,6491,2232,102,0,250,750,250;imgProd16,6747,6661,1892,851,0,250,750,250;lblProd16,6634,7540,2119,284,0,250,750,250;lblPrice16,6634,7823,2119,255,0,250,750,250""" & vbCrLf
    s = s & "    spec = spec & "";btnProd16,6577,6491,2232,1616,0,250,750,250;btnProdNext,6577,8222,1701,907,0,0,1000,0;lblProdPage,8391,8477,5727,397,0,1000,1000,0;btnProdPrev,14232,8222,1701,907,1000,0,1000,0;lblCatHeader,16103,936,2722,340,1000,0,0,0;boxCat1,16103,1304,2722,879,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";imgCat1,18003,1372,737,743,1000,0,0,0;lblCat1,16188,1531,1730,425,1000,0,0,0;btnCat1,16103,1304,2722,879,1000,0,0,0;boxCat2,16103,2268,2722,879,1000,0,0,0;imgCat2,18003,2336,737,743,1000,0,0,0;lblCat2,16188,2495,1730,425,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";btnCat2,16103,2268,2722,879,1000,0,0,0;boxCat3,16103,3232,2722,879,1000,0,0,0;imgCat3,18003,3300,737,743,1000,0,0,0;lblCat3,16188,3459,1730,425,1000,0,0,0;btnCat3,16103,3232,2722,879,1000,0,0,0;boxCat4,16103,4196,2722,879,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";imgCat4,18003,4264,737,743,1000,0,0,0;lblCat4,16188,4423,1730,425,1000,0,0,0;btnCat4,16103,4196,2722,879,1000,0,0,0;boxCat5,16103,5160,2722,879,1000,0,0,0;imgCat5,18003,5228,737,743,1000,0,0,0;lblCat5,16188,5387,1730,425,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";btnCat5,16103,5160,2722,879,1000,0,0,0;boxCat6,16103,6124,2722,879,1000,0,0,0;imgCat6,18003,6192,737,743,1000,0,0,0;lblCat6,16188,6351,1730,425,1000,0,0,0;btnCat6,16103,6124,2722,879,1000,0,0,0;boxCat7,16103,7088,2722,879,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";imgCat7,18003,7156,737,743,1000,0,0,0;lblCat7,16188,7315,1730,425,1000,0,0,0;btnCat7,16103,7088,2722,879,1000,0,0,0;btnCatDown,16103,8222,1304,907,1000,0,1000,0;btnCatUp,17520,8222,1304,907,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 18994, 9299, 0, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmTouchPOS", s
    Exit Sub
EH:
    AbortForm "frmTouchPOS", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmTouchPay()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmTouchPay", "الدفع نقدًا", "", 8845, 8165, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 8845, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7BF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الدفع نقدًا", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "اكتب المبلغ المستلم أو اختر مبلغًا جاهزًا", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtPayInput", "", 8505, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblCapPayTotal", "الإجمالي", 4423, 1134, 4195, 340, 13, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblPayTotal", "0.00", 227, 1021, 4082, 567, 20, True, CLR_TEXT, "", 1)
    Set c = AddLabel("lblCapPayAmount", "المبلغ المستلم", 4423, 1757, 4195, 340, 13, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblPayAmount", "0.00", 227, 1644, 4082, 567, 24, True, CLR_ACCENT, "", 1)
    Set c = AddLabel("lblPayChange", " ", 227, 2325, 8391, 340, 13, True, CLR_SUCCESS, "", 2)
    Set c = AddButton("btnQuick1", "500", 227, 2778, 1610, 680, "secondary")
    c.FontSize = 14
    c.OnClick = EP
    Set c = AddButton("btnQuick2", "200", 1922, 2778, 1610, 680, "secondary")
    c.FontSize = 14
    c.OnClick = EP
    Set c = AddButton("btnQuick3", "100", 3617, 2778, 1610, 680, "secondary")
    c.FontSize = 14
    c.OnClick = EP
    Set c = AddButton("btnQuick4", "50", 5312, 2778, 1610, 680, "secondary")
    c.FontSize = 14
    c.OnClick = EP
    Set c = AddButton("btnQuick5", "بالضبط", 7007, 2778, 1610, 680, "secondary")
    c.FontSize = 14
    c.OnClick = EP
    Set c = AddButton("btnKey9", "9", 227, 3600, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKey8", "8", 3052, 3600, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKey7", "7", 5877, 3600, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKey6", "6", 227, 4450, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKey5", "5", 3052, 4450, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKey4", "4", 5877, 4450, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKey3", "3", 227, 5300, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKey2", "2", 3052, 5300, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKey1", "1", 5877, 5300, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKeyBack", "حذف", 227, 6150, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKey0", "0", 3052, 6150, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnKeyDot", ".", 5877, 6150, 2740, 765, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddButton("btnPayConfirm", "تأكيد الدفع", 5273, 7059, 3345, 850, "primary")
    c.FontSize = 15
    c.OnClick = EP
    Set c = AddButton("btnPayCancel", "إلغاء", 1701, 7059, 1474, 850, "secondary")
    c.FontSize = 15
    c.OnClick = EP
    Set c = AddButton("btnPayClear", "مسح", 227, 7059, 1361, 850, "danger")
    c.FontSize = 15
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    PayLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnQuick1_Click()" & vbCrLf
    s = s & "    PayQuick Me, 500" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnQuick2_Click()" & vbCrLf
    s = s & "    PayQuick Me, 200" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnQuick3_Click()" & vbCrLf
    s = s & "    PayQuick Me, 100" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnQuick4_Click()" & vbCrLf
    s = s & "    PayQuick Me, 50" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnQuick5_Click()" & vbCrLf
    s = s & "    PayQuick Me, 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKey9_Click()" & vbCrLf
    s = s & "    PayKey Me, ""9""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKey8_Click()" & vbCrLf
    s = s & "    PayKey Me, ""8""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKey7_Click()" & vbCrLf
    s = s & "    PayKey Me, ""7""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKey6_Click()" & vbCrLf
    s = s & "    PayKey Me, ""6""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKey5_Click()" & vbCrLf
    s = s & "    PayKey Me, ""5""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKey4_Click()" & vbCrLf
    s = s & "    PayKey Me, ""4""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKey3_Click()" & vbCrLf
    s = s & "    PayKey Me, ""3""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKey2_Click()" & vbCrLf
    s = s & "    PayKey Me, ""2""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKey1_Click()" & vbCrLf
    s = s & "    PayKey Me, ""1""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKeyBack_Click()" & vbCrLf
    s = s & "    PayKey Me, ""<""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKey0_Click()" & vbCrLf
    s = s & "    PayKey Me, ""0""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnKeyDot_Click()" & vbCrLf
    s = s & "    PayKey Me, "".""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayConfirm_Click()" & vbCrLf
    s = s & "    PayConfirm Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayCancel_Click()" & vbCrLf
    s = s & "    PayCancel Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayClear_Click()" & vbCrLf
    s = s & "    PayKey Me, ""C""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmTouchPay", s
    Exit Sub
EH:
    AbortForm "frmTouchPay", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCafePOS()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCafePOS", "نقطة بيع الكافيه", "", 18994, 9299, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 18994, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7BF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "نقطة بيع الكافيه", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "اختر المشروب: الحجم والإضافات تظهر تلقائيًا  |  نقدي أو بطاقة للدفع", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnClose", "إغلاق", 17463, 170, 1361, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnReprint", "إعادة طباعة آخر فاتورة", 14685, 170, 2665, 510, "secondary")
    c.OnClick = EP
    Set c = AddText("txtBarcode", "", 9072, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtQty", "", 9270, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtInvoiceDiscount", "", 9468, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtTendered", "", 9666, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtNotes", "", 9864, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtOrderType", "", 10062, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddCombo("cboPaymentType", "", 10260, 57, 170, 170, "CASH;نقدي;CREDIT;آجل", 2, "0;2835")
    SetCtlProp c, "Visible", False
    Set c = AddCombo("cboPaymentMethod", "", 10458, 57, 170, 170, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 ORDER BY p.SortOrder", 2, "0;2835")
    SetCtlProp c, "Visible", False
    Set c = AddCombo("cboCustomer", "", 10656, 57, 170, 170, "SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c ORDER BY c.CustomerName", 2, "0;5670")
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblChange", " ", 10854, 57, 170, 170, 10, False, CLR_TEXT, "", 0)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblLastInvoice", " ", 11052, 57, 170, 170, 10, False, CLR_TEXT, "", 0)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblCustomerInfo", " ", 11250, 57, 170, 170, 10, False, CLR_TEXT, "", 0)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblOrderTitle", " ", 170, 936, 6237, 340, 13, True, CLR_PRIMARY, "", 3)
    Set c = AddButton("btnTypeTakeaway", "سفري", 170, 1304, 3090, 737, "secondary")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddButton("btnTypeDineIn", "محلي", 3317, 1304, 3090, 737, "secondary")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddText("txtOrderName", "", 170, 2410, 6237, 567)
    c.FontSize = 16
    c.AfterUpdate = EP
    Set c = AddLabel("lblOrderName", "اسم العميل على الكوب (اختياري)", 170, 2098, 6237, 284, 9, False, CLR_MUTED, "txtOrderName", 0)
    Set c = AddLabel("lblCol2", "الإجمالي", 736, 3090, 1191, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "الكمية", 2550, 3090, 624, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "الصنف", 3797, 3090, 2495, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmTouchLines", 170, 3402, 6237, 3204)
    Set c = AddRect("boxTotals", 170, 6691, 6237, 1134, CLR_SURFACE)
    Set c = AddLabel("lblCapSubTotal", "قبل الخصم والضريبة", 4309, 6748, 2041, 255, 10, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblSubTotal", "0.00", 2835, 6748, 1418, 255, 11, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblCapDiscount", "الخصم", 4309, 7032, 2041, 255, 10, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblDiscount", "0.00", 2835, 7032, 1418, 255, 11, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblCapTax", "ضريبة القيمة المضافة", 4309, 7316, 2041, 255, 10, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblTax", "0.00", 2835, 7316, 1418, 255, 11, True, CLR_TEXT, "", 3)
    Set c = AddLabel("lblItems", " ", 2835, 7598, 3515, 215, 9, False, CLR_MUTED, "", 3)
    Set c = AddLabel("lblCapTotal", "الإجمالي شامل الضريبة", 283, 6719, 2438, 255, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblTotal", "0.00", 283, 7003, 2438, 737, 26, True, CLR_ACCENT, "", 2)
    Set c = AddLabel("lblStatus", " ", 170, 7882, 6237, 284, 11, True, CLR_MUTED, "", 0)
    Set c = AddButton("btnPayCash", "نقدي", 3969, 8222, 2438, 907, "primary")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddButton("btnPayCard", "مدى / بطاقة", 1531, 8222, 2381, 907, "nav")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddButton("btnCancelOrder", "إلغاء", 170, 8222, 1304, 907, "danger")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddButton("btnCatDown", "التالية", 6577, 936, 794, 879, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCatUp", "السابقة", 18030, 936, 794, 879, "secondary")
    c.OnClick = EP
    Set c = AddRect("boxCat1", 15920, 936, 1996, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat1", 17321, 1049, 510, 652)
    Set c = AddLabel("lblCat1", " ", 15977, 1191, 1316, 397, 12, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnCat1", " ", 15920, 936, 1996, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxCat2", 13811, 936, 1996, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat2", 15212, 1049, 510, 652)
    Set c = AddLabel("lblCat2", " ", 13868, 1191, 1316, 397, 12, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnCat2", " ", 13811, 936, 1996, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxCat3", 11702, 936, 1996, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat3", 13103, 1049, 510, 652)
    Set c = AddLabel("lblCat3", " ", 11759, 1191, 1316, 397, 12, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnCat3", " ", 11702, 936, 1996, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxCat4", 9593, 936, 1996, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat4", 10994, 1049, 510, 652)
    Set c = AddLabel("lblCat4", " ", 9650, 1191, 1316, 397, 12, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnCat4", " ", 9593, 936, 1996, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxCat5", 7484, 936, 1996, 879, CLR_PRIMARY)
    Set c = AddImage("imgCat5", 8885, 1049, 510, 652)
    Set c = AddLabel("lblCat5", " ", 7541, 1191, 1316, 397, 12, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnCat5", " ", 7484, 936, 1996, 879, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddLabel("lblCategoryTitle", " ", 6577, 1899, 12247, 340, 14, True, CLR_TEXT, "", 3)
    Set c = AddRect("boxProd1", 16485, 2296, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip1", 16485, 2296, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd1", 16655, 2466, 1995, 1097)
    Set c = AddLabel("lblProd1", " ", 16542, 3591, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice1", " ", 16542, 3874, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd1", " ", 16485, 2296, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd2", 14008, 2296, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip2", 14008, 2296, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd2", 14178, 2466, 1995, 1097)
    Set c = AddLabel("lblProd2", " ", 14065, 3591, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice2", " ", 14065, 3874, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd2", " ", 14008, 2296, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd3", 11531, 2296, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip3", 11531, 2296, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd3", 11701, 2466, 1995, 1097)
    Set c = AddLabel("lblProd3", " ", 11588, 3591, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice3", " ", 11588, 3874, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd3", " ", 11531, 2296, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd4", 9054, 2296, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip4", 9054, 2296, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd4", 9224, 2466, 1995, 1097)
    Set c = AddLabel("lblProd4", " ", 9111, 3591, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice4", " ", 9111, 3874, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd4", " ", 9054, 2296, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd5", 6577, 2296, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip5", 6577, 2296, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd5", 6747, 2466, 1995, 1097)
    Set c = AddLabel("lblProd5", " ", 6634, 3591, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice5", " ", 6634, 3874, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd5", " ", 6577, 2296, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd6", 16485, 4271, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip6", 16485, 4271, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd6", 16655, 4441, 1995, 1097)
    Set c = AddLabel("lblProd6", " ", 16542, 5566, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice6", " ", 16542, 5849, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd6", " ", 16485, 4271, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd7", 14008, 4271, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip7", 14008, 4271, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd7", 14178, 4441, 1995, 1097)
    Set c = AddLabel("lblProd7", " ", 14065, 5566, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice7", " ", 14065, 5849, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd7", " ", 14008, 4271, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd8", 11531, 4271, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip8", 11531, 4271, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd8", 11701, 4441, 1995, 1097)
    Set c = AddLabel("lblProd8", " ", 11588, 5566, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice8", " ", 11588, 5849, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd8", " ", 11531, 4271, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd9", 9054, 4271, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip9", 9054, 4271, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd9", 9224, 4441, 1995, 1097)
    Set c = AddLabel("lblProd9", " ", 9111, 5566, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice9", " ", 9111, 5849, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd9", " ", 9054, 4271, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd10", 6577, 4271, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip10", 6577, 4271, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd10", 6747, 4441, 1995, 1097)
    Set c = AddLabel("lblProd10", " ", 6634, 5566, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice10", " ", 6634, 5849, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd10", " ", 6577, 4271, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd11", 16485, 6246, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip11", 16485, 6246, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd11", 16655, 6416, 1995, 1097)
    Set c = AddLabel("lblProd11", " ", 16542, 7541, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice11", " ", 16542, 7824, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd11", " ", 16485, 6246, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd12", 14008, 6246, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip12", 14008, 6246, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd12", 14178, 6416, 1995, 1097)
    Set c = AddLabel("lblProd12", " ", 14065, 7541, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice12", " ", 14065, 7824, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd12", " ", 14008, 6246, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd13", 11531, 6246, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip13", 11531, 6246, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd13", 11701, 6416, 1995, 1097)
    Set c = AddLabel("lblProd13", " ", 11588, 7541, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice13", " ", 11588, 7824, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd13", " ", 11531, 6246, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd14", 9054, 6246, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip14", 9054, 6246, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd14", 9224, 6416, 1995, 1097)
    Set c = AddLabel("lblProd14", " ", 9111, 7541, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice14", " ", 9111, 7824, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd14", " ", 9054, 6246, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddRect("boxProd15", 6577, 6246, 2335, 1862, CLR_SURFACE)
    Set c = AddRect("boxProdStrip15", 6577, 6246, 2335, 102, CLR_PRIMARY)
    Set c = AddImage("imgProd15", 6747, 6416, 1995, 1097)
    Set c = AddLabel("lblProd15", " ", 6634, 7541, 2222, 284, 12, True, CLR_TEXT, "", 2)
    Set c = AddLabel("lblPrice15", " ", 6634, 7824, 2222, 255, 11, True, CLR_ACCENT, "", 2)
    Set c = AddButton("btnProd15", " ", 6577, 6246, 2335, 1862, "secondary")
    SetCtlProp c, "Transparent", True
    c.OnClick = EP
    Set c = AddButton("btnProdNext", "التالي", 6577, 8222, 1701, 907, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblProdPage", " ", 8391, 8477, 8618, 397, 12, False, CLR_MUTED, "", 2)
    Set c = AddButton("btnProdPrev", "السابق", 17123, 8222, 1701, 907, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnUnload = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    TouchLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    Cancel = Not POSUnload(Me)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtOrderName_AfterUpdate()" & vbCrLf
    s = s & "    OrderNameChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReprint_Click()" & vbCrLf
    s = s & "    ReprintLast Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTypeTakeaway_Click()" & vbCrLf
    s = s & "    SetOrderType Me, ""TAKEAWAY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTypeDineIn_Click()" & vbCrLf
    s = s & "    SetOrderType Me, ""DINE_IN""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayCash_Click()" & vbCrLf
    s = s & "    TouchPayCash Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayCard_Click()" & vbCrLf
    s = s & "    TouchPayCard Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCancelOrder_Click()" & vbCrLf
    s = s & "    NewSale Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCatDown_Click()" & vbCrLf
    s = s & "    CategoryPage Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCatUp_Click()" & vbCrLf
    s = s & "    CategoryPage Me, -1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat1_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat2_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 2" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat3_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 3" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat4_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 4" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCat5_Click()" & vbCrLf
    s = s & "    CategoryTileClick Me, 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd1_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd2_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 2" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd3_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 3" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd4_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 4" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd5_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd6_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 6" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd7_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd8_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 8" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd9_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 9" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd10_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 10" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd11_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 11" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd12_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 12" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd13_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 13" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd14_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 14" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProd15_Click()" & vbCrLf
    s = s & "    ProductTileClick Me, 15" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProdNext_Click()" & vbCrLf
    s = s & "    ProductPage Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnProdPrev_Click()" & vbCrLf
    s = s & "    ProductPage Me, -1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,18994,850,0,1000,0,0;btnClose,17463,170,1361,510,1000,0,0,0;btnReprint,14685,170,2665,510,1000,0,0,0;subLines,170,3402,6237,3204,0,0,0,1000;boxTotals,170,6691,6237,1134,0,0,1000,0;lblCapSubTotal,4309,6748,2041,255,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblSubTotal,2835,6748,1418,255,0,0,1000,0;lblCapDiscount,4309,7032,2041,255,0,0,1000,0;lblDiscount,2835,7032,1418,255,0,0,1000,0;lblCapTax,4309,7316,2041,255,0,0,1000,0;lblTax,2835,7316,1418,255,0,0,1000,0;lblItems,2835,7598,3515,215,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblCapTotal,283,6719,2438,255,0,0,1000,0;lblTotal,283,7003,2438,737,0,0,1000,0;lblStatus,170,7882,6237,284,0,0,1000,0;btnPayCash,3969,8222,2438,907,0,0,1000,0;btnPayCard,1531,8222,2381,907,0,0,1000,0;btnCancelOrder,170,8222,1304,907,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnCatUp,18030,936,794,879,1000,0,0,0;boxCat1,15920,936,1996,879,800,200,0,0;imgCat1,17321,1049,510,652,800,200,0,0;lblCat1,15977,1191,1316,397,800,200,0,0;btnCat1,15920,936,1996,879,800,200,0,0;boxCat2,13811,936,1996,879,600,200,0,0""" & vbCrLf
    s = s & "    spec = spec & "";imgCat2,15212,1049,510,652,600,200,0,0;lblCat2,13868,1191,1316,397,600,200,0,0;btnCat2,13811,936,1996,879,600,200,0,0;boxCat3,11702,936,1996,879,400,200,0,0;imgCat3,13103,1049,510,652,400,200,0,0;lblCat3,11759,1191,1316,397,400,200,0,0""" & vbCrLf
    s = s & "    spec = spec & "";btnCat3,11702,936,1996,879,400,200,0,0;boxCat4,9593,936,1996,879,200,200,0,0;imgCat4,10994,1049,510,652,200,200,0,0;lblCat4,9650,1191,1316,397,200,200,0,0;btnCat4,9593,936,1996,879,200,200,0,0;boxCat5,7484,936,1996,879,0,200,0,0""" & vbCrLf
    s = s & "    spec = spec & "";imgCat5,8885,1049,510,652,0,200,0,0;lblCat5,7541,1191,1316,397,0,200,0,0;btnCat5,7484,936,1996,879,0,200,0,0;lblCategoryTitle,6577,1899,12247,340,0,1000,0,0;boxProd1,16485,2296,2335,1862,800,200,0,333;boxProdStrip1,16485,2296,2335,102,800,200,0,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd1,16655,2466,1995,1097,800,200,0,333;lblProd1,16542,3591,2222,284,800,200,0,333;lblPrice1,16542,3874,2222,255,800,200,0,333;btnProd1,16485,2296,2335,1862,800,200,0,333;boxProd2,14008,2296,2335,1862,600,200,0,333;boxProdStrip2,14008,2296,2335,102,600,200,0,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd2,14178,2466,1995,1097,600,200,0,333;lblProd2,14065,3591,2222,284,600,200,0,333;lblPrice2,14065,3874,2222,255,600,200,0,333;btnProd2,14008,2296,2335,1862,600,200,0,333;boxProd3,11531,2296,2335,1862,400,200,0,333;boxProdStrip3,11531,2296,2335,102,400,200,0,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd3,11701,2466,1995,1097,400,200,0,333;lblProd3,11588,3591,2222,284,400,200,0,333;lblPrice3,11588,3874,2222,255,400,200,0,333;btnProd3,11531,2296,2335,1862,400,200,0,333;boxProd4,9054,2296,2335,1862,200,200,0,333;boxProdStrip4,9054,2296,2335,102,200,200,0,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd4,9224,2466,1995,1097,200,200,0,333;lblProd4,9111,3591,2222,284,200,200,0,333;lblPrice4,9111,3874,2222,255,200,200,0,333;btnProd4,9054,2296,2335,1862,200,200,0,333;boxProd5,6577,2296,2335,1862,0,200,0,333;boxProdStrip5,6577,2296,2335,102,0,200,0,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd5,6747,2466,1995,1097,0,200,0,333;lblProd5,6634,3591,2222,284,0,200,0,333;lblPrice5,6634,3874,2222,255,0,200,0,333;btnProd5,6577,2296,2335,1862,0,200,0,333;boxProd6,16485,4271,2335,1862,800,200,333,333;boxProdStrip6,16485,4271,2335,102,800,200,333,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd6,16655,4441,1995,1097,800,200,333,333;lblProd6,16542,5566,2222,284,800,200,333,333;lblPrice6,16542,5849,2222,255,800,200,333,333;btnProd6,16485,4271,2335,1862,800,200,333,333;boxProd7,14008,4271,2335,1862,600,200,333,333;boxProdStrip7,14008,4271,2335,102,600,200,333,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd7,14178,4441,1995,1097,600,200,333,333;lblProd7,14065,5566,2222,284,600,200,333,333;lblPrice7,14065,5849,2222,255,600,200,333,333;btnProd7,14008,4271,2335,1862,600,200,333,333;boxProd8,11531,4271,2335,1862,400,200,333,333;boxProdStrip8,11531,4271,2335,102,400,200,333,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd8,11701,4441,1995,1097,400,200,333,333;lblProd8,11588,5566,2222,284,400,200,333,333;lblPrice8,11588,5849,2222,255,400,200,333,333;btnProd8,11531,4271,2335,1862,400,200,333,333;boxProd9,9054,4271,2335,1862,200,200,333,333;boxProdStrip9,9054,4271,2335,102,200,200,333,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd9,9224,4441,1995,1097,200,200,333,333;lblProd9,9111,5566,2222,284,200,200,333,333;lblPrice9,9111,5849,2222,255,200,200,333,333;btnProd9,9054,4271,2335,1862,200,200,333,333;boxProd10,6577,4271,2335,1862,0,200,333,333;boxProdStrip10,6577,4271,2335,102,0,200,333,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd10,6747,4441,1995,1097,0,200,333,333;lblProd10,6634,5566,2222,284,0,200,333,333;lblPrice10,6634,5849,2222,255,0,200,333,333;btnProd10,6577,4271,2335,1862,0,200,333,333;boxProd11,16485,6246,2335,1862,800,200,666,333;boxProdStrip11,16485,6246,2335,102,800,200,666,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd11,16655,6416,1995,1097,800,200,666,333;lblProd11,16542,7541,2222,284,800,200,666,333;lblPrice11,16542,7824,2222,255,800,200,666,333;btnProd11,16485,6246,2335,1862,800,200,666,333;boxProd12,14008,6246,2335,1862,600,200,666,333;boxProdStrip12,14008,6246,2335,102,600,200,666,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd12,14178,6416,1995,1097,600,200,666,333;lblProd12,14065,7541,2222,284,600,200,666,333;lblPrice12,14065,7824,2222,255,600,200,666,333;btnProd12,14008,6246,2335,1862,600,200,666,333;boxProd13,11531,6246,2335,1862,400,200,666,333;boxProdStrip13,11531,6246,2335,102,400,200,666,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd13,11701,6416,1995,1097,400,200,666,333;lblProd13,11588,7541,2222,284,400,200,666,333;lblPrice13,11588,7824,2222,255,400,200,666,333;btnProd13,11531,6246,2335,1862,400,200,666,333;boxProd14,9054,6246,2335,1862,200,200,666,333;boxProdStrip14,9054,6246,2335,102,200,200,666,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd14,9224,6416,1995,1097,200,200,666,333;lblProd14,9111,7541,2222,284,200,200,666,333;lblPrice14,9111,7824,2222,255,200,200,666,333;btnProd14,9054,6246,2335,1862,200,200,666,333;boxProd15,6577,6246,2335,1862,0,200,666,333;boxProdStrip15,6577,6246,2335,102,0,200,666,333""" & vbCrLf
    s = s & "    spec = spec & "";imgProd15,6747,6416,1995,1097,0,200,666,333;lblProd15,6634,7541,2222,284,0,200,666,333;lblPrice15,6634,7824,2222,255,0,200,666,333;btnProd15,6577,6246,2335,1862,0,200,666,333;btnProdNext,6577,8222,1701,907,0,0,1000,0;lblProdPage,8391,8477,8618,397,0,1000,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnProdPrev,17123,8222,1701,907,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 18994, 9299, 0, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCafePOS", s
    Exit Sub
EH:
    AbortForm "frmCafePOS", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCafeItem()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCafeItem", "خيارات المشروب", "", 8845, 7711, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 8845, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7BF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المشروب", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "اختر الحجم والإضافات، ثم «إضافة للطلب»", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtItemProduct", "", 7484, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtSize", "", 7682, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtAddOns", "", 7880, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtNoteFlags", "", 8078, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtItemQty", "", 8276, 57, 170, 170)
    SetCtlProp c, "Visible", False
    Set c = AddImage("imgItem", 6464, 992, 2155, 1389)
    Set c = AddLabel("lblCapSize", "الحجم", 227, 992, 6124, 312, 12, True, CLR_TEXT, "", 3)
    Set c = AddButton("btnSizeL", "كبير", 227, 1361, 1984, 1021, "secondary")
    c.FontSize = 14
    c.OnClick = EP
    Set c = AddButton("btnSizeM", "وسط", 2296, 1361, 1984, 1021, "secondary")
    c.FontSize = 14
    c.OnClick = EP
    Set c = AddButton("btnSizeS", "صغير", 4365, 1361, 1984, 1021, "secondary")
    c.FontSize = 14
    c.OnClick = EP
    Set c = AddLabel("lblCapAddOns", "الإضافات", 227, 2495, 8391, 312, 12, True, CLR_TEXT, "", 3)
    Set c = AddButton("btnAdd1", " ", 6605, 2835, 2013, 709, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAdd2", " ", 4479, 2835, 2013, 709, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAdd3", " ", 2353, 2835, 2013, 709, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAdd4", " ", 227, 2835, 2013, 709, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAdd5", " ", 6605, 3629, 2013, 709, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAdd6", " ", 4479, 3629, 2013, 709, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAdd7", " ", 2353, 3629, 2013, 709, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAdd8", " ", 227, 3629, 2013, 709, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblCapNotes", "ملاحظات", 227, 4451, 8391, 312, 12, True, CLR_TEXT, "", 3)
    Set c = AddButton("btnNote1", " ", 6605, 4791, 2013, 680, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnNote2", " ", 4479, 4791, 2013, 680, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnNote3", " ", 2353, 4791, 2013, 680, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnNote4", " ", 227, 4791, 2013, 680, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnQtyPlus", "+", 227, 5642, 907, 794, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddLabel("lblItemQty", "1", 1191, 5783, 907, 510, 20, True, CLR_TEXT, "", 2)
    Set c = AddButton("btnQtyMinus", "-", 2155, 5642, 907, 794, "secondary")
    c.FontSize = 20
    c.OnClick = EP
    Set c = AddLabel("lblItemTotal", " ", 3175, 5783, 5443, 510, 18, True, CLR_ACCENT, "", 3)
    Set c = AddButton("btnItemAdd", "إضافة للطلب", 3459, 6634, 5159, 907, "primary")
    c.FontSize = 16
    c.OnClick = EP
    Set c = AddButton("btnItemCancel", "إلغاء", 227, 6634, 3118, 907, "secondary")
    c.FontSize = 16
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ItemLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSizeL_Click()" & vbCrLf
    s = s & "    ItemSize Me, ""L""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSizeM_Click()" & vbCrLf
    s = s & "    ItemSize Me, ""M""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSizeS_Click()" & vbCrLf
    s = s & "    ItemSize Me, ""S""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdd1_Click()" & vbCrLf
    s = s & "    ItemToggleAddOn Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdd2_Click()" & vbCrLf
    s = s & "    ItemToggleAddOn Me, 2" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdd3_Click()" & vbCrLf
    s = s & "    ItemToggleAddOn Me, 3" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdd4_Click()" & vbCrLf
    s = s & "    ItemToggleAddOn Me, 4" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdd5_Click()" & vbCrLf
    s = s & "    ItemToggleAddOn Me, 5" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdd6_Click()" & vbCrLf
    s = s & "    ItemToggleAddOn Me, 6" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdd7_Click()" & vbCrLf
    s = s & "    ItemToggleAddOn Me, 7" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdd8_Click()" & vbCrLf
    s = s & "    ItemToggleAddOn Me, 8" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNote1_Click()" & vbCrLf
    s = s & "    ItemToggleNote Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNote2_Click()" & vbCrLf
    s = s & "    ItemToggleNote Me, 2" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNote3_Click()" & vbCrLf
    s = s & "    ItemToggleNote Me, 3" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNote4_Click()" & vbCrLf
    s = s & "    ItemToggleNote Me, 4" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnQtyPlus_Click()" & vbCrLf
    s = s & "    ItemQty Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnQtyMinus_Click()" & vbCrLf
    s = s & "    ItemQty Me, -1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnItemAdd_Click()" & vbCrLf
    s = s & "    ItemConfirm Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnItemCancel_Click()" & vbCrLf
    s = s & "    ItemCancel Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCafeItem", s
    Exit Sub
EH:
    AbortForm "frmCafeItem", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmTreasury()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmTreasury", "الخزينة", "", 15309, 9015, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الخزينة والصناديق", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "أرصدة الخزينة الرئيسية وصناديق الكاشير وحركة كل يوم", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddButton("btnCashIn", "سند قبض نقدية", 227, 1021, 1814, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCashOut", "سند صرف نقدية", 2154, 1021, 1814, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnTransfer", "تحويل بين الصناديق", 4081, 1021, 2041, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClosing", "تصفية يومية الكاشير", 6235, 1021, 2155, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnBoxes", "الصناديق", 8503, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnBanks", "البنوك", 9977, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCheques", "الشيكات", 11451, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "رجوع", 13721, 1021, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnTransfers", "التحويلات بالطريق", 3345, 1673, 1984, 340, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblBoxesCap", "الخزينة والصناديق (الرصيد الآن)", 227, 1701, 3005, 312, 10, True, CLR_MUTED, "", 0)
    Set c = AddList("lstBoxes", 227, 2041, 5103, 6690, 4, "0;2381;1304;1304", True)
    c.FontSize = 11
    c.AfterUpdate = EP
    Set c = AddLabel("lblBoxName", " ", 5670, 1701, 9412, 454, 15, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtDay", "", 5670, 2552, 1814, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    c.AfterUpdate = EP
    Set c = AddLabel("lblDay", "اليوم", 5670, 2240, 1814, 284, 9, False, CLR_MUTED, "txtDay", 0)
    Set c = AddButton("btnPrevDay", "اليوم السابق", 7598, 2552, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnNextDay", "اليوم التالي", 9185, 2552, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnToday", "اليوم", 10773, 2552, 1021, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPrintDay", "يومية الصندوق", 11907, 2552, 2041, 454, "primary")
    c.OnClick = EP
    Set c = AddRect("boxOpening", 5670, 3175, 2225, 964, CLR_SURFACE)
    Set c = AddLabel("lblOpeningCap", "رصيد أول اليوم", 5812, 3260, 1941, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblOpening", "-", 5812, 3572, 1941, 482, 16, True, CLR_PRIMARY, "", 0)
    Set c = AddRect("boxIn", 8065, 3175, 2225, 964, CLR_SURFACE)
    Set c = AddLabel("lblInCap", "المقبوضات", 8207, 3260, 1941, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblIn", "-", 8207, 3572, 1941, 482, 16, True, CLR_PRIMARY, "", 0)
    Set c = AddRect("boxOut", 10460, 3175, 2225, 964, CLR_SURFACE)
    Set c = AddLabel("lblOutCap", "المدفوعات والمصروفات", 10602, 3260, 1941, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblOut", "-", 10602, 3572, 1941, 482, 16, True, CLR_PRIMARY, "", 0)
    Set c = AddRect("boxClosing", 12855, 3175, 2225, 964, CLR_SURFACE)
    Set c = AddLabel("lblClosingCap", "رصيد آخر اليوم", 12997, 3260, 1941, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblClosing", "-", 12997, 3572, 1941, 482, 16, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCurrent", " ", 5670, 4252, 9412, 340, 10, False, CLR_MUTED, "", 0)
    Set c = AddList("lstMoves", 5670, 4649, 9412, 4082, 6, "850;2495;1644;2495;964;964", True)
    m_frm.OnLoad = EP
    m_frm.OnActivate = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    TreasuryLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Activate()" & vbCrLf
    s = s & "    TreasuryActivate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstBoxes_AfterUpdate()" & vbCrLf
    s = s & "    TreasuryShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtDay_AfterUpdate()" & vbCrLf
    s = s & "    TreasuryShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCashIn_Click()" & vbCrLf
    s = s & "    TreasuryOpen Me, ""IN""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCashOut_Click()" & vbCrLf
    s = s & "    TreasuryOpen Me, ""OUT""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTransfer_Click()" & vbCrLf
    s = s & "    TreasuryOpen Me, ""TRANSFER""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClosing_Click()" & vbCrLf
    s = s & "    TreasuryOpen Me, ""CLOSING""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBoxes_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCashBoxes""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBanks_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmBanks""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCheques_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCheques"", 0, ""IN""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTransfers_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCashTransfers"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrevDay_Click()" & vbCrLf
    s = s & "    TreasuryDayStep Me, -1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNextDay_Click()" & vbCrLf
    s = s & "    TreasuryDayStep Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnToday_Click()" & vbCrLf
    s = s & "    TreasuryToday Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrintDay_Click()" & vbCrLf
    s = s & "    PrintCashDay Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,15309,850,0,1000,0,0;btnClose,13721,1021,1361,482,1000,0,0,0;lstBoxes,227,2041,5103,6690,0,0,0,1000;lblBoxName,5670,1701,9412,454,0,1000,0,0;lblCurrent,5670,4252,9412,340,0,1000,0,0;lstMoves,5670,4649,9412,4082,0,1000,0,1000""" & vbCrLf
    s = s & "    FitControls Me, 15309, 9015, -2607, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmTreasury", s
    Exit Sub
EH:
    AbortForm "frmTreasury", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCashVoucher()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCashVoucher", "سند نقدية", "", 9072, 7598, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 9072, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "سند نقدية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "قبض نقدية في صندوق، أو صرف منه، أو تحويل بين صندوقين", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboVoucherType", "", 227, 1361, 4196, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblVoucherType", "نوع السند", 227, 1049, 4196, 284, 9, False, CLR_MUTED, "cboVoucherType", 0)
    Set c = AddCombo("cboCategory", "", 4649, 1361, 4196, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblCategory", "البند", 4649, 1049, 4196, 284, 9, False, CLR_MUTED, "cboCategory", 0)
    Set c = AddCombo("cboBox", "", 227, 2211, 4196, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblBox", "الصندوق", 227, 1899, 4196, 284, 9, False, CLR_MUTED, "cboBox", 0)
    Set c = AddCombo("cboToBox", "", 4649, 2211, 4196, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblToBox", "إلى صندوق", 4649, 1899, 4196, 284, 9, False, CLR_MUTED, "cboToBox", 0)
    Set c = AddLabel("lblBoxBalance", " ", 227, 2722, 8618, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddCombo("cboExpenseType", "", 227, 3402, 2948, 454, "SELECT x.ExpenseTypeID, x.ExpenseTypeName FROM [@ExpenseTypes] AS x WHERE x.IsActive <> 0 ORDER BY x.ExpenseTypeName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblExpenseType", "نوع المصروف *", 227, 3090, 2948, 284, 9, False, CLR_MUTED, "cboExpenseType", 0)
    Set c = AddButton("btnNewExpenseType", "نوع جديد", 3289, 3402, 1134, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtAmount", "", 4649, 3402, 4196, 510)
    c.FontSize = 14
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblAmount", "المبلغ *", 4649, 3090, 4196, 284, 9, False, CLR_MUTED, "txtAmount", 0)
    Set c = AddCombo("cboEmployee", "", 227, 4309, 4196, 454, "SELECT EmployeeID, EmployeeName FROM Employees WHERE IsActive <> 0 ORDER BY EmployeeName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblEmployee", "الموظف صاحب السلفة *", 227, 3997, 4196, 284, 9, False, CLR_MUTED, "cboEmployee", 0)
    Set c = AddText("txtParty", "", 227, 5103, 8618, 454)
    Set c = AddLabel("lblParty", "المستلم", 227, 4791, 8618, 284, 9, False, CLR_MUTED, "txtParty", 0)
    Set c = AddText("txtDescription", "", 227, 5897, 8618, 454)
    Set c = AddLabel("lblDescription", "البيان", 227, 5585, 8618, 284, 9, False, CLR_MUTED, "txtDescription", 0)
    Set c = AddButton("btnSave", "حفظ السند", 227, 6691, 1928, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSavePrint", "حفظ وطباعة", 2268, 6691, 1928, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 7371, 6691, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    VoucherLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboVoucherType_AfterUpdate()" & vbCrLf
    s = s & "    VoucherTypeChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCategory_AfterUpdate()" & vbCrLf
    s = s & "    VoucherCategoryChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboBox_AfterUpdate()" & vbCrLf
    s = s & "    VoucherBoxChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNewExpenseType_Click()" & vbCrLf
    s = s & "    AddExpenseType Me, ""cboExpenseType""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SaveCashVoucher Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSavePrint_Click()" & vbCrLf
    s = s & "    SaveCashVoucher Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCashVoucher", s
    Exit Sub
EH:
    AbortForm "frmCashVoucher", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCashClosing()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCashClosing", "تصفية يومية الكاشير", "", 10206, 9299, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 10206, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "تصفية يومية الكاشير", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "عدّ النقدية وترحيلها للخزينة الرئيسية أو تسويتها مع المالك", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboBox", "", 227, 1361, 4763, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblBox", "الصندوق", 227, 1049, 4763, 284, 9, False, CLR_MUTED, "cboBox", 0)
    Set c = AddLabel("lblPeriod", " ", 5216, 1418, 4763, 397, 10, False, CLR_MUTED, "", 0)
    Set c = AddText("txtExpected", "", 9639, 57, 340, 227)
    SetCtlProp c, "Visible", False
    SetCtlProp c, "Format", "0.00"
    Set c = AddList("lstBreakdown", 227, 1984, 9752, 2041, 4, "4649;907;2041;2041", True)
    Set c = AddRect("boxOpening", 227, 4139, 2310, 964, CLR_SURFACE)
    Set c = AddLabel("lblOpeningCap", "رصيد البداية", 369, 4224, 2026, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblOpening", "-", 369, 4536, 2026, 482, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddRect("boxCashIn", 2707, 4139, 2310, 964, CLR_SURFACE)
    Set c = AddLabel("lblCashInCap", "المقبوضات", 2849, 4224, 2026, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCashIn", "-", 2849, 4536, 2026, 482, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddRect("boxCashOut", 5187, 4139, 2310, 964, CLR_SURFACE)
    Set c = AddLabel("lblCashOutCap", "المدفوعات", 5329, 4224, 2026, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCashOut", "-", 5329, 4536, 2026, 482, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddRect("boxExpected", 7667, 4139, 2310, 964, CLR_SURFACE)
    Set c = AddLabel("lblExpectedCap", "الرصيد الدفتري (المفروض)", 7809, 4224, 2026, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblExpected", "-", 7809, 4536, 2026, 482, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtCounted", "", 227, 5500, 3118, 567)
    c.FontSize = 16
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblCounted", "النقدية الفعلية بالعدّ *", 227, 5188, 3118, 284, 9, False, CLR_MUTED, "txtCounted", 0)
    Set c = AddLabel("lblDifference", " ", 3515, 5557, 6464, 454, 13, True, CLR_MUTED, "", 0)
    Set c = AddCombo("cboDestination", "", 227, 6520, 3118, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblDestination", "الترحيل إلى", 227, 6208, 3118, 284, 9, False, CLR_MUTED, "cboDestination", 0)
    Set c = AddCombo("cboToBox", "", 3515, 6520, 3118, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblToBox", "الخزينة المستلمة", 3515, 6208, 3118, 284, 9, False, CLR_MUTED, "cboToBox", 0)
    Set c = AddText("txtTransfer", "", 6804, 6520, 3175, 454)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblTransfer", "المبلغ المرحَّل", 6804, 6208, 3175, 284, 9, False, CLR_MUTED, "txtTransfer", 0)
    Set c = AddLabel("lblKept", " ", 227, 7059, 9752, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtNotes", "", 227, 7768, 9752, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 227, 7456, 9752, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnSave", "حفظ التصفية", 227, 8448, 2041, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSavePrint", "حفظ وطباعة", 2381, 8448, 1928, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 8505, 8448, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ClosingLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboBox_AfterUpdate()" & vbCrLf
    s = s & "    ClosingBoxChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtCounted_AfterUpdate()" & vbCrLf
    s = s & "    ClosingCountChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboDestination_AfterUpdate()" & vbCrLf
    s = s & "    ClosingDestinationChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtTransfer_AfterUpdate()" & vbCrLf
    s = s & "    ClosingRecalc Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SaveCashClosing Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSavePrint_Click()" & vbCrLf
    s = s & "    SaveCashClosing Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCashClosing", s
    Exit Sub
EH:
    AbortForm "frmCashClosing", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCashTransfers()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCashTransfers", "التحويلات بالطريق", "", 12474, 7144, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12474, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "التحويلات بالطريق", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تحويلات بين الصناديق تنتظر تأكيد الاستلام من أمين الصندوق المستلم", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddList("lstTransfers", 227, 1304, 12020, 4196, 7, "0;1474;1814;2155;2155;1474;2041", True)
    Set c = AddLabel("lblHint", " ", 227, 5585, 12020, 510, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnReceive", "تأكيد الاستلام", 227, 6350, 2268, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReturn", "إلغاء التحويل", 2608, 6350, 2041, 510, "danger")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة السند", 4763, 6350, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 10773, 6350, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    TransfersLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReceive_Click()" & vbCrLf
    s = s & "    TransfersReceive Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReturn_Click()" & vbCrLf
    s = s & "    TransfersCancel Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    TransfersPrint Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCashTransfers", s
    Exit Sub
EH:
    AbortForm "frmCashTransfers", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmJournal()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmJournal", "قيود اليومية", "", 15309, 9015, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "قيود اليومية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "قيد لكل عملية مربوط بأصلها: افتح القيد أو أصل العملية", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtFrom", "", 227, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFrom", "من تاريخ", 227, 992, 1701, 284, 9, False, CLR_MUTED, "txtFrom", 0)
    Set c = AddText("txtTo", "", 2041, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTo", "إلى تاريخ", 2041, 992, 1701, 284, 9, False, CLR_MUTED, "txtTo", 0)
    Set c = AddButton("btnToday", "اليوم", 3856, 1304, 1191, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnThisMonth", "هذا الشهر", 5132, 1304, 1191, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLastMonth", "الشهر الماضي", 6408, 1304, 1191, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnThisYear", "هذه السنة", 7684, 1304, 1191, 454, "secondary")
    c.OnClick = EP
    Set c = AddCombo("cboSourceType", "", 9015, 1304, 2381, 454, "", 2, "0;2268")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblSourceType", "نوع العملية", 9015, 992, 2381, 284, 9, False, CLR_MUTED, "cboSourceType", 0)
    Set c = AddText("txtSearch", "", 11510, 1304, 2041, 454)
    c.AfterUpdate = EP
    Set c = AddLabel("lblSearch", "بحث (رقم / بيان)", 11510, 992, 2041, 284, 9, False, CLR_MUTED, "txtSearch", 0)
    Set c = AddButton("btnShow", "عرض", 13665, 1304, 1418, 454, "primary")
    c.OnClick = EP
    Set c = AddList("lstEntries", 227, 1928, 14855, 2665, 7, "0;1474;1361;1928;1588;6577;1701", True)
    c.AfterUpdate = EP
    c.OnDblClick = EP
    Set c = AddLabel("lblTotals", " ", 227, 4649, 14855, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblLinesCap", "أسطر القيد المختار", 227, 5046, 6804, 312, 10, True, CLR_MUTED, "", 0)
    Set c = AddList("lstLines", 227, 5386, 14855, 2325, 5, "1247;3402;6010;1814;1814", True)
    Set c = AddButton("btnOpenEntry", "فتح القيد", 227, 7881, 1588, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnOpenSource", "فتح أصل العملية", 1928, 7881, 2041, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSync", "تحديث القيود", 4082, 7881, 1474, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة اليومية", 5669, 7881, 1474, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnTrial", "ميزان المراجعة", 7256, 7881, 1588, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAccounts", "دليل الحسابات", 8957, 7881, 1588, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLedger", "كشف حساب", 10658, 7881, 1361, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnManual", "قيد يدوي", 12132, 7881, 1247, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "رجوع", 13721, 7881, 1361, 510, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSync", " ", 227, 8505, 14855, 312, 9, False, CLR_MUTED, "", 0)
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    JournalLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstEntries_AfterUpdate()" & vbCrLf
    s = s & "    JournalEntryPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstEntries_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    JournalOpenEntry Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboSourceType_AfterUpdate()" & vbCrLf
    s = s & "    JournalRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSearch_AfterUpdate()" & vbCrLf
    s = s & "    JournalRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnToday_Click()" & vbCrLf
    s = s & "    JournalQuickPeriod Me, ""TODAY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnThisMonth_Click()" & vbCrLf
    s = s & "    JournalQuickPeriod Me, ""MONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLastMonth_Click()" & vbCrLf
    s = s & "    JournalQuickPeriod Me, ""LASTMONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnThisYear_Click()" & vbCrLf
    s = s & "    JournalQuickPeriod Me, ""YEAR""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnShow_Click()" & vbCrLf
    s = s & "    JournalRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpenEntry_Click()" & vbCrLf
    s = s & "    JournalOpenEntry Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpenSource_Click()" & vbCrLf
    s = s & "    OpenJournalSource Me!lstEntries.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSync_Click()" & vbCrLf
    s = s & "    JournalSync Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintJournal Me, ""JOURNAL""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTrial_Click()" & vbCrLf
    s = s & "    PrintJournal Me, ""TRIAL""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAccounts_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAccounts""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLedger_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmLedger""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnManual_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmManualEntry""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,15309,850,0,1000,0,0;btnShow,13665,1304,1418,454,1000,0,0,0;lstEntries,227,1928,14855,2665,0,1000,0,1000;lblTotals,227,4649,14855,340,0,1000,1000,0;lblLinesCap,227,5046,6804,312,0,0,1000,0;lstLines,227,5386,14855,2325,0,1000,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnOpenEntry,227,7881,1588,510,0,0,1000,0;btnOpenSource,1928,7881,2041,510,0,0,1000,0;btnSync,4082,7881,1474,510,0,0,1000,0;btnPrint,5669,7881,1474,510,0,0,1000,0;btnTrial,7256,7881,1588,510,0,0,1000,0;btnAccounts,8957,7881,1588,510,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnLedger,10658,7881,1361,510,0,0,1000,0;btnManual,12132,7881,1247,510,0,0,1000,0;btnClose,13721,7881,1361,510,1000,0,1000,0;lblSync,227,8505,14855,312,0,1000,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 15309, 9015, -1190, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmJournal", s
    Exit Sub
EH:
    AbortForm "frmJournal", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmJournalEntry()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmJournalEntry", "قيد يومية", "", 11907, 6464, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 11907, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "قيد يومية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "القيد الآلي للعملية", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtEntryID", "", 11340, 57, 340, 227)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblHeader", " ", 227, 1021, 11453, 369, 11, True, CLR_TEXT, "", 0)
    Set c = AddLabel("lblDescription", " ", 227, 1418, 11453, 340, 10, False, CLR_MUTED, "", 0)
    Set c = AddList("lstLines", 227, 1871, 11453, 2835, 5, "1134;2835;3629;1701;1701", True)
    Set c = AddLabel("lblTotals", " ", 227, 4791, 11453, 369, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnOpenSource", "فتح أصل العملية", 227, 5613, 2155, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة القيد", 2495, 5613, 1701, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 10206, 5613, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    JournalEntryLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpenSource_Click()" & vbCrLf
    s = s & "    OpenJournalSource Me!txtEntryID.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintJournalEntry Me!txtEntryID.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmJournalEntry", s
    Exit Sub
EH:
    AbortForm "frmJournalEntry", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmManualLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmManualLines", "أسطر القيد اليدوي", "SELECT * FROM tmpManualLines ORDER BY LineNo", 14855, 425, False, True, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddText("LineNo", "LineNo", 28, 0, 510, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddCombo("AccountCode", "AccountCode", 566, 0, 5273, 425, "SELECT a.AccountCode, a.AccountCode & '  ' & a.AccountName AS Account FROM [@Accounts] AS a WHERE IsPosting <> 0 AND IsActive <> 0 ORDER BY TreeKey", 2, "0;5103")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddText("Debit", "Debit", 5867, 0, 1701, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("Credit", "Credit", 7596, 0, 1701, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("LineText", "LineText", 9325, 0, 3175, 425)
    c.AfterUpdate = EP
    Set c = AddCombo("LineCenter", "LineCenter", 12528, 0, 1758, 425, "SELECT c.CostCenterID, c.CenterName FROM [@CostCenters] AS c WHERE c.IsActive <> 0 ORDER BY c.CenterCode", 2, "0;1701")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 14314, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    s = ""
    s = s & "Private Sub AccountCode_AfterUpdate()" & vbCrLf
    s = s & "    ManualLineChanged Me, ""AccountCode""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Debit_AfterUpdate()" & vbCrLf
    s = s & "    ManualLineChanged Me, ""Debit""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Credit_AfterUpdate()" & vbCrLf
    s = s & "    ManualLineChanged Me, ""Credit""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub LineText_AfterUpdate()" & vbCrLf
    s = s & "    ManualLineChanged Me, ""LineText""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    ManualRemoveLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmManualLines", s
    Exit Sub
EH:
    AbortForm "frmManualLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmManualEntry()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmManualEntry", "القيود اليدوية", "", 15309, 9639, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "القيود اليدوية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "قيد يكتبه المحاسب: المدين = الدائن، ويُرحَّل لقيود اليومية عند الحفظ", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboFind", "", 227, 1304, 6804, 454, "SELECT ManualEntryID, EntryNumber, EntryDate, Description FROM ManualEntries ORDER BY EntryDate DESC, ManualEntryID DESC", 4, "0;1474;1474;4536")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblFind", "فتح قيد محفوظ", 227, 992, 6804, 284, 9, False, CLR_MUTED, "cboFind", 0)
    Set c = AddText("txtEntryID", "", 7144, 1304, 284, 454)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtReversalOf", "", 7541, 1304, 284, 454)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtNumber", "", 227, 2098, 1814, 454)
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddLabel("lblNumber", "رقم القيد", 227, 1786, 1814, 284, 9, False, CLR_MUTED, "txtNumber", 0)
    Set c = AddText("txtDate", "", 2155, 2098, 1814, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblDate", "التاريخ", 2155, 1786, 1814, 284, 9, False, CLR_MUTED, "txtDate", 0)
    Set c = AddText("txtReference", "", 4082, 2098, 2381, 454)
    Set c = AddLabel("lblReference", "المرجع (اختياري)", 4082, 1786, 2381, 284, 9, False, CLR_MUTED, "txtReference", 0)
    Set c = AddText("txtDescription", "", 6577, 2098, 5443, 454)
    Set c = AddLabel("lblDescription", "البيان", 6577, 1786, 5443, 284, 9, False, CLR_MUTED, "txtDescription", 0)
    Set c = AddCombo("cboCurrency", "", 12134, 2098, 1474, 454, "SELECT c.CurrencyCode, c.CurrencyCode & '  ' & c.CurrencyName AS CurrencyLabel FROM [@Currencies] AS c WHERE c.IsActive <> 0 ORDER BY c.SortOrder, c.CurrencyCode", 2, "680;2268")
    SetCtlProp c, "ListWidth", "5.5cm"
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblCurrency", "العملة *", 12134, 1786, 1474, 284, 9, False, CLR_MUTED, "cboCurrency", 0)
    Set c = AddText("txtRate", "", 13721, 2098, 1361, 454)
    SetCtlProp c, "Format", "0.0000"
    Set c = AddLabel("lblRate", "المعامل", 13721, 1786, 1361, 284, 9, False, CLR_MUTED, "txtRate", 0)
    Set c = AddLabel("lblCol1", "#", 255, 2750, 510, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الحساب", 793, 2750, 5273, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "مدين", 6094, 2750, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "دائن", 7823, 2750, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "بيان السطر", 9552, 2750, 3175, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "مركز التكلفة", 12755, 2750, 1758, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmManualLines", 227, 3090, 14855, 4309)
    Set c = AddLabel("lblTotals", " ", 227, 7513, 14855, 369, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblStatus", " ", 227, 7910, 14855, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnNew", "قيد جديد", 227, 8732, 1474, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ القيد", 1814, 8732, 1588, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReverse", "قيد عكسي", 3515, 8732, 1474, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة", 5102, 8732, 1247, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnInJournal", "عرض في اليومية", 6462, 8732, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAccounts", "دليل الحسابات", 8389, 8732, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف القيد", 10203, 8732, 1474, 510, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "رجوع", 13721, 8732, 1361, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ManualEntryLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboFind_AfterUpdate()" & vbCrLf
    s = s & "    ManualFindPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCurrency_AfterUpdate()" & vbCrLf
    s = s & "    ManualCurrencyPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    ManualNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SaveManualEntry Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReverse_Click()" & vbCrLf
    s = s & "    ReverseManualEntry Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintManualEntry Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnInJournal_Click()" & vbCrLf
    s = s & "    ManualOpenInJournal Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAccounts_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAccounts""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    DeleteManualEntry Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,15309,850,0,1000,0,0;txtDescription,6577,2098,5443,454,0,1000,0,0;cboCurrency,12134,2098,1474,454,1000,0,0,0;lblCurrency,12134,1786,1474,284,1000,0,0,0;txtRate,13721,2098,1361,454,1000,0,0,0;lblRate,13721,1786,1361,284,1000,0,0,0""" & vbCrLf
    s = s & "    spec = spec & "";lblCol6,12755,2750,1758,312,1000,0,0,0;subLines,227,3090,14855,4309,0,1000,0,1000;lblTotals,227,7513,14855,369,0,1000,1000,0;lblStatus,227,7910,14855,340,0,1000,1000,0;btnNew,227,8732,1474,510,0,0,1000,0;btnSave,1814,8732,1588,510,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnReverse,3515,8732,1474,510,0,0,1000,0;btnPrint,5102,8732,1247,510,0,0,1000,0;btnInJournal,6462,8732,1814,510,0,0,1000,0;btnAccounts,8389,8732,1701,510,0,0,1000,0;btnDelete,10203,8732,1474,510,0,0,1000,0;btnClose,13721,8732,1361,510,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 15309, 9639, -2834, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmManualEntry", s
    Exit Sub
EH:
    AbortForm "frmManualEntry", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmLedger()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmLedger", "كشف حساب", "", 15309, 8732, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "كشف حساب ودفتر الأستاذ", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "حركة أي حساب برصيد أول المدة والرصيد بعد كل قيد؛ الحساب الرئيسي يشمل حساباته التابعة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboAccount", "", 227, 1304, 5103, 454, "SELECT a.AccountCode, a.AccountCode & '  ' & Space((a.AccountLevel - 1) * 2) & a.AccountName AS Account FROM [@Accounts] AS a ORDER BY a.TreeKey", 2, "0;5103")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblAccount", "الحساب", 227, 992, 5103, 284, 9, False, CLR_MUTED, "cboAccount", 0)
    Set c = AddText("txtFrom", "", 5443, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFrom", "من تاريخ", 5443, 992, 1701, 284, 9, False, CLR_MUTED, "txtFrom", 0)
    Set c = AddText("txtTo", "", 7258, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTo", "إلى تاريخ", 7258, 992, 1701, 284, 9, False, CLR_MUTED, "txtTo", 0)
    Set c = AddButton("btnThisMonth", "هذا الشهر", 9072, 1304, 1191, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLastMonth", "الشهر الماضي", 10348, 1304, 1191, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnThisYear", "هذه السنة", 11624, 1304, 1191, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnShow", "عرض", 13041, 1304, 1418, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblCapOpening", "رصيد أول المدة", 227, 1956, 3600, 284, 9, True, CLR_MUTED, "", 0)
    Set c = AddLabel("lblOpening", "-", 227, 2240, 3600, 425, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCapDebit", "مدين الفترة", 3940, 1956, 3600, 284, 9, True, CLR_MUTED, "", 0)
    Set c = AddLabel("lblDebit", "-", 3940, 2240, 3600, 425, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCapCredit", "دائن الفترة", 7653, 1956, 3600, 284, 9, True, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCredit", "-", 7653, 2240, 3600, 425, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCapClosing", "الرصيد الختامي", 11366, 1956, 3600, 284, 9, True, CLR_MUTED, "", 0)
    Set c = AddLabel("lblClosing", "-", 11366, 2240, 3600, 425, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstLines", 227, 2807, 14855, 3969, 10, "0;1247;1361;1701;1474;3175;1701;1361;1361;1474", True)
    c.OnDblClick = EP
    Set c = AddLabel("lblInfo", " ", 227, 6861, 14855, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnOpenEntry", "فتح القيد", 227, 7371, 1474, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnOpenSource", "فتح أصل العملية", 1814, 7371, 2041, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPrintStatement", "طباعة كشف الحساب", 3968, 7371, 2155, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPrintLedger", "دفتر الأستاذ", 6236, 7371, 1588, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnManual", "قيد يدوي", 7937, 7371, 1361, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAccounts", "دليل الحسابات", 9411, 7371, 1588, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnFinancials", "القوائم المالية", 11112, 7371, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "رجوع", 13721, 7371, 1361, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    LedgerLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboAccount_AfterUpdate()" & vbCrLf
    s = s & "    LedgerRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstLines_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    LedgerOpenEntry Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnThisMonth_Click()" & vbCrLf
    s = s & "    LedgerQuickPeriod Me, ""MONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLastMonth_Click()" & vbCrLf
    s = s & "    LedgerQuickPeriod Me, ""LASTMONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnThisYear_Click()" & vbCrLf
    s = s & "    LedgerQuickPeriod Me, ""YEAR""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnShow_Click()" & vbCrLf
    s = s & "    LedgerRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpenEntry_Click()" & vbCrLf
    s = s & "    LedgerOpenEntry Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpenSource_Click()" & vbCrLf
    s = s & "    LedgerOpenSource Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrintStatement_Click()" & vbCrLf
    s = s & "    PrintLedger Me, ""STATEMENT""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrintLedger_Click()" & vbCrLf
    s = s & "    PrintLedger Me, ""LEDGER""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnManual_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmManualEntry""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAccounts_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAccounts""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnFinancials_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmFinancials""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,15309,850,0,1000,0,0;btnShow,13041,1304,1418,454,1000,0,0,0;lstLines,227,2807,14855,3969,0,1000,0,1000;lblInfo,227,6861,14855,340,0,1000,1000,0;btnOpenEntry,227,7371,1474,510,0,0,1000,0;btnOpenSource,1814,7371,2041,510,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnPrintStatement,3968,7371,2155,510,0,0,1000,0;btnPrintLedger,6236,7371,1588,510,0,0,1000,0;btnManual,7937,7371,1361,510,0,0,1000,0;btnAccounts,9411,7371,1588,510,0,0,1000,0;btnFinancials,11112,7371,1814,510,0,0,1000,0;btnClose,13721,7371,1361,510,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 15309, 8732, -2494, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmLedger", s
    Exit Sub
EH:
    AbortForm "frmLedger", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmFinancials()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmFinancials", "القوائم المالية", "", 15309, 8732, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8A5), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "القوائم المالية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "قائمة الدخل والميزانية العمومية من القيود، مع فترة المقارنة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboStatement", "", 227, 1304, 2608, 454, "INCOME;قائمة الدخل;BALANCE;الميزانية العمومية", 2, "0;2552")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblStatement", "القائمة", 227, 992, 2608, 284, 9, False, CLR_MUTED, "cboStatement", 0)
    Set c = AddText("txtFrom", "", 2948, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFrom", "من تاريخ", 2948, 992, 1701, 284, 9, False, CLR_MUTED, "txtFrom", 0)
    Set c = AddText("txtTo", "", 4763, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTo", "إلى تاريخ (الميزانية في هذا اليوم)", 4763, 992, 1701, 284, 9, False, CLR_MUTED, "txtTo", 0)
    Set c = AddButton("btnThisMonth", "هذا الشهر", 6577, 1304, 1389, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLastMonth", "الشهر الماضي", 8051, 1304, 1389, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnThisYear", "هذه السنة", 9525, 1304, 1389, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLastYear", "السنة الماضية", 10999, 1304, 1389, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnShow", "عرض", 12587, 1304, 1418, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblCompare", " ", 227, 1871, 14855, 312, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCap1", " ", 227, 2240, 4838, 284, 9, True, CLR_MUTED, "", 0)
    Set c = AddLabel("lblVal1", "-", 227, 2552, 4838, 425, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCap2", " ", 5178, 2240, 4838, 284, 9, True, CLR_MUTED, "", 0)
    Set c = AddLabel("lblVal2", "-", 5178, 2552, 4838, 425, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCap3", " ", 10129, 2240, 4838, 284, 9, True, CLR_MUTED, "", 0)
    Set c = AddLabel("lblVal3", "-", 10129, 2552, 4838, 425, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstRows", 227, 3090, 14855, 3856, 6, "0;6010;2155;2155;2155;2381", True)
    c.OnDblClick = EP
    Set c = AddLabel("lblInfo", "نقر مزدوج على حساب يفتح كشف حسابه للفترة نفسها", 227, 7031, 14855, 312, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnPrint", "طباعة القائمة", 227, 7485, 1814, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnLedger", "كشف حساب", 2154, 7485, 1588, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnTrial", "ميزان المراجعة", 3855, 7485, 1588, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClosing", "إقفال الفترات", 5556, 7485, 1531, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnVat", "الإقرار الضريبي", 7200, 7485, 1644, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAssets", "الأصول الثابتة", 8957, 7485, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPayroll", "الرواتب", 10771, 7485, 1247, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnBudget", "الموازنة", 12131, 7485, 1247, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "رجوع", 13721, 7485, 1361, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FinancialsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboStatement_AfterUpdate()" & vbCrLf
    s = s & "    FinancialsRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstRows_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    FinancialsOpenLedger Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnThisMonth_Click()" & vbCrLf
    s = s & "    FinancialsQuickPeriod Me, ""MONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLastMonth_Click()" & vbCrLf
    s = s & "    FinancialsQuickPeriod Me, ""LASTMONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnThisYear_Click()" & vbCrLf
    s = s & "    FinancialsQuickPeriod Me, ""YEAR""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLastYear_Click()" & vbCrLf
    s = s & "    FinancialsQuickPeriod Me, ""LASTYEAR""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnShow_Click()" & vbCrLf
    s = s & "    FinancialsRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintFinancials Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLedger_Click()" & vbCrLf
    s = s & "    FinancialsOpenLedger Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTrial_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmJournal""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClosing_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPeriodClosing"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnVat_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmVatReturn"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAssets_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAssets"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayroll_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPayroll""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBudget_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmBudget""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,15309,850,0,1000,0,0;btnShow,12587,1304,1418,454,1000,0,0,0;lblCompare,227,1871,14855,312,0,1000,0,0;lstRows,227,3090,14855,3856,0,1000,0,1000;lblInfo,227,7031,14855,312,0,1000,1000,0;btnPrint,227,7485,1814,510,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnLedger,2154,7485,1588,510,0,0,1000,0;btnTrial,3855,7485,1588,510,0,0,1000,0;btnClosing,5556,7485,1531,510,0,0,1000,0;btnVat,7200,7485,1644,510,0,0,1000,0;btnAssets,8957,7485,1701,510,0,0,1000,0;btnPayroll,10771,7485,1247,510,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnBudget,12131,7485,1247,510,0,0,1000,0;btnClose,13721,7485,1361,510,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 15309, 8732, -2381, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmFinancials", s
    Exit Sub
EH:
    AbortForm "frmFinancials", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPeriodClosing()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPeriodClosing", "إقفال الفترات والسنة المالية", "", 12474, 9639, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12474, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "إقفال الفترات والسنة المالية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "بعد الإقفال لا يُضاف ولا يُعدَّل ولا يُحذف أي مستند بتاريخ مقفل", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblState", " ", 227, 1049, 12020, 454, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblPeriodCap", "إقفال فترة (شهر أو أكثر)", 227, 1616, 6804, 340, 11, True, CLR_TEXT, "", 0)
    Set c = AddText("txtThrough", "", 227, 2268, 1928, 482)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblThrough", "مقفلة حتى يوم", 227, 1956, 1928, 284, 9, False, CLR_MUTED, "txtThrough", 0)
    Set c = AddText("txtNotes", "", 2268, 2268, 9979, 482)
    Set c = AddLabel("lblNotes", "السبب / ملاحظات (مطلوب لإعادة الفتح)", 2268, 1956, 9979, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnClosePeriod", "إقفال حتى هذا اليوم", 227, 2892, 2608, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReopenPeriod", "إعادة الفتح إلى هذا اليوم", 2948, 2892, 2948, 510, "danger")
    c.OnClick = EP
    Set c = AddLabel("lblYearCap", "إقفال السنة المالية (الإيرادات والمصروفات إلى الأرباح المحتجزة)", 227, 3629, 6804, 340, 11, True, CLR_TEXT, "", 0)
    Set c = AddCombo("cboYear", "", 227, 4281, 2608, 482, "", 2, "0;2495")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblYear", "السنة / الفترة المالية", 227, 3969, 2608, 284, 9, False, CLR_MUTED, "cboYear", 0)
    Set c = AddLabel("lblYearInfo", " ", 2948, 4309, 9299, 425, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnCloseYear", "إقفال السنة", 227, 4905, 2608, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReopenYear", "إعادة فتح السنة", 2948, 4905, 2948, 510, "danger")
    c.OnClick = EP
    Set c = AddButton("btnOpeningSheet", "الميزانية الافتتاحية", 6010, 4905, 2948, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnFiscalPeriods", "الفترات المالية", 9072, 4905, 3175, 510, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblHistoryCap", "سجل الإقفال وإعادة الفتح", 227, 5642, 6804, 340, 10, True, CLR_MUTED, "", 0)
    Set c = AddList("lstHistory", 227, 6010, 12020, 2608, 7, "0;1588;1474;794;1928;2041;3402", True)
    c.RowSource = Tr("SELECT p.PeriodClosingID, IIf(p.ActionType = 'CLOSE', 'إقفال فترة', IIf(p.ActionType = 'REOPEN', 'إعادة فتح', IIf(p.ActionType = 'YEAR_CLOSE', 'إقفال سنة', 'إعادة فتح سنة'))) AS [العملية], p.ClosedThrough AS [مقفلة حتى], p.FiscalYear AS [السنة], e.EmployeeName AS [بواسطة], p.CreatedAt AS [في], p.Notes AS [السبب] FROM PeriodClosings AS p INNER JOIN Employees AS e ON p.EmployeeID = e.EmployeeID ORDER BY p.PeriodClosingID DESC")
    Set c = AddButton("btnClose", "إغلاق", 10773, 8845, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    PeriodClosingLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboYear_AfterUpdate()" & vbCrLf
    s = s & "    PeriodClosingRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClosePeriod_Click()" & vbCrLf
    s = s & "    DoClosePeriod Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReopenPeriod_Click()" & vbCrLf
    s = s & "    DoReopenPeriod Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCloseYear_Click()" & vbCrLf
    s = s & "    DoCloseYear Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReopenYear_Click()" & vbCrLf
    s = s & "    DoReopenYear Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpeningSheet_Click()" & vbCrLf
    s = s & "    PrintOpeningBalanceSheet Nz(Me!cboYear.Value, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnFiscalPeriods_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmFiscalPeriods"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPeriodClosing", s
    Exit Sub
EH:
    AbortForm "frmPeriodClosing", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmFiscalPeriods()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmFiscalPeriods", "الفترات المالية", "", 11340, 8618, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 11340, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الفترات المالية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "السنوات أو الفترات المالية بالترتيب، وأرصدة أول كل فترة وميزانيتها الافتتاحية", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddList("lstPeriods", 227, 1304, 10886, 3175, 5, "0;4196;1814;1814;1701", True)
    Set c = AddLabel("lblAddCap", "إضافة فترة بعد آخر فترة", 227, 4649, 6804, 340, 11, True, CLR_TEXT, "", 0)
    Set c = AddText("txtName", "", 227, 5301, 3175, 482)
    Set c = AddLabel("lblName", "اسم الفترة (مثل 2026 أو 2026/2027)", 227, 4989, 3175, 284, 9, False, CLR_MUTED, "txtName", 0)
    Set c = AddText("txtStart", "", 3515, 5301, 1814, 482)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblStart", "من", 3515, 4989, 1814, 284, 9, False, CLR_MUTED, "txtStart", 0)
    Set c = AddText("txtEnd", "", 5443, 5301, 1814, 482)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblEnd", "إلى", 5443, 4989, 1814, 284, 9, False, CLR_MUTED, "txtEnd", 0)
    Set c = AddButton("btnAdd", "إضافة", 7371, 5301, 1474, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnDeleteLast", "حذف آخر فترة", 8959, 5301, 2155, 482, "danger")
    c.OnClick = EP
    Set c = AddLabel("lblHint", " ", 227, 5897, 10886, 737, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblSelCap", "للفترة المختارة في القائمة", 227, 6747, 6804, 340, 11, True, CLR_TEXT, "", 0)
    Set c = AddButton("btnOpeningReport", "أرصدة أول المدة", 227, 7173, 2608, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnOpeningSheet", "الميزانية الافتتاحية", 2948, 7173, 2608, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClosing", "إقفال الفترات", 5670, 7173, 2268, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 9639, 7938, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    FiscalPeriodsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdd_Click()" & vbCrLf
    s = s & "    FiscalAddPeriod Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDeleteLast_Click()" & vbCrLf
    s = s & "    FiscalDeleteLast Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpeningReport_Click()" & vbCrLf
    s = s & "    FiscalPrintSelected Me, False" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpeningSheet_Click()" & vbCrLf
    s = s & "    FiscalPrintSelected Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClosing_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPeriodClosing"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmFiscalPeriods", s
    Exit Sub
EH:
    AbortForm "frmFiscalPeriods", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmVatReturn()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmVatReturn", "إقرار ضريبة القيمة المضافة", "", 14742, 11000, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 14742, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8A5), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "إقرار ضريبة القيمة المضافة", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "خانات نموذج الإقرار الضريبي من المستندات، ثم الاعتماد وقيد التسوية والسداد", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtFrom", "", 227, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFrom", "بداية الفترة الضريبية", 227, 992, 1701, 284, 9, False, CLR_MUTED, "txtFrom", 0)
    Set c = AddText("txtTo", "", 2041, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTo", "نهاية الفترة", 2041, 992, 1701, 284, 9, False, CLR_MUTED, "txtTo", 0)
    Set c = AddButton("btnLastMonth", "الشهر الماضي", 3856, 1304, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLastQuarter", "الربع الماضي", 5443, 1304, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCalc", "احسب", 7031, 1304, 1361, 454, "primary")
    c.OnClick = EP
    Set c = AddText("txtReturnID", "", 8505, 1304, 567, 454)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblState", " ", 227, 1843, 14288, 567, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstBoxes", 227, 2466, 14288, 3912, 5, "680;7598;1928;1928;1928", True)
    c.RowSourceType = "Value List"
    Set c = AddText("txtCorrections", "", 227, 6804, 1928, 454)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblCorrections", "تصحيحات سابقة (+/-)", 227, 6492, 1928, 284, 9, False, CLR_MUTED, "txtCorrections", 0)
    Set c = AddText("txtCarried", "", 2268, 6804, 1928, 454)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblCarried", "رصيد دائن مرحَّل", 2268, 6492, 1928, 284, 9, False, CLR_MUTED, "txtCarried", 0)
    Set c = AddLabel("lblNetDue", " ", 4309, 6804, 5670, 454, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnSaveDraft", "حفظ مسودة", 10093, 6804, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة", 11680, 6804, 1247, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDeleteDraft", "حذف المسودة", 13041, 6804, 1474, 454, "danger")
    c.OnClick = EP
    Set c = AddText("txtFiledDate", "", 227, 7683, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFiledDate", "تاريخ الاعتماد", 227, 7371, 1701, 284, 9, False, CLR_MUTED, "txtFiledDate", 0)
    Set c = AddText("txtFilingRef", "", 2041, 7683, 2041, 454)
    Set c = AddLabel("lblFilingRef", "رقم الإقرار لدى الهيئة", 2041, 7371, 2041, 284, 9, False, CLR_MUTED, "txtFilingRef", 0)
    Set c = AddText("txtNotes", "", 4196, 7683, 2948, 454)
    Set c = AddLabel("lblNotes", "سبب إلغاء الاعتماد", 4196, 7371, 2948, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnFile", "اعتماد الإقرار", 7258, 7683, 1701, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUnfile", "إلغاء الاعتماد", 9072, 7683, 1588, 454, "danger")
    c.OnClick = EP
    Set c = AddButton("btnEntry", "قيد التسوية", 10773, 7683, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtPaidDate", "", 227, 8562, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblPaidDate", "تاريخ السداد", 227, 8250, 1701, 284, 9, False, CLR_MUTED, "txtPaidDate", 0)
    Set c = AddText("txtPaidAmount", "", 2041, 8562, 1701, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblPaidAmount", "المبلغ المسدد", 2041, 8250, 1701, 284, 9, False, CLR_MUTED, "txtPaidAmount", 0)
    Set c = AddCombo("cboPayAccount", "", 3856, 8562, 3289, 454, "", 2, "0;3175")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblPayAccount", "سُدِّدت من حساب", 3856, 8250, 3289, 284, 9, False, CLR_MUTED, "cboPayAccount", 0)
    Set c = AddButton("btnPay", "تسجيل السداد", 7258, 8562, 1701, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUnpay", "إلغاء السداد", 9072, 8562, 1588, 454, "danger")
    c.OnClick = EP
    Set c = AddLabel("lblHistoryCap", "الإقرارات المحفوظة (اختر إقرارًا لعرضه)", 227, 9129, 6804, 312, 9, True, CLR_MUTED, "", 0)
    Set c = AddList("lstReturns", 227, 9469, 12814, 1361, 8, "0;1814;1474;1474;1134;1701;1701;1474", True)
    c.RowSource = Tr("SELECT VatReturnID, ReturnNumber AS [الإقرار], Format(PeriodFrom, 'yyyy/mm/dd') AS [من], Format(PeriodTo, 'yyyy/mm/dd') AS [إلى], IIf(Status = 'FILED', 'معتمد', 'مسودة') AS [حالة الإقرار], Format(NetDue, '#,##0.00') AS [الصافي], Format(PaidAmount, '#,##0.00') AS [المسدد], Format(FiledDate, 'yyyy/mm/dd') AS [اعتُمد في] FROM VatReturns ORDER BY PeriodFrom DESC")
    c.AfterUpdate = EP
    Set c = AddButton("btnClose", "إغلاق", 13041, 10263, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    VatReturnLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtCorrections_AfterUpdate()" & vbCrLf
    s = s & "    VatShowNet Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtCarried_AfterUpdate()" & vbCrLf
    s = s & "    VatShowNet Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstReturns_AfterUpdate()" & vbCrLf
    s = s & "    VatPickReturn Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLastMonth_Click()" & vbCrLf
    s = s & "    VatQuickPeriod Me, ""LASTMONTH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLastQuarter_Click()" & vbCrLf
    s = s & "    VatQuickPeriod Me, ""LASTQUARTER""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCalc_Click()" & vbCrLf
    s = s & "    VatCalculate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveDraft_Click()" & vbCrLf
    s = s & "    VatSaveDraft Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintVatReturn Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDeleteDraft_Click()" & vbCrLf
    s = s & "    VatDeleteDraft Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnFile_Click()" & vbCrLf
    s = s & "    VatFile Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnfile_Click()" & vbCrLf
    s = s & "    VatUnfile Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnEntry_Click()" & vbCrLf
    s = s & "    VatOpenEntry Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPay_Click()" & vbCrLf
    s = s & "    VatPay Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnpay_Click()" & vbCrLf
    s = s & "    VatUnpay Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmVatReturn", s
    Exit Sub
EH:
    AbortForm "frmVatReturn", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmAging()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmAging", "أعمار الديون", "", 15309, 10433, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8A5), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "أعمار الديون", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "المتبقي من كل فاتورة آجلة حسب تأخيرها عن تاريخ الاستحقاق", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboKind", "", 227, 1304, 1814, 454, "C;العملاء;S;الموردون", 2, "0;1701")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblKind", "النوع", 227, 992, 1814, 284, 9, False, CLR_MUTED, "cboKind", 0)
    Set c = AddText("txtAsOf", "", 2155, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblAsOf", "في يوم", 2155, 992, 1701, 284, 9, False, CLR_MUTED, "txtAsOf", 0)
    Set c = AddButton("btnShow", "عرض", 3969, 1304, 1361, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblTotals", " ", 227, 1871, 14855, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstParties", 227, 2268, 14855, 3629, 10, "0;3402;1474;1474;1361;1361;1361;1361;1361;1134", True)
    c.AfterUpdate = EP
    c.OnDblClick = EP
    Set c = AddLabel("lblInfo", " ", 227, 5954, 14855, 312, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstDocs", 227, 6350, 14855, 2722, 7, "0;1701;1814;1474;1474;1361;1701", True)
    Set c = AddButton("btnPrint", "طباعة", 227, 9412, 1361, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnAllocate", "ربط السداد بالفواتير", 1701, 9412, 2268, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStatement", "كشف حساب", 4082, 9412, 1588, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 9412, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    AgingLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstParties_AfterUpdate()" & vbCrLf
    s = s & "    AgingPartyChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstParties_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    AgingOpenAllocation Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboKind_AfterUpdate()" & vbCrLf
    s = s & "    AgingRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnShow_Click()" & vbCrLf
    s = s & "    AgingRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintAging Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAllocate_Click()" & vbCrLf
    s = s & "    AgingOpenAllocation Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStatement_Click()" & vbCrLf
    s = s & "    AgingStatement Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmAging", s
    Exit Sub
EH:
    AbortForm "frmAging", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmAllocation()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmAllocation", "ربط السداد بالفواتير", "", 14742, 10433, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 14742, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "ربط السداد بالفواتير", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "اختر السند ثم الفاتورة التي يسددها. ما لا يُربط يسدد أقدم الفواتير استحقاقًا", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboKind", "", 227, 1304, 1814, 454, "C;العملاء;S;الموردون", 2, "0;1701")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblKind", "النوع", 227, 992, 1814, 284, 9, False, CLR_MUTED, "cboKind", 0)
    Set c = AddCombo("cboParty", "", 2155, 1304, 3969, 454, "", 2, "0;3856")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblParty", "العميل / المورد", 2155, 992, 3969, 284, 9, False, CLR_MUTED, "cboParty", 0)
    Set c = AddButton("btnAuto", "ربط تلقائي بالأقدم", 6237, 1304, 2041, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblPayCap", "السندات", 227, 1928, 7087, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstPayments", 227, 2268, 7087, 3629, 6, "0;1361;1247;1247;1247;1247", True)
    c.AfterUpdate = EP
    Set c = AddLabel("lblInvCap", "الفواتير المفتوحة", 7427, 1928, 7087, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstInvoices", 7427, 2268, 7087, 3629, 7, "0;1247;1077;1077;1077;1134;1077", True)
    c.AfterUpdate = EP
    Set c = AddText("txtAmount", "", 227, 6350, 1814, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblAmount", "المبلغ المربوط", 227, 6038, 1814, 284, 9, False, CLR_MUTED, "txtAmount", 0)
    Set c = AddButton("btnAllocate", "ربط بالفاتورة", 2155, 6350, 1814, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblAllocCap", "الربط المسجل", 227, 6974, 6804, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstAllocations", 227, 7314, 14288, 2041, 5, "0;1701;1701;1701;1701", True)
    Set c = AddButton("btnRemove", "إلغاء الربط", 227, 9526, 1701, 510, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13041, 9526, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    AllocationLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboParty_AfterUpdate()" & vbCrLf
    s = s & "    AllocationRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstPayments_AfterUpdate()" & vbCrLf
    s = s & "    AllocationPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstInvoices_AfterUpdate()" & vbCrLf
    s = s & "    AllocationPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboKind_AfterUpdate()" & vbCrLf
    s = s & "    AllocationKindChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAuto_Click()" & vbCrLf
    s = s & "    DoAutoAllocate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAllocate_Click()" & vbCrLf
    s = s & "    DoAllocate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    DoRemoveAllocation Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmAllocation", s
    Exit Sub
EH:
    AbortForm "frmAllocation", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmBankTx()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmBankTx", "الحركات البنكية", "", 14742, 10206, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 14742, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الحركات البنكية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "إيداع وسحب، تسوية تحصيلات مدى بعمولتها، التحويل بين البنوك، والحركات الأخرى", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboType", "", 227, 1304, 3175, 454, "DEPOSIT;إيداع نقدية من صندوق;WITHDRAW;سحب نقدية إلى صندوق;SETTLEMENT;تسوية تحصيلات مدى;TRANSFER;تحويل إلى بنك آخر;OTHER_IN;وارد آخر (فوائد أو قرض);OTHER_OUT;صادر آخر (رسوم بنكية وغيرها)", 2, "0;3062")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblType", "نوع الحركة", 227, 992, 3175, 284, 9, False, CLR_MUTED, "cboType", 0)
    Set c = AddText("txtDate", "", 3515, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblDate", "التاريخ", 3515, 992, 1701, 284, 9, False, CLR_MUTED, "txtDate", 0)
    Set c = AddCombo("cboBank", "", 5330, 1304, 2948, 454, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblBank", "البنك", 5330, 992, 2948, 284, 9, False, CLR_MUTED, "cboBank", 0)
    Set c = AddCombo("cboToBank", "", 8392, 1304, 2948, 454, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblToBank", "إلى بنك (التحويل)", 8392, 992, 2948, 284, 9, False, CLR_MUTED, "cboToBank", 0)
    Set c = AddCombo("cboBox", "", 11453, 1304, 3062, 454, "SELECT b.CashBoxID, b.BoxName FROM [@CashBoxes] AS b ORDER BY b.BoxType DESC, b.BoxName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblBox", "الصندوق (إيداع / سحب)", 11453, 992, 3062, 284, 9, False, CLR_MUTED, "cboBox", 0)
    Set c = AddText("txtAmount", "", 227, 2183, 1814, 454)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblAmount", "المبلغ", 227, 1871, 1814, 284, 9, False, CLR_MUTED, "txtAmount", 0)
    Set c = AddText("txtFee", "", 2155, 2183, 1588, 454)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblFee", "عمولة مدى", 2155, 1871, 1588, 284, 9, False, CLR_MUTED, "txtFee", 0)
    Set c = AddText("txtFeeVAT", "", 3856, 2183, 1588, 454)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblFeeVAT", "ضريبة العمولة / الرسوم", 3856, 1871, 1588, 284, 9, False, CLR_MUTED, "txtFeeVAT", 0)
    Set c = AddCombo("cboCounter", "", 5557, 2183, 3969, 454, "SELECT a.AccountCode, a.AccountCode & '  ' & a.AccountName FROM [@Accounts] AS a WHERE IsPosting <> 0 AND IsActive <> 0 AND Nz(Level3Code, 0) NOT IN (1100, 1210) AND AccountCode NOT IN (1190, 1200, 1300, 2100) ORDER BY TreeKey", 2, "0;3856")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblCounter", "الحساب المقابل (الحركات الأخرى)", 5557, 1871, 3969, 284, 9, False, CLR_MUTED, "cboCounter", 0)
    Set c = AddText("txtReference", "", 9639, 2183, 1814, 454)
    Set c = AddLabel("lblReference", "مرجع البنك", 9639, 1871, 1814, 284, 9, False, CLR_MUTED, "txtReference", 0)
    Set c = AddText("txtDescription", "", 11567, 2183, 2948, 454)
    Set c = AddLabel("lblDescription", "البيان", 11567, 1871, 2948, 284, 9, False, CLR_MUTED, "txtDescription", 0)
    Set c = AddLabel("lblInfo", " ", 227, 2778, 11113, 567, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnSave", "حفظ الحركة", 11567, 2835, 2948, 510, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblListCap", "الحركات المسجلة", 227, 3515, 6804, 312, 10, True, CLR_MUTED, "", 0)
    Set c = AddList("lstTx", 227, 3856, 14288, 5443, 7, "0;1474;1361;1361;2268;1701;5670", True)
    c.RowSource = Tr("SELECT t.BankTxID, t.TxNumber AS [الرقم], Format(t.TxDate, 'yyyy/mm/dd') AS [التاريخ], IIf(t.TxType = 'DEPOSIT', 'إيداع', IIf(t.TxType = 'WITHDRAW', 'سحب', IIf(t.TxType = 'SETTLEMENT', 'تسوية مدى', IIf(t.TxType = 'TRANSFER', 'تحويل', IIf(t.TxType = 'OTHER_IN', 'وارد', 'صادر'))))) AS [النوع], k.BankName AS [البنك], Format(t.Amount, '#,##0.00') AS [مبلغ الحركة], t.Description AS [تفاصيل العملية] FROM BankTransactions AS t INNER JOIN [@Banks] AS k ON t.BankID = k.BankID ORDER BY t.TxDate DESC, t.BankTxID DESC")
    Set c = AddButton("btnDelete", "حذف الحركة", 227, 9469, 1701, 510, "danger")
    c.OnClick = EP
    Set c = AddButton("btnRecon", "التسوية البنكية", 2041, 9469, 1928, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13041, 9469, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    BankTxLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboType_AfterUpdate()" & vbCrLf
    s = s & "    BankTxTypeChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboBank_AfterUpdate()" & vbCrLf
    s = s & "    BankTxRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboToBank_AfterUpdate()" & vbCrLf
    s = s & "    BankTxRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboBox_AfterUpdate()" & vbCrLf
    s = s & "    BankTxRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtAmount_AfterUpdate()" & vbCrLf
    s = s & "    BankTxRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtFee_AfterUpdate()" & vbCrLf
    s = s & "    BankTxRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtFeeVAT_AfterUpdate()" & vbCrLf
    s = s & "    BankTxRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SaveBankTx Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    DeleteSelectedBankTx Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRecon_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmBankRecon"", 0, Me!cboBank.Value" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmBankTx", s
    Exit Sub
EH:
    AbortForm "frmBankTx", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmBankRecon()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmBankRecon", "التسوية البنكية", "", 15309, 10886, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "التسوية البنكية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "مطابقة كشف البنك مع الدفاتر: علِّم العمليات الظاهرة في الكشف", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboBank", "", 227, 1304, 3062, 454, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblBank", "البنك", 227, 992, 3062, 284, 9, False, CLR_MUTED, "cboBank", 0)
    Set c = AddText("txtStatementDate", "", 3402, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblStatementDate", "تاريخ كشف البنك", 3402, 992, 1701, 284, 9, False, CLR_MUTED, "txtStatementDate", 0)
    Set c = AddText("txtStatementBalance", "", 5216, 1304, 1928, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblStatementBalance", "رصيد الكشف في هذا التاريخ", 5216, 992, 1928, 284, 9, False, CLR_MUTED, "txtStatementBalance", 0)
    Set c = AddButton("btnStart", "بدء / تحديث التسوية", 7258, 1304, 2381, 454, "primary")
    c.OnClick = EP
    Set c = AddText("txtReconID", "", 9752, 1304, 340, 454)
    SetCtlProp c, "Visible", False
    Set c = AddRect("boxBook", 227, 1899, 3600, 964, CLR_SURFACE)
    Set c = AddLabel("lblBookCap", "الرصيد في الدفاتر", 369, 1984, 3316, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblBook", "-", 369, 2296, 3316, 482, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddRect("boxOutstanding", 3940, 1899, 3600, 964, CLR_SURFACE)
    Set c = AddLabel("lblOutstandingCap", "عمليات لم تظهر في الكشف", 4082, 1984, 3316, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblOutstanding", "-", 4082, 2296, 3316, 482, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddRect("boxAdjusted", 7653, 1899, 3600, 964, CLR_SURFACE)
    Set c = AddLabel("lblAdjustedCap", "الدفاتر بعد استبعادها", 7795, 1984, 3316, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblAdjusted", "-", 7795, 2296, 3316, 482, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddRect("boxDifference", 11366, 1899, 3600, 964, CLR_SURFACE)
    Set c = AddLabel("lblDifferenceCap", "الفرق مع الكشف", 11508, 1984, 3316, 284, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblDifference", "-", 11508, 2296, 3316, 482, 14, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblState", " ", 227, 2920, 14855, 539, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblOpenCap", "عمليات الدفاتر غير المطابقة (حتى تاريخ الكشف)", 227, 3515, 7371, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstOpen", 227, 3856, 7371, 4196, 7, "0;1134;1247;1247;1588;1021;1021", True)
    SetCtlProp c, "MultiSelect", 2
    c.OnDblClick = EP
    Set c = AddLabel("lblClearedCap", "المطابقة في هذه التسوية", 7711, 3515, 7371, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstCleared", 7711, 3856, 7371, 4196, 6, "0;1247;1474;1474;1361;1361", True)
    SetCtlProp c, "MultiSelect", 2
    c.OnDblClick = EP
    Set c = AddButton("btnClear", "مطابقة المحدد", 227, 8165, 1928, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnAddTx", "حركة بنكية جديدة", 2268, 8165, 2155, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnRefresh", "تحديث", 4536, 8165, 1247, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnUnclear", "إلغاء المطابقة", 7711, 8165, 1928, 510, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblReconsCap", "تسويات هذا البنك", 227, 8788, 6804, 312, 9, True, CLR_MUTED, "", 0)
    Set c = AddList("lstRecons", 227, 9129, 7371, 1531, 5, "0;1588;1588;1928;1361", True)
    c.AfterUpdate = EP
    Set c = AddButton("btnFinish", "اعتماد التسوية", 7711, 9129, 1928, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReopen", "إعادة فتح", 9752, 9129, 1474, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDeleteRecon", "حذف الجارية", 11339, 9129, 1588, 510, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 10149, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    BankReconLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboBank_AfterUpdate()" & vbCrLf
    s = s & "    BankReconBankChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstRecons_AfterUpdate()" & vbCrLf
    s = s & "    BankReconPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstOpen_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    BankReconClear Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstCleared_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    BankReconUnclear Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStart_Click()" & vbCrLf
    s = s & "    BankReconStart Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClear_Click()" & vbCrLf
    s = s & "    BankReconClear Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAddTx_Click()" & vbCrLf
    s = s & "    BankReconAddTx Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRefresh_Click()" & vbCrLf
    s = s & "    BankReconRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnclear_Click()" & vbCrLf
    s = s & "    BankReconUnclear Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnFinish_Click()" & vbCrLf
    s = s & "    BankReconFinish Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReopen_Click()" & vbCrLf
    s = s & "    BankReconReopen Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDeleteRecon_Click()" & vbCrLf
    s = s & "    BankReconDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmBankRecon", s
    Exit Sub
EH:
    AbortForm "frmBankRecon", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCheques()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCheques", "الشيكات", "", 15309, 10546, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE825), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الشيكات الواردة والصادرة", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تسجيل الشيك يسدد رصيد العميل أو المورد، ثم يُحصَّل في البنك أو يرتد", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboDirection", "", 227, 1304, 3402, 454, "IN;شيكات واردة (من العملاء);OUT;شيكات صادرة (للموردين)", 2, "0;3289")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblDirection", "النوع", 227, 992, 3402, 284, 9, False, CLR_MUTED, "cboDirection", 0)
    Set c = AddCombo("cboShow", "", 3742, 1304, 3629, 454, "PENDING;تحت التحصيل;DUE;مستحقة خلال 7 أيام أو فات استحقاقها;COLLECTED;المحصَّلة / المصروفة;BOUNCED;المرتدة;ALL;الكل", 2, "0;3515")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblShow", "عرض", 3742, 992, 3629, 284, 9, False, CLR_MUTED, "cboShow", 0)
    Set c = AddLabel("lblTotals", " ", 7484, 1304, 7598, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblNewCap", "تسجيل شيك جديد", 227, 1928, 6804, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddCombo("cboParty", "", 227, 2580, 3402, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblParty", "العميل", 227, 2268, 3402, 284, 9, False, CLR_MUTED, "cboParty", 0)
    Set c = AddText("txtChequeNo", "", 3742, 2580, 1701, 454)
    Set c = AddLabel("lblChequeNo", "رقم الشيك", 3742, 2268, 1701, 284, 9, False, CLR_MUTED, "txtChequeNo", 0)
    Set c = AddText("txtDrawerBank", "", 5557, 2580, 2268, 454)
    Set c = AddLabel("lblDrawerBank", "بنك الساحب (الوارد)", 5557, 2268, 2268, 284, 9, False, CLR_MUTED, "txtDrawerBank", 0)
    Set c = AddCombo("cboBank", "", 7938, 2580, 2495, 454, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblBank", "بنكنا (الصادر: المسحوب عليه)", 7938, 2268, 2495, 284, 9, False, CLR_MUTED, "cboBank", 0)
    Set c = AddText("txtIssueDate", "", 10546, 2580, 1474, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblIssueDate", "تاريخ الشيك", 10546, 2268, 1474, 284, 9, False, CLR_MUTED, "txtIssueDate", 0)
    Set c = AddText("txtDueDate", "", 12134, 2580, 1474, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblDueDate", "الاستحقاق", 12134, 2268, 1474, 284, 9, False, CLR_MUTED, "txtDueDate", 0)
    Set c = AddText("txtAmount", "", 13721, 2580, 1361, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblAmount", "المبلغ", 13721, 2268, 1361, 284, 9, False, CLR_MUTED, "txtAmount", 0)
    Set c = AddText("txtNotes", "", 227, 3402, 7598, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 227, 3090, 7598, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnSave", "تسجيل الشيك", 7938, 3402, 2495, 454, "primary")
    c.OnClick = EP
    Set c = AddList("lstCheques", 227, 4082, 14855, 4649, 9, "0;1361;1588;3062;1361;1474;1361;1361;2608", True)
    Set c = AddText("txtActionDate", "", 227, 9242, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblActionDate", "تاريخ العملية", 227, 8930, 1588, 284, 9, False, CLR_MUTED, "txtActionDate", 0)
    Set c = AddCombo("cboActionBank", "", 1928, 9242, 2495, 454, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblActionBank", "البنك (التحصيل / الصرف)", 1928, 8930, 2495, 284, 9, False, CLR_MUTED, "cboActionBank", 0)
    Set c = AddButton("btnCollect", "تحصيل في البنك", 4536, 9242, 1928, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnBounce", "ارتداد", 6577, 9242, 1247, 454, "danger")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "إلغاء الحالة", 7937, 9242, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 9638, 9242, 1021, 454, "danger")
    c.OnClick = EP
    Set c = AddButton("btnAttachments", "المرفقات", 10772, 9242, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 9866, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ChequesLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboDirection_AfterUpdate()" & vbCrLf
    s = s & "    ChequesDirectionChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboShow_AfterUpdate()" & vbCrLf
    s = s & "    ChequesRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SaveCheque Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCollect_Click()" & vbCrLf
    s = s & "    CollectCheque Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBounce_Click()" & vbCrLf
    s = s & "    BounceCheque Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    UndoCheque Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    DeleteSelectedCheque Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAttachments_Click()" & vbCrLf
    s = s & "    OpenAttachments ""CHEQUE"", Nz(Me!lstCheques.Value, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCheques", s
    Exit Sub
EH:
    AbortForm "frmCheques", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmAssets()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmAssets", "الأصول الثابتة", "", 15309, 11000, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الأصول الثابتة", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "سجل الأصول وقيد شرائها، والإهلاك بالقسط الثابت أو المتناقص، والبيع أو الاستبعاد", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtAssetName", "", 227, 1304, 3629, 454)
    Set c = AddLabel("lblAssetName", "اسم الأصل", 227, 992, 3629, 284, 9, False, CLR_MUTED, "txtAssetName", 0)
    Set c = AddCombo("cboAssetAccount", "", 3969, 1304, 3062, 454, "SELECT a.AccountCode, a.AccountCode & '  ' & a.AccountName FROM [@Accounts] AS a WHERE IsPosting <> 0 AND IsActive <> 0 AND AccountType = 'ASSET' AND Level2Code = 12 AND AccountCode <> 1790 ORDER BY TreeKey", 2, "0;2948")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblAssetAccount", "حساب الأصل (المجموعة)", 3969, 992, 3062, 284, 9, False, CLR_MUTED, "cboAssetAccount", 0)
    Set c = AddText("txtPurchaseDate", "", 7144, 1304, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblPurchaseDate", "تاريخ الشراء", 7144, 992, 1588, 284, 9, False, CLR_MUTED, "txtPurchaseDate", 0)
    Set c = AddText("txtCost", "", 8845, 1304, 1701, 454)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblCost", "التكلفة بدون الضريبة", 8845, 992, 1701, 284, 9, False, CLR_MUTED, "txtCost", 0)
    Set c = AddText("txtInputVAT", "", 10660, 1304, 1474, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblInputVAT", "ضريبة المدخلات", 10660, 992, 1474, 284, 9, False, CLR_MUTED, "txtInputVAT", 0)
    Set c = AddText("txtSalvage", "", 12247, 1304, 1474, 454)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddLabel("lblSalvage", "القيمة المتبقية", 12247, 992, 1474, 284, 9, False, CLR_MUTED, "txtSalvage", 0)
    Set c = AddText("txtLife", "", 13835, 1304, 1247, 454)
    SetCtlProp c, "Format", "0"
    c.AfterUpdate = EP
    Set c = AddLabel("lblLife", "العمر (شهر)", 13835, 992, 1247, 284, 9, False, CLR_MUTED, "txtLife", 0)
    Set c = AddText("txtAssetID", "", 15139, 907, 113, 227)
    SetCtlProp c, "Visible", False
    Set c = AddText("txtDepStart", "", 227, 2126, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblDepStart", "بداية الإهلاك", 227, 1814, 1588, 284, 9, False, CLR_MUTED, "txtDepStart", 0)
    Set c = AddCombo("cboSource", "", 1928, 2126, 3175, 454, "BANK;من البنك;CASHBOX;من صندوق;ACCOUNT;على حساب آخر (مستحقات أو قرض...);OPENING;موجود قبل البرنامج (رصيد افتتاحي)", 2, "0;3062")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblSource", "مصدر الشراء", 1928, 1814, 3175, 284, 9, False, CLR_MUTED, "cboSource", 0)
    Set c = AddCombo("cboBank", "", 5216, 2126, 2041, 454, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblBank", "البنك", 5216, 1814, 2041, 284, 9, False, CLR_MUTED, "cboBank", 0)
    Set c = AddCombo("cboBox", "", 7371, 2126, 1928, 454, "SELECT b.CashBoxID, b.BoxName FROM [@CashBoxes] AS b ORDER BY b.BoxType DESC, b.BoxName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblBox", "الصندوق", 7371, 1814, 1928, 284, 9, False, CLR_MUTED, "cboBox", 0)
    Set c = AddCombo("cboCounter", "", 9412, 2126, 3175, 454, "SELECT a.AccountCode, a.AccountCode & '  ' & a.AccountName FROM [@Accounts] AS a WHERE IsPosting <> 0 AND IsActive <> 0 AND Nz(Level3Code, 0) NOT IN (1100, 1210) AND AccountCode NOT IN (1190, 1200, 1300, 2100) ORDER BY TreeKey", 2, "0;3062")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblCounter", "الحساب الدائن", 9412, 1814, 3175, 284, 9, False, CLR_MUTED, "cboCounter", 0)
    Set c = AddText("txtOpeningAccum", "", 12701, 2126, 2381, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblOpeningAccum", "إهلاك سابق", 12701, 1814, 2381, 284, 9, False, CLR_MUTED, "txtOpeningAccum", 0)
    Set c = AddText("txtNotes", "", 227, 2948, 1928, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 227, 2636, 1928, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddCombo("cboDepMethod", "", 2268, 2948, 1474, 454, "SL;القسط الثابت;DB;القسط المتناقص", 2, "0;1361")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblDepMethod", "طريقة الإهلاك", 2268, 2636, 1474, 284, 9, False, CLR_MUTED, "cboDepMethod", 0)
    Set c = AddText("txtDepRate", "", 3856, 2948, 567, 454)
    SetCtlProp c, "Format", "0%"
    c.AfterUpdate = EP
    Set c = AddLabel("lblDepRate", "النسبة السنوية", 3856, 2636, 567, 284, 9, False, CLR_MUTED, "txtDepRate", 0)
    Set c = AddCombo("cboCenter", "", 4536, 2948, 1928, 454, "SELECT c.CostCenterID, c.CenterName FROM [@CostCenters] AS c WHERE c.IsActive <> 0 ORDER BY c.CenterCode", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblCenter", "مركز التكلفة", 4536, 2636, 1928, 284, 9, False, CLR_MUTED, "cboCenter", 0)
    Set c = AddButton("btnSave", "حفظ الأصل", 6577, 2948, 1701, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnNew", "أصل جديد", 8391, 2948, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 9978, 2948, 1021, 454, "danger")
    c.OnClick = EP
    Set c = AddButton("btnDepreciation", "الإهلاك الشهري", 11112, 2948, 1814, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة السجل", 13039, 2948, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblAssetInfo", " ", 227, 3515, 14855, 567, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstAssets", 227, 4139, 14855, 4536, 9, "0;1247;3402;2495;1361;1588;1588;1701;1021", True)
    c.RowSource = Tr("SELECT AssetID, AssetCode AS [الرقم], AssetName AS [الأصل], AssetGroup AS [المجموعة], Format(PurchaseDate, 'yyyy/mm/dd') AS [الشراء], Format(q.Cost, '#,##0.00') AS [تكلفة الأصل], Format(AccumDep, '#,##0.00') AS [مجمع الإهلاك], Format(BookValue, '#,##0.00') AS [القيمة الدفترية], q.StatusName AS [الحالة] FROM FixedAssetsQuery AS q ORDER BY q.Status, q.AssetCode")
    c.AfterUpdate = EP
    Set c = AddLabel("lblDisposeCap", "بيع الأصل المعروض أو استبعاده", 227, 8788, 6804, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddText("txtDisposalDate", "", 227, 9497, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblDisposalDate", "التاريخ", 227, 9185, 1588, 284, 9, False, CLR_MUTED, "txtDisposalDate", 0)
    Set c = AddCombo("cboDisposalTo", "", 1928, 9497, 2608, 454, "BANK;بيع - الثمن في البنك;CASHBOX;بيع - الثمن في صندوق;NONE;استبعاد بدون ثمن (تلف أو فقد)", 2, "0;3062")
    SetCtlProp c, "LimitToList", True
    SetCtlProp c, "ListWidth", "5.6cm"
    Set c = AddLabel("lblDisposalTo", "الطريقة", 1928, 9185, 2608, 284, 9, False, CLR_MUTED, "cboDisposalTo", 0)
    Set c = AddText("txtProceeds", "", 4649, 9497, 1361, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblProceeds", "الثمن قبل الضريبة", 4649, 9185, 1361, 284, 9, False, CLR_MUTED, "txtProceeds", 0)
    Set c = AddCheck("chkDisposalVAT", "", 6124, 9582)
    Set c = AddLabel("lblDisposalVAT", "خاضع للضريبة", 6493, 9497, 992, 454, 10, False, CLR_TEXT, "chkDisposalVAT", 0)
    Set c = AddCombo("cboDisposalBank", "", 7598, 9497, 1588, 454, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblDisposalBank", "البنك", 7598, 9185, 1588, 284, 9, False, CLR_MUTED, "cboDisposalBank", 0)
    Set c = AddCombo("cboDisposalBox", "", 9299, 9497, 1474, 454, "SELECT b.CashBoxID, b.BoxName FROM [@CashBoxes] AS b ORDER BY b.BoxType DESC, b.BoxName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblDisposalBox", "الصندوق", 9299, 9185, 1474, 284, 9, False, CLR_MUTED, "cboDisposalBox", 0)
    Set c = AddButton("btnDispose", "بيع / استبعاد", 10886, 9497, 1588, 454, "danger")
    c.OnClick = EP
    Set c = AddButton("btnUndoDispose", "إلغاء الاستبعاد", 12587, 9497, 1814, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnChanges", "إعادة التقييم والنقل", 10887, 10206, 2608, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 10206, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    AssetsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboSource_AfterUpdate()" & vbCrLf
    s = s & "    AssetSourceChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboDepMethod_AfterUpdate()" & vbCrLf
    s = s & "    AssetMethodChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstAssets_AfterUpdate()" & vbCrLf
    s = s & "    AssetPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtCost_AfterUpdate()" & vbCrLf
    s = s & "    AssetRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtSalvage_AfterUpdate()" & vbCrLf
    s = s & "    AssetRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtLife_AfterUpdate()" & vbCrLf
    s = s & "    AssetRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtDepRate_AfterUpdate()" & vbCrLf
    s = s & "    AssetRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    AssetSave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    AssetNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    AssetDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDepreciation_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmDepreciation"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintAssets Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDispose_Click()" & vbCrLf
    s = s & "    AssetDispose Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndoDispose_Click()" & vbCrLf
    s = s & "    AssetUndoDisposal Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnChanges_Click()" & vbCrLf
    s = s & "    AssetOpenChanges Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmAssets", s
    Exit Sub
EH:
    AbortForm "frmAssets", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmDepreciation()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmDepreciation", "الإهلاك الشهري", "", 11340, 9299, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 11340, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الإهلاك الشهري", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "قيد إهلاك كل شهر بالترتيب: مصروف الإهلاك ومجمع الإهلاك لكل أصل", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtThrough", "", 227, 1304, 1928, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblThrough", "حتى شهر (أي يوم فيه)", 227, 992, 1928, 284, 9, False, CLR_MUTED, "txtThrough", 0)
    Set c = AddButton("btnRun", "تسجيل الإهلاك حتى هذا الشهر", 2268, 1304, 3402, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndo", "حذف آخر شهر", 5783, 1304, 1701, 454, "danger")
    c.OnClick = EP
    Set c = AddButton("btnAssets", "الأصول", 7598, 1304, 1361, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblNext", " ", 227, 1928, 10886, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstPreview", 227, 2381, 10886, 3062, 2, "7938;2495", True)
    c.RowSourceType = "Value List"
    Set c = AddLabel("lblRunsCap", "قيود الإهلاك المسجلة", 227, 5557, 6804, 312, 10, True, CLR_MUTED, "", 0)
    Set c = AddList("lstRuns", 227, 5897, 10886, 2495, 5, "0;1928;1701;2268;2268", True)
    c.RowSource = Tr("SELECT RunID, RunNumber AS [القيد], Format(RunMonth, 'yyyy/mm') AS [الشهر], Format(TotalAmount, '#,##0.00') AS [الإهلاك], Format(CreatedAt, 'yyyy/mm/dd') AS [سُجِّل في] FROM DepreciationRuns ORDER BY RunMonth DESC")
    Set c = AddButton("btnClose", "إغلاق", 9639, 8562, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    DepreciationLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRun_Click()" & vbCrLf
    s = s & "    DepreciationRun Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndo_Click()" & vbCrLf
    s = s & "    DepreciationUndo Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAssets_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAssets"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmDepreciation", s
    Exit Sub
EH:
    AbortForm "frmDepreciation", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmAssetChanges()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmAssetChanges", "إعادة تقييم الأصول ونقلها", "", 12474, 9412, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12474, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "إعادة التقييم والنقل", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "قيمة جديدة للأصل وعمره الباقي، أو نقله إلى فرع أو مركز تكلفة آخر", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtAssetID", "", 12304, 907, 113, 227)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblAsset", " ", 227, 1247, 12020, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblRevalCap", "إعادة التقييم", 227, 1814, 6804, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddText("txtRevalDate", "", 227, 2495, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    c.AfterUpdate = EP
    Set c = AddLabel("lblRevalDate", "التاريخ", 227, 2183, 1588, 284, 9, False, CLR_MUTED, "txtRevalDate", 0)
    Set c = AddText("txtNewValue", "", 1928, 2495, 1701, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblNewValue", "القيمة الجديدة", 1928, 2183, 1701, 284, 9, False, CLR_MUTED, "txtNewValue", 0)
    Set c = AddText("txtMonthsLeft", "", 3742, 2495, 1361, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblMonthsLeft", "العمر الباقي (شهر)", 3742, 2183, 1361, 284, 9, False, CLR_MUTED, "txtMonthsLeft", 0)
    Set c = AddText("txtRevalNotes", "", 5216, 2495, 3175, 454)
    Set c = AddLabel("lblRevalNotes", "ملاحظات", 5216, 2183, 3175, 284, 9, False, CLR_MUTED, "txtRevalNotes", 0)
    Set c = AddButton("btnRevalue", "إعادة التقييم", 8505, 2495, 1701, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndoReval", "حذف آخر تقييم", 10319, 2495, 1928, 454, "danger")
    c.OnClick = EP
    Set c = AddList("lstRevals", 227, 3062, 12020, 1928, 9, "0;1134;1247;1588;1588;1361;1361;1361;1134", True)
    Set c = AddLabel("lblTransferCap", "النقل إلى فرع أو مركز تكلفة آخر", 227, 5160, 6804, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddText("txtTransferDate", "", 227, 5840, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTransferDate", "التاريخ", 227, 5528, 1588, 284, 9, False, CLR_MUTED, "txtTransferDate", 0)
    Set c = AddCombo("cboToCenter", "", 1928, 5840, 2268, 454, "SELECT c.CostCenterID, c.CenterName FROM [@CostCenters] AS c WHERE c.IsActive <> 0 ORDER BY c.CenterCode", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblToCenter", "إلى مركز التكلفة", 1928, 5528, 2268, 284, 9, False, CLR_MUTED, "cboToCenter", 0)
    Set c = AddText("txtTransferNotes", "", 4309, 5840, 4082, 454)
    Set c = AddLabel("lblTransferNotes", "ملاحظات", 4309, 5528, 4082, 284, 9, False, CLR_MUTED, "txtTransferNotes", 0)
    Set c = AddButton("btnTransfer", "نقل الأصل", 8505, 5840, 1701, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndoTransfer", "حذف آخر نقل", 10319, 5840, 1928, 454, "danger")
    c.OnClick = EP
    Set c = AddList("lstTransfers", 227, 6407, 12020, 2041, 7, "0;1134;1247;2268;2268;1814;1814", True)
    Set c = AddButton("btnClose", "إغلاق", 10773, 8675, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    AssetChangesLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtRevalDate_AfterUpdate()" & vbCrLf
    s = s & "    AssetChangesRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRevalue_Click()" & vbCrLf
    s = s & "    AssetChangesRevalue Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndoReval_Click()" & vbCrLf
    s = s & "    AssetChangesUndoReval Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTransfer_Click()" & vbCrLf
    s = s & "    AssetChangesTransfer Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndoTransfer_Click()" & vbCrLf
    s = s & "    AssetChangesUndoTransfer Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmAssetChanges", s
    Exit Sub
EH:
    AbortForm "frmAssetChanges", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPayrollLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPayrollLines", "أسطر مسير الرواتب", "SELECT * FROM PayrollLines WHERE PayrollRunID = 0 ORDER BY EmployeeName", 14855, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddText("EmployeeName", "EmployeeName", 28, 0, 2041, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("Basic", "Basic", 2097, 0, 1134, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("Housing", "Housing", 3259, 0, 1134, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("OtherAllow", "OtherAllow", 4421, 0, 1134, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("Overtime", "Overtime", 5583, 0, 1021, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("Additions", "Additions", 6632, 0, 1021, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("AbsenceDeduction", "AbsenceDeduction", 7681, 0, 1021, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("AdvanceDeduction", "AdvanceDeduction", 8730, 0, 1021, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("OtherDeduction", "OtherDeduction", 9779, 0, 1021, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("GosiEmployee", "GosiEmployee", 10828, 0, 1021, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("SalaryTax", "SalaryTax", 11877, 0, 907, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("NetPay", "NetPay", 12812, 0, 1247, 425)
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("Notes", "Notes", 14087, 0, 737, 425)
    c.AfterUpdate = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    AuditFormBefore Me, ""PayrollLines"", ""PayrollLineID""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    AuditFormAfter Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Overtime_AfterUpdate()" & vbCrLf
    s = s & "    PayrollLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Additions_AfterUpdate()" & vbCrLf
    s = s & "    PayrollLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub AbsenceDeduction_AfterUpdate()" & vbCrLf
    s = s & "    PayrollLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub AdvanceDeduction_AfterUpdate()" & vbCrLf
    s = s & "    PayrollLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub OtherDeduction_AfterUpdate()" & vbCrLf
    s = s & "    PayrollLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Notes_AfterUpdate()" & vbCrLf
    s = s & "    PayrollLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPayrollLines", s
    Exit Sub
EH:
    AbortForm "frmPayrollLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPayroll()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPayroll", "مسير الرواتب", "", 15309, 10433, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "مسير الرواتب", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "مسير كل شهر: الرواتب والبدلات والإضافي والخصومات والتأمينات، ثم الترحيل والصرف", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboRun", "", 227, 1304, 2835, 454, "SELECT PayrollRunID, Format(PayMonth, 'yyyy/mm') & '  ' & IIf(Status = 'DRAFT', 'مسودة', IIf(PaidAmount <> 0, 'مرحَّل ومصروف', 'مرحَّل')) FROM PayrollRuns ORDER BY PayMonth DESC", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblRun", "المسيرات", 227, 992, 2835, 284, 9, False, CLR_MUTED, "cboRun", 0)
    Set c = AddText("txtMonth", "", 3175, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm"
    Set c = AddLabel("lblMonth", "شهر جديد", 3175, 992, 1701, 284, 9, False, CLR_MUTED, "txtMonth", 0)
    Set c = AddButton("btnCreate", "إنشاء مسير الشهر", 4990, 1304, 2041, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnRebuild", "إعادة الإنشاء", 7144, 1304, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPost", "ترحيل المسير", 8817, 1304, 1588, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUnpost", "إلغاء الترحيل", 10490, 1304, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف المسودة", 12163, 1304, 1474, 454, "danger")
    c.OnClick = EP
    Set c = AddText("txtRunID", "", 15139, 907, 113, 227)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblState", " ", 227, 1899, 14855, 340, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCol1", "الموظف", 255, 2325, 2041, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الأساسي", 2324, 2325, 1134, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "السكن", 3486, 2325, 1134, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "بدلات أخرى", 4648, 2325, 1134, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "الإضافي", 5810, 2325, 1021, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "مكافآت", 6859, 2325, 1021, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol7", "غياب", 7908, 2325, 1021, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol8", "سلفة", 8957, 2325, 1021, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol9", "جزاءات", 10006, 2325, 1021, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol10", "التأمينات", 11055, 2325, 1021, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol11", "الضريبة", 12104, 2325, 907, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol12", "الصافي", 13039, 2325, 1247, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol13", "ملاحظات", 14314, 2325, 737, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmPayrollLines", 227, 2665, 14855, 5330)
    Set c = AddLabel("lblTotals", " ", 227, 8108, 14855, 369, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtPaidDate", "", 227, 8845, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblPaidDate", "تاريخ الصرف", 227, 8533, 1588, 284, 9, False, CLR_MUTED, "txtPaidDate", 0)
    Set c = AddCombo("cboPaidFrom", "", 1928, 8845, 1701, 454, "BANK;من البنك;CASHBOX;من صندوق", 2, "0;1588")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblPaidFrom", "الصرف", 1928, 8533, 1701, 284, 9, False, CLR_MUTED, "cboPaidFrom", 0)
    Set c = AddCombo("cboBank", "", 3742, 8845, 2268, 454, "SELECT k.BankID, k.BankName FROM [@Banks] AS k WHERE k.IsActive <> 0 ORDER BY k.BankName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblBank", "البنك", 3742, 8533, 2268, 284, 9, False, CLR_MUTED, "cboBank", 0)
    Set c = AddCombo("cboBox", "", 6124, 8845, 2041, 454, "SELECT b.CashBoxID, b.BoxName FROM [@CashBoxes] AS b ORDER BY b.BoxType DESC, b.BoxName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblBox", "الصندوق", 6124, 8533, 2041, 284, 9, False, CLR_MUTED, "cboBox", 0)
    Set c = AddButton("btnPay", "تسجيل الصرف", 8278, 8845, 1701, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUndoPay", "إلغاء الصرف", 10093, 8845, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة المسير", 11794, 8845, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnEmployees", "رواتب الموظفين", 227, 9724, 1928, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtGosiEE", "", 2268, 9724, 1418, 454)
    SetCtlProp c, "Format", "0.00%"
    Set c = AddLabel("lblGosiEE", "حصة الموظف المواطن", 2268, 9412, 1418, 284, 9, False, CLR_MUTED, "txtGosiEE", 0)
    Set c = AddText("txtGosiER", "", 3799, 9724, 1418, 454)
    SetCtlProp c, "Format", "0.00%"
    Set c = AddLabel("lblGosiER", "حصة المنشأة (مواطن)", 3799, 9412, 1418, 284, 9, False, CLR_MUTED, "txtGosiER", 0)
    Set c = AddText("txtGosiNonSaudi", "", 5330, 9724, 1418, 454)
    SetCtlProp c, "Format", "0.00%"
    Set c = AddLabel("lblGosiNonSaudi", "المنشأة (غير مواطن)", 5330, 9412, 1418, 284, 9, False, CLR_MUTED, "txtGosiNonSaudi", 0)
    Set c = AddText("txtGosiMin", "", 6861, 9724, 1304, 454)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddLabel("lblGosiMin", "الحد الأدنى للأجر", 6861, 9412, 1304, 284, 9, False, CLR_MUTED, "txtGosiMin", 0)
    Set c = AddText("txtGosiMax", "", 8278, 9724, 1304, 454)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddLabel("lblGosiMax", "الحد الأعلى للأجر", 8278, 9412, 1304, 284, 9, False, CLR_MUTED, "txtGosiMax", 0)
    Set c = AddText("txtTaxExemption", "", 9695, 9724, 1247, 454)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddLabel("lblTaxExemption", "إعفاء الضريبة السنوي", 9695, 9412, 1247, 284, 9, False, CLR_MUTED, "txtTaxExemption", 0)
    Set c = AddButton("btnSaveGosi", "حفظ نسب التأمينات", 11055, 9724, 2041, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "رجوع", 13608, 9724, 1474, 454, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    PayrollLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboRun_AfterUpdate()" & vbCrLf
    s = s & "    PayrollPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCreate_Click()" & vbCrLf
    s = s & "    PayrollCreate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRebuild_Click()" & vbCrLf
    s = s & "    PayrollRebuild Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPost_Click()" & vbCrLf
    s = s & "    PayrollPost Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnpost_Click()" & vbCrLf
    s = s & "    PayrollUnpost Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    PayrollDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPay_Click()" & vbCrLf
    s = s & "    PayrollPay Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUndoPay_Click()" & vbCrLf
    s = s & "    PayrollUndoPay Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintPayroll Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnEmployees_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmEmployeePay""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveGosi_Click()" & vbCrLf
    s = s & "    SaveGosiRates Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPayroll", s
    Exit Sub
EH:
    AbortForm "frmPayroll", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmBudgetLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmBudgetLines", "أسطر الموازنة", "SELECT * FROM BudgetLines WHERE BudgetID = 0 ORDER BY AccountCode", 14855, 397, False, True, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddCombo("AccountCode", "AccountCode", 28, 0, 2211, 397, "SELECT a.AccountCode, a.AccountCode & '  ' & a.AccountName FROM [@Accounts] AS a WHERE AccountType IN ('REVENUE', 'EXPENSE') AND IsActive <> 0 ORDER BY TreeKey", 2, "0;3118")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddCombo("CostCenterID", "CostCenterID", 2267, 0, 1191, 397, "SELECT c.CostCenterID, c.CenterName FROM [@CostCenters] AS c WHERE c.IsActive <> 0 ORDER BY c.CenterCode", 2, "0;1701")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddText("M1", "M1", 3486, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M2", "M2", 4336, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M3", "M3", 5186, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M4", "M4", 6036, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M5", "M5", 6886, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M6", "M6", 7736, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M7", "M7", 8586, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M8", "M8", 9436, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M9", "M9", 10286, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M10", "M10", 11136, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M11", "M11", 11986, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("M12", "M12", 12836, 0, 822, 397)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("txtYearTotal", "=Nz([M1],0)+Nz([M2],0)+Nz([M3],0)+Nz([M4],0)+Nz([M5],0)+Nz([M6],0)+Nz([M7],0)+Nz([M8],0)+Nz([M9],0)+Nz([M10],0)+Nz([M11],0)+Nz([M12],0)", 13686, 0, 964, 397)
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0"
    Set c = AddText("BudgetID", "BudgetID", 14678, 0, 28, 397)
    SetCtlProp c, "Visible", False
    m_frm.BeforeInsert = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeInsert(Cancel As Integer)" & vbCrLf
    s = s & "    BudgetLineInsert Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    BudgetLineCheck Me, Cancel" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    BudgetLineSaved Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmBudgetLines", s
    Exit Sub
EH:
    AbortForm "frmBudgetLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmBudget()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmBudget", "الموازنة التقديرية", "", 15309, 10886, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8A5), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الموازنة التقديرية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "مبلغ شهري لكل حساب إيرادات أو مصروفات (ويمكن لكل مركز)، ثم المقارنة بالفعلي", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboBudget", "", 227, 1304, 2608, 454, "SELECT BudgetID, BudgetYear & '  ' & BudgetName FROM Budgets ORDER BY BudgetYear DESC", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblBudget", "الموازنة", 227, 992, 2608, 284, 9, False, CLR_MUTED, "cboBudget", 0)
    Set c = AddText("txtYear", "", 2948, 1304, 1021, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblYear", "سنة جديدة", 2948, 992, 1021, 284, 9, False, CLR_MUTED, "txtYear", 0)
    Set c = AddButton("btnCreate", "إنشاء موازنة", 4082, 1304, 1588, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnAddAccounts", "إضافة كل الحسابات", 5783, 1304, 1928, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtFillYear", "", 7825, 1304, 1021, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblFillYear", "فعلي سنة", 7825, 992, 1021, 284, 9, False, CLR_MUTED, "txtFillYear", 0)
    Set c = AddText("txtPercent", "", 8959, 1304, 1021, 454)
    SetCtlProp c, "Format", "0%"
    Set c = AddLabel("lblPercent", "زيادة", 8959, 992, 1021, 284, 9, False, CLR_MUTED, "txtPercent", 0)
    Set c = AddButton("btnFill", "ملء من الفعلي", 10093, 1304, 1701, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtAnnual", "", 11907, 1304, 1247, 454)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddLabel("lblAnnual", "مبلغ سنوي", 11907, 992, 1247, 284, 9, False, CLR_MUTED, "txtAnnual", 0)
    Set c = AddButton("btnSpread", "توزيع على الأشهر", 13268, 1304, 1814, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtBudgetID", "", 15139, 907, 113, 227)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblCol1", "الحساب", 255, 1956, 2211, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "المركز", 2494, 1956, 1191, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "يناير", 3713, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "فبراير", 4563, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "مارس", 5413, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "أبريل", 6263, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol7", "مايو", 7113, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol8", "يونيو", 7963, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol9", "يوليو", 8813, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol10", "أغسطس", 9663, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol11", "سبتمبر", 10513, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol12", "أكتوبر", 11363, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol13", "نوفمبر", 12213, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol14", "ديسمبر", 13063, 1956, 822, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol15", "السنة", 13913, 1956, 964, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmBudgetLines", 227, 2296, 14855, 3912)
    Set c = AddLabel("lblTotals", " ", 227, 6294, 11340, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnDelete", "حذف الموازنة", 13381, 6237, 1701, 425, "danger")
    c.OnClick = EP
    Set c = AddText("txtFrom", "", 227, 7116, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFrom", "مقارنة من", 227, 6804, 1588, 284, 9, False, CLR_MUTED, "txtFrom", 0)
    Set c = AddText("txtTo", "", 1928, 7116, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTo", "إلى", 1928, 6804, 1588, 284, 9, False, CLR_MUTED, "txtTo", 0)
    Set c = AddButton("btnCompare", "الموازنة مقابل الفعلي", 3629, 7116, 2381, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة المقارنة", 6124, 7116, 1701, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblVariance", " ", 7938, 7116, 7144, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstVariance", 227, 7711, 14855, 2381, 9, "0;1134;3402;1928;1701;1701;1701;1021;1361", True)
    Set c = AddButton("btnClose", "إغلاق", 13608, 10206, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    BudgetLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboBudget_AfterUpdate()" & vbCrLf
    s = s & "    BudgetPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCreate_Click()" & vbCrLf
    s = s & "    BudgetCreate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAddAccounts_Click()" & vbCrLf
    s = s & "    BudgetAddAccounts Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnFill_Click()" & vbCrLf
    s = s & "    BudgetFill Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSpread_Click()" & vbCrLf
    s = s & "    BudgetSpread Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    BudgetDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCompare_Click()" & vbCrLf
    s = s & "    BudgetCompare Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintBudgetVariance Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmBudget", s
    Exit Sub
EH:
    AbortForm "frmBudget", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmAccounting()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmAccounting", "المحاسبة والمالية", "", 18370, 9527, False, False, False, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 18370, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المحاسبة والمالية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "كل شاشات الحسابات في مكان واحد", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddRect("boxNavJournal", 14628, 1134, 3402, 1106, RGB(31, 58, 95))
    Set c = AddIcon("icoTileJournal", ChrW(&HE8F1), 14628, 1191, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileJournal", "قيود اليومية", 14628, 1633, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintJournal", "كل القيود وميزان المراجعة", 14628, 1939, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileJournal", "قيود اليومية", 14628, 1134, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmJournal"
    c.OnClick = EP
    Set c = AddRect("boxNavAccounts", 11056, 1134, 3402, 1106, RGB(57, 73, 171))
    Set c = AddIcon("icoTileAccounts", ChrW(&HE8FD), 11056, 1191, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileAccounts", "دليل الحسابات", 11056, 1633, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintAccounts", "شجرة الحسابات", 11056, 1939, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileAccounts", "دليل الحسابات", 11056, 1134, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmAccounts"
    c.OnClick = EP
    Set c = AddRect("boxNavManual", 7484, 1134, 3402, 1106, RGB(94, 53, 177))
    Set c = AddIcon("icoTileManual", ChrW(&HE8F1), 7484, 1191, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileManual", "قيد يدوي", 7484, 1633, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintManual", "قيود التسوية والافتتاح", 7484, 1939, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileManual", "قيد يدوي", 7484, 1134, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmManualEntry"
    c.OnClick = EP
    Set c = AddRect("boxNavOpening", 3912, 1134, 3402, 1106, RGB(0, 96, 100))
    Set c = AddIcon("icoTileOpening", ChrW(&HE8F1), 3912, 1191, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileOpening", "أرصدة بداية التشغيل", 3912, 1633, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintOpening", "الحسابات والعملاء والموردون والصناديق", 3912, 1939, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileOpening", "أرصدة بداية التشغيل", 3912, 1134, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmOpeningBalances"
    c.OnClick = EP
    Set c = AddRect("boxNavLedger", 340, 1134, 3402, 1106, RGB(30, 136, 229))
    Set c = AddIcon("icoTileLedger", ChrW(&HE8A5), 340, 1191, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileLedger", "كشف حساب", 340, 1633, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintLedger", "حركة حساب ودفتر الأستاذ", 340, 1939, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileLedger", "كشف حساب", 340, 1134, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmLedger"
    c.OnClick = EP
    Set c = AddRect("boxNavFinancials", 14628, 2410, 3402, 1106, RGB(0, 121, 107))
    Set c = AddIcon("icoTileFinancials", ChrW(&HE8A5), 14628, 2467, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileFinancials", "الحسابات الختامية", 14628, 2909, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintFinancials", "قائمة الدخل والميزانية", 14628, 3215, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileFinancials", "الحسابات الختامية", 14628, 2410, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmFinancials"
    c.OnClick = EP
    Set c = AddRect("boxNavClosing", 11056, 2410, 3402, 1106, RGB(84, 110, 122))
    Set c = AddIcon("icoTileClosing", ChrW(&HE713), 11056, 2467, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileClosing", "إقفال الفترات", 11056, 2909, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintClosing", "إقفال الفترة والسنة المالية", 11056, 3215, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileClosing", "إقفال الفترات", 11056, 2410, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmPeriodClosing"
    c.OnClick = EP
    Set c = AddRect("boxNavVat", 7484, 2410, 3402, 1106, RGB(216, 27, 96))
    Set c = AddIcon("icoTileVat", ChrW(&HE8A5), 7484, 2467, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileVat", "الإقرار الضريبي", 7484, 2909, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintVat", "ضريبة القيمة المضافة", 7484, 3215, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileVat", "الإقرار الضريبي", 7484, 2410, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmVatReturn"
    c.OnClick = EP
    Set c = AddRect("boxNavAging", 3912, 2410, 3402, 1106, RGB(229, 57, 53))
    Set c = AddIcon("icoTileAging", ChrW(&HE716), 3912, 2467, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileAging", "أعمار الديون", 3912, 2909, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintAging", "العملاء والموردون حسب الاستحقاق", 3912, 3215, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileAging", "أعمار الديون", 3912, 2410, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmAging"
    c.OnClick = EP
    Set c = AddRect("boxNavInstallments", 340, 2410, 3402, 1106, RGB(191, 54, 12))
    Set c = AddIcon("icoTileInstallments", ChrW(&HE716), 340, 2467, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileInstallments", "البيع بالتقسيط", 340, 2909, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintInstallments", "جداول الأقساط وتحصيلها والمتأخر", 340, 3215, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileInstallments", "البيع بالتقسيط", 340, 2410, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmInstallments"
    c.OnClick = EP
    Set c = AddRect("boxNavLoyalty", 14628, 3686, 3402, 1106, RGB(245, 124, 0))
    Set c = AddIcon("icoTileLoyalty", ChrW(&HE716), 14628, 3743, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileLoyalty", "نقاط الولاء", 14628, 4185, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintLoyalty", "النقاط والكوبونات وبطاقات الهدايا", 14628, 4491, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileLoyalty", "نقاط الولاء", 14628, 3686, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmLoyalty"
    c.OnClick = EP
    Set c = AddRect("boxNavBanks", 11056, 3686, 3402, 1106, RGB(0, 137, 123))
    Set c = AddIcon("icoTileBanks", ChrW(&HE825), 11056, 3743, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileBanks", "البنوك", 11056, 4185, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintBanks", "الحسابات البنكية والتسوية", 11056, 4491, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileBanks", "البنوك", 11056, 3686, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmBanks"
    c.OnClick = EP
    Set c = AddRect("boxNavCheques", 7484, 3686, 3402, 1106, RGB(67, 160, 71))
    Set c = AddIcon("icoTileCheques", ChrW(&HE825), 7484, 3743, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileCheques", "الشيكات", 7484, 4185, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintCheques", "الواردة والصادرة", 7484, 4491, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileCheques", "الشيكات", 7484, 3686, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmCheques"
    c.OnClick = EP
    Set c = AddRect("boxNavAssets", 3912, 3686, 3402, 1106, RGB(251, 140, 0))
    Set c = AddIcon("icoTileAssets", ChrW(&HE7B8), 3912, 3743, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileAssets", "الأصول الثابتة", 3912, 4185, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintAssets", "الشراء والبيع والاستبعاد", 3912, 4491, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileAssets", "الأصول الثابتة", 3912, 3686, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmAssets"
    c.OnClick = EP
    Set c = AddRect("boxNavDepreciation", 340, 3686, 3402, 1106, RGB(239, 108, 0))
    Set c = AddIcon("icoTileDepreciation", ChrW(&HE7B8), 340, 3743, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileDepreciation", "الإهلاك الشهري", 340, 4185, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintDepreciation", "تسجيل إهلاك الأصول", 340, 4491, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileDepreciation", "الإهلاك الشهري", 340, 3686, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmDepreciation"
    c.OnClick = EP
    Set c = AddRect("boxNavPayroll", 14628, 4962, 3402, 1106, RGB(142, 36, 170))
    Set c = AddIcon("icoTilePayroll", ChrW(&HE8D7), 14628, 5019, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTilePayroll", "الرواتب", 14628, 5461, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintPayroll", "مسير الرواتب والتأمينات", 14628, 5767, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTilePayroll", "الرواتب", 14628, 4962, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmPayroll"
    c.OnClick = EP
    Set c = AddRect("boxNavHR", 11056, 4962, 3402, 1106, RGB(173, 20, 87))
    Set c = AddIcon("icoTileHR", ChrW(&HE8D7), 11056, 5019, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileHR", "الموارد البشرية", 11056, 5461, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintHR", "الوثائق والعقود والحضور", 11056, 5767, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileHR", "الموارد البشرية", 11056, 4962, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmHR"
    c.OnClick = EP
    Set c = AddRect("boxNavCenters", 7484, 4962, 3402, 1106, RGB(0, 131, 143))
    Set c = AddIcon("icoTileCenters", ChrW(&HE8FD), 7484, 5019, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileCenters", "مراكز التكلفة", 7484, 5461, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintCenters", "الفروع والأقسام", 7484, 5767, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileCenters", "مراكز التكلفة", 7484, 4962, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmCostCenters"
    c.OnClick = EP
    Set c = AddRect("boxNavBudget", 3912, 4962, 3402, 1106, RGB(121, 85, 72))
    Set c = AddIcon("icoTileBudget", ChrW(&HE8A5), 3912, 5019, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileBudget", "الموازنة", 3912, 5461, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintBudget", "الموازنة مقابل الفعلي", 3912, 5767, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileBudget", "الموازنة", 3912, 4962, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmBudget"
    c.OnClick = EP
    Set c = AddRect("boxNavRecurring", 340, 4962, 3402, 1106, RGB(198, 40, 40))
    Set c = AddIcon("icoTileRecurring", ChrW(&HE8C7), 340, 5019, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileRecurring", "المصروفات المتكررة", 340, 5461, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintRecurring", "الإيجار والكهرباء والاشتراكات", 340, 5767, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileRecurring", "المصروفات المتكررة", 340, 4962, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmRecurring"
    c.OnClick = EP
    Set c = AddRect("boxNavCurrencies", 14628, 6238, 3402, 1106, RGB(46, 125, 50))
    Set c = AddIcon("icoTileCurrencies", ChrW(&HE825), 14628, 6295, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileCurrencies", "العملات", 14628, 6737, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintCurrencies", "العملات وأسعار التحويل", 14628, 7043, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileCurrencies", "العملات", 14628, 6238, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmCurrencies"
    c.OnClick = EP
    Set c = AddRect("boxNavSalesReps", 11056, 6238, 3402, 1106, RGB(0, 105, 92))
    Set c = AddIcon("icoTileSalesReps", ChrW(&HE716), 11056, 6295, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileSalesReps", "المندوبين", 11056, 6737, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintSalesReps", "العملاء والأهداف والعمولات", 11056, 7043, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileSalesReps", "المندوبين", 11056, 6238, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmSalesReps"
    c.OnClick = EP
    Set c = AddRect("boxNavCommissions", 7484, 6238, 3402, 1106, RGB(106, 27, 154))
    Set c = AddIcon("icoTileCommissions", ChrW(&HE716), 7484, 6295, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileCommissions", "عمولات المندوبين", 7484, 6737, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintCommissions", "مسير العمولات الشهري", 7484, 7043, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileCommissions", "عمولات المندوبين", 7484, 6238, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmCommissions"
    c.OnClick = EP
    Set c = AddRect("boxNavOrders", 3912, 6238, 3402, 1106, RGB(56, 142, 60))
    Set c = AddIcon("icoTileOrders", ChrW(&HE8FD), 3912, 6295, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileOrders", "طلبيات العملاء", 3912, 6737, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintOrders", "الحجز والتسليم والفوترة", 3912, 7043, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileOrders", "طلبيات العملاء", 3912, 6238, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmSalesOrder"
    c.OnClick = EP
    Set c = AddRect("boxNavRepDays", 340, 6238, 3402, 1106, RGB(0, 96, 100))
    Set c = AddIcon("icoTileRepDays", ChrW(&HE716), 340, 6295, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileRepDays", "يوم المندوب", 340, 6737, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintRepDays", "البيع من السيارة وتسويته", 340, 7043, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileRepDays", "يوم المندوب", 340, 6238, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmRepDay"
    c.OnClick = EP
    Set c = AddRect("boxNavRepVisits", 14628, 7514, 3402, 1106, RGB(2, 119, 189))
    Set c = AddIcon("icoTileRepVisits", ChrW(&HE716), 14628, 7571, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileRepVisits", "زيارات المندوبين", 14628, 8013, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintRepVisits", "خط السير وخطة اليوم والأسعار", 14628, 8319, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileRepVisits", "زيارات المندوبين", 14628, 7514, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmRepVisits"
    c.OnClick = EP
    Set c = AddRect("boxNavAudit", 11056, 7514, 3402, 1106, RGB(69, 90, 100))
    Set c = AddIcon("icoTileAudit", ChrW(&HE8D7), 11056, 7571, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileAudit", "سجل التدقيق", 11056, 8013, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintAudit", "من أضاف أو عدّل أو حذف", 11056, 8319, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileAudit", "سجل التدقيق", 11056, 7514, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmAuditLog"
    c.OnClick = EP
    Set c = AddRect("boxNavAttachments", 7484, 7514, 3402, 1106, RGB(93, 64, 55))
    Set c = AddIcon("icoTileAttachments", ChrW(&HE8FD), 7484, 7571, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileAttachments", "المرفقات", 7484, 8013, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintAttachments", "ملفات المستندات والعقود والشيكات", 7484, 8319, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileAttachments", "المرفقات", 7484, 7514, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmAttachments"
    c.OnClick = EP
    Set c = AddRect("boxNavMessages", 3912, 7514, 3402, 1106, RGB(0, 150, 136))
    Set c = AddIcon("icoTileMessages", ChrW(&HE716), 3912, 7571, 3402, 454, 18, False, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblTileMessages", "الرسائل", 3912, 8013, 3402, 312, 12, True, CLR_SURFACE, "", 2)
    Set c = AddLabel("lblHintMessages", "الفاتورة والتذكير وجاهزية الطلبية", 3912, 8319, 3402, 255, 8, False, CLR_SURFACE, "", 2)
    Set c = AddButton("btnTileMessages", "الرسائل", 3912, 7514, 3402, 1106, "secondary")
    SetCtlProp c, "Transparent", True
    SetCtlProp c, "Tag", "frmMessages"
    c.OnClick = EP
    Set c = AddButton("btnClose", "رجوع", 16669, 8903, 1361, 454, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ApplyNavPermissions Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileJournal_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmJournal""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileAccounts_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAccounts""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileManual_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmManualEntry""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileOpening_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmOpeningBalances""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileLedger_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmLedger""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileFinancials_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmFinancials""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileClosing_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPeriodClosing"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileVat_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmVatReturn"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileAging_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAging"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileInstallments_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmInstallments""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileLoyalty_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmLoyalty""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileBanks_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmBanks""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileCheques_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCheques"", 0, ""IN""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileAssets_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAssets"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileDepreciation_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmDepreciation"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTilePayroll_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmPayroll"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileHR_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmHR""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileCenters_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCostCenters""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileBudget_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmBudget""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileRecurring_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmRecurring""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileCurrencies_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCurrencies""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileSalesReps_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSalesReps""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileCommissions_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCommissions"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileOrders_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSalesOrder""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileRepDays_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmRepDay""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileRepVisits_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmRepVisits""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileAudit_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAuditLog"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileAttachments_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAttachments""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTileMessages_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmMessages""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,18370,850,0,1000,0,0;btnClose,16669,8903,1361,454,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 18370, 9527, -226, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmAccounting", s
    Exit Sub
EH:
    AbortForm "frmAccounting", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmAuditLog()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmAuditLog", "سجل التدقيق", "", 15309, 10433, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "سجل التدقيق", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "من أضاف أو عدّل أو حذف، ومتى، ومن أي جهاز، والقيم قبل وبعد", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtFrom", "", 227, 1304, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFrom", "من", 227, 992, 1588, 284, 9, False, CLR_MUTED, "txtFrom", 0)
    Set c = AddText("txtTo", "", 1928, 1304, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTo", "إلى", 1928, 992, 1588, 284, 9, False, CLR_MUTED, "txtTo", 0)
    Set c = AddCombo("cboUser", "", 3629, 1304, 2268, 454, "SELECT EmployeeID, EmployeeName FROM Employees ORDER BY EmployeeName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblUser", "المستخدم (فارغ = الكل)", 3629, 992, 2268, 284, 9, False, CLR_MUTED, "cboUser", 0)
    Set c = AddCombo("cboAction", "", 6010, 1304, 2155, 454, "ADD;إضافة;EDIT;تعديل;DELETE;حذف;DOCS;عمليات المستندات;LOGIN;الدخول والخروج", 2, "0;2041")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblAction", "العملية (فارغ = الكل)", 6010, 992, 2155, 284, 9, False, CLR_MUTED, "cboAction", 0)
    Set c = AddCombo("cboTable", "", 8278, 1304, 2155, 454, "", 1, "2041")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblTable", "الجدول (فارغ = الكل)", 8278, 992, 2155, 284, 9, False, CLR_MUTED, "cboTable", 0)
    Set c = AddText("txtSearch", "", 10546, 1304, 2608, 454)
    Set c = AddLabel("lblSearch", "رقم أو اسم السجل", 10546, 992, 2608, 284, 9, False, CLR_MUTED, "txtSearch", 0)
    Set c = AddButton("btnShow", "عرض", 13268, 1304, 1814, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblCount", " ", 227, 1871, 14855, 312, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstLog", 227, 2268, 14855, 3742, 8, "0;1814;1814;1814;1814;907;3175;1701", True)
    c.AfterUpdate = EP
    Set c = AddLabel("lblDetails", " ", 227, 6067, 14855, 312, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstChanges", 227, 6464, 14855, 2608, 4, "0;2835;5386;5386", True)
    Set c = AddButton("btnPrint", "طباعة الفترة", 227, 9412, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 9412, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    AuditScreenLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstLog_AfterUpdate()" & vbCrLf
    s = s & "    AuditScreenPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnShow_Click()" & vbCrLf
    s = s & "    AuditScreenShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintAuditLog Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmAuditLog", s
    Exit Sub
EH:
    AbortForm "frmAuditLog", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCommissionLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCommissionLines", "أسطر مسير العمولات", "SELECT * FROM CommissionLines WHERE CommissionRunID = 0 ORDER BY RepName", 13721, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    Set c = AddText("RepName", "RepName", 28, 0, 2608, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("NetSales", "NetSales", 2664, 0, 1474, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("Collections", "Collections", 4166, 0, 1474, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddCombo("CommissionBase", "CommissionBase", 5668, 0, 1588, 425, "SALES;صافي المبيعات (بدون الضريبة);COLLECTION;التحصيل", 2, "0;1474")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddText("BaseAmount", "BaseAmount", 7284, 0, 1474, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("CommissionRate", "CommissionRate", 8786, 0, 907, 425)
    SetCtlProp c, "Format", "0.00%"
    c.AfterUpdate = EP
    Set c = AddText("Adjustment", "Adjustment", 9721, 0, 1247, 425)
    SetCtlProp c, "Format", "#,##0.00"
    c.AfterUpdate = EP
    Set c = AddText("Commission", "Commission", 10996, 0, 1361, 425)
    c.FontBold = True
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("Notes", "Notes", 12385, 0, 1276, 425)
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    AuditFormBefore Me, ""CommissionLines"", ""CommissionLineID""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    AuditFormAfter Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub CommissionBase_AfterUpdate()" & vbCrLf
    s = s & "    CommissionLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub CommissionRate_AfterUpdate()" & vbCrLf
    s = s & "    CommissionLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Adjustment_AfterUpdate()" & vbCrLf
    s = s & "    CommissionLineChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCommissionLines", s
    Exit Sub
EH:
    AbortForm "frmCommissionLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmCommissions()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmCommissions", "عمولات المندوبين", "", 14175, 9185, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 14175, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "عمولات المندوبين", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "مسير كل شهر من مبيعات المندوبين أو تحصيلاتهم، ثم ترحيل قيده؛ الصرف بسند صرف نقدية", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboRun", "", 227, 1304, 2608, 454, "SELECT CommissionRunID, Format(RunMonth, 'yyyy/mm') & '  ' & IIf(Status = 'DRAFT', 'مسودة', 'مرحَّل') FROM CommissionRuns ORDER BY RunMonth DESC", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblRun", "المسيرات", 227, 992, 2608, 284, 9, False, CLR_MUTED, "cboRun", 0)
    Set c = AddText("txtMonth", "", 2948, 1304, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm"
    Set c = AddLabel("lblMonth", "شهر جديد", 2948, 992, 1588, 284, 9, False, CLR_MUTED, "txtMonth", 0)
    Set c = AddButton("btnCreate", "إنشاء مسير الشهر", 4649, 1304, 2041, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnRebuild", "إعادة الإنشاء", 6804, 1304, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPost", "ترحيل المسير", 8477, 1304, 1588, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUnpost", "إلغاء الترحيل", 10150, 1304, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف المسودة", 11823, 1304, 1474, 454, "danger")
    c.OnClick = EP
    Set c = AddText("txtRunID", "", 14005, 907, 113, 227)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblState", " ", 227, 1899, 13721, 340, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCol1", "المندوب", 255, 2325, 2608, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "صافي المبيعات", 2891, 2325, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "التحصيل", 4393, 2325, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "الأساس", 5895, 2325, 1588, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "مبلغ الأساس", 7511, 2325, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol6", "النسبة", 9013, 2325, 907, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol7", "تعديل (+/-)", 9948, 2325, 1247, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol8", "العمولة", 11223, 2325, 1361, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol9", "ملاحظات", 12612, 2325, 1276, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmCommissionLines", 227, 2665, 13721, 4876)
    Set c = AddLabel("lblTotals", " ", 227, 7654, 13721, 369, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnPrint", "طباعة المسير", 227, 8448, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnReps", "المندوبين", 1928, 8448, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPayVoucher", "سند صرف عمولة", 3629, 8448, 1814, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "رجوع", 12474, 8448, 1474, 454, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    CommissionsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboRun_AfterUpdate()" & vbCrLf
    s = s & "    CommissionsPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCreate_Click()" & vbCrLf
    s = s & "    CommissionsCreate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRebuild_Click()" & vbCrLf
    s = s & "    CommissionsRebuild Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPost_Click()" & vbCrLf
    s = s & "    CommissionsPost Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnpost_Click()" & vbCrLf
    s = s & "    CommissionsUnpost Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    CommissionsDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    PrintCommissionRun Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReps_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmSalesReps""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayVoucher_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmCashVoucher"", 0, ""OUT""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmCommissions", s
    Exit Sub
EH:
    AbortForm "frmCommissions", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmEnglishNameLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmEnglishNameLines", "الأسماء الإنجليزية", "SELECT * FROM tmpEnglishNames ORDER BY LineNo", 12247, 397, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddText("TableTitle", "TableTitle", 28, 0, 2495, 397)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("ArabicName", "ArabicName", 2551, 0, 4706, 397)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("EnglishName", "EnglishName", 7285, 0, 4706, 397)
    s = ""
    FinishForm "frmEnglishNameLines", s
    Exit Sub
EH:
    AbortForm "frmEnglishNameLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmEnglishNames()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmEnglishNames", "الأسماء الإنجليزية", "", 12928, 9979, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12928, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE713), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الأسماء الإنجليزية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "اسم إنجليزي لكل عميل ومورد ومنتج وصندوق وحساب: يظهر في الواجهة الإنجليزية", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboTable", "", 227, 1304, 3629, 454, "", 2, "0;3402")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblTable", "الجدول", 227, 992, 3629, 284, 9, False, CLR_MUTED, "cboTable", 0)
    Set c = AddCheck("chkMissing", "", 4082, 1389)
    c.AfterUpdate = EP
    Set c = AddLabel("lblMissing", "بدون اسم إنجليزي فقط", 4451, 1304, 2693, 454, 10, False, CLR_TEXT, "chkMissing", 0)
    Set c = AddLabel("lblCount", " ", 7258, 1304, 5444, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCol1", "الجدول", 255, 1956, 2495, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الاسم بالعربية", 2778, 1956, 4706, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "الاسم بالإنجليزية", 7512, 1956, 4706, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subNames", "frmEnglishNameLines", 227, 2296, 12247, 6010)
    Set c = AddLabel("lblNote", "زر الاقتراح يكتب الاسم العربي بحروف لاتينية في الخانات الفارغة فقط. راجعه وعدّله ثم احفظ. الاسم الفارغ يظهر بالعربية في الواجهة الإنجليزية.", 227, 8392, 12474, 510, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnSave", "حفظ", 227, 9072, 1928, 567, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSuggest", "اقتراح للفارغ", 2268, 9072, 1928, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnShow", "تحديث القائمة", 4309, 9072, 1928, 567, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 11227, 9072, 1474, 567, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    EnglishNamesLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboTable_AfterUpdate()" & vbCrLf
    s = s & "    EnglishNamesShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkMissing_AfterUpdate()" & vbCrLf
    s = s & "    EnglishNamesShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    SaveEnglishNames Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSuggest_Click()" & vbCrLf
    s = s & "    EnglishNamesSuggest Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnShow_Click()" & vbCrLf
    s = s & "    EnglishNamesShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmEnglishNames", s
    Exit Sub
EH:
    AbortForm "frmEnglishNames", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmEInvoices()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmEInvoices", "الفاتورة الإلكترونية", "", 15309, 10433, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7BF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الفاتورة الإلكترونية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "حالة إرسال فواتير البيع والمرتجعات للمنظومة، وإعادة الإرسال", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtFrom", "", 227, 1304, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFrom", "من", 227, 992, 1588, 284, 9, False, CLR_MUTED, "txtFrom", 0)
    Set c = AddText("txtTo", "", 1928, 1304, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTo", "إلى", 1928, 992, 1588, 284, 9, False, CLR_MUTED, "txtTo", 0)
    Set c = AddCombo("cboStatus", "", 3629, 1304, 4536, 454, "ATTENTION;تحتاج متابعة (بانتظار الإرسال، مرفوضة، تحذير);SENT;أُرسلت;NOT_SENT;قبل التفعيل;ALL;الكل", 2, "0;4423")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblStatus", "المستندات", 3629, 992, 4536, 284, 9, False, CLR_MUTED, "cboStatus", 0)
    Set c = AddButton("btnShow", "عرض", 8278, 1304, 1701, 454, "primary")
    c.OnClick = EP
    Set c = AddCombo("cboEnvironment", "", 10206, 1304, 2495, 454, "TEST;تجريبية;SIMULATION;محاكاة (السعودية);PRODUCTION;فعلية", 2, "0;2381")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblEnvironment", "البيئة", 10206, 992, 2495, 284, 9, False, CLR_MUTED, "cboEnvironment", 0)
    Set c = AddCheck("chkEnabled", "", 12928, 1389)
    c.AfterUpdate = EP
    Set c = AddLabel("lblEnabled", "تفعيل الإرسال", 13297, 1304, 1786, 454, 10, False, CLR_TEXT, "chkEnabled", 0)
    Set c = AddLabel("lblSummary", " ", 227, 1871, 14855, 312, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstDocs", 227, 2268, 14855, 4196, 9, "0;1588;1814;1474;2495;1474;1814;1021;3175", True)
    c.AfterUpdate = EP
    Set c = AddLabel("lblLogTitle", "طلبات المستند المختار وردود المنظومة", 227, 6520, 14855, 312, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstLog", 227, 6861, 14855, 2268, 6, "0;2041;1361;1361;1021;8732", True)
    Set c = AddButton("btnSendPicked", "إرسال المختار", 227, 9412, 2041, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSendAll", "إرسال كل المعلّق", 2381, 9412, 2155, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnRefresh", "تحديث الحالة", 4649, 9412, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCancelDoc", "إلغاء المستند", 6576, 9412, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSetup", "إعداد الربط", 8503, 9412, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة التقرير", 10430, 9412, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 9412, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    EInvoicesLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboStatus_AfterUpdate()" & vbCrLf
    s = s & "    EInvoicesShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstDocs_AfterUpdate()" & vbCrLf
    s = s & "    EInvoicesPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboEnvironment_AfterUpdate()" & vbCrLf
    s = s & "    EInvoiceSettingChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub chkEnabled_AfterUpdate()" & vbCrLf
    s = s & "    EInvoiceSettingChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnShow_Click()" & vbCrLf
    s = s & "    EInvoicesShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSendPicked_Click()" & vbCrLf
    s = s & "    EInvoicesSendPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSendAll_Click()" & vbCrLf
    s = s & "    EInvoicesSendAll Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRefresh_Click()" & vbCrLf
    s = s & "    EInvoicesRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCancelDoc_Click()" & vbCrLf
    s = s & "    EInvoicesCancelPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSetup_Click()" & vbCrLf
    s = s & "    EInvoiceSetupOpen" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    EInvoicesPrint Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmEInvoices", s
    Exit Sub
EH:
    AbortForm "frmEInvoices", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmZatcaSetup()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmZatcaSetup", "إعداد ربط منصة فاتورة", "", 12474, 9526, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12474, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE713), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "إعداد ربط منصة فاتورة", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "مفتاح الجهاز وشهادته وبرنامج التوقيع (السعودية)", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtOpenSsl", "", 227, 1361, 12020, 454)
    Set c = AddLabel("lblOpenSsl", "مسار برنامج OpenSSL (فارغ = openssl من مسار النظام)", 227, 1049, 12020, 284, 9, False, CLR_MUTED, "txtOpenSsl", 0)
    Set c = AddText("txtKeyFile", "", 227, 2211, 10093, 454)
    Set c = AddLabel("lblKeyFile", "ملف المفتاح الخاص للجهاز (يبقى على جهاز آمن)", 227, 1899, 10093, 284, 9, False, CLR_MUTED, "txtKeyFile", 0)
    Set c = AddButton("btnBrowseKey", "استعراض", 10433, 2211, 1814, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtCertificate", "", 227, 3062, 12020, 1247)
    c.FontSize = 8
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    c.AfterUpdate = EP
    Set c = AddLabel("lblCertificate", "شهادة الجهاز (CSID): تُملأ من الخطوة 3، أو تُلصق كما تصدرها الهيئة", 227, 2750, 12020, 284, 9, False, CLR_MUTED, "txtCertificate", 0)
    Set c = AddLabel("lblCertInfo", " ", 227, 4366, 12020, 340, 9, False, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblOnboard", "تسجيل الجهاز لدى الهيئة", 227, 4820, 12020, 340, 11, False, CLR_PRIMARY, "", 0)
    SetCtlProp c, "FontWeight", 700
    Set c = AddText("txtBranch", "", 227, 5557, 5953.5, 454)
    Set c = AddLabel("lblBranch", "اسم الفرع", 227, 5245, 5953.5, 284, 9, False, CLR_MUTED, "txtBranch", 0)
    Set c = AddText("txtIndustry", "", 6293.5, 5557, 5953.5, 454)
    Set c = AddLabel("lblIndustry", "نشاط المنشأة (مثل Retail)", 6293.5, 5245, 5953.5, 284, 9, False, CLR_MUTED, "txtIndustry", 0)
    Set c = AddText("txtOtp", "", 227, 6407, 2268, 510)
    Set c = AddLabel("lblOtp", "رمز التحقق OTP", 227, 6095, 2268, 284, 9, False, CLR_MUTED, "txtOtp", 0)
    Set c = AddButton("btnStep1", "1. شهادة الامتثال", 2608, 6407, 2608, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStep2", "2. فحوص الامتثال", 5329, 6407, 2608, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStep3", "3. الشهادة الفعلية", 8050, 6407, 2608, 510, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblStage", " ", 227, 7031, 12020, 510, 10, False, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblSetupNote", "رمز التحقق من بوابة فاتورة (في البيئة التجريبية أي رقم مثل 123345). الخطوة 1 تنشئ مفتاحًا جديدًا في مجلد ZATCA بجانب البرنامج. بعد الخطوة 3 فعّل الإرسال من شاشة الفاتورة الإلكترونية. للتجربة بلا هيئة: «شهادة تجريبية» ثم «ملف XML لفاتورة».", 227, 7598, 12020, 907, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnSave", "حفظ", 227, 8618, 1701, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnTestCert", "شهادة تجريبية", 2041, 8618, 1928, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnExportXml", "ملف XML لفاتورة", 4082, 8618, 2041, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 10773, 8618, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ZatcaSetupLoad Me" & vbCrLf
    s = s & "    ZatcaOnboardShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtCertificate_AfterUpdate()" & vbCrLf
    s = s & "    ZatcaSetupShowCert Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBrowseKey_Click()" & vbCrLf
    s = s & "    ZatcaSetupBrowseKey Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStep1_Click()" & vbCrLf
    s = s & "    ZatcaOnboardStep Me, 1" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStep2_Click()" & vbCrLf
    s = s & "    ZatcaOnboardStep Me, 2" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStep3_Click()" & vbCrLf
    s = s & "    ZatcaOnboardStep Me, 3" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    ZatcaSetupSave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTestCert_Click()" & vbCrLf
    s = s & "    ZatcaSetupTestCertificate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnExportXml_Click()" & vbCrLf
    s = s & "    ZatcaSetupExportXml Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmZatcaSetup", s
    Exit Sub
EH:
    AbortForm "frmZatcaSetup", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmEtaSetup()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmEtaSetup", "إعداد ربط منظومة الإيصال الإلكتروني", "", 11340, 10546, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 11340, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE713), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "إعداد ربط منظومة الإيصال الإلكتروني", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "جهاز نقطة البيع المسجّل في بوابة مصلحة الضرائب (مصر)", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtClientId", "", 227, 1474, 5386.5, 454)
    Set c = AddLabel("lblClientId", "Client ID لجهاز نقطة البيع", 227, 1162, 5386.5, 284, 9, False, CLR_MUTED, "txtClientId", 0)
    Set c = AddText("txtClientSecret", "", 5726.5, 1474, 5386.5, 454)
    SetCtlProp c, "InputMask", "Password"
    Set c = AddLabel("lblClientSecret", "Client Secret", 5726.5, 1162, 5386.5, 284, 9, False, CLR_MUTED, "txtClientSecret", 0)
    Set c = AddText("txtPosSerial", "", 227, 2324, 5386.5, 454)
    Set c = AddLabel("lblPosSerial", "الرقم التسلسلي للجهاز (POS Serial)", 227, 2012, 5386.5, 284, 9, False, CLR_MUTED, "txtPosSerial", 0)
    Set c = AddText("txtPosOs", "", 5726.5, 2324, 5386.5, 454)
    Set c = AddLabel("lblPosOs", "نظام تشغيل الجهاز (فارغ = Windows)", 5726.5, 2012, 5386.5, 284, 9, False, CLR_MUTED, "txtPosOs", 0)
    Set c = AddText("txtPreSharedKey", "", 227, 3174, 5386.5, 454)
    SetCtlProp c, "InputMask", "Password"
    Set c = AddLabel("lblPreSharedKey", "المفتاح المشترك (إن أعطته المصلحة)", 227, 2862, 5386.5, 284, 9, False, CLR_MUTED, "txtPreSharedKey", 0)
    Set c = AddText("txtBranchCode", "", 5726.5, 3174, 5386.5, 454)
    Set c = AddLabel("lblBranchCode", "كود الفرع (فارغ = 0)", 5726.5, 2862, 5386.5, 284, 9, False, CLR_MUTED, "txtBranchCode", 0)
    Set c = AddText("txtActivityCode", "", 227, 4024, 5386.5, 454)
    Set c = AddLabel("lblActivityCode", "كود النشاط (4 أرقام)", 227, 3712, 5386.5, 284, 9, False, CLR_MUTED, "txtActivityCode", 0)
    Set c = AddText("txtGovernate", "", 5726.5, 4024, 5386.5, 454)
    Set c = AddLabel("lblGovernate", "المحافظة", 5726.5, 3712, 5386.5, 284, 9, False, CLR_MUTED, "txtGovernate", 0)
    Set c = AddText("txtErpClientId", "", 227, 5044, 5386.5, 454)
    Set c = AddLabel("lblErpClientId", "الفاتورة الإلكترونية: Client ID للبرنامج", 227, 4732, 5386.5, 284, 9, False, CLR_MUTED, "txtErpClientId", 0)
    Set c = AddText("txtErpClientSecret", "", 5726.5, 5044, 5386.5, 454)
    SetCtlProp c, "InputMask", "Password"
    Set c = AddLabel("lblErpClientSecret", "الفاتورة الإلكترونية: Client Secret", 5726.5, 4732, 5386.5, 284, 9, False, CLR_MUTED, "txtErpClientSecret", 0)
    Set c = AddText("txtSignerPath", "", 227, 5894, 5386.5, 454)
    Set c = AddLabel("lblSignerPath", "برنامج التوقيع (فارغ = بلا توقيع، للتجربة فقط)", 227, 5582, 5386.5, 284, 9, False, CLR_MUTED, "txtSignerPath", 0)
    Set c = AddText("txtTokenPin", "", 5726.5, 5894, 5386.5, 454)
    SetCtlProp c, "InputMask", "Password"
    Set c = AddLabel("lblTokenPin", "الرقم السري لفلاشة التوقيع", 5726.5, 5582, 5386.5, 284, 9, False, CLR_MUTED, "txtTokenPin", 0)
    Set c = AddText("txtSignerArgs", "", 227, 6804, 10886, 454)
    Set c = AddLabel("lblSignerArgs", "معاملات برنامج التوقيع: {IN} ملف المستند، {OUT} ملف التوقيع، {PIN} الرقم السري (فارغ = ""{IN}"" ""{OUT}"" ""{PIN}"")", 227, 6492, 10886, 284, 9, False, CLR_MUTED, "txtSignerArgs", 0)
    Set c = AddLabel("lblReady", " ", 227, 7484, 10886, 907, 9, False, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblSetupNote", "سجّل الجهاز في بوابة المصلحة ثم انسخ بياناته هنا. الرقم الضريبي والعنوان من الإعدادات، وكود المصلحة لكل صنف من شاشة المنتجات، ورمز الوحدة من وحدات القياس.", 227, 8448, 10886, 794, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnSave", "حفظ", 227, 9752, 1701, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnTestLogin", "تجربة الدخول", 2041, 9752, 1928, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 9639, 9752, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    EtaSetupLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    EtaSetupSave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTestLogin_Click()" & vbCrLf
    s = s & "    EtaSetupTestLogin Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmEtaSetup", s
    Exit Sub
EH:
    AbortForm "frmEtaSetup", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmOpeningAccountLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmOpeningAccountLines", "الأرصدة الافتتاحية للحسابات", "SELECT * FROM OpeningBalances ORDER BY OpeningLineID", 14402, 425, False, True, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("AccountCode", "AccountCode", 28, 0, 5670, 425, "SELECT a.AccountCode, a.AccountCode & '  ' & a.AccountName AS Account FROM [@Accounts] AS a WHERE IsPosting <> 0 AND IsActive <> 0 AND AccountCode NOT IN (1300, 2100, 1400, 3900) AND AccountCode NOT BETWEEN 110001 AND 119999 AND AccountCode NOT BETWEEN 120001 AND 129999 AND AccountCode NOT BETWEEN 140001 AND 149999 ORDER BY TreeKey", 2, "0;5557")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddText("Debit", "Debit", 5726, 0, 1814, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("Credit", "Credit", 7568, 0, 1814, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("LineText", "LineText", 9410, 0, 4196, 425)
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 13634, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    OpeningLineBeforeUpdate Me, Cancel" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    OpeningGridAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    OpeningRemoveLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmOpeningAccountLines", s
    Exit Sub
EH:
    AbortForm "frmOpeningAccountLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmOpeningCustomers()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmOpeningCustomers", "الأرصدة الافتتاحية", "SELECT CustomerID, OpeningBalance, CurrentBalance, CreatedAt FROM Customers WHERE IsSystem = 0 ORDER BY CustomerID", 14402, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("cboName", "CustomerID", 28, 0, 5670, 425, "SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c", 2, "0;5557")
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "BoundColumn", 1
    Set c = AddText("OpeningBalance", "OpeningBalance", 5726, 0, 1814, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("txtSide", "=IIf([OpeningBalance]>0,""عليه (مدين)"",IIf([OpeningBalance]<0,""له (دائن)"",""""))", 7568, 0, 1814, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("CurrentBalance", "CurrentBalance", 9410, 0, 4196, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    OpeningPartyBeforeUpdate Me, Cancel, ""Customers"", ""CustomerID""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    OpeningGridAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmOpeningCustomers", s
    Exit Sub
EH:
    AbortForm "frmOpeningCustomers", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmOpeningSuppliers()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmOpeningSuppliers", "الأرصدة الافتتاحية", "SELECT SupplierID, OpeningBalance, CurrentBalance, CreatedAt FROM Suppliers ORDER BY SupplierID", 14402, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("cboName", "SupplierID", 28, 0, 5670, 425, "SELECT s.SupplierID, s.SupplierName FROM [@Suppliers] AS s", 2, "0;5557")
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "BoundColumn", 1
    Set c = AddText("OpeningBalance", "OpeningBalance", 5726, 0, 1814, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("txtSide", "=IIf([OpeningBalance]>0,""له (دائن)"",IIf([OpeningBalance]<0,""عليه (مدين)"",""""))", 7568, 0, 1814, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("CurrentBalance", "CurrentBalance", 9410, 0, 4196, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    OpeningPartyBeforeUpdate Me, Cancel, ""Suppliers"", ""SupplierID""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    OpeningGridAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmOpeningSuppliers", s
    Exit Sub
EH:
    AbortForm "frmOpeningSuppliers", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmOpeningBoxes()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmOpeningBoxes", "الأرصدة الافتتاحية", "SELECT CashBoxID, OpeningBalance, OpeningDate FROM CashBoxes ORDER BY CashBoxID", 14402, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("cboName", "CashBoxID", 28, 0, 5670, 425, "SELECT b.CashBoxID, b.BoxName FROM [@CashBoxes] AS b", 2, "0;5557")
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "BoundColumn", 1
    Set c = AddText("OpeningBalance", "OpeningBalance", 5726, 0, 1814, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("txtSide", "=IIf([OpeningBalance]>0,""مدين"",IIf([OpeningBalance]<0,""دائن"",""""))", 7568, 0, 1814, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("OpeningDate", "OpeningDate", 9410, 0, 4196, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "yyyy/mm/dd"
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    OpeningPartyBeforeUpdate Me, Cancel, ""CashBoxes"", ""CashBoxID""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    OpeningGridAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmOpeningBoxes", s
    Exit Sub
EH:
    AbortForm "frmOpeningBoxes", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmOpeningBanks()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmOpeningBanks", "الأرصدة الافتتاحية", "SELECT BankID, OpeningBalance, OpeningDate FROM Banks ORDER BY BankID", 14402, 425, False, False, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("cboName", "BankID", 28, 0, 5670, 425, "SELECT k.BankID, k.BankName FROM [@Banks] AS k", 2, "0;5557")
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "BoundColumn", 1
    Set c = AddText("OpeningBalance", "OpeningBalance", 5726, 0, 1814, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("txtSide", "=IIf([OpeningBalance]>0,""مدين (لنا)"",IIf([OpeningBalance]<0,""دائن (سحب على المكشوف)"",""""))", 7568, 0, 1814, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddText("OpeningDate", "OpeningDate", 9410, 0, 4196, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "yyyy/mm/dd"
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    OpeningPartyBeforeUpdate Me, Cancel, ""Banks"", ""BankID""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    OpeningGridAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmOpeningBanks", s
    Exit Sub
EH:
    AbortForm "frmOpeningBanks", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmOpeningStock()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmOpeningStock", "الرصيد الافتتاحي للمخزون", "SELECT * FROM OpeningStock ORDER BY OpeningStockID", 14402, 425, False, True, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("ProductID", "ProductID", 28, 0, 3912, 425, "SELECT p.ProductID, p.ProductCode & '  ' & p.ProductName AS Item FROM Products AS p WHERE p.TrackStock <> 0 ORDER BY p.ProductName", 2, "0;3799")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddCombo("WarehouseID", "WarehouseID", 3968, 0, 1729, 425, "SELECT w.WarehouseID, w.WarehouseName FROM [@Warehouses] AS w WHERE w.IsActive <> 0 ORDER BY w.WarehouseID", 2, "0;1644")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    SetCtlProp c, "DefaultValue", "1"
    Set c = AddText("Quantity", "Quantity", 5725, 0, 1814, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("UnitCost", "UnitCost", 7567, 0, 1814, 425)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("txtValue", "=Nz([Quantity],0)*Nz([UnitCost],0)", 9409, 0, 2041, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddText("txtStatus", "=IIf(IsNull([TransactionID]),""لم يُرحَّل"",""مرحّل"")", 11478, 0, 2126, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 13632, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    OpeningStockBeforeUpdate Me, Cancel" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    OpeningGridAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    OpeningStockRemoveLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmOpeningStock", s
    Exit Sub
EH:
    AbortForm "frmOpeningStock", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmOpeningBalances()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmOpeningBalances", "أرصدة بداية التشغيل", "", 14855, 9639, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 14855, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8F1), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "أرصدة بداية التشغيل", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "رصيد كل حساب وعميل ومورد وصندوق وبنك وصنف يوم بدء التشغيل، ومقابلها حساب إجمالي الأرصدة الافتتاحية", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtOpeningDate", "", 227, 1304, 1814, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblOpeningDate", "تاريخ بدء التشغيل", 227, 992, 1814, 284, 9, False, CLR_MUTED, "txtOpeningDate", 0)
    Set c = AddButton("btnSaveDate", "حفظ التاريخ", 2155, 1304, 1588, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblDateHint", "كل الأرصدة الافتتاحية بهذا التاريخ. لا يكون بعد أول مستند، ولا في فترة مقفلة.", 3856, 1304, 10319, 454, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("txtPart", "", 14288, 1304, 284, 454)
    SetCtlProp c, "Visible", False
    Set c = AddLabel("lblTotal", " ", 227, 1928, 8051, 907, 12, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnRefresh", "تحديث الإجمالي", 227, 2892, 1928, 454, "secondary")
    c.OnClick = EP
    Set c = AddList("lstSources", 8392, 1928, 6237, 1418, 3, "3062;1474;1474", True)
    Set c = AddButton("btnPartAccounts", "الحسابات العامة", 227, 3572, 1928, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPartCustomers", "العملاء", 2268, 3572, 1928, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPartSuppliers", "الموردون", 4309, 3572, 1928, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPartBoxes", "الصناديق", 6350, 3572, 1928, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPartBanks", "البنوك", 8391, 3572, 1928, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPartStock", "المخزون", 10432, 3572, 1928, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStockFill", "كل الأصناف", 227, 8845, 1928, 510, "secondary")
    SetCtlProp c, "Visible", False
    c.OnClick = EP
    Set c = AddButton("btnStockImport", "استيراد من Excel", 2268, 8845, 1928, 510, "secondary")
    SetCtlProp c, "Visible", False
    c.OnClick = EP
    Set c = AddButton("btnStockTemplate", "قالب Excel", 4309, 8845, 1928, 510, "secondary")
    SetCtlProp c, "Visible", False
    c.OnClick = EP
    Set c = AddButton("btnStockPost", "ترحيل الرصيد", 6350, 8845, 1928, 510, "secondary")
    SetCtlProp c, "Visible", False
    c.OnClick = EP
    Set c = AddLabel("lblHint", " ", 227, 4111, 14401, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddLabel("lblCol1", " ", 255, 4508, 5670, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", " ", 5953, 4508, 1814, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", " ", 7795, 4508, 1814, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", " ", 9637, 4508, 4196, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subGrid", "frmOpeningAccountLines", 227, 4848, 14402, 3742)
    Set c = AddButton("btnClose", "إغلاق", 13154, 8845, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    OpeningLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveDate_Click()" & vbCrLf
    s = s & "    OpeningSaveDate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRefresh_Click()" & vbCrLf
    s = s & "    OpeningRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPartAccounts_Click()" & vbCrLf
    s = s & "    OpeningShowPart Me, ""ACCOUNTS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPartCustomers_Click()" & vbCrLf
    s = s & "    OpeningShowPart Me, ""CUSTOMERS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPartSuppliers_Click()" & vbCrLf
    s = s & "    OpeningShowPart Me, ""SUPPLIERS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPartBoxes_Click()" & vbCrLf
    s = s & "    OpeningShowPart Me, ""BOXES""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPartBanks_Click()" & vbCrLf
    s = s & "    OpeningShowPart Me, ""BANKS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPartStock_Click()" & vbCrLf
    s = s & "    OpeningShowPart Me, ""STOCK""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockFill_Click()" & vbCrLf
    s = s & "    OpeningStockFill Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockImport_Click()" & vbCrLf
    s = s & "    OpeningStockImport Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockTemplate_Click()" & vbCrLf
    s = s & "    OpeningStockTemplate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStockPost_Click()" & vbCrLf
    s = s & "    OpeningStockPost Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,14855,850,0,1000,0,0;btnStockFill,227,8845,1928,510,0,0,1000,0;btnStockImport,2268,8845,1928,510,0,0,1000,0;btnStockTemplate,4309,8845,1928,510,0,0,1000,0;btnStockPost,6350,8845,1928,510,0,0,1000,0;subGrid,227,4848,14402,3742,0,0,0,1000""" & vbCrLf
    s = s & "    spec = spec & "";btnClose,13154,8845,1474,510,0,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 14855, 9639, -2267, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmOpeningBalances", s
    Exit Sub
EH:
    AbortForm "frmOpeningBalances", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSalesOrderLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSalesOrderLines", "أسطر طلبية العميل", "SELECT * FROM SalesOrderLines WHERE SalesOrderID = 0", 11680, 425, False, True, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("ProductID", "ProductID", 28, 0, 4423, 425, "SELECT p.ProductID, p.ProductCode & '  ' & p.ProductName AS Item FROM Products AS p WHERE p.TrackStock <> 0 AND p.IsActive <> 0 ORDER BY p.ProductName", 2, "0;4309")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddText("Quantity", "Quantity", 4479, 0, 1361, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("UnitPrice", "UnitPrice", 5868, 0, 1588, 425)
    SetCtlProp c, "Format", "#,##0.00##"
    Set c = AddText("txtDelivered", "=OrderLineDelivered([SalesOrderLineID])", 7484, 0, 1361, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("txtValue", "=Nz([Quantity],0)*Nz([UnitPrice],0)", 8873, 0, 1814, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 10715, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    SalesOrderLineBeforeUpdate Me, Cancel" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    SalesOrderLineAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    SalesOrderRemoveLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSalesOrderLines", s
    Exit Sub
EH:
    AbortForm "frmSalesOrderLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSalesOrder()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSalesOrder", "طلبيات العملاء", "", 12134, 10206, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12134, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7BF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "طلبيات العملاء", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "«اعتماد» يحجز الكمية في المخزن، ثم «إذن التسليم» من الطلبية، ثم الفاتورة من الإذن", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboOrder", "", 227, 1304, 9412, 454, "", 6, "0;1361;1247;3175;1588;1814")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblOrder", "الطلبية (الأحدث أولًا)", 227, 992, 9412, 284, 9, False, CLR_MUTED, "cboOrder", 0)
    Set c = AddCombo("cboCustomer", "", 227, 2155, 2835, 454, "", 2, "0;2722")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblCustomer", "العميل", 227, 1843, 2835, 284, 9, False, CLR_MUTED, "cboCustomer", 0)
    Set c = AddCombo("cboWarehouse", "", 3175, 2155, 1928, 454, "", 2, "0;1814")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblWarehouse", "المخزن", 3175, 1843, 1928, 284, 9, False, CLR_MUTED, "cboWarehouse", 0)
    Set c = AddText("txtRequired", "", 5216, 2155, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblRequired", "موعد التسليم", 5216, 1843, 1701, 284, 9, False, CLR_MUTED, "txtRequired", 0)
    Set c = AddText("txtNotes", "", 7031, 2155, 2722, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 7031, 1843, 2722, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnNew", "طلبية جديدة", 9866, 2138, 2041, 482, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblInfo", " ", 227, 2778, 11680, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCol1", "الصنف", 255, 3260, 4423, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الكمية المطلوبة", 4706, 3260, 1361, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "سعر البيع", 6095, 3260, 1588, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "المُسلَّم", 7711, 3260, 1361, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "قيمة السطر", 9100, 3260, 1814, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmSalesOrderLines", 227, 3600, 11680, 3969)
    Set c = AddButton("btnApprove", "اعتماد وحجز", 227, 7995, 1928, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPrepare", "بدء التجهيز", 2268, 7995, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDeliver", "إذن التسليم", 4082, 7995, 1928, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnNotes", "أذونات الطلبية", 6123, 7995, 1814, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnReadyMsg", "إشعار الجاهزية", 8050, 7995, 1928, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnUnapprove", "إعادة لمسودة", 227, 9129, 1814, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCancel", "إلغاء الطلبية", 2154, 9129, 1814, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف المسودة", 4081, 9129, 1814, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnQuotations", "عروض الأسعار", 6008, 9129, 1928, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 10433, 9129, 1474, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnActivate = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    SalesOrderLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Activate()" & vbCrLf
    s = s & "    SalesOrderShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboOrder_AfterUpdate()" & vbCrLf
    s = s & "    SalesOrderShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    SalesOrderNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnApprove_Click()" & vbCrLf
    s = s & "    SalesOrderAction Me, ""APPROVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrepare_Click()" & vbCrLf
    s = s & "    SalesOrderAction Me, ""PREPARE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDeliver_Click()" & vbCrLf
    s = s & "    SalesOrderAction Me, ""DELIVER""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNotes_Click()" & vbCrLf
    s = s & "    SalesOrderOpenNote Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReadyMsg_Click()" & vbCrLf
    s = s & "    OpenMessages ""ORDER_READY"", Nz(Me!cboOrder.Value, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnapprove_Click()" & vbCrLf
    s = s & "    SalesOrderAction Me, ""UNAPPROVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCancel_Click()" & vbCrLf
    s = s & "    SalesOrderAction Me, ""CANCEL""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    SalesOrderAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnQuotations_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmQuotation"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSalesOrder", s
    Exit Sub
EH:
    AbortForm "frmSalesOrder", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPurchaseOrderLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPurchaseOrderLines", "أسطر أمر الشراء", "SELECT * FROM PurchaseOrderLines WHERE PurchaseOrderID = 0", 11680, 425, False, True, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("ProductID", "ProductID", 28, 0, 4423, 425, "SELECT p.ProductID, p.ProductCode & '  ' & p.ProductName AS Item FROM Products AS p WHERE p.TrackStock <> 0 AND p.IsActive <> 0 ORDER BY p.ProductName", 2, "0;4309")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddText("Quantity", "Quantity", 4479, 0, 1361, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("UnitCost", "UnitCost", 5868, 0, 1588, 425)
    SetCtlProp c, "Format", "#,##0.00##"
    Set c = AddText("txtReceived", "=PurchaseOrderLineReceived([PurchaseOrderLineID])", 7484, 0, 1361, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("txtValue", "=Nz([Quantity],0)*Nz([UnitCost],0)", 8873, 0, 1814, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 10715, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    PurchaseOrderLineBeforeUpdate Me, Cancel" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    PurchaseOrderLineAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    PurchaseOrderRemoveLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPurchaseOrderLines", s
    Exit Sub
EH:
    AbortForm "frmPurchaseOrderLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmPurchaseOrder()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmPurchaseOrder", "أوامر الشراء", "", 12134, 10206, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12134, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE896), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "أوامر الشراء", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "«اعتماد» يجعل الكمية تحت الطلب، ثم «إذن الاستلام» من الأمر، ثم فاتورة المشتريات من الإذن", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboOrder", "", 227, 1304, 9412, 454, "", 6, "0;1361;1247;3175;1588;1814")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblOrder", "أمر الشراء (الأحدث أولًا)", 227, 992, 9412, 284, 9, False, CLR_MUTED, "cboOrder", 0)
    Set c = AddCombo("cboSupplier", "", 227, 2155, 2835, 454, "", 2, "0;2722")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblSupplier", "المورد", 227, 1843, 2835, 284, 9, False, CLR_MUTED, "cboSupplier", 0)
    Set c = AddCombo("cboWarehouse", "", 3175, 2155, 1928, 454, "", 2, "0;1814")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblWarehouse", "المخزن", 3175, 1843, 1928, 284, 9, False, CLR_MUTED, "cboWarehouse", 0)
    Set c = AddText("txtExpected", "", 5216, 2155, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblExpected", "موعد الاستلام", 5216, 1843, 1701, 284, 9, False, CLR_MUTED, "txtExpected", 0)
    Set c = AddText("txtNotes", "", 7031, 2155, 2722, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 7031, 1843, 2722, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnNew", "أمر جديد", 9866, 2138, 2041, 482, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblInfo", " ", 227, 2778, 11680, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCol1", "الصنف", 255, 3260, 4423, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الكمية المطلوبة", 4706, 3260, 1361, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "سعر الشراء", 6095, 3260, 1588, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "المستلم", 7711, 3260, 1361, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol5", "قيمة السطر", 9100, 3260, 1814, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmPurchaseOrderLines", 227, 3600, 11680, 3969)
    Set c = AddButton("btnApprove", "اعتماد", 227, 7995, 1474, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReceive", "إذن الاستلام", 1814, 7995, 1814, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnNotes", "أذونات الأمر", 3741, 7995, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSuggest", "أوامر من الاقتراح", 5555, 7995, 2155, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSuggestReport", "اقتراح الشراء", 7823, 7995, 1814, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPending", "المفتوحة", 9750, 7995, 1474, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnUnapprove", "إعادة لمسودة", 227, 9129, 1814, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCancel", "إلغاء الأمر", 2154, 9129, 1814, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف المسودة", 4081, 9129, 1814, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 10433, 9129, 1474, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnActivate = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    PurchaseOrderLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Activate()" & vbCrLf
    s = s & "    PurchaseOrderShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboOrder_AfterUpdate()" & vbCrLf
    s = s & "    PurchaseOrderShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    PurchaseOrderNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnApprove_Click()" & vbCrLf
    s = s & "    PurchaseOrderAction Me, ""APPROVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReceive_Click()" & vbCrLf
    s = s & "    PurchaseOrderAction Me, ""RECEIVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNotes_Click()" & vbCrLf
    s = s & "    PurchaseOrderOpenNote Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSuggest_Click()" & vbCrLf
    s = s & "    PurchaseOrderSuggest Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSuggestReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""PURCHASE_SUGGEST""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPending_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""PENDING_PURCHASE_ORDERS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnapprove_Click()" & vbCrLf
    s = s & "    PurchaseOrderAction Me, ""UNAPPROVE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCancel_Click()" & vbCrLf
    s = s & "    PurchaseOrderAction Me, ""CANCEL""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    PurchaseOrderAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmPurchaseOrder", s
    Exit Sub
EH:
    AbortForm "frmPurchaseOrder", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmQuotationLines()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmQuotationLines", "أسطر عرض السعر", "SELECT * FROM QuotationLines WHERE QuotationID = 0", 11680, 425, False, True, True, _
              ""
    SetFormProp "DefaultView", 1
    SetFormProp "ScrollBars", 2
    SetFormProp "Cycle", 0
    SetFormProp "AllowDeletions", False
    Set c = AddCombo("ProductID", "ProductID", 28, 0, 5783, 425, "SELECT p.ProductID, p.ProductCode & '  ' & p.ProductName AS Item FROM Products AS p WHERE p.IsActive <> 0 ORDER BY p.ProductName", 2, "0;5670")
    SetCtlProp c, "BoundColumn", 1
    SetCtlProp c, "LimitToList", True
    Set c = AddText("Quantity", "Quantity", 5839, 0, 1474, 425)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddText("UnitPrice", "UnitPrice", 7341, 0, 1701, 425)
    SetCtlProp c, "Format", "#,##0.00##"
    Set c = AddText("txtValue", "=Nz([Quantity],0)*Nz([UnitPrice],0)", 9070, 0, 2041, 425)
    SetCtlProp c, "Locked", True
    c.BackColor = CLR_LOCKED
    SetCtlProp c, "TabStop", False
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddButton("btnRemove", "Sym(code='ChrW(&HE74D)')", 11139, 17, 454, 391, "danger")
    SetCtlProp c, "FontName", ICON_FONT
    c.OnClick = EP
    m_frm.BeforeUpdate = EP
    m_frm.AfterUpdate = EP
    s = ""
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    QuotationLineBeforeUpdate Me, Cancel" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_AfterUpdate()" & vbCrLf
    s = s & "    QuotationLineAfterUpdate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemove_Click()" & vbCrLf
    s = s & "    QuotationRemoveLine Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmQuotationLines", s
    Exit Sub
EH:
    AbortForm "frmQuotationLines", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmQuotation()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmQuotation", "عروض الأسعار للعملاء", "", 12134, 10206, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12134, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7BF), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "عروض الأسعار للعملاء", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "«إصدار» يحسب القيمة والضريبة ويطبع العرض بصلاحيته، ثم يتحول بضغطة إلى طلبية أو فاتورة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboQuote", "", 227, 1304, 9412, 454, "", 6, "0;1361;1247;3402;1361;1701")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblQuote", "عرض السعر (الأحدث أولًا)", 227, 992, 9412, 284, 9, False, CLR_MUTED, "cboQuote", 0)
    Set c = AddCombo("cboCustomer", "", 227, 2155, 2835, 454, "", 2, "0;2722")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblCustomer", "العميل", 227, 1843, 2835, 284, 9, False, CLR_MUTED, "cboCustomer", 0)
    Set c = AddText("txtValidUntil", "", 3175, 2155, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblValidUntil", "ساري حتى", 3175, 1843, 1701, 284, 9, False, CLR_MUTED, "txtValidUntil", 0)
    Set c = AddText("txtTerms", "", 4990, 2155, 2381, 454)
    Set c = AddLabel("lblTerms", "الشروط (الدفع والتسليم)", 4990, 1843, 2381, 284, 9, False, CLR_MUTED, "txtTerms", 0)
    Set c = AddText("txtNotes", "", 7484, 2155, 2268, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 7484, 1843, 2268, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnNew", "عرض جديد", 9866, 2138, 2041, 482, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblInfo", " ", 227, 2778, 11680, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblCol1", "الصنف", 255, 3260, 5783, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol2", "الكمية", 6066, 3260, 1474, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol3", "سعر البيع", 7568, 3260, 1701, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddLabel("lblCol4", "قيمة السطر", 9297, 3260, 2041, 312, 9, True, CLR_MUTED, "", 2)
    Set c = AddSubform("subLines", "frmQuotationLines", 227, 3600, 11680, 3969)
    Set c = AddButton("btnIssue", "إصدار", 227, 7995, 1474, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة", 1814, 7995, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnToOrder", "إلى طلبية", 3288, 7995, 1701, 482, "primary")
    c.OnClick = EP
    Set c = AddCombo("cboPayType", "", 5102, 7995, 1588, 454, "", 2, "0;1474")
    SetCtlProp c, "LimitToList", True
    Set c = AddButton("btnToInvoice", "إلى فاتورة", 6803, 7995, 1701, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReport", "تقرير العروض", 8617, 7995, 1814, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnUnissue", "إعادة لمسودة", 227, 9129, 1814, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnReject", "رفضه العميل", 2154, 9129, 1701, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف المسودة", 3968, 9129, 1814, 624, "danger")
    c.OnClick = EP
    Set c = AddButton("btnCopy", "عرض جديد منه", 5895, 9129, 1928, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnOpenDoc", "الطلبية / الفاتورة", 7936, 9129, 2041, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 10433, 9129, 1474, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnActivate = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    QuotationLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Activate()" & vbCrLf
    s = s & "    QuotationShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboQuote_AfterUpdate()" & vbCrLf
    s = s & "    QuotationShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    QuotationNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnIssue_Click()" & vbCrLf
    s = s & "    QuotationAction Me, ""ISSUE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    QuotationPrint Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnToOrder_Click()" & vbCrLf
    s = s & "    QuotationAction Me, ""ORDER""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnToInvoice_Click()" & vbCrLf
    s = s & "    QuotationAction Me, ""INVOICE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""QUOTATIONS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnissue_Click()" & vbCrLf
    s = s & "    QuotationAction Me, ""UNISSUE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReject_Click()" & vbCrLf
    s = s & "    QuotationAction Me, ""REJECT""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    QuotationAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCopy_Click()" & vbCrLf
    s = s & "    QuotationAction Me, ""COPY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpenDoc_Click()" & vbCrLf
    s = s & "    QuotationOpenDoc Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmQuotation", s
    Exit Sub
EH:
    AbortForm "frmQuotation", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmRepDay()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmRepDay", "يوم المندوب", "", 13608, 9299, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 13608, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "يوم المندوب والبيع من السيارة", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تحميل السيارة، والبيع والمرتجع والتحصيل باسم المندوب، ثم جرد السيارة وتصفية صندوق العهدة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboDay", "", 227, 1304, 8505, 454, "", 6, "0;1361;1247;2495;1928;1361")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblDay", "اليوم (الأحدث أولًا)", 227, 992, 8505, 284, 9, False, CLR_MUTED, "cboDay", 0)
    Set c = AddCombo("cboRep", "", 227, 2155, 2835, 454, "", 2, "0;2722")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblRep", "المندوب", 227, 1843, 2835, 284, 9, False, CLR_MUTED, "cboRep", 0)
    Set c = AddCombo("cboStore", "", 3175, 2155, 2268, 454, "", 2, "0;2155")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblStore", "يحمّل من المخزن", 3175, 1843, 2268, 284, 9, False, CLR_MUTED, "cboStore", 0)
    Set c = AddButton("btnOpen", "فتح يوم", 5557, 2138, 1701, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnDeleteDay", "حذف اليوم", 7371, 2138, 1588, 482, "danger")
    c.OnClick = EP
    Set c = AddLabel("lblInfo", " ", 227, 2778, 13154, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblActing", " ", 227, 3175, 13154, 340, 10, True, CLR_DANGER, "", 0)
    Set c = AddList("lstSummary", 227, 3629, 13154, 3289, 2, "7938;3402", False)
    c.RowSourceType = "Value List"
    Set c = AddButton("btnLoad", "تحميل السيارة", 227, 7144, 1928, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSale", "فاتورة بيع", 2268, 7144, 1701, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnReturn", "مرتجع", 4082, 7144, 1474, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPayment", "سند قبض", 5669, 7144, 1474, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnRefresh", "تحديث", 7256, 7144, 1361, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCount", "جرد السيارة", 227, 8165, 1814, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnUnload", "تفريغ الباقي", 2154, 8165, 1814, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCash", "تصفية الصندوق", 4081, 8165, 1928, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSettle", "إغلاق اليوم", 6122, 8165, 1814, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "طباعة", 8049, 8165, 1361, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 11907, 8165, 1474, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnActivate = EP
    m_frm.OnUnload = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    RepDayLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Activate()" & vbCrLf
    s = s & "    RepDayShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Unload(Cancel As Integer)" & vbCrLf
    s = s & "    StopActingAsRep" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboDay_AfterUpdate()" & vbCrLf
    s = s & "    RepDayShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpen_Click()" & vbCrLf
    s = s & "    RepDayOpen Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDeleteDay_Click()" & vbCrLf
    s = s & "    RepDayAction Me, ""DELETE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLoad_Click()" & vbCrLf
    s = s & "    RepDayAction Me, ""LOAD""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSale_Click()" & vbCrLf
    s = s & "    RepDayAction Me, ""SALE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReturn_Click()" & vbCrLf
    s = s & "    RepDayAction Me, ""RETURN""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPayment_Click()" & vbCrLf
    s = s & "    RepDayAction Me, ""PAYMENT""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRefresh_Click()" & vbCrLf
    s = s & "    RepDayShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCount_Click()" & vbCrLf
    s = s & "    RepDayAction Me, ""COUNT""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnload_Click()" & vbCrLf
    s = s & "    RepDayAction Me, ""UNLOAD""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCash_Click()" & vbCrLf
    s = s & "    RepDayAction Me, ""CASH""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSettle_Click()" & vbCrLf
    s = s & "    RepDayAction Me, ""SETTLE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    RepDayPrint Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,13608,850,0,1000,0,0;lblInfo,227,2778,13154,397,0,1000,0,0;lblActing,227,3175,13154,340,0,1000,0,0;lstSummary,227,3629,13154,3289,0,1000,0,1000;btnLoad,227,7144,1928,482,0,0,1000,0;btnSale,2268,7144,1701,482,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnReturn,4082,7144,1474,482,0,0,1000,0;btnPayment,5669,7144,1474,482,0,0,1000,0;btnRefresh,7256,7144,1361,482,0,0,1000,0;btnCount,227,8165,1814,624,0,0,1000,0;btnUnload,2154,8165,1814,624,0,0,1000,0;btnCash,4081,8165,1928,624,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnSettle,6122,8165,1814,624,0,0,1000,0;btnPrint,8049,8165,1361,624,0,0,1000,0;btnClose,11907,8165,1474,624,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 13608, 9299, -1814, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmRepDay", s
    Exit Sub
EH:
    AbortForm "frmRepDay", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmRepVisits()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmRepVisits", "زيارات المندوبين", "", 13608, 9299, False, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 13608, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "زيارات المندوبين وخطة اليوم", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "خطة اليوم من خط السير، ثم تسجيل كل زيارة ونتيجتها: طلبية أو بيع أو تحصيل أو لا شيء", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboRep", "", 227, 1304, 2835, 454, "", 2, "0;2722")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblRep", "المندوب", 227, 992, 2835, 284, 9, False, CLR_MUTED, "cboRep", 0)
    Set c = AddText("txtDate", "", 3175, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    c.AfterUpdate = EP
    Set c = AddLabel("lblDate", "اليوم", 3175, 992, 1701, 284, 9, False, CLR_MUTED, "txtDate", 0)
    Set c = AddButton("btnPlan", "خطة اليوم من خط السير", 4990, 1287, 2608, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnRoute", "خط السير", 7711, 1287, 1588, 482, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnPrices", "أسعار المندوب", 9412, 1287, 1814, 482, "secondary")
    c.OnClick = EP
    Set c = AddCombo("cboCustomer", "", 227, 2155, 4649, 454, "", 2, "0;4536")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblCustomer", "عميل خارج خط السير", 227, 1843, 4649, 284, 9, False, CLR_MUTED, "cboCustomer", 0)
    Set c = AddButton("btnAddVisit", "إضافة زيارة", 4990, 2138, 1814, 482, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblInfo", " ", 227, 2778, 13154, 397, 11, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstVisits", 227, 3232, 13154, 3629, 7, "0;680;3969;1474;1474;1361;3629", True)
    c.AfterUpdate = EP
    Set c = AddCombo("cboResult", "", 227, 7258, 2268, 454, "", 2, "0;2155")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblResult", "نتيجة الزيارة", 227, 6946, 2268, 284, 9, False, CLR_MUTED, "cboResult", 0)
    Set c = AddText("txtVisitNotes", "", 2608, 7258, 4536, 454)
    Set c = AddLabel("lblVisitNotes", "ملاحظات الزيارة", 2608, 6946, 4536, 284, 9, False, CLR_MUTED, "txtVisitNotes", 0)
    Set c = AddButton("btnRecord", "تسجيل الزيارة", 7258, 7241, 1928, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnDeleteVisit", "حذف الزيارة", 9299, 7241, 1701, 482, "danger")
    c.OnClick = EP
    Set c = AddButton("btnExecution", "تقرير تنفيذ خط السير", 227, 8165, 2608, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnVisitsReport", "تقرير الزيارات", 2948, 8165, 1928, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnVanStock", "رصيد السيارات", 4989, 8165, 1928, 624, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 11907, 8165, 1474, 624, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    m_frm.OnActivate = EP
    m_frm.OnResize = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    RepVisitsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Activate()" & vbCrLf
    s = s & "    RepVisitsShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboRep_AfterUpdate()" & vbCrLf
    s = s & "    RepVisitsShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtDate_AfterUpdate()" & vbCrLf
    s = s & "    RepVisitsShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstVisits_AfterUpdate()" & vbCrLf
    s = s & "    RepVisitPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPlan_Click()" & vbCrLf
    s = s & "    RepVisitsPlan Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRoute_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmRouteStops"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrices_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmRepPrices"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAddVisit_Click()" & vbCrLf
    s = s & "    RepVisitsAdd Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRecord_Click()" & vbCrLf
    s = s & "    RepVisitsRecord Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDeleteVisit_Click()" & vbCrLf
    s = s & "    RepVisitsDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnExecution_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""ROUTE_EXECUTION""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnVisitsReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""REP_VISITS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnVanStock_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""REP_VAN_STOCK""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Form_Resize()" & vbCrLf
    s = s & "    Dim spec As String" & vbCrLf
    s = s & "    spec = ""boxTitle,0,0,13608,850,0,1000,0,0;lblInfo,227,2778,13154,397,0,1000,0,0;lstVisits,227,3232,13154,3629,0,1000,0,1000;cboResult,227,7258,2268,454,0,0,1000,0;lblResult,227,6946,2268,284,0,0,1000,0;txtVisitNotes,2608,7258,4536,454,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";lblVisitNotes,2608,6946,4536,284,0,0,1000,0;btnRecord,7258,7241,1928,482,0,0,1000,0;btnDeleteVisit,9299,7241,1701,482,0,0,1000,0;btnExecution,227,8165,2608,624,0,0,1000,0;btnVisitsReport,2948,8165,1928,624,0,0,1000,0;btnVanStock,4989,8165,1928,624,0,0,1000,0""" & vbCrLf
    s = s & "    spec = spec & "";btnClose,11907,8165,1474,624,1000,0,1000,0""" & vbCrLf
    s = s & "    FitControls Me, 13608, 9299, -2154, " & IIf(MirrorLayout(), "True", "False") & ", spec" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmRepVisits", s
    Exit Sub
EH:
    AbortForm "frmRepVisits", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSqlServer()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSqlServer", "قاعدة البيانات على SQL Server", "", 12474, 9185, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12474, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8B7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "قاعدة البيانات على SQL Server", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الاتصال بالخادم، وتجهيز القاعدة، ونقل البيانات ومطابقتها، وتشغيل البرنامج على الخادم", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtServer", "", 227, 1361, 3175, 454)
    Set c = AddLabel("lblServer", "الخادم (مثل .\SQLEXPRESS)", 227, 1049, 3175, 284, 9, False, CLR_MUTED, "txtServer", 0)
    Set c = AddText("txtDatabase", "", 3515, 1361, 2041, 454)
    Set c = AddLabel("lblDatabase", "قاعدة البيانات", 3515, 1049, 2041, 284, 9, False, CLR_MUTED, "txtDatabase", 0)
    Set c = AddCombo("cboAuth", "", 5670, 1361, 1928, 454, "WINDOWS;حساب Windows;SQL;مستخدم SQL Server", 2, "0;1814")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblAuth", "الدخول", 5670, 1049, 1928, 284, 9, False, CLR_MUTED, "cboAuth", 0)
    Set c = AddText("txtUser", "", 7711, 1361, 2041, 454)
    Set c = AddLabel("lblUser", "المستخدم", 7711, 1049, 2041, 284, 9, False, CLR_MUTED, "txtUser", 0)
    Set c = AddText("txtPassword", "", 9866, 1361, 2381, 454)
    SetCtlProp c, "InputMask", "Password"
    Set c = AddLabel("lblPassword", "كلمة المرور", 9866, 1049, 2381, 284, 9, False, CLR_MUTED, "txtPassword", 0)
    Set c = AddCombo("cboDriver", "", 227, 2211, 3515, 454, "", 1, "3402")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblDriver", "برنامج التشغيل (ODBC)", 227, 1899, 3515, 284, 9, False, CLR_MUTED, "cboDriver", 0)
    Set c = AddText("txtScript", "", 3856, 2211, 6237, 454)
    Set c = AddLabel("lblScript", "ملف سكربت القاعدة", 3856, 1899, 6237, 284, 9, False, CLR_MUTED, "txtScript", 0)
    Set c = AddButton("btnBrowse", "استعراض", 10206, 2211, 2041, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblState", " ", 227, 2807, 12020, 369, 10, True, CLR_MUTED, "", 0)
    Set c = AddButton("btnTest", "اختبار الاتصال", 227, 3260, 1644, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSchema", "تجهيز القاعدة", 1984, 3260, 1871, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnTransfer", "نقل البيانات", 3968, 3260, 1701, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnCompare", "مطابقة البيانات", 5782, 3260, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLink", "التشغيل على الخادم", 7709, 3260, 1928, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnAccess", "الرجوع إلى Access", 9750, 3260, 2041, 510, "danger")
    c.OnClick = EP
    Set c = AddLabel("lblResult", " ", 227, 3912, 12020, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstResult", 227, 4309, 12020, 4082, 6, "2948;1474;1474;2041;2041;1361", True)
    c.RowSourceType = "Value List"
    Set c = AddButton("btnClose", "إغلاق", 10773, 8533, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    SqlServerLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboAuth_AfterUpdate()" & vbCrLf
    s = s & "    SqlServerAuthChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBrowse_Click()" & vbCrLf
    s = s & "    SqlServerBrowseScript Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTest_Click()" & vbCrLf
    s = s & "    SqlServerTest Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSchema_Click()" & vbCrLf
    s = s & "    SqlServerSchema Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTransfer_Click()" & vbCrLf
    s = s & "    SqlServerTransfer Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCompare_Click()" & vbCrLf
    s = s & "    SqlServerCompare Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLink_Click()" & vbCrLf
    s = s & "    SqlServerLink Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAccess_Click()" & vbCrLf
    s = s & "    SqlServerBackToAccess Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSqlServer", s
    Exit Sub
EH:
    AbortForm "frmSqlServer", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmOfficeSync()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmOfficeSync", "مهام المكتب", "", 12474, 8845, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 12474, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8B7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "مهام المكتب", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "تحديث القيود وإرسال الفواتير الإلكترونية لمستندات الويب ونقاط البيع وتطبيق المندوب", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblThisComputer", " ", 227, 1021, 12020, 340, 9, False, CLR_TEXT, "", 0)
    Set c = AddText("txtComputer", "", 227, 1758, 3402, 454)
    Set c = AddLabel("lblComputer", "جهاز مهام المكتب (فارغ = يدويًا فقط)", 227, 1446, 3402, 284, 9, False, CLR_MUTED, "txtComputer", 0)
    Set c = AddButton("btnThisComputer", "هذا الجهاز", 3742, 1758, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtMinutes", "", 5557, 1758, 1701, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblMinutes", "كل (دقيقة)", 5557, 1446, 1701, 284, 9, False, CLR_MUTED, "txtMinutes", 0)
    Set c = AddButton("btnSave", "حفظ الإعداد", 7371, 1758, 1701, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblState", " ", 227, 2381, 12020, 369, 10, True, CLR_MUTED, "", 0)
    Set c = AddLabel("lblWaiting", " ", 227, 2778, 12020, 369, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnRunNow", "تشغيل الآن", 227, 3260, 1928, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnRefresh", "تحديث", 2268, 3260, 1474, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnEInvoices", "الفاتورة الإلكترونية", 3856, 3260, 2268, 510, "secondary")
    c.OnClick = EP
    Set c = AddList("lstLog", 227, 3969, 12020, 4082, 9, "1814;1474;907;850;850;850;907;907;3402", True)
    Set c = AddButton("btnClose", "إغلاق", 10773, 8193, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    OfficeSyncLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnThisComputer_Click()" & vbCrLf
    s = s & "    OfficeSyncUseThisComputer Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    OfficeSyncSave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRunNow_Click()" & vbCrLf
    s = s & "    OfficeSyncRunNow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRefresh_Click()" & vbCrLf
    s = s & "    OfficeSyncShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnEInvoices_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmEInvoices"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmOfficeSync", s
    Exit Sub
EH:
    AbortForm "frmOfficeSync", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmInstallments()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmInstallments", "البيع بالتقسيط", "", 15309, 10546, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "البيع بالتقسيط", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "جدول أقساط لكل فاتورة آجلة، وتحصيل القسط بسند قبض مربوط بالفاتورة، والأقساط المتأخرة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboCustomer", "", 227, 1304, 3402, 454, "SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c WHERE c.CustomerID In (SELECT CustomerID FROM InstallmentPlans) ORDER BY c.CustomerName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblCustomer", "العميل (فارغ = الكل)", 227, 992, 3402, 284, 9, False, CLR_MUTED, "cboCustomer", 0)
    Set c = AddCombo("cboShow", "", 3742, 1304, 2381, 454, "OPEN;الجارية والمتأخرة;LATE;المتأخرة فقط;DONE;المكتملة;ALL;الكل", 2, "0;2268")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblShow", "عرض الجداول", 3742, 992, 2381, 284, 9, False, CLR_MUTED, "cboShow", 0)
    Set c = AddButton("btnShow", "عرض", 6237, 1304, 1361, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblTotals", " ", 227, 1871, 14855, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstPlans", 227, 2268, 14855, 2948, 11, "0;1361;2835;1247;1361;794;1361;1361;1361;1247;1134", True)
    c.AfterUpdate = EP
    Set c = AddLabel("lblLinesCap", "أقساط الجدول المختار", 227, 5301, 14855, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstLines", 227, 5642, 14855, 2211, 8, "0;907;1474;1474;1474;1474;1134;1701", True)
    Set c = AddText("txtInvoiceNo", "", 227, 8278, 1928, 454)
    Set c = AddLabel("lblInvoiceNo", "رقم الفاتورة الآجلة", 227, 7966, 1928, 284, 9, False, CLR_MUTED, "txtInvoiceNo", 0)
    Set c = AddText("txtCount", "", 2268, 8278, 1134, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblCount", "عدد الأقساط", 2268, 7966, 1134, 284, 9, False, CLR_MUTED, "txtCount", 0)
    Set c = AddText("txtFirstDue", "", 3515, 8278, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFirstDue", "تاريخ أول قسط", 3515, 7966, 1588, 284, 9, False, CLR_MUTED, "txtFirstDue", 0)
    Set c = AddText("txtInterval", "", 5216, 8278, 1247, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblInterval", "كل (شهور)", 5216, 7966, 1247, 284, 9, False, CLR_MUTED, "txtInterval", 0)
    Set c = AddButton("btnCreate", "إنشاء جدول الأقساط", 6577, 8278, 2155, 454, "primary")
    c.OnClick = EP
    Set c = AddText("txtPayAmount", "", 8959, 8278, 1588, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblPayAmount", "مبلغ التحصيل", 8959, 7966, 1588, 284, 9, False, CLR_MUTED, "txtPayAmount", 0)
    Set c = AddCombo("cboMethod", "", 10660, 8278, 1928, 454, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 ORDER BY p.SortOrder", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblMethod", "طريقة الدفع", 10660, 7966, 1928, 284, 9, False, CLR_MUTED, "cboMethod", 0)
    Set c = AddButton("btnCollect", "تحصيل قسط", 12701, 8278, 2381, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPrint", "تقرير الأقساط", 227, 9072, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnLate", "الأقساط المتأخرة", 2041, 9072, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnStatement", "كشف حساب العميل", 3968, 9072, 1928, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnAllocation", "ربط السداد بالفواتير", 6009, 9072, 2155, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف الجدول", 8277, 9072, 1588, 510, "danger")
    c.OnClick = EP
    Set c = AddLabel("lblHint", "المسدَّد من الجدول = ما رُبط بالفاتورة من سندات القبض ومرتجعاتها، ويسدد الأقساط بترتيبها", 227, 9724, 13268, 312, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnClose", "إغلاق", 13608, 9072, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    InstallmentsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCustomer_AfterUpdate()" & vbCrLf
    s = s & "    InstallmentsRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboShow_AfterUpdate()" & vbCrLf
    s = s & "    InstallmentsRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstPlans_AfterUpdate()" & vbCrLf
    s = s & "    InstallmentsPlanPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnShow_Click()" & vbCrLf
    s = s & "    InstallmentsRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCreate_Click()" & vbCrLf
    s = s & "    InstallmentsCreate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCollect_Click()" & vbCrLf
    s = s & "    InstallmentsCollect Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPrint_Click()" & vbCrLf
    s = s & "    InstallmentsReport Me, False" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnLate_Click()" & vbCrLf
    s = s & "    InstallmentsReport Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnStatement_Click()" & vbCrLf
    s = s & "    InstallmentsStatement Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAllocation_Click()" & vbCrLf
    s = s & "    InstallmentsAllocation Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    InstallmentsDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmInstallments", s
    Exit Sub
EH:
    AbortForm "frmInstallments", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmLoyalty()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmLoyalty", "نقاط الولاء وبطاقات الهدايا", "", 15309, 11000, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "نقاط الولاء وبطاقات الهدايا", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "نقاط على مشتريات العملاء تُستبدل بكوبون خصم، وبطاقات هدايا مسبقة الدفع تُصرف في نقطة البيع", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCheck("chkLoyaltyOn", "", 227, 1389)
    Set c = AddLabel("lblLoyaltyOn", "تفعيل النقاط", 596, 1304, 1332, 454, 10, False, CLR_TEXT, "chkLoyaltyOn", 0)
    Set c = AddText("txtEarnAmount", "", 2041, 1304, 1361, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblEarnAmount", "مبلغ النقطة", 2041, 992, 1361, 284, 9, False, CLR_MUTED, "txtEarnAmount", 0)
    Set c = AddText("txtPointValue", "", 3515, 1304, 1361, 454)
    SetCtlProp c, "Format", "#,##0.00##"
    Set c = AddLabel("lblPointValue", "قيمة النقطة", 3515, 992, 1361, 284, 9, False, CLR_MUTED, "txtPointValue", 0)
    Set c = AddText("txtMinRedeem", "", 4989, 1304, 1361, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblMinRedeem", "أقل استبدال", 4989, 992, 1361, 284, 9, False, CLR_MUTED, "txtMinRedeem", 0)
    Set c = AddText("txtCouponDays", "", 6463, 1304, 1928, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblCouponDays", "صلاحية الكوبون (يوم)", 6463, 992, 1928, 284, 9, False, CLR_MUTED, "txtCouponDays", 0)
    Set c = AddText("txtStartDate", "", 8504, 1304, 1701, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblStartDate", "تُحسب الفواتير من", 8504, 992, 1701, 284, 9, False, CLR_MUTED, "txtStartDate", 0)
    Set c = AddButton("btnSaveSettings", "حفظ الإعدادات", 10318, 1304, 1814, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblTotals", " ", 227, 1928, 14855, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstCustomers", 227, 2325, 7371, 3062, 5, "0;2835;1134;1134;1134", True)
    c.AfterUpdate = EP
    Set c = AddList("lstMoves", 7711, 2325, 7371, 3062, 6, "0;1247;1021;907;1247;2268", True)
    Set c = AddCombo("cboCustomer", "", 227, 5897, 3175, 454, "SELECT c.CustomerID, c.CustomerName FROM [@Customers] AS c WHERE c.IsActive <> 0 AND c.CustomerID Not In (SELECT CustomerID FROM GiftCards) ORDER BY c.CustomerName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblCustomer", "العميل", 227, 5585, 3175, 284, 9, False, CLR_MUTED, "cboCustomer", 0)
    Set c = AddText("txtPoints", "", 3515, 5897, 1134, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblPoints", "النقاط", 3515, 5585, 1134, 284, 9, False, CLR_MUTED, "txtPoints", 0)
    Set c = AddButton("btnRedeem", "استبدال بكوبون", 4763, 5897, 1814, 454, "primary")
    c.OnClick = EP
    Set c = AddText("txtAdjustNote", "", 6691, 5897, 3175, 454)
    Set c = AddLabel("lblAdjustNote", "سبب التعديل (النقاط بالسالب للخصم)", 6691, 5585, 3175, 284, 9, False, CLR_MUTED, "txtAdjustNote", 0)
    Set c = AddButton("btnAdjust", "تعديل النقاط", 9979, 5897, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCancelRedeem", "إلغاء الاستبدال", 11680, 5897, 1814, 454, "danger")
    c.OnClick = EP
    Set c = AddLabel("lblCardsCap", "بطاقات الهدايا", 227, 6520, 14855, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstCards", 227, 6861, 14855, 2041, 6, "0;1474;3402;1361;1474;1474", True)
    Set c = AddText("txtCardAmount", "", 227, 9412, 1588, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblCardAmount", "قيمة البطاقة", 227, 9100, 1588, 284, 9, False, CLR_MUTED, "txtCardAmount", 0)
    Set c = AddText("txtHolder", "", 1928, 9412, 3175, 454)
    Set c = AddLabel("lblHolder", "اسم صاحب البطاقة", 1928, 9100, 3175, 284, 9, False, CLR_MUTED, "txtHolder", 0)
    Set c = AddCombo("cboMethod", "", 5216, 9412, 1928, 454, "SELECT p.PaymentMethodID, p.MethodName FROM [@PaymentMethods] AS p WHERE p.IsActive <> 0 ORDER BY p.SortOrder", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblMethod", "طريقة الدفع", 5216, 9100, 1928, 284, 9, False, CLR_MUTED, "cboMethod", 0)
    Set c = AddButton("btnNewCard", "بيع بطاقة هدية", 7258, 9412, 1928, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnPointsReport", "تقرير النقاط", 227, 10206, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCardsReport", "تقرير البطاقات", 2041, 10206, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblHint", "تُصرف البطاقة ببيع آجل على عميلها في نقطة البيع، والكوبون يُكتب في خانة الكوبون", 3968, 10291, 7938, 312, 9, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnClose", "إغلاق", 13608, 10206, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    LoyaltyLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstCustomers_AfterUpdate()" & vbCrLf
    s = s & "    LoyaltyCustomerPicked Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCustomer_AfterUpdate()" & vbCrLf
    s = s & "    LoyaltyCustomerPicked Me, False" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveSettings_Click()" & vbCrLf
    s = s & "    LoyaltySaveSettings Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRedeem_Click()" & vbCrLf
    s = s & "    LoyaltyRedeem Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdjust_Click()" & vbCrLf
    s = s & "    LoyaltyAdjust Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCancelRedeem_Click()" & vbCrLf
    s = s & "    LoyaltyCancelRedeem Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNewCard_Click()" & vbCrLf
    s = s & "    LoyaltyNewCard Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPointsReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""LOYALTY_POINTS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCardsReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""GIFT_CARDS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmLoyalty", s
    Exit Sub
EH:
    AbortForm "frmLoyalty", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmSerials()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmSerials", "الأرقام التسلسلية والضمان", "", 15309, 11000, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7B8), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الأرقام التسلسلية والضمان", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "رقم لكل قطعة من الأصناف المتتبعة: استلامها وبيعها وضمانها وصيانتها", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboProduct", "", 227, 1304, 3515, 454, "SELECT p.ProductID, p.ProductName FROM Products AS p WHERE p.IsActive <> 0 AND p.TrackStock <> 0 ORDER BY p.HasSerial, p.ProductName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblProduct", "الصنف", 227, 992, 3515, 284, 9, False, CLR_MUTED, "cboProduct", 0)
    Set c = AddCombo("cboPurchase", "", 3856, 1304, 2268, 454, "SELECT PurchaseInvoiceID, InvoiceNumber FROM PurchaseInvoices ORDER BY PurchaseInvoiceID DESC", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblPurchase", "فاتورة الشراء (اختياري)", 3856, 992, 2268, 284, 9, False, CLR_MUTED, "cboPurchase", 0)
    Set c = AddCombo("cboInvoice", "", 6237, 1304, 2268, 454, "SELECT SalesInvoiceID, InvoiceNumber FROM SalesInvoices ORDER BY SalesInvoiceID DESC", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblInvoice", "فاتورة البيع", 6237, 992, 2268, 284, 9, False, CLR_MUTED, "cboInvoice", 0)
    Set c = AddCheck("chkHasSerial", "", 8618, 1389)
    Set c = AddLabel("lblHasSerial", "يُتتبع بالرقم التسلسلي", 8987, 1304, 2126, 454, 10, False, CLR_TEXT, "chkHasSerial", 0)
    Set c = AddText("txtWarrantyMonths", "", 11227, 1304, 1361, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblWarrantyMonths", "الضمان (شهور)", 11227, 992, 1361, 284, 9, False, CLR_MUTED, "txtWarrantyMonths", 0)
    Set c = AddButton("btnSaveProduct", "حفظ للصنف", 12701, 1304, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtSerials", "", 227, 2155, 5897, 1077)
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    Set c = AddLabel("lblSerials", "الأرقام التسلسلية: رقم في كل سطر (أو بالماسح)", 227, 1843, 5897, 284, 9, False, CLR_MUTED, "txtSerials", 0)
    Set c = AddButton("btnReceive", "استلام الأرقام", 6237, 2155, 1928, 482, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSell", "ربط بفاتورة البيع", 6237, 2750, 1928, 482, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblProductInfo", " ", 8278, 2155, 6804, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblHint", "الاستلام يضيف الأرقام للصنف في المخزون، والربط يجعلها مباعة لعميل الفاتورة ويبدأ ضمانها من تاريخها بمدة ضمان الصنف. عدد الأرقام لا يزيد على قطع الصنف في الفاتورة.", 8278, 2552, 6804, 680, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstSerials", 227, 3402, 14855, 2835, 8, "0;2268;1247;1474;2495;1247;1247;1474", True)
    c.AfterUpdate = EP
    Set c = AddText("txtFind", "", 227, 6634, 2381, 454)
    Set c = AddLabel("lblFind", "البحث برقم تسلسلي (الضمان)", 227, 6322, 2381, 284, 9, False, CLR_MUTED, "txtFind", 0)
    Set c = AddButton("btnFind", "بحث", 2722, 6634, 1134, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtSerialNote", "", 3969, 6634, 3062, 454)
    Set c = AddLabel("lblSerialNote", "ملاحظة (سبب الإرجاع)", 3969, 6322, 3062, 284, 9, False, CLR_MUTED, "txtSerialNote", 0)
    Set c = AddButton("btnReturnSerial", "إرجاع للمخزون", 7144, 6634, 1814, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDeleteSerial", "حذف الرقم", 9072, 6634, 1474, 454, "danger")
    c.OnClick = EP
    Set c = AddLabel("lblRepairsCap", "طلبات الصيانة", 227, 7258, 14855, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstRepairs", 227, 7598, 14855, 1644, 9, "0;1247;1247;1928;2041;2495;1247;1247;1134", True)
    Set c = AddText("txtProblem", "", 227, 9639, 3062, 454)
    Set c = AddLabel("lblProblem", "العطل (للرقم المختار)", 227, 9327, 3062, 284, 9, False, CLR_MUTED, "txtProblem", 0)
    Set c = AddButton("btnOpenRepair", "طلب صيانة", 3402, 9639, 1588, 454, "primary")
    c.OnClick = EP
    Set c = AddText("txtResult", "", 5103, 9639, 2948, 454)
    Set c = AddLabel("lblResult", "نتيجة الإصلاح", 5103, 9327, 2948, 284, 9, False, CLR_MUTED, "txtResult", 0)
    Set c = AddText("txtCost", "", 8165, 9639, 1247, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblCost", "التكلفة", 8165, 9327, 1247, 284, 9, False, CLR_MUTED, "txtCost", 0)
    Set c = AddButton("btnFinishRepair", "تم الإصلاح", 9526, 9639, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDeliverRepair", "تسليم للعميل", 11113, 9639, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDeleteRepair", "حذف الطلب", 12814, 9639, 1474, 454, "danger")
    c.OnClick = EP
    Set c = AddButton("btnSerialsReport", "تقرير الأرقام", 227, 10319, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnMissingReport", "قطع بلا أرقام", 2041, 10319, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnRepairsReport", "تقرير الصيانة", 3855, 10319, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 10319, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    SerialsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboProduct_AfterUpdate()" & vbCrLf
    s = s & "    SerialsProductPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstSerials_AfterUpdate()" & vbCrLf
    s = s & "    SerialsRefreshRepairs Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveProduct_Click()" & vbCrLf
    s = s & "    SerialsSaveProduct Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReceive_Click()" & vbCrLf
    s = s & "    SerialsReceive Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSell_Click()" & vbCrLf
    s = s & "    SerialsSell Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnFind_Click()" & vbCrLf
    s = s & "    SerialsFind Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReturnSerial_Click()" & vbCrLf
    s = s & "    SerialsReturn Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDeleteSerial_Click()" & vbCrLf
    s = s & "    SerialsDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpenRepair_Click()" & vbCrLf
    s = s & "    SerialsOpenRepair Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnFinishRepair_Click()" & vbCrLf
    s = s & "    SerialsFinishRepair Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDeliverRepair_Click()" & vbCrLf
    s = s & "    SerialsDeliverRepair Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDeleteRepair_Click()" & vbCrLf
    s = s & "    SerialsDeleteRepair Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSerialsReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""SERIALS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnMissingReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""SERIALS_MISSING""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRepairsReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""SERIAL_REPAIRS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmSerials", s
    Exit Sub
EH:
    AbortForm "frmSerials", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmBatches()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmBatches", "التشغيلات وتواريخ الانتهاء", "", 15309, 11000, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7B8), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "التشغيلات وتواريخ الانتهاء", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "رقم التشغيلة وتاريخ انتهائها عند الاستلام، والبيع من الأقرب انتهاءً، وإتلاف المنتهي", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboProduct", "", 227, 1304, 3742, 454, "SELECT p.ProductID, p.ProductName FROM Products AS p WHERE p.IsActive <> 0 AND p.TrackStock <> 0 ORDER BY p.HasExpiry, p.ProductName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblProduct", "الصنف", 227, 992, 3742, 284, 9, False, CLR_MUTED, "cboProduct", 0)
    Set c = AddCombo("cboWarehouse", "", 4082, 1304, 2041, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblWarehouse", "المخزن", 4082, 992, 2041, 284, 9, False, CLR_MUTED, "cboWarehouse", 0)
    Set c = AddCheck("chkHasExpiry", "", 6237, 1389)
    Set c = AddLabel("lblHasExpiry", "يُتتبع بالتشغيلة وتاريخ الانتهاء", 6606, 1304, 2806, 454, 10, False, CLR_TEXT, "chkHasExpiry", 0)
    Set c = AddText("txtAlertDays", "", 9526, 1304, 1474, 454)
    SetCtlProp c, "Format", "0"
    Set c = AddLabel("lblAlertDays", "التنبيه قبل (أيام)", 9526, 992, 1474, 284, 9, False, CLR_MUTED, "txtAlertDays", 0)
    Set c = AddButton("btnSaveProduct", "حفظ للصنف", 11113, 1304, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtBatchNo", "", 227, 2155, 2041, 454)
    Set c = AddLabel("lblBatchNo", "رقم التشغيلة", 227, 1843, 2041, 284, 9, False, CLR_MUTED, "txtBatchNo", 0)
    Set c = AddText("txtExpiry", "", 2381, 2155, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblExpiry", "تاريخ الانتهاء", 2381, 1843, 1588, 284, 9, False, CLR_MUTED, "txtExpiry", 0)
    Set c = AddText("txtProduction", "", 4082, 2155, 1588, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblProduction", "تاريخ الإنتاج (اختياري)", 4082, 1843, 1588, 284, 9, False, CLR_MUTED, "txtProduction", 0)
    Set c = AddText("txtQty", "", 5783, 2155, 1247, 454)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblQty", "الكمية", 5783, 1843, 1247, 284, 9, False, CLR_MUTED, "txtQty", 0)
    Set c = AddCombo("cboPurchase", "", 7144, 2155, 2155, 454, "SELECT PurchaseInvoiceID, InvoiceNumber FROM PurchaseInvoices ORDER BY PurchaseInvoiceID DESC", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblPurchase", "فاتورة الشراء (اختياري)", 7144, 1843, 2155, 284, 9, False, CLR_MUTED, "cboPurchase", 0)
    Set c = AddButton("btnReceive", "استلام التشغيلة", 9412, 2155, 1814, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblProductInfo", " ", 11340, 2098, 3742, 567, 9, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstBatches", 227, 2892, 14855, 3062, 8, "0;2041;1814;1474;1474;1361;1588;1701", True)
    c.AfterUpdate = EP
    Set c = AddText("txtMoveQty", "", 227, 6350, 1361, 454)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblMoveQty", "الكمية (+/-)", 227, 6038, 1361, 284, 9, False, CLR_MUTED, "txtMoveQty", 0)
    Set c = AddText("txtReason", "", 1701, 6350, 3175, 454)
    Set c = AddLabel("lblReason", "السبب", 1701, 6038, 3175, 284, 9, False, CLR_MUTED, "txtReason", 0)
    Set c = AddButton("btnAdjust", "تسوية", 4990, 6350, 1247, 454, "secondary")
    c.OnClick = EP
    Set c = AddCombo("cboToWarehouse", "", 6350, 6350, 1928, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblToWarehouse", "إلى مخزن", 6350, 6038, 1928, 284, 9, False, CLR_MUTED, "cboToWarehouse", 0)
    Set c = AddButton("btnTransfer", "نقل", 8392, 6350, 1134, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnWriteOff", "إتلاف", 9639, 6350, 1247, 454, "danger")
    c.OnClick = EP
    Set c = AddButton("btnDeleteBatch", "حذف التشغيلة", 11000, 6350, 1588, 454, "danger")
    c.OnClick = EP
    Set c = AddLabel("lblMovesCap", "حركات التشغيلة", 227, 6974, 14855, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstMoves", 227, 7314, 14855, 2778, 6, "0;1474;1588;1361;1701;4536", True)
    Set c = AddButton("btnWriteOffExpired", "إتلاف كل المنتهي", 227, 10319, 2041, 510, "danger")
    c.OnClick = EP
    Set c = AddButton("btnBatchReport", "تقرير التشغيلات", 2382, 10319, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnNearReport", "قرب الانتهاء", 4309, 10319, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnMissingReport", "مبيعات بلا تشغيلة", 6123, 10319, 1928, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 10319, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    BatchesLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboProduct_AfterUpdate()" & vbCrLf
    s = s & "    BatchesProductPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstBatches_AfterUpdate()" & vbCrLf
    s = s & "    BatchesRefreshMoves Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveProduct_Click()" & vbCrLf
    s = s & "    BatchesSaveProduct Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReceive_Click()" & vbCrLf
    s = s & "    BatchesReceive Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdjust_Click()" & vbCrLf
    s = s & "    BatchesAdjust Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnTransfer_Click()" & vbCrLf
    s = s & "    BatchesTransfer Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnWriteOff_Click()" & vbCrLf
    s = s & "    BatchesWriteOff Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDeleteBatch_Click()" & vbCrLf
    s = s & "    BatchesDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnWriteOffExpired_Click()" & vbCrLf
    s = s & "    BatchesWriteOffExpired Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnBatchReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""BATCH_STOCK""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNearReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""NEAR_EXPIRY""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnMissingReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""BATCHES_MISSING""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmBatches", s
    Exit Sub
EH:
    AbortForm "frmBatches", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmLandedCosts()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmLandedCosts", "تكاليف الاستيراد", "", 15309, 11000, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7B8), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "تكاليف الاستيراد", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "توزيع الشحن والجمارك والتخليص على أصناف فاتورة الشراء وتحميلها على التكلفة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboPurchase", "", 227, 1304, 2041, 454, "SELECT h.PurchaseInvoiceID, h.InvoiceNumber FROM PurchaseInvoices AS h ORDER BY h.PurchaseInvoiceID DESC", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblPurchase", "فاتورة الشراء *", 227, 992, 2041, 284, 9, False, CLR_MUTED, "cboPurchase", 0)
    Set c = AddCombo("cboSupplier", "", 2381, 1304, 2835, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblSupplier", "مورد الخدمة *", 2381, 992, 2835, 284, 9, False, CLR_MUTED, "cboSupplier", 0)
    Set c = AddText("txtSupplierInv", "", 5330, 1304, 1588, 454)
    Set c = AddLabel("lblSupplierInv", "رقم فاتورته", 5330, 992, 1588, 284, 9, False, CLR_MUTED, "txtSupplierInv", 0)
    Set c = AddCombo("cboMethod", "", 7031, 1304, 1361, 454, "VALUE;بالقيمة;QTY;بالكمية", 2, "0;1701")
    SetCtlProp c, "LimitToList", True
    SetCtlProp c, "DefaultValue", """VALUE"""
    Set c = AddLabel("lblMethod", "التوزيع", 7031, 992, 1361, 284, 9, False, CLR_MUTED, "cboMethod", 0)
    Set c = AddCombo("cboCurrency", "", 8505, 1304, 1361, 454, "SELECT c.CurrencyCode, c.CurrencyCode & '  ' & c.CurrencyName AS CurrencyLabel FROM [@Currencies] AS c WHERE c.IsActive <> 0 ORDER BY c.SortOrder, c.CurrencyCode", 2, "680;2268")
    SetCtlProp c, "ListWidth", "5.5cm"
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblCurrency", "العملة *", 8505, 992, 1361, 284, 9, False, CLR_MUTED, "cboCurrency", 0)
    Set c = AddText("txtRate", "", 9979, 1304, 1134, 454)
    SetCtlProp c, "Format", "0.0000"
    Set c = AddLabel("lblRate", "المعامل", 9979, 992, 1134, 284, 9, False, CLR_MUTED, "txtRate", 0)
    Set c = AddText("txtTax", "", 11227, 1304, 1361, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblTax", "الضريبة (بعملة المستند)", 11227, 992, 1361, 284, 9, False, CLR_MUTED, "txtTax", 0)
    Set c = AddText("txtNotes", "", 12701, 1304, 2381, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 12701, 992, 2381, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnNew", "مستند جديد", 227, 1928, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ المسودة", 1928, 1928, 1588, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblDocInfo", " ", 3629, 1928, 11453, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstDocs", 227, 2552, 14855, 2041, 8, "0;1474;1361;1474;2835;1134;1474;1588", True)
    c.AfterUpdate = EP
    Set c = AddCombo("cboChargeType", "", 227, 5046, 1588, 454, "FREIGHT;شحن;CUSTOMS;جمارك;CLEARANCE;تخليص;INSURANCE;تأمين;OTHER;أخرى", 2, "0;1701")
    SetCtlProp c, "LimitToList", True
    SetCtlProp c, "DefaultValue", """FREIGHT"""
    Set c = AddLabel("lblChargeType", "نوع التكلفة", 227, 4734, 1588, 284, 9, False, CLR_MUTED, "cboChargeType", 0)
    Set c = AddText("txtChargeDesc", "", 1928, 5046, 3175, 454)
    Set c = AddLabel("lblChargeDesc", "البيان", 1928, 4734, 3175, 284, 9, False, CLR_MUTED, "txtChargeDesc", 0)
    Set c = AddText("txtChargeAmount", "", 5216, 5046, 1474, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblChargeAmount", "المبلغ (بعملة المستند)", 5216, 4734, 1474, 284, 9, False, CLR_MUTED, "txtChargeAmount", 0)
    Set c = AddButton("btnAddCharge", "إضافة", 6804, 5046, 1134, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnRemoveCharge", "حذف البند", 8051, 5046, 1361, 454, "danger")
    c.OnClick = EP
    Set c = AddLabel("lblChargesCap", "بنود التكاليف", 227, 5613, 5103, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstCharges", 227, 5954, 5103, 4082, 4, "0;1134;2268;1474", True)
    Set c = AddLabel("lblLinesCap", "نصيب أصناف فاتورة الشراء", 5443, 5613, 9639, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstLines", 5443, 5954, 9639, 4082, 8, "0;2381;907;1134;1021;1021;1134;1134", True)
    Set c = AddButton("btnPost", "ترحيل", 227, 10319, 1361, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUnpost", "إلغاء الترحيل", 1701, 10319, 1588, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف المسودة", 3402, 10319, 1474, 510, "danger")
    c.OnClick = EP
    Set c = AddButton("btnDocsReport", "تقرير التكاليف", 4989, 10319, 1701, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnItemsReport", "أثرها على الأصناف", 6803, 10319, 1928, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 10319, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    LandedLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstDocs_AfterUpdate()" & vbCrLf
    s = s & "    LandedShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboCurrency_AfterUpdate()" & vbCrLf
    s = s & "    CurrencyPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    LandedNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    LandedSave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAddCharge_Click()" & vbCrLf
    s = s & "    LandedAddCharge Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemoveCharge_Click()" & vbCrLf
    s = s & "    LandedRemoveCharge Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPost_Click()" & vbCrLf
    s = s & "    LandedPost Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnpost_Click()" & vbCrLf
    s = s & "    LandedUnpost Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    LandedDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDocsReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""LANDED_COSTS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnItemsReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""LANDED_COST_ITEMS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmLandedCosts", s
    Exit Sub
EH:
    AbortForm "frmLandedCosts", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmAssembly()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmAssembly", "التجميع والتصنيع", "", 15309, 11000, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE7B8), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "التجميع والتصنيع", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "مكونات الصنف، وأمر تجميع يصرف المكونات ويستلم الصنف بمجموع تكلفتها", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboProduct", "", 227, 1304, 3402, 454, "SELECT p.ProductID, p.ProductName FROM Products AS p WHERE p.TrackStock <> 0 AND p.IsActive <> 0 ORDER BY p.ProductName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblProduct", "الصنف المجمَّع *", 227, 992, 3402, 284, 9, False, CLR_MUTED, "cboProduct", 0)
    Set c = AddCombo("cboComponent", "", 3742, 1304, 3402, 454, "SELECT p.ProductID, p.ProductName FROM Products AS p WHERE p.TrackStock <> 0 AND p.IsActive <> 0 ORDER BY p.ProductName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblComponent", "المكوّن", 3742, 992, 3402, 284, 9, False, CLR_MUTED, "cboComponent", 0)
    Set c = AddText("txtCompQty", "", 7258, 1304, 1361, 454)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblCompQty", "الكمية لقطعة واحدة", 7258, 992, 1361, 284, 9, False, CLR_MUTED, "txtCompQty", 0)
    Set c = AddButton("btnAddComponent", "إضافة / تعديل", 8732, 1304, 1701, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnRemoveComponent", "حذف المكوّن", 10546, 1304, 1588, 454, "danger")
    c.OnClick = EP
    Set c = AddButton("btnComponentsReport", "تقرير المكونات", 12247, 1304, 1701, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblBomInfo", " ", 227, 1871, 14855, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstComponents", 227, 2268, 14855, 2381, 8, "0;1361;3402;1134;1247;1361;1474;1361", True)
    c.AfterUpdate = EP
    Set c = AddCombo("cboWarehouse", "", 227, 5160, 2381, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblWarehouse", "المخزن *", 227, 4848, 2381, 284, 9, False, CLR_MUTED, "cboWarehouse", 0)
    Set c = AddText("txtQty", "", 2722, 5160, 1474, 454)
    SetCtlProp c, "Format", "#,##0.###"
    Set c = AddLabel("lblQty", "الكمية المطلوب تجميعها *", 2722, 4848, 1474, 284, 9, False, CLR_MUTED, "txtQty", 0)
    Set c = AddText("txtNotes", "", 4309, 5160, 3629, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 4309, 4848, 3629, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnNew", "أمر جديد", 8051, 5160, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSave", "حفظ المسودة", 9639, 5160, 1588, 454, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblOrderInfo", " ", 11340, 5160, 3742, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddLabel("lblOrdersCap", "أوامر التجميع", 227, 5783, 7598, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstOrders", 227, 6124, 7598, 3969, 8, "0;1361;1247;2268;907;1361;907;1247", True)
    c.AfterUpdate = EP
    Set c = AddLabel("lblLinesCap", "المكونات المصروفة", 7938, 5783, 7144, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddList("lstLines", 7938, 6124, 7144, 3969, 6, "0;2495;1021;1021;1021;1247", True)
    Set c = AddButton("btnPost", "ترحيل", 227, 10319, 1361, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnUnpost", "إلغاء الترحيل", 1701, 10319, 1588, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف المسودة", 3402, 10319, 1474, 510, "danger")
    c.OnClick = EP
    Set c = AddButton("btnOrdersReport", "تقرير أوامر التجميع", 4989, 10319, 2041, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 10319, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    AssemblyLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboProduct_AfterUpdate()" & vbCrLf
    s = s & "    AssemblyProductChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboWarehouse_AfterUpdate()" & vbCrLf
    s = s & "    AssemblyRefreshBom Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstComponents_AfterUpdate()" & vbCrLf
    s = s & "    AssemblyPickComponent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstOrders_AfterUpdate()" & vbCrLf
    s = s & "    AssemblyShow Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAddComponent_Click()" & vbCrLf
    s = s & "    AssemblySetComponent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemoveComponent_Click()" & vbCrLf
    s = s & "    AssemblyRemoveComponent Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnComponentsReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""PRODUCT_COMPONENTS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    AssemblyNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    AssemblySave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnPost_Click()" & vbCrLf
    s = s & "    AssemblyPost Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnUnpost_Click()" & vbCrLf
    s = s & "    AssemblyUnpost Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    AssemblyDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOrdersReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""ASSEMBLY_ORDERS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmAssembly", s
    Exit Sub
EH:
    AbortForm "frmAssembly", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmHR()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmHR", "الموارد البشرية", "", 16216, 10830, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 16216, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الموارد البشرية", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "وثائق الموظف وتواريخ انتهائها، وعقود العمل وتفعيلها وإنهاؤها", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboEmployee", "", 227, 1304, 3402, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblEmployee", "الموظف *", 227, 992, 3402, 284, 9, False, CLR_MUTED, "cboEmployee", 0)
    Set c = AddLabel("lblEmpInfo", " ", 3742, 1304, 7938, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnAttendance", "الحضور والانصراف", 11794, 1304, 2041, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnExpiringReport", "تقرير الانتهاء", 13948, 1304, 2041, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblAlert", " ", 227, 1871, 15762, 340, 10, True, CLR_DANGER, "", 0)
    Set c = AddLabel("lblDocsCap", "وثائق الموظف", 227, 2268, 6804, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddCombo("cboDocType", "", 227, 2920, 1928, 454, "IQAMA;إقامة;NATIONAL_ID;هوية وطنية;PASSPORT;جواز سفر;WORK_PERMIT;رخصة عمل;HEALTH_CARD;شهادة صحية;DRIVING;رخصة قيادة;OTHER;وثيقة أخرى", 2, "0;2268")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblDocType", "نوع الوثيقة *", 227, 2608, 1928, 284, 9, False, CLR_MUTED, "cboDocType", 0)
    Set c = AddText("txtDocNumber", "", 2268, 2920, 1928, 454)
    Set c = AddLabel("lblDocNumber", "رقم الوثيقة *", 2268, 2608, 1928, 284, 9, False, CLR_MUTED, "txtDocNumber", 0)
    Set c = AddText("txtIssueDate", "", 4309, 2920, 1474, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblIssueDate", "تاريخ الإصدار", 4309, 2608, 1474, 284, 9, False, CLR_MUTED, "txtIssueDate", 0)
    Set c = AddText("txtExpiryDate", "", 5897, 2920, 1474, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblExpiryDate", "تاريخ الانتهاء", 5897, 2608, 1474, 284, 9, False, CLR_MUTED, "txtExpiryDate", 0)
    Set c = AddText("txtIssuePlace", "", 7484, 2920, 1701, 454)
    Set c = AddLabel("lblIssuePlace", "جهة الإصدار", 7484, 2608, 1701, 284, 9, False, CLR_MUTED, "txtIssuePlace", 0)
    Set c = AddText("txtDocNotes", "", 9299, 2920, 2608, 454)
    Set c = AddLabel("lblDocNotes", "ملاحظات", 9299, 2608, 2608, 284, 9, False, CLR_MUTED, "txtDocNotes", 0)
    Set c = AddButton("btnDocNew", "جديدة", 12020, 2920, 1134, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDocSave", "حفظ الوثيقة", 13268, 2920, 1361, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnDocDelete", "حذف", 14742, 2920, 1247, 454, "danger")
    c.OnClick = EP
    Set c = AddList("lstDocs", 227, 3487, 15762, 1701, 8, "0;1588;1814;1361;1361;1247;1361;4536", True)
    c.AfterUpdate = EP
    Set c = AddLabel("lblContractsCap", "عقود العمل", 227, 5330, 6804, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddCombo("cboContractType", "", 227, 5954, 1928, 454, "FIXED;محدد المدة;OPEN;غير محدد المدة", 2, "0;2268")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblContractType", "نوع العقد *", 227, 5642, 1928, 284, 9, False, CLR_MUTED, "cboContractType", 0)
    Set c = AddText("txtStartDate", "", 2268, 5954, 1474, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblStartDate", "بداية العقد *", 2268, 5642, 1474, 284, 9, False, CLR_MUTED, "txtStartDate", 0)
    Set c = AddText("txtEndDate", "", 3856, 5954, 1474, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblEndDate", "نهاية العقد", 3856, 5642, 1474, 284, 9, False, CLR_MUTED, "txtEndDate", 0)
    Set c = AddText("txtProbation", "", 5443, 5954, 1247, 454)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddLabel("lblProbation", "التجربة (يوم)", 5443, 5642, 1247, 284, 9, False, CLR_MUTED, "txtProbation", 0)
    Set c = AddText("txtJobTitle", "", 6804, 5954, 2381, 454)
    Set c = AddLabel("lblJobTitle", "المسمى الوظيفي", 6804, 5642, 2381, 284, 9, False, CLR_MUTED, "txtJobTitle", 0)
    Set c = AddText("txtBasic", "", 9299, 5954, 1588, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblBasic", "الراتب الأساسي", 9299, 5642, 1588, 284, 9, False, CLR_MUTED, "txtBasic", 0)
    Set c = AddText("txtHousing", "", 11000, 5954, 1588, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblHousing", "بدل السكن", 11000, 5642, 1588, 284, 9, False, CLR_MUTED, "txtHousing", 0)
    Set c = AddText("txtTransport", "", 12701, 5954, 1588, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblTransport", "بدل النقل", 12701, 5642, 1588, 284, 9, False, CLR_MUTED, "txtTransport", 0)
    Set c = AddText("txtOther", "", 14402, 5954, 1588, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblOther", "بدلات أخرى", 14402, 5642, 1588, 284, 9, False, CLR_MUTED, "txtOther", 0)
    Set c = AddText("txtContractNotes", "", 227, 6747, 4196, 454)
    Set c = AddLabel("lblContractNotes", "ملاحظات العقد", 227, 6435, 4196, 284, 9, False, CLR_MUTED, "txtContractNotes", 0)
    Set c = AddText("txtEndedOn", "", 4536, 6747, 1474, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblEndedOn", "تاريخ الإنهاء", 4536, 6435, 1474, 284, 9, False, CLR_MUTED, "txtEndedOn", 0)
    Set c = AddText("txtEndReason", "", 6124, 6747, 2835, 454)
    Set c = AddLabel("lblEndReason", "سبب الإنهاء", 6124, 6435, 2835, 284, 9, False, CLR_MUTED, "txtEndReason", 0)
    Set c = AddButton("btnContractNew", "عقد جديد", 9072, 6747, 1134, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnContractSave", "حفظ المسودة", 10319, 6747, 1361, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnActivate", "تفعيل العقد", 11794, 6747, 1361, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnEndContract", "إنهاء العقد", 13268, 6747, 1361, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnContractDelete", "حذف", 14742, 6747, 1247, 454, "danger")
    c.OnClick = EP
    Set c = AddList("lstContracts", 227, 7371, 15762, 2608, 10, "0;1361;1588;1247;1247;907;2041;1474;1134;3402", True)
    c.AfterUpdate = EP
    Set c = AddButton("btnContractFiles", "مرفقات العقد", 227, 10149, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnEmployeeFiles", "مرفقات الموظف", 2155, 10149, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 14515, 10149, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    HrLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboEmployee_AfterUpdate()" & vbCrLf
    s = s & "    HrEmployeeChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstDocs_AfterUpdate()" & vbCrLf
    s = s & "    HrDocPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstContracts_AfterUpdate()" & vbCrLf
    s = s & "    HrContractPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAttendance_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmAttendance"", 0, Nz(Me!cboEmployee.Value, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnExpiringReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""HR_EXPIRING""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDocNew_Click()" & vbCrLf
    s = s & "    HrDocNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDocSave_Click()" & vbCrLf
    s = s & "    HrDocSave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDocDelete_Click()" & vbCrLf
    s = s & "    HrDocDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnContractNew_Click()" & vbCrLf
    s = s & "    HrContractNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnContractSave_Click()" & vbCrLf
    s = s & "    HrContractSave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnActivate_Click()" & vbCrLf
    s = s & "    HrContractActivate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnEndContract_Click()" & vbCrLf
    s = s & "    HrContractEnd Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnContractDelete_Click()" & vbCrLf
    s = s & "    HrContractDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnContractFiles_Click()" & vbCrLf
    s = s & "    OpenAttachments ""CONTRACT"", Nz(Me!lstContracts.Value, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnEmployeeFiles_Click()" & vbCrLf
    s = s & "    OpenAttachments ""EMPLOYEE"", Nz(Me!cboEmployee.Value, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmHR", s
    Exit Sub
EH:
    AbortForm "frmHR", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmAttendance()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmAttendance", "الحضور والانصراف", "", 15309, 10886, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الحضور والانصراف", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "يوم كل موظف: حاضر بوقتي الحضور والانصراف، أو غائب، أو إجازة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboEmployee", "", 227, 1304, 3402, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblEmployee", "الموظف (فارغ = الكل في القائمة)", 227, 992, 3402, 284, 9, False, CLR_MUTED, "cboEmployee", 0)
    Set c = AddText("txtFrom", "", 3742, 1304, 1474, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblFrom", "من", 3742, 992, 1474, 284, 9, False, CLR_MUTED, "txtFrom", 0)
    Set c = AddText("txtTo", "", 5330, 1304, 1474, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblTo", "إلى", 5330, 992, 1474, 284, 9, False, CLR_MUTED, "txtTo", 0)
    Set c = AddButton("btnShow", "عرض", 6917, 1304, 1247, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSummaryReport", "تقرير الحضور", 8278, 1304, 1701, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblSummary", " ", 227, 1871, 14855, 340, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtWorkDate", "", 227, 2552, 1474, 454)
    SetCtlProp c, "Format", "yyyy/mm/dd"
    Set c = AddLabel("lblWorkDate", "اليوم *", 227, 2240, 1474, 284, 9, False, CLR_MUTED, "txtWorkDate", 0)
    Set c = AddCombo("cboStatus", "", 1814, 2552, 1474, 454, "PRESENT;حاضر;ABSENT;غائب;LEAVE;إجازة", 2, "0;2268")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblStatus", "الحالة *", 1814, 2240, 1474, 284, 9, False, CLR_MUTED, "cboStatus", 0)
    Set c = AddText("txtCheckIn", "", 3402, 2552, 1247, 454)
    Set c = AddLabel("lblCheckIn", "الحضور (08:00)", 3402, 2240, 1247, 284, 9, False, CLR_MUTED, "txtCheckIn", 0)
    Set c = AddText("txtCheckOut", "", 4763, 2552, 1247, 454)
    Set c = AddLabel("lblCheckOut", "الانصراف (17:00)", 4763, 2240, 1247, 284, 9, False, CLR_MUTED, "txtCheckOut", 0)
    Set c = AddText("txtNotes", "", 6124, 2552, 3402, 454)
    Set c = AddLabel("lblNotes", "ملاحظات", 6124, 2240, 3402, 284, 9, False, CLR_MUTED, "txtNotes", 0)
    Set c = AddButton("btnSave", "حفظ اليوم", 9639, 2552, 1474, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 11227, 2552, 1247, 454, "danger")
    c.OnClick = EP
    Set c = AddButton("btnNew", "جديد", 12587, 2552, 1247, 454, "secondary")
    c.OnClick = EP
    Set c = AddList("lstDays", 227, 3175, 14855, 6350, 11, "0;2835;1361;1021;1021;1021;1134;1134;1134;1134;1361", True)
    c.AfterUpdate = EP
    Set c = AddText("txtWorkStart", "", 227, 10149, 1247, 454)
    Set c = AddLabel("lblWorkStart", "بداية الدوام", 227, 9837, 1247, 284, 9, False, CLR_MUTED, "txtWorkStart", 0)
    Set c = AddText("txtWorkEnd", "", 1588, 10149, 1247, 454)
    Set c = AddLabel("lblWorkEnd", "نهاية الدوام", 1588, 9837, 1247, 284, 9, False, CLR_MUTED, "txtWorkEnd", 0)
    Set c = AddText("txtGrace", "", 2948, 10149, 1247, 454)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddLabel("lblGrace", "سماح التأخير", 2948, 9837, 1247, 284, 9, False, CLR_MUTED, "txtGrace", 0)
    Set c = AddText("txtAlertDays", "", 4309, 10149, 1247, 454)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddLabel("lblAlertDays", "أيام التنبيه", 4309, 9837, 1247, 284, 9, False, CLR_MUTED, "txtAlertDays", 0)
    Set c = AddCheck("chkSelf", "", 5670, 10234)
    Set c = AddLabel("lblSelf", "يسجّل الموظف حضوره بنفسه", 6039, 10149, 2579, 454, 10, False, CLR_TEXT, "chkSelf", 0)
    Set c = AddButton("btnSaveSettings", "حفظ الإعدادات", 8732, 10149, 1814, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 10149, 1474, 454, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    AttendanceLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboEmployee_AfterUpdate()" & vbCrLf
    s = s & "    AttendanceRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstDays_AfterUpdate()" & vbCrLf
    s = s & "    AttendancePick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnShow_Click()" & vbCrLf
    s = s & "    AttendanceRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSummaryReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""HR_ATTENDANCE""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    AttendanceSave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    AttendanceDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnNew_Click()" & vbCrLf
    s = s & "    AttendanceNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveSettings_Click()" & vbCrLf
    s = s & "    AttendanceSaveSettings Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmAttendance", s
    Exit Sub
EH:
    AbortForm "frmAttendance", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmMyAttendance()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmMyAttendance", "حضوري", "", 9072, 6577, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 9072, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8D7), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "حضوري", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "سجّل حضورك وانصرافك اليوم", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddLabel("lblToday", " ", 227, 1077, 8618, 397, 12, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnCheckIn", "تسجيل الحضور", 227, 1588, 4196, 624, "primary")
    c.OnClick = EP
    Set c = AddButton("btnCheckOut", "تسجيل الانصراف", 4649, 1588, 4196, 624, "secondary")
    c.OnClick = EP
    Set c = AddList("lstMyDays", 227, 2381, 8618, 3289, 6, "1361;1021;1021;1021;1134;1134", True)
    Set c = AddButton("btnClose", "إغلاق", 7371, 5840, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    MyAttendanceLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCheckIn_Click()" & vbCrLf
    s = s & "    MyAttendanceIn Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCheckOut_Click()" & vbCrLf
    s = s & "    MyAttendanceOut Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmMyAttendance", s
    Exit Sub
EH:
    AbortForm "frmMyAttendance", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmApprovals()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmApprovals", "الاعتمادات", "", 16216, 11000, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 16216, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE713), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الاعتمادات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "طلبات اعتماد أوامر الشراء والخصم والمصروفات بمستوياتها، ومستويات كل نوع", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboView", "", 227, 1304, 2495, 454, "TODO;بانتظار قراري;MINE;طلباتي;ALL;كل الطلبات", 2, "0;2268")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblView", "عرض", 227, 992, 2495, 284, 9, False, CLR_MUTED, "cboView", 0)
    Set c = AddLabel("lblInfo", " ", 2835, 1304, 8505, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnReport", "تقرير الطلبات", 13948, 1304, 2041, 454, "secondary")
    c.OnClick = EP
    Set c = AddList("lstRequests", 227, 1871, 15762, 2608, 10, "0;1361;1134;1361;1361;2268;1814;1134;1701;3629", True)
    c.AfterUpdate = EP
    Set c = AddList("lstSteps", 227, 4593, 9979, 1474, 6, "794;1701;1134;2041;1701;2495", True)
    Set c = AddText("txtComment", "", 10319, 4876, 5670, 454)
    Set c = AddLabel("lblComment", "التعليق (سبب الرفض لازم)", 10319, 4564, 5670, 284, 9, False, CLR_MUTED, "txtComment", 0)
    Set c = AddButton("btnApprove", "اعتماد", 10319, 5557, 1814, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReject", "رفض", 12247, 5557, 1814, 510, "danger")
    c.OnClick = EP
    Set c = AddButton("btnCancel", "إلغاء الطلب", 14175, 5557, 1814, 510, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblRulesCap", "مستويات الاعتماد (بصلاحية سير الاعتماد)", 227, 6237, 9072, 312, 10, True, CLR_TEXT, "", 0)
    Set c = AddCombo("cboRuleType", "", 227, 6889, 1814, 454, "PURCHASE_ORDER;أمر شراء;DISCOUNT;خصم;EXPENSE;مصروف", 2, "0;2268")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblRuleType", "النوع *", 227, 6577, 1814, 284, 9, False, CLR_MUTED, "cboRuleType", 0)
    Set c = AddText("txtLevel", "", 2155, 6889, 1021, 454)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddLabel("lblLevel", "المستوى *", 2155, 6577, 1021, 284, 9, False, CLR_MUTED, "txtLevel", 0)
    Set c = AddText("txtMinAmount", "", 3289, 6889, 1588, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblMinAmount", "يلزم من مبلغ", 3289, 6577, 1588, 284, 9, False, CLR_MUTED, "txtMinAmount", 0)
    Set c = AddCombo("cboRole", "", 4990, 6889, 2041, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblRole", "دور المعتمِد *", 4990, 6577, 2041, 284, 9, False, CLR_MUTED, "cboRole", 0)
    Set c = AddCheck("chkActive", "", 7144, 6974)
    Set c = AddLabel("lblActive", "نشط", 7513, 6889, 652, 454, 10, False, CLR_TEXT, "chkActive", 0)
    Set c = AddText("txtRuleNotes", "", 8278, 6889, 2835, 454)
    Set c = AddLabel("lblRuleNotes", "ملاحظات", 8278, 6577, 2835, 284, 9, False, CLR_MUTED, "txtRuleNotes", 0)
    Set c = AddButton("btnRuleNew", "جديد", 11227, 6889, 1361, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnRuleSave", "حفظ المستوى", 12701, 6889, 1701, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnRuleDelete", "حذف", 14515, 6889, 1474, 454, "danger")
    c.OnClick = EP
    Set c = AddList("lstRules", 227, 7484, 15762, 2608, 7, "0;1701;1134;1701;2268;1134;4536", True)
    c.AfterUpdate = EP
    Set c = AddButton("btnClose", "إغلاق", 14515, 10319, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    ApprovalsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboView_AfterUpdate()" & vbCrLf
    s = s & "    ApprovalsRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstRequests_AfterUpdate()" & vbCrLf
    s = s & "    ApprovalPick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstRules_AfterUpdate()" & vbCrLf
    s = s & "    ApprovalRulePick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""APPROVAL_REQUESTS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnApprove_Click()" & vbCrLf
    s = s & "    ApprovalDecide Me, True" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReject_Click()" & vbCrLf
    s = s & "    ApprovalDecide Me, False" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCancel_Click()" & vbCrLf
    s = s & "    ApprovalCancel Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRuleNew_Click()" & vbCrLf
    s = s & "    ApprovalRuleNew Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRuleSave_Click()" & vbCrLf
    s = s & "    ApprovalRuleSave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRuleDelete_Click()" & vbCrLf
    s = s & "    ApprovalRuleDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmApprovals", s
    Exit Sub
EH:
    AbortForm "frmApprovals", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmAttachments()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmAttachments", "المرفقات", "", 15309, 9979, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8FD), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المرفقات", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "صورة فاتورة المورد والعقد والشيك وغيرها، محفوظة مع المستند داخل قاعدة البيانات", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboKind", "", 227, 1304, 2381, 454, "PURCHASE;فاتورة شراء;SALE;فاتورة بيع;PURCHASE_ORDER;أمر شراء;EXPENSE;مصروف;CASH_VOUCHER;سند نقدية;CHEQUE;شيك;MANUAL_ENTRY;قيد يدوي;ASSET;أصل ثابت;CONTRACT;عقد موظف;EMPLOYEE;موظف;CUSTOMER;عميل;SUPPLIER;مورد", 2, "0;2268")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblKind", "نوع المستند *", 227, 992, 2381, 284, 9, False, CLR_MUTED, "cboKind", 0)
    Set c = AddCombo("cboRecord", "", 2722, 1304, 4196, 454, "", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblRecord", "المستند أو السجل *", 2722, 992, 4196, 284, 9, False, CLR_MUTED, "cboRecord", 0)
    Set c = AddLabel("lblInfo", " ", 7031, 1304, 5783, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddButton("btnReport", "تقرير المرفقات", 12928, 1304, 2155, 454, "secondary")
    c.OnClick = EP
    Set c = AddList("lstFiles", 227, 1928, 14855, 4876, 7, "0;4309;907;1247;3969;1928;2041", True)
    c.OnDblClick = EP
    Set c = AddText("txtDescription", "", 227, 7144, 4990, 454)
    Set c = AddLabel("lblDescription", "وصف الملف الجديد", 227, 6832, 4990, 284, 9, False, CLR_MUTED, "txtDescription", 0)
    Set c = AddButton("btnAdd", "إرفاق ملف", 5330, 7144, 1814, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnOpen", "فتح", 7257, 7144, 1361, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSaveAs", "حفظ نسخة", 8731, 7144, 1588, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnDelete", "حذف", 10432, 7144, 1247, 454, "danger")
    c.OnClick = EP
    Set c = AddText("txtMaxKB", "", 227, 8278, 1814, 454)
    SetCtlProp c, "Format", "#,##0"
    Set c = AddLabel("lblMaxKB", "الحد الأقصى للملف (كيلوبايت)", 227, 7966, 1814, 284, 9, False, CLR_MUTED, "txtMaxKB", 0)
    Set c = AddButton("btnSaveLimit", "حفظ الحد", 2155, 8278, 1474, 454, "secondary")
    c.OnClick = EP
    Set c = AddLabel("lblTotal", " ", 3742, 8278, 6804, 454, 10, False, CLR_MUTED, "", 0)
    Set c = AddButton("btnClose", "إغلاق", 13608, 9242, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    AttachmentsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboKind_AfterUpdate()" & vbCrLf
    s = s & "    AttachmentsKindChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboRecord_AfterUpdate()" & vbCrLf
    s = s & "    AttachmentsRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstFiles_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    AttachmentOpen Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""ATTACHMENTS""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnAdd_Click()" & vbCrLf
    s = s & "    AttachmentAdd Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnOpen_Click()" & vbCrLf
    s = s & "    AttachmentOpen Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveAs_Click()" & vbCrLf
    s = s & "    AttachmentSaveAs Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnDelete_Click()" & vbCrLf
    s = s & "    AttachmentDelete Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSaveLimit_Click()" & vbCrLf
    s = s & "    AttachmentSaveLimit Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmAttachments", s
    Exit Sub
EH:
    AbortForm "frmAttachments", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmMessages()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmMessages", "الرسائل", "", 15309, 10206, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 15309, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE716), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "الرسائل SMS وواتساب", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الفاتورة للعميل، والتذكير بالسداد، وجاهزية الطلبية، ورسالة حرة", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboKind", "", 227, 1304, 2155, 454, "INVOICE;فاتورة بيع;REMINDER;تذكير بالسداد;ORDER_READY;جاهزية الطلبية;CUSTOM;رسالة حرة", 2, "0;2041")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblKind", "نوع الرسالة *", 227, 992, 2155, 284, 9, False, CLR_MUTED, "cboKind", 0)
    Set c = AddCombo("cboChannel", "", 2495, 1304, 1701, 454, "SMS;رسالة نصية;WHATSAPP;واتساب", 2, "0;1588")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblChannel", "القناة *", 2495, 992, 1701, 284, 9, False, CLR_MUTED, "cboChannel", 0)
    Set c = AddCombo("cboRecord", "", 4309, 1304, 4763, 454, "", 3, "0;1928;2835")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblRecord", "المستند أو العميل *", 4309, 992, 4763, 284, 9, False, CLR_MUTED, "cboRecord", 0)
    Set c = AddButton("btnQueue", "إضافة للإرسال", 9185, 1304, 1928, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnReport", "تقرير الرسائل", 11227, 1304, 1814, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnSettings", "إعدادات الرسائل", 13154, 1304, 1928, 454, "secondary")
    c.OnClick = EP
    Set c = AddText("txtText", "", 227, 2098, 14855, 454)
    c.AfterUpdate = EP
    Set c = AddLabel("lblText", "نص الرسالة الحرة", 227, 1786, 14855, 284, 9, False, CLR_MUTED, "txtText", 0)
    Set c = AddLabel("lblPreview", " ", 227, 2608, 14855, 510, 10, False, CLR_TEXT, "", 0)
    Set c = AddCombo("cboStatus", "", 227, 3572, 2155, 454, "PENDING;بانتظار الإرسال;SENT;أُرسلت;FAILED;فشل الإرسال;CANCELLED;ملغاة", 2, "0;2041")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblStatus", "الحالة", 227, 3260, 2155, 284, 9, False, CLR_MUTED, "cboStatus", 0)
    Set c = AddLabel("lblTotal", " ", 2495, 3572, 6804, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddList("lstMessages", 227, 4139, 14855, 4082, 9, "0;1588;1361;1021;2041;1588;1361;1361;4309", True)
    c.OnDblClick = EP
    Set c = AddButton("btnSend", "إرسال المختارة", 227, 8788, 1928, 454, "primary")
    c.OnClick = EP
    Set c = AddButton("btnSendAll", "إرسال كل المعلّقة", 2268, 8788, 2041, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnCancel", "إلغاء الرسالة", 4422, 8788, 1701, 454, "danger")
    c.OnClick = EP
    Set c = AddText("txtMinBalance", "", 6237, 8788, 1474, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblMinBalance", "أقل رصيد", 6237, 8476, 1474, 284, 9, False, CLR_MUTED, "txtMinBalance", 0)
    Set c = AddButton("btnRemindAll", "تذكير كل المدينين", 7825, 8788, 2155, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 13608, 9526, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    MessagesLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboKind_AfterUpdate()" & vbCrLf
    s = s & "    MessagesKindChanged Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboChannel_AfterUpdate()" & vbCrLf
    s = s & "    MessagePreview Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboRecord_AfterUpdate()" & vbCrLf
    s = s & "    MessagePreview Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub txtText_AfterUpdate()" & vbCrLf
    s = s & "    MessagePreview Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboStatus_AfterUpdate()" & vbCrLf
    s = s & "    MessagesRefresh Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub lstMessages_DblClick(Cancel As Integer)" & vbCrLf
    s = s & "    MessageSendClick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnQueue_Click()" & vbCrLf
    s = s & "    MessageQueueClick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""MESSAGES""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSettings_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmMessageSettings"", 0" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSend_Click()" & vbCrLf
    s = s & "    MessageSendClick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSendAll_Click()" & vbCrLf
    s = s & "    MessageSendAllClick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnCancel_Click()" & vbCrLf
    s = s & "    MessageCancelClick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnRemindAll_Click()" & vbCrLf
    s = s & "    MessageRemindAllClick Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmMessages", s
    Exit Sub
EH:
    AbortForm "frmMessages", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmMessageSettings()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmMessageSettings", "إعدادات الرسائل", "", 13608, 9412, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 13608, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE713), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "إعدادات الرسائل", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "الرموز: {PHONE} الجوال، {TEXT} النص، {SENDER} المرسل؛ المحتوى فارغ = GET، ويبدأ بـ { = JSON", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddText("txtSmsUrl", "", 227, 1304, 8505, 454)
    Set c = AddLabel("lblSmsUrl", "عنوان بوابة الرسائل النصية (https://)", 227, 992, 8505, 284, 9, False, CLR_MUTED, "txtSmsUrl", 0)
    Set c = AddText("txtSmsSender", "", 8845, 1304, 1928, 454)
    Set c = AddLabel("lblSmsSender", "اسم المرسل", 8845, 992, 1928, 284, 9, False, CLR_MUTED, "txtSmsSender", 0)
    Set c = AddText("txtSmsToken", "", 10886, 1304, 2495, 454)
    SetCtlProp c, "InputMask", "Password"
    Set c = AddLabel("lblSmsToken", "مفتاح البوابة", 10886, 992, 2495, 284, 9, False, CLR_MUTED, "txtSmsToken", 0)
    Set c = AddText("txtSmsBody", "", 227, 2098, 13154, 454)
    Set c = AddLabel("lblSmsBody", "محتوى طلب الرسائل النصية", 227, 1786, 13154, 284, 9, False, CLR_MUTED, "txtSmsBody", 0)
    Set c = AddCombo("cboWaMode", "", 227, 3005, 2495, 454, "LINK;رابط المحادثة (wa.me);API;بوابة", 2, "0;2381")
    SetCtlProp c, "LimitToList", True
    Set c = AddLabel("lblWaMode", "طريقة واتساب", 227, 2693, 2495, 284, 9, False, CLR_MUTED, "cboWaMode", 0)
    Set c = AddText("txtWaUrl", "", 2835, 3005, 7938, 454)
    Set c = AddLabel("lblWaUrl", "عنوان بوابة واتساب (https://)", 2835, 2693, 7938, 284, 9, False, CLR_MUTED, "txtWaUrl", 0)
    Set c = AddText("txtWaToken", "", 10886, 3005, 2495, 454)
    SetCtlProp c, "InputMask", "Password"
    Set c = AddLabel("lblWaToken", "مفتاح البوابة", 10886, 2693, 2495, 284, 9, False, CLR_MUTED, "txtWaToken", 0)
    Set c = AddText("txtWaBody", "", 227, 3799, 13154, 454)
    Set c = AddLabel("lblWaBody", "محتوى طلب واتساب", 227, 3487, 13154, 284, 9, False, CLR_MUTED, "txtWaBody", 0)
    Set c = AddLabel("lblTemplates", "القوالب: {CUSTOMER} العميل، {STORE} المحل، {NUMBER} الرقم، {DATE} التاريخ، {AMOUNT} المبلغ، {BALANCE} الرصيد، {CURRENCY} العملة", 227, 4536, 13154, 340, 9, False, CLR_MUTED, "", 0)
    Set c = AddText("txtTplInvoice", "", 227, 5216, 13154, 454)
    Set c = AddLabel("lblTplInvoice", "قالب الفاتورة", 227, 4904, 13154, 284, 9, False, CLR_MUTED, "txtTplInvoice", 0)
    Set c = AddText("txtTplReminder", "", 227, 6010, 13154, 454)
    Set c = AddLabel("lblTplReminder", "قالب التذكير بالسداد", 227, 5698, 13154, 284, 9, False, CLR_MUTED, "txtTplReminder", 0)
    Set c = AddText("txtTplOrder", "", 227, 6804, 13154, 454)
    Set c = AddLabel("lblTplOrder", "قالب جاهزية الطلبية", 227, 6492, 13154, 284, 9, False, CLR_MUTED, "txtTplOrder", 0)
    Set c = AddButton("btnSave", "حفظ", 227, 8675, 1588, 510, "primary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 11907, 8675, 1474, 510, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    MessageSettingsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnSave_Click()" & vbCrLf
    s = s & "    MessageSettingsSave Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmMessageSettings", s
    Exit Sub
EH:
    AbortForm "frmMessageSettings", Err.Number, Err.Description
End Sub

Private Sub BuildForm_frmProductVariants()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartForm "frmProductVariants", "المقاسات والألوان", "", 13608, 9299, True, False, True, _
              ""
    Set c = AddRect("boxTitle", 0, 0, 13608, 850, CLR_PRIMARY)
    Set c = AddIcon("icoTitle", ChrW(&HE8EC), 227, 170, 510, 510, 20, False, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblTitle", "المقاسات والألوان", 850, 102, 7938, 425, 16, True, CLR_SURFACE, "", 0)
    Set c = AddLabel("lblSubtitle", "صنف بمقاسات وألوان: كل مقاس ولون صنف له كوده وباركوده ورصيده، والموديل لا يُباع", 850, 510, 7938, 284, 9, False, CLR_SIDEBAR_TEXT, "", 0)
    Set c = AddCombo("cboModel", "", 227, 1304, 4196, 454, "SELECT p.ProductID, p.ProductName FROM Products AS p WHERE p.ParentProductID Is Null AND (p.IsActive <> 0 OR p.HasVariants <> 0) ORDER BY p.HasVariants, p.ProductName", 2, "0;3969")
    SetCtlProp c, "LimitToList", True
    c.AfterUpdate = EP
    Set c = AddLabel("lblModel", "الموديل (الصنف الأب)", 227, 992, 4196, 284, 9, False, CLR_MUTED, "cboModel", 0)
    Set c = AddLabel("lblModelInfo", " ", 4536, 1304, 8845, 454, 10, True, CLR_PRIMARY, "", 0)
    Set c = AddText("txtSizes", "", 227, 2155, 3402, 1247)
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    Set c = AddLabel("lblSizes", "المقاسات (فاصلة أو سطر لكل مقاس)", 227, 1843, 3402, 284, 9, False, CLR_MUTED, "txtSizes", 0)
    Set c = AddText("txtColors", "", 3742, 2155, 3402, 1247)
    SetCtlProp c, "EnterKeyBehavior", True
    SetCtlProp c, "ScrollBars", 2
    Set c = AddLabel("lblColors", "الألوان (فاصلة أو سطر لكل لون)", 3742, 1843, 3402, 284, 9, False, CLR_MUTED, "txtColors", 0)
    Set c = AddButton("btnGenerate", "إنشاء المقاسات والألوان", 7258, 2155, 2608, 482, "primary")
    c.OnClick = EP
    Set c = AddLabel("lblHint", "يُنشأ صنف لكل مقاس ولون باسم «الموديل - المقاس - اللون» وكود الموديل -01، -02 ... بسعره وتصنيفه ووحدته؛ الموجود من قبل لا يتكرر، والموديل يصير غير نشط.", 7258, 2722, 6124, 680, 9, False, CLR_MUTED, "", 0)
    Set c = AddList("lstVariants", 227, 3686, 13154, 4309, 8, "0;1474;4196;1247;1474;1134;1247;907", True)
    Set c = AddText("txtPrice", "", 227, 8505, 1701, 454)
    SetCtlProp c, "Format", "#,##0.00"
    Set c = AddLabel("lblPrice", "سعر البيع لكل المقاسات", 227, 8193, 1701, 284, 9, False, CLR_MUTED, "txtPrice", 0)
    Set c = AddButton("btnApplyPrice", "تطبيق السعر", 2041, 8505, 1701, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnVariantReport", "تقرير الأرصدة", 3856, 8505, 1701, 454, "secondary")
    c.OnClick = EP
    Set c = AddButton("btnClose", "إغلاق", 11907, 8505, 1474, 454, "secondary")
    c.OnClick = EP
    m_frm.OnLoad = EP
    s = ""
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    VariantsLoad Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub cboModel_AfterUpdate()" & vbCrLf
    s = s & "    VariantsModelPicked Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnGenerate_Click()" & vbCrLf
    s = s & "    VariantsGenerate Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnApplyPrice_Click()" & vbCrLf
    s = s & "    VariantsApplyPrice Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnVariantReport_Click()" & vbCrLf
    s = s & "    OpenScreen ""frmReportCenter"", 0, ""VARIANT_STOCK""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishForm "frmProductVariants", s
    Exit Sub
EH:
    AbortForm "frmProductVariants", Err.Number, Err.Description
End Sub
