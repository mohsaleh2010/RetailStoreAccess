Attribute VB_Name = "modBuildReports"
'==============================================================================
' modBuildReports  -  Retail Store Management System (Phases 6 and 8: reports)
'
' GENERATED FILE - do not edit by hand.
' Source: tools/reports.py, tools/reports_docs.py, tools/reports_catalog.py
'
'   BuildReports   (re)creates every report:
'                  - sales invoice / credit note: rptSalesReceipt (80 mm) and
'                    rptSalesInvoiceA4, with the ZATCA QR code (DrawDocumentQR);
'                  - documents: purchase invoice / return, vouchers, stocktake sheet;
'                  - the report centre catalogue (one report per saved query).
'   TestReports    opens every report in preview (hidden) and checks it.
' Text functions used by the reports are in modReports.
'==============================================================================
Option Compare Database
Option Explicit

Private Const MIRROR_LAYOUT As Boolean = False      ' same switch as modBuildForms
' The tax invoice and the credit note stay Arabic / bilingual and right-to-left in an English file (ZATCA)
Private Const ARABIC_REPORTS As String = ",rptSalesInvoiceA4,rptSalesReceipt,"
Private m_english As Boolean                          ' this report is built in English (modLang)
Private Const EP As String = "[Event Procedure]"

Private m_rpt As Access.Report
Private m_tmp As String
Private m_width As Long
Private m_built As Long
Private m_failed As Long
Private m_report As String
Private m_passed As Long
Private Const REPORT_NAMES As String = "rptSalesReceipt,rptSalesInvoiceA4,rptPurchaseDocument,rptQuotation,rptVoucher,rptStockCount,rptBarcodeLabels,rptStatistics,rptCashVoucher,rptCashClosing,rptCashDayBook,rptJournalEntry,rptAccountStatement,rptGeneralLedger,rptIncomeStatement,rptBalanceSheet,rptVatReturn,rptVatReturnEG,rptAging,rptPayroll,rptCommissionRun,rptDailySales,rptMonthlySales,rptSalesByPeriod,rptSalesByProduct,rptBestSelling," & _
    "rptLeastSelling,rptPurchases,rptStockBalance,rptStockByWarehouse,rptStockValueByWarehouse,rptTransfersInTransit,rptNotesNotInvoiced,rptPendingOrders,rptInstallments,rptInstallmentsLate,rptLoyaltyPoints,rptGiftCards,rptSerials,rptSerialsMissing,rptSerialRepairs,rptBatchStock,rptNearExpiry,rptBatchesMissing,rptLandedCosts,rptLandedCostItems,rptAssemblyOrders,rptProductComponents,rptHrExpiring," & _
    "rptAttendanceSummary,rptApprovalRequests,rptAttachments,rptMessages,rptVariantStock,rptReservedStock,rptRepDays,rptRouteExecution,rptRepVisits,rptRepVanStock,rptPurchaseSuggest,rptPendingPurchaseOrders,rptQuotations,rptPriceLists,rptStockCountDiff,rptLowStock,rptItemCard,rptProductMovement,rptCustomerStatement,rptSupplierStatement,rptExpenses,rptInsurance,rptSalaryTax,rptExpensesByType," & _
    "rptCashStatement,rptCashDaily,rptCostCenterProfit,rptCostCenterAccounts,rptBudgetVsActual,rptEInvoiceDocs,rptAuditTrail,rptFixedAssets,rptCashBalances,rptCashClosings,rptJournal,rptOpeningBalances,rptTrialBalance,rptTrialBalanceTree,rptAccountTree,rptSlowMoving,rptStockByCategory,rptCustomerBalances,rptSupplierBalances,rptSupplierFx,rptRepPerformance,rptRepCustomers,rptRepCommissionBalance," & _
    "rptIntegrityCheck,rptProfit,rptVatSummary"

Public Function BuildReports() As Boolean
    Dim i As Long
    On Error GoTo EH
    m_built = 0: m_failed = 0: m_report = ""
    For i = Reports.Count - 1 To 0 Step -1
        DoCmd.Close acReport, Reports(i).Name, acSaveNo
    Next
    DoCmd.Echo False, "جاري بناء التقارير..."
    BuildReport_rptSalesReceipt
    BuildReport_rptSalesInvoiceA4
    BuildReport_rptPurchaseDocument
    BuildReport_rptQuotation
    BuildReport_rptVoucher
    BuildReport_rptStockCount
    BuildReport_rptBarcodeLabels
    BuildReport_rptStatistics
    BuildReport_rptCashVoucher
    BuildReport_rptCashClosing
    BuildReport_rptCashDayBook
    BuildReport_rptJournalEntry
    BuildReport_rptAccountStatement
    BuildReport_rptGeneralLedger
    BuildReport_rptIncomeStatement
    BuildReport_rptBalanceSheet
    BuildReport_rptVatReturn
    BuildReport_rptVatReturnEG
    BuildReport_rptAging
    BuildReport_rptPayroll
    BuildReport_rptCommissionRun
    BuildReport_rptDailySales
    BuildReport_rptMonthlySales
    BuildReport_rptSalesByPeriod
    BuildReport_rptSalesByProduct
    BuildReport_rptBestSelling
    BuildReport_rptLeastSelling
    BuildReport_rptPurchases
    BuildReport_rptStockBalance
    BuildReport_rptStockByWarehouse
    BuildReport_rptStockValueByWarehouse
    BuildReport_rptTransfersInTransit
    BuildReport_rptNotesNotInvoiced
    BuildReport_rptPendingOrders
    BuildReport_rptInstallments
    BuildReport_rptInstallmentsLate
    BuildReport_rptLoyaltyPoints
    BuildReport_rptGiftCards
    BuildReport_rptSerials
    BuildReport_rptSerialsMissing
    BuildReport_rptSerialRepairs
    BuildReport_rptBatchStock
    BuildReport_rptNearExpiry
    BuildReport_rptBatchesMissing
    BuildReport_rptLandedCosts
    BuildReport_rptLandedCostItems
    BuildReport_rptAssemblyOrders
    BuildReport_rptProductComponents
    BuildReport_rptHrExpiring
    BuildReport_rptAttendanceSummary
    BuildReport_rptApprovalRequests
    BuildReport_rptAttachments
    BuildReport_rptMessages
    BuildReport_rptVariantStock
    BuildReport_rptReservedStock
    BuildReport_rptRepDays
    BuildReport_rptRouteExecution
    BuildReport_rptRepVisits
    BuildReport_rptRepVanStock
    BuildReport_rptPurchaseSuggest
    BuildReport_rptPendingPurchaseOrders
    BuildReport_rptQuotations
    BuildReport_rptPriceLists
    BuildReport_rptStockCountDiff
    BuildReport_rptLowStock
    BuildReport_rptItemCard
    BuildReport_rptProductMovement
    BuildReport_rptCustomerStatement
    BuildReport_rptSupplierStatement
    BuildReport_rptExpenses
    BuildReport_rptInsurance
    BuildReport_rptSalaryTax
    BuildReport_rptExpensesByType
    BuildReport_rptCashStatement
    BuildReport_rptCashDaily
    BuildReport_rptCostCenterProfit
    BuildReport_rptCostCenterAccounts
    BuildReport_rptBudgetVsActual
    BuildReport_rptEInvoiceDocs
    BuildReport_rptAuditTrail
    BuildReport_rptFixedAssets
    BuildReport_rptCashBalances
    BuildReport_rptCashClosings
    BuildReport_rptJournal
    BuildReport_rptOpeningBalances
    BuildReport_rptTrialBalance
    BuildReport_rptTrialBalanceTree
    BuildReport_rptAccountTree
    BuildReport_rptSlowMoving
    BuildReport_rptStockByCategory
    BuildReport_rptCustomerBalances
    BuildReport_rptSupplierBalances
    BuildReport_rptSupplierFx
    BuildReport_rptRepPerformance
    BuildReport_rptRepCustomers
    BuildReport_rptRepCommissionBalance
    BuildReport_rptIntegrityCheck
    BuildReport_rptProfit
    BuildReport_rptVatSummary
    DoCmd.Echo True
    Application.RefreshDatabaseWindow
    If m_failed = 0 Then
        MsgBox "تم بناء التقارير بنجاح (" & m_built & ").", vbInformation + MSG_RTL, "BuildReports"
        BuildReports = True
    Else
        MsgBox "فشل بناء " & m_failed & " تقرير:" & vbCrLf & m_report, vbExclamation + MSG_RTL, "BuildReports"
    End If
    Exit Function
EH:
    DoCmd.Echo True
    MsgBox "خطأ " & Err.Number & ": " & Err.Description, vbCritical + MSG_RTL, "BuildReports"
End Function

Public Function TestReports() As Boolean
    ' Opens every report hidden in preview (with this year's period and the first customer,
    ' supplier and product as parameters) and checks the amount-in-words function.
    Dim f As Variant
    m_passed = 0: m_failed = 0: m_report = ""
    Debug.Print "=== TestReports  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    SetPeriod DateSerial(Year(Date), 1, 1), Date
    SetQueryParam "CustomerID", Nz(DMin("CustomerID", "Customers"), 0)
    SetQueryParam "SupplierID", Nz(DMin("SupplierID", "Suppliers"), 0)
    SetQueryParam "ProductID", Nz(DMin("ProductID", "Products"), 0)
    For Each f In Split(REPORT_NAMES, ",")
        CheckReportOpens CStr(f)
    Next
    RecordR AmountInWordsAr(0.5) = "فقط خمسون هللة لا غير", "المبلغ بالحروف: 0.5"
    RecordR AmountInWordsEn(0.5) = "Only fifty Halalas", "Amount in words: 0.5"
    RecordR AmountInWordsAr(1) = "فقط واحد ريال سعودي لا غير", "المبلغ بالحروف: 1"
    RecordR AmountInWordsEn(1) = "Only one Saudi Riyal", "Amount in words: 1"
    RecordR AmountInWordsAr(2) = "فقط اثنان ريال سعودي لا غير", "المبلغ بالحروف: 2"
    RecordR AmountInWordsEn(2) = "Only two Saudi Riyals", "Amount in words: 2"
    RecordR AmountInWordsAr(3) = "فقط ثلاثة ريال سعودي لا غير", "المبلغ بالحروف: 3"
    RecordR AmountInWordsEn(3) = "Only three Saudi Riyals", "Amount in words: 3"
    RecordR AmountInWordsAr(10) = "فقط عشرة ريال سعودي لا غير", "المبلغ بالحروف: 10"
    RecordR AmountInWordsEn(10) = "Only ten Saudi Riyals", "Amount in words: 10"
    RecordR AmountInWordsAr(11) = "فقط أحد عشر ريال سعودي لا غير", "المبلغ بالحروف: 11"
    RecordR AmountInWordsEn(11) = "Only eleven Saudi Riyals", "Amount in words: 11"
    RecordR AmountInWordsAr(12) = "فقط اثنا عشر ريال سعودي لا غير", "المبلغ بالحروف: 12"
    RecordR AmountInWordsEn(12) = "Only twelve Saudi Riyals", "Amount in words: 12"
    RecordR AmountInWordsAr(19) = "فقط تسعة عشر ريال سعودي لا غير", "المبلغ بالحروف: 19"
    RecordR AmountInWordsEn(19) = "Only nineteen Saudi Riyals", "Amount in words: 19"
    RecordR AmountInWordsAr(20) = "فقط عشرون ريال سعودي لا غير", "المبلغ بالحروف: 20"
    RecordR AmountInWordsEn(20) = "Only twenty Saudi Riyals", "Amount in words: 20"
    RecordR AmountInWordsAr(21) = "فقط واحد وعشرون ريال سعودي لا غير", "المبلغ بالحروف: 21"
    RecordR AmountInWordsEn(21) = "Only twenty-one Saudi Riyals", "Amount in words: 21"
    RecordR AmountInWordsAr(99) = "فقط تسعة وتسعون ريال سعودي لا غير", "المبلغ بالحروف: 99"
    RecordR AmountInWordsEn(99) = "Only ninety-nine Saudi Riyals", "Amount in words: 99"
    RecordR AmountInWordsAr(100) = "فقط مائة ريال سعودي لا غير", "المبلغ بالحروف: 100"
    RecordR AmountInWordsEn(100) = "Only one hundred Saudi Riyals", "Amount in words: 100"
    RecordR AmountInWordsAr(101) = "فقط مائة وواحد ريال سعودي لا غير", "المبلغ بالحروف: 101"
    RecordR AmountInWordsEn(101) = "Only one hundred one Saudi Riyals", "Amount in words: 101"
    RecordR AmountInWordsAr(115) = "فقط مائة وخمسة عشر ريال سعودي لا غير", "المبلغ بالحروف: 115"
    RecordR AmountInWordsEn(115) = "Only one hundred fifteen Saudi Riyals", "Amount in words: 115"
    RecordR AmountInWordsAr(200) = "فقط مائتان ريال سعودي لا غير", "المبلغ بالحروف: 200"
    RecordR AmountInWordsEn(200) = "Only two hundred Saudi Riyals", "Amount in words: 200"
    RecordR AmountInWordsAr(999) = "فقط تسعمائة وتسعة وتسعون ريال سعودي لا غير", "المبلغ بالحروف: 999"
    RecordR AmountInWordsEn(999) = "Only nine hundred ninety-nine Saudi Riyals", "Amount in words: 999"
    RecordR AmountInWordsAr(1000) = "فقط ألف ريال سعودي لا غير", "المبلغ بالحروف: 1000"
    RecordR AmountInWordsEn(1000) = "Only one thousand Saudi Riyals", "Amount in words: 1000"
    RecordR AmountInWordsAr(1001) = "فقط ألف وواحد ريال سعودي لا غير", "المبلغ بالحروف: 1001"
    RecordR AmountInWordsEn(1001) = "Only one thousand one Saudi Riyals", "Amount in words: 1001"
    RecordR AmountInWordsAr(1250.5) = "فقط ألف ومائتان وخمسون ريال سعودي وخمسون هللة لا غير", "المبلغ بالحروف: 1250.5"
    RecordR AmountInWordsEn(1250.5) = "Only one thousand two hundred fifty Saudi Riyals and fifty Halalas", "Amount in words: 1250.5"
    RecordR AmountInWordsAr(2000) = "فقط ألفان ريال سعودي لا غير", "المبلغ بالحروف: 2000"
    RecordR AmountInWordsEn(2000) = "Only two thousand Saudi Riyals", "Amount in words: 2000"
    RecordR AmountInWordsAr(2500) = "فقط ألفان وخمسمائة ريال سعودي لا غير", "المبلغ بالحروف: 2500"
    RecordR AmountInWordsEn(2500) = "Only two thousand five hundred Saudi Riyals", "Amount in words: 2500"
    RecordR AmountInWordsAr(3000) = "فقط ثلاثة آلاف ريال سعودي لا غير", "المبلغ بالحروف: 3000"
    RecordR AmountInWordsEn(3000) = "Only three thousand Saudi Riyals", "Amount in words: 3000"
    RecordR AmountInWordsAr(10000) = "فقط عشرة آلاف ريال سعودي لا غير", "المبلغ بالحروف: 10000"
    RecordR AmountInWordsEn(10000) = "Only ten thousand Saudi Riyals", "Amount in words: 10000"
    RecordR AmountInWordsAr(11000) = "فقط أحد عشر ألف ريال سعودي لا غير", "المبلغ بالحروف: 11000"
    RecordR AmountInWordsEn(11000) = "Only eleven thousand Saudi Riyals", "Amount in words: 11000"
    RecordR AmountInWordsAr(12345.67) = "فقط اثنا عشر ألف وثلاثمائة وخمسة وأربعون ريال سعودي وسبعة وستون هللة لا غير", "المبلغ بالحروف: 12345.67"
    RecordR AmountInWordsEn(12345.67) = "Only twelve thousand three hundred forty-five Saudi Riyals and sixty-seven Halalas", "Amount in words: 12345.67"
    RecordR AmountInWordsAr(100000) = "فقط مائة ألف ريال سعودي لا غير", "المبلغ بالحروف: 100000"
    RecordR AmountInWordsEn(100000) = "Only one hundred thousand Saudi Riyals", "Amount in words: 100000"
    RecordR AmountInWordsAr(101000) = "فقط مائة وواحد ألف ريال سعودي لا غير", "المبلغ بالحروف: 101000"
    RecordR AmountInWordsEn(101000) = "Only one hundred one thousand Saudi Riyals", "Amount in words: 101000"
    RecordR AmountInWordsAr(999999.99) = "فقط تسعمائة وتسعة وتسعون ألف وتسعمائة وتسعة وتسعون ريال سعودي وتسعة وتسعون هللة لا غير", "المبلغ بالحروف: 999999.99"
    RecordR AmountInWordsEn(999999.99) = "Only nine hundred ninety-nine thousand nine hundred ninety-nine Saudi Riyals and ninety-nine Halalas", "Amount in words: 999999.99"
    RecordR AmountInWordsAr(1000000) = "فقط مليون ريال سعودي لا غير", "المبلغ بالحروف: 1000000"
    RecordR AmountInWordsEn(1000000) = "Only one million Saudi Riyals", "Amount in words: 1000000"
    RecordR AmountInWordsAr(2000000) = "فقط مليونان ريال سعودي لا غير", "المبلغ بالحروف: 2000000"
    RecordR AmountInWordsEn(2000000) = "Only two million Saudi Riyals", "Amount in words: 2000000"
    RecordR AmountInWordsAr(3500000) = "فقط ثلاثة ملايين وخمسمائة ألف ريال سعودي لا غير", "المبلغ بالحروف: 3500000"
    RecordR AmountInWordsEn(3500000) = "Only three million five hundred thousand Saudi Riyals", "Amount in words: 3500000"
    RecordR AmountInWordsAr(11000000) = "فقط أحد عشر مليون ريال سعودي لا غير", "المبلغ بالحروف: 11000000"
    RecordR AmountInWordsEn(11000000) = "Only eleven million Saudi Riyals", "Amount in words: 11000000"
    RecordR AmountInWordsAr(123456789.01) = "فقط مائة وثلاثة وعشرون مليون وأربعمائة وستة وخمسون ألف وسبعمائة وتسعة وثمانون ريال سعودي وواحد هللة لا غير", "المبلغ بالحروف: 123456789.01"
    RecordR AmountInWordsEn(123456789.01) = "Only one hundred twenty-three million four hundred fifty-six thousand seven hundred eighty-nine Saudi Riyals and one Halala", "Amount in words: 123456789.01"
    RecordR AmountInWordsAr(0.05) = "فقط خمسة هللة لا غير", "المبلغ بالحروف: 0.05"
    RecordR AmountInWordsEn(0.05) = "Only five Halalas", "Amount in words: 0.05"
    RecordR AmountInWordsAr(0.11) = "فقط أحد عشر هللة لا غير", "المبلغ بالحروف: 0.11"
    RecordR AmountInWordsEn(0.11) = "Only eleven Halalas", "Amount in words: 0.11"
    RecordR AmountInWordsAr(4750) = "فقط أربعة آلاف وسبعمائة وخمسون ريال سعودي لا غير", "المبلغ بالحروف: 4750"
    RecordR AmountInWordsEn(4750) = "Only four thousand seven hundred fifty Saudi Riyals", "Amount in words: 4750"
    RecordR AmountInWordsAr(3175) = "فقط ثلاثة آلاف ومائة وخمسة وسبعون ريال سعودي لا غير", "المبلغ بالحروف: 3175"
    RecordR AmountInWordsEn(3175) = "Only three thousand one hundred seventy-five Saudi Riyals", "Amount in words: 3175"
    TempVars.Add "ReportCriteria", ""
    g_SilentMode = False
    Debug.Print "--- نجح: " & m_passed & " | فشل: " & m_failed
    If m_failed = 0 Then
        TestMsg "جميع اختبارات التقارير ناجحة (" & m_passed & " اختبارًا).", vbInformation + MSG_RTL, "TestReports"
        TestReports = True
    Else
        TestMsg "نجح " & m_passed & " وفشل " & m_failed & ":" & vbCrLf & vbCrLf & Left$(m_report, 900), _
               vbExclamation + MSG_RTL, "TestReports"
    End If
End Function

Private Sub CheckReportOpens(ByVal ReportName As String)
    On Error GoTo EH
    If Not ReportExists(ReportName) Then
        RecordR False, "التقرير غير موجود: " & ReportName & " (شغّل BuildReports)"
        Exit Sub
    End If
    TempVars.Add "ReportCriteria", "TEST"
    DoCmd.OpenReport ReportName, acViewPreview, , , acHidden
    DoCmd.Close acReport, ReportName, acSaveNo
    RecordR True, "التقرير " & ReportName & " يفتح"
    Exit Sub
EH:
    If Err.Number = 2501 Then              ' cancelled by Report_NoData: no data yet, not an error
        RecordR True, "التقرير " & ReportName & " يفتح (لا توجد بيانات بعد)"
    Else
        RecordR False, ReportName & ": خطأ " & Err.Number & " - " & Err.Description
    End If
    On Error Resume Next
    DoCmd.Close acReport, ReportName, acSaveNo
End Sub

Private Sub RecordR(ByVal Passed As Boolean, ByVal Label As String)
    If Passed Then
        m_passed = m_passed + 1
        Debug.Print "[OK] " & Label
    Else
        m_failed = m_failed + 1
        m_report = m_report & "- " & Label & vbCrLf
        Debug.Print "[X] " & Label
    End If
End Sub

'------------------------------------------------------------------------------
' Helpers
'------------------------------------------------------------------------------
Private Sub StartReport(ByVal FinalName As String, ByVal Caption As String, ByVal RecordSource As String, _
                        ByVal ReportWidth As Long, ByVal GroupField As String, ByVal SortFields As String, _
                        ByVal Landscape As Boolean, ByVal PageSetup As Boolean)
    ' GroupField: document reports group on it (header 5 = secHeader, footer 6 = secTotals).
    ' SortFields: "Field1,-Field2" (a leading "-" sorts descending). Reports ignore ORDER BY.
    Dim f As Variant, level As Long, fieldName As String
    If ReportExists(FinalName) Then DoCmd.DeleteObject acReport, FinalName
    Set m_rpt = CreateReport()
    m_tmp = m_rpt.Name
    m_width = ReportWidth
    m_english = UiEnglish() And InStr(ARABIC_REPORTS, "," & FinalName & ",") = 0
    SetRptProp "Orientation", IIf(m_english, 0, 1)  ' right-to-left, or left-to-right in English
    m_rpt.RecordSource = RT(RecordSource)
    m_rpt.Caption = RT(Caption)
    If Len(GroupField) > 0 Then
        CreateGroupLevel m_tmp, GroupField, True, True
        level = 1
    End If
    If Len(SortFields) > 0 Then
        For Each f In Split(SortFields, ",")
            fieldName = CStr(f)
            If Left$(fieldName, 1) = "-" Then fieldName = Mid$(fieldName, 2)
            CreateGroupLevel m_tmp, fieldName, False, False
            If Left$(CStr(f), 1) = "-" Then m_rpt.GroupLevel(level).SortOrder = True
            level = level + 1
        Next
    End If
    m_rpt.Width = ReportWidth
    If Len(GroupField) > 0 Then
        m_rpt.Section(5).Name = "secHeader"
        m_rpt.Section(6).Name = "secTotals"
        m_rpt.Section(6).KeepTogether = True
    End If
    If PageSetup Then SetPage Landscape
    m_rpt.HasModule = True
End Sub

Private Sub SetSection(ByVal SectionIndex As Integer, ByVal SectionHeight As Long)
    EnsureSection SectionIndex
    m_rpt.Section(SectionIndex).Height = SectionHeight
    m_rpt.Section(SectionIndex).Visible = True
End Sub

Private Sub EnsureSection(ByVal SectionIndex As Integer)
    ' Page and report header/footer sections come in pairs and are switched on with RunCommand.
    Dim h As Long, missing As Boolean
    On Error Resume Next
    h = m_rpt.Section(SectionIndex).Height
    missing = (Err.Number <> 0)
    On Error GoTo 0
    If Not missing Then Exit Sub
    DoCmd.SelectObject acReport, m_tmp
    If SectionIndex = acPageHeader Or SectionIndex = acPageFooter Then
        DoCmd.RunCommand acCmdPageHdrFtr
    ElseIf SectionIndex = acHeader Or SectionIndex = acFooter Then
        DoCmd.RunCommand acCmdReportHdrFtr
    End If
End Sub

Private Sub SetPage(ByVal Landscape As Boolean)
    ' A4 with 0.8 cm side margins. Needs a printer driver; without one the layout still works.
    On Error Resume Next
    m_rpt.Printer.PaperSize = 9                     ' A4
    If Landscape Then m_rpt.Printer.Orientation = 2 Else m_rpt.Printer.Orientation = 1
    m_rpt.Printer.LeftMargin = 454
    m_rpt.Printer.RightMargin = 454
    m_rpt.Printer.TopMargin = 567
    m_rpt.Printer.BottomMargin = 567
End Sub

Private Sub HideSection(ByVal SectionIndex As Integer)
    On Error Resume Next                             ' the section may not exist
    m_rpt.Section(SectionIndex).Height = 0
    m_rpt.Section(SectionIndex).Visible = False
End Sub

Private Sub SetSecProp(ByVal SectionIndex As Integer, ByVal PropName As String, ByVal Value As Variant)
    On Error Resume Next
    m_rpt.Section(SectionIndex).Properties(PropName).Value = Value
End Sub

Private Function NewRptCtl(ByVal CtlType As AcControlType, ByVal SectionIndex As Integer, _
                           ByVal CtlName As String, ByVal L As Long, ByVal T As Long, ByVal W As Long, _
                           ByVal H As Long, Optional ByVal ColumnName As String = "") As Access.Control
    Dim x As Long
    If MIRROR_LAYOUT Xor m_english Then x = m_width - L - W Else x = L
    Set NewRptCtl = CreateReportControl(m_tmp, CtlType, SectionIndex, "", ColumnName, x, T, W, H)
    NewRptCtl.Name = CtlName
End Function

Private Function RText(ByVal SectionIndex As Integer, ByVal CtlName As String, ByVal Source As String, _
                       ByVal L As Long, ByVal T As Long, ByVal W As Long, ByVal H As Long, _
                       ByVal FontSize As Integer, ByVal Bold As Boolean, ByVal TextAlign As Integer) As Access.Control
    Dim c As Access.Control
    Source = RT(Source)                              ' an Arabic column name or text in an expression
    If Left$(Source, 1) = "=" Then
        Set c = NewRptCtl(acTextBox, SectionIndex, CtlName, L, T, W, H)
        c.ControlSource = Source
    Else
        Set c = NewRptCtl(acTextBox, SectionIndex, CtlName, L, T, W, H, Source)
    End If
    c.FontName = FONT_NAME
    c.FontSize = FontSize
    c.FontBold = Bold
    c.TextAlign = RAlign(TextAlign)
    c.BorderStyle = 0
    c.BackStyle = 0
    c.ForeColor = 0
    Set RText = c
End Function

Private Function RLabel(ByVal SectionIndex As Integer, ByVal CtlName As String, ByVal Caption As String, _
                        ByVal L As Long, ByVal T As Long, ByVal W As Long, ByVal H As Long, _
                        ByVal FontSize As Integer, ByVal Bold As Boolean, ByVal TextAlign As Integer) As Access.Control
    Dim c As Access.Control
    Set c = NewRptCtl(acLabel, SectionIndex, CtlName, L, T, W, H)
    c.Caption = RT(Caption)
    c.FontName = FONT_NAME
    c.FontSize = FontSize
    c.FontBold = Bold
    c.TextAlign = RAlign(TextAlign)
    c.ForeColor = 0
    Set RLabel = c
End Function

Private Function RLine(ByVal SectionIndex As Integer, ByVal CtlName As String, ByVal T As Long, _
                       ByVal W As Long) As Access.Control
    Set RLine = NewRptCtl(acLine, SectionIndex, CtlName, 0, T, W, 0)
End Function

Private Function RBox(ByVal SectionIndex As Integer, ByVal CtlName As String, ByVal L As Long, _
                      ByVal T As Long, ByVal W As Long, ByVal H As Long) As Access.Control
    Dim c As Access.Control
    Set c = NewRptCtl(acRectangle, SectionIndex, CtlName, L, T, W, H)
    c.BorderStyle = 0
    c.BackStyle = 0
    Set RBox = c
End Function

Private Function RT(ByVal Text As String) As String
    ' Tr (modLang) for the reports built in English
    If m_english Then
        RT = Tr(Text)
    Else
        RT = Text
    End If
End Function

Private Function RAlign(ByVal TextAlign As Integer) As Integer
    RAlign = TextAlign
    If m_english Then RAlign = UiAlign(TextAlign)
End Function

Private Sub SetRptProp(ByVal PropName As String, ByVal Value As Variant)
    On Error Resume Next
    m_rpt.Properties(PropName).Value = Value
End Sub

Private Sub SetCtl(ByVal c As Access.Control, ByVal PropName As String, ByVal Value As Variant)
    On Error Resume Next
    c.Properties(PropName).Value = Value
End Sub

Private Sub FinishReport(ByVal FinalName As String, ByVal Code As String)
    Dim mdl As Access.Module, i As Long, hasExplicit As Boolean
    Set mdl = m_rpt.Module
    For i = 1 To mdl.CountOfDeclarationLines
        If Trim$(mdl.Lines(i, 1)) = "Option Explicit" Then hasExplicit = True
    Next
    If Not hasExplicit Then mdl.InsertLines mdl.CountOfDeclarationLines + 1, "Option Explicit"
    mdl.AddFromString RT(Code)
    DoCmd.Close acReport, m_tmp, acSaveYes
    DoCmd.Rename FinalName, acReport, m_tmp
    m_built = m_built + 1
    Debug.Print "  + " & FinalName
End Sub

Private Sub AbortReport(ByVal FinalName As String, ByVal ErrNumber As Long, ByVal ErrText As String)
    m_failed = m_failed + 1
    m_report = m_report & "- " & FinalName & ": " & ErrNumber & " " & ErrText & vbCrLf
    Debug.Print "[X] " & FinalName & ": " & ErrNumber & " " & ErrText
    On Error Resume Next
    DoCmd.Close acReport, m_tmp, acSaveNo
End Sub

'------------------------------------------------------------------------------
' Generated: one procedure per report
'------------------------------------------------------------------------------
Private Sub BuildReport_rptSalesReceipt()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSalesReceipt", "فاتورة (حراري 80 مم)", "qrySalesDocPrint", 4196, "DocID", "LineNumber", False, False
    SetSection 0, 539
    SetSection 5, 3827
    SetSection 6, 4734
    HideSection 1
    HideSection 2
    HideSection 3
    HideSection 4
    Set c = RText(0, "txtProduct", "=[ProductName] & IIf(IsNull([LineUnit]),"""","" ("" & [LineUnit] & "")"") & IIf(Len(Nz([LineNote],""""))>0,"" - "" & [LineNote],"""")", 0, 0, 4196, 255, 9, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtQtyPrice", "=[Quantity] & "" × "" & Format([LineTotal]/[Quantity],""#,##0.00"")", 113, 266, 2835, 238, 8, False, 0)
    Set c = RText(0, "txtLineTotal", "LineTotal", 2948, 266, 1247, 238, 9, True, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 57, 4196, 340, 12, True, 2)
    Set c = RText(5, "txtStoreNameEn", "=Nz(SettingValue(""StoreNameEn""),"""")", 0, 397, 4196, 255, 9, False, 2)
    Set c = RText(5, "txtStoreVat", "=""الرقم الضريبي: "" & Nz(SettingValue(""VATNumber""),"""")", 0, 652, 4196, 227, 9, True, 2)
    Set c = RText(5, "txtStoreCR", "=""س.ت: "" & Nz(SettingValue(""CRNumber""),""-"") & ""   هاتف: "" & Nz(SettingValue(""Phone""),""-"")", 0, 879, 4196, 227, 8, False, 2)
    Set c = RText(5, "txtStoreAddress", "=Trim(Nz(SettingValue(""City""),"""") & "" "" & Nz(SettingValue(""District""),"""") & "" "" & Nz(SettingValue(""StreetName""),""""))", 0, 1106, 4196, 227, 8, False, 2)
    Set c = RLine(5, "lnHeader1", 1361, 4196)
    Set c = RText(5, "txtTitle", "=DocTitleAr([DocKind],[InvoiceSubType])", 0, 1418, 4196, 312, 12, True, 2)
    Set c = RText(5, "txtTitleEn", "=DocTitleEn([DocKind],[InvoiceSubType])", 0, 1730, 4196, 227, 8, False, 2)
    Set c = RText(5, "txtDocNumber", "=""رقم: "" & [DocNumber]", 0, 1985, 4196, 227, 8, False, 0)
    Set c = RText(5, "txtDocDate", "=""التاريخ: "" & Format([DocDate],""yyyy/mm/dd hh:nn"")", 0, 2212, 4196, 227, 8, False, 0)
    Set c = RText(5, "txtOriginal", "=IIf(Len(Nz([OriginalNumber],""""))>0,""عن الفاتورة: "" & [OriginalNumber],OrderTypeText([OrderType],[TableNo],[OrderName]))", 0, 2439, 4196, 227, 8, False, 0)
    Set c = RText(5, "txtCashier", "=""الكاشير: "" & [EmployeeName]", 0, 2666, 4196, 227, 8, False, 0)
    Set c = RText(5, "txtCustomer", "=IIf([CustomerID]=Nz(SettingValue(""DefaultCustomerID""),1),"""",""العميل: "" & [CustomerName])", 0, 2893, 4196, 227, 8, False, 0)
    Set c = RText(5, "txtCustomerVat", "=IIf(Len(Nz([CustomerVAT],""""))>0,""الرقم الضريبي للعميل: "" & [CustomerVAT],"""")", 0, 3120, 4196, 227, 8, False, 0)
    Set c = RLine(5, "lnHeader2", 3375, 4196)
    Set c = RLabel(5, "lblColItem", "الصنف", 0, 3404, 2211, 255, 8, True, 0)
    Set c = RLabel(5, "lblColQty", "الكمية × السعر", 2211, 3404, 1134, 255, 8, True, 0)
    Set c = RLabel(5, "lblColTotal", "الإجمالي", 3345, 3404, 850, 255, 8, True, 1)
    Set c = RLine(5, "lnHeader3", 3688, 4196)
    Set c = RLine(6, "lnTotals1", 45, 4196)
    Set c = RLabel(6, "lblCapTaxableAmount", "الإجمالي بدون الضريبة", 0, 113, 2608, 255, 9, False, 0)
    Set c = RText(6, "txtTaxableAmount", "TaxableAmount", 2665, 113, 1531, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapDocDiscount", "الخصم", 0, 397, 2608, 255, 9, False, 0)
    Set c = RText(6, "txtDocDiscount", "DocDiscount", 2665, 397, 1531, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtCapDocTax", "=""ضريبة القيمة المضافة "" & Format(Nz(SettingValue(""VATRate""),0.15),""0%"")", 0, 681, 2608, 255, 9, False, 0)
    Set c = RText(6, "txtDocTax", "DocTax", 2665, 681, 1531, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapTotalAmount", "الإجمالي شامل الضريبة", 0, 965, 2608, 255, 11, True, 0)
    Set c = RText(6, "txtTotalAmount", "TotalAmount", 2665, 965, 1531, 255, 11, True, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(6, "lnTotals2", 1277, 4196)
    Set c = RText(6, "txtCapPaid", "=IIf([DocKind]=""RETURN"",""المبلغ المردود"",""المدفوع"")", 0, 1334, 2608, 255, 9, False, 0)
    Set c = RText(6, "txtValPaid", "PaidAmount", 2665, 1334, 1531, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtCapChange", "=IIf([ChangeDue]>0,""الباقي للعميل"","""")", 0, 1589, 2608, 255, 9, False, 0)
    Set c = RText(6, "txtValChange", "=IIf([ChangeDue]>0,Format([ChangeDue],""#,##0.00""),"""")", 2665, 1589, 1531, 255, 9, False, 1)
    Set c = RText(6, "txtCapRemaining", "=IIf([RemainingAmount]<>0,IIf([DocKind]=""RETURN"",""خصم من رصيد العميل"",""المتبقي على الحساب""),"""")", 0, 1844, 2608, 255, 9, False, 0)
    Set c = RText(6, "txtValRemaining", "=IIf([RemainingAmount]<>0,Format([RemainingAmount],""#,##0.00""),"""")", 2665, 1844, 1531, 255, 9, False, 1)
    Set c = RBox(6, "boxQR", 1077, 2184, 2041, 2041)
    Set c = RText(6, "txtDocKind", "DocKind", 0, 2184, 284, 227, 9, False, 0)
    SetCtl c, "Visible", False
    Set c = RText(6, "txtDocID", "DocID", 0, 2439, 284, 227, 9, False, 0)
    SetCtl c, "Visible", False
    Set c = RText(6, "txtFooterNote", "=Nz(SettingValue(""ReceiptFooter""),"""")", 0, 4282, 4196, 255, 9, False, 2)
    m_rpt.Section(6).OnPrint = EP
    s = ""
    s = s & "Private Sub secTotals_Print(Cancel As Integer, PrintCount As Integer)" & vbCrLf
    s = s & "    If Me.HasData = 0 Then Exit Sub   ' no document: the fields have no value (2427)" & vbCrLf
    s = s & "    DrawDocumentQR Me, Me!txtDocKind.Value, Me!txtDocID.Value, Me!boxQR.Left, _" & vbCrLf
    s = s & "                   Me!boxQR.Top, Me!boxQR.Width" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSalesReceipt", s
    Exit Sub
EH:
    AbortReport "rptSalesReceipt", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSalesInvoiceA4()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSalesInvoiceA4", "فاتورة ضريبية (A4)", "qrySalesDocPrint", 10773, "DocID", "LineNumber", False, False
    SetSection 0, 340
    SetSection 5, 3856
    SetSection 6, 4649
    HideSection 1
    HideSection 2
    HideSection 3
    HideSection 4
    Set c = RText(0, "txtCol1", "LineNumber", 0, 28, 454, 284, 8, False, 2)
    Set c = RText(0, "txtCol2", "=[ProductName] & IIf(IsNull([LineUnit]),"""","" ("" & [LineUnit] & "")"") & IIf(Len(Nz([LineNote],""""))>0,"" - "" & [LineNote],"""")", 454, 28, 3515, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "Quantity", 3969, 28, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol4", "UnitPrice", 4876, 28, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "LineDiscount", 6010, 28, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "NetAmount", 6917, 28, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "VATRate", 8051, 28, 680, 284, 8, False, 2)
    SetCtl c, "Format", "0%"
    Set c = RText(0, "txtCol8", "LineTax", 8731, 28, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "LineTotal", 9638, 28, 1135, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 57, 5273, 397, 14, True, 0)
    Set c = RText(5, "txtStoreNameEn", "=Nz(SettingValue(""StoreNameEn""),"""")", 0, 454, 5273, 284, 10, False, 0)
    Set c = RText(5, "txtStoreVat", "=""الرقم الضريبي: "" & Nz(SettingValue(""VATNumber""),"""")", 0, 738, 5273, 284, 10, True, 0)
    Set c = RText(5, "txtStoreCR", "=""السجل التجاري: "" & Nz(SettingValue(""CRNumber""),"""")", 0, 1022, 5273, 284, 9, False, 0)
    Set c = RText(5, "txtStoreAddress", "=Trim(Nz(SettingValue(""BuildingNo""),"""") & "" "" & Nz(SettingValue(""StreetName""),"""") & "" - "" & Nz(SettingValue(""District""),"""") & "" - "" & Nz(SettingValue(""City""),"""") & "" "" & Nz(SettingValue(""PostalCode""),""""))", 0, 1306, 5273, 284, 9, False, 0)
    Set c = RText(5, "txtStorePhone", "=""هاتف: "" & Nz(SettingValue(""Phone""),"""")", 0, 1590, 5273, 284, 9, False, 0)
    Set c = RText(5, "txtTitle", "=DocTitleAr([DocKind],[InvoiceSubType])", 5500, 57, 5273, 454, 16, True, 1)
    Set c = RText(5, "txtTitleEn", "=DocTitleEn([DocKind],[InvoiceSubType])", 5500, 539, 5273, 284, 10, False, 1)
    Set c = RText(5, "txtDocNumber", "=""رقم الفاتورة: "" & [DocNumber]", 5500, 850, 5273, 255, 9, False, 1)
    Set c = RText(5, "txtDocDate", "=""التاريخ: "" & Format([DocDate],""yyyy/mm/dd hh:nn"")", 5500, 1105, 5273, 255, 9, False, 1)
    Set c = RText(5, "txtOriginal", "=IIf(Len(Nz([OriginalNumber],""""))>0,""عن الفاتورة: "" & [OriginalNumber],OrderTypeText([OrderType],[TableNo],[OrderName]))", 5500, 1360, 5273, 255, 9, False, 1)
    Set c = RText(5, "txtPaymentType", "=""طريقة البيع: "" & IIf([PaymentType]=""CREDIT"",""آجل"",""نقدي"")", 5500, 1615, 5273, 255, 9, False, 1)
    Set c = RText(5, "txtCashier", "=""الموظف: "" & [EmployeeName]", 5500, 1870, 5273, 255, 9, False, 1)
    Set c = RBox(5, "boxBuyer", 0, 2183, 10773, 1106)
    SetCtl c, "BorderStyle", 1
    Set c = RLabel(5, "lblBuyer", "بيانات المشتري", 113, 2211, 2268, 255, 9, True, 0)
    Set c = RText(5, "txtBuyerName", "=""الاسم: "" & [CustomerName]", 113, 2467, 5103, 255, 9, False, 0)
    Set c = RText(5, "txtBuyerVat", "=IIf(Len(Nz([CustomerVAT],""""))>0,""الرقم الضريبي: "" & [CustomerVAT],"""")", 5443, 2467, 5216, 255, 9, False, 0)
    Set c = RText(5, "txtBuyerAddress", "=Trim(Nz([CustomerBuilding],"""") & "" "" & Nz([CustomerStreet],"""") & "" "" & Nz([CustomerDistrict],"""") & "" "" & Nz([CustomerCity],"""") & "" "" & Nz([CustomerPostal],""""))", 113, 2750, 10546, 255, 9, False, 0)
    Set c = RBox(5, "boxColumns", 0, 3430, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(5, "lblCol1", "#", 0, 3487, 454, 255, 8, True, 2)
    Set c = RLabel(5, "lblCol2", "الصنف", 454, 3487, 3515, 255, 8, True, 2)
    Set c = RLabel(5, "lblCol3", "الكمية", 3969, 3487, 907, 255, 8, True, 2)
    Set c = RLabel(5, "lblCol4", "سعر الوحدة", 4876, 3487, 1134, 255, 8, True, 2)
    Set c = RLabel(5, "lblCol5", "الخصم", 6010, 3487, 907, 255, 8, True, 2)
    Set c = RLabel(5, "lblCol6", "الصافي", 6917, 3487, 1134, 255, 8, True, 2)
    Set c = RLabel(5, "lblCol7", "نسبة الضريبة", 8051, 3487, 680, 255, 8, True, 2)
    Set c = RLabel(5, "lblCol8", "الضريبة", 8731, 3487, 907, 255, 8, True, 2)
    Set c = RLabel(5, "lblCol9", "الإجمالي", 9638, 3487, 1135, 255, 8, True, 2)
    Set c = RLine(6, "lnTotals1", 45, 10773)
    Set c = RLabel(6, "lblCapDocSubTotal", "الإجمالي قبل الخصم", 6464, 113, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtDocSubTotal", "DocSubTotal", 8959, 113, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapDocDiscount", "الخصم", 6464, 397, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtDocDiscount", "DocDiscount", 8959, 397, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapTaxableAmount", "الإجمالي الخاضع للضريبة", 6464, 681, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtTaxableAmount", "TaxableAmount", 8959, 681, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapDocTax", "ضريبة القيمة المضافة", 6464, 965, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtDocTax", "DocTax", 8959, 965, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapTotalAmount", "الإجمالي شامل الضريبة", 6464, 1249, 2495, 255, 10, True, 0)
    Set c = RText(6, "txtTotalAmount", "TotalAmount", 8959, 1249, 1814, 255, 10, True, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapPaidAmount", "المدفوع / المردود", 6464, 1533, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtPaidAmount", "PaidAmount", 8959, 1533, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapRemainingAmount", "المتبقي", 6464, 1817, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtRemainingAmount", "RemainingAmount", 8959, 1817, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RBox(6, "boxQR", 4366, 2211, 2041, 2041)
    Set c = RText(6, "txtDocKind", "DocKind", 0, 2211, 284, 227, 9, False, 0)
    SetCtl c, "Visible", False
    Set c = RText(6, "txtDocID", "DocID", 0, 2466, 284, 227, 9, False, 0)
    SetCtl c, "Visible", False
    Set c = RText(6, "txtFooterNote", "=Nz(SettingValue(""ReceiptFooter""),"""")", 0, 4309, 10773, 255, 9, False, 2)
    m_rpt.Section(6).OnPrint = EP
    s = ""
    s = s & "Private Sub secTotals_Print(Cancel As Integer, PrintCount As Integer)" & vbCrLf
    s = s & "    If Me.HasData = 0 Then Exit Sub   ' no document: the fields have no value (2427)" & vbCrLf
    s = s & "    DrawDocumentQR Me, Me!txtDocKind.Value, Me!txtDocID.Value, Me!boxQR.Left, _" & vbCrLf
    s = s & "                   Me!boxQR.Top, Me!boxQR.Width" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSalesInvoiceA4", s
    Exit Sub
EH:
    AbortReport "rptSalesInvoiceA4", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptPurchaseDocument()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptPurchaseDocument", "فاتورة / مرتجع مشتريات", "qryPurchaseDocPrint", 10773, "DocID", "LineNumber", False, True
    SetSection 0, 340
    SetSection 5, 3345
    SetSection 6, 2948
    HideSection 1
    HideSection 2
    HideSection 3
    HideSection 4
    Set c = RText(0, "txtCol1", "LineNumber", 0, 23, 454, 284, 8, False, 2)
    Set c = RText(0, "txtCol2", "ProductCode", 454, 23, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductName", 1701, 23, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "=Nz([LineUnit],[UnitName])", 4536, 23, 794, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "Quantity", 5330, 23, 850, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "UnitCost", 6180, 23, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00##"
    Set c = RText(0, "txtCol7", "LineDiscount", 7314, 23, 850, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "LineTax", 8164, 23, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "LineTotal", 9071, 23, 1702, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 57, 5273, 425, 14, True, 0)
    Set c = RText(5, "txtStoreVat", "=""الرقم الضريبي: "" & Nz(SettingValue(""VATNumber""),"""")", 0, 510, 5273, 284, 9, False, 0)
    Set c = RText(5, "txtStorePhone", "=""هاتف: "" & Nz(SettingValue(""Phone""),""-"") & ""   "" & Nz(SettingValue(""City""),"""")", 0, 794, 5273, 284, 9, False, 0)
    Set c = RText(5, "txtTitle", "=IIf([DocKind]=""RETURN"",""مرتجع مشتريات"",""فاتورة مشتريات"")", 5500, 57, 5273, 482, 16, True, 1)
    Set c = RText(5, "txtDocNumber", "=""الرقم: "" & [DocNumber]", 5500, 567, 5273, 255, 9, False, 1)
    Set c = RText(5, "txtDocDate", "=""التاريخ: "" & GDate([DocDate],True)", 5500, 822, 5273, 255, 9, False, 1)
    Set c = RText(5, "txtSupplierRef", "=""رقم فاتورة المورد: "" & Nz([SupplierInvoiceNo],""-"")", 5500, 1077, 5273, 255, 9, False, 1)
    Set c = RText(5, "txtOriginal", "=IIf(Len(Nz([OriginalNumber],""""))>0,""عن فاتورة الشراء: "" & [OriginalNumber],"""")", 5500, 1332, 5273, 255, 9, False, 1)
    Set c = RBox(5, "boxSupplier", 0, 1701, 10773, 1106)
    SetCtl c, "BorderStyle", 1
    Set c = RText(5, "txtSupplier", "=""المورد: "" & [SupplierName]", 113, 1758, 5103, 284, 10, True, 0)
    Set c = RText(5, "txtSupplierVat", "=IIf(Len(Nz([SupplierVAT],""""))>0,""الرقم الضريبي: "" & [SupplierVAT],"""")", 5330, 1758, 5330, 284, 9, False, 0)
    Set c = RText(5, "txtPayment", "=IIf([DocKind]=""RETURN"",IIf([PaymentType]=""CASH"",""استرداد نقدي"",""خصم من رصيد المورد""),IIf([PaymentType]=""CREDIT"",""شراء آجل"",""شراء نقدي""))", 113, 2098, 5103, 284, 9, False, 0)
    Set c = RText(5, "txtEmployee", "=""الموظف: "" & [EmployeeName]", 5330, 2098, 5330, 284, 9, False, 0)
    Set c = RText(5, "txtReason", "=IIf(Len(Nz([Reason],""""))>0,""سبب الإرجاع: "" & [Reason],"""")", 113, 2438, 10546, 284, 9, False, 0)
    Set c = RBox(5, "boxColumns", 0, 2920, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(5, "lblCol1", "#", 0, 2965, 454, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol2", "الكود", 454, 2965, 1247, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol3", "الصنف", 1701, 2965, 2835, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol4", "الوحدة", 4536, 2965, 794, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol5", "الكمية", 5330, 2965, 850, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol6", "تكلفة الوحدة", 6180, 2965, 1134, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol7", "الخصم", 7314, 2965, 850, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol8", "الضريبة", 8164, 2965, 907, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol9", "الإجمالي", 9071, 2965, 1702, 284, 8, True, 2)
    Set c = RLine(6, "lnTotals", 45, 10773)
    Set c = RLabel(6, "lblCapDocSubTotal", "الإجمالي قبل الخصم", 6464, 113, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtDocSubTotal", "DocSubTotal", 8959, 113, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapDocDiscount", "الخصم", 6464, 397, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtDocDiscount", "DocDiscount", 8959, 397, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapTaxableAmount", "الخاضع للضريبة", 6464, 681, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtTaxableAmount", "TaxableAmount", 8959, 681, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapDocTax", "ضريبة القيمة المضافة", 6464, 965, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtDocTax", "DocTax", 8959, 965, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapTotalAmount", "الإجمالي شامل الضريبة", 6464, 1249, 2495, 255, 10, True, 0)
    Set c = RText(6, "txtTotalAmount", "TotalAmount", 8959, 1249, 1814, 255, 10, True, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtCapPaid", "=IIf([DocKind]=""RETURN"",""المسترد نقدًا"",""المدفوع"")", 6464, 1533, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtPaidAmount", "PaidAmount", 8959, 1533, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtCapRemaining", "=IIf([DocKind]=""RETURN"",""خصم من رصيد المورد"",""المتبقي على الحساب"")", 6464, 1817, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtRemainingAmount", "RemainingAmount", 8959, 1817, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtWords", "=AmountInWords([TotalAmount])", 0, 113, 6237, 567, 10, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RLabel(6, "lblSign1", "المستلم: ....................", 0, 2438, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign2", "أمين المخزن: ....................", 3591, 2438, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign3", "المدير: ....................", 7182, 2438, 3591, 312, 10, False, 0)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""المستند غير موجود.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptPurchaseDocument", s
    Exit Sub
EH:
    AbortReport "rptPurchaseDocument", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptQuotation()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptQuotation", "عرض سعر", "qryQuotationPrint", 10773, "QuotationID", "QuotationLineID", False, True
    SetSection 0, 340
    SetSection 5, 2835
    SetSection 6, 3175
    HideSection 1
    HideSection 2
    HideSection 3
    HideSection 4
    Set c = RText(0, "txtCol1", "=1", 0, 23, 454, 284, 8, False, 0)
    SetCtl c, "RunningSum", 1
    Set c = RText(0, "txtCol2", "ProductCode", 454, 23, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductName", 1701, 23, 2948, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "UnitName", 4649, 23, 794, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "Quantity", 5443, 23, 850, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "UnitPrice", 6293, 23, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00##"
    Set c = RText(0, "txtCol7", "NetAmount", 7427, 23, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "LineTax", 8561, 23, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "LineTotal", 9468, 23, 1305, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 57, 5273, 425, 14, True, 0)
    Set c = RText(5, "txtStoreVat", "=""الرقم الضريبي: "" & Nz(SettingValue(""VATNumber""),"""")", 0, 510, 5273, 284, 9, False, 0)
    Set c = RText(5, "txtStorePhone", "=""هاتف: "" & Nz(SettingValue(""Phone""),""-"") & ""   "" & Nz(SettingValue(""City""),"""")", 0, 794, 5273, 284, 9, False, 0)
    Set c = RText(5, "txtTitle", "=""عرض سعر""", 5500, 57, 5273, 482, 16, True, 1)
    Set c = RText(5, "txtDocNumber", "=""الرقم: "" & [QuotationNumber]", 5500, 567, 5273, 255, 9, False, 1)
    Set c = RText(5, "txtDocDate", "=""التاريخ: "" & GDate([QuoteDate])", 5500, 822, 5273, 255, 9, False, 1)
    Set c = RText(5, "txtValidUntil", "=""ساري حتى: "" & GDate([ValidUntil])", 5500, 1077, 5273, 255, 10, True, 1)
    Set c = RBox(5, "boxCustomer", 0, 1474, 10773, 765)
    SetCtl c, "BorderStyle", 1
    Set c = RText(5, "txtCustomer", "=""السادة: "" & [CustomerName]", 113, 1531, 5103, 284, 10, True, 0)
    Set c = RText(5, "txtCustomerVat", "=IIf(Len(Nz([CustomerVAT],""""))>0,""الرقم الضريبي: "" & [CustomerVAT],"""")", 5330, 1531, 5330, 284, 9, False, 0)
    Set c = RText(5, "txtCustomerMobile", "=IIf(Len(Nz([CustomerMobile],""""))>0,""الجوال: "" & [CustomerMobile],"""")", 113, 1871, 5103, 284, 9, False, 0)
    Set c = RText(5, "txtEmployee", "=""أعدّه: "" & [EmployeeName]", 5330, 1871, 5330, 284, 9, False, 0)
    Set c = RBox(5, "boxColumns", 0, 2410, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(5, "lblCol1", "#", 0, 2455, 454, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol2", "الكود", 454, 2455, 1247, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol3", "الصنف", 1701, 2455, 2948, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol4", "الوحدة", 4649, 2455, 794, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol5", "الكمية", 5443, 2455, 850, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol6", "السعر", 6293, 2455, 1134, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol7", "الصافي", 7427, 2455, 1134, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol8", "الضريبة", 8561, 2455, 907, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol9", "الإجمالي", 9468, 2455, 1305, 284, 8, True, 2)
    Set c = RLine(6, "lnTotals", 45, 10773)
    Set c = RLabel(6, "lblCapSubTotal", "الإجمالي بدون الضريبة", 6464, 113, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtSubTotal", "SubTotal", 8959, 113, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapDocTax", "ضريبة القيمة المضافة", 6464, 397, 2495, 255, 9, False, 0)
    Set c = RText(6, "txtDocTax", "DocTax", 8959, 397, 1814, 255, 9, False, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblCapTotalAmount", "الإجمالي شامل الضريبة", 6464, 681, 2495, 255, 10, True, 0)
    Set c = RText(6, "txtTotalAmount", "TotalAmount", 8959, 681, 1814, 255, 10, True, 1)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtWords", "=AmountInWords([TotalAmount])", 0, 113, 6237, 567, 10, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(6, "txtTerms", "=IIf(Len(Nz([Terms],""""))>0,""الشروط: "" & [Terms],"""")", 0, 1077, 10773, 284, 9, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(6, "txtNotes", "=IIf(Len(Nz([Notes],""""))>0,""ملاحظات: "" & [Notes],"""")", 0, 1418, 10773, 284, 9, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(6, "txtValidity", "=""الأسعار سارية حتى "" & GDate([ValidUntil]) & ""، وتخضع لتوفر الكميات عند الطلب.""", 0, 1758, 10773, 284, 9, True, 0)
    Set c = RLabel(6, "lblSign1", "المبيعات: ....................", 0, 2608, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign2", "المدير: ....................", 3591, 2608, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign3", "اعتماد العميل: ....................", 7182, 2608, 3591, 312, 10, False, 0)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""عرض السعر غير موجود أو بلا أصناف.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptQuotation", s
    Exit Sub
EH:
    AbortReport "rptQuotation", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptVoucher()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptVoucher", "سند قبض / سند صرف", "qryVoucherPrint", 10773, "DocID", "LineNumber", False, True
    SetSection 0, 0
    SetSection 5, 3969
    SetSection 6, 907
    HideSection 1
    HideSection 2
    HideSection 3
    HideSection 4
    Set c = RText(5, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 57, 5386, 425, 14, True, 0)
    Set c = RText(5, "txtStoreVat", "=""الرقم الضريبي: "" & Nz(SettingValue(""VATNumber""),"""")", 0, 510, 5386, 284, 9, False, 0)
    Set c = RText(5, "txtStorePhone", "=""هاتف: "" & Nz(SettingValue(""Phone""),""-"") & ""   "" & Nz(SettingValue(""City""),"""")", 0, 794, 5386, 284, 9, False, 0)
    Set c = RText(5, "txtTitle", "=IIf([DocKind]=""RECEIPT"",""سند قبض"",""سند صرف"")", 5386, 57, 5387, 539, 18, True, 1)
    Set c = RText(5, "txtDocNumber", "=""رقم السند: "" & [DocNumber]", 5386, 624, 5387, 284, 10, False, 1)
    Set c = RText(5, "txtDocDate", "=""التاريخ: "" & GDate([DocDate],True)", 5386, 936, 5387, 284, 10, False, 1)
    Set c = RLine(5, "lnTop", 1304, 10773)
    Set c = RText(5, "txtParty", "=IIf([DocKind]=""RECEIPT"",""استلمنا من: "",""صرفنا إلى: "") & [PartyName]", 0, 1474, 10773, 397, 13, True, 0)
    Set c = RBox(5, "boxAmount", 0, 1984, 3402, 680)
    SetCtl c, "BorderStyle", 1
    Set c = RText(5, "txtAmount", "=Format([Amount],""#,##0.00"") & "" "" & CurrencyWord()", 57, 2041, 3289, 567, 18, True, 2)
    Set c = RText(5, "txtWords", "=AmountInWords([Amount])", 3572, 2070, 7201, 567, 11, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(5, "txtMethod", "=""طريقة الدفع: "" & [MethodName]", 0, 2835, 5386, 284, 10, False, 0)
    Set c = RText(5, "txtEmployee", "=""الموظف: "" & [EmployeeName]", 5386, 2835, 5387, 284, 10, False, 0)
    Set c = RText(5, "txtNotes", "=""البيان: "" & Nz([Notes],""-"")", 0, 3175, 10773, 312, 10, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(5, "txtBalance", "=IIf([DocKind]=""RECEIPT"",""الرصيد المتبقي على العميل حاليًا: "",""الرصيد المستحق للمورد حاليًا: "") & Format([PartyBalance],""#,##0.00"")", 0, 3572, 10773, 284, 9, False, 0)
    Set c = RLabel(6, "lblSign1", "المستلم: ....................", 0, 284, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign2", "المحاسب: ....................", 3591, 284, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign3", "المدير: ....................", 7182, 284, 3591, 312, 10, False, 0)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""السند غير موجود.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptVoucher", s
    Exit Sub
EH:
    AbortReport "rptVoucher", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptStockCount()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptStockCount", "ورقة الجرد", "StockCountQuery", 10773, "StockCountID", "ProductName", False, True
    SetSection 0, 340
    SetSection 5, 2041
    SetSection 6, 1474
    HideSection 1
    HideSection 2
    HideSection 3
    HideSection 4
    Set c = RText(0, "txtCol1", "=1", 0, 23, 510, 284, 8, False, 0)
    SetCtl c, "RunningSum", 1
    Set c = RText(0, "txtCol2", "ProductCode", 510, 23, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductName", 1871, 23, 3402, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "SystemQuantity", 5273, 23, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "ActualQuantity", 6520, 23, 1304, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "=IIf(IsNull([ActualQuantity]),Null,[Difference])", 7824, 23, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "=IIf(IsNull([ActualQuantity]),Null,[DifferenceValue])", 8958, 23, 1815, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 57, 5273, 425, 14, True, 0)
    Set c = RText(5, "txtStoreVat", "=""الرقم الضريبي: "" & Nz(SettingValue(""VATNumber""),"""")", 0, 510, 5273, 284, 9, False, 0)
    Set c = RText(5, "txtStorePhone", "=""هاتف: "" & Nz(SettingValue(""Phone""),""-"") & ""   "" & Nz(SettingValue(""City""),"""")", 0, 794, 5273, 284, 9, False, 0)
    Set c = RText(5, "txtTitle", "=""ورقة جرد "" & IIf([Status]=""POSTED"",""(مُرحّل)"",IIf([Status]=""CANCELLED"",""(ملغى)"",""(مفتوح)""))", 5500, 57, 5273, 482, 16, True, 1)
    Set c = RText(5, "txtCountNumber", "=""رقم الجرد: "" & [CountNumber] & ""    التاريخ: "" & GDate([CountDate])", 5500, 567, 5273, 284, 9, False, 1)
    Set c = RText(5, "txtCategory", "=""التصنيف: "" & Nz([CategoryName],""كل المنتجات"") & ""    المخزن: "" & Nz([WarehouseName],""-"")", 5500, 879, 5273, 284, 9, False, 1)
    Set c = RBox(5, "boxColumns", 0, 1644, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(5, "lblCol1", "#", 0, 1689, 510, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol2", "الكود", 510, 1689, 1361, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol3", "الصنف", 1871, 1689, 3402, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol4", "المسجل", 5273, 1689, 1247, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol5", "الفعلي", 6520, 1689, 1304, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol6", "الفرق", 7824, 1689, 1134, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol7", "قيمة الفرق", 8958, 1689, 1815, 284, 8, True, 2)
    Set c = RLine(6, "lnTotals", 45, 10773)
    Set c = RText(6, "txtSummary", "=""تم عدّ "" & Count([ActualQuantity]) & "" من "" & Count(*) & "" صنف    العجز: "" & Format(-Sum(IIf([DifferenceValue]<0,[DifferenceValue],0)),""#,##0.00"") & ""    الزيادة: "" & Format(Sum(IIf([DifferenceValue]>0,[DifferenceValue],0)),""#,##0.00"")", 0, 113, 10773, 312, 10, True, 0)
    Set c = RLabel(6, "lblSign1", "القائم بالجرد: ....................", 0, 850, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign2", "المراجع: ....................", 3591, 850, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign3", "المدير: ....................", 7182, 850, 3591, 312, 10, False, 0)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""جلسة الجرد غير موجودة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptStockCount", s
    Exit Sub
EH:
    AbortReport "rptStockCount", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptBarcodeLabels()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    Application.Run "EnsureLabelTables"
    StartReport "rptBarcodeLabels", "ملصقات الباركود", "SELECT q.LineNo, n.N, p.ProductName, p.ProductCode, p.Barcode, p.SellingPrice FROM tmpLabelQueue AS q, tmpLabelNumbers AS n, Products AS p WHERE p.ProductID = q.ProductID AND n.N <= q.Copies", 2155, "", "LineNo,N", False, False
    SetSection 0, 1418
    HideSection 1
    HideSection 2
    HideSection 3
    HideSection 4
    Set c = RText(0, "txtTop1", "=""المتجر""", 57, 57, 2041, 227, 7, False, 2)
    Set c = RText(0, "txtTop2", "=[ProductName]", 57, 284, 2041, 227, 7, False, 2)
    Set c = RBox(0, "boxBar", 57, 539, 2041, 510)
    SetCtl c, "BorderStyle", 0
    SetCtl c, "BackStyle", 0
    Set c = RText(0, "txtBottom1", "=LabelCode([Barcode],[ProductCode])", 57, 907, 2041, 227, 7, False, 2)
    Set c = RText(0, "txtBottom2", "=LabelPrice([SellingPrice])", 57, 1134, 2041, 227, 7, True, 2)
    Set c = RText(0, "txtCode", "=LabelCode([Barcode],[ProductCode])", 0, 0, 57, 57, 6, False, 0)
    SetCtl c, "Visible", False
    m_rpt.OnNoData = EP
    m_rpt.Section(0).Name = "secLabel"
    m_rpt.Section(0).OnPrint = EP
    m_rpt.OnOpen = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""قائمة الملصقات فارغة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub Report_Open(Cancel As Integer)" & vbCrLf
    s = s & "    LabelReportOpen" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "Private Sub secLabel_Print(Cancel As Integer, PrintCount As Integer)" & vbCrLf
    s = s & "    If Me.HasData = 0 Then Exit Sub" & vbCrLf
    s = s & "    DrawBarcode Me, Nz(Me!txtCode.Value, """"), Me!boxBar.Left, Me!boxBar.Top, Me!boxBar.Width, _" & vbCrLf
    s = s & "                Me!boxBar.Height, LabelBarWidth()" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptBarcodeLabels", s
    Exit Sub
EH:
    AbortReport "rptBarcodeLabels", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptStatistics()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptStatistics", "الإحصائيات والرسوم البيانية", "", 10773, "", "", False, True
    SetSection 3, 1134
    SetSection 4, 397
    SetSection 0, 13381
    HideSection 1
    HideSection 2
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 5500, 57, 5273, 397, 13, True, 3)
    Set c = RLabel(3, "lblTitle", "الإحصائيات والرسوم البيانية", 0, 57, 5273, 425, 16, True, 0)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 539, 10773, 284, 9, False, 2)
    Set c = RLine(3, "lnHeader", 964, 10773)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6237, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6237, 57, 4536, 255, 8, False, 3)
    Set c = RBox(0, "boxCharts", 0, 0, 10773, 13381)
    SetCtl c, "BorderStyle", 0
    SetCtl c, "BackStyle", 0
    m_rpt.Section(0).Name = "secCharts"
    m_rpt.Section(0).OnPrint = EP
    s = ""
    s = s & "Private Sub secCharts_Print(Cancel As Integer, PrintCount As Integer)" & vbCrLf
    s = s & "    DrawStatistics Me, Me!boxCharts.Left, Me!boxCharts.Top, Me!boxCharts.Width, Me!boxCharts.Height" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptStatistics", s
    Exit Sub
EH:
    AbortReport "rptStatistics", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCashVoucher()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCashVoucher", "سند نقدية", "qryCashVoucherPrint", 10773, "DocID", "", False, True
    SetSection 0, 0
    SetSection 5, 4309
    SetSection 6, 907
    HideSection 1
    HideSection 2
    HideSection 3
    HideSection 4
    Set c = RText(5, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 57, 5386, 425, 14, True, 0)
    Set c = RText(5, "txtStoreVat", "=""الرقم الضريبي: "" & Nz(SettingValue(""VATNumber""),"""")", 0, 510, 5386, 284, 9, False, 0)
    Set c = RText(5, "txtStorePhone", "=""هاتف: "" & Nz(SettingValue(""Phone""),""-"") & ""   "" & Nz(SettingValue(""City""),"""")", 0, 794, 5386, 284, 9, False, 0)
    Set c = RText(5, "txtTitle", "VoucherTitle", 5386, 57, 5387, 539, 18, True, 1)
    Set c = RText(5, "txtDocNumber", "=""رقم السند: "" & [VoucherNumber]", 5386, 624, 5387, 284, 10, False, 1)
    Set c = RText(5, "txtDocDate", "=""التاريخ: "" & GDate([VoucherDate],True)", 5386, 936, 5387, 284, 10, False, 1)
    Set c = RLine(5, "lnTop", 1304, 10773)
    Set c = RText(5, "txtParty", "=IIf([VoucherType]=""IN"",""استلمنا من: "",IIf([VoucherType]=""OUT"",""صرفنا إلى: "",""حُوِّل إلى: "")) & IIf([VoucherType]=""TRANSFER"",[ToBoxName],Nz([PartyName],""-""))", 0, 1474, 10773, 397, 13, True, 0)
    Set c = RBox(5, "boxAmount", 0, 1984, 3402, 680)
    SetCtl c, "BorderStyle", 1
    Set c = RText(5, "txtAmount", "=Format([Amount],""#,##0.00"") & "" "" & CurrencyWord()", 57, 2041, 3289, 567, 18, True, 2)
    Set c = RText(5, "txtWords", "=AmountInWords([Amount])", 3572, 2070, 7201, 567, 11, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(5, "txtCategory", "=""البند: "" & [CategoryName] & IIf(IsNull([ExpenseTypeName]),"""","" - "" & [ExpenseTypeName])", 0, 2835, 5386, 284, 10, False, 0)
    Set c = RText(5, "txtBox", "=IIf([VoucherType]=""IN"",""الصندوق: "",""من صندوق: "") & [BoxName]", 5386, 2835, 5387, 284, 10, False, 0)
    Set c = RText(5, "txtNotes", "=""البيان: "" & Nz([Description],""-"")", 0, 3175, 10773, 312, 10, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(5, "txtEmployee", "=""الموظف: "" & [EmployeeName]", 0, 3572, 10773, 284, 9, False, 0)
    Set c = RLabel(6, "lblSign1", "المستلم: ....................", 0, 284, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign2", "أمين الصندوق: ....................", 3591, 284, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign3", "المدير: ....................", 7182, 284, 3591, 312, 10, False, 0)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""السند غير موجود.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCashVoucher", s
    Exit Sub
EH:
    AbortReport "rptCashVoucher", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCashClosing()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCashClosing", "تصفية يومية الكاشير", "qryCashClosingPrint", 10773, "ClosingID", "", False, True
    SetSection 0, 0
    SetSection 5, 7031
    SetSection 6, 907
    HideSection 1
    HideSection 2
    HideSection 3
    HideSection 4
    Set c = RText(5, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 57, 5386, 425, 14, True, 0)
    Set c = RText(5, "txtStoreVat", "=""الرقم الضريبي: "" & Nz(SettingValue(""VATNumber""),"""")", 0, 510, 5386, 284, 9, False, 0)
    Set c = RText(5, "txtStorePhone", "=""هاتف: "" & Nz(SettingValue(""Phone""),""-"") & ""   "" & Nz(SettingValue(""City""),"""")", 0, 794, 5386, 284, 9, False, 0)
    Set c = RText(5, "txtTitle", "=""تصفية يومية الكاشير""", 5386, 57, 5387, 539, 18, True, 1)
    Set c = RText(5, "txtDocNumber", "=""رقم التصفية: "" & [ClosingNumber]", 5386, 624, 5387, 284, 10, False, 1)
    Set c = RText(5, "txtDocDate", "=""التاريخ: "" & GDate([ClosingDate],True)", 5386, 936, 5387, 284, 10, False, 1)
    Set c = RLine(5, "lnTop", 1304, 10773)
    Set c = RText(5, "txtBox", "=""الصندوق: "" & [BoxName] & ""    الكاشير: "" & [EmployeeName]", 0, 1474, 10773, 397, 13, True, 0)
    Set c = RText(5, "txtPeriod", "=""الفترة: "" & IIf(IsNull([PeriodStart]),""من بداية الصندوق"",""من "" & GDate([PeriodStart],True)) & "" إلى "" & GDate([ClosingDate],True)", 0, 1928, 10773, 284, 10, False, 0)
    Set c = RLabel(5, "lblCap1", "رصيد البداية", 1134, 2381, 5386, 340, 11, False, 0)
    Set c = RText(5, "txtVal1", "OpeningBalance", 6577, 2381, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(5, "lblCap2", "المقبوضات (+)", 1134, 2835, 5386, 340, 11, False, 0)
    Set c = RText(5, "txtVal2", "CashIn", 6577, 2835, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(5, "lblCap3", "المدفوعات (-)", 1134, 3289, 5386, 340, 11, False, 0)
    Set c = RText(5, "txtVal3", "CashOut", 6577, 3289, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(5, "lblCap4", "الرصيد الدفتري (المفروض)", 1134, 3743, 5386, 340, 11, True, 0)
    Set c = RText(5, "txtVal4", "ExpectedBalance", 6577, 3743, 3062, 340, 12, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(5, "lblCap5", "النقدية الفعلية بالعدّ", 1134, 4197, 5386, 340, 11, True, 0)
    Set c = RText(5, "txtVal5", "CountedAmount", 6577, 4197, 3062, 340, 12, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtCap6", "=IIf([Difference]<0,""العجز"",IIf([Difference]>0,""الزيادة"",""الفرق""))", 1134, 4651, 5386, 340, 11, True, 0)
    Set c = RText(5, "txtVal6", "=IIf([Difference]<0,-[Difference],[Difference])", 6577, 4651, 3062, 340, 12, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtCap7", "=""المرحَّل إلى: "" & IIf(IsNull([ToBoxName]),[DestinationName],[ToBoxName])", 1134, 5105, 5386, 340, 11, False, 0)
    Set c = RText(5, "txtVal7", "TransferAmount", 6577, 5105, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(5, "lblCap8", "المتبقي في الصندوق (عهدة)", 1134, 5559, 5386, 340, 11, False, 0)
    Set c = RText(5, "txtVal8", "KeptAmount", 6577, 5559, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtNotes", "=""ملاحظات: "" & Nz([Notes],""-"")", 0, 6126, 10773, 312, 10, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RLabel(6, "lblSign1", "الكاشير: ....................", 0, 284, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign2", "المستلم: ....................", 3591, 284, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign3", "المدير: ....................", 7182, 284, 3591, 312, 10, False, 0)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""التصفية غير موجودة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCashClosing", s
    Exit Sub
EH:
    AbortReport "rptCashClosing", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCashDayBook()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCashDayBook", "يومية الصندوق التفصيلية", "CashDayBookQuery", 10773, "DayKey", "SideNo,MoveDate", False, True
    SetSection 3, 822
    SetSection 4, 340
    SetSection 0, 312
    SetSection 5, 1332
    SetSection 6, 1871
    HideSection 1
    HideSection 2
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 312, 10, True, 0)
    Set c = RLabel(3, "lblTitle", "يومية الصندوق", 5386, 0, 5387, 397, 14, True, 1)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 454, 10773, 284, 9, False, 2)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 0, 57, 10773, 255, 8, False, 2)
    Set c = RText(0, "txtCol1", "=Format([MoveDate],""hh:nn"")", 0, 11, 737, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "MoveTypeName", 765, 11, 1928, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "DocNumber", 2721, 11, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "PartyName", 4053, 11, 1928, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "Details", 6009, 11, 2211, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol6", "AmountIn", 8248, 11, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "AmountOut", 9523, 11, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtBoxDay", "=""الصندوق: "" & [BoxName] & ""    اليوم: "" & GDate([CashDay])", 0, 57, 10773, 425, 13, True, 0)
    Set c = RLabel(5, "lblOpening", "رصيد أول اليوم", 0, 539, 2268, 340, 11, True, 0)
    Set c = RText(5, "txtOpening", "DayOpening", 2325, 539, 2041, 340, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RBox(5, "boxColumns", 0, 964, 10773, 340)
    Set c = RLabel(5, "lblCol1", "الوقت", 0, 992, 737, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol2", "الحركة", 765, 992, 1928, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol3", "المستند", 2721, 992, 1304, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol4", "الجهة", 4053, 992, 1928, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol5", "البيان", 6009, 992, 2211, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol6", "مقبوض", 8248, 992, 1247, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol7", "مدفوع", 9523, 992, 1247, 284, 8, True, 2)
    Set c = RLine(6, "lnTotals", 28, 10773)
    Set c = RLabel(6, "lblTotal1", "إجمالي المقبوضات", 0, 85, 2835, 312, 10, False, 0)
    Set c = RText(6, "txtTotal1", "=Sum([AmountIn])", 2892, 85, 2041, 312, 10, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblTotal2", "إجمالي المصروفات", 0, 454, 2835, 312, 10, False, 0)
    Set c = RText(6, "txtTotal2", "=Sum([AmountOut])", 2892, 454, 2041, 312, 10, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblTotal3", "رصيد آخر اليوم", 0, 823, 2835, 312, 10, True, 0)
    Set c = RText(6, "txtTotal3", "=[DayOpening]+Sum([AmountIn])-Sum([AmountOut])", 2892, 823, 2041, 312, 10, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblClosing1", "تصفيات الكاشير", 0, 1220, 1701, 312, 9, False, 0)
    Set c = RText(6, "txtClosing1", "ClosingCount", 1729, 1220, 1644, 312, 9, False, 2)
    Set c = RLabel(6, "lblClosing2", "النقدية بالعدّ", 3572, 1220, 1701, 312, 9, False, 0)
    Set c = RText(6, "txtClosing2", "CountedTotal", 5301, 1220, 1644, 312, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblClosing3", "الفرق", 7144, 1220, 1701, 312, 9, False, 0)
    Set c = RText(6, "txtClosing3", "DifferenceTotal", 8873, 1220, 1644, 312, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    m_rpt.Section(6).ForceNewPage = 2      ' a page per box and day (after the day totals)
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد حركة نقدية للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCashDayBook", s
    Exit Sub
EH:
    AbortReport "rptCashDayBook", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptJournalEntry()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptJournalEntry", "قيد يومية", "qryJournalEntryPrint", 10773, "EntryID", "LineNumber", False, True
    SetSection 0, 340
    SetSection 5, 2495
    SetSection 6, 1474
    HideSection 1
    HideSection 2
    HideSection 3
    HideSection 4
    Set c = RText(0, "txtCol1", "AccountCode", 0, 23, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "AccountName", 1247, 23, 2948, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "LineText", 4195, 23, 3402, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "=IIf([Debit]=0,Null,[Debit])", 7597, 23, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "=IIf([Credit]=0,Null,[Credit])", 9185, 23, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 57, 5386, 425, 14, True, 0)
    Set c = RText(5, "txtStoreVat", "=""الرقم الضريبي: "" & Nz(SettingValue(""VATNumber""),"""")", 0, 510, 5386, 284, 9, False, 0)
    Set c = RText(5, "txtStorePhone", "=""هاتف: "" & Nz(SettingValue(""Phone""),""-"") & ""   "" & Nz(SettingValue(""City""),"""")", 0, 794, 5386, 284, 9, False, 0)
    Set c = RText(5, "txtTitle", "=""قيد يومية""", 5386, 57, 5387, 539, 18, True, 1)
    Set c = RText(5, "txtDocNumber", "=""رقم القيد: "" & [EntryNumber]", 5386, 624, 5387, 284, 10, False, 1)
    Set c = RText(5, "txtDocDate", "=""التاريخ: "" & GDate([EntryDate],True)", 5386, 936, 5387, 284, 10, False, 1)
    Set c = RText(5, "txtSource", "=""العملية: "" & [TypeName] & "" "" & Nz([SourceNumber],"""")", 0, 1304, 10773, 312, 11, True, 0)
    Set c = RText(5, "txtDescription", "=""البيان: "" & Nz([Description],""-"")", 0, 1644, 10773, 284, 9, False, 0)
    Set c = RBox(5, "boxColumns", 0, 2041, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(5, "lblCol1", "الحساب", 0, 2086, 1247, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol2", "اسم الحساب", 1247, 2086, 2948, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol3", "البيان", 4195, 2086, 3402, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol4", "مدين", 7597, 2086, 1588, 284, 8, True, 2)
    Set c = RLabel(5, "lblCol5", "دائن", 9185, 2086, 1588, 284, 8, True, 2)
    Set c = RLine(6, "lnTotals", 45, 10773)
    Set c = RText(6, "txtTotalCaption", "=""الإجمالي""", 0, 113, 7598, 312, 10, True, 0)
    Set c = RText(6, "txtTotalDebit", "=Sum([Debit])", 7598, 113, 1588, 312, 10, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtTotalCredit", "=Sum([Credit])", 9186, 113, 1587, 312, 10, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblSign1", "المحاسب: ....................", 0, 794, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign2", "المراجع: ....................", 3591, 794, 3591, 312, 10, False, 0)
    Set c = RLabel(6, "lblSign3", "المدير: ....................", 7182, 794, 3591, 312, 10, False, 0)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""القيد غير موجود.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptJournalEntry", s
    Exit Sub
EH:
    AbortReport "rptJournalEntry", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptAccountStatement()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptAccountStatement", "كشف حساب", "AccountStatementQuery", 10773, "StatementAccount", "SortKey,LineDate,EntryNo", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 0, 312
    SetSection 5, 454
    SetSection 6, 1134
    HideSection 1
    HideSection 2
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "كشف حساب", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التاريخ", 0, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "القيد", 1134, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "العملية", 2268, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المستند", 3686, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "البيان", 4820, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الحساب", 6294, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "مدين", 7315, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "دائن", 8449, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "الرصيد", 9583, 1292, 1190, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(0, "txtCol1", "=GDate([LineDate])", 0, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "EntryNo", 1134, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "KindName", 2268, 17, 1418, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "DocNo", 3686, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "Details", 4820, 17, 1474, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol6", "SubName", 6294, 17, 1021, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "=IIf([LineDebit]=0,Null,[LineDebit])", 7315, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "=IIf([LineCredit]=0,Null,[LineCredit])", 8449, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "=[LineDebit]-[LineCredit]", 9583, 17, 1190, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    SetCtl c, "RunningSum", 1
    Set c = RText(5, "txtAccount", "=""الحساب: "" & [StatementAccount] & ""  "" & [StatementName]", 0, 68, 10773, 340, 11, True, 0)
    Set c = RLine(6, "lnTotals", 28, 10773)
    Set c = RLabel(6, "lblSum1", "رصيد أول المدة", 0, 85, 2693, 284, 9, True, 2)
    Set c = RText(6, "txtSum1", "=Sum(IIf([SortKey]=0,[LineDebit]-[LineCredit],0))", 0, 397, 2693, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblSum2", "مدين الفترة", 2693, 85, 2693, 284, 9, True, 2)
    Set c = RText(6, "txtSum2", "=Sum(IIf([SortKey]=1,[LineDebit],0))", 2693, 397, 2693, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblSum3", "دائن الفترة", 5386, 85, 2693, 284, 9, True, 2)
    Set c = RText(6, "txtSum3", "=Sum(IIf([SortKey]=1,[LineCredit],0))", 5386, 397, 2693, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblSum4", "الرصيد الختامي", 8079, 85, 2693, 284, 9, True, 2)
    Set c = RText(6, "txtSum4", "=Sum([LineDebit]-[LineCredit])", 8079, 397, 2693, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtNature", "=IIf(Sum([LineDebit]-[LineCredit])>=0,""الرصيد مدين"",""الرصيد دائن"")", 8079, 737, 2694, 284, 9, False, 2)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد قيود للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptAccountStatement", s
    Exit Sub
EH:
    AbortReport "rptAccountStatement", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptGeneralLedger()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptGeneralLedger", "دفتر الأستاذ", "GeneralLedgerQuery", 10773, "AccountKey", "SortKey,LineDate,EntryNo", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 0, 312
    SetSection 5, 454
    SetSection 6, 1134
    HideSection 1
    HideSection 2
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "دفتر الأستاذ", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التاريخ", 0, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "القيد", 1134, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "العملية", 2268, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المستند", 3686, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "البيان", 4820, 1292, 2495, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "مدين", 7315, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "دائن", 8449, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الرصيد", 9583, 1292, 1190, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(0, "txtCol1", "=GDate([LineDate])", 0, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "EntryNo", 1134, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "KindName", 2268, 17, 1418, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "DocNo", 3686, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "Details", 4820, 17, 2495, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol6", "=IIf([LineDebit]=0,Null,[LineDebit])", 7315, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "=IIf([LineCredit]=0,Null,[LineCredit])", 8449, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "=[LineDebit]-[LineCredit]", 9583, 17, 1190, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    SetCtl c, "RunningSum", 1
    Set c = RText(5, "txtAccount", "=[LedgerCode] & ""  "" & [LedgerName]", 0, 68, 10773, 340, 11, True, 0)
    Set c = RLine(6, "lnTotals", 28, 10773)
    Set c = RLabel(6, "lblSum1", "رصيد أول المدة", 0, 85, 2693, 284, 9, True, 2)
    Set c = RText(6, "txtSum1", "=Sum(IIf([SortKey]=0,[LineDebit]-[LineCredit],0))", 0, 397, 2693, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblSum2", "مدين الفترة", 2693, 85, 2693, 284, 9, True, 2)
    Set c = RText(6, "txtSum2", "=Sum(IIf([SortKey]=1,[LineDebit],0))", 2693, 397, 2693, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblSum3", "دائن الفترة", 5386, 85, 2693, 284, 9, True, 2)
    Set c = RText(6, "txtSum3", "=Sum(IIf([SortKey]=1,[LineCredit],0))", 5386, 397, 2693, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(6, "lblSum4", "الرصيد الختامي", 8079, 85, 2693, 284, 9, True, 2)
    Set c = RText(6, "txtSum4", "=Sum([LineDebit]-[LineCredit])", 8079, 397, 2693, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtNature", "=IIf(Sum([LineDebit]-[LineCredit])>=0,""الرصيد مدين"",""الرصيد دائن"")", 8079, 737, 2694, 284, 9, False, 2)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد قيود للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptGeneralLedger", s
    Exit Sub
EH:
    AbortReport "rptGeneralLedger", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptIncomeStatement()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptIncomeStatement", "قائمة الدخل", "IncomeStatementQuery", 10773, "", "Block,AccountKey", False, True
    SetSection 3, 2041
    SetSection 4, 340
    SetSection 0, 340
    HideSection 1
    HideSection 2
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "قائمة الدخل", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 709)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblItem", "البند", 0, 1445, 4649, 284, 9, True, 2)
    Set c = RLabel(3, "lblCurrent", "الفترة الحالية", 4649, 1292, 3062, 284, 9, True, 2)
    Set c = RLabel(3, "lblPrior", "فترة المقارنة", 7711, 1292, 3062, 284, 9, True, 2)
    Set c = RLabel(3, "lblCol1", "الحساب", 4649, 1616, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المجموع", 6180, 1616, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الحساب", 7711, 1616, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المجموع", 9242, 1616, 1531, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(0, "txtItem", "=IIf([RowKind]=""A"",""      "" & [Caption],IIf([RowKind]=""S"",""إجمالي "" & [Caption],[Caption]))", 0, 28, 4649, 284, 9, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol1", "=IIf([RowKind]=""A"",[CurrentValue],Null)", 4649, 28, 1531, 284, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol2", "=IIf([RowKind]=""S"" Or [RowKind]=""T"" Or [RowKind]=""R"",[CurrentValue],Null)", 6180, 28, 1531, 284, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol3", "=IIf([RowKind]=""A"",[PriorValue],Null)", 7711, 28, 1531, 284, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "=IIf([RowKind]=""S"" Or [RowKind]=""T"" Or [RowKind]=""R"",[PriorValue],Null)", 9242, 28, 1531, 284, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد قيود للفترة المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptIncomeStatement", s
    Exit Sub
EH:
    AbortReport "rptIncomeStatement", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptBalanceSheet()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptBalanceSheet", "الميزانية العمومية (قائمة المركز المالي)", "BalanceSheetQuery", 10773, "", "ClassNo,GroupKey,Pos,AccountKey", False, True
    SetSection 3, 2041
    SetSection 4, 340
    SetSection 0, 340
    HideSection 1
    HideSection 2
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "الميزانية العمومية (قائمة المركز المالي)", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 709)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblItem", "البند", 0, 1445, 4649, 284, 9, True, 2)
    Set c = RLabel(3, "lblCurrent", "الفترة الحالية", 4649, 1292, 3062, 284, 9, True, 2)
    Set c = RLabel(3, "lblPrior", "فترة المقارنة", 7711, 1292, 3062, 284, 9, True, 2)
    Set c = RLabel(3, "lblCol1", "الحساب", 4649, 1616, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المجموع", 6180, 1616, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الحساب", 7711, 1616, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المجموع", 9242, 1616, 1531, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(0, "txtItem", "=IIf([RowKind]=""A"",""      "" & [Caption],IIf([RowKind]=""S"",""إجمالي "" & [Caption],[Caption]))", 0, 28, 4649, 284, 9, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol1", "=IIf([RowKind]=""A"",[CurrentValue],Null)", 4649, 28, 1531, 284, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol2", "=IIf([RowKind]=""S"" Or [RowKind]=""T"" Or [RowKind]=""R"",[CurrentValue],Null)", 6180, 28, 1531, 284, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol3", "=IIf([RowKind]=""A"",[PriorValue],Null)", 7711, 28, 1531, 284, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "=IIf([RowKind]=""S"" Or [RowKind]=""T"" Or [RowKind]=""R"",[PriorValue],Null)", 9242, 28, 1531, 284, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد قيود للفترة المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptBalanceSheet", s
    Exit Sub
EH:
    AbortReport "rptBalanceSheet", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptVatReturn()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptVatReturn", "إقرار ضريبة القيمة المضافة", "VatReturnQuery", 10773, "", "BoxNo", False, True
    SetSection 3, 2098
    SetSection 4, 340
    SetSection 2, 1247
    SetSection 0, 397
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "إقرار ضريبة القيمة المضافة", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RText(3, "txtReturn", "=""الإقرار: "" & [ReturnNumber] & ""    الحالة: "" & IIf([Status]=""FILED"",""معتمد في "" & GDate([FiledDate]),""مسودة (غير معتمد)"") & IIf(IsNull([FilingRef]),"""",""    رقم الإقرار لدى الهيئة: "" & [FilingRef])", 0, 1247, 10773, 312, 10, True, 0)
    Set c = RBox(3, "boxColumns", 0, 1644, 10773, 397)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "البند", 0, 1701, 680, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الوصف", 680, 1701, 4651, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المبلغ (بدون الضريبة)", 5331, 1701, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "التعديلات (المرتجعات)", 7145, 1701, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "ضريبة القيمة المضافة", 8959, 1701, 1814, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RLine(2, "lnNet", 57, 10773)
    Set c = RText(2, "txtNet", "=IIf(Sum(IIf([BoxNo]=16,[VAT],0))>=0,""صافي الضريبة المستحقة للسداد: "",""ضريبة مستردة تُرحَّل للإقرار التالي: "") & Format(IIf(Sum(IIf([BoxNo]=16,[VAT],0))>=0,1,-1)*Sum(IIf([BoxNo]=16,[VAT],0)),""#,##0.00"")", 0, 170, 10773, 397, 13, True, 0)
    Set c = RLabel(2, "lblSign1", "المحاسب: ....................", 0, 794, 5386, 312, 10, False, 0)
    Set c = RLabel(2, "lblSign2", "المدير: ....................", 5386, 794, 5386, 312, 10, False, 0)
    Set c = RText(0, "txtCol1", "BoxNo", 0, 45, 680, 312, 9, False, 0)
    Set c = RText(0, "txtCol2", "BoxText", 680, 45, 4651, 312, 9, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "Amount", 5331, 45, 1814, 312, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "Adjust", 7145, 45, 1814, 312, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "VAT", 8959, 45, 1814, 312, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(0, "lnRow", 374, 10773)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""الإقرار غير موجود.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptVatReturn", s
    Exit Sub
EH:
    AbortReport "rptVatReturn", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptVatReturnEG()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptVatReturnEG", "إقرار ضريبة القيمة المضافة (نموذج 10)", "VatReturnQueryEG", 10773, "", "BoxNo", False, True
    SetSection 3, 2098
    SetSection 4, 340
    SetSection 2, 1247
    SetSection 0, 397
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "إقرار ضريبة القيمة المضافة (نموذج 10)", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RText(3, "txtReturn", "=""الإقرار: "" & [ReturnNumber] & ""    الحالة: "" & IIf([Status]=""FILED"",""معتمد في "" & GDate([FiledDate]),""مسودة (غير معتمد)"") & IIf(IsNull([FilingRef]),"""",""    رقم الإقرار لدى المصلحة: "" & [FilingRef])", 0, 1247, 10773, 312, 10, True, 0)
    Set c = RBox(3, "boxColumns", 0, 1644, 10773, 397)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "البند", 0, 1701, 680, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الوصف", 680, 1701, 4651, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المبلغ (بدون الضريبة)", 5331, 1701, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "التعديلات (المرتجعات)", 7145, 1701, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "ضريبة القيمة المضافة", 8959, 1701, 1814, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RLine(2, "lnNet", 57, 10773)
    Set c = RText(2, "txtNet", "=IIf(Sum(IIf([BoxNo]=14,[VAT],0))>=0,""صافي الضريبة المستحقة للسداد: "",""ضريبة مستردة تُرحَّل للإقرار التالي: "") & Format(IIf(Sum(IIf([BoxNo]=14,[VAT],0))>=0,1,-1)*Sum(IIf([BoxNo]=14,[VAT],0)),""#,##0.00"")", 0, 170, 10773, 397, 13, True, 0)
    Set c = RLabel(2, "lblSign1", "المحاسب: ....................", 0, 794, 5386, 312, 10, False, 0)
    Set c = RLabel(2, "lblSign2", "المدير: ....................", 5386, 794, 5386, 312, 10, False, 0)
    Set c = RText(0, "txtCol1", "BoxNo", 0, 45, 680, 312, 9, False, 0)
    Set c = RText(0, "txtCol2", "BoxText", 680, 45, 4651, 312, 9, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "Amount", 5331, 45, 1814, 312, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "Adjust", 7145, 45, 1814, 312, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "VAT", 8959, 45, 1814, 312, 9, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(0, "lnRow", 374, 10773)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""الإقرار غير موجود.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptVatReturnEG", s
    Exit Sub
EH:
    AbortReport "rptVatReturnEG", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptAging()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptAging", "أعمار الديون", "tmpAging", 15536, "PartyID", "PartyName,DueDate,LineNo", True, True
    SetSection 3, 1701
    SetSection 4, 340
    SetSection 2, 567
    SetSection 0, 312
    SetSection 5, 425
    SetSection 6, 454
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أعمار الديون", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المستند", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الرقم", 1361, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التاريخ", 2949, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الاستحقاق", 4083, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "أيام التأخير", 5217, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "غير مستحق", 6124, 1292, 1344, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "1-30 يومًا", 7468, 1292, 1344, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "31-60", 8812, 1292, 1344, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "61-90", 10156, 1292, 1344, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "أكثر من 90", 11500, 1292, 1344, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "رصيد دائن", 12844, 1292, 1344, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol12", "المتبقي", 14188, 1292, 1348, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RLine(2, "lntxtTotal", 23, 15536)
    Set c = RText(2, "txtTotalCaption", "=""الإجمالي""", 0, 85, 6124, 312, 9, True, 0)
    Set c = RText(2, "txtTotal1", "=Sum([NotDue])", 6124, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal2", "=Sum([Days30])", 7468, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal3", "=Sum([Days60])", 8812, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal4", "=Sum([Days90])", 10156, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([Over90])", 11500, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([Credit])", 12844, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([OpenAmount])", 14188, 85, 1348, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol1", "DocTypeName", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "DocNo", 1361, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "=GDate([DocDate])", 2949, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "=GDate([DueDate])", 4083, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "=IIf([DaysLate]>0,[DaysLate],Null)", 5217, 17, 907, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "=IIf([NotDue]=0,Null,[NotDue])", 6124, 17, 1344, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "=IIf([Days30]=0,Null,[Days30])", 7468, 17, 1344, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "=IIf([Days60]=0,Null,[Days60])", 8812, 17, 1344, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "=IIf([Days90]=0,Null,[Days90])", 10156, 17, 1344, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "=IIf([Over90]=0,Null,[Over90])", 11500, 17, 1344, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "=IIf([Credit]=0,Null,[Credit])", 12844, 17, 1344, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol12", "=IIf([OpenAmount]=0,Null,[OpenAmount])", 14188, 17, 1348, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(5, "txtParty", "PartyName", 0, 68, 15536, 312, 11, True, 0)
    Set c = RLine(6, "lntxtSum", 23, 15536)
    Set c = RText(6, "txtSumCaption", "=""إجمالي "" & [PartyName]", 0, 85, 6124, 312, 9, True, 0)
    Set c = RText(6, "txtSum1", "=Sum([NotDue])", 6124, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtSum2", "=Sum([Days30])", 7468, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtSum3", "=Sum([Days60])", 8812, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtSum4", "=Sum([Days90])", 10156, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtSum5", "=Sum([Over90])", 11500, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtSum6", "=Sum([Credit])", 12844, 85, 1344, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(6, "txtSum7", "=Sum([OpenAmount])", 14188, 85, 1348, 312, 9, True, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أرصدة مفتوحة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptAging", s
    Exit Sub
EH:
    AbortReport "rptAging", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptPayroll()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptPayroll", "مسير الرواتب", "PayrollSheetQuery", 15536, "", "EmployeeName", True, True
    SetSection 3, 1701
    SetSection 4, 340
    SetSection 2, 1361
    SetSection 0, 340
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "مسير الرواتب", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الموظف", 0, 1292, 2381, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الأساسي", 2381, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "السكن", 3477, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "بدلات أخرى", 4573, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الإضافي", 5669, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "مكافآت", 6765, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الإجمالي", 7861, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "غياب", 8957, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "سلفة", 10053, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "جزاءات", 11149, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "التأمينات", 12245, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol12", "الضريبة", 13341, 1292, 1096, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol13", "الصافي", 14437, 1292, 1099, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtSum2", "=Sum([Basic])", 2381, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum3", "=Sum([Housing])", 3477, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum4", "=Sum([OtherAllow])", 4573, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum5", "=Sum([Overtime])", 5669, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum6", "=Sum([Additions])", 6765, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum7", "=Sum([Gross])", 7861, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum8", "=Sum([AbsenceDeduction])", 8957, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum9", "=Sum([AdvanceDeduction])", 10053, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum10", "=Sum([OtherDeduction])", 11149, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum11", "=Sum([GosiEmployee])", 12245, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum12", "=Sum([SalaryTax])", 13341, 85, 1096, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum13", "=Sum([NetPay])", 14437, 85, 1099, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtSumCaption", "=""الإجمالي""", 0, 85, 2381, 312, 9, True, 0)
    Set c = RLabel(2, "lblSign1", "أعدّه: ....................", 0, 737, 3591, 312, 10, False, 0)
    Set c = RLabel(2, "lblSign2", "راجعه: ....................", 3591, 737, 3591, 312, 10, False, 0)
    Set c = RLabel(2, "lblSign3", "اعتمده: ....................", 7182, 737, 3591, 312, 10, False, 0)
    Set c = RText(0, "txtCol1", "EmployeeName", 0, 17, 2381, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "Basic", 2381, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol3", "Housing", 3477, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "OtherAllow", 4573, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "Overtime", 5669, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "Additions", 6765, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "Gross", 7861, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "AbsenceDeduction", 8957, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "AdvanceDeduction", 10053, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "OtherDeduction", 11149, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "GosiEmployee", 12245, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol12", "SalaryTax", 13341, 17, 1096, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol13", "NetPay", 14437, 17, 1099, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""المسير بلا أسطر.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptPayroll", s
    Exit Sub
EH:
    AbortReport "rptPayroll", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCommissionRun()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCommissionRun", "مسير عمولات المندوبين", "CommissionSheetQuery", 15536, "", "RepName", True, True
    SetSection 3, 1701
    SetSection 4, 340
    SetSection 2, 1361
    SetSection 0, 340
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "مسير عمولات المندوبين", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المندوب", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "صافي المبيعات", 2835, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التحصيل", 4536, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الأساس", 6237, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "مبلغ الأساس", 7371, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "النسبة", 9072, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "التعديل", 10093, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "العمولة", 11567, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "ملاحظات", 13268, 1292, 2268, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtSum2", "=Sum([NetSales])", 2835, 85, 1701, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum3", "=Sum([Collections])", 4536, 85, 1701, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum7", "=Sum([Adjustment])", 10093, 85, 1474, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtSum8", "=Sum([Commission])", 11567, 85, 1701, 312, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtSumCaption", "=""الإجمالي""", 0, 85, 2835, 312, 9, True, 0)
    Set c = RLabel(2, "lblSign1", "أعدّه: ....................", 0, 737, 3591, 312, 10, False, 0)
    Set c = RLabel(2, "lblSign2", "راجعه: ....................", 3591, 737, 3591, 312, 10, False, 0)
    Set c = RLabel(2, "lblSign3", "اعتمده: ....................", 7182, 737, 3591, 312, 10, False, 0)
    Set c = RText(0, "txtCol1", "RepName", 0, 17, 2835, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "NetSales", 2835, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol3", "Collections", 4536, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "BaseName", 6237, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "BaseAmount", 7371, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "CommissionRate", 9072, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "0.0%"
    Set c = RText(0, "txtCol7", "Adjustment", 10093, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "Commission", 11567, 17, 1701, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "Notes", 13268, 17, 2268, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""المسير بلا أسطر.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCommissionRun", s
    Exit Sub
EH:
    AbortReport "rptCommissionRun", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptDailySales()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptDailySales", "المبيعات اليومية", "DailySalesQuery", 15536, "", "SaleDate", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المبيعات اليومية", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التاريخ", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الفواتير", 1361, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المرتجعات", 2268, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المبيعات بدون ضريبة", 3175, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المرتجعات بدون ضريبة", 4649, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الصافي بدون ضريبة", 6123, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الضريبة", 7597, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الصافي شامل الضريبة", 8844, 1292, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "نقدي", 10375, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "آجل", 11736, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "المحصّل", 13097, 1292, 2439, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal2", "=Sum([InvoiceCount])", 1361, 85, 907, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal3", "=Sum([ReturnCount])", 2268, 85, 907, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal4", "=Sum([SalesExVAT])", 3175, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([ReturnsExVAT])", 4649, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([NetSalesExVAT])", 6123, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([NetVAT])", 7597, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([NetSalesTotal])", 8844, 85, 1531, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([CashSales])", 10375, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal10", "=Sum([CreditSales])", 11736, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal11", "=Sum([CollectedAmount])", 13097, 85, 2439, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 1361, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([SaleDate])", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "InvoiceCount", 1361, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol3", "ReturnCount", 2268, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol4", "SalesExVAT", 3175, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "ReturnsExVAT", 4649, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "NetSalesExVAT", 6123, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "NetVAT", 7597, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "NetSalesTotal", 8844, 17, 1531, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "CashSales", 10375, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "CreditSales", 11736, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "CollectedAmount", 13097, 17, 2439, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptDailySales", s
    Exit Sub
EH:
    AbortReport "rptDailySales", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptMonthlySales()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptMonthlySales", "المبيعات الشهرية", "MonthlySalesQuery", 10773, "", "SalesYear,SalesMonth", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المبيعات الشهرية", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الشهر", 0, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الفواتير", 1134, 1292, 964, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المرتجعات", 2098, 1292, 964, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الصافي بدون ضريبة", 3062, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الضريبة", 4536, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "شامل الضريبة", 5783, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "التكلفة", 7257, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "مجمل الربح", 8731, 1292, 2042, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal2", "=Sum([InvoiceCount])", 1134, 85, 964, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal3", "=Sum([ReturnCount])", 2098, 85, 964, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal4", "=Sum([NetSalesExVAT])", 3062, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([NetVAT])", 4536, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([NetSalesTotal])", 5783, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([CostOfSales])", 7257, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([GrossProfit])", 8731, 85, 2042, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 1134, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=[SalesYear] & ""/"" & Format([SalesMonth],""00"")", 0, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "InvoiceCount", 1134, 17, 964, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol3", "ReturnCount", 2098, 17, 964, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol4", "NetSalesExVAT", 3062, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "NetVAT", 4536, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "NetSalesTotal", 5783, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "CostOfSales", 7257, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "GrossProfit", 8731, 17, 2042, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptMonthlySales", s
    Exit Sub
EH:
    AbortReport "rptMonthlySales", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSalesByPeriod()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSalesByPeriod", "المبيعات حسب فترة", "SalesByPeriodQuery", 15536, "", "DocDate,DocNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المبيعات حسب فترة", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "النوع", 0, 1292, 850, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الرقم", 850, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التاريخ", 2268, 1292, 1644, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "العميل", 3912, 1292, 2381, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الموظف", 6293, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الدفع", 7767, 1292, 794, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "بدون ضريبة", 8561, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الضريبة", 9922, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "الإجمالي", 11113, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "المدفوع", 12531, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "على الحساب", 13949, 1292, 1587, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal7", "=Sum([NetAmount])", 8561, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([VATAmount])", 9922, 85, 1191, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([GrossAmount])", 11113, 85, 1418, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal10", "=Sum([SettledAmount])", 12531, 85, 1418, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal11", "=Sum([OnAccount])", 13949, 85, 1587, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 8561, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=IIf([DocType]=""RETURN"",""مرتجع"",""فاتورة"")", 0, 17, 850, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "DocNumber", 850, 17, 1418, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "=GDate([DocDate],True)", 2268, 17, 1644, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "CustomerName", 3912, 17, 2381, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "EmployeeName", 6293, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "=IIf([PaymentType]=""CREDIT"",""آجل"",""نقدي"")", 7767, 17, 794, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "NetAmount", 8561, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "VATAmount", 9922, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "GrossAmount", 11113, 17, 1418, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "SettledAmount", 12531, 17, 1418, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "OnAccount", 13949, 17, 1587, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSalesByPeriod", s
    Exit Sub
EH:
    AbortReport "rptSalesByPeriod", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSalesByProduct()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSalesByProduct", "المبيعات حسب المنتج", "SalesByProductQuery", 15536, "", "ProductName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المبيعات حسب المنتج", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الكود", 0, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المنتج", 1247, 1292, 3062, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التصنيف", 4309, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المباع", 5783, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المرتجع", 6804, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الصافي", 7825, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "المبيعات بدون ضريبة", 8846, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الضريبة", 10264, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "شامل الضريبة", 11455, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "التكلفة", 12873, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "الربح", 14177, 1292, 1359, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([QtySold])", 5783, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal5", "=Sum([QtyReturned])", 6804, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal6", "=Sum([NetQty])", 7825, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal7", "=Sum([NetSales])", 8846, 85, 1418, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([SalesVAT])", 10264, 85, 1191, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([SalesTotal])", 11455, 85, 1418, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal10", "=Sum([CostOfSales])", 12873, 85, 1304, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal11", "=Sum([GrossProfit])", 14177, 85, 1359, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5783, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ProductCode", 0, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductName", 1247, 17, 3062, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "CategoryName", 4309, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "QtySold", 5783, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "QtyReturned", 6804, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "NetQty", 7825, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "NetSales", 8846, 17, 1418, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "SalesVAT", 10264, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "SalesTotal", 11455, 17, 1418, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "CostOfSales", 12873, 17, 1304, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "GrossProfit", 14177, 17, 1359, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSalesByProduct", s
    Exit Sub
EH:
    AbortReport "rptSalesByProduct", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptBestSelling()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptBestSelling", "أفضل المنتجات مبيعًا", "BestSellingProductsQuery", 15536, "", "-NetQty,-NetSales", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أفضل المنتجات مبيعًا", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الكود", 0, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المنتج", 1247, 1292, 3062, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التصنيف", 4309, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المباع", 5783, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المرتجع", 6804, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الصافي", 7825, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "المبيعات بدون ضريبة", 8846, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الضريبة", 10264, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "شامل الضريبة", 11455, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "التكلفة", 12873, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "الربح", 14177, 1292, 1359, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([QtySold])", 5783, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal5", "=Sum([QtyReturned])", 6804, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal6", "=Sum([NetQty])", 7825, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal7", "=Sum([NetSales])", 8846, 85, 1418, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([SalesVAT])", 10264, 85, 1191, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([SalesTotal])", 11455, 85, 1418, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal10", "=Sum([CostOfSales])", 12873, 85, 1304, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal11", "=Sum([GrossProfit])", 14177, 85, 1359, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5783, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ProductCode", 0, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductName", 1247, 17, 3062, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "CategoryName", 4309, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "QtySold", 5783, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "QtyReturned", 6804, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "NetQty", 7825, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "NetSales", 8846, 17, 1418, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "SalesVAT", 10264, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "SalesTotal", 11455, 17, 1418, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "CostOfSales", 12873, 17, 1304, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "GrossProfit", 14177, 17, 1359, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptBestSelling", s
    Exit Sub
EH:
    AbortReport "rptBestSelling", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptLeastSelling()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptLeastSelling", "أقل المنتجات مبيعًا", "LeastSellingProductsQuery", 10773, "", "NetQtySold,ProductName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أقل المنتجات مبيعًا", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الكود", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المنتج", 1361, 1292, 3629, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التصنيف", 4990, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المخزون الحالي", 6691, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "صافي المباع", 7995, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "صافي المبيعات", 9299, 1292, 1474, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([CurrentQuantity])", 6691, 85, 1304, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal5", "=Sum([NetQtySold])", 7995, 85, 1304, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal6", "=Sum([NetSalesAmount])", 9299, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 6691, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ProductCode", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductName", 1361, 17, 3629, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "CategoryName", 4990, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "CurrentQuantity", 6691, 17, 1304, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "NetQtySold", 7995, 17, 1304, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "NetSalesAmount", 9299, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptLeastSelling", s
    Exit Sub
EH:
    AbortReport "rptLeastSelling", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptPurchases()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptPurchases", "المشتريات", "PurchasesQuery", 15536, "", "DocDate,DocNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المشتريات", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "النوع", 0, 1292, 850, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الرقم", 850, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "فاتورة المورد", 2268, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "التاريخ", 3629, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المورد", 4876, 1292, 2495, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الدفع", 7371, 1292, 794, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "بدون ضريبة", 8165, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الضريبة", 9583, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "الإجمالي", 10830, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "المدفوع", 12304, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "على الحساب", 13778, 1292, 1758, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal7", "=Sum([NetAmount])", 8165, 85, 1418, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([VATAmount])", 9583, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([GrossAmount])", 10830, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal10", "=Sum([SettledAmount])", 12304, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal11", "=Sum([OnAccount])", 13778, 85, 1758, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 8165, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=IIf([DocType]=""RETURN"",""مرتجع"",""فاتورة"")", 0, 17, 850, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "DocNumber", 850, 17, 1418, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "SupplierRef", 2268, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "=GDate([DocDate])", 3629, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "SupplierName", 4876, 17, 2495, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol6", "=IIf([PaymentType]=""CREDIT"",""آجل"",""نقدي"")", 7371, 17, 794, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "NetAmount", 8165, 17, 1418, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "VATAmount", 9583, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "GrossAmount", 10830, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "SettledAmount", 12304, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "OnAccount", 13778, 17, 1758, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptPurchases", s
    Exit Sub
EH:
    AbortReport "rptPurchases", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptStockBalance()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptStockBalance", "المخزون الحالي", "StockBalanceQuery", 15536, "", "CategoryName,ProductName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المخزون الحالي", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الكود", 0, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المنتج", 1304, 1292, 3175, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التصنيف", 4479, 1292, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الوحدة", 6010, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الكمية", 6917, 1292, 1077, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الحد الأدنى", 7994, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "متوسط التكلفة", 9015, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "سعر البيع", 10262, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "القيمة بالتكلفة", 11453, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "القيمة بسعر البيع", 12927, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "الحالة", 14401, 1292, 1135, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([CurrentQuantity])", 6917, 85, 1077, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal9", "=Sum([StockCostValue])", 11453, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal10", "=Sum([StockSalesValue])", 12927, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 6917, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ProductCode", 0, 17, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductName", 1304, 17, 3175, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "CategoryName", 4479, 17, 1531, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "UnitName", 6010, 17, 907, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "CurrentQuantity", 6917, 17, 1077, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "MinimumQuantity", 7994, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "AverageCost", 9015, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "SellingPrice", 10262, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "StockCostValue", 11453, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "StockSalesValue", 12927, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "=IIf([IsLowStock],""منخفض"","""") & IIf([QuantityMismatch]<>0,"" / فرق!"","""")", 14401, 17, 1135, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptStockBalance", s
    Exit Sub
EH:
    AbortReport "rptStockBalance", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptStockByWarehouse()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptStockByWarehouse", "أرصدة الأصناف لكل مخزن", "StockByWarehouseQuery", 15536, "", "WarehouseName,ProductName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أرصدة الأصناف لكل مخزن", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المخزن", 0, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الكود", 1928, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المنتج", 3232, 1292, 3175, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "التصنيف", 6407, 1292, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الكمية في المخزن", 7938, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "متوسط التكلفة", 9299, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "القيمة بالتكلفة", 10546, 1292, 4990, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([StockQty])", 7938, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal7", "=Sum([StockCostValue])", 10546, 85, 4990, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7938, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "WarehouseName", 0, 17, 1928, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductCode", 1928, 17, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductName", 3232, 17, 3175, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "CategoryName", 6407, 17, 1531, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "StockQty", 7938, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "AverageCost", 9299, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "StockCostValue", 10546, 17, 4990, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptStockByWarehouse", s
    Exit Sub
EH:
    AbortReport "rptStockByWarehouse", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptStockValueByWarehouse()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptStockValueByWarehouse", "تقييم المخزون لكل مخزن", "StockValueByWarehouseQuery", 10773, "", "WarehouseID", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "تقييم المخزون لكل مخزن", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المخزن", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "حساب المخزون", 2835, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الأصناف", 4196, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الكمية", 5330, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "القيمة بالتكلفة", 6918, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "القيمة بسعر البيع", 8846, 1292, 1927, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal3", "=Sum([ProductCount])", 4196, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal4", "=Sum([TotalQuantity])", 5330, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal5", "=Sum([StockCostValue])", 6918, 85, 1928, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([StockSalesValue])", 8846, 85, 1927, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 4196, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "WarehouseName", 0, 17, 2835, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "StockAccount", 2835, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductCount", 4196, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol4", "TotalQuantity", 5330, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "StockCostValue", 6918, 17, 1928, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "StockSalesValue", 8846, 17, 1927, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptStockValueByWarehouse", s
    Exit Sub
EH:
    AbortReport "rptStockValueByWarehouse", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptTransfersInTransit()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptTransfersInTransit", "التحويلات بين المخازن بالطريق", "TransfersInTransitQuery", 10773, "", "TransferDate", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "التحويلات بين المخازن بالطريق", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم التحويل", 0, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "تاريخ الإرسال", 1474, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "من مخزن", 2835, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "إلى مخزن", 4763, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "القيمة", 6691, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "أيام بالطريق", 8165, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "ملاحظات", 9299, 1292, 1474, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([TransferValue])", 6691, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 6691, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "TransferNumber", 0, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([TransferDate])", 1474, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "FromName", 2835, 17, 1928, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "ToName", 4763, 17, 1928, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "TransferValue", 6691, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "DaysInTransit", 8165, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol7", "Notes", 9299, 17, 1474, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد تحويلات بالطريق.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptTransfersInTransit", s
    Exit Sub
EH:
    AbortReport "rptTransfersInTransit", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptNotesNotInvoiced()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptNotesNotInvoiced", "أذونات التسليم والاستلام التي لم تُفوتر", "NotesNotInvoicedQuery", 10773, "", "NoteDate,NoteNumber", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أذونات التسليم والاستلام التي لم تُفوتر", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم الإذن", 0, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "النوع", 1474, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التاريخ", 3062, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المخزن", 4309, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "العميل / المورد", 5897, 1292, 2495, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "القيمة بالتكلفة", 8392, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "أيام بلا فاتورة", 9866, 1292, 907, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal6", "=Sum([NoteValue])", 8392, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 8392, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "NoteNumber", 0, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=IIf([NoteType]=""DELIVERY"",""تسليم لعميل"",""استلام من مورد"")", 1474, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "=GDate([NoteDate])", 3062, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "WarehouseName", 4309, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "PartyName", 5897, 17, 2495, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol6", "NoteValue", 8392, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "DaysOpen", 9866, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""كل الأذونات المرحّلة صدرت فواتيرها.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptNotesNotInvoiced", s
    Exit Sub
EH:
    AbortReport "rptNotesNotInvoiced", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptPendingOrders()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptPendingOrders", "طلبيات العملاء المفتوحة: الباقي بلا تسليم", "PendingOrdersQuery", 15536, "", "OrderDate,OrderNumber,ProductName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "طلبيات العملاء المفتوحة: الباقي بلا تسليم", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم الطلبية", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1361, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "موعد التسليم", 2552, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "العميل", 3743, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المخزن", 5671, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الصنف", 6918, 1292, 2155, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "المطلوب", 9073, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "المُسلَّم", 9980, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "الباقي", 10887, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "قيمة الباقي", 11794, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "الحالة", 13098, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol12", "أيام التأخير", 14232, 1292, 1304, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal9", "=Sum([RemainingQty])", 10887, 85, 907, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal10", "=Sum([RemainingValue])", 11794, 85, 1304, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 10887, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "OrderNumber", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([OrderDate])", 1361, 17, 1191, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "=GDate([RequiredDate])", 2552, 17, 1191, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "CustomerName", 3743, 17, 1928, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "WarehouseName", 5671, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "ProductName", 6918, 17, 2155, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol7", "Quantity", 9073, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol8", "DeliveredQty", 9980, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol9", "RemainingQty", 10887, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol10", "RemainingValue", 11794, 17, 1304, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "StatusName", 13098, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol12", "DaysLate", 14232, 17, 1304, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد طلبيات مفتوحة باقٍ منها شيء.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptPendingOrders", s
    Exit Sub
EH:
    AbortReport "rptPendingOrders", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptInstallments()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptInstallments", "الأقساط الباقية: المتأخرة والمستحقة والقادمة", "InstallmentScheduleQuery", 15536, "", "DueDate,InvoiceNumber,InstallmentNo", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "الأقساط الباقية: المتأخرة والمستحقة والقادمة", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الفاتورة", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "العميل", 1361, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الجوال", 3402, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "القسط", 4763, 1292, 680, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "من", 5443, 1292, 680, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الاستحقاق", 6123, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "مبلغ القسط", 7314, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "المسدَّد", 8561, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "الباقي", 9808, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "أيام التأخير", 11055, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "الحالة", 11962, 1292, 3574, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal7", "=Sum([Amount])", 7314, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([PaidPart])", 8561, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([LeftPart])", 9808, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7314, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "InvoiceNumber", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "CustomerName", 1361, 17, 2041, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "Mobile", 3402, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "InstallmentNo", 4763, 17, 680, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol5", "InstallmentCount", 5443, 17, 680, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol6", "=GDate([DueDate])", 6123, 17, 1191, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "Amount", 7314, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "PaidPart", 8561, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "LeftPart", 9808, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "DaysLate", 11055, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol11", "StateName", 11962, 17, 3574, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أقساط باقية.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptInstallments", s
    Exit Sub
EH:
    AbortReport "rptInstallments", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptInstallmentsLate()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptInstallmentsLate", "الأقساط المتأخرة على العملاء", "InstallmentLateQuery", 15536, "", "DueDate,InvoiceNumber,InstallmentNo", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "الأقساط المتأخرة على العملاء", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الفاتورة", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "العميل", 1361, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الجوال", 3402, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "القسط", 4763, 1292, 680, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "من", 5443, 1292, 680, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الاستحقاق", 6123, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "مبلغ القسط", 7314, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "المسدَّد", 8561, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "الباقي", 9808, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "أيام التأخير", 11055, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "الحالة", 11962, 1292, 3574, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal7", "=Sum([Amount])", 7314, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([PaidPart])", 8561, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([LeftPart])", 9808, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7314, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "InvoiceNumber", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "CustomerName", 1361, 17, 2041, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "Mobile", 3402, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "InstallmentNo", 4763, 17, 680, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol5", "InstallmentCount", 5443, 17, 680, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol6", "=GDate([DueDate])", 6123, 17, 1191, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "Amount", 7314, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "PaidPart", 8561, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "LeftPart", 9808, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "DaysLate", 11055, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol11", "StateName", 11962, 17, 3574, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أقساط متأخرة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptInstallmentsLate", s
    Exit Sub
EH:
    AbortReport "rptInstallmentsLate", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptLoyaltyPoints()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptLoyaltyPoints", "أرصدة نقاط الولاء للعملاء", "LoyaltyBalanceQuery", 10773, "", "-Points,CustomerName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أرصدة نقاط الولاء للعملاء", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "العميل", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الجوال", 2835, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المكتسب", 4309, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المستبدل", 5443, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "التعديلات", 6577, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد", 7711, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "قيمة الرصيد", 8845, 1292, 1928, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal3", "=Sum([Earned])", 4309, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal4", "=Sum([Redeemed])", 5443, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal5", "=Sum([Adjusted])", 6577, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal6", "=Sum([Points])", 7711, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal7", "=Sum([PointsValue])", 8845, 85, 1928, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 4309, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "CustomerName", 0, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "Mobile", 2835, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "Earned", 4309, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol4", "Redeemed", 5443, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol5", "Adjusted", 6577, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol6", "Points", 7711, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol7", "PointsValue", 8845, 17, 1928, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد نقاط ولاء.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptLoyaltyPoints", s
    Exit Sub
EH:
    AbortReport "rptLoyaltyPoints", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptGiftCards()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptGiftCards", "بطاقات الهدايا وأرصدتها", "GiftCardQuery", 10773, "", "CardCode", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "بطاقات الهدايا وأرصدتها", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "كود البطاقة", 0, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "صاحب البطاقة", 1474, 1292, 2495, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "تاريخ البيع", 3969, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "قيمة البطاقة", 5216, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المستعمل", 6577, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد الباقي", 7938, 1292, 2835, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([Amount])", 5216, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([SpentAmount])", 6577, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([CardBalance])", 7938, 85, 2835, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5216, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "CardCode", 0, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "HolderName", 1474, 17, 2495, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "=GDate([CreatedAt])", 3969, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "Amount", 5216, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "SpentAmount", 6577, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "CardBalance", 7938, 17, 2835, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بطاقات هدايا.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptGiftCards", s
    Exit Sub
EH:
    AbortReport "rptGiftCards", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSerials()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSerials", "الأرقام التسلسلية وضمانها", "SerialListQuery", 15536, "", "ProductName,SerialNo", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "الأرقام التسلسلية وضمانها", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الصنف", 0, 1292, 2608, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الرقم التسلسلي", 2608, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الحالة", 4649, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "فاتورة البيع", 5783, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "العميل", 7144, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "تاريخ البيع", 9185, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الضمان حتى", 10432, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الضمان", 11679, 1292, 3857, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 15536, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ProductName", 0, 17, 2608, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "SerialNo", 2608, 17, 2041, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "StatusName", 4649, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "SaleNumber", 5783, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "CustomerName", 7144, 17, 2041, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "=GDate([SoldDate])", 9185, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "=GDate([WarrantyUntil])", 10432, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "WarrantyState", 11679, 17, 3857, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أرقام تسلسلية.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSerials", s
    Exit Sub
EH:
    AbortReport "rptSerials", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSerialsMissing()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSerialsMissing", "فواتير بيع لم تُربط قطعها بأرقام تسلسلية", "SerialsMissingQuery", 15536, "", "-InvoiceDate,InvoiceNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "فواتير بيع لم تُربط قطعها بأرقام تسلسلية", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم الفاتورة", 0, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1474, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "العميل", 2721, 1292, 2268, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الصنف", 4989, 1292, 2608, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "القطع", 7597, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "المربوط", 8618, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الناقص", 9639, 1292, 5897, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal7", "=Sum([MissingCount])", 9639, 85, 5897, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 9639, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "InvoiceNumber", 0, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([InvoiceDate])", 1474, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "CustomerName", 2721, 17, 2268, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "ProductName", 4989, 17, 2608, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "Pieces", 7597, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "LinkedCount", 8618, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol7", "MissingCount", 9639, 17, 5897, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""كل قطع الأصناف المتتبعة مربوطة بأرقامها.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSerialsMissing", s
    Exit Sub
EH:
    AbortReport "rptSerialsMissing", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSerialRepairs()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSerialRepairs", "طلبات الصيانة والضمان", "SerialRepairQuery", 15536, "", "-ReceivedDate,RepairNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "طلبات الصيانة والضمان", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم الطلب", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الاستلام", 1361, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الرقم التسلسلي", 2608, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الصنف", 4422, 1292, 2155, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "العميل", 6577, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "العطل", 8391, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الضمان", 10432, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الحالة", 11679, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "التكلفة", 12926, 1292, 2610, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal9", "=Sum([Cost])", 12926, 85, 2610, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 12926, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "RepairNumber", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([ReceivedDate])", 1361, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "SerialNo", 2608, 17, 1814, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "ProductName", 4422, 17, 2155, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "CustomerName", 6577, 17, 1814, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "Problem", 8391, 17, 2041, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "WarrantyText", 10432, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "StatusName", 11679, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol9", "Cost", 12926, 17, 2610, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد طلبات صيانة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSerialRepairs", s
    Exit Sub
EH:
    AbortReport "rptSerialRepairs", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptBatchStock()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptBatchStock", "التشغيلات وأرصدتها وتواريخ انتهائها", "BatchStockQuery", 15536, "", "ProductName,ExpiryDate", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "التشغيلات وأرصدتها وتواريخ انتهائها", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الصنف", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المخزن", 2835, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التشغيلة", 4423, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "تاريخ الانتهاء", 6011, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الأيام الباقية", 7315, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد", 8449, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الحالة", 9583, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "فاتورة الشراء", 10944, 1292, 4592, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal6", "=Sum([Remaining])", 8449, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 8449, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ProductName", 0, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "WarehouseName", 2835, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "BatchNo", 4423, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "=GDate([ExpiryDate])", 6011, 17, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "DaysLeft", 7315, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol6", "Remaining", 8449, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "StateName", 9583, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "PurchaseNumber", 10944, 17, 4592, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد تشغيلات لها رصيد.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptBatchStock", s
    Exit Sub
EH:
    AbortReport "rptBatchStock", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptNearExpiry()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptNearExpiry", "التشغيلات المنتهية وقريبة الانتهاء", "NearExpiryQuery", 15536, "", "ExpiryDate,ProductName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "التشغيلات المنتهية وقريبة الانتهاء", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "تاريخ الانتهاء", 0, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الأيام الباقية", 1304, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الصنف", 2438, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المخزن", 5273, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "التشغيلة", 6861, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد", 8449, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "قيمة الرصيد", 9583, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الحالة", 11057, 1292, 4479, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal6", "=Sum([Remaining])", 8449, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal7", "=Sum([StockValue])", 9583, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 8449, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([ExpiryDate])", 0, 17, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "DaysLeft", 1304, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol3", "ProductName", 2438, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "WarehouseName", 5273, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "BatchNo", 6861, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "Remaining", 8449, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "StockValue", 9583, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "StateName", 11057, 17, 4479, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد تشغيلات منتهية أو قريبة الانتهاء.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptNearExpiry", s
    Exit Sub
EH:
    AbortReport "rptNearExpiry", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptBatchesMissing()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptBatchesMissing", "مبيعات لم تؤخذ من تشغيلة", "BatchesMissingQuery", 15536, "", "-InvoiceDate,InvoiceNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "مبيعات لم تؤخذ من تشغيلة", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم الفاتورة", 0, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1474, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الصنف", 2721, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المخزن", 5556, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "القطع", 7144, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "من التشغيلات", 8165, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الناقص", 9412, 1292, 6124, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal7", "=Sum([MissingQty])", 9412, 85, 6124, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 9412, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "InvoiceNumber", 0, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([InvoiceDate])", 1474, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductName", 2721, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "WarehouseName", 5556, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "Pieces", 7144, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "TakenQty", 8165, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "MissingQty", 9412, 17, 6124, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""كل مبيعات الأصناف المتتبعة أُخذت من تشغيلاتها.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptBatchesMissing", s
    Exit Sub
EH:
    AbortReport "rptBatchesMissing", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptLandedCosts()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptLandedCosts", "تكاليف الاستيراد المرحَّلة", "LandedCostReportQuery", 15536, "", "CostDate,CostNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "تكاليف الاستيراد المرحَّلة", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم المستند", 0, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1474, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "فاتورة الشراء", 2721, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "مورد الخدمة", 4195, 1292, 2495, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "فاتورة المورد", 6690, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "التوزيع", 8164, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "التكاليف", 9185, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الضريبة", 10546, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "الإجمالي", 11680, 1292, 3856, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal7", "=Sum([ChargesAmount])", 9185, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([Tax])", 10546, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([TotalAmount])", 11680, 85, 3856, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 9185, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "CostNumber", 0, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([CostDate])", 1474, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "PurchaseNumber", 2721, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "SupplierName", 4195, 17, 2495, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "SupplierInvoiceNo", 6690, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "MethodName", 8164, 17, 1021, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "ChargesAmount", 9185, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "Tax", 10546, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "TotalAmount", 11680, 17, 3856, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد تكاليف استيراد مرحَّلة في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptLandedCosts", s
    Exit Sub
EH:
    AbortReport "rptLandedCosts", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptLandedCostItems()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptLandedCostItems", "أثر تكاليف الاستيراد على تكلفة الأصناف", "LandedCostItemsQuery", 15536, "", "CostDate,CostNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أثر تكاليف الاستيراد على تكلفة الأصناف", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم المستند", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "فاتورة الشراء", 1361, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الصنف", 2722, 1292, 2608, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "القطع", 5330, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "النصيب", 6237, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "للقطعة", 7484, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "على المخزون", 8505, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "على تكلفة المبيعات", 9752, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "المتوسط قبل", 11113, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "المتوسط بعد", 12247, 1292, 3289, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([Allocated])", 6237, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([StockPart])", 8505, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([CostPart])", 9752, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 6237, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "CostNumber", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "PurchaseNumber", 1361, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductName", 2722, 17, 2608, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "Pieces", 5330, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "Allocated", 6237, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "PerPiece", 7484, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "StockPart", 8505, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "CostPart", 9752, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "AvgBefore", 11113, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "AvgAfter", 12247, 17, 3289, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد تكاليف استيراد مرحَّلة في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptLandedCostItems", s
    Exit Sub
EH:
    AbortReport "rptLandedCostItems", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptAssemblyOrders()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptAssemblyOrders", "أوامر التجميع المرحَّلة وتكلفتها", "AssemblyReportQuery", 15536, "", "AssemblyDate,AssemblyNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أوامر التجميع المرحَّلة وتكلفتها", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم الأمر", 0, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1474, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الصنف المجمَّع", 2721, 1292, 3175, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المخزن", 5896, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الكمية", 7710, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "تكلفة المكونات", 8844, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "تكلفة القطعة", 10432, 1292, 5104, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([Quantity])", 7710, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal6", "=Sum([ComponentsCost])", 8844, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7710, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "AssemblyNumber", 0, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([AssemblyDate])", 1474, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductName", 2721, 17, 3175, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "WarehouseName", 5896, 17, 1814, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "Quantity", 7710, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "ComponentsCost", 8844, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "UnitCost", 10432, 17, 5104, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أوامر تجميع مرحَّلة في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptAssemblyOrders", s
    Exit Sub
EH:
    AbortReport "rptAssemblyOrders", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptProductComponents()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptProductComponents", "مكونات الأصناف وتكلفتها التقديرية", "ProductComponentQuery", 15536, "", "ProductName,ComponentLineID", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "مكونات الأصناف وتكلفتها التقديرية", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الصنف المجمَّع", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "كود المكوّن", 2835, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المكوّن", 4196, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الوحدة", 7031, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الكمية لقطعة", 8052, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "متوسط التكلفة", 9186, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "التكلفة التقديرية", 10433, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "رصيد المكوّن", 11794, 1292, 3742, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal7", "=Sum([EstCost])", 10433, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 10433, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ProductName", 0, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "ComponentCode", 2835, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ComponentName", 4196, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "UnitName", 7031, 17, 1021, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "Quantity", 8052, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "AverageCost", 9186, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "EstCost", 10433, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "ComponentStock", 11794, 17, 3742, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لم تُعرَّف مكونات لأي صنف.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptProductComponents", s
    Exit Sub
EH:
    AbortReport "rptProductComponents", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptHrExpiring()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptHrExpiring", "الوثائق والعقود المنتهية وقريبة الانتهاء", "HrExpiringQuery", 15536, "", "DueDate,EmployeeName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "الوثائق والعقود المنتهية وقريبة الانتهاء", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الموظف", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "البند", 2835, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "النوع", 4536, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الرقم", 6464, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "تاريخ الانتهاء", 8392, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الأيام الباقية", 9866, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الحالة", 11113, 1292, 4423, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 15536, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "EmployeeName", 0, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "KindName", 2835, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ItemName", 4536, 17, 1928, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "ItemNumber", 6464, 17, 1928, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "=GDate([DueDate])", 8392, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "DaysLeft", 9866, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol7", "DueState", 11113, 17, 4423, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد وثائق ولا عقود منتهية أو قريبة الانتهاء.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptHrExpiring", s
    Exit Sub
EH:
    AbortReport "rptHrExpiring", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptAttendanceSummary()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptAttendanceSummary", "ملخص الحضور والانصراف لكل موظف", "AttendanceSummaryQuery", 15536, "", "EmployeeName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "ملخص الحضور والانصراف لكل موظف", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الموظف", 0, 1292, 3175, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "أيام الحضور", 3175, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "أيام الغياب", 4422, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "أيام الإجازة", 5669, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "دقائق التأخير", 6916, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "دقائق الانصراف المبكر", 8277, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "دقائق العمل الإضافي", 9865, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "ساعات العمل", 11453, 1292, 4083, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal2", "=Sum([DaysPresent])", 3175, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal3", "=Sum([DaysAbsent])", 4422, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal4", "=Sum([DaysLeave])", 5669, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal5", "=Sum([TotalLate])", 6916, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal6", "=Sum([TotalEarly])", 8277, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal7", "=Sum([TotalOvertime])", 9865, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal8", "=Sum([WorkedHours])", 11453, 85, 4083, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 3175, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "EmployeeName", 0, 17, 3175, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "DaysPresent", 3175, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol3", "DaysAbsent", 4422, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol4", "DaysLeave", 5669, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol5", "TotalLate", 6916, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol6", "TotalEarly", 8277, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol7", "TotalOvertime", 9865, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol8", "WorkedHours", 11453, 17, 4083, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا يوجد حضور مسجل في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptAttendanceSummary", s
    Exit Sub
EH:
    AbortReport "rptAttendanceSummary", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptApprovalRequests()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptApprovalRequests", "طلبات الاعتماد وقراراتها", "ApprovalReportQuery", 15536, "", "RequestedAt,RequestNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "طلبات الاعتماد وقراراتها", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم الطلب", 0, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الوقت", 1474, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "النوع", 2835, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المستند", 4082, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المبلغ", 5556, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "صاحب الطلب", 7030, 1292, 2268, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الحالة", 9298, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "ينتظر دور", 10432, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "استُعمل في", 12020, 1292, 3516, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([Amount])", 5556, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5556, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "RequestNumber", 0, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([RequestedAt])", 1474, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "DocTypeName", 2835, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "DocNumber", 4082, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "Amount", 5556, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "RequesterName", 7030, 17, 2268, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol7", "StatusName", 9298, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "WaitingRoleName", 10432, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol9", "UsedDocNumber", 12020, 17, 3516, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد طلبات اعتماد في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptApprovalRequests", s
    Exit Sub
EH:
    AbortReport "rptApprovalRequests", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptAttachments()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptAttachments", "المرفقات المضافة على المستندات", "AttachmentReportQuery", 15536, "", "CreatedAt,AttachmentID", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المرفقات المضافة على المستندات", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الوقت", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "النوع", 1361, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المستند", 2722, 1292, 2268, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "اسم الملف", 4990, 1292, 3175, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الحجم (كيلوبايت)", 8165, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الوصف", 9639, 1292, 2608, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "أضافه", 12247, 1292, 3289, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([SizeKB])", 8165, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 8165, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([CreatedAt])", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "DocTypeName", 1361, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "DocLabel", 2722, 17, 2268, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "FileName", 4990, 17, 3175, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "SizeKB", 8165, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "Description", 9639, 17, 2608, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "CreatorName", 12247, 17, 3289, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد مرفقات مضافة في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptAttachments", s
    Exit Sub
EH:
    AbortReport "rptAttachments", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptMessages()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptMessages", "رسائل العملاء SMS وواتساب وحالتها", "MessageReportQuery", 15536, "", "CreatedAt,MessageID", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "رسائل العملاء SMS وواتساب وحالتها", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الوقت", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "النوع", 1361, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "القناة", 2835, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "العميل", 3969, 1292, 2495, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الجوال", 6464, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "المستند", 8165, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الحالة", 9639, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "المحاولات", 11113, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "أضافها", 12134, 1292, 3402, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal8", "=Sum([Attempts])", 11113, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 11113, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([CreatedAt])", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "KindName", 1361, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ChannelName", 2835, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "CustomerName", 3969, 17, 2495, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "Phone", 6464, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "DocNumber", 8165, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "StatusName", 9639, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "Attempts", 11113, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol9", "CreatorName", 12134, 17, 3402, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد رسائل مضافة في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptMessages", s
    Exit Sub
EH:
    AbortReport "rptMessages", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptVariantStock()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptVariantStock", "أرصدة المقاسات والألوان", "VariantStockQuery", 10773, "", "ModelName,VariantSize,VariantColor", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أرصدة المقاسات والألوان", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الموديل", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المقاس", 2835, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "اللون", 4082, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الكود", 5556, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الرصيد", 7144, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "سعر البيع", 8391, 1292, 2382, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([CurrentQuantity])", 7144, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7144, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ModelName", 0, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "VariantSize", 2835, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "VariantColor", 4082, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "ProductCode", 5556, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "CurrentQuantity", 7144, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "SellingPrice", 8391, 17, 2382, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أصناف بمقاسات وألوان.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptVariantStock", s
    Exit Sub
EH:
    AbortReport "rptVariantStock", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptReservedStock()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptReservedStock", "الأصناف المحجوزة للطلبيات والمتاح للبيع", "ReservedStockQuery", 10773, "", "WarehouseName,ProductName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "الأصناف المحجوزة للطلبيات والمتاح للبيع", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المخزن", 0, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الكود", 1701, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الصنف", 3062, 1292, 3175, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الرصيد", 6237, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المحجوز للطلبيات", 7371, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "المتاح للبيع", 8732, 1292, 2041, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([OnHandQty])", 6237, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal5", "=Sum([ReservedQty])", 7371, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal6", "=Sum([FreeQty])", 8732, 85, 2041, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 6237, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "WarehouseName", 0, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductCode", 1701, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductName", 3062, 17, 3175, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "OnHandQty", 6237, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "ReservedQty", 7371, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "FreeQty", 8732, 17, 2041, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد كميات محجوزة لطلبيات.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptReservedStock", s
    Exit Sub
EH:
    AbortReport "rptReservedStock", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptRepDays()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptRepDays", "تسوية أيام المندوبين: البضاعة والنقدية", "RepDaySummaryQuery", 15536, "", "DayDate,DayNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "تسوية أيام المندوبين: البضاعة والنقدية", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم اليوم", 0, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1247, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المندوب", 2381, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المحمَّل", 4082, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المبيعات", 5273, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "التحصيل", 6520, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "المرتجعات", 7654, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "المفرَّغ", 8788, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "فرق جرد السيارة", 9922, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "النقدية الفعلية", 11113, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "فرق النقدية", 12304, 1292, 1077, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol12", "الحالة", 13381, 1292, 2155, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([LoadedValue])", 4082, 85, 1191, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([SalesTotal])", 5273, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([Collections])", 6520, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([ReturnsTotal])", 7654, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([UnloadedValue])", 8788, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([CountDiffValue])", 9922, 85, 1191, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal10", "=Sum([CashCounted])", 11113, 85, 1191, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal11", "=Sum([CashDifference])", 12304, 85, 1077, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 4082, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "DayNumber", 0, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([DayDate])", 1247, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "RepName", 2381, 17, 1701, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "LoadedValue", 4082, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "SalesTotal", 5273, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "Collections", 6520, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "ReturnsTotal", 7654, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "UnloadedValue", 8788, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "CountDiffValue", 9922, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "CashCounted", 11113, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "CashDifference", 12304, 17, 1077, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol12", "StatusName", 13381, 17, 2155, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أيام مندوبين في هذه الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptRepDays", s
    Exit Sub
EH:
    AbortReport "rptRepDays", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptRouteExecution()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptRouteExecution", "تنفيذ خط السير: الزيارات المخططة والمنفذة ونتائجها", "RouteExecutionQuery", 15536, "", "VisitDate,RepName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "تنفيذ خط السير: الزيارات المخططة والمنفذة ونتائجها", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التاريخ", 0, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المندوب", 1247, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الزيارات", 3288, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المخططة", 4195, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المنفذة", 5102, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "لم تتم", 6009, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "طلبية", 6916, 1292, 794, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "بيع", 7710, 1292, 794, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "تحصيل", 8504, 1292, 794, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "بلا نتيجة", 9298, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "مغلق", 10205, 1292, 794, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol12", "نسبة التنفيذ", 10999, 1292, 4537, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal3", "=Sum([VisitCount])", 3288, 85, 907, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal4", "=Sum([PlannedCount])", 4195, 85, 907, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal5", "=Sum([DoneCount])", 5102, 85, 907, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal6", "=Sum([MissedCount])", 6009, 85, 907, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal7", "=Sum([OrderCount])", 6916, 85, 794, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal8", "=Sum([SaleCount])", 7710, 85, 794, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal9", "=Sum([PaymentCount])", 8504, 85, 794, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal10", "=Sum([NoSaleCount])", 9298, 85, 907, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal11", "=Sum([ClosedCount])", 10205, 85, 794, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 3288, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([VisitDate])", 0, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "RepName", 1247, 17, 2041, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "VisitCount", 3288, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol4", "PlannedCount", 4195, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol5", "DoneCount", 5102, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol6", "MissedCount", 6009, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol7", "OrderCount", 6916, 17, 794, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol8", "SaleCount", 7710, 17, 794, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol9", "PaymentCount", 8504, 17, 794, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol10", "NoSaleCount", 9298, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol11", "ClosedCount", 10205, 17, 794, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol12", "DoneRate", 10999, 17, 4537, 284, 8, False, 2)
    SetCtl c, "Format", "0.0%"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد زيارات في هذه الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptRouteExecution", s
    Exit Sub
EH:
    AbortReport "rptRouteExecution", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptRepVisits()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptRepVisits", "زيارات المندوبين بالتفصيل", "RepVisitListQuery", 15536, "", "VisitDate,RepName,StopOrder", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "زيارات المندوبين بالتفصيل", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التاريخ", 0, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المندوب", 1247, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الترتيب", 3061, 1292, 737, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "العميل", 3798, 1292, 2495, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الخطة", 6293, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "النتيجة", 7540, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "وقت التسجيل", 8787, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "ملاحظات", 10601, 1292, 4935, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 15536, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([VisitDate])", 0, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "RepName", 1247, 17, 1814, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "StopOrder", 3061, 17, 737, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol4", "CustomerName", 3798, 17, 2495, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "PlanName", 6293, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "ResultName", 7540, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "=GDate([VisitedAt],True)", 8787, 17, 1814, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "Notes", 10601, 17, 4935, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد زيارات في هذه الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptRepVisits", s
    Exit Sub
EH:
    AbortReport "rptRepVisits", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptRepVanStock()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptRepVanStock", "رصيد سيارات المندوبين", "RepVanStockQuery", 15536, "", "RepName,ProductName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "رصيد سيارات المندوبين", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المندوب", 0, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "السيارة", 1814, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الكود", 3402, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الصنف", 4649, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الكمية", 7484, 1292, 1077, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "التكلفة", 8561, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "القيمة", 9695, 1292, 5841, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([StockQty])", 7484, 85, 1077, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal7", "=Sum([StockCostValue])", 9695, 85, 5841, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7484, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "RepName", 0, 17, 1814, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "WarehouseName", 1814, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductCode", 3402, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "ProductName", 4649, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "StockQty", 7484, 17, 1077, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "AverageCost", 8561, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "StockCostValue", 9695, 17, 5841, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بضاعة في سيارات المندوبين.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptRepVanStock", s
    Exit Sub
EH:
    AbortReport "rptRepVanStock", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptPurchaseSuggest()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptPurchaseSuggest", "اقتراح الشراء: الأصناف التي وصلت لحد إعادة الطلب", "PurchaseSuggestQuery", 15536, "", "SupplierName,ProductName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "اقتراح الشراء: الأصناف التي وصلت لحد إعادة الطلب", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المورد", 0, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الكود", 1814, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الصنف", 3061, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الرصيد", 5896, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "تحت الطلب", 6917, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "حد الطلب", 7938, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "المقترح", 8959, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "آخر سعر شراء", 9980, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "القيمة التقريبية", 11171, 1292, 4365, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal9", "=Sum([SuggestValue])", 11171, 85, 4365, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 11171, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "SupplierName", 0, 17, 1814, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductCode", 1814, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductName", 3061, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "CurrentQuantity", 5896, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "OnOrderQty", 6917, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "MinimumQuantity", 7938, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "SuggestQty", 8959, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol8", "PurchasePrice", 9980, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "SuggestValue", 11171, 17, 4365, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أصناف وصلت لحد إعادة الطلب.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptPurchaseSuggest", s
    Exit Sub
EH:
    AbortReport "rptPurchaseSuggest", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptPendingPurchaseOrders()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptPendingPurchaseOrders", "أوامر الشراء المفتوحة: الباقي بلا استلام", "PendingPurchaseOrdersQuery", 15536, "", "OrderDate,OrderNumber,ProductName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أوامر الشراء المفتوحة: الباقي بلا استلام", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم الأمر", 0, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1304, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "موعد الاستلام", 2438, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المورد", 3629, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المخزن", 5557, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الصنف", 6804, 1292, 2155, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "المطلوب", 8959, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "المستلم", 9866, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "الباقي", 10773, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "قيمة الباقي", 11680, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "الحالة", 12984, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol12", "أيام التأخير", 14118, 1292, 1418, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal9", "=Sum([RemainingQty])", 10773, 85, 907, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal10", "=Sum([RemainingValue])", 11680, 85, 1304, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 10773, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "OrderNumber", 0, 17, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([OrderDate])", 1304, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "=GDate([ExpectedDate])", 2438, 17, 1191, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "SupplierName", 3629, 17, 1928, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "WarehouseName", 5557, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "ProductName", 6804, 17, 2155, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol7", "Quantity", 8959, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol8", "ReceivedQty", 9866, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol9", "RemainingQty", 10773, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol10", "RemainingValue", 11680, 17, 1304, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "StatusName", 12984, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol12", "DaysLate", 14118, 17, 1418, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أوامر شراء مفتوحة باقٍ منها شيء.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptPendingPurchaseOrders", s
    Exit Sub
EH:
    AbortReport "rptPendingPurchaseOrders", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptQuotations()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptQuotations", "عروض الأسعار للعملاء: الصادرة والمنتهية والمحوّلة", "QuotationListQuery", 15536, "", "QuoteDate,QuotationNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "عروض الأسعار للعملاء: الصادرة والمنتهية والمحوّلة", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم العرض", 0, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1474, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "ساري حتى", 2778, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "العميل", 4082, 1292, 3402, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الإجمالي شامل الضريبة", 7484, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الحالة", 9298, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "تحوّل إلى", 11226, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "محوّل", 12814, 1292, 2722, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([TotalAmount])", 7484, 85, 1814, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([IsConverted])", 12814, 85, 2722, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7484, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "QuotationNumber", 0, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([QuoteDate])", 1474, 17, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "=GDate([ValidUntil])", 2778, 17, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "CustomerName", 4082, 17, 3402, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "TotalAmount", 7484, 17, 1814, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "StatusName", 9298, 17, 1928, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "ConvertedNumber", 11226, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "IsConverted", 12814, 17, 2722, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد عروض أسعار في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptQuotations", s
    Exit Sub
EH:
    AbortReport "rptQuotations", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptPriceLists()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptPriceLists", "قوائم الأسعار: أسعار الأصناف في كل قائمة", "PriceListQuery", 15536, "", "ListName,ProductName,ValidFrom", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "قوائم الأسعار: أسعار الأصناف في كل قائمة", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "القائمة", 0, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الكود", 1701, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الصنف", 2948, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الوحدة", 5783, 1292, 1077, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "سعر القائمة", 6860, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "السعر المعتاد", 8051, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "ساري من", 9242, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "ساري حتى", 10433, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "الحالة", 11624, 1292, 3912, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 15536, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ListName", 0, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductCode", 1701, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ProductName", 2948, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "PriceUnit", 5783, 17, 1077, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "UnitPrice", 6860, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "UsualPrice", 8051, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "=GDate([ValidFrom])", 9242, 17, 1191, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "=GDate([ValidTo])", 10433, 17, 1191, 284, 8, False, 0)
    Set c = RText(0, "txtCol9", "StatusName", 11624, 17, 3912, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أسعار في قوائم الأسعار النشطة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptPriceLists", s
    Exit Sub
EH:
    AbortReport "rptPriceLists", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptStockCountDiff()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptStockCountDiff", "فروقات الجرد المرحّلة لكل مخزن", "StockCountDiffQuery", 15536, "", "CountDate,CountNumber,ProductName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "فروقات الجرد المرحّلة لكل مخزن", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم الجرد", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1361, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المخزن", 2608, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الكود", 4309, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الصنف", 5613, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "العجز", 8448, 1292, 1077, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الزيادة", 9525, 1292, 1077, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "التكلفة", 10602, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "قيمة الفرق", 11793, 1292, 3743, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal6", "=Sum([ShortQty])", 8448, 85, 1077, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal7", "=Sum([ExtraQty])", 9525, 85, 1077, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal9", "=Sum([DiffValue])", 11793, 85, 3743, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 8448, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "CountNumber", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([CountDate])", 1361, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "WarehouseName", 2608, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "ProductCode", 4309, 17, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "ProductName", 5613, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol6", "ShortQty", 8448, 17, 1077, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "ExtraQty", 9525, 17, 1077, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol8", "UnitCost", 10602, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "DiffValue", 11793, 17, 3743, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد فروقات جرد مرحّلة في هذه الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptStockCountDiff", s
    Exit Sub
EH:
    AbortReport "rptStockCountDiff", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptLowStock()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptLowStock", "المنتجات منخفضة المخزون", "LowStockQuery", 10773, "", "-ShortageQty,ProductName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المنتجات منخفضة المخزون", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الكود", 0, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المنتج", 1191, 1292, 2608, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التصنيف", 3799, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المتوفر", 5103, 1292, 964, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الحد الأدنى", 6067, 1292, 964, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "النقص", 7031, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "المورد", 7938, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "جوال المورد", 9639, 1292, 1134, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal6", "=Sum([ShortageQty])", 7031, 85, 907, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7031, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ProductCode", 0, 17, 1191, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductName", 1191, 17, 2608, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "CategoryName", 3799, 17, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "CurrentQuantity", 5103, 17, 964, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "MinimumQuantity", 6067, 17, 964, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "ShortageQty", 7031, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "SupplierName", 7938, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "SupplierMobile", 9639, 17, 1134, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد منتجات منخفضة المخزون.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptLowStock", s
    Exit Sub
EH:
    AbortReport "rptLowStock", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptItemCard()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptItemCard", "كارت الصنف (الكمية والقيمة لكل مخزن)", "ItemCardQuery", 15536, "", "SortKey,MovementDate,MoveID", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 2781
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "كارت الصنف (الكمية والقيمة لكل مخزن)", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التاريخ", 0, 1292, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الحركة", 1531, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المستند", 2949, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المخزن", 4196, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الجهة / البيان", 5387, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "وارد", 7201, 1292, 850, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "منصرف", 8051, 1292, 850, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الرصيد", 8901, 1292, 964, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "تكلفة الوحدة", 9865, 1292, 1077, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "قيمة الوارد", 10942, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "قيمة المنصرف", 12189, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol12", "رصيد القيمة", 13436, 1292, 2100, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 15536, 284, 8, True, 0)
    Set c = RLabel(2, "lblSum1", "رصيد أول المدة (كمية)", 9866, 539, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum1", "=Sum(IIf([SortKey]=0,[NetQty],0))", 12984, 539, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum2", "رصيد أول المدة (قيمة)", 9866, 908, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum2", "=Sum(IIf([SortKey]=0,[NetValue],0))", 12984, 908, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum3", "الوارد خلال الفترة (كمية)", 9866, 1277, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum3", "=Sum(IIf([SortKey]=1,[QtyIn],0))", 12984, 1277, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum4", "المنصرف خلال الفترة (كمية)", 9866, 1646, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum4", "=Sum(IIf([SortKey]=1,[QtyOut],0))", 12984, 1646, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum5", "الرصيد النهائي (كمية)", 9866, 2015, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum5", "=Sum([NetQty])", 12984, 2015, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum6", "الرصيد النهائي (قيمة)", 9866, 2384, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum6", "=Sum([NetValue])", 12984, 2384, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol1", "=GDate([MovementDate],True)", 0, 17, 1531, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "MovementType", 1531, 17, 1418, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ReferenceNumber", 2949, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "WarehouseName", 4196, 17, 1191, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "=Nz([PartyName],[Notes])", 5387, 17, 1814, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol6", "QtyIn", 7201, 17, 850, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol7", "QtyOut", 8051, 17, 850, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol8", "NetQty", 8901, 17, 964, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    SetCtl c, "RunningSum", 2
    Set c = RText(0, "txtCol9", "MoveCost", 9865, 17, 1077, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "ValueIn", 10942, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "ValueOut", 12189, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol12", "NetValue", 13436, 17, 2100, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    SetCtl c, "RunningSum", 2
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد حركة لهذا الصنف في الاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptItemCard", s
    Exit Sub
EH:
    AbortReport "rptItemCard", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptProductMovement()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptProductMovement", "حركة منتج", "ProductMovementQuery", 10773, "", "SortKey,MovementDate,TransactionID", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "حركة منتج", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التاريخ", 0, 1292, 1644, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الحركة", 1644, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المستند", 3118, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "وارد", 4536, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "صادر", 5557, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد", 6578, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "التكلفة", 7712, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "ملاحظات", 8846, 1292, 1927, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([QtyIn])", 4536, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal5", "=Sum([QtyOut])", 5557, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 4536, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([MovementDate],True)", 0, 17, 1644, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "MovementType", 1644, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ReferenceNumber", 3118, 17, 1418, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "QtyIn", 4536, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "QtyOut", 5557, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "NetQty", 6578, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    SetCtl c, "RunningSum", 2
    Set c = RText(0, "txtCol7", "UnitCost", 7712, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "Notes", 8846, 17, 1927, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptProductMovement", s
    Exit Sub
EH:
    AbortReport "rptProductMovement", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCustomerStatement()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCustomerStatement", "كشف حساب عميل", "CustomerStatementQuery", 10773, "", "SortKey,EntryDate", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "كشف حساب عميل", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التاريخ", 0, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "البيان", 1701, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "رقم المستند", 3742, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "مدين", 5443, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "دائن", 7144, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد", 8845, 1292, 1928, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([Debit])", 5443, 85, 1701, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([Credit])", 7144, 85, 1701, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5443, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([EntryDate],True)", 0, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "EntryTypeName", 1701, 17, 2041, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "DocNumber", 3742, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "Debit", 5443, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "Credit", 7144, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "=[Debit]-[Credit]", 8845, 17, 1928, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    SetCtl c, "RunningSum", 2
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCustomerStatement", s
    Exit Sub
EH:
    AbortReport "rptCustomerStatement", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSupplierStatement()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSupplierStatement", "كشف حساب مورد", "SupplierStatementQuery", 10773, "", "SortKey,EntryDate", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "كشف حساب مورد", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التاريخ", 0, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "البيان", 1701, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "رقم المستند", 3742, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "مدين", 5443, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "دائن", 7144, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد", 8845, 1292, 1928, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([Debit])", 5443, 85, 1701, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([Credit])", 7144, 85, 1701, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5443, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([EntryDate],True)", 0, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "EntryTypeName", 1701, 17, 2041, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "DocNumber", 3742, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "Debit", 5443, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "Credit", 7144, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "=[Credit]-[Debit]", 8845, 17, 1928, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    SetCtl c, "RunningSum", 2
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSupplierStatement", s
    Exit Sub
EH:
    AbortReport "rptSupplierStatement", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptExpenses()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptExpenses", "المصروفات (تفصيلي)", "ExpensesQuery", 10773, "", "ExpenseDate,ExpenseNumber", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المصروفات (تفصيلي)", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الرقم", 0, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1247, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "النوع", 2438, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الوصف", 3912, 1292, 2495, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الدفع", 6407, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "المبلغ", 7428, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الضريبة", 8562, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الإجمالي", 9583, 1292, 1190, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal6", "=Sum([Amount])", 7428, 85, 1134, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([Tax])", 8562, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([TotalAmount])", 9583, 85, 1190, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7428, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ExpenseNumber", 0, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([ExpenseDate])", 1247, 17, 1191, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ExpenseTypeName", 2438, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "Description", 3912, 17, 2495, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "MethodName", 6407, 17, 1021, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "Amount", 7428, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "Tax", 8562, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "TotalAmount", 9583, 17, 1190, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptExpenses", s
    Exit Sub
EH:
    AbortReport "rptExpenses", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptInsurance()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptInsurance", "اشتراكات التأمينات الاجتماعية (حصة الموظف والمنشأة)", "InsuranceContributionsQuery", 15536, "", "PayMonth,EmployeeName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "اشتراكات التأمينات الاجتماعية (حصة الموظف والمنشأة)", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الشهر", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الموظف", 1361, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "رقم الهوية", 4196, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "أجر الاشتراك", 5897, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "حصة الموظف", 7485, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "حصة المنشأة", 8959, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الإجمالي", 10433, 1292, 5103, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([GosiWage])", 5897, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([GosiEmployee])", 7485, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([GosiEmployer])", 8959, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([GosiTotal])", 10433, 85, 5103, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5897, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([PayMonth])", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "EmployeeName", 1361, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "NationalID", 4196, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "GosiWage", 5897, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "GosiEmployee", 7485, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "GosiEmployer", 8959, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "GosiTotal", 10433, 17, 5103, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد اشتراكات تأمينات في مسيرات مرحَّلة في هذه الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptInsurance", s
    Exit Sub
EH:
    AbortReport "rptInsurance", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSalaryTax()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSalaryTax", "ضريبة كسب العمل على المرتبات", "SalaryTaxQuery", 15536, "", "PayMonth,EmployeeName", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "ضريبة كسب العمل على المرتبات", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الشهر", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الموظف", 1361, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "رقم الهوية", 4196, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الأجر الخاضع", 5897, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "حصة الموظف في التأمينات", 7485, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "وعاء الضريبة", 9073, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "ضريبة كسب العمل", 10661, 1292, 4875, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([TaxGross])", 5897, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([GosiEmployee])", 7485, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([TaxBase])", 9073, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([SalaryTax])", 10661, 85, 4875, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5897, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([PayMonth])", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "EmployeeName", 1361, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "NationalID", 4196, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "TaxGross", 5897, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "GosiEmployee", 7485, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "TaxBase", 9073, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "SalaryTax", 10661, 17, 4875, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد ضريبة كسب عمل في مسيرات مرحَّلة في هذه الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSalaryTax", s
    Exit Sub
EH:
    AbortReport "rptSalaryTax", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptExpensesByType()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptExpensesByType", "المصروفات (إجمالي حسب النوع)", "ExpensesByTypeQuery", 10773, "", "-AmountTotal", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المصروفات (إجمالي حسب النوع)", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "نوع المصروف", 0, 1292, 3402, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "العدد", 3402, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "بدون ضريبة", 4763, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الضريبة", 6691, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الإجمالي", 8505, 1292, 2268, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal2", "=Sum([ExpenseCount])", 3402, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal3", "=Sum([AmountExVAT])", 4763, 85, 1928, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal4", "=Sum([InputVAT])", 6691, 85, 1814, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([AmountTotal])", 8505, 85, 2268, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 3402, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ExpenseTypeName", 0, 17, 3402, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ExpenseCount", 3402, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol3", "AmountExVAT", 4763, 17, 1928, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "InputVAT", 6691, 17, 1814, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "AmountTotal", 8505, 17, 2268, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptExpensesByType", s
    Exit Sub
EH:
    AbortReport "rptExpensesByType", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCashStatement()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCashStatement", "حركة الخزينة / الصندوق (تفصيلي)", "CashStatementQuery", 15536, "", "SortKey,MoveDate", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 2043
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "حركة الخزينة / الصندوق (تفصيلي)", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التاريخ", 0, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الحركة", 1701, 1292, 2155, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المستند", 3856, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الجهة", 5330, 1292, 2268, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "البيان", 7598, 1292, 2155, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الصندوق", 9753, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "مقبوض", 11341, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "مدفوع", 12702, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "الرصيد", 14063, 1292, 1473, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 15536, 284, 8, True, 0)
    Set c = RLabel(2, "lblSum1", "رصيد أول المدة", 9866, 539, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum1", "=Sum(IIf([SortKey]=0,[AmountIn]-[AmountOut],0))", 12984, 539, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum2", "المقبوضات", 9866, 908, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum2", "=Sum(IIf([SortKey]=1,[AmountIn],0))", 12984, 908, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum3", "المدفوعات والمصروفات", 9866, 1277, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum3", "=Sum(IIf([SortKey]=1,[AmountOut],0))", 12984, 1277, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum4", "رصيد آخر المدة", 9866, 1646, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum4", "=Sum([AmountIn]-[AmountOut])", 12984, 1646, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol1", "=GDate([MoveDate],True)", 0, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "MoveTypeName", 1701, 17, 2155, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "DocNumber", 3856, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "PartyName", 5330, 17, 2268, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "Details", 7598, 17, 2155, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol6", "BoxName", 9753, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "AmountIn", 11341, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "AmountOut", 12702, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "=[AmountIn]-[AmountOut]", 14063, 17, 1473, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    SetCtl c, "RunningSum", 2
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد حركة نقدية للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCashStatement", s
    Exit Sub
EH:
    AbortReport "rptCashStatement", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCashDaily()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCashDaily", "حركة الخزينة اليومية (أول اليوم وآخره)", "CashDailyQuery", 10773, "", "CashDay", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "حركة الخزينة اليومية (أول اليوم وآخره)", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "اليوم", 0, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "رصيد أول اليوم", 1701, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المقبوضات", 3629, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المدفوعات", 5557, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "رصيد آخر اليوم", 7485, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الحركات", 9526, 1292, 1247, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal3", "=Sum([Receipts])", 3629, 85, 1928, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal4", "=Sum([Payments])", 5557, 85, 1928, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([MoveCount])", 9526, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 3629, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([CashDay])", 0, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "OpeningBalance", 1701, 17, 1928, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol3", "Receipts", 3629, 17, 1928, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "Payments", 5557, 17, 1928, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "ClosingBalance", 7485, 17, 2041, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "MoveCount", 9526, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد حركة نقدية في هذه الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCashDaily", s
    Exit Sub
EH:
    AbortReport "rptCashDaily", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCostCenterProfit()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCostCenterProfit", "قائمة الدخل حسب مركز التكلفة", "CostCenterProfitQuery", 15536, "", "CenterCode", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "قائمة الدخل حسب مركز التكلفة", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الرمز", 0, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المركز", 1134, 1292, 3062, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الإيرادات", 4196, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "تكلفة المبيعات", 6010, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "مجمل الربح", 7824, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "المصروفات", 9638, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "صافي الربح", 11452, 1292, 4084, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal3", "=Sum([Revenue])", 4196, 85, 1814, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal4", "=Sum([CostOfSales])", 6010, 85, 1814, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([GrossProfit])", 7824, 85, 1814, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([Expenses])", 9638, 85, 1814, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([NetProfit])", 11452, 85, 4084, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 4196, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "CenterCode", 0, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "CenterName", 1134, 17, 3062, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "Revenue", 4196, 17, 1814, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "CostOfSales", 6010, 17, 1814, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "GrossProfit", 7824, 17, 1814, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "Expenses", 9638, 17, 1814, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "NetProfit", 11452, 17, 4084, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد إيرادات أو مصروفات في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCostCenterProfit", s
    Exit Sub
EH:
    AbortReport "rptCostCenterProfit", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCostCenterAccounts()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCostCenterAccounts", "إيرادات ومصروفات كل مركز تكلفة", "CostCenterAccountsQuery", 10773, "", "CenterKey,TreeKey", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "إيرادات ومصروفات كل مركز تكلفة", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المركز", 0, 1292, 2268, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "القسم", 2268, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الحساب", 3969, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "اسم الحساب", 5103, 1292, 3402, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المبلغ", 8505, 1292, 2268, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 10773, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "CenterName", 0, 17, 2268, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "SectionName", 2268, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "AccountCode", 3969, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "AccountName", 5103, 17, 3402, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol5", "CenterAmount", 8505, 17, 2268, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد إيرادات أو مصروفات في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCostCenterAccounts", s
    Exit Sub
EH:
    AbortReport "rptCostCenterAccounts", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptBudgetVsActual()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptBudgetVsActual", "الموازنة مقابل الفعلي", "BudgetVsActualQuery", 15536, "", "-AccountType,TreeKey", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "الموازنة مقابل الفعلي", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "البند", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الحساب", 1361, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "اسم الحساب", 2382, 1292, 3062, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المركز", 5444, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الموازنة", 7145, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الفعلي", 8846, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الانحراف", 10547, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "النسبة", 12248, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "التقييم", 13269, 1292, 2267, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([BudgetAmount])", 7145, 85, 1701, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([ActualAmount])", 8846, 85, 1701, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7145, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "SectionName", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "AccountCode", 1361, 17, 1021, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "AccountName", 2382, 17, 3062, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "BudgetCenter", 5444, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "BudgetAmount", 7145, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "ActualAmount", 8846, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "Variance", 10547, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "VariancePct", 12248, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "0.0%"
    Set c = RText(0, "txtCol9", "VarianceNote", 13269, 17, 2267, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد موازنة لسنة الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptBudgetVsActual", s
    Exit Sub
EH:
    AbortReport "rptBudgetVsActual", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptEInvoiceDocs()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptEInvoiceDocs", "مستندات الفاتورة الإلكترونية (المقبولة والمرفوضة)", "EInvoiceReportQuery", 15536, "", "GroupNo,DocDate,DocID", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 2043
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "مستندات الفاتورة الإلكترونية (المقبولة والمرفوضة)", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الحالة", 0, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المستند", 1588, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الرقم", 2949, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "التاريخ", 4423, 1292, 1644, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "العميل", 6067, 1292, 2268, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "المبلغ (المرتجع بالسالب)", 8335, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "المحاولات", 9923, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "آخر خطأ أو سبب الرفض", 10830, 1292, 4706, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal6", "=Sum([SignedTotal])", 8335, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 8335, 284, 8, True, 0)
    Set c = RLabel(2, "lblSum1", "المقبولة (صافي الفواتير والمرتجعات)", 9866, 539, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum1", "=Sum(IIf([GroupNo]=3,[SignedTotal],0))", 12984, 539, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum2", "بانتظار الإرسال أو التحقق", 9866, 908, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum2", "=Sum(IIf([GroupNo]=2,[SignedTotal],0))", 12984, 908, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum3", "المرفوضة أو غير الصالحة", 9866, 1277, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum3", "=Sum(IIf([GroupNo]=1,[SignedTotal],0))", 12984, 1277, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum4", "الملغاة أو التي لا تُرسل", 9866, 1646, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum4", "=Sum(IIf([GroupNo]>=4,[SignedTotal],0))", 12984, 1646, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol1", "StatusName", 0, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "DocKindName", 1588, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "DocNumber", 2949, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "=GDate([DocDate],True)", 4423, 17, 1644, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "CustomerName", 6067, 17, 2268, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol6", "SignedTotal", 8335, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "Attempts", 9923, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol8", "LastError", 10830, 17, 4706, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد فواتير أو مرتجعات في هذه الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptEInvoiceDocs", s
    Exit Sub
EH:
    AbortReport "rptEInvoiceDocs", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptAuditTrail()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptAuditTrail", "سجل التدقيق", "AuditTrailQuery", 15536, "", "-LogID,LineNo", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "سجل التدقيق", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الوقت", 0, 1292, 1644, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المستخدم", 1644, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "العملية", 3118, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الجدول", 4479, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الرقم", 5953, 1292, 794, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "السجل", 6747, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الحقل", 8561, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "قبل", 10262, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "بعد", 12303, 1292, 3233, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 15536, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "=GDate([LogDate], True)", 0, 17, 1644, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "UserName", 1644, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ActionLabel", 3118, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "ObjectName", 4479, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "RecordID", 5953, 17, 794, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "RecordLabel", 6747, 17, 1814, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "FieldCaption", 8561, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "OldValue", 10262, 17, 2041, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol9", "NewValue", 12303, 17, 3233, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد عمليات في الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptAuditTrail", s
    Exit Sub
EH:
    AbortReport "rptAuditTrail", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptFixedAssets()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptFixedAssets", "سجل الأصول الثابتة", "FixedAssetsQuery", 15536, "", "Status,AssetCode", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "سجل الأصول الثابتة", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الرقم", 0, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الأصل", 1134, 1292, 2268, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المجموعة", 3402, 1292, 1814, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الطريقة", 5216, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الشراء", 6123, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "العمر (شهر)", 7370, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "التكلفة", 8391, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "القسط الشهري", 9865, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "مجمع الإهلاك", 11226, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "القيمة الدفترية", 12700, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol11", "الحالة", 14174, 1292, 1362, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal7", "=Sum([Cost])", 8391, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([MonthlyDep])", 9865, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([AccumDep])", 11226, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal10", "=Sum([BookValue])", 12700, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 8391, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "AssetCode", 0, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "AssetName", 1134, 17, 2268, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "AssetGroup", 3402, 17, 1814, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "MethodName", 5216, 17, 907, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "=GDate([PurchaseDate])", 6123, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "UsefulLifeMonths", 7370, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol7", "Cost", 8391, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "MonthlyDep", 9865, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "AccumDep", 11226, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "BookValue", 12700, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol11", "StatusName", 14174, 17, 1362, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أصول ثابتة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptFixedAssets", s
    Exit Sub
EH:
    AbortReport "rptFixedAssets", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCashBalances()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCashBalances", "أرصدة الخزينة والصناديق", "CashBoxBalanceQuery", 10773, "", "-BoxType,BoxName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أرصدة الخزينة والصناديق", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الصندوق", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "النوع", 2835, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "إجمالي الداخل", 4309, 1292, 1644, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "إجمالي الخارج", 5953, 1292, 1644, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الرصيد", 7597, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "آخر حركة", 9298, 1292, 1475, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal3", "=Sum([TotalIn])", 4309, 85, 1644, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal4", "=Sum([TotalOut])", 5953, 85, 1644, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([Balance])", 7597, 85, 1701, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 4309, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "BoxName", 0, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "BoxTypeName", 2835, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "TotalIn", 4309, 17, 1644, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "TotalOut", 5953, 17, 1644, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "Balance", 7597, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "=GDate([LastMoveDate])", 9298, 17, 1475, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCashBalances", s
    Exit Sub
EH:
    AbortReport "rptCashBalances", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCashClosings()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCashClosings", "تصفيات يومية الكاشير", "CashClosingsQuery", 15536, "", "ClosingDate", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "تصفيات يومية الكاشير", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الرقم", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1361, 1292, 1644, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الصندوق", 3005, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "أجراها", 4706, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الدفتري", 6294, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الفعلي", 7768, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الفرق", 9242, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "الترحيل", 10489, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "المرحَّل", 12190, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol10", "المتبقي", 13664, 1292, 1872, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal5", "=Sum([ExpectedBalance])", 6294, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([CountedAmount])", 7768, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([Difference])", 9242, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum([TransferAmount])", 12190, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal10", "=Sum([KeptAmount])", 13664, 85, 1872, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 6294, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ClosingNumber", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([ClosingDate],True)", 1361, 17, 1644, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "BoxName", 3005, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "EmployeeName", 4706, 17, 1588, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "ExpectedBalance", 6294, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "CountedAmount", 7768, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "Difference", 9242, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol8", "DestinationName", 10489, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol9", "TransferAmount", 12190, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol10", "KeptAmount", 13664, 17, 1872, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد تصفيات في هذه الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCashClosings", s
    Exit Sub
EH:
    AbortReport "rptCashClosings", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptJournal()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptJournal", "قيود اليومية", "JournalLinesQuery", 15536, "", "EntryDate,EntryNumber,LineNumber", True, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 7768, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 7768, 28, 7768, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "قيود اليومية", 0, 397, 15536, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 15536, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 15536, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم القيد", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "التاريخ", 1361, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "العملية", 2608, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المستند", 4309, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "الحساب", 5783, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "اسم الحساب", 6804, 1292, 2495, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "البيان", 9299, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "مدين", 12134, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol9", "دائن", 13608, 1292, 1928, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 9321, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 9321, 57, 6215, 255, 8, False, 1)
    Set c = RText(2, "txtTotal8", "=Sum(IIf([Debit]=0,Null,[Debit]))", 12134, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal9", "=Sum(IIf([Credit]=0,Null,[Credit]))", 13608, 85, 1928, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 15536)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 12134, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "EntryNumber", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=GDate([EntryDate])", 1361, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "TypeName", 2608, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "SourceNumber", 4309, 17, 1474, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "AccountCode", 5783, 17, 1021, 284, 8, False, 0)
    Set c = RText(0, "txtCol6", "AccountName", 6804, 17, 2495, 284, 8, False, 0)
    Set c = RText(0, "txtCol7", "LineText", 9299, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol8", "=IIf([Debit]=0,Null,[Debit])", 12134, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol9", "=IIf([Credit]=0,Null,[Credit])", 13608, 17, 1928, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد قيود في هذه الفترة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptJournal", s
    Exit Sub
EH:
    AbortReport "rptJournal", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptOpeningBalances()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptOpeningBalances", "أرصدة أول المدة (في بداية تاريخ البداية)", "OpeningBalancesReportQuery", 10773, "", "SectionNo,ItemCode", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 1674
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أرصدة أول المدة (في بداية تاريخ البداية)", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "القسم", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الكود", 1361, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الاسم", 2722, 1292, 3629, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الكمية", 6351, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "رصيد مدين", 7485, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "رصيد دائن", 9186, 1292, 1587, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 10773, 284, 8, True, 0)
    Set c = RLabel(2, "lblSum1", "الحسابات: مجموع المدين", 5103, 539, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum1", "=Sum(IIf([SectionNo]=1,[DebitBalance],0))", 8221, 539, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum2", "الحسابات: مجموع الدائن", 5103, 908, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum2", "=Sum(IIf([SectionNo]=1,[CreditBalance],0))", 8221, 908, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum3", "قيمة المخزون", 5103, 1277, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum3", "=Sum(IIf([SectionNo]=4,[DebitBalance],0))", 8221, 1277, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol1", "SectionName", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ItemCode", 1361, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "ItemName", 2722, 17, 3629, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol4", "ItemQty", 6351, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "DebitBalance", 7485, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "CreditBalance", 9186, 17, 1587, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أرصدة قبل هذا التاريخ.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptOpeningBalances", s
    Exit Sub
EH:
    AbortReport "rptOpeningBalances", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptTrialBalance()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptTrialBalance", "ميزان المراجعة", "TrialBalanceQuery", 10773, "", "AccountCode", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 936
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "ميزان المراجعة", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الحساب", 0, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "اسم الحساب", 1134, 1292, 3175, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "رصيد أول المدة", 4309, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "مدين الفترة", 5897, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "دائن الفترة", 7485, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد الختامي", 9073, 1292, 1700, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal3", "=Sum([OpeningBalance])", 4309, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal4", "=Sum([PeriodDebit])", 5897, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([PeriodCredit])", 7485, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([ClosingBalance])", 9073, 85, 1700, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 4309, 284, 8, True, 0)
    Set c = RLabel(2, "lblSum1", "مجموع الأرصدة (صفر = متوازن)", 5103, 539, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum1", "=Sum([ClosingBalance])", 8221, 539, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol1", "AccountCode", 0, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "AccountName", 1134, 17, 3175, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "OpeningBalance", 4309, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "PeriodDebit", 5897, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "PeriodCredit", 7485, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "ClosingBalance", 9073, 17, 1700, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد قيود.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptTrialBalance", s
    Exit Sub
EH:
    AbortReport "rptTrialBalance", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptTrialBalanceTree()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptTrialBalanceTree", "ميزان المراجعة بالمستويات", "TrialBalanceTreeQuery", 10773, "", "TreeKey", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 1674
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "ميزان المراجعة بالمستويات", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الحساب", 0, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "اسم الحساب", 1134, 1292, 3629, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "رصيد أول المدة", 4763, 1292, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "مدين الفترة", 6294, 1292, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "دائن الفترة", 7825, 1292, 1531, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد الختامي", 9356, 1292, 1417, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 10773, 284, 8, True, 0)
    Set c = RLabel(2, "lblSum1", "مدين الفترة (المستوى الأول)", 5103, 539, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum1", "=Sum(IIf([AccountLevel]=1,[PeriodDebit],0))", 8221, 539, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum2", "دائن الفترة (المستوى الأول)", 5103, 908, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum2", "=Sum(IIf([AccountLevel]=1,[PeriodCredit],0))", 8221, 908, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(2, "lblSum3", "مجموع أرصدة المستوى الأول (صفر = متوازن)", 5103, 1277, 3118, 312, 11, True, 0)
    Set c = RText(2, "txtSum3", "=Sum(IIf([AccountLevel]=1,[ClosingBalance],0))", 8221, 1277, 2552, 312, 11, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol1", "AccountCode", 0, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=Space(([AccountLevel]-1)*3) & [AccountName]", 1134, 17, 3629, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "OpeningBalance", 4763, 17, 1531, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "PeriodDebit", 6294, 17, 1531, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "PeriodCredit", 7825, 17, 1531, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "ClosingBalance", 9356, 17, 1417, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد قيود.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptTrialBalanceTree", s
    Exit Sub
EH:
    AbortReport "rptTrialBalanceTree", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptAccountTree()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptAccountTree", "دليل الحسابات (شجرة الحسابات)", "AccountTreeQuery", 10773, "", "TreeKey", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "دليل الحسابات (شجرة الحسابات)", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "رقم الحساب", 0, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الحساب", 1361, 1292, 4536, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المستوى", 5897, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "النوع", 6804, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "رئيسي / فرعي", 8165, 1292, 2608, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 10773, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "AccountCode", 0, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "=Space(([AccountLevel]-1)*3) & [AccountName]", 1361, 17, 4536, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "AccountLevel", 5897, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol4", "TypeName", 6804, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol5", "KindName", 8165, 17, 2608, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد حسابات.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptAccountTree", s
    Exit Sub
EH:
    AbortReport "rptAccountTree", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSlowMoving()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSlowMoving", "المنتجات غير المتحركة", "SlowMovingProductsQuery", 10773, "", "-DaysWithoutSale", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المنتجات غير المتحركة", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الكود", 0, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المنتج", 1247, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "التصنيف", 4082, 1292, 1418, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الكمية", 5500, 1292, 1021, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "متوسط التكلفة", 6521, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "القيمة", 7655, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "آخر بيع", 8902, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "أيام", 10036, 1292, 737, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([CurrentQuantity])", 5500, 85, 1021, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal6", "=Sum([StockCostValue])", 7655, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5500, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "ProductCode", 0, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductName", 1247, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "CategoryName", 4082, 17, 1418, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "CurrentQuantity", 5500, 17, 1021, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol5", "AverageCost", 6521, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "StockCostValue", 7655, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "=GDate([LastSaleDate])", 8902, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol8", "DaysWithoutSale", 10036, 17, 737, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد منتجات راكدة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSlowMoving", s
    Exit Sub
EH:
    AbortReport "rptSlowMoving", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptStockByCategory()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptStockByCategory", "المخزون حسب التصنيف", "StockByCategoryQuery", 10773, "", "CategoryName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "المخزون حسب التصنيف", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "التصنيف", 0, 1292, 3402, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المنتجات", 3402, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الكمية", 4763, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "القيمة بالتكلفة", 6464, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "القيمة بسعر البيع", 8505, 1292, 2268, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal2", "=Sum([ProductCount])", 3402, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(2, "txtTotal3", "=Sum([TotalQuantity])", 4763, 85, 1701, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(2, "txtTotal4", "=Sum([StockCostValue])", 6464, 85, 2041, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([StockSalesValue])", 8505, 85, 2268, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 3402, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "CategoryName", 0, 17, 3402, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "ProductCount", 3402, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol3", "TotalQuantity", 4763, 17, 1701, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol4", "StockCostValue", 6464, 17, 2041, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "StockSalesValue", 8505, 17, 2268, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptStockByCategory", s
    Exit Sub
EH:
    AbortReport "rptStockByCategory", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptCustomerBalances()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptCustomerBalances", "أرصدة العملاء", "CustomerBalanceQuery", 10773, "", "CustomerName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أرصدة العملاء", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "العميل", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "الجوال", 2835, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "حد الائتمان", 4196, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "مدين", 5443, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "دائن", 6804, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد", 8165, 1292, 1474, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "آخر حركة", 9639, 1292, 1134, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([DebitTotal])", 5443, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([CreditTotal])", 6804, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([Balance])", 8165, 85, 1474, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5443, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "CustomerName", 0, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "Mobile", 2835, 17, 1361, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "CreditLimit", 4196, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "DebitTotal", 5443, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "CreditTotal", 6804, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "Balance", 8165, 17, 1474, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "=GDate([LastEntryDate])", 9639, 17, 1134, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptCustomerBalances", s
    Exit Sub
EH:
    AbortReport "rptCustomerBalances", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSupplierBalances()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSupplierBalances", "أرصدة الموردين", "SupplierBalanceQuery", 10773, "", "SupplierName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أرصدة الموردين", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المورد", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المسؤول", 2835, 1292, 1644, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الجوال", 4479, 1292, 1304, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "مدين", 5783, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "دائن", 7030, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الرصيد", 8277, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "آخر حركة", 9638, 1292, 1135, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([DebitTotal])", 5783, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([CreditTotal])", 7030, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([Balance])", 8277, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5783, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "SupplierName", 0, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "ContactPerson", 2835, 17, 1644, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "Mobile", 4479, 17, 1304, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "DebitTotal", 5783, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "CreditTotal", 7030, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "Balance", 8277, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "=GDate([LastEntryDate])", 9638, 17, 1135, 284, 8, False, 0)
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSupplierBalances", s
    Exit Sub
EH:
    AbortReport "rptSupplierBalances", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptSupplierFx()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptSupplierFx", "أرصدة الموردين بالعملات وفروق العملة", "SupplierFxBalanceQuery", 10773, "", "CurrencyCode,SupplierName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أرصدة الموردين بالعملات وفروق العملة", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المورد", 0, 1292, 2835, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "العملة", 2835, 1292, 794, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الرصيد بالعملة", 3629, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "بالدفاتر (عملة البرنامج)", 5217, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "آخر معامل", 6805, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "بآخر سعر (عملة البرنامج)", 7939, 1292, 1588, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "فرق العملة", 9527, 1292, 1246, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([BookBalance])", 5217, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([RevaluedBalance])", 7939, 85, 1588, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal7", "=Sum([FxDifference])", 9527, 85, 1246, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 5217, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "SupplierName", 0, 17, 2835, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol2", "CurrencyCode", 2835, 17, 794, 284, 8, False, 0)
    Set c = RText(0, "txtCol3", "FxBalance", 3629, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "BookBalance", 5217, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "LastRate", 6805, 17, 1134, 284, 8, False, 2)
    SetCtl c, "Format", "0.0000"
    Set c = RText(0, "txtCol6", "RevaluedBalance", 7939, 17, 1588, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "FxDifference", 9527, 17, 1246, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد أرصدة موردين بعملات أجنبية.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptSupplierFx", s
    Exit Sub
EH:
    AbortReport "rptSupplierFx", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptRepPerformance()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptRepPerformance", "أداء المندوبين: المبيعات والتحصيل والهدف والعمولة", "RepPerformanceQuery", 10773, "", "-NetSales", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "أداء المندوبين: المبيعات والتحصيل والهدف والعمولة", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الكود", 0, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المندوب", 907, 1292, 2268, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "المنطقة", 3175, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "صافي المبيعات", 4422, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "التحصيل", 5783, 1292, 1361, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الهدف", 7144, 1292, 1247, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol7", "الإنجاز", 8391, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol8", "العمولة المتوقعة", 9298, 1292, 1475, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([NetSales])", 4422, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([Collections])", 5783, 85, 1361, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal6", "=Sum([Target])", 7144, 85, 1247, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal8", "=Sum([Commission])", 9298, 85, 1475, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 4422, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "RepCode", 0, 17, 907, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "RepName", 907, 17, 2268, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "Region", 3175, 17, 1247, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "NetSales", 4422, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "Collections", 5783, 17, 1361, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol6", "Target", 7144, 17, 1247, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol7", "Achievement", 8391, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "0.0%"
    Set c = RText(0, "txtCol8", "Commission", 9298, 17, 1475, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا يوجد مندوبون.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptRepPerformance", s
    Exit Sub
EH:
    AbortReport "rptRepPerformance", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptRepCustomers()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptRepCustomers", "عملاء المندوبين وأرصدتهم", "RepCustomersQuery", 10773, "", "RepName,CustomerName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "عملاء المندوبين وأرصدتهم", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "المندوب", 0, 1292, 2552, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "العميل", 2552, 1292, 3686, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الجوال", 6238, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "الرصيد", 7939, 1292, 2834, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal4", "=Sum([Balance])", 7939, 85, 2834, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 7939, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "RepName", 0, 17, 2552, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "CustomerName", 2552, 17, 3686, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "Mobile", 6238, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "Balance", 7939, 17, 2834, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا يوجد عملاء مسندون لمندوبين.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptRepCustomers", s
    Exit Sub
EH:
    AbortReport "rptRepCustomers", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptRepCommissionBalance()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptRepCommissionBalance", "عمولات المندوبين المستحقة", "RepCommissionBalanceQuery", 10773, "", "RepName", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "عمولات المندوبين المستحقة", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الكود", 0, 1292, 1134, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المندوب", 1134, 1292, 3402, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "العمولات المرحَّلة", 4536, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "المصروف", 6577, 1292, 2041, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المستحق", 8618, 1292, 2155, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RText(2, "txtTotal3", "=Sum([Posted])", 4536, 85, 2041, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal4", "=Sum([Paid])", 6577, 85, 2041, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(2, "txtTotal5", "=Sum([Payable])", 8618, 85, 2155, 284, 8, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 4536, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "RepCode", 0, 17, 1134, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "RepName", 1134, 17, 3402, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "Posted", 4536, 17, 2041, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol4", "Paid", 6577, 17, 2041, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RText(0, "txtCol5", "Payable", 8618, 17, 2155, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا يوجد مندوبون.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptRepCommissionBalance", s
    Exit Sub
EH:
    AbortReport "rptRepCommissionBalance", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptIntegrityCheck()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptIntegrityCheck", "فحص سلامة البيانات", "IntegrityCheckQuery", 10773, "", "IssueCode,RecordID", False, True
    SetSection 3, 1673
    SetSection 4, 340
    SetSection 2, 454
    SetSection 0, 318
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "فحص سلامة البيانات", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RBox(3, "boxColumns", 0, 1247, 10773, 369)
    SetCtl c, "BackStyle", 1
    SetCtl c, "BackColor", CLR_SECONDARY
    Set c = RLabel(3, "lblCol1", "الرمز", 0, 1292, 1928, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol2", "المشكلة", 1928, 1292, 3856, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol3", "الجدول", 5784, 1292, 1701, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol4", "السجل", 7485, 1292, 907, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol5", "المتوقع", 8392, 1292, 1191, 284, 8, True, 2)
    Set c = RLabel(3, "lblCol6", "الفعلي", 9583, 1292, 1190, 284, 8, True, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RLine(2, "lnTotals", 28, 10773)
    Set c = RText(2, "txtCount", "=""الإجمالي ("" & Count(*) & "" سجل)""", 0, 85, 10773, 284, 8, True, 0)
    Set c = RText(0, "txtCol1", "IssueCode", 0, 17, 1928, 284, 8, False, 0)
    Set c = RText(0, "txtCol2", "IssueText", 1928, 17, 3856, 284, 8, False, 0)
    SetCtl c, "CanGrow", True
    Set c = RText(0, "txtCol3", "SourceTable", 5784, 17, 1701, 284, 8, False, 0)
    Set c = RText(0, "txtCol4", "RecordID", 7485, 17, 907, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0"
    Set c = RText(0, "txtCol5", "ExpectedValue", 8392, 17, 1191, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    Set c = RText(0, "txtCol6", "ActualValue", 9583, 17, 1190, 284, 8, False, 2)
    SetCtl c, "Format", "#,##0.###"
    m_rpt.OnNoData = EP
    SetSecProp 0, "AlternateBackColor", 15921906
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""فحص سلامة البيانات: لا توجد أي مشكلات.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptIntegrityCheck", s
    Exit Sub
EH:
    AbortReport "rptIntegrityCheck", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptProfit()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptProfit", "الأرباح", "ProfitQuery", 10773, "", "", False, True
    SetSection 3, 1304
    SetSection 4, 340
    SetSection 2, 624
    SetSection 0, 3088
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "الأرباح", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RLabel(2, "lblNote", "صافي الربح = مجمل الربح ± فروقات المخزون - المصروفات. الرصيد الافتتاحي لا يدخل في الربح.", 0, 113, 10773, 454, 9, False, 2)
    Set c = RLabel(0, "lblRow1", "صافي المبيعات (بدون الضريبة)", 1134, 57, 5386, 340, 11, False, 0)
    Set c = RText(0, "txtRow1", "NetSales", 6577, 57, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow2", "تكلفة البضاعة المباعة", 1134, 482, 5386, 340, 11, False, 0)
    Set c = RText(0, "txtRow2", "CostOfSales", 6577, 482, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow3", "مجمل الربح", 1134, 907, 5386, 340, 11, True, 0)
    Set c = RText(0, "txtRow3", "GrossProfit", 6577, 907, 3062, 340, 12, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow4", "نسبة مجمل الربح", 1134, 1332, 5386, 340, 11, False, 0)
    Set c = RText(0, "txtRow4", "=IIf([NetSales]=0,0,[GrossProfit]/[NetSales])", 6577, 1332, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "0.0%"
    Set c = RLabel(0, "lblRow5", "فروقات المخزون (جرد، إضافة، خصم)", 1134, 1757, 5386, 340, 11, False, 0)
    Set c = RText(0, "txtRow5", "InventoryAdjustments", 6577, 1757, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow6", "المصروفات (بدون الضريبة)", 1134, 2182, 5386, 340, 11, False, 0)
    Set c = RText(0, "txtRow6", "TotalExpenses", 6577, 2182, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow7", "صافي الربح", 1134, 2607, 5386, 340, 11, True, 0)
    Set c = RText(0, "txtRow7", "NetProfit", 6577, 2607, 3062, 340, 12, True, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptProfit", s
    Exit Sub
EH:
    AbortReport "rptProfit", Err.Number, Err.Description
End Sub

Private Sub BuildReport_rptVatSummary()
    Dim c As Access.Control, s As String
    On Error GoTo EH
    StartReport "rptVatSummary", "ملخص ضريبة القيمة المضافة", "VatSummaryQuery", 10773, "", "", False, True
    SetSection 3, 1304
    SetSection 4, 340
    SetSection 2, 624
    SetSection 0, 3088
    HideSection 1
    Set c = RText(3, "txtStoreName", "=Nz(SettingValue(""StoreName""),"""")", 0, 28, 5386, 340, 11, True, 0)
    Set c = RText(3, "txtStoreVat", "=IIf(Len(Nz(SettingValue(""VATNumber""),""""))>0,""الرقم الضريبي: "" & SettingValue(""VATNumber""),"""")", 5386, 28, 5387, 340, 9, False, 1)
    Set c = RLabel(3, "lblTitle", "ملخص ضريبة القيمة المضافة", 0, 397, 10773, 482, 16, True, 2)
    Set c = RText(3, "txtCriteria", "=ReportCriteria()", 0, 907, 10773, 284, 10, False, 2)
    Set c = RText(4, "txtPrinted", "=ReportPrintedAt()", 0, 57, 6463, 255, 8, False, 0)
    Set c = RText(4, "txtPage", "=""صفحة "" & [Page] & "" من "" & [Pages]", 6463, 57, 4310, 255, 8, False, 1)
    Set c = RLabel(2, "lblNote", "الموجب مستحق للهيئة، والسالب رصيد مسترد. راجع الأرقام مع محاسبك قبل تقديم الإقرار.", 0, 113, 10773, 454, 9, False, 2)
    Set c = RLabel(0, "lblRow1", "المبيعات الخاضعة للضريبة (بعد المرتجعات)", 1134, 57, 5386, 340, 11, False, 0)
    Set c = RText(0, "txtRow1", "TaxableSales", 6577, 57, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow2", "ضريبة المخرجات", 1134, 482, 5386, 340, 11, True, 0)
    Set c = RText(0, "txtRow2", "OutputVAT", 6577, 482, 3062, 340, 12, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow3", "المشتريات الخاضعة للضريبة (بعد المرتجعات)", 1134, 907, 5386, 340, 11, False, 0)
    Set c = RText(0, "txtRow3", "TaxablePurchases", 6577, 907, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow4", "ضريبة مدخلات المشتريات", 1134, 1332, 5386, 340, 11, False, 0)
    Set c = RText(0, "txtRow4", "PurchaseVAT", 6577, 1332, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow5", "ضريبة مدخلات المصروفات", 1134, 1757, 5386, 340, 11, False, 0)
    Set c = RText(0, "txtRow5", "ExpenseVAT", 6577, 1757, 3062, 340, 11, False, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow6", "إجمالي ضريبة المدخلات", 1134, 2182, 5386, 340, 11, True, 0)
    Set c = RText(0, "txtRow6", "InputVAT", 6577, 2182, 3062, 340, 12, True, 2)
    SetCtl c, "Format", "#,##0.00"
    Set c = RLabel(0, "lblRow7", "صافي الضريبة المستحقة", 1134, 2607, 5386, 340, 11, True, 0)
    Set c = RText(0, "txtRow7", "NetVATDue", 6577, 2607, 3062, 340, 12, True, 2)
    SetCtl c, "Format", "#,##0.00"
    m_rpt.OnNoData = EP
    s = ""
    s = s & "Private Sub Report_NoData(Cancel As Integer)" & vbCrLf
    s = s & "    ReportNoData Cancel, ""لا توجد بيانات لعرضها في هذا التقرير للاختيارات المحددة.""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FinishReport "rptVatSummary", s
    Exit Sub
EH:
    AbortReport "rptVatSummary", Err.Number, Err.Description
End Sub
