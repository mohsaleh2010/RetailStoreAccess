Attribute VB_Name = "modBuildQueries"
'==============================================================================
' modBuildQueries  -  Retail Store Management System (Phase 4: Queries)
'
' GENERATED FILE - do not edit by hand.
' Source of truth: tools/queries.py  ->  python3 tools/generate.py
'
' Public procedures (run from the Immediate window, Ctrl+G):
'   BuildQueries     creates or updates every saved query in this front-end.
'   TestQueries      loads a small known business history inside a transaction,
'                    checks the numbers returned by the queries, then rolls back.
'                    Runs only on a database without transactions.
'   DropQueries      DEVELOPMENT ONLY: deletes the system queries.
'
' Requires: modQueryParams (QDate, QLong, SetPeriod), BuildSchema, BuildRelationships.
'==============================================================================
Option Compare Database
Option Explicit

Private Const MSG_RTL As Long = &H180000           ' vbMsgBoxRight + vbMsgBoxRtlReading
Private Const PERIOD_START_DAYS_AGO As Long = 30
Private Const TEST_SLOW_MOVING_DAYS As Long = 90
Private Const QUERY_NAMES As String = "qryLocAccounts1,qryLocAccounts,qryLocPaymentMethods1,qryLocPaymentMethods,qryLocJournalSourceTypes1,qryLocJournalSourceTypes,qryLocTransactionTypes1,qryLocTransactionTypes,qryLocRoles1,qryLocRoles,qryLocPermissions1,qryLocPermissions,qryLocScreens1,qryLocScreens,qryLocCategories1,qryLocCategories,qryLocUnits1,qryLocUnits,qryLocExpenseTypes1,qryLocExpenseTypes,qryLocCustomers1,qryLocCustomers,qryLo" & _
    "cSuppliers1,qryLocSuppliers,qryLocCashBoxes1,qryLocCashBoxes,qryLocWarehouses1,qryLocWarehouses,qryLocStockParties1,qryLocStockParties,qryLocBanks1,qryLocBanks,qryLocCostCenters1,qryLocCostCenters,qryLocSalesReps1,qryLocSalesReps,qryLocPriceLists1,qryLocPriceLists,qryLocCurrencies1,qryLocCurrencies,qrySalesDocuments,qrySalesLineItems,qrySalesLinesInPeriod,DailySalesQuery,qrySalesMonthlyDocs,qrySal" & _
    "esMonthlyCost,MonthlySalesQuery,SalesByPeriodQuery,SalesByProductQuery,BestSellingProductsQuery,SalesByCategoryQuery,LeastSellingProductsQuery,qryPurchaseDocuments,PurchasesQuery,qryProductLedger,qryWarehouseStock,StockByWarehouseQuery,qryProductLastSale,StockBalanceQuery,LowStockQuery,ProductMovementQuery,qryStockMoveParty,ItemCardQuery,StockValueByWarehouseQuery,StockCountDiffQuery,SlowMovingPro" & _
    "ductsQuery,StockByCategoryQuery,StockCountQuery,qryCustomerOpening,qrySupplierOpening,qryOpeningAccountLines,qryOpeningTotals,qryCustomerLedger,qryCustomerLedgerTotals,CustomerBalanceQuery,CustomersWithDebtQuery,CustomerStatementQuery,qrySupplierLedger,qrySupplierLedgerTotals,SupplierBalanceQuery,qrySupplierFxMoves,qryLatestRateDates,qryLatestRates,qrySupplierFxTotals,SupplierFxBalanceQuery,Suppli" & _
    "erStatementQuery,qryCustomerAllocSums,qryCustomerPaymentFree,qryCustomerInvoiceAlloc,qryCustomerInvoiceReturns,qryCustomerInvoiceFree,qrySupplierAllocSums,qrySupplierPaymentFree,qrySupplierInvoiceAlloc,qrySupplierInvoiceReturns,qrySupplierInvoiceFree,qryAgingDebits,qryAgingCredits,qryAgingAllocations,qryInstallmentUpTo,qryInstallmentPlanPaid,qryInstallmentStatus,qryInstallmentPlanDue,InstallmentPl" & _
    "anQuery,InstallmentScheduleQuery,InstallmentLateQuery,qryLoyaltyReturns,qryLoyaltyBalance,LoyaltyBalanceQuery,GiftCardQuery,qrySerialSaleLines,qrySerialSoldCount,SerialsMissingQuery,SerialListQuery,SerialRepairQuery,VariantStockQuery,qryBatchBalance,qryBatchState,BatchListQuery,BatchStockQuery,NearExpiryQuery,qryBatchFirstReceived,qryBatchSaleTaken,qryBatchSaleLines,qryBatchReturnBack,BatchMoveQue" & _
    "ry,BatchesMissingQuery,qryLandedCostStock,qryLandedCostStockTotal,LandedCostListQuery,LandedCostChargeQuery,LandedCostLineQuery,LandedCostReportQuery,LandedCostItemsQuery,ProductComponentQuery,AssemblyListQuery,AssemblyLineQuery,AssemblyReportQuery,qryEmployeeDocState,EmployeeDocQuery,ContractListQuery,HrExpiringQuery,AttendanceListQuery,AttendanceSummaryQuery,ApprovalRuleQuery,ApprovalListQuery,A" & _
    "pprovalStepQuery,ApprovalReportQuery,AttachmentListQuery,AttachmentReportQuery,MessageListQuery,MessageReportQuery,ExpensesQuery,ExpensesByTypeQuery,qryProfitSales,qryProfitAdjustments,qryProfitExpenses,ProfitQuery,qryVatOutput,qryVatInputPurchases,qryVatInputExpenses,VatSummaryQuery,qryVatReturnLines,qryVatReturnTotals,qryVatReturnHead,VatReturnQuery,VatReturnQueryEG,DashboardQuery,qryRepDocs,qry" & _
    "RepPeriodTotals,qryRepTargetTotals,qryRepCommissionPaid,qryRepCommissionPosted,RepPerformanceQuery,RepCustomersQuery,RepCommissionBalanceQuery,CommissionSheetQuery,qryIndicatorLines,FinancialIndicatorsQuery,qryDashboardTopProducts,qryEInvoiceDocs,EInvoiceReportQuery,qrySalesDocPrint,qryPurchaseDocPrint,qryVoucherPrint,qryCashMovements,qryCashBoxTotals,CashBoxBalanceQuery,CashStatementQuery,qryCash" & _
    "Days,qryCashDayOpening,CashDailyQuery,qryCashBoxMoves,qryCashBoxDays,qryCashBoxDayOpening,qryCashBoxDayClosings,CashDayBookQuery,CashClosingsQuery,qryCashClosingPrint,qryCashVoucherPrint,qrySaleCost,qryReturnCost,qryStockCountValue,qryStockTransferValue,qryStockNoteValue,qryInvoicedNotes,NotesNotInvoicedQuery,qryOrderLineNotes,qrySalesOrderLineStatus,qryReservedStock,ReservedStockQuery,PendingOrde" & _
    "rsQuery,qryPurchaseOrderLineNotes,qryPurchaseOrderLineStatus,qryOnOrderStock,PurchaseSuggestQuery,PendingPurchaseOrdersQuery,QuotationListQuery,qryQuotationPrint,qryRepDayStock,qryRepDaySales,qryRepDayReturns,qryRepDayCollections,RepDaySummaryQuery,RepVisitListQuery,RouteExecutionQuery,PriceListQuery,RepVanStockQuery,qryJournalStockTransfer,qryJournalStockNote,TransfersInTransitQuery,qryStockParty" & _
    "Accounts,qryStockDocumentValue,qryJournalStockDocument,qryJournalSale,qryJournalSalesReturn,qryJournalPurchase,qryJournalPurchaseReturn,qryJournalPayments,qryJournalExpense,qryJournalCashVoucher,qryJournalStock,qryJournalOpening,qryManualEntryLines,qryJournalManual,qryYearCloseLines,qryJournalYearClose,qryJournalVatReturn,qryJournalCheque,qryAssetRevalTotals,qryAssetLastReval,qryAssetFirstCenter,q" & _
    "ryJournalAsset,qryJournalAssetReval,qryJournalAssetTransfer,qryJournalRepShortage,qryJournalLandedCost,qryDepreciationLines,qryJournalDepreciation,qryPayrollTotals,qryPayrollCenterTotals,qryJournalPayroll,qryCommissionCenterTotals,qryJournalCommission,qryJournalBankTx,qryBankItemSums,qryBankItems,qryBankTotals,BankBalanceQuery,qryAssetDepTotals,FixedAssetsQuery,AuditTrailQuery,qryAdvanceMoves,qryA" & _
    "dvanceTotals,AdvanceBalanceQuery,PayrollSheetQuery,InsuranceContributionsQuery,SalaryTaxQuery,ChequesQuery,JournalLinesQuery,qryJournalEntryPrint,qryTrialBefore,qryTrialPeriod,TrialBalanceQuery,qryStatementBefore,AccountStatementQuery,GeneralLedgerQuery,qryTreeRollup,TrialBalanceTreeQuery,qryIncomeMoves,qryCompareMoves,qryIncomeAccounts,IncomeStatementQuery,qryCenterMoves,qryCenterNames,qryCenterS" & _
    "ums,CostCenterProfitQuery,CostCenterAccountsQuery,qryBudgetMonths,qryBudgetPlanned,qryBudgetActual,BudgetVsActualQuery,qryBalanceAt,qryBalanceCompare,qryBalanceAccounts,qryProfitAt,qryProfitCompare,qryBalanceItems,BalanceSheetQuery,OpeningBalancesReportQuery,AccountTreeQuery,qrySalesInvoiceLineTotals,qryPurchaseInvoiceLineTotals,qrySalesReturnedQty,qryPurchaseReturnedQty,IntegrityCheckQuery"

Private m_db As DAO.Database
Private m_created As Long
Private m_updated As Long
Private m_failed As Long
Private m_passed As Long
Private m_report As String
Private m_ids As Collection
Private m_keys As Collection

'------------------------------------------------------------------------------
' Public entry points
'------------------------------------------------------------------------------
Public Function BuildQueries() As Boolean
    m_created = 0: m_updated = 0: m_failed = 0: m_report = ""
    Debug.Print "=== BuildQueries  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    Set m_db = CurrentDb

    CreateAllQueries

    m_db.QueryDefs.Refresh
    On Error Resume Next                         ' a front-end on SQL Server: the queries back on the server views
    Application.Run "ServerQueriesAfterBuild"    ' (modServerQueries, docs/71); not installed yet = nothing to do
    On Error GoTo 0
    Application.RefreshDatabaseWindow
    Debug.Print "--- ÃœÌœ…: " & m_created & " | „Õœ¯À…: " & m_updated & " | ›‘· : " & m_failed

    If m_failed = 0 Then
        MsgBox " „ ≈‰‘«¡ «·«” ⁄·«„«  »‰Ã«Õ." & vbCrLf & vbCrLf & _
               "«” ⁄·«„«  ÃœÌœ…: " & m_created & vbCrLf & _
               "«” ⁄·«„«  „Õœ¯À…: " & m_updated & vbCrLf & vbCrLf & _
               "«·ŒÿÊ… «· «·Ì…: ‘€¯· TestQueries", vbInformation + MSG_RTL, "BuildQueries"
        BuildQueries = True
    Else
        MsgBox "›‘· ≈‰‘«¡ " & m_failed & " «” ⁄·«„:" & vbCrLf & vbCrLf & Left$(m_report, 900), _
               vbExclamation + MSG_RTL, "BuildQueries"
    End If
End Function

Public Function TestQueries() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, blocker As String, slowDays As Long

    On Error GoTo EH
    Calendar = vbCalGreg
    m_passed = 0: m_failed = 0: m_report = ""
    Set m_db = CurrentDb

    blocker = ExistingDataTable()
    If Len(blocker) > 0 Then
        Call ResultBox("Ì⁄„· Â–« «·«Œ »«— ⁄·Ï ﬁ«⁄œ… »œÊ‰ Õ—ﬂ«  ›ﬁÿ° ·√‰ ‰ «∆ÃÂ √—ﬁ«„ „Õœœ… „”»ﬁ«." & _
               vbCrLf & "ÌÊÃœ »Ì«‰«  ›Ì «·ÃœÊ·: " & blocker, vbExclamation + MSG_RTL, "TestQueries")
        Exit Function
    End If

    Debug.Print "=== TestQueries  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    slowDays = ScalarLong("SELECT SlowMovingDays FROM Settings")
    Set m_ids = New Collection
    Set m_keys = New Collection
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True

    m_db.Execute "UPDATE [Settings] SET [SlowMovingDays] = " & TEST_SLOW_MOVING_DAYS, dbFailOnError
    LoadFixture
    SetPeriod DateAdd("d", -PERIOD_START_DAYS_AGO, Date), Date

    CheckQueriesOpen
    RunChecks
    RunCorruptionChecks

    ws.Rollback
    inTrans = False
    CleanUpAfterTest slowDays
    ClearQueryParams

    Debug.Print "--- ‰ÃÕ: " & m_passed & " | ›‘·: " & m_failed & " ( „ «· —«Ã⁄ ⁄‰ »Ì«‰«  «·«Œ »«—)"
    If m_failed = 0 Then
        Call ResultBox("Ã„Ì⁄ «Œ »«—«  «·«” ⁄·«„«  ‰«ÃÕ… (" & m_passed & " «Œ »«—«)." & vbCrLf & _
               "«·√—ﬁ«„ „ÿ«»ﬁ… ··Õ”«»«  «·ÌœÊÌ…° Ê·„  ı —ﬂ √Ì »Ì«‰«  «Œ »«—.", _
               vbInformation + MSG_RTL, "TestQueries")
        TestQueries = True
    Else
        Call ResultBox("‰ÃÕ " & m_passed & " Ê›‘· " & m_failed & ":" & vbCrLf & vbCrLf & _
               Left$(m_report, 900), vbExclamation + MSG_RTL, "TestQueries")
    End If
    Exit Function

EH:
    Dim errText As String
    errText = "Œÿ√ €Ì— „ Êﬁ⁄ " & Err.Number & ": " & Err.Description
    Debug.Print errText
    On Error Resume Next
    If inTrans Then ws.Rollback
    CleanUpAfterTest slowDays
    ClearQueryParams
    Call ResultBox(errText & vbCrLf & " „ «· —«Ã⁄ ⁄‰ »Ì«‰«  «·«Œ »«—.", vbCritical + MSG_RTL, "TestQueries")
End Function

Private Sub ResultBox(ByVal Text As String, ByVal Style As Long, Optional ByVal Title As String = "")
    ' Through modCommon.TestMsg when it is installed (RunAllTests collects the results),
    ' otherwise a plain message box: this module is installed before modCommon.
    On Error GoTo Plain
    Application.Run "TestMsg", Text, Style, Title
    Exit Sub
Plain:
    MsgBox Text, Style, Title
End Sub

Public Sub DropQueries()
    ' DEVELOPMENT ONLY - deletes the queries created by BuildQueries.
    Dim db As DAO.Database, qName As Variant, removed As Long
    If InputBox("”Ì „ Õ–› «” ⁄·«„«  «·‰Ÿ«„ («·»Ì«‰«  ·«  ıÕ–›)." & vbCrLf & _
                "·· √ﬂÌœ «ﬂ » DELETE", "DropQueries") <> "DELETE" Then Exit Sub
    Set db = CurrentDb
    For Each qName In Split(QUERY_NAMES, ",")
        If QueryExists(db, CStr(qName)) Then
            db.QueryDefs.Delete CStr(qName)
            removed = removed + 1
        End If
    Next
    Application.RefreshDatabaseWindow
    MsgBox " „ Õ–› " & removed & " «” ⁄·«„.", vbInformation + MSG_RTL
End Sub

'------------------------------------------------------------------------------
' Building
'------------------------------------------------------------------------------
Private Sub SaveQuery(ByVal QueryName As String, ByVal Description As String, ByVal Sql As String)
    Dim qdf As DAO.QueryDef
    On Error GoTo EH
    Sql = Tr(Sql)                                   ' the captions and texts of an English file (modLang)
    If QueryExists(m_db, QueryName) Then
        Set qdf = m_db.QueryDefs(QueryName)
        qdf.SQL = Sql
        m_updated = m_updated + 1
        Debug.Print "  ~ " & QueryName
    Else
        Set qdf = m_db.CreateQueryDef(QueryName, Sql)
        m_created = m_created + 1
        Debug.Print "  + " & QueryName
    End If
    SetProp qdf, "Description", dbText, Description
    Exit Sub
EH:
    Fail QueryName & ": Œÿ√ " & Err.Number & " - " & Err.Description
End Sub

Private Sub SetProp(ByVal obj As Object, ByVal PropName As String, _
                    ByVal PropType As Integer, ByVal PropValue As Variant)
    Dim prp As Object
    On Error Resume Next
    Set prp = obj.Properties(PropName)
    On Error GoTo 0
    If prp Is Nothing Then
        obj.Properties.Append obj.CreateProperty(PropName, PropType, PropValue)
    Else
        prp.Value = PropValue
    End If
End Sub

'------------------------------------------------------------------------------
' Testing
'------------------------------------------------------------------------------
Private Function ExistingDataTable() As String
    Dim t As Variant
    For Each t In Array("SalesInvoices", "SalesReturns", "PurchaseInvoices", "PurchaseReturns", _
                        "CustomerPayments", "SupplierPayments", "Expenses", _
                        "InventoryTransactions", "StockCounts", "Products", "Suppliers")
        If ScalarLong("SELECT COUNT(*) FROM [" & t & "]") > 0 Then
            ExistingDataTable = CStr(t)
            Exit Function
        End If
    Next
    If ScalarLong("SELECT COUNT(*) FROM [Customers]") > 1 Then ExistingDataTable = "Customers"
End Function

Private Sub CheckQueriesOpen()
    Dim qName As Variant, rs As DAO.Recordset, opened As Long
    SetQueryParam "CustomerID", CLng(R("C2"))
    SetQueryParam "SupplierID", CLng(R("S1"))
    SetQueryParam "ProductID", CLng(R("P2"))
    For Each qName In Split(QUERY_NAMES, ",")
        On Error Resume Next
        Set rs = m_db.OpenRecordset("SELECT * FROM [" & qName & "]", dbOpenSnapshot)
        If Err.Number <> 0 Then
            Fail "«·«” ⁄·«„ " & qName & " ·« Ì⁄„·: " & Err.Number & " - " & Err.Description
            Err.Clear
        Else
            rs.Close
            opened = opened + 1
        End If
        On Error GoTo 0
    Next
    Call Record(opened = UBound(Split(QUERY_NAMES, ",")) + 1, _
                "ﬂ· «·«” ⁄·«„«  (" & opened & ")  ⁄„· »œÊ‰ √Œÿ«¡")
End Sub

Private Sub Chk(ByVal Label As String, ByVal Sql As String, ByVal Expected As Double)
    Dim rs As DAO.Recordset, actual As Variant
    On Error GoTo EH
    Set rs = m_db.OpenRecordset(Sql, dbOpenSnapshot)
    If rs.EOF Then
        actual = Null
    Else
        actual = rs(0).Value
    End If
    rs.Close
    If IsNull(actual) Then
        Fail Label & ": ·«  ÊÃœ ‰ ÌÃ… («·„ Êﬁ⁄ " & Expected & ")"
    ElseIf Abs(CDbl(actual) - Expected) < 0.005 Then
        m_passed = m_passed + 1
        Debug.Print "[OK] " & Label & " = " & actual
    Else
        Fail Label & ": «·‰ ÌÃ… " & actual & " Ê«·„ Êﬁ⁄ " & Expected
    End If
    Exit Sub
EH:
    Fail Label & ": Œÿ√ " & Err.Number & " - " & Err.Description
End Sub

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

Private Sub Ins(ByVal Key As String, ByVal TableName As String, ByVal PkField As String, _
                ByVal Sql As String)
    m_db.Execute Sql, dbFailOnError
    m_ids.Add ScalarLong("SELECT @@IDENTITY"), Key
    m_keys.Add TableName & "|" & PkField & "|" & Key
End Sub

Private Function R(ByVal Key As String) As String
    R = CStr(m_ids(Key))
End Function

Private Function D(ByVal DaysAgo As Long, ByVal HourOfDay As Long) As String
    ' Access SQL date literal, always Gregorian (Saudi PCs may default to Hijri).
    D = "#" & Format$(DateAdd("d", -DaysAgo, Date) + TimeSerial(HourOfDay, 0, 0), _
                      "yyyy-mm-dd hh:nn:ss") & "#"
End Function

Private Sub CleanUpAfterTest(ByVal SlowMovingDays As Long)
    ' Safety net: normally the rollback already removed everything.
    Dim i As Long, parts() As String
    On Error Resume Next
    If m_keys Is Nothing Then Exit Sub
    If ScalarLong("SELECT COUNT(*) FROM [Products] WHERE Left([ProductCode], 5) = 'TEST-'") > 0 Then
        Debug.Print " ‰»ÌÂ: ·„ Ì‘„· «· —«Ã⁄ ﬂ· «·Ãœ«Ê·° Ì „ Õ–› »Ì«‰«  «·«Œ »«— ÌœÊÌ«."
        For i = m_keys.Count To 1 Step -1
            parts = Split(m_keys(i), "|")
            m_db.Execute "DELETE FROM [" & parts(0) & "] WHERE [" & parts(1) & "] = " & _
                         m_ids(parts(2)), dbFailOnError
        Next
    End If
    If SlowMovingDays > 0 Then
        m_db.Execute "UPDATE [Settings] SET [SlowMovingDays] = " & SlowMovingDays, dbFailOnError
    End If
End Sub

'------------------------------------------------------------------------------
' Helpers
'------------------------------------------------------------------------------
Private Function QueryExists(ByVal db As DAO.Database, ByVal QueryName As String) As Boolean
    Dim qdf As DAO.QueryDef
    For Each qdf In db.QueryDefs
        If StrComp(qdf.Name, QueryName, vbTextCompare) = 0 Then
            QueryExists = True
            Exit Function
        End If
    Next
End Function

Private Function ScalarLong(ByVal Sql As String) As Long
    Dim rs As DAO.Recordset
    Set rs = m_db.OpenRecordset(Sql, dbOpenSnapshot)
    If Not rs.EOF Then ScalarLong = Nz(rs(0), 0)
    rs.Close
End Function

'------------------------------------------------------------------------------
' Generated: test fixture, checks and corruption checks
'------------------------------------------------------------------------------
Private Sub LoadFixture()
    Ins "BOXM", "CashBoxes", "CashBoxID", _
        "INSERT INTO [CashBoxes] ([BoxName], [BoxType], [OpeningBalance], [OpeningDate]) VALUES ('TEST «·Œ“Ì‰…', 'MAIN', 10000, " & D(60, 0) & ")"
    Ins "BOXC", "CashBoxes", "CashBoxID", _
        "INSERT INTO [CashBoxes] ([BoxName], [BoxType], [OpeningBalance], [OpeningDate]) VALUES ('TEST ’‰œÊﬁ ﬂ«‘Ì—', 'CASHIER', 500, " & D(60, 0) & ")"
    Ins "S1", "Suppliers", "SupplierID", _
        "INSERT INTO [Suppliers] ([SupplierName], [OpeningBalance], [CurrentBalance], [CreatedAt]) VALUES ('TEST „Ê—œ', 0, 2855, " & D(120, 0) & ")"
    Ins "C2", "Customers", "CustomerID", _
        "INSERT INTO [Customers] ([CustomerName], [OpeningBalance], [CurrentBalance], [AllowCredit], [CreatedAt]) VALUES ('TEST ⁄„Ì· ¬Ã·', 50, 164, True, " & D(90, 0) & ")"
    Ins "CAT2", "Categories", "CategoryID", _
        "INSERT INTO [Categories] ([CategoryName]) VALUES ('TEST „Ê«œ €–«∆Ì…')"
    Ins "P1", "Products", "ProductID", _
        "INSERT INTO [Products] ([ProductCode], [ProductName], [CategoryID], [UnitID], [PurchasePrice], [AverageCost], [SellingPrice], [CurrentQuantity], [MinimumQuantity], [SupplierID], [CreatedAt]) VALUES ('TEST-P1', 'TEST „‰ Ã 1', 1, 1, 60, 60, 115, 83, 5, " & R("S1") & ", " & D(120, 0) & ")"
    Ins "P2", "Products", "ProductID", _
        "INSERT INTO [Products] ([ProductCode], [ProductName], [CategoryID], [UnitID], [PurchasePrice], [AverageCost], [SellingPrice], [CurrentQuantity], [MinimumQuantity], [SupplierID], [CreatedAt]) VALUES ('TEST-P2', 'TEST „‰ Ã 2', " & R("CAT2") & ", 1, 10, 10, 23, 186, 200, " & R("S1") & ", " & D(120, 0) & ")"
    Ins "P3", "Products", "ProductID", _
        "INSERT INTO [Products] ([ProductCode], [ProductName], [CategoryID], [UnitID], [PurchasePrice], [AverageCost], [SellingPrice], [CurrentQuantity], [MinimumQuantity], [CreatedAt]) VALUES ('TEST-P3', 'TEST „‰ Ã 3', 1, 1, 10, 10, 20, 20, 0, " & D(120, 0) & ")"
    Ins "T1", "InventoryTransactions", "TransactionID", _
        "INSERT INTO [InventoryTransactions] ([TransactionDate], [ProductID], [TransactionTypeID], [Quantity], [UnitCost], [QuantityAfter], [ReferenceType], [ReferenceID], [ReferenceNumber], [EmployeeID]) VALUES (" & D(60, 8) & ", " & R("P3") & ", 8, 20, 10, 20, 'MANUAL', Null, 'TEST-OPEN', 1)"
    Ins "PUR1", "PurchaseInvoices", "PurchaseInvoiceID", _
        "INSERT INTO [PurchaseInvoices] ([InvoiceNumber], [SupplierInvoiceNo], [InvoiceDate], [SupplierID], [EmployeeID], [PaymentType], [PaymentMethodID], [SubTotal], [Discount], [TaxableAmount], [Tax], [TotalAmount], [PaidAmount], [RemainingAmount], [CashBoxID]) VALUES ('TEST-PUR-1', 'S-100', " & D(50, 9) & ", " & R("S1") & ", 1, 'CREDIT', 1, 8000, 0, 8000, 1200, 9200, 5000, 4200, " & R("BOXM") & ")"
    Ins "PUR1L1", "PurchaseInvoiceDetails", "PurchaseDetailID", _
        "INSERT INTO [PurchaseInvoiceDetails] ([PurchaseInvoiceID], [LineNumber], [ProductID], [Quantity], [UnitCost], [Discount], [NetAmount], [VATRate], [Tax], [LineTotal]) VALUES (" & R("PUR1") & ", 1, " & R("P1") & ", 100, 60, 0, 6000, 0.15, 900, 6900)"
    Ins "PUR1L2", "PurchaseInvoiceDetails", "PurchaseDetailID", _
        "INSERT INTO [PurchaseInvoiceDetails] ([PurchaseInvoiceID], [LineNumber], [ProductID], [Quantity], [UnitCost], [Discount], [NetAmount], [VATRate], [Tax], [LineTotal]) VALUES (" & R("PUR1") & ", 2, " & R("P2") & ", 200, 10, 0, 2000, 0.15, 300, 2300)"
    Ins "T2", "InventoryTransactions", "TransactionID", _
        "INSERT INTO [InventoryTransactions] ([TransactionDate], [ProductID], [TransactionTypeID], [Quantity], [UnitCost], [QuantityAfter], [ReferenceType], [ReferenceID], [ReferenceNumber], [EmployeeID]) VALUES (" & D(50, 9) & ", " & R("P1") & ", 1, 100, 60, 100, 'PURCHASE', " & R("PUR1") & ", 'TEST-PUR-1', 1)"
    Ins "T3", "InventoryTransactions", "TransactionID", _
        "INSERT INTO [InventoryTransactions] ([TransactionDate], [ProductID], [TransactionTypeID], [Quantity], [UnitCost], [QuantityAfter], [ReferenceType], [ReferenceID], [ReferenceNumber], [EmployeeID]) VALUES (" & D(50, 9) & ", " & R("P2") & ", 1, 200, 10, 200, 'PURCHASE', " & R("PUR1") & ", 'TEST-PUR-1', 1)"
    Ins "INV0", "SalesInvoices", "SalesInvoiceID", _
        "INSERT INTO [SalesInvoices] ([InvoiceNumber], [InvoiceDate], [CustomerID], [EmployeeID], [PaymentType], [PaymentMethodID], [SubTotal], [Discount], [TaxableAmount], [Tax], [TotalAmount], [PaidAmount], [RemainingAmount], [AmountTendered], [ChangeDue], [CashBoxID]) VALUES ('TEST-INV-0', " & D(45, 10) & ", 1, 1, 'CASH', 1, 100, 0, 100, 15, 115, 115, 0, 115, 0, " & R("BOXC") & ")"
    Ins "INV0L1", "SalesInvoiceDetails", "SalesDetailID", _
        "INSERT INTO [SalesInvoiceDetails] ([SalesInvoiceID], [LineNumber], [ProductID], [Quantity], [UnitPrice], [Discount], [NetAmount], [VATRate], [Tax], [LineTotal], [UnitCost]) VALUES (" & R("INV0") & ", 1, " & R("P2") & ", 5, 20, 0, 100, 0.15, 15, 115, 10)"
    Ins "T4", "InventoryTransactions", "TransactionID", _
        "INSERT INTO [InventoryTransactions] ([TransactionDate], [ProductID], [TransactionTypeID], [Quantity], [UnitCost], [QuantityAfter], [ReferenceType], [ReferenceID], [ReferenceNumber], [EmployeeID]) VALUES (" & D(45, 10) & ", " & R("P2") & ", 2, -5, 10, 195, 'SALE', " & R("INV0") & ", 'TEST-INV-0', 1)"
    Ins "INV1", "SalesInvoices", "SalesInvoiceID", _
        "INSERT INTO [SalesInvoices] ([InvoiceNumber], [InvoiceDate], [CustomerID], [EmployeeID], [PaymentType], [PaymentMethodID], [SubTotal], [Discount], [TaxableAmount], [Tax], [TotalAmount], [PaidAmount], [RemainingAmount], [AmountTendered], [ChangeDue], [CashBoxID]) VALUES ('TEST-INV-1', " & D(10, 11) & ", 1, 1, 'CASH', 1, 1000, 0, 1000, 150, 1150, 1150, 0, 1200, 50, " & R("BOXC") & ")"
    Ins "INV1L1", "SalesInvoiceDetails", "SalesDetailID", _
        "INSERT INTO [SalesInvoiceDetails] ([SalesInvoiceID], [LineNumber], [ProductID], [Quantity], [UnitPrice], [Discount], [NetAmount], [VATRate], [Tax], [LineTotal], [UnitCost]) VALUES (" & R("INV1") & ", 1, " & R("P1") & ", 10, 100, 0, 1000, 0.15, 150, 1150, 60)"
    Ins "T5", "InventoryTransactions", "TransactionID", _
        "INSERT INTO [InventoryTransactions] ([TransactionDate], [ProductID], [TransactionTypeID], [Quantity], [UnitCost], [QuantityAfter], [ReferenceType], [ReferenceID], [ReferenceNumber], [EmployeeID]) VALUES (" & D(10, 11) & ", " & R("P1") & ", 2, -10, 60, 90, 'SALE', " & R("INV1") & ", 'TEST-INV-1', 1)"
    Ins "INV2", "SalesInvoices", "SalesInvoiceID", _
        "INSERT INTO [SalesInvoices] ([InvoiceNumber], [InvoiceDate], [CustomerID], [EmployeeID], [PaymentType], [PaymentMethodID], [SubTotal], [Discount], [TaxableAmount], [Tax], [TotalAmount], [PaidAmount], [RemainingAmount], [AmountTendered], [ChangeDue], [CashBoxID]) VALUES ('TEST-INV-2', " & D(5, 12) & ", " & R("C2") & ", 1, 'CREDIT', 1, 400, 0, 400, 60, 460, 100, 360, 100, 0, " & R("BOXC") & ")"
    Ins "INV2L1", "SalesInvoiceDetails", "SalesDetailID", _
        "INSERT INTO [SalesInvoiceDetails] ([SalesInvoiceID], [LineNumber], [ProductID], [Quantity], [UnitPrice], [Discount], [NetAmount], [VATRate], [Tax], [LineTotal], [UnitCost]) VALUES (" & R("INV2") & ", 1, " & R("P1") & ", 2, 100, 0, 200, 0.15, 30, 230, 60)"
    Ins "INV2L2", "SalesInvoiceDetails", "SalesDetailID", _
        "INSERT INTO [SalesInvoiceDetails] ([SalesInvoiceID], [LineNumber], [ProductID], [Quantity], [UnitPrice], [Discount], [NetAmount], [VATRate], [Tax], [LineTotal], [UnitCost]) VALUES (" & R("INV2") & ", 2, " & R("P2") & ", 10, 20, 0, 200, 0.15, 30, 230, 10)"
    Ins "T6", "InventoryTransactions", "TransactionID", _
        "INSERT INTO [InventoryTransactions] ([TransactionDate], [ProductID], [TransactionTypeID], [Quantity], [UnitCost], [QuantityAfter], [ReferenceType], [ReferenceID], [ReferenceNumber], [EmployeeID]) VALUES (" & D(5, 12) & ", " & R("P1") & ", 2, -2, 60, 88, 'SALE', " & R("INV2") & ", 'TEST-INV-2', 1)"
    Ins "T7", "InventoryTransactions", "TransactionID", _
        "INSERT INTO [InventoryTransactions] ([TransactionDate], [ProductID], [TransactionTypeID], [Quantity], [UnitCost], [QuantityAfter], [ReferenceType], [ReferenceID], [ReferenceNumber], [EmployeeID]) VALUES (" & D(5, 12) & ", " & R("P2") & ", 2, -10, 10, 185, 'SALE', " & R("INV2") & ", 'TEST-INV-2', 1)"
    Ins "PAY1", "SupplierPayments", "PaymentID", _
        "INSERT INTO [SupplierPayments] ([PaymentNumber], [SupplierID], [PaymentDate], [Amount], [PaymentMethodID], [EmployeeID]) VALUES ('TEST-PAY-1', " & R("S1") & ", " & D(4, 10) & ", 1000, 3, 1)"
    Ins "RCV1", "CustomerPayments", "PaymentID", _
        "INSERT INTO [CustomerPayments] ([PaymentNumber], [CustomerID], [PaymentDate], [Amount], [PaymentMethodID], [EmployeeID], [CashBoxID]) VALUES ('TEST-RCV-1', " & R("C2") & ", " & D(3, 10) & ", 200, 1, 1, " & R("BOXC") & ")"
    Ins "CRN1", "SalesReturns", "SalesReturnID", _
        "INSERT INTO [SalesReturns] ([ReturnNumber], [ReturnDate], [SalesInvoiceID], [CustomerID], [EmployeeID], [Reason], [RefundType], [SubTotal], [Discount], [TaxableAmount], [Tax], [TotalAmount], [RefundedAmount]) VALUES ('TEST-CRN-1', " & D(2, 13) & ", " & R("INV2") & ", " & R("C2") & ", 1, 'TEST ≈—Ã«⁄ «·⁄„Ì·', 'CREDIT', 40, 0, 40, 6, 46, 0)"
    Ins "CRN1L1", "SalesReturnDetails", "ReturnDetailID", _
        "INSERT INTO [SalesReturnDetails] ([SalesReturnID], [SalesDetailID], [ProductID], [Quantity], [UnitPrice], [Discount], [NetAmount], [VATRate], [Tax], [LineTotal], [UnitCost], [ReturnToStock]) VALUES (" & R("CRN1") & ", " & R("INV2L2") & ", " & R("P2") & ", 2, 20, 0, 40, 0.15, 6, 46, 10, True)"
    Ins "T8", "InventoryTransactions", "TransactionID", _
        "INSERT INTO [InventoryTransactions] ([TransactionDate], [ProductID], [TransactionTypeID], [Quantity], [UnitCost], [QuantityAfter], [ReferenceType], [ReferenceID], [ReferenceNumber], [EmployeeID]) VALUES (" & D(2, 13) & ", " & R("P2") & ", 4, 2, 10, 187, 'SALES_RETURN', " & R("CRN1") & ", 'TEST-CRN-1', 1)"
    Ins "PRT1", "PurchaseReturns", "PurchaseReturnID", _
        "INSERT INTO [PurchaseReturns] ([ReturnNumber], [ReturnDate], [PurchaseInvoiceID], [SupplierID], [EmployeeID], [Reason], [RefundType], [SubTotal], [Discount], [TaxableAmount], [Tax], [TotalAmount], [RefundedAmount]) VALUES ('TEST-PRT-1', " & D(1, 10) & ", " & R("PUR1") & ", " & R("S1") & ", 1, 'TEST ⁄Ì» „’‰⁄Ì', 'CREDIT', 300, 0, 300, 45, 345, 0)"
    Ins "PRT1L1", "PurchaseReturnDetails", "PurchaseReturnDetailID", _
        "INSERT INTO [PurchaseReturnDetails] ([PurchaseReturnID], [PurchaseDetailID], [ProductID], [Quantity], [UnitCost], [Discount], [NetAmount], [VATRate], [Tax], [LineTotal]) VALUES (" & R("PRT1") & ", " & R("PUR1L1") & ", " & R("P1") & ", 5, 60, 0, 300, 0.15, 45, 345)"
    Ins "T9", "InventoryTransactions", "TransactionID", _
        "INSERT INTO [InventoryTransactions] ([TransactionDate], [ProductID], [TransactionTypeID], [Quantity], [UnitCost], [QuantityAfter], [ReferenceType], [ReferenceID], [ReferenceNumber], [EmployeeID]) VALUES (" & D(1, 10) & ", " & R("P1") & ", 3, -5, 60, 83, 'PURCHASE_RETURN', " & R("PRT1") & ", 'TEST-PRT-1', 1)"
    Ins "T10", "InventoryTransactions", "TransactionID", _
        "INSERT INTO [InventoryTransactions] ([TransactionDate], [ProductID], [TransactionTypeID], [Quantity], [UnitCost], [QuantityAfter], [ReferenceType], [ReferenceID], [ReferenceNumber], [EmployeeID]) VALUES (" & D(1, 15) & ", " & R("P2") & ", 6, -1, 10, 186, 'MANUAL', Null, 'TEST-ADJ-1', 1)"
    Ins "CNT1", "StockCounts", "StockCountID", _
        "INSERT INTO [StockCounts] ([CountNumber], [CountDate], [Status], [EmployeeID]) VALUES ('TEST-CNT-1', " & D(1, 18) & ", 'OPEN', 1)"
    Ins "CNT1L1", "StockCountDetails", "StockCountDetailID", _
        "INSERT INTO [StockCountDetails] ([StockCountID], [ProductID], [SystemQuantity], [ActualQuantity], [Difference], [UnitCost], [DifferenceValue]) VALUES (" & R("CNT1") & ", " & R("P1") & ", 83, 80, -3, 60, -180)"
    Ins "CNT1L2", "StockCountDetails", "StockCountDetailID", _
        "INSERT INTO [StockCountDetails] ([StockCountID], [ProductID], [SystemQuantity], [ActualQuantity], [Difference], [UnitCost], [DifferenceValue]) VALUES (" & R("CNT1") & ", " & R("P2") & ", 186, Null, 0, 10, 0)"
    Ins "EXP1", "Expenses", "ExpenseID", _
        "INSERT INTO [Expenses] ([ExpenseNumber], [ExpenseDate], [ExpenseTypeID], [Amount], [Tax], [TotalAmount], [PaymentMethodID], [Description], [EmployeeID], [CashBoxID]) VALUES ('TEST-EXP-1', " & D(6, 0) & ", 2, 200, 30, 230, 1, 'TEST ﬂÂ—»«¡', 1, " & R("BOXC") & ")"
    Ins "EXP2", "Expenses", "ExpenseID", _
        "INSERT INTO [Expenses] ([ExpenseNumber], [ExpenseDate], [ExpenseTypeID], [Amount], [Tax], [TotalAmount], [PaymentMethodID], [Description], [EmployeeID]) VALUES ('TEST-EXP-2', " & D(40, 0) & ", 1, 1000, 0, 1000, 3, 'TEST ≈ÌÃ«—', 1)"
    Ins "EXPV", "Expenses", "ExpenseID", _
        "INSERT INTO [Expenses] ([ExpenseNumber], [ExpenseDate], [ExpenseTypeID], [Amount], [Tax], [TotalAmount], [PaymentMethodID], [Description], [EmployeeID]) VALUES ('TEST-EXP-V', " & D(35, 0) & ", 9, 50, 0, 50, 1, 'TEST ‰À—Ì« ', 1)"
    Ins "V1", "CashVouchers", "CashVoucherID", _
        "INSERT INTO [CashVouchers] ([VoucherNumber], [VoucherDate], [VoucherType], [CashBoxID], [Category], [Amount], [PartyName], [ExpenseID], [EmployeeID]) VALUES ('TEST-COT-1', " & D(35, 12) & ", 'OUT', " & R("BOXC") & ", 'EXPENSE', 50, 'TEST „Õ·', " & R("EXPV") & ", 1)"
    Ins "CL1", "CashClosings", "ClosingID", _
        "INSERT INTO [CashClosings] ([ClosingNumber], [ClosingDate], [CashBoxID], [EmployeeID], [OpeningBalance], [CashIn], [CashOut], [ExpectedBalance], [CountedAmount], [Difference], [Destination], [ToCashBoxID], [TransferAmount], [KeptAmount]) VALUES ('TEST-CLS-1', " & D(4, 18) & ", " & R("BOXC") & ", 1, 0, 1865, 280, 1585, 1570, -15, 'MAIN', " & R("BOXM") & ", 1000, 570)"
    Ins "V2", "CashVouchers", "CashVoucherID", _
        "INSERT INTO [CashVouchers] ([VoucherNumber], [VoucherDate], [VoucherType], [CashBoxID], [Category], [Amount], [ClosingID], [EmployeeID]) VALUES ('TEST-COT-2', " & D(4, 18) & ", 'OUT', " & R("BOXC") & ", 'SHORTAGE', 15, " & R("CL1") & ", 1)"
    Ins "V3", "CashVouchers", "CashVoucherID", _
        "INSERT INTO [CashVouchers] ([VoucherNumber], [VoucherDate], [VoucherType], [CashBoxID], [ToCashBoxID], [Category], [Amount], [ClosingID], [EmployeeID]) VALUES ('TEST-TRF-1', " & D(4, 18) & ", 'TRANSFER', " & R("BOXC") & ", " & R("BOXM") & ", 'TRANSFER', 1000, " & R("CL1") & ", 1)"
    Ins "V4", "CashVouchers", "CashVoucherID", _
        "INSERT INTO [CashVouchers] ([VoucherNumber], [VoucherDate], [VoucherType], [CashBoxID], [Category], [Amount], [PartyName], [EmployeeID]) VALUES ('TEST-CIN-1', " & D(2, 9) & ", 'IN', " & R("BOXM") & ", 'OWNER', 2000, 'TEST «·„«·ﬂ', 1)"
    Ins "V5", "CashVouchers", "CashVoucherID", _
        "INSERT INTO [CashVouchers] ([VoucherNumber], [VoucherDate], [VoucherType], [CashBoxID], [Category], [Amount], [PartyName], [EmployeeID]) VALUES ('TEST-COT-3', " & D(1, 12) & ", 'OUT', " & R("BOXM") & ", 'OWNER', 300, 'TEST «·„«·ﬂ', 1)"
    Ins "MJ1", "ManualEntries", "ManualEntryID", _
        "INSERT INTO [ManualEntries] ([EntryNumber], [EntryDate], [Description], [TotalAmount], [EmployeeID]) VALUES ('TEST-MJ-1', " & D(3, 0) & ", 'TEST —Ê« » «·‘Â— «·„” Õﬁ…', 3000, 1)"
    Ins "MJ1A", "ManualEntryLines", "ManualLineID", _
        "INSERT INTO [ManualEntryLines] ([ManualEntryID], [LineNumber], [AccountCode], [Debit], [Credit]) VALUES (" & R("MJ1") & ", 1, 5500, 3000, 0)"
    Ins "MJ1B", "ManualEntryLines", "ManualLineID", _
        "INSERT INTO [ManualEntryLines] ([ManualEntryID], [LineNumber], [AccountCode], [Debit], [Credit], [LineText]) VALUES (" & R("MJ1") & ", 2, 2310, 0, 2500, 'TEST ’«›Ì «·—Ê« »')"
    Ins "MJ1C", "ManualEntryLines", "ManualLineID", _
        "INSERT INTO [ManualEntryLines] ([ManualEntryID], [LineNumber], [AccountCode], [Debit], [Credit]) VALUES (" & R("MJ1") & ", 3, 2320, 0, 500)"
End Sub

Private Sub RunChecks()
    Chk "—’Ìœ «·„‰ Ã 1 = 100 ‘—«¡ - 10 - 2 »Ì⁄ - 5 „— Ã⁄ ‘—«¡ = 83", _
        "SELECT CurrentQuantity FROM StockBalanceQuery WHERE ProductID = " & R("P1"), 83
    Chk "—’Ìœ «·„‰ Ã 1 „‰ œ› — «·Õ—ﬂ«  = 83", _
        "SELECT LedgerQuantity FROM StockBalanceQuery WHERE ProductID = " & R("P1"), 83
    Chk "—’Ìœ «·„‰ Ã 2 = 200 - 5 - 10 + 2 - 1 = 186", _
        "SELECT LedgerQuantity FROM StockBalanceQuery WHERE ProductID = " & R("P2"), 186
    Chk "·«  ÊÃœ ›—Êﬁ«  »Ì‰ «·ﬂ„Ì… «·„”Ã·… Ê«·Õ—ﬂ« ", _
        "SELECT COUNT(*) FROM StockBalanceQuery WHERE QuantityMismatch <> 0", 0
    Chk "ﬁÌ„… „Œ“Ê‰ «·„‰ Ã 1 »«· ﬂ·›… = 83 ◊ 60", _
        "SELECT StockCostValue FROM StockBalanceQuery WHERE ProductID = " & R("P1"), 4980
    Chk "„‰Œ›÷ «·„Œ“Ê‰: „‰ Ã Ê«Õœ ›ﬁÿ", _
        "SELECT COUNT(*) FROM LowStockQuery", 1
    Chk "„‰Œ›÷ «·„Œ“Ê‰: «·„‰ Ã 2 (186 <= 200)", _
        "SELECT ShortageQty FROM LowStockQuery WHERE ProductID = " & R("P2"), 14
    Chk "ÿ»«⁄… ›« Ê—… «·‘—«¡: ”ÿ—«‰", _
        "SELECT COUNT(*) FROM qryPurchaseDocPrint WHERE DocKind = 'PURCHASE' AND DocID = " & R("PUR1"), 2
    Chk "ÿ»«⁄… „— Ã⁄ «·‘—«¡: —ﬁ„ «·”ÿ— «·√’·Ì Ê—ﬁ„ «·›« Ê—… «·√’·Ì…", _
        "SELECT COUNT(*) FROM qryPurchaseDocPrint WHERE DocKind = 'RETURN' AND DocID = " & R("PRT1") & " AND LineNumber = 1 AND OriginalNumber = 'TEST-PUR-1' AND RemainingAmount = 345", 1
    Chk "ÿ»«⁄… ”‰œ «·’—›: «·„»·€ Êÿ—Ìﬁ… «·œ›⁄", _
        "SELECT Amount FROM qryVoucherPrint WHERE DocKind = 'PAYMENT' AND DocID = " & R("PAY1"), 1000
    Chk "ÿ»«⁄… ”‰œ «·ﬁ»÷", _
        "SELECT COUNT(*) FROM qryVoucherPrint WHERE DocKind = 'RECEIPT' AND DocID = " & R("RCV1"), 1
    Chk "«·Ã—œ «·„› ÊÕ: ⁄Ã“ «·„‰ Ã 1 = -3 ◊ 60", _
        "SELECT DifferenceValue FROM StockCountQuery WHERE ProductID = " & R("P1"), -180
    Chk "«·Ã—œ «·„› ÊÕ: ’‰› Ê«Õœ ·„ Ìı⁄œ¯ »⁄œ", _
        "SELECT COUNT(*) FROM StockCountQuery WHERE ActualQuantity Is Null", 1
    Chk "€Ì— «·„ Õ—ﬂ…: „‰ Ã Ê«Õœ", _
        "SELECT COUNT(*) FROM SlowMovingProductsQuery", 1
    Chk "€Ì— «·„ Õ—ﬂ…: «·„‰ Ã 3 »ﬁÌ„… 200", _
        "SELECT StockCostValue FROM SlowMovingProductsQuery WHERE ProductID = " & R("P3"), 200
    Chk "«·„Œ“Ê‰ Õ”» «· ’‰Ì›:  ’‰Ì› ⁄«„ = 83 + 20", _
        "SELECT TotalQuantity FROM StockByCategoryQuery WHERE CategoryID = 1", 103
    Chk "«·„Œ“Ê‰ Õ”» «· ’‰Ì›: ﬁÌ„…  ’‰Ì› ⁄«„ = 4980 + 200", _
        "SELECT StockCostValue FROM StockByCategoryQuery WHERE CategoryID = 1", 5180
    Chk "«·„Œ“Ê‰ Õ”» «· ’‰Ì›: ﬁÌ„… «· ’‰Ì› 2 = 186 ◊ 10", _
        "SELECT StockCostValue FROM StockByCategoryQuery WHERE CategoryID = " & R("CAT2"), 1860
    SetQueryParam "ProductID", CLng(R("P2"))
    Chk "Õ—ﬂ… «·„‰ Ã 2: —’Ìœ √Ê· «·„œ… = 195", _
        "SELECT NetQty FROM ProductMovementQuery WHERE SortKey = 0", 195
    SetQueryParam "ProductID", CLng(R("P2"))
    Chk "Õ—ﬂ… «·„‰ Ã 2: 3 Õ—ﬂ«  + ”ÿ— «·—’Ìœ «·”«»ﬁ", _
        "SELECT COUNT(*) FROM ProductMovementQuery", 4
    SetQueryParam "ProductID", CLng(R("P2"))
    Chk "Õ—ﬂ… «·„‰ Ã 2: «·—’Ìœ «·Œ «„Ì = 186", _
        "SELECT Sum(NetQty) FROM ProductMovementQuery", 186
    Chk "«·„»Ì⁄«  «·ÌÊ„Ì…: ÌÊ„ «·›« Ê—… «·¬Ã·… = 460", _
        "SELECT NetSalesTotal FROM DailySalesQuery WHERE SaleDate = DateValue(" & D(5, 0) & ")", 460
    Chk "«·„»Ì⁄«  «·ÌÊ„Ì…: «·¬Ã· ›Ì ‰›” «·ÌÊ„ = 460", _
        "SELECT CreditSales FROM DailySalesQuery WHERE SaleDate = DateValue(" & D(5, 0) & ")", 460
    Chk "«·„»Ì⁄«  «·ÌÊ„Ì…: ÌÊ„ «·›« Ê—… «·‰ﬁœÌ… = 1150 ‰ﬁœ«", _
        "SELECT CashSales FROM DailySalesQuery WHERE SaleDate = DateValue(" & D(10, 0) & ")", 1150
    Chk "«·„»Ì⁄«  «·ÌÊ„Ì…: ÌÊ„ «·„— Ã⁄ = -46", _
        "SELECT NetSalesTotal FROM DailySalesQuery WHERE SaleDate = DateValue(" & D(2, 0) & ")", -46
    Chk "«·„»Ì⁄«  «·‘Â—Ì…: ’«›Ì ﬂ· «·√‘Â— = 100 + 1000 + 400 - 40", _
        "SELECT Sum(NetSalesExVAT) FROM MonthlySalesQuery", 1460
    Chk "«·„»Ì⁄«  «·‘Â—Ì…: „Ã„· —»Õ ﬂ· «·√‘Â— = 1460 - 850", _
        "SELECT Sum(GrossProfit) FROM MonthlySalesQuery", 610
    Chk "«·„»Ì⁄«  Œ·«· «·› —…: ›« Ê— «‰ Ê„— Ã⁄", _
        "SELECT COUNT(*) FROM SalesByPeriodQuery", 3
    Chk "«·„»Ì⁄«  Œ·«· «·› —…: «·≈Ã„«·Ì = 1150 + 460 - 46", _
        "SELECT Sum(GrossAmount) FROM SalesByPeriodQuery", 1564
    Chk "«·„»Ì⁄«  Õ”» «·„‰ Ã: «·„‰ Ã 1 ’«›Ì ﬂ„Ì… 12", _
        "SELECT NetQty FROM SalesByProductQuery WHERE ProductID = " & R("P1"), 12
    Chk "«·„»Ì⁄«  Õ”» «·„‰ Ã: —»Õ «·„‰ Ã 1 = 1200 - 720", _
        "SELECT GrossProfit FROM SalesByProductQuery WHERE ProductID = " & R("P1"), 480
    Chk "«·„»Ì⁄«  Õ”» «·„‰ Ã: «·„‰ Ã 2 „— Ã⁄ 2", _
        "SELECT QtyReturned FROM SalesByProductQuery WHERE ProductID = " & R("P2"), 2
    Chk "«·„»Ì⁄«  Õ”» «·„‰ Ã: ’«›Ì „»Ì⁄«  «·„‰ Ã 2 = 200 - 40", _
        "SELECT NetSales FROM SalesByProductQuery WHERE ProductID = " & R("P2"), 160
    Chk "«·„»Ì⁄«  Õ”» «· ’‰Ì›: «·„Ã„Ê⁄ = «·„»Ì⁄«  Õ”» «·„‰ Ã", _
        "SELECT (SELECT Sum(CategoryTotal) FROM SalesByCategoryQuery) - (SELECT Sum(SalesTotal) FROM SalesByProductQuery) FROM Settings", 0
    Chk "«·„»Ì⁄«  Õ”» «· ’‰Ì›: ’«›Ì «·ﬂ„Ì… = 12 + 8", _
        "SELECT Sum(CategoryQty) FROM SalesByCategoryQuery", 20
    Chk "«·√ﬂÀ— „»Ì⁄«: «·„‰ Ã 1", _
        "SELECT TOP 1 ProductID FROM BestSellingProductsQuery ORDER BY NetQty DESC, NetSales DESC", CDbl(R("P1"))
    Chk "«·√ﬁ· „»Ì⁄«: «·„‰ Ã 3 (·„ Ìı»⁄)", _
        "SELECT TOP 1 ProductID FROM LeastSellingProductsQuery ORDER BY NetQtySold, ProductName", CDbl(R("P3"))
    Chk "«·„‘ —Ì«  Œ·«· «·› —…: „— Ã⁄ «·‘—«¡ ›ﬁÿ", _
        "SELECT COUNT(*) FROM PurchasesQuery", 1
    Chk "«·„‘ —Ì«  Œ·«· «·› —…: -345", _
        "SELECT Sum(GrossAmount) FROM PurchasesQuery", -345
    Chk "—’Ìœ «·⁄„Ì· «·¬Ã· = 50 + 460 - 100 - 46 - 200", _
        "SELECT Balance FROM CustomerBalanceQuery WHERE CustomerID = " & R("C2"), 164
    Chk "—’Ìœ «·⁄„Ì· «·‰ﬁœÌ = 0", _
        "SELECT Balance FROM CustomerBalanceQuery WHERE CustomerID = 1", 0
    Chk "«·⁄„·«¡ «·„œÌ‰Ê‰: ⁄„Ì· Ê«Õœ", _
        "SELECT COUNT(*) FROM CustomersWithDebtQuery", 1
    SetQueryParam "CustomerID", CLng(R("C2"))
    Chk "ﬂ‘› «·⁄„Ì·: «·—’Ìœ «·”«»ﬁ = 50", _
        "SELECT Debit FROM CustomerStatementQuery WHERE SortKey = 0", 50
    SetQueryParam "CustomerID", CLng(R("C2"))
    Chk "ﬂ‘› «·⁄„Ì·: —’Ìœ ”«»ﬁ + 3 Õ—ﬂ« ", _
        "SELECT COUNT(*) FROM CustomerStatementQuery", 4
    SetQueryParam "CustomerID", CLng(R("C2"))
    Chk "ﬂ‘› «·⁄„Ì·: «·—’Ìœ «·Œ «„Ì = 164", _
        "SELECT Sum(Debit) - Sum(Credit) FROM CustomerStatementQuery", 164
    Chk "—’Ìœ «·„Ê—œ = 9200 - 5000 - 1000 - 345", _
        "SELECT Balance FROM SupplierBalanceQuery WHERE SupplierID = " & R("S1"), 2855
    SetQueryParam "SupplierID", CLng(R("S1"))
    Chk "ﬂ‘› «·„Ê—œ: «·—’Ìœ «·”«»ﬁ = 4200", _
        "SELECT Credit FROM SupplierStatementQuery WHERE SortKey = 0", 4200
    SetQueryParam "SupplierID", CLng(R("S1"))
    Chk "ﬂ‘› «·„Ê—œ: «·—’Ìœ «·Œ «„Ì = 2855", _
        "SELECT Sum(Credit) - Sum(Debit) FROM SupplierStatementQuery", 2855
    Chk "«·„’—Ê›«  Œ·«· «·› —…: „’—Ê› Ê«Õœ", _
        "SELECT COUNT(*) FROM ExpensesQuery", 1
    Chk "«·„’—Ê›«  Œ·«· «·› —…: 230 ‘«„· «·÷—Ì»…", _
        "SELECT Sum(TotalAmount) FROM ExpensesQuery", 230
    Chk "«·„’—Ê›«  Õ”» «·‰Ê⁄: «·ﬂÂ—»«¡ 200", _
        "SELECT AmountExVAT FROM ExpensesByTypeQuery", 200
    Chk "«·√—»«Õ: ’«›Ì «·„»Ì⁄«  = 1000 + 400 - 40", _
        "SELECT NetSales FROM ProfitQuery", 1360
    Chk "«·√—»«Õ:  ﬂ·›… «·„»Ì⁄«  = 600 + 220 - 20", _
        "SELECT CostOfSales FROM ProfitQuery", 800
    Chk "«·√—»«Õ: „Ã„· «·—»Õ = 1360 - 800", _
        "SELECT GrossProfit FROM ProfitQuery", 560
    Chk "«·√—»«Õ: ›—Êﬁ«  «·„Œ“Ê‰ = -10 („‰ Ã  «·›)", _
        "SELECT InventoryAdjustments FROM ProfitQuery", -10
    Chk "«·√—»«Õ: «·„’—Ê›«  = 200", _
        "SELECT TotalExpenses FROM ProfitQuery", 200
    Chk "«·√—»«Õ: ’«›Ì «·—»Õ = 560 - 10 - 200", _
        "SELECT NetProfit FROM ProfitQuery", 350
    Chk "«·÷—Ì»…: ÷—Ì»… «·„Œ—Ã«  = 150 + 60 - 6", _
        "SELECT OutputVAT FROM VatSummaryQuery", 204
    Chk "«·÷—Ì»…: ÷—Ì»… «·„œŒ·«  = -45 („— Ã⁄ ‘—«¡) + 30 („’—Ê›)", _
        "SELECT InputVAT FROM VatSummaryQuery", -15
    Chk "«·÷—Ì»…: «·’«›Ì «·„” Õﬁ = 204 + 15", _
        "SELECT NetVATDue FROM VatSummaryQuery", 219
    Chk "«·≈ﬁ—«— «·÷—Ì»Ì: ÷—Ì»… «·„»Ì⁄«  «·Œ«÷⁄… («·Œ«‰… 1) = ÷—Ì»… «·„Œ—Ã« ", _
        "SELECT SalesStdVAT FROM qryVatReturnTotals", 204
    Chk "«·≈ﬁ—«— «·÷—Ì»Ì: ÷—Ì»… «·„‘ —Ì«  Ê«·„’—Ê›«  («·Œ«‰… 7) = ÷—Ì»… «·„œŒ·« ", _
        "SELECT PurchStdVAT FROM qryVatReturnTotals", -15
    Chk "«·≈ﬁ—«— «·÷—Ì»Ì: ’«›Ì «·„»Ì⁄«  «·Œ«÷⁄… («·Œ«‰… 1 „⁄ «· ⁄œÌ·« ) = ’«›Ì «·„»Ì⁄« ", _
        "SELECT SalesStdAmount + SalesStdAdjust + SalesZeroAmount + SalesZeroAdjust + SalesExemptAmount + SalesExemptAdjust FROM qryVatReturnTotals", 1360
    Chk "ÿ»«⁄… «·›« Ê—… «·¬Ã·…: ”ÿ—«‰", _
        "SELECT COUNT(*) FROM qrySalesDocPrint WHERE DocKind = 'SALE' AND DocID = " & R("INV2"), 2
    Chk "ÿ»«⁄… «·›« Ê—… «·¬Ã·…: „Ã„Ê⁄ «·√”ÿ— = 460", _
        "SELECT Sum(LineTotal) FROM qrySalesDocPrint WHERE DocKind = 'SALE' AND DocID = " & R("INV2"), 460
    Chk "ÿ»«⁄… «·≈‘⁄«— «·œ«∆‰: ”ÿ— Ê«Õœ »ﬁÌ„… 46", _
        "SELECT Sum(LineTotal) FROM qrySalesDocPrint WHERE DocKind = 'RETURN' AND DocID = " & R("CRN1"), 46
    Chk "—’Ìœ ’‰œÊﬁ «·ﬂ«‘Ì— = 500 + 115 + 1150 + 100 + 200 - 230 - 50 - 15 - 1000", _
        "SELECT Balance FROM CashBoxBalanceQuery WHERE CashBoxID = " & R("BOXC"), 770
    Chk "—’Ìœ «·Œ“Ì‰… = 10000 - 5000 + 1000 + 2000 - 300", _
        "SELECT Balance FROM CashBoxBalanceQuery WHERE CashBoxID = " & R("BOXM"), 7700
    Chk "«·’‰«œÌﬁ «·„”Ã·… »œÊ‰ Õ—ﬂ… —’ÌœÂ« ’›—", _
        "SELECT Sum(Balance) FROM CashBoxBalanceQuery WHERE CashBoxID <= 2", 0
    SetQueryParam "CashBoxID", CLng(R("BOXC"))
    Chk "Õ—ﬂ… ’‰œÊﬁ «·ﬂ«‘Ì—: —’Ìœ √Ê· «·„œ… = 500 + 115 - 50", _
        "SELECT AmountIn FROM CashStatementQuery WHERE SortKey = 0", 565
    SetQueryParam "CashBoxID", CLng(R("BOXC"))
    Chk "Õ—ﬂ… ’‰œÊﬁ «·ﬂ«‘Ì—: 6 Õ—ﬂ«  ›Ì «·› —…", _
        "SELECT COUNT(*) FROM CashStatementQuery WHERE SortKey = 1", 6
    SetQueryParam "CashBoxID", CLng(R("BOXC"))
    Chk "Õ—ﬂ… ’‰œÊﬁ «·ﬂ«‘Ì—: —’Ìœ ¬Œ— «·„œ… = 770", _
        "SELECT Sum(AmountIn) - Sum(AmountOut) FROM CashStatementQuery", 770
    SetQueryParam "CashBoxID", CLng(R("BOXM"))
    Chk "Õ—ﬂ… «·Œ“Ì‰…: «· ÕÊÌ· „‰ «·ﬂ«‘Ì— œ«Œ· = 1000", _
        "SELECT AmountIn FROM CashStatementQuery WHERE MoveType = 'TRANSFER_IN'", 1000
    SetQueryParam "CashBoxID", CLng(R("BOXC"))
    Chk "ÌÊ„Ì… ’‰œÊﬁ «·ﬂ«‘Ì— ÌÊ„ «· ’›Ì…: —’Ìœ √Ê· «·ÌÊ„ = 565 + 1150 + 100 - 230", _
        "SELECT OpeningBalance FROM CashDailyQuery WHERE CashDay = DateValue(" & D(4, 0) & ")", 1585
    SetQueryParam "CashBoxID", CLng(R("BOXC"))
    Chk "ÌÊ„Ì… ’‰œÊﬁ «·ﬂ«‘Ì— ÌÊ„ «· ’›Ì…: «·„œ›Ê⁄«  = 15 ⁄Ã“ + 1000  ÕÊÌ·", _
        "SELECT Payments FROM CashDailyQuery WHERE CashDay = DateValue(" & D(4, 0) & ")", 1015
    SetQueryParam "CashBoxID", CLng(R("BOXC"))
    Chk "ÌÊ„Ì… ’‰œÊﬁ «·ﬂ«‘Ì— ÌÊ„ «· ’›Ì…: —’Ìœ ¬Œ— «·ÌÊ„ = 570", _
        "SELECT ClosingBalance FROM CashDailyQuery WHERE CashDay = DateValue(" & D(4, 0) & ")", 570
    SetQueryParam "CashBoxID", CLng(R("BOXC"))
    Chk "ÌÊ„Ì… ’‰œÊﬁ «·ﬂ«‘Ì—: ¬Œ— ÌÊ„ = «·—’Ìœ «·Õ«·Ì", _
        "SELECT ClosingBalance FROM CashDailyQuery WHERE CashDay = DateValue(" & D(3, 0) & ")", 770
    SetQueryParam "CashBoxID", CLng(R("BOXC"))
    Chk " ’›Ì«  «·ﬂ«‘Ì— Œ·«· «·› —…:  ’›Ì… Ê«Õœ… »⁄Ã“ 15", _
        "SELECT Difference FROM CashClosingsQuery", -15
    Chk "ÿ»«⁄… ”‰œ ’—› «·„’—Ê›: ‰Ê⁄ «·„’—Ê›", _
        "SELECT COUNT(*) FROM qryCashVoucherPrint WHERE DocID = " & R("V1") & " AND ExpenseTypeName = '„’—Ê›«  √Œ—Ï'", 1
    Chk "ÿ»«⁄… ”‰œ «· ÕÊÌ·: «·’‰œÊﬁ «·„” ·„", _
        "SELECT COUNT(*) FROM qryCashVoucherPrint WHERE DocID = " & R("V3") & " AND ToBoxName = 'TEST «·Œ“Ì‰…'", 1
    Chk "ﬁÌÊœ Sale: ﬂ· ﬁÌœ „ Ê«“‰", _
        "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalSale GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0
    Chk "ﬁÌÊœ SalesReturn: ﬂ· ﬁÌœ „ Ê«“‰", _
        "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalSalesReturn GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0
    Chk "ﬁÌÊœ Purchase: ﬂ· ﬁÌœ „ Ê«“‰", _
        "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalPurchase GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0
    Chk "ﬁÌÊœ PurchaseReturn: ﬂ· ﬁÌœ „ Ê«“‰", _
        "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalPurchaseReturn GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0
    Chk "ﬁÌÊœ Payments: ﬂ· ﬁÌœ „ Ê«“‰", _
        "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalPayments GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0
    Chk "ﬁÌÊœ Expense: ﬂ· ﬁÌœ „ Ê«“‰", _
        "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalExpense GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0
    Chk "ﬁÌÊœ CashVoucher: ﬂ· ﬁÌœ „ Ê«“‰", _
        "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalCashVoucher GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0
    Chk "ﬁÌÊœ Stock: ﬂ· ﬁÌœ „ Ê«“‰", _
        "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalStock GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0
    Chk "ﬁÌÊœ Opening: ﬂ· ﬁÌœ „ Ê«“‰", _
        "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalOpening GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0
    Chk "ﬁÌœ «·›« Ê—… «·¬Ã·…: 6 √”ÿ— (‰ﬁœÌ° ⁄„Ì·° „»Ì⁄« ° ÷—Ì»…°  ﬂ·›…° „Œ“Ê‰)", _
        "SELECT COUNT(*) FROM qryJournalSale WHERE SourceID = " & R("INV2"), 6
    Chk "ﬁÌœ «·›« Ê—… «·¬Ã·…: «·„ »ﬁÌ ⁄·Ï «·⁄„Ì· 360 ›Ì –„„ «·⁄„·«¡", _
        "SELECT Debit FROM qryJournalSale WHERE SourceID = " & R("INV2") & " AND AccountCode = 1300", 360
    Chk "ﬁÌœ «·›« Ê—… «·¬Ã·…: «· ﬂ·›… = 2◊60 + 10◊10", _
        "SELECT Debit FROM qryJournalSale WHERE SourceID = " & R("INV2") & " AND AccountCode = 5100", 220
    Chk "–„„ «·⁄„·«¡ „‰ «·ﬁÌÊœ = √—’œ… «·⁄„·«¡ (164)", _
        "SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 1300", 164
    Chk "–„„ «·„Ê—œÌ‰ „‰ «·ﬁÌÊœ = —’Ìœ «·„Ê—œ (2855 œ«∆‰)", _
        "SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 2100", -2855
    Chk "«·„Œ“Ê‰ „‰ «·ﬁÌÊœ = ﬁÌ„… «·„Œ“Ê‰ »«· ﬂ·›… (7040)", _
        "SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalStock) AS x WHERE AccountCode = 1400", 7040
    Chk "’‰œÊﬁ «·ﬂ«‘Ì— „‰ «·ﬁÌÊœ = —’ÌœÂ (770)", _
        "SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalExpense UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalCashVoucher UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalStock UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 110000 + " & R("BOXC"), 770
    Chk "«·Œ“Ì‰… „‰ «·ﬁÌÊœ = —’ÌœÂ« (7700)", _
        "SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalExpense UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalCashVoucher UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalStock UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 110000 + " & R("BOXM"), 7700
    Chk "÷—Ì»… «·„Œ—Ã«  „‰ «·ﬁÌÊœ = 15 + 150 + 60 - 6", _
        "SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn) AS x WHERE AccountCode = 2200", -219
    Chk "„’—Ê› ”‰œ «·‰ﬁœÌ… ·« ÌıﬁÌÛ¯œ „— Ì‰", _
        "SELECT COUNT(*) FROM qryJournalExpense WHERE SourceID = " & R("EXPV"), 0
    Chk "«·ﬁÌœ «·ÌœÊÌ: 3 √”ÿ— „ Ê«“‰… (3000)", _
        "SELECT COUNT(*) FROM qryJournalManual WHERE SourceID = " & R("MJ1") & " AND SourceType = 'MANUAL'", 3
    Chk "ﬁÌÊœ Manual: ﬂ· ﬁÌœ „ Ê«“‰", _
        "SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalManual GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x", 0
    Chk "”‰œ ’—› «·„’—Ê› ÌıﬁÌÛ¯œ ⁄·Ï Õ”«» ‰Ê⁄ «·„’—Ê›", _
        "SELECT Debit FROM qryJournalCashVoucher WHERE SourceID = " & R("V1") & " AND AccountCode = 530009", 50
    Chk "›Õ’ «·”·«„…: ·«  ÊÃœ „‘ﬂ·« ", _
        "SELECT COUNT(*) FROM IntegrityCheckQuery", 0
End Sub

Private Sub RunCorruptionChecks()
    m_db.Execute "UPDATE [Products] SET [CurrentQuantity] = 80 WHERE [ProductID] = " & R("P1"), dbFailOnError
    Chk "›Õ’ «·”·«„… Ìﬂ ‘›  ·«⁄»« »«·ﬂ„Ì…", _
        "SELECT COUNT(*) FROM IntegrityCheckQuery WHERE IssueCode = 'STOCK_MISMATCH'", 1
    m_db.Execute "UPDATE [Customers] SET [CurrentBalance] = 0 WHERE [CustomerID] = " & R("C2"), dbFailOnError
    Chk "›Õ’ «·”·«„… Ìﬂ ‘› —’Ìœ ⁄„Ì· Œ«ÿ∆", _
        "SELECT ExpectedValue FROM IntegrityCheckQuery WHERE IssueCode = 'CUSTOMER_BALANCE'", 164
    m_db.Execute "UPDATE [SalesReturns] SET [CustomerID] = 1 WHERE [SalesReturnID] = " & R("CRN1"), dbFailOnError
    Chk "›Õ’ «·”·«„… Ìﬂ ‘› „— Ã⁄« ·⁄„Ì· „Œ ·›", _
        "SELECT COUNT(*) FROM IntegrityCheckQuery WHERE IssueCode = 'RETURN_CUSTOMER'", 1
End Sub

'------------------------------------------------------------------------------
' Generated: query definitions (in dependency order)
'------------------------------------------------------------------------------
Private Sub CreateAllQueries()
    Q_qryLocAccounts1
    Q_qryLocAccounts
    Q_qryLocPaymentMethods1
    Q_qryLocPaymentMethods
    Q_qryLocJournalSourceTypes1
    Q_qryLocJournalSourceTypes
    Q_qryLocTransactionTypes1
    Q_qryLocTransactionTypes
    Q_qryLocRoles1
    Q_qryLocRoles
    Q_qryLocPermissions1
    Q_qryLocPermissions
    Q_qryLocScreens1
    Q_qryLocScreens
    Q_qryLocCategories1
    Q_qryLocCategories
    Q_qryLocUnits1
    Q_qryLocUnits
    Q_qryLocExpenseTypes1
    Q_qryLocExpenseTypes
    Q_qryLocCustomers1
    Q_qryLocCustomers
    Q_qryLocSuppliers1
    Q_qryLocSuppliers
    Q_qryLocCashBoxes1
    Q_qryLocCashBoxes
    Q_qryLocWarehouses1
    Q_qryLocWarehouses
    Q_qryLocStockParties1
    Q_qryLocStockParties
    Q_qryLocBanks1
    Q_qryLocBanks
    Q_qryLocCostCenters1
    Q_qryLocCostCenters
    Q_qryLocSalesReps1
    Q_qryLocSalesReps
    Q_qryLocPriceLists1
    Q_qryLocPriceLists
    Q_qryLocCurrencies1
    Q_qryLocCurrencies
    Q_qrySalesDocuments
    Q_qrySalesLineItems
    Q_qrySalesLinesInPeriod
    Q_DailySalesQuery
    Q_qrySalesMonthlyDocs
    Q_qrySalesMonthlyCost
    Q_MonthlySalesQuery
    Q_SalesByPeriodQuery
    Q_SalesByProductQuery
    Q_BestSellingProductsQuery
    Q_SalesByCategoryQuery
    Q_LeastSellingProductsQuery
    Q_qryPurchaseDocuments
    Q_PurchasesQuery
    Q_qryProductLedger
    Q_qryWarehouseStock
    Q_StockByWarehouseQuery
    Q_qryProductLastSale
    Q_StockBalanceQuery
    Q_LowStockQuery
    Q_ProductMovementQuery
    Q_qryStockMoveParty
    Q_ItemCardQuery
    Q_StockValueByWarehouseQuery
    Q_StockCountDiffQuery
    Q_SlowMovingProductsQuery
    Q_StockByCategoryQuery
    Q_StockCountQuery
    Q_qryCustomerOpening
    Q_qrySupplierOpening
    Q_qryOpeningAccountLines
    Q_qryOpeningTotals
    Q_qryCustomerLedger
    Q_qryCustomerLedgerTotals
    Q_CustomerBalanceQuery
    Q_CustomersWithDebtQuery
    Q_CustomerStatementQuery
    Q_qrySupplierLedger
    Q_qrySupplierLedgerTotals
    Q_SupplierBalanceQuery
    Q_qrySupplierFxMoves
    Q_qryLatestRateDates
    Q_qryLatestRates
    Q_qrySupplierFxTotals
    Q_SupplierFxBalanceQuery
    Q_SupplierStatementQuery
    Q_qryCustomerAllocSums
    Q_qryCustomerPaymentFree
    Q_qryCustomerInvoiceAlloc
    Q_qryCustomerInvoiceReturns
    Q_qryCustomerInvoiceFree
    Q_qrySupplierAllocSums
    Q_qrySupplierPaymentFree
    Q_qrySupplierInvoiceAlloc
    Q_qrySupplierInvoiceReturns
    Q_qrySupplierInvoiceFree
    Q_qryAgingDebits
    Q_qryAgingCredits
    Q_qryAgingAllocations
    Q_qryInstallmentUpTo
    Q_qryInstallmentPlanPaid
    Q_qryInstallmentStatus
    Q_qryInstallmentPlanDue
    Q_InstallmentPlanQuery
    Q_InstallmentScheduleQuery
    Q_InstallmentLateQuery
    Q_qryLoyaltyReturns
    Q_qryLoyaltyBalance
    Q_LoyaltyBalanceQuery
    Q_GiftCardQuery
    Q_qrySerialSaleLines
    Q_qrySerialSoldCount
    Q_SerialsMissingQuery
    Q_SerialListQuery
    Q_SerialRepairQuery
    Q_VariantStockQuery
    Q_qryBatchBalance
    Q_qryBatchState
    Q_BatchListQuery
    Q_BatchStockQuery
    Q_NearExpiryQuery
    Q_qryBatchFirstReceived
    Q_qryBatchSaleTaken
    Q_qryBatchSaleLines
    Q_qryBatchReturnBack
    Q_BatchMoveQuery
    Q_BatchesMissingQuery
    Q_qryLandedCostStock
    Q_qryLandedCostStockTotal
    Q_LandedCostListQuery
    Q_LandedCostChargeQuery
    Q_LandedCostLineQuery
    Q_LandedCostReportQuery
    Q_LandedCostItemsQuery
    Q_ProductComponentQuery
    Q_AssemblyListQuery
    Q_AssemblyLineQuery
    Q_AssemblyReportQuery
    Q_qryEmployeeDocState
    Q_EmployeeDocQuery
    Q_ContractListQuery
    Q_HrExpiringQuery
    Q_AttendanceListQuery
    Q_AttendanceSummaryQuery
    Q_ApprovalRuleQuery
    Q_ApprovalListQuery
    Q_ApprovalStepQuery
    Q_ApprovalReportQuery
    Q_AttachmentListQuery
    Q_AttachmentReportQuery
    Q_MessageListQuery
    Q_MessageReportQuery
    Q_ExpensesQuery
    Q_ExpensesByTypeQuery
    Q_qryProfitSales
    Q_qryProfitAdjustments
    Q_qryProfitExpenses
    Q_ProfitQuery
    Q_qryVatOutput
    Q_qryVatInputPurchases
    Q_qryVatInputExpenses
    Q_VatSummaryQuery
    Q_qryVatReturnLines
    Q_qryVatReturnTotals
    Q_qryVatReturnHead
    Q_VatReturnQuery
    Q_VatReturnQueryEG
    Q_DashboardQuery
    Q_qryRepDocs
    Q_qryRepPeriodTotals
    Q_qryRepTargetTotals
    Q_qryRepCommissionPaid
    Q_qryRepCommissionPosted
    Q_RepPerformanceQuery
    Q_RepCustomersQuery
    Q_RepCommissionBalanceQuery
    Q_CommissionSheetQuery
    Q_qryIndicatorLines
    Q_FinancialIndicatorsQuery
    Q_qryDashboardTopProducts
    Q_qryEInvoiceDocs
    Q_EInvoiceReportQuery
    Q_qrySalesDocPrint
    Q_qryPurchaseDocPrint
    Q_qryVoucherPrint
    Q_qryCashMovements
    Q_qryCashBoxTotals
    Q_CashBoxBalanceQuery
    Q_CashStatementQuery
    Q_qryCashDays
    Q_qryCashDayOpening
    Q_CashDailyQuery
    Q_qryCashBoxMoves
    Q_qryCashBoxDays
    Q_qryCashBoxDayOpening
    Q_qryCashBoxDayClosings
    Q_CashDayBookQuery
    Q_CashClosingsQuery
    Q_qryCashClosingPrint
    Q_qryCashVoucherPrint
    Q_qrySaleCost
    Q_qryReturnCost
    Q_qryStockCountValue
    Q_qryStockTransferValue
    Q_qryStockNoteValue
    Q_qryInvoicedNotes
    Q_NotesNotInvoicedQuery
    Q_qryOrderLineNotes
    Q_qrySalesOrderLineStatus
    Q_qryReservedStock
    Q_ReservedStockQuery
    Q_PendingOrdersQuery
    Q_qryPurchaseOrderLineNotes
    Q_qryPurchaseOrderLineStatus
    Q_qryOnOrderStock
    Q_PurchaseSuggestQuery
    Q_PendingPurchaseOrdersQuery
    Q_QuotationListQuery
    Q_qryQuotationPrint
    Q_qryRepDayStock
    Q_qryRepDaySales
    Q_qryRepDayReturns
    Q_qryRepDayCollections
    Q_RepDaySummaryQuery
    Q_RepVisitListQuery
    Q_RouteExecutionQuery
    Q_PriceListQuery
    Q_RepVanStockQuery
    Q_qryJournalStockTransfer
    Q_qryJournalStockNote
    Q_TransfersInTransitQuery
    Q_qryStockPartyAccounts
    Q_qryStockDocumentValue
    Q_qryJournalStockDocument
    Q_qryJournalSale
    Q_qryJournalSalesReturn
    Q_qryJournalPurchase
    Q_qryJournalPurchaseReturn
    Q_qryJournalPayments
    Q_qryJournalExpense
    Q_qryJournalCashVoucher
    Q_qryJournalStock
    Q_qryJournalOpening
    Q_qryManualEntryLines
    Q_qryJournalManual
    Q_qryYearCloseLines
    Q_qryJournalYearClose
    Q_qryJournalVatReturn
    Q_qryJournalCheque
    Q_qryAssetRevalTotals
    Q_qryAssetLastReval
    Q_qryAssetFirstCenter
    Q_qryJournalAsset
    Q_qryJournalAssetReval
    Q_qryJournalAssetTransfer
    Q_qryJournalRepShortage
    Q_qryJournalLandedCost
    Q_qryDepreciationLines
    Q_qryJournalDepreciation
    Q_qryPayrollTotals
    Q_qryPayrollCenterTotals
    Q_qryJournalPayroll
    Q_qryCommissionCenterTotals
    Q_qryJournalCommission
    Q_qryJournalBankTx
    Q_qryBankItemSums
    Q_qryBankItems
    Q_qryBankTotals
    Q_BankBalanceQuery
    Q_qryAssetDepTotals
    Q_FixedAssetsQuery
    Q_AuditTrailQuery
    Q_qryAdvanceMoves
    Q_qryAdvanceTotals
    Q_AdvanceBalanceQuery
    Q_PayrollSheetQuery
    Q_InsuranceContributionsQuery
    Q_SalaryTaxQuery
    Q_ChequesQuery
    Q_JournalLinesQuery
    Q_qryJournalEntryPrint
    Q_qryTrialBefore
    Q_qryTrialPeriod
    Q_TrialBalanceQuery
    Q_qryStatementBefore
    Q_AccountStatementQuery
    Q_GeneralLedgerQuery
    Q_qryTreeRollup
    Q_TrialBalanceTreeQuery
    Q_qryIncomeMoves
    Q_qryCompareMoves
    Q_qryIncomeAccounts
    Q_IncomeStatementQuery
    Q_qryCenterMoves
    Q_qryCenterNames
    Q_qryCenterSums
    Q_CostCenterProfitQuery
    Q_CostCenterAccountsQuery
    Q_qryBudgetMonths
    Q_qryBudgetPlanned
    Q_qryBudgetActual
    Q_BudgetVsActualQuery
    Q_qryBalanceAt
    Q_qryBalanceCompare
    Q_qryBalanceAccounts
    Q_qryProfitAt
    Q_qryProfitCompare
    Q_qryBalanceItems
    Q_BalanceSheetQuery
    Q_OpeningBalancesReportQuery
    Q_AccountTreeQuery
    Q_qrySalesInvoiceLineTotals
    Q_qryPurchaseInvoiceLineTotals
    Q_qrySalesReturnedQty
    Q_qryPurchaseReturnedQty
    Q_IntegrityCheckQuery
End Sub

Private Sub Q_qryLocAccounts1()
    Dim s As String
    s = "SELECT t.AccountCode, t.AccountName AS LocArabicName, t.AccountNameEn, t.AccountType, t.ParentCode, t.IsActive, t.IsPosting, t.IsSystem, t.AccountLevel, t.TreeKey, t.Level1Code, t.Level2Code, t.Level3Code, t.Level4Code, t.Level5Code FROM Accounts AS t" & vbCrLf
    SaveQuery "qryLocAccounts1", "Accounts ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocAccounts()
    Dim s As String
    s = "SELECT AccountCode, Nz(AccountNameEn, LocArabicName) AS AccountName, AccountNameEn, AccountType, ParentCode, IsActive, IsPosting, IsSystem, AccountLevel, TreeKey, Level1Code, Level2Code, Level3Code, Level4Code, Level5Code FROM qryLocAccounts1" & vbCrLf
    SaveQuery "qryLocAccounts", "Accounts »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocPaymentMethods1()
    Dim s As String
    s = "SELECT t.PaymentMethodID, t.MethodName AS LocArabicName, t.MethodNameEn, t.ZatcaCode, t.SortOrder, t.IsActive FROM PaymentMethods AS t" & vbCrLf
    SaveQuery "qryLocPaymentMethods1", "PaymentMethods ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocPaymentMethods()
    Dim s As String
    s = "SELECT PaymentMethodID, Nz(MethodNameEn, LocArabicName) AS MethodName, MethodNameEn, ZatcaCode, SortOrder, IsActive FROM qryLocPaymentMethods1" & vbCrLf
    SaveQuery "qryLocPaymentMethods", "PaymentMethods »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocJournalSourceTypes1()
    Dim s As String
    s = "SELECT t.SourceType, t.TypeName AS LocArabicName, t.TypeNameEn, t.SortOrder FROM JournalSourceTypes AS t" & vbCrLf
    SaveQuery "qryLocJournalSourceTypes1", "JournalSourceTypes ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocJournalSourceTypes()
    Dim s As String
    s = "SELECT SourceType, Nz(TypeNameEn, LocArabicName) AS TypeName, TypeNameEn, SortOrder FROM qryLocJournalSourceTypes1" & vbCrLf
    SaveQuery "qryLocJournalSourceTypes", "JournalSourceTypes »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocTransactionTypes1()
    Dim s As String
    s = "SELECT t.TransactionTypeID, t.TypeCode, t.TypeName AS LocArabicName, t.TypeNameEn, t.Direction, t.IsManual FROM TransactionTypes AS t" & vbCrLf
    SaveQuery "qryLocTransactionTypes1", "TransactionTypes ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocTransactionTypes()
    Dim s As String
    s = "SELECT TransactionTypeID, TypeCode, Nz(TypeNameEn, LocArabicName) AS TypeName, TypeNameEn, Direction, IsManual FROM qryLocTransactionTypes1" & vbCrLf
    SaveQuery "qryLocTransactionTypes", "TransactionTypes »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocRoles1()
    Dim s As String
    s = "SELECT t.RoleID, t.RoleCode, t.RoleName AS LocArabicName, t.RoleNameEn, t.Description FROM Roles AS t" & vbCrLf
    SaveQuery "qryLocRoles1", "Roles ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocRoles()
    Dim s As String
    s = "SELECT RoleID, RoleCode, Nz(RoleNameEn, LocArabicName) AS RoleName, RoleNameEn, Description FROM qryLocRoles1" & vbCrLf
    SaveQuery "qryLocRoles", "Roles »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocPermissions1()
    Dim s As String
    s = "SELECT t.PermissionKey, t.PermissionName AS LocArabicName, t.PermissionNameEn, t.ModuleName AS LocArabicModuleName, t.ModuleNameEn, t.SortOrder FROM Permissions AS t" & vbCrLf
    SaveQuery "qryLocPermissions1", "Permissions ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocPermissions()
    Dim s As String
    s = "SELECT PermissionKey, Nz(PermissionNameEn, LocArabicName) AS PermissionName, PermissionNameEn, Nz(ModuleNameEn, LocArabicModuleName) AS ModuleName, ModuleNameEn, SortOrder FROM qryLocPermissions1" & vbCrLf
    SaveQuery "qryLocPermissions", "Permissions »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocScreens1()
    Dim s As String
    s = "SELECT t.ScreenName, t.ScreenTitle AS LocArabicName, t.ScreenTitleEn, t.ModuleName AS LocArabicModuleName, t.ModuleNameEn, t.SortOrder, t.PermissionKey, t.HasAdd, t.HasEdit, t.HasDelete FROM Screens AS t" & vbCrLf
    SaveQuery "qryLocScreens1", "Screens ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocScreens()
    Dim s As String
    s = "SELECT ScreenName, Nz(ScreenTitleEn, LocArabicName) AS ScreenTitle, ScreenTitleEn, Nz(ModuleNameEn, LocArabicModuleName) AS ModuleName, ModuleNameEn, SortOrder, PermissionKey, HasAdd, HasEdit, HasDelete FROM qryLocScreens1" & vbCrLf
    SaveQuery "qryLocScreens", "Screens »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocCategories1()
    Dim s As String
    s = "SELECT t.CategoryID, t.CategoryName AS LocArabicName, t.CategoryNameEn, t.Description, t.IsActive, t.ImagePath, t.TileColor, t.SortOrder, t.IsAddOn FROM Categories AS t" & vbCrLf
    SaveQuery "qryLocCategories1", "Categories ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocCategories()
    Dim s As String
    s = "SELECT CategoryID, Nz(CategoryNameEn, LocArabicName) AS CategoryName, CategoryNameEn, Description, IsActive, ImagePath, TileColor, SortOrder, IsAddOn FROM qryLocCategories1" & vbCrLf
    SaveQuery "qryLocCategories", "Categories »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocUnits1()
    Dim s As String
    s = "SELECT t.UnitID, t.UnitName AS LocArabicName, t.UnitNameEn, t.ZatcaUnitCode, t.EtaUnitCode, t.IsActive FROM Units AS t" & vbCrLf
    SaveQuery "qryLocUnits1", "Units ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocUnits()
    Dim s As String
    s = "SELECT UnitID, Nz(UnitNameEn, LocArabicName) AS UnitName, UnitNameEn, ZatcaUnitCode, EtaUnitCode, IsActive FROM qryLocUnits1" & vbCrLf
    SaveQuery "qryLocUnits", "Units »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocExpenseTypes1()
    Dim s As String
    s = "SELECT t.ExpenseTypeID, t.ExpenseTypeName AS LocArabicName, t.ExpenseTypeNameEn, t.IsActive FROM ExpenseTypes AS t" & vbCrLf
    SaveQuery "qryLocExpenseTypes1", "ExpenseTypes ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocExpenseTypes()
    Dim s As String
    s = "SELECT ExpenseTypeID, Nz(ExpenseTypeNameEn, LocArabicName) AS ExpenseTypeName, ExpenseTypeNameEn, IsActive FROM qryLocExpenseTypes1" & vbCrLf
    SaveQuery "qryLocExpenseTypes", "ExpenseTypes »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocCustomers1()
    Dim s As String
    s = "SELECT t.CustomerID, t.CustomerName AS LocArabicName, t.CustomerNameEn, t.Mobile, t.Phone, t.Email, t.VATNumber, t.CRNumber, t.BuildingNo, t.StreetName, t.District, t.City, t.PostalCode, t.Address, t.NationalID, t.OpeningBalance, t.CurrentBalance, t.AllowCredit, t.CreditLimit, t.PaymentTermsDays, t.IsSystem, t.IsActive, t.Notes, t.CreatedAt, t.SalesRepID, t.PriceListID FROM Customers AS t" & vbCrLf
    SaveQuery "qryLocCustomers1", "Customers ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocCustomers()
    Dim s As String
    s = "SELECT CustomerID, Nz(CustomerNameEn, LocArabicName) AS CustomerName, CustomerNameEn, Mobile, Phone, Email, VATNumber, CRNumber, BuildingNo, StreetName, District, City, PostalCode, Address, NationalID, OpeningBalance, CurrentBalance, AllowCredit, CreditLimit, PaymentTermsDays, IsSystem, IsActive, Notes, CreatedAt, SalesRepID, PriceListID FROM qryLocCustomers1" & vbCrLf
    SaveQuery "qryLocCustomers", "Customers »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocSuppliers1()
    Dim s As String
    s = "SELECT t.SupplierID, t.SupplierName AS LocArabicName, t.SupplierNameEn, t.ContactPerson, t.Mobile, t.Phone, t.Email, t.VATNumber, t.CRNumber, t.Address, t.City, t.OpeningBalance, t.CurrentBalance, t.PaymentTermsDays, t.IsActive, t.Notes, t.CreatedAt, t.CurrencyCode FROM Suppliers AS t" & vbCrLf
    SaveQuery "qryLocSuppliers1", "Suppliers ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocSuppliers()
    Dim s As String
    s = "SELECT SupplierID, Nz(SupplierNameEn, LocArabicName) AS SupplierName, SupplierNameEn, ContactPerson, Mobile, Phone, Email, VATNumber, CRNumber, Address, City, OpeningBalance, CurrentBalance, PaymentTermsDays, IsActive, Notes, CreatedAt, CurrencyCode FROM qryLocSuppliers1" & vbCrLf
    SaveQuery "qryLocSuppliers", "Suppliers »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocCashBoxes1()
    Dim s As String
    s = "SELECT t.CashBoxID, t.BoxName AS LocArabicName, t.BoxNameEn, t.BoxType, t.OpeningBalance, t.OpeningDate, t.IsActive, t.Notes, t.CreatedAt, t.SalesRepID, t.ConfirmReceipt FROM CashBoxes AS t" & vbCrLf
    SaveQuery "qryLocCashBoxes1", "CashBoxes ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocCashBoxes()
    Dim s As String
    s = "SELECT CashBoxID, Nz(BoxNameEn, LocArabicName) AS BoxName, BoxNameEn, BoxType, OpeningBalance, OpeningDate, IsActive, Notes, CreatedAt, SalesRepID, ConfirmReceipt FROM qryLocCashBoxes1" & vbCrLf
    SaveQuery "qryLocCashBoxes", "CashBoxes »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocWarehouses1()
    Dim s As String
    s = "SELECT t.WarehouseID, t.WarehouseCode, t.WarehouseName AS LocArabicName, t.WarehouseNameEn, t.WarehouseType, t.KeeperID, t.CostCenterID, t.SalesRepID, t.ConfirmReceipt, t.IsActive, t.Notes, t.CreatedAt FROM Warehouses AS t" & vbCrLf
    SaveQuery "qryLocWarehouses1", "Warehouses ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocWarehouses()
    Dim s As String
    s = "SELECT WarehouseID, WarehouseCode, Nz(WarehouseNameEn, LocArabicName) AS WarehouseName, WarehouseNameEn, WarehouseType, KeeperID, CostCenterID, SalesRepID, ConfirmReceipt, IsActive, Notes, CreatedAt FROM qryLocWarehouses1" & vbCrLf
    SaveQuery "qryLocWarehouses", "Warehouses »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocStockParties1()
    Dim s As String
    s = "SELECT t.StockPartyID, t.PartyCode, t.PartyName AS LocArabicName, t.PartyNameEn, t.PartyType, t.AccountCode, t.CostCenterID, t.IsActive, t.Notes, t.CreatedAt FROM StockParties AS t" & vbCrLf
    SaveQuery "qryLocStockParties1", "StockParties ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocStockParties()
    Dim s As String
    s = "SELECT StockPartyID, PartyCode, Nz(PartyNameEn, LocArabicName) AS PartyName, PartyNameEn, PartyType, AccountCode, CostCenterID, IsActive, Notes, CreatedAt FROM qryLocStockParties1" & vbCrLf
    SaveQuery "qryLocStockParties", "StockParties »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocBanks1()
    Dim s As String
    s = "SELECT t.BankID, t.BankName AS LocArabicName, t.BankNameEn, t.AccountNo, t.IBAN, t.OpeningBalance, t.OpeningDate, t.IsActive, t.Notes, t.CreatedAt FROM Banks AS t" & vbCrLf
    SaveQuery "qryLocBanks1", "Banks ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocBanks()
    Dim s As String
    s = "SELECT BankID, Nz(BankNameEn, LocArabicName) AS BankName, BankNameEn, AccountNo, IBAN, OpeningBalance, OpeningDate, IsActive, Notes, CreatedAt FROM qryLocBanks1" & vbCrLf
    SaveQuery "qryLocBanks", "Banks »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocCostCenters1()
    Dim s As String
    s = "SELECT t.CostCenterID, t.CenterCode, t.CenterName AS LocArabicName, t.CenterNameEn, t.IsDefault, t.IsActive, t.Notes, t.CreatedAt FROM CostCenters AS t" & vbCrLf
    SaveQuery "qryLocCostCenters1", "CostCenters ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocCostCenters()
    Dim s As String
    s = "SELECT CostCenterID, CenterCode, Nz(CenterNameEn, LocArabicName) AS CenterName, CenterNameEn, IsDefault, IsActive, Notes, CreatedAt FROM qryLocCostCenters1" & vbCrLf
    SaveQuery "qryLocCostCenters", "CostCenters »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocSalesReps1()
    Dim s As String
    s = "SELECT t.SalesRepID, t.RepCode, t.RepName AS LocArabicName, t.RepNameEn, t.Mobile, t.EmployeeID, t.Region, t.CostCenterID, t.CommissionRate, t.CommissionBase, t.CreditLimit, t.MaxDiscountPercent, t.IsActive, t.Notes, t.CreatedAt FROM SalesReps AS t" & vbCrLf
    SaveQuery "qryLocSalesReps1", "SalesReps ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocSalesReps()
    Dim s As String
    s = "SELECT SalesRepID, RepCode, Nz(RepNameEn, LocArabicName) AS RepName, RepNameEn, Mobile, EmployeeID, Region, CostCenterID, CommissionRate, CommissionBase, CreditLimit, MaxDiscountPercent, IsActive, Notes, CreatedAt FROM qryLocSalesReps1" & vbCrLf
    SaveQuery "qryLocSalesReps", "SalesReps »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocPriceLists1()
    Dim s As String
    s = "SELECT t.PriceListID, t.ListName AS LocArabicName, t.ListNameEn, t.DiscountPercent, t.IsActive, t.Notes, t.CreatedAt FROM PriceLists AS t" & vbCrLf
    SaveQuery "qryLocPriceLists1", "PriceLists ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocPriceLists()
    Dim s As String
    s = "SELECT PriceListID, Nz(ListNameEn, LocArabicName) AS ListName, ListNameEn, DiscountPercent, IsActive, Notes, CreatedAt FROM qryLocPriceLists1" & vbCrLf
    SaveQuery "qryLocPriceLists", "PriceLists »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qryLocCurrencies1()
    Dim s As String
    s = "SELECT t.CurrencyCode, t.CurrencyName AS LocArabicName, t.CurrencyNameEn, t.Symbol, t.DecimalPlaces, t.SortOrder, t.IsActive FROM Currencies AS t" & vbCrLf
    SaveQuery "qryLocCurrencies1", "Currencies ··Ê«ÃÂ… «·≈‰Ã·Ì“Ì… (ŒÿÊ… 1)", s
End Sub

Private Sub Q_qryLocCurrencies()
    Dim s As String
    s = "SELECT CurrencyCode, Nz(CurrencyNameEn, LocArabicName) AS CurrencyName, CurrencyNameEn, Symbol, DecimalPlaces, SortOrder, IsActive FROM qryLocCurrencies1" & vbCrLf
    SaveQuery "qryLocCurrencies", "Currencies »«·√”„«¡ «·≈‰Ã·Ì“Ì… («·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…)", s
End Sub

Private Sub Q_qrySalesDocuments()
    Dim s As String
    s = "SELECT 'SALE' AS DocType, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber," & vbCrLf
    s = s & "       h.InvoiceDate AS DocDate, h.CustomerID, h.EmployeeID, h.PaymentType," & vbCrLf
    s = s & "       h.TaxableAmount AS NetAmount, h.Tax AS VATAmount, h.TotalAmount AS GrossAmount," & vbCrLf
    s = s & "       h.PaidAmount AS SettledAmount, h.RemainingAmount AS OnAccount" & vbCrLf
    s = s & "FROM SalesInvoices AS h" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, r.CustomerID, r.EmployeeID," & vbCrLf
    s = s & "       r.RefundType, -r.TaxableAmount, -r.Tax, -r.TotalAmount, -r.RefundedAmount," & vbCrLf
    s = s & "       -(r.TotalAmount - r.RefundedAmount)" & vbCrLf
    s = s & "FROM SalesReturns AS r" & vbCrLf
    SaveQuery "qrySalesDocuments", "„” ‰œ«  «·»Ì⁄: «·›Ê« Ì— (+) Ê«·„— Ã⁄«  (-) »ﬁÌ„ „Êﬁ¯⁄…", s
End Sub

Private Sub Q_qrySalesLineItems()
    Dim s As String
    s = "SELECT 'SALE' AS DocType, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber," & vbCrLf
    s = s & "       h.InvoiceDate AS DocDate, h.CustomerID, d.ProductID, d.Quantity * d.UnitFactor AS SignedQty," & vbCrLf
    s = s & "       d.Quantity * d.UnitFactor AS SoldQty, CCur(0) AS ReturnedQty, d.NetAmount AS LineNet," & vbCrLf
    s = s & "       d.Tax AS LineVAT, d.LineTotal AS LineGross, d.Quantity * d.UnitCost AS LineCost" & vbCrLf
    s = s & "FROM SalesInvoices AS h INNER JOIN SalesInvoiceDetails AS d" & vbCrLf
    s = s & "     ON h.SalesInvoiceID = d.SalesInvoiceID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, r.CustomerID, d.ProductID," & vbCrLf
    s = s & "       -d.Quantity * d.UnitFactor, CCur(0), d.Quantity * d.UnitFactor, -d.NetAmount, -d.Tax, -d.LineTotal," & vbCrLf
    s = s & "       IIf(d.ReturnToStock, -d.Quantity * d.UnitCost, 0)" & vbCrLf
    s = s & "FROM SalesReturns AS r INNER JOIN SalesReturnDetails AS d" & vbCrLf
    s = s & "     ON r.SalesReturnID = d.SalesReturnID" & vbCrLf
    SaveQuery "qrySalesLineItems", "√”ÿ— «·»Ì⁄ Ê«·„— Ã⁄«  „⁄ «· ﬂ·›… (√”«”  Õ·Ì· «·„‰ Ã«  Ê«·√—»«Õ)", s
End Sub

Private Sub Q_qrySalesLinesInPeriod()
    Dim s As String
    s = "SELECT * FROM qrySalesLineItems" & vbCrLf
    s = s & "WHERE DocDate >= QDate('PeriodStart') AND DocDate < QDate('PeriodEnd')" & vbCrLf
    SaveQuery "qrySalesLinesInPeriod", "√”ÿ— «·»Ì⁄ Ê«·„— Ã⁄«  œ«Œ· «·› —…", s
End Sub

Private Sub Q_DailySalesQuery()
    Dim s As String
    s = "SELECT DateValue(DocDate) AS SaleDate," & vbCrLf
    s = s & "       Sum(IIf(DocType = 'SALE', 1, 0)) AS InvoiceCount," & vbCrLf
    s = s & "       Sum(IIf(DocType = 'RETURN', 1, 0)) AS ReturnCount," & vbCrLf
    s = s & "       Sum(IIf(DocType = 'SALE', NetAmount, 0)) AS SalesExVAT," & vbCrLf
    s = s & "       -Sum(IIf(DocType = 'RETURN', NetAmount, 0)) AS ReturnsExVAT," & vbCrLf
    s = s & "       Sum(NetAmount) AS NetSalesExVAT, Sum(VATAmount) AS NetVAT," & vbCrLf
    s = s & "       Sum(GrossAmount) AS NetSalesTotal," & vbCrLf
    s = s & "       Sum(IIf(DocType = 'SALE' AND PaymentType = 'CASH', GrossAmount, 0)) AS CashSales," & vbCrLf
    s = s & "       Sum(IIf(DocType = 'SALE' AND PaymentType = 'CREDIT', GrossAmount, 0)) AS CreditSales," & vbCrLf
    s = s & "       Sum(SettledAmount) AS CollectedAmount" & vbCrLf
    s = s & "FROM qrySalesDocuments" & vbCrLf
    s = s & "GROUP BY DateValue(DocDate)" & vbCrLf
    s = s & "ORDER BY DateValue(DocDate) DESC" & vbCrLf
    SaveQuery "DailySalesQuery", "«·„»Ì⁄«  «·ÌÊ„Ì…: ⁄œœ «·›Ê« Ì— Ê«·„— Ã⁄«  Ê«·’«›Ì Ê«·‰ﬁœÌ Ê«·¬Ã·", s
End Sub

Private Sub Q_qrySalesMonthlyDocs()
    Dim s As String
    s = "SELECT Year(DocDate) AS SalesYear, Month(DocDate) AS SalesMonth," & vbCrLf
    s = s & "       Sum(IIf(DocType = 'SALE', 1, 0)) AS InvoiceCount," & vbCrLf
    s = s & "       Sum(IIf(DocType = 'RETURN', 1, 0)) AS ReturnCount," & vbCrLf
    s = s & "       Sum(NetAmount) AS NetSalesExVAT, Sum(VATAmount) AS NetVAT," & vbCrLf
    s = s & "       Sum(GrossAmount) AS NetSalesTotal" & vbCrLf
    s = s & "FROM qrySalesDocuments" & vbCrLf
    s = s & "GROUP BY Year(DocDate), Month(DocDate)" & vbCrLf
    SaveQuery "qrySalesMonthlyDocs", " Ã„Ì⁄ ‘Â—Ì ·„” ‰œ«  «·»Ì⁄", s
End Sub

Private Sub Q_qrySalesMonthlyCost()
    Dim s As String
    s = "SELECT Year(DocDate) AS SalesYear, Month(DocDate) AS SalesMonth, Sum(LineCost) AS MonthCost" & vbCrLf
    s = s & "FROM qrySalesLineItems" & vbCrLf
    s = s & "GROUP BY Year(DocDate), Month(DocDate)" & vbCrLf
    SaveQuery "qrySalesMonthlyCost", " ﬂ·›… «·»÷«⁄… «·„»«⁄… ‘Â—Ì«", s
End Sub

Private Sub Q_MonthlySalesQuery()
    Dim s As String
    s = "SELECT d.SalesYear, d.SalesMonth, d.InvoiceCount, d.ReturnCount, d.NetSalesExVAT," & vbCrLf
    s = s & "       d.NetVAT, d.NetSalesTotal, CCur(Nz(c.MonthCost, 0)) AS CostOfSales," & vbCrLf
    s = s & "       d.NetSalesExVAT - CCur(Nz(c.MonthCost, 0)) AS GrossProfit" & vbCrLf
    s = s & "FROM qrySalesMonthlyDocs AS d LEFT JOIN qrySalesMonthlyCost AS c" & vbCrLf
    s = s & "     ON (d.SalesYear = c.SalesYear AND d.SalesMonth = c.SalesMonth)" & vbCrLf
    s = s & "ORDER BY d.SalesYear DESC, d.SalesMonth DESC" & vbCrLf
    SaveQuery "MonthlySalesQuery", "«·„»Ì⁄«  «·‘Â—Ì… „⁄ «· ﬂ·›… Ê„Ã„· «·—»Õ", s
End Sub

Private Sub Q_SalesByPeriodQuery()
    Dim s As String
    s = "SELECT s.DocType, s.DocID, s.DocNumber, s.DocDate, s.CustomerID, c.CustomerName," & vbCrLf
    s = s & "       e.EmployeeName, s.PaymentType, s.NetAmount, s.VATAmount, s.GrossAmount," & vbCrLf
    s = s & "       s.SettledAmount, s.OnAccount" & vbCrLf
    s = s & "FROM (qrySalesDocuments AS s INNER JOIN [@Customers] AS c ON s.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "     INNER JOIN Employees AS e ON s.EmployeeID = e.EmployeeID" & vbCrLf
    s = s & "WHERE s.DocDate >= QDate('PeriodStart') AND s.DocDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY s.DocDate" & vbCrLf
    SaveQuery "SalesByPeriodQuery", "›Ê« Ì— Ê„— Ã⁄«  «·»Ì⁄ Œ·«· › —… „⁄ «·⁄„Ì· Ê«·ﬂ«‘Ì—", s
End Sub

Private Sub Q_SalesByProductQuery()
    Dim s As String
    s = "SELECT p.ProductID, p.ProductCode, p.ProductName, c.CategoryName," & vbCrLf
    s = s & "       Sum(l.SoldQty) AS QtySold, Sum(l.ReturnedQty) AS QtyReturned, Sum(l.SignedQty) AS NetQty," & vbCrLf
    s = s & "       Sum(l.LineNet) AS NetSales, Sum(l.LineVAT) AS SalesVAT, Sum(l.LineGross) AS SalesTotal," & vbCrLf
    s = s & "       Sum(l.LineCost) AS CostOfSales, Sum(l.LineNet) - Sum(l.LineCost) AS GrossProfit" & vbCrLf
    s = s & "FROM (qrySalesLinesInPeriod AS l INNER JOIN Products AS p ON l.ProductID = p.ProductID)" & vbCrLf
    s = s & "     INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID" & vbCrLf
    s = s & "GROUP BY p.ProductID, p.ProductCode, p.ProductName, c.CategoryName" & vbCrLf
    s = s & "ORDER BY p.ProductName" & vbCrLf
    SaveQuery "SalesByProductQuery", "«·„»Ì⁄«  Õ”» «·„‰ Ã Œ·«· › —… (ﬂ„Ì…° ’«›Ì°  ﬂ·›…° —»Õ)", s
End Sub

Private Sub Q_BestSellingProductsQuery()
    Dim s As String
    s = "SELECT * FROM SalesByProductQuery" & vbCrLf
    s = s & "ORDER BY NetQty DESC, NetSales DESC" & vbCrLf
    SaveQuery "BestSellingProductsQuery", "√›÷· «·„‰ Ã«  „»Ì⁄« Œ·«· › —… (Õ”» ’«›Ì «·ﬂ„Ì…)", s
End Sub

Private Sub Q_SalesByCategoryQuery()
    Dim s As String
    s = "SELECT CategoryName, Count(*) AS ProductCount, Sum(NetQty) AS CategoryQty," & vbCrLf
    s = s & "       Sum(NetSales) AS CategoryNet, Sum(SalesTotal) AS CategoryTotal, Sum(GrossProfit) AS CategoryProfit" & vbCrLf
    s = s & "FROM SalesByProductQuery" & vbCrLf
    s = s & "GROUP BY CategoryName" & vbCrLf
    s = s & "ORDER BY Sum(SalesTotal) DESC" & vbCrLf
    SaveQuery "SalesByCategoryQuery", "«·„»Ì⁄«  Õ”» «· ’‰Ì› Œ·«· › —… (··—”„ «·œ«∆—Ì)", s
End Sub

Private Sub Q_LeastSellingProductsQuery()
    Dim s As String
    s = "SELECT p.ProductID, p.ProductCode, p.ProductName, c.CategoryName, p.CurrentQuantity," & vbCrLf
    s = s & "       CCur(Nz(s.NetQty, 0)) AS NetQtySold, CCur(Nz(s.NetSales, 0)) AS NetSalesAmount" & vbCrLf
    s = s & "FROM (Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)" & vbCrLf
    s = s & "     LEFT JOIN SalesByProductQuery AS s ON p.ProductID = s.ProductID" & vbCrLf
    s = s & "WHERE p.IsActive <> 0" & vbCrLf
    s = s & "ORDER BY CCur(Nz(s.NetQty, 0)), p.ProductName" & vbCrLf
    SaveQuery "LeastSellingProductsQuery", "√ﬁ· «·„‰ Ã«  „»Ì⁄« Œ·«· › —… ( ‘„· «·„‰ Ã«  «· Ì ·„  ı»⁄)", s
End Sub

Private Sub Q_qryPurchaseDocuments()
    Dim s As String
    s = "SELECT 'PURCHASE' AS DocType, h.PurchaseInvoiceID AS DocID, h.InvoiceNumber AS DocNumber," & vbCrLf
    s = s & "       h.SupplierInvoiceNo AS SupplierRef, h.InvoiceDate AS DocDate, h.SupplierID," & vbCrLf
    s = s & "       h.PaymentType, h.TaxableAmount AS NetAmount, h.Tax AS VATAmount," & vbCrLf
    s = s & "       h.TotalAmount AS GrossAmount, h.PaidAmount AS SettledAmount," & vbCrLf
    s = s & "       h.RemainingAmount AS OnAccount" & vbCrLf
    s = s & "FROM PurchaseInvoices AS h" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RETURN', r.PurchaseReturnID, r.ReturnNumber, Null, r.ReturnDate, r.SupplierID," & vbCrLf
    s = s & "       r.RefundType, -r.TaxableAmount, -r.Tax, -r.TotalAmount, -r.RefundedAmount," & vbCrLf
    s = s & "       -(r.TotalAmount - r.RefundedAmount)" & vbCrLf
    s = s & "FROM PurchaseReturns AS r" & vbCrLf
    SaveQuery "qryPurchaseDocuments", "„” ‰œ«  «·‘—«¡: «·›Ê« Ì— (+) Ê«·„— Ã⁄«  (-)", s
End Sub

Private Sub Q_PurchasesQuery()
    Dim s As String
    s = "SELECT d.DocType, d.DocID, d.DocNumber, d.SupplierRef, d.DocDate, d.SupplierID," & vbCrLf
    s = s & "       s.SupplierName, d.PaymentType, d.NetAmount, d.VATAmount, d.GrossAmount," & vbCrLf
    s = s & "       d.SettledAmount, d.OnAccount" & vbCrLf
    s = s & "FROM qryPurchaseDocuments AS d INNER JOIN [@Suppliers] AS s ON d.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE d.DocDate >= QDate('PeriodStart') AND d.DocDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY d.DocDate" & vbCrLf
    SaveQuery "PurchasesQuery", "›Ê« Ì— Ê„— Ã⁄«  «·‘—«¡ Œ·«· › —… „⁄ «·„Ê—œ", s
End Sub

Private Sub Q_qryProductLedger()
    Dim s As String
    s = "SELECT ProductID, Sum(Quantity) AS LedgerQty, Max(TransactionDate) AS LastMovementDate" & vbCrLf
    s = s & "FROM InventoryTransactions" & vbCrLf
    s = s & "GROUP BY ProductID" & vbCrLf
    SaveQuery "qryProductLedger", "—’Ìœ ﬂ· „‰ Ã „‰ œ› — Õ—ﬂ… «·„Œ“Ê‰", s
End Sub

Private Sub Q_qryWarehouseStock()
    Dim s As String
    s = "SELECT ProductID, WarehouseID, Sum(Quantity) AS StockQty, Max(TransactionDate) AS LastMovementDate" & vbCrLf
    s = s & "FROM InventoryTransactions" & vbCrLf
    s = s & "GROUP BY ProductID, WarehouseID" & vbCrLf
    SaveQuery "qryWarehouseStock", "—’Ìœ ﬂ· „‰ Ã ›Ì ﬂ· „Œ“‰ „‰ œ› — Õ—ﬂ… «·„Œ“Ê‰ (docs/57)", s
End Sub

Private Sub Q_StockByWarehouseQuery()
    Dim s As String
    s = "SELECT q.WarehouseID, w.WarehouseName, p.ProductID, p.ProductCode, p.ProductName, c.CategoryName," & vbCrLf
    s = s & "       q.StockQty, p.AverageCost, q.StockQty * p.AverageCost AS StockCostValue, q.LastMovementDate" & vbCrLf
    s = s & "FROM ((qryWarehouseStock AS q INNER JOIN [@Warehouses] AS w ON q.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "      INNER JOIN Products AS p ON q.ProductID = p.ProductID)" & vbCrLf
    s = s & "     INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID" & vbCrLf
    s = s & "WHERE q.StockQty <> 0" & vbCrLf
    s = s & "ORDER BY w.WarehouseName, p.ProductName" & vbCrLf
    SaveQuery "StockByWarehouseQuery", "√—’œ… «·√’‰«› ·ﬂ· „Œ“‰: «·ﬂ„Ì… Ê«·ﬁÌ„… »„ Ê”ÿ «· ﬂ·›…", s
End Sub

Private Sub Q_qryProductLastSale()
    Dim s As String
    s = "SELECT d.ProductID, Max(h.InvoiceDate) AS LastSaleDate" & vbCrLf
    s = s & "FROM SalesInvoiceDetails AS d INNER JOIN SalesInvoices AS h" & vbCrLf
    s = s & "     ON d.SalesInvoiceID = h.SalesInvoiceID" & vbCrLf
    s = s & "GROUP BY d.ProductID" & vbCrLf
    SaveQuery "qryProductLastSale", " «—ÌŒ ¬Œ— »Ì⁄ ·ﬂ· „‰ Ã", s
End Sub

Private Sub Q_StockBalanceQuery()
    Dim s As String
    s = "SELECT p.ProductID, p.ProductCode, p.Barcode, p.ProductName, c.CategoryName, u.UnitName," & vbCrLf
    s = s & "       p.ProductLocation, p.CurrentQuantity, p.MinimumQuantity, p.AverageCost, p.SellingPrice," & vbCrLf
    s = s & "       p.CurrentQuantity * p.AverageCost AS StockCostValue," & vbCrLf
    s = s & "       p.CurrentQuantity * p.SellingPrice AS StockSalesValue," & vbCrLf
    s = s & "       CCur(Nz(l.LedgerQty, 0)) AS LedgerQuantity," & vbCrLf
    s = s & "       p.CurrentQuantity - CCur(Nz(l.LedgerQty, 0)) AS QuantityMismatch," & vbCrLf
    s = s & "       IIf(p.CurrentQuantity <= p.MinimumQuantity, True, False) AS IsLowStock, p.IsActive" & vbCrLf
    s = s & "FROM ((Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)" & vbCrLf
    s = s & "      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)" & vbCrLf
    s = s & "     LEFT JOIN qryProductLedger AS l ON p.ProductID = l.ProductID" & vbCrLf
    s = s & "ORDER BY p.ProductName" & vbCrLf
    SaveQuery "StockBalanceQuery", "«·„Œ“Ê‰ «·Õ«·Ì: «·ﬂ„Ì… Ê«·ﬁÌ„… »«· ﬂ·›… Ê»”⁄— «·»Ì⁄ Ê„ÿ«»ﬁ Â« „⁄ «·Õ—ﬂ« ", s
End Sub

Private Sub Q_LowStockQuery()
    Dim s As String
    s = "SELECT p.ProductID, p.ProductCode, p.Barcode, p.ProductName, c.CategoryName," & vbCrLf
    s = s & "       p.CurrentQuantity, p.MinimumQuantity, p.MinimumQuantity - p.CurrentQuantity AS ShortageQty," & vbCrLf
    s = s & "       s.SupplierName, s.Mobile AS SupplierMobile" & vbCrLf
    s = s & "FROM (Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)" & vbCrLf
    s = s & "     LEFT JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE p.IsActive <> 0 AND p.TrackStock <> 0 AND p.CurrentQuantity <= p.MinimumQuantity" & vbCrLf
    s = s & "ORDER BY p.MinimumQuantity - p.CurrentQuantity DESC, p.ProductName" & vbCrLf
    SaveQuery "LowStockQuery", "«·„‰ Ã«  „‰Œ›÷… «·„Œ“Ê‰: CurrentQuantity <= MinimumQuantity", s
End Sub

Private Sub Q_ProductMovementQuery()
    Dim s As String
    s = "SELECT 1 AS SortKey, t.TransactionID, t.TransactionDate AS MovementDate," & vbCrLf
    s = s & "       tt.TypeName AS MovementType, t.ReferenceNumber," & vbCrLf
    s = s & "       IIf(t.Quantity > 0, t.Quantity, 0) AS QtyIn, IIf(t.Quantity < 0, -t.Quantity, 0) AS QtyOut," & vbCrLf
    s = s & "       t.Quantity AS NetQty, t.UnitCost, t.Notes" & vbCrLf
    s = s & "FROM InventoryTransactions AS t INNER JOIN [@TransactionTypes] AS tt" & vbCrLf
    s = s & "     ON t.TransactionTypeID = tt.TransactionTypeID" & vbCrLf
    s = s & "WHERE t.ProductID = QLong('ProductID') AND t.TransactionDate >= QDate('PeriodStart') AND t.TransactionDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 0, 0, QDate('PeriodStart'), '—’Ìœ √Ê· «·„œ…', Null," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(o.Quantity), 0)) > 0, CCur(Nz(Sum(o.Quantity), 0)), 0)," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(o.Quantity), 0)) < 0, -CCur(Nz(Sum(o.Quantity), 0)), 0)," & vbCrLf
    s = s & "       CCur(Nz(Sum(o.Quantity), 0)), Null, Null" & vbCrLf
    s = s & "FROM InventoryTransactions AS o" & vbCrLf
    s = s & "WHERE o.ProductID = QLong('ProductID') AND o.TransactionDate < QDate('PeriodStart')" & vbCrLf
    s = s & "ORDER BY SortKey, MovementDate, TransactionID" & vbCrLf
    SaveQuery "ProductMovementQuery", "Õ—ﬂ… „‰ Ã Œ·«· › —… „⁄ —’Ìœ √Ê· «·„œ… («·—’Ìœ «· —«ﬂ„Ì ›Ì «· ﬁ—Ì—)", s
End Sub

Private Sub Q_qryStockMoveParty()
    Dim s As String
    s = "SELECT t.TransactionID, c.CustomerName AS PartyName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN SalesInvoices AS h ON t.ReferenceID = h.SalesInvoiceID)" & vbCrLf
    s = s & "     INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'SALE'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.TransactionID, c.CustomerName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN SalesReturns AS r ON t.ReferenceID = r.SalesReturnID)" & vbCrLf
    s = s & "     INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'SALES_RETURN'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.TransactionID, s.SupplierName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN PurchaseInvoices AS h ON t.ReferenceID = h.PurchaseInvoiceID)" & vbCrLf
    s = s & "     INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'PURCHASE'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.TransactionID, s.SupplierName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN PurchaseReturns AS r ON t.ReferenceID = r.PurchaseReturnID)" & vbCrLf
    s = s & "     INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'PURCHASE_RETURN'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.TransactionID, p.PartyName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN StockDocuments AS d ON t.ReferenceID = d.StockDocumentID)" & vbCrLf
    s = s & "     INNER JOIN [@StockParties] AS p ON d.StockPartyID = p.StockPartyID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'STOCK_DOC'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.TransactionID, c.CustomerName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN StockNotes AS n ON t.ReferenceID = n.StockNoteID)" & vbCrLf
    s = s & "     INNER JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'STOCK_NOTE' AND n.NoteType = 'DELIVERY'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.TransactionID, s.SupplierName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN StockNotes AS n ON t.ReferenceID = n.StockNoteID)" & vbCrLf
    s = s & "     INNER JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'STOCK_NOTE' AND n.NoteType = 'RECEIPT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.TransactionID, w.WarehouseName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN StockTransfers AS x ON t.ReferenceID = x.StockTransferID)" & vbCrLf
    s = s & "     INNER JOIN [@Warehouses] AS w ON x.ToWarehouseID = w.WarehouseID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'TRANSFER' AND t.Quantity < 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.TransactionID, w.WarehouseName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN StockTransfers AS x ON t.ReferenceID = x.StockTransferID)" & vbCrLf
    s = s & "     INNER JOIN [@Warehouses] AS w ON x.FromWarehouseID = w.WarehouseID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'TRANSFER' AND t.Quantity > 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.TransactionID, s.SupplierName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN LandedCosts AS l ON t.ReferenceID = l.LandedCostID)" & vbCrLf
    s = s & "     INNER JOIN [@Suppliers] AS s ON l.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'LANDED_COST'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.TransactionID, p.ProductName" & vbCrLf
    s = s & "FROM (InventoryTransactions AS t INNER JOIN AssemblyOrders AS o ON t.ReferenceID = o.AssemblyID)" & vbCrLf
    s = s & "     INNER JOIN Products AS p ON o.ProductID = p.ProductID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'ASSEMBLY' AND t.Quantity < 0" & vbCrLf
    SaveQuery "qryStockMoveParty", "«·ÃÂ… «·√Œ—Ï ·ﬂ· Õ—ﬂ… „Œ“Ê‰: «·⁄„Ì·° √Ê «·„Ê—œ° √Ê ÃÂ… «·”‰œ° √Ê «·„Œ“‰ «·¬Œ— ›Ì «· ÕÊÌ·", s
End Sub

Private Sub Q_ItemCardQuery()
    Dim s As String
    s = "SELECT 1 AS SortKey, t.TransactionID AS MoveID, t.TransactionDate AS MovementDate, tt.TypeName AS MovementType," & vbCrLf
    s = s & "       t.ReferenceNumber, w.WarehouseName, m.PartyName," & vbCrLf
    s = s & "       IIf(t.Quantity > 0, t.Quantity, 0) AS QtyIn, IIf(t.Quantity < 0, -t.Quantity, 0) AS QtyOut," & vbCrLf
    s = s & "       t.Quantity AS NetQty, CCur(Nz(t.UnitCost, 0)) AS MoveCost," & vbCrLf
    s = s & "       IIf(t.Quantity > 0, CCur(t.Quantity * CCur(Nz(t.UnitCost, 0))), 0) AS ValueIn," & vbCrLf
    s = s & "       IIf(t.Quantity < 0, CCur(-t.Quantity * CCur(Nz(t.UnitCost, 0))), 0) AS ValueOut," & vbCrLf
    s = s & "       CCur(t.Quantity * CCur(Nz(t.UnitCost, 0))) AS NetValue, t.Notes" & vbCrLf
    s = s & "FROM ((InventoryTransactions AS t INNER JOIN [@TransactionTypes] AS tt ON t.TransactionTypeID = tt.TransactionTypeID)" & vbCrLf
    s = s & "      INNER JOIN [@Warehouses] AS w ON t.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "     LEFT JOIN qryStockMoveParty AS m ON t.TransactionID = m.TransactionID" & vbCrLf
    s = s & "WHERE t.ProductID = QLong('ProductID') AND t.TransactionDate >= QDate('PeriodStart') AND t.TransactionDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "  AND (QLong('WarehouseID') = 0 OR t.WarehouseID = QLong('WarehouseID'))" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 0, 0, QDate('PeriodStart'), '—’Ìœ √Ê· «·„œ…', Null, Null, Null," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(o.Quantity), 0)) > 0, CCur(Nz(Sum(o.Quantity), 0)), 0)," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(o.Quantity), 0)) < 0, -CCur(Nz(Sum(o.Quantity), 0)), 0)," & vbCrLf
    s = s & "       CCur(Nz(Sum(o.Quantity), 0)), Null," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(CCur(o.Quantity * o.UnitCost)), 0)) > 0, CCur(Nz(Sum(CCur(o.Quantity * o.UnitCost)), 0)), 0)," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(CCur(o.Quantity * o.UnitCost)), 0)) < 0, -CCur(Nz(Sum(CCur(o.Quantity * o.UnitCost)), 0)), 0)," & vbCrLf
    s = s & "       CCur(Nz(Sum(CCur(o.Quantity * o.UnitCost)), 0)), Null" & vbCrLf
    s = s & "FROM InventoryTransactions AS o" & vbCrLf
    s = s & "WHERE o.ProductID = QLong('ProductID') AND o.TransactionDate < QDate('PeriodStart')" & vbCrLf
    s = s & "  AND (QLong('WarehouseID') = 0 OR o.WarehouseID = QLong('WarehouseID'))" & vbCrLf
    s = s & "ORDER BY SortKey, MovementDate, MoveID" & vbCrLf
    SaveQuery "ItemCardQuery", "ﬂ«—  «·’‰›: —’Ìœ √Ê· «·„œ… »«·ﬂ„Ì… Ê«·ﬁÌ„…° À„ ﬂ· Õ—ﬂ… ›Ì „Œ“‰ (√Ê ﬂ· «·„Œ«“‰) Œ·«· › —…", s
End Sub

Private Sub Q_StockValueByWarehouseQuery()
    Dim s As String
    s = "SELECT q.WarehouseID, w.WarehouseName, Min(IIf(q.WarehouseID = 1, 1400, 140000 + q.WarehouseID)) AS StockAccount," & vbCrLf
    s = s & "       Count(*) AS ProductCount, Sum(q.StockQty) AS TotalQuantity," & vbCrLf
    s = s & "       Sum(q.StockQty * p.AverageCost) AS StockCostValue, Sum(q.StockQty * p.SellingPrice) AS StockSalesValue" & vbCrLf
    s = s & "FROM (qryWarehouseStock AS q INNER JOIN [@Warehouses] AS w ON q.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "     INNER JOIN Products AS p ON q.ProductID = p.ProductID" & vbCrLf
    s = s & "WHERE q.StockQty <> 0" & vbCrLf
    s = s & "GROUP BY q.WarehouseID, w.WarehouseName" & vbCrLf
    s = s & "ORDER BY q.WarehouseID" & vbCrLf
    SaveQuery "StockValueByWarehouseQuery", " ﬁÌÌ„ «·„Œ“Ê‰ ·ﬂ· „Œ“‰: ⁄œœ «·√’‰«› Ê«·ﬂ„Ì… Ê«·ﬁÌ„… »«· ﬂ·›… Ê»”⁄— «·»Ì⁄", s
End Sub

Private Sub Q_StockCountDiffQuery()
    Dim s As String
    s = "SELECT c.StockCountID, c.CountNumber, c.CountDate, c.WarehouseID, w.WarehouseName, p.ProductID, p.ProductCode," & vbCrLf
    s = s & "       p.ProductName, IIf(t.Quantity < 0, -t.Quantity, 0) AS ShortQty, IIf(t.Quantity > 0, t.Quantity, 0) AS ExtraQty," & vbCrLf
    s = s & "       t.UnitCost, CCur(t.Quantity * t.UnitCost) AS DiffValue" & vbCrLf
    s = s & "FROM ((InventoryTransactions AS t INNER JOIN StockCounts AS c ON t.ReferenceID = c.StockCountID)" & vbCrLf
    s = s & "      INNER JOIN [@Warehouses] AS w ON c.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "     INNER JOIN Products AS p ON t.ProductID = p.ProductID" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'STOCK_COUNT'" & vbCrLf
    s = s & "ORDER BY c.CountDate, p.ProductName" & vbCrLf
    SaveQuery "StockCountDiffQuery", "›—Êﬁ«  «·Ã—œ «·„—Õ¯·… ·ﬂ· „Œ“‰: «·⁄Ã“ Ê«·“Ì«œ… ÊﬁÌ„ Â„« ﬂ„« —ıÕ¯· ", s
End Sub

Private Sub Q_SlowMovingProductsQuery()
    Dim s As String
    s = "SELECT p.ProductID, p.ProductCode, p.ProductName, c.CategoryName, p.CurrentQuantity," & vbCrLf
    s = s & "       p.AverageCost, p.CurrentQuantity * p.AverageCost AS StockCostValue, ls.LastSaleDate," & vbCrLf
    s = s & "       DateDiff('d', Nz(ls.LastSaleDate, p.CreatedAt), Date()) AS DaysWithoutSale" & vbCrLf
    s = s & "FROM (Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)" & vbCrLf
    s = s & "     LEFT JOIN qryProductLastSale AS ls ON p.ProductID = ls.ProductID" & vbCrLf
    s = s & "WHERE p.IsActive <> 0 AND p.CurrentQuantity > 0" & vbCrLf
    s = s & "  AND DateDiff('d', Nz(ls.LastSaleDate, p.CreatedAt), Date()) >=" & vbCrLf
    s = s & "      (SELECT SlowMovingDays FROM Settings)" & vbCrLf
    s = s & "ORDER BY DateDiff('d', Nz(ls.LastSaleDate, p.CreatedAt), Date()) DESC" & vbCrLf
    SaveQuery "SlowMovingProductsQuery", "«·„‰ Ã«  €Ì— «·„ Õ—ﬂ…: ·Â« —’Ìœ Ê·„  ı»⁄ „‰– ⁄œœ «·√Ì«„ «·„Õœœ ›Ì «·≈⁄œ«œ« ", s
End Sub

Private Sub Q_StockByCategoryQuery()
    Dim s As String
    s = "SELECT c.CategoryID, c.CategoryName, Count(*) AS ProductCount," & vbCrLf
    s = s & "       Sum(p.CurrentQuantity) AS TotalQuantity," & vbCrLf
    s = s & "       Sum(p.CurrentQuantity * p.AverageCost) AS StockCostValue," & vbCrLf
    s = s & "       Sum(p.CurrentQuantity * p.SellingPrice) AS StockSalesValue" & vbCrLf
    s = s & "FROM Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID" & vbCrLf
    s = s & "WHERE p.IsActive <> 0" & vbCrLf
    s = s & "GROUP BY c.CategoryID, c.CategoryName" & vbCrLf
    s = s & "ORDER BY c.CategoryName" & vbCrLf
    SaveQuery "StockByCategoryQuery", "«·„Œ“Ê‰ Õ”» «· ’‰Ì›: ⁄œœ «·„‰ Ã«  Ê«·ﬂ„Ì… Ê«·ﬁÌ„…", s
End Sub

Private Sub Q_StockCountQuery()
    Dim s As String
    s = "SELECT c.StockCountID, c.CountNumber, c.CountDate, c.Status, c.CategoryID, g.CategoryName," & vbCrLf
    s = s & "       c.WarehouseID, w.WarehouseName," & vbCrLf
    s = s & "       d.ProductID, p.ProductCode, p.ProductName, d.SystemQuantity, d.ActualQuantity, d.Difference," & vbCrLf
    s = s & "       d.UnitCost, d.DifferenceValue, d.Notes" & vbCrLf
    s = s & "FROM (((StockCountDetails AS d INNER JOIN StockCounts AS c ON d.StockCountID = c.StockCountID)" & vbCrLf
    s = s & "       INNER JOIN Products AS p ON d.ProductID = p.ProductID)" & vbCrLf
    s = s & "      LEFT JOIN [@Categories] AS g ON c.CategoryID = g.CategoryID)" & vbCrLf
    s = s & "     LEFT JOIN [@Warehouses] AS w ON c.WarehouseID = w.WarehouseID" & vbCrLf
    s = s & "ORDER BY c.StockCountID, p.ProductName" & vbCrLf
    SaveQuery "StockCountQuery", " ›«’Ì· Ã·”«  «·Ã—œ: «·ﬂ„Ì… «·„”Ã·… Ê«·›⁄·Ì… Ê«·›—ﬁ ÊﬁÌ„ Â", s
End Sub

Private Sub Q_qryCustomerOpening()
    Dim s As String
    s = "SELECT c.CustomerID, c.CustomerName, c.OpeningBalance," & vbCrLf
    s = s & "       IIf(st.OpeningDate Is Null, c.CreatedAt, st.OpeningDate) AS OpeningOn" & vbCrLf
    s = s & "FROM [@Customers] AS c, Settings AS st" & vbCrLf
    s = s & "WHERE st.SettingID = 1 AND c.OpeningBalance <> 0" & vbCrLf
    SaveQuery "qryCustomerOpening", "«·—’Ìœ «·«›  «ÕÌ ·ﬂ· ⁄„Ì· » «—ÌŒ »œ¡ «· ‘€Ì·", s
End Sub

Private Sub Q_qrySupplierOpening()
    Dim s As String
    s = "SELECT s.SupplierID, s.SupplierName, s.OpeningBalance," & vbCrLf
    s = s & "       IIf(st.OpeningDate Is Null, s.CreatedAt, st.OpeningDate) AS OpeningOn" & vbCrLf
    s = s & "FROM [@Suppliers] AS s, Settings AS st" & vbCrLf
    s = s & "WHERE st.SettingID = 1 AND s.OpeningBalance <> 0" & vbCrLf
    SaveQuery "qrySupplierOpening", "«·—’Ìœ «·«›  «ÕÌ ·ﬂ· „Ê—œ » «—ÌŒ »œ¡ «· ‘€Ì·", s
End Sub

Private Sub Q_qryOpeningAccountLines()
    Dim s As String
    s = "SELECT o.OpeningLineID, o.AccountCode AS LineAccount, o.Debit AS LineDebit, o.Credit AS LineCredit, a.AccountName," & vbCrLf
    s = s & "       st.OpeningDate AS OpeningOn" & vbCrLf
    s = s & "FROM (OpeningBalances AS o INNER JOIN [@Accounts] AS a ON o.AccountCode = a.AccountCode), Settings AS st" & vbCrLf
    s = s & "WHERE st.SettingID = 1 AND st.OpeningDate Is Not Null" & vbCrLf
    SaveQuery "qryOpeningAccountLines", "«·√—’œ… «·«›  «ÕÌ… ··Õ”«»«  «·⁄«„… » «—ÌŒ »œ¡ «· ‘€Ì· (·« ‘Ì¡ ﬁ»· Õ›Ÿ «· «—ÌŒ)", s
End Sub

Private Sub Q_qryOpeningTotals()
    Dim s As String
    s = "SELECT e.SourceType, t.TypeName, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit" & vbCrLf
    s = s & "FROM (JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)" & vbCrLf
    s = s & "     INNER JOIN [@JournalSourceTypes] AS t ON e.SourceType = t.SourceType" & vbCrLf
    s = s & "WHERE l.AccountCode = 3900" & vbCrLf
    s = s & "GROUP BY e.SourceType, t.TypeName" & vbCrLf
    SaveQuery "qryOpeningTotals", "Õ”«» ≈Ã„«·Ì «·√—’œ… «·«›  «ÕÌ… (3900): „œÌ‰Â Êœ«∆‰Â Õ”» „’œ— «·—’Ìœ", s
End Sub

Private Sub Q_qryCustomerLedger()
    Dim s As String
    s = "SELECT h.CustomerID, h.InvoiceDate AS EntryDate, 'SALE' AS EntryType," & vbCrLf
    s = s & "       '›« Ê—… »Ì⁄' AS EntryTypeName, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber," & vbCrLf
    s = s & "       h.TotalAmount AS Debit, h.PaidAmount AS Credit" & vbCrLf
    s = s & "FROM SalesInvoices AS h" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT r.CustomerID, r.ReturnDate, 'SALES_RETURN', '„— Ã⁄ »Ì⁄', r.SalesReturnID, r.ReturnNumber," & vbCrLf
    s = s & "       r.RefundedAmount, r.TotalAmount" & vbCrLf
    s = s & "FROM SalesReturns AS r" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT p.CustomerID, p.PaymentDate, 'PAYMENT', '”‰œ ﬁ»÷', p.PaymentID, p.PaymentNumber," & vbCrLf
    s = s & "       CCur(0), p.Amount" & vbCrLf
    s = s & "FROM CustomerPayments AS p" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT c.CustomerID, c.OpeningOn, 'OPENING', '—’Ìœ «›  «ÕÌ', 0, '-'," & vbCrLf
    s = s & "       IIf(c.OpeningBalance > 0, c.OpeningBalance, 0)," & vbCrLf
    s = s & "       IIf(c.OpeningBalance < 0, -c.OpeningBalance, 0)" & vbCrLf
    s = s & "FROM qryCustomerOpening AS c" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT q.CustomerID, q.IssueDate, 'CHEQUE', '‘Ìﬂ Ê«—œ', q.ChequeID, q.ChequeNo, CCur(0), q.Amount" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'IN'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT q.CustomerID, q.StatusDate, 'CHEQUE_BOUNCE', '‘Ìﬂ „— œ', q.ChequeID, q.ChequeNo, q.Amount, CCur(0)" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'IN' AND q.Status = 'BOUNCED'" & vbCrLf
    SaveQuery "qryCustomerLedger", "œ› — Õ”«» «·⁄„·«¡: „œÌ‰ (⁄·ÌÂ) / œ«∆‰ (·Â)", s
End Sub

Private Sub Q_qryCustomerLedgerTotals()
    Dim s As String
    s = "SELECT CustomerID, Sum(Debit) AS TotalDebit, Sum(Credit) AS TotalCredit," & vbCrLf
    s = s & "       Max(EntryDate) AS LastEntryDate" & vbCrLf
    s = s & "FROM qryCustomerLedger" & vbCrLf
    s = s & "GROUP BY CustomerID" & vbCrLf
    SaveQuery "qryCustomerLedgerTotals", "„Ã«„Ì⁄ Õ”«» ﬂ· ⁄„Ì·", s
End Sub

Private Sub Q_CustomerBalanceQuery()
    Dim s As String
    s = "SELECT c.CustomerID, c.CustomerName, c.Mobile, c.CreditLimit, c.AllowCredit, c.IsActive," & vbCrLf
    s = s & "       CCur(Nz(l.TotalDebit, 0)) AS DebitTotal, CCur(Nz(l.TotalCredit, 0)) AS CreditTotal," & vbCrLf
    s = s & "       CCur(Nz(l.TotalDebit, 0)) - CCur(Nz(l.TotalCredit, 0)) AS Balance," & vbCrLf
    s = s & "       c.CurrentBalance AS CachedBalance, l.LastEntryDate" & vbCrLf
    s = s & "FROM [@Customers] AS c LEFT JOIN qryCustomerLedgerTotals AS l ON c.CustomerID = l.CustomerID" & vbCrLf
    s = s & "ORDER BY c.CustomerName" & vbCrLf
    SaveQuery "CustomerBalanceQuery", "—’Ìœ ﬂ· ⁄„Ì· „Õ”Ê»« „‰ «·Õ—ﬂ«  („ÊÃ» = ⁄·ÌÂ ··„Õ·)", s
End Sub

Private Sub Q_CustomersWithDebtQuery()
    Dim s As String
    s = "SELECT * FROM CustomerBalanceQuery" & vbCrLf
    s = s & "WHERE Balance > 0" & vbCrLf
    s = s & "ORDER BY Balance DESC" & vbCrLf
    SaveQuery "CustomersWithDebtQuery", "«·⁄„·«¡ «·–Ì‰ ⁄·ÌÂ„ „»«·€ „” Õﬁ…", s
End Sub

Private Sub Q_CustomerStatementQuery()
    Dim s As String
    s = "SELECT 1 AS SortKey, l.EntryDate, l.EntryType, l.EntryTypeName, l.DocNumber, l.Debit, l.Credit" & vbCrLf
    s = s & "FROM qryCustomerLedger AS l" & vbCrLf
    s = s & "WHERE l.CustomerID = QLong('CustomerID') AND l.EntryDate >= QDate('PeriodStart') AND l.EntryDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 0, QDate('PeriodStart'), 'BALANCE_FWD', '—’Ìœ ”«»ﬁ', '-'," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)) > 0, CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)), 0)," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)) < 0, CCur(Nz(Sum(o.Credit), 0)) - CCur(Nz(Sum(o.Debit), 0)), 0)" & vbCrLf
    s = s & "FROM qryCustomerLedger AS o" & vbCrLf
    s = s & "WHERE o.CustomerID = QLong('CustomerID') AND o.EntryDate < QDate('PeriodStart')" & vbCrLf
    s = s & "ORDER BY SortKey, EntryDate" & vbCrLf
    SaveQuery "CustomerStatementQuery", "ﬂ‘› Õ”«» ⁄„Ì· ·› —…: —’Ìœ ”«»ﬁ À„ «·Õ—ﬂ« ", s
End Sub

Private Sub Q_qrySupplierLedger()
    Dim s As String
    s = "SELECT h.SupplierID, h.InvoiceDate AS EntryDate, 'PURCHASE' AS EntryType," & vbCrLf
    s = s & "       '›« Ê—… ‘—«¡' AS EntryTypeName, h.PurchaseInvoiceID AS DocID, h.InvoiceNumber AS DocNumber," & vbCrLf
    s = s & "       h.PaidAmount AS Debit, h.TotalAmount AS Credit" & vbCrLf
    s = s & "FROM PurchaseInvoices AS h" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT r.SupplierID, r.ReturnDate, 'PURCHASE_RETURN', '„— Ã⁄ ‘—«¡', r.PurchaseReturnID," & vbCrLf
    s = s & "       r.ReturnNumber, r.TotalAmount, r.RefundedAmount" & vbCrLf
    s = s & "FROM PurchaseReturns AS r" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT p.SupplierID, p.PaymentDate, 'PAYMENT', '”‰œ ’—›', p.PaymentID, p.PaymentNumber," & vbCrLf
    s = s & "       p.Amount, CCur(0)" & vbCrLf
    s = s & "FROM SupplierPayments AS p" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT s.SupplierID, s.OpeningOn, 'OPENING', '—’Ìœ «›  «ÕÌ', 0, '-'," & vbCrLf
    s = s & "       IIf(s.OpeningBalance < 0, -s.OpeningBalance, 0)," & vbCrLf
    s = s & "       IIf(s.OpeningBalance > 0, s.OpeningBalance, 0)" & vbCrLf
    s = s & "FROM qrySupplierOpening AS s" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT q.SupplierID, q.IssueDate, 'CHEQUE', '‘Ìﬂ ’«œ—', q.ChequeID, q.ChequeNo, q.Amount, CCur(0)" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'OUT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT q.SupplierID, q.StatusDate, 'CHEQUE_BOUNCE', '‘Ìﬂ „— œ', q.ChequeID, q.ChequeNo, CCur(0), q.Amount" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'OUT' AND q.Status = 'BOUNCED'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.SupplierID, l.CostDate, 'LANDED_COST', ' ﬂ«·Ì› «” Ì—«œ', l.LandedCostID, l.CostNumber, CCur(0), l.TotalAmount" & vbCrLf
    s = s & "FROM LandedCosts AS l" & vbCrLf
    s = s & "WHERE l.Status = 'POSTED'" & vbCrLf
    SaveQuery "qrySupplierLedger", "œ› — Õ”«» «·„Ê—œÌ‰: œ«∆‰ (··„Ê—œ) / „œÌ‰ (”ıœˆ¯œ ·Â)", s
End Sub

Private Sub Q_qrySupplierLedgerTotals()
    Dim s As String
    s = "SELECT SupplierID, Sum(Debit) AS TotalDebit, Sum(Credit) AS TotalCredit," & vbCrLf
    s = s & "       Max(EntryDate) AS LastEntryDate" & vbCrLf
    s = s & "FROM qrySupplierLedger" & vbCrLf
    s = s & "GROUP BY SupplierID" & vbCrLf
    SaveQuery "qrySupplierLedgerTotals", "„Ã«„Ì⁄ Õ”«» ﬂ· „Ê—œ", s
End Sub

Private Sub Q_SupplierBalanceQuery()
    Dim s As String
    s = "SELECT s.SupplierID, s.SupplierName, s.ContactPerson, s.Mobile, s.IsActive," & vbCrLf
    s = s & "       CCur(Nz(l.TotalDebit, 0)) AS DebitTotal, CCur(Nz(l.TotalCredit, 0)) AS CreditTotal," & vbCrLf
    s = s & "       CCur(Nz(l.TotalCredit, 0)) - CCur(Nz(l.TotalDebit, 0)) AS Balance," & vbCrLf
    s = s & "       s.CurrentBalance AS CachedBalance, l.LastEntryDate" & vbCrLf
    s = s & "FROM [@Suppliers] AS s LEFT JOIN qrySupplierLedgerTotals AS l ON s.SupplierID = l.SupplierID" & vbCrLf
    s = s & "ORDER BY s.SupplierName" & vbCrLf
    SaveQuery "SupplierBalanceQuery", "—’Ìœ ﬂ· „Ê—œ „Õ”Ê»« „‰ «·Õ—ﬂ«  („ÊÃ» = „” Õﬁ ··„Ê—œ)", s
End Sub

Private Sub Q_qrySupplierFxMoves()
    Dim s As String
    s = "SELECT h.SupplierID, h.CurrencyCode, h.TotalAmount - h.PaidAmount AS BaseAmount," & vbCrLf
    s = s & "       Round((h.TotalAmount - h.PaidAmount) / h.ExchangeRate, 2) AS FxAmount" & vbCrLf
    s = s & "FROM PurchaseInvoices AS h" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT r.SupplierID, r.CurrencyCode, r.RefundedAmount - r.TotalAmount, Round((r.RefundedAmount - r.TotalAmount) / r.ExchangeRate, 2)" & vbCrLf
    s = s & "FROM PurchaseReturns AS r" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT p.SupplierID, p.CurrencyCode, -p.Amount, Round(-p.Amount / p.ExchangeRate, 2)" & vbCrLf
    s = s & "FROM SupplierPayments AS p" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT s.SupplierID, z.CurrencyCode, s.OpeningBalance, s.OpeningBalance" & vbCrLf
    s = s & "FROM Suppliers AS s, Settings AS z" & vbCrLf
    s = s & "WHERE z.SettingID = 1 AND s.OpeningBalance <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT q.SupplierID, z.CurrencyCode, IIf(q.Status = 'BOUNCED', 0, -q.Amount), IIf(q.Status = 'BOUNCED', 0, -q.Amount)" & vbCrLf
    s = s & "FROM Cheques AS q, Settings AS z" & vbCrLf
    s = s & "WHERE z.SettingID = 1 AND q.Direction = 'OUT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.SupplierID, l.CurrencyCode, l.TotalAmount, Round(l.TotalAmount / l.ExchangeRate, 2)" & vbCrLf
    s = s & "FROM LandedCosts AS l" & vbCrLf
    s = s & "WHERE l.Status = 'POSTED'" & vbCrLf
    SaveQuery "qrySupplierFxMoves", "Õ—ﬂ«  √—’œ… «·„Ê—œÌ‰ »⁄„·… ﬂ· „” ‰œ («·—’Ìœ «·«›  «ÕÌ Ê«·‘Ìﬂ«  »⁄„·… «·»—‰«„Ã)", s
End Sub

Private Sub Q_qryLatestRateDates()
    Dim s As String
    s = "SELECT CurrencyCode, Max(RateDate) AS LastRateDate" & vbCrLf
    s = s & "FROM CurrencyRates" & vbCrLf
    s = s & "GROUP BY CurrencyCode" & vbCrLf
    SaveQuery "qryLatestRateDates", " «—ÌŒ ¬Œ— ”⁄— ·ﬂ· ⁄„·…", s
End Sub

Private Sub Q_qryLatestRates()
    Dim s As String
    s = "SELECT r.CurrencyCode, r.RateDate, r.Rate" & vbCrLf
    s = s & "FROM CurrencyRates AS r INNER JOIN qryLatestRateDates AS d" & vbCrLf
    s = s & "     ON (r.CurrencyCode = d.CurrencyCode AND r.RateDate = d.LastRateDate)" & vbCrLf
    SaveQuery "qryLatestRates", "¬Œ— „⁄«„· ·ﬂ· ⁄„·…", s
End Sub

Private Sub Q_qrySupplierFxTotals()
    Dim s As String
    s = "SELECT SupplierID, CurrencyCode, Sum(BaseAmount) AS BookBalance, Sum(FxAmount) AS FxBalance" & vbCrLf
    s = s & "FROM qrySupplierFxMoves" & vbCrLf
    s = s & "GROUP BY SupplierID, CurrencyCode" & vbCrLf
    SaveQuery "qrySupplierFxTotals", "—’Ìœ ﬂ· „Ê—œ »ﬂ· ⁄„·…", s
End Sub

Private Sub Q_SupplierFxBalanceQuery()
    Dim s As String
    s = "SELECT s.SupplierName, t.SupplierID, t.CurrencyCode, t.FxBalance, t.BookBalance, l.Rate AS LastRate, l.RateDate AS LastRateDate," & vbCrLf
    s = s & "       Round(t.FxBalance * CCur(Nz(l.Rate, 0)), 2) AS RevaluedBalance," & vbCrLf
    s = s & "       Round(t.FxBalance * CCur(Nz(l.Rate, 0)), 2) - t.BookBalance AS FxDifference" & vbCrLf
    s = s & "FROM (qrySupplierFxTotals AS t INNER JOIN [@Suppliers] AS s ON t.SupplierID = s.SupplierID)" & vbCrLf
    s = s & "      LEFT JOIN qryLatestRates AS l ON t.CurrencyCode = l.CurrencyCode" & vbCrLf
    s = s & "WHERE t.CurrencyCode <> (SELECT st.CurrencyCode FROM Settings AS st WHERE st.SettingID = 1) AND (t.FxBalance <> 0 OR t.BookBalance <> 0)" & vbCrLf
    SaveQuery "SupplierFxBalanceQuery", "√—’œ… «·„Ê—œÌ‰ »«·⁄„·«  «·√Ã‰»Ì…: »«·œ›« —° Ê»¬Œ— ”⁄—° Ê›—ﬁ «·⁄„·… €Ì— «·„Õﬁﬁ", s
End Sub

Private Sub Q_SupplierStatementQuery()
    Dim s As String
    s = "SELECT 1 AS SortKey, l.EntryDate, l.EntryType, l.EntryTypeName, l.DocNumber, l.Debit, l.Credit" & vbCrLf
    s = s & "FROM qrySupplierLedger AS l" & vbCrLf
    s = s & "WHERE l.SupplierID = QLong('SupplierID') AND l.EntryDate >= QDate('PeriodStart') AND l.EntryDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 0, QDate('PeriodStart'), 'BALANCE_FWD', '—’Ìœ ”«»ﬁ', '-'," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)) > 0, CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)), 0)," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)) < 0, CCur(Nz(Sum(o.Credit), 0)) - CCur(Nz(Sum(o.Debit), 0)), 0)" & vbCrLf
    s = s & "FROM qrySupplierLedger AS o" & vbCrLf
    s = s & "WHERE o.SupplierID = QLong('SupplierID') AND o.EntryDate < QDate('PeriodStart')" & vbCrLf
    s = s & "ORDER BY SortKey, EntryDate" & vbCrLf
    SaveQuery "SupplierStatementQuery", "ﬂ‘› Õ”«» „Ê—œ ·› —…: —’Ìœ ”«»ﬁ À„ «·Õ—ﬂ« ", s
End Sub

Private Sub Q_qryCustomerAllocSums()
    Dim s As String
    s = "SELECT PaymentID, Sum(Amount) AS SumAllocated" & vbCrLf
    s = s & "FROM CustomerAllocations" & vbCrLf
    s = s & "GROUP BY PaymentID" & vbCrLf
    SaveQuery "qryCustomerAllocSums", "„Ã„Ê⁄ „« —ı»ÿ „‰ ﬂ· ”‰œ »«·›Ê« Ì—", s
End Sub

Private Sub Q_qryCustomerPaymentFree()
    Dim s As String
    s = "SELECT p.PaymentID, p.CustomerID AS PartyID, p.PaymentNumber, p.PaymentDate, p.Amount," & vbCrLf
    s = s & "       CCur(Nz(s.SumAllocated, 0)) AS Allocated, p.Amount - CCur(Nz(s.SumAllocated, 0)) AS Free" & vbCrLf
    s = s & "FROM CustomerPayments AS p LEFT JOIN qryCustomerAllocSums AS s ON p.PaymentID = s.PaymentID" & vbCrLf
    SaveQuery "qryCustomerPaymentFree", "”‰œ«  «·ﬁ»÷: «·„—»Êÿ »«·›Ê« Ì— Ê«·»«ﬁÌ €Ì— «·„—»Êÿ", s
End Sub

Private Sub Q_qryCustomerInvoiceAlloc()
    Dim s As String
    s = "SELECT SalesInvoiceID, Sum(Amount) AS SumAllocated" & vbCrLf
    s = s & "FROM CustomerAllocations" & vbCrLf
    s = s & "GROUP BY SalesInvoiceID" & vbCrLf
    SaveQuery "qryCustomerInvoiceAlloc", "„Ã„Ê⁄ „« —ı»ÿ »ﬂ· ›« Ê—… „‰ «·”‰œ« ", s
End Sub

Private Sub Q_qryCustomerInvoiceReturns()
    Dim s As String
    s = "SELECT SalesInvoiceID, Sum(TotalAmount - RefundedAmount) AS SumReturned" & vbCrLf
    s = s & "FROM SalesReturns" & vbCrLf
    s = s & "GROUP BY SalesInvoiceID" & vbCrLf
    SaveQuery "qryCustomerInvoiceReturns", "„— Ã⁄«  ﬂ· ›« Ê—… «·„Œ’Ê„… „‰ —’Ìœ «·Õ”«»", s
End Sub

Private Sub Q_qryCustomerInvoiceFree()
    Dim s As String
    s = "SELECT h.SalesInvoiceID AS InvoiceID, h.CustomerID AS PartyID, h.InvoiceNumber, h.InvoiceDate, h.DueDate," & vbCrLf
    s = s & "       h.RemainingAmount, CCur(Nz(a.SumAllocated, 0)) AS Allocated, CCur(Nz(r.SumReturned, 0)) AS Returned," & vbCrLf
    s = s & "       h.RemainingAmount - CCur(Nz(a.SumAllocated, 0)) - CCur(Nz(r.SumReturned, 0)) AS Free" & vbCrLf
    s = s & "FROM (SalesInvoices AS h LEFT JOIN qryCustomerInvoiceAlloc AS a ON h.SalesInvoiceID = a.SalesInvoiceID)" & vbCrLf
    s = s & "     LEFT JOIN qryCustomerInvoiceReturns AS r ON h.SalesInvoiceID = r.SalesInvoiceID" & vbCrLf
    s = s & "WHERE h.RemainingAmount > 0" & vbCrLf
    SaveQuery "qryCustomerInvoiceFree", "«·›Ê« Ì— «·¬Ã·…: «·„ »ﬁÌ Ê„« —ı»ÿ »Â« Ê„« Ì„ﬂ‰ —»ÿÂ", s
End Sub

Private Sub Q_qrySupplierAllocSums()
    Dim s As String
    s = "SELECT PaymentID, Sum(Amount) AS SumAllocated" & vbCrLf
    s = s & "FROM SupplierAllocations" & vbCrLf
    s = s & "GROUP BY PaymentID" & vbCrLf
    SaveQuery "qrySupplierAllocSums", "„Ã„Ê⁄ „« —ı»ÿ „‰ ﬂ· ”‰œ »«·›Ê« Ì—", s
End Sub

Private Sub Q_qrySupplierPaymentFree()
    Dim s As String
    s = "SELECT p.PaymentID, p.SupplierID AS PartyID, p.PaymentNumber, p.PaymentDate, p.Amount," & vbCrLf
    s = s & "       CCur(Nz(s.SumAllocated, 0)) AS Allocated, p.Amount - CCur(Nz(s.SumAllocated, 0)) AS Free" & vbCrLf
    s = s & "FROM SupplierPayments AS p LEFT JOIN qrySupplierAllocSums AS s ON p.PaymentID = s.PaymentID" & vbCrLf
    SaveQuery "qrySupplierPaymentFree", "”‰œ«  «·’—›: «·„—»Êÿ »«·›Ê« Ì— Ê«·»«ﬁÌ €Ì— «·„—»Êÿ", s
End Sub

Private Sub Q_qrySupplierInvoiceAlloc()
    Dim s As String
    s = "SELECT PurchaseInvoiceID, Sum(Amount) AS SumAllocated" & vbCrLf
    s = s & "FROM SupplierAllocations" & vbCrLf
    s = s & "GROUP BY PurchaseInvoiceID" & vbCrLf
    SaveQuery "qrySupplierInvoiceAlloc", "„Ã„Ê⁄ „« —ı»ÿ »ﬂ· ›« Ê—… „‰ «·”‰œ« ", s
End Sub

Private Sub Q_qrySupplierInvoiceReturns()
    Dim s As String
    s = "SELECT PurchaseInvoiceID, Sum(TotalAmount - RefundedAmount) AS SumReturned" & vbCrLf
    s = s & "FROM PurchaseReturns" & vbCrLf
    s = s & "GROUP BY PurchaseInvoiceID" & vbCrLf
    SaveQuery "qrySupplierInvoiceReturns", "„— Ã⁄«  ﬂ· ›« Ê—… «·„Œ’Ê„… „‰ —’Ìœ «·Õ”«»", s
End Sub

Private Sub Q_qrySupplierInvoiceFree()
    Dim s As String
    s = "SELECT h.PurchaseInvoiceID AS InvoiceID, h.SupplierID AS PartyID, h.InvoiceNumber, h.InvoiceDate, h.DueDate," & vbCrLf
    s = s & "       h.RemainingAmount, CCur(Nz(a.SumAllocated, 0)) AS Allocated, CCur(Nz(r.SumReturned, 0)) AS Returned," & vbCrLf
    s = s & "       h.RemainingAmount - CCur(Nz(a.SumAllocated, 0)) - CCur(Nz(r.SumReturned, 0)) AS Free" & vbCrLf
    s = s & "FROM (PurchaseInvoices AS h LEFT JOIN qrySupplierInvoiceAlloc AS a ON h.PurchaseInvoiceID = a.PurchaseInvoiceID)" & vbCrLf
    s = s & "     LEFT JOIN qrySupplierInvoiceReturns AS r ON h.PurchaseInvoiceID = r.PurchaseInvoiceID" & vbCrLf
    s = s & "WHERE h.RemainingAmount > 0" & vbCrLf
    SaveQuery "qrySupplierInvoiceFree", "«·›Ê« Ì— «·¬Ã·…: «·„ »ﬁÌ Ê„« —ı»ÿ »Â« Ê„« Ì„ﬂ‰ —»ÿÂ", s
End Sub

Private Sub Q_qryAgingDebits()
    Dim s As String
    s = "SELECT 'C' AS PartyKind, h.CustomerID AS PartyID, 'INVOICE' AS DocType, h.SalesInvoiceID AS DocID," & vbCrLf
    s = s & "       h.InvoiceNumber AS DocNo, h.InvoiceDate AS DocDate, h.DueDate, c.PaymentTermsDays AS TermsDays," & vbCrLf
    s = s & "       h.RemainingAmount AS Amount" & vbCrLf
    s = s & "FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE h.RemainingAmount > 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'C', c.CustomerID, 'OPENING', c.CustomerID, '—’Ìœ «›  «ÕÌ', c.OpeningOn, c.OpeningOn, 0, c.OpeningBalance" & vbCrLf
    s = s & "FROM qryCustomerOpening AS c" & vbCrLf
    s = s & "WHERE c.OpeningBalance > 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'S', h.SupplierID, 'INVOICE', h.PurchaseInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.DueDate," & vbCrLf
    s = s & "       s.PaymentTermsDays, h.RemainingAmount" & vbCrLf
    s = s & "FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE h.RemainingAmount > 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'S', s.SupplierID, 'OPENING', s.SupplierID, '—’Ìœ «›  «ÕÌ', s.OpeningOn, s.OpeningOn, 0, s.OpeningBalance" & vbCrLf
    s = s & "FROM qrySupplierOpening AS s" & vbCrLf
    s = s & "WHERE s.OpeningBalance > 0" & vbCrLf
    SaveQuery "qryAgingDebits", "«·„” Õﬁ ⁄·Ï ﬂ· ⁄„Ì· Ê··„Ê—œ »«·„” ‰œ: «·›Ê« Ì— «·¬Ã·… Ê«·—’Ìœ «·«›  «ÕÌ", s
End Sub

Private Sub Q_qryAgingCredits()
    Dim s As String
    s = "SELECT 'C' AS PartyKind, r.CustomerID AS PartyID, 'RETURN' AS CreditType, r.SalesReturnID AS CreditID," & vbCrLf
    s = s & "       r.ReturnNumber AS CreditNo, r.ReturnDate AS CreditDate, r.TotalAmount - r.RefundedAmount AS Amount," & vbCrLf
    s = s & "       r.SalesInvoiceID AS TargetID" & vbCrLf
    s = s & "FROM SalesReturns AS r" & vbCrLf
    s = s & "WHERE r.TotalAmount - r.RefundedAmount > 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'C', p.CustomerID, 'PAYMENT', p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount, 0" & vbCrLf
    s = s & "FROM CustomerPayments AS p" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'C', c.CustomerID, 'OPENING', c.CustomerID, '—’Ìœ «›  «ÕÌ', c.OpeningOn, -c.OpeningBalance, 0" & vbCrLf
    s = s & "FROM qryCustomerOpening AS c" & vbCrLf
    s = s & "WHERE c.OpeningBalance < 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'S', r.SupplierID, 'RETURN', r.PurchaseReturnID, r.ReturnNumber, r.ReturnDate, r.TotalAmount - r.RefundedAmount," & vbCrLf
    s = s & "       r.PurchaseInvoiceID" & vbCrLf
    s = s & "FROM PurchaseReturns AS r" & vbCrLf
    s = s & "WHERE r.TotalAmount - r.RefundedAmount > 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'S', p.SupplierID, 'PAYMENT', p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount, 0" & vbCrLf
    s = s & "FROM SupplierPayments AS p" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'S', s.SupplierID, 'OPENING', s.SupplierID, '—’Ìœ «›  «ÕÌ', s.OpeningOn, -s.OpeningBalance, 0" & vbCrLf
    s = s & "FROM qrySupplierOpening AS s" & vbCrLf
    s = s & "WHERE s.OpeningBalance < 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'C', q.CustomerID, 'CHEQUE', q.ChequeID, q.ChequeNo, q.IssueDate, q.Amount, 0" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'IN' AND q.Status <> 'BOUNCED'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'S', q.SupplierID, 'CHEQUE', q.ChequeID, q.ChequeNo, q.IssueDate, q.Amount, 0" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'OUT' AND q.Status <> 'BOUNCED'" & vbCrLf
    SaveQuery "qryAgingCredits", "„« Ì”œœ «·„” Õﬁ: «·„— Ã⁄«  (⁄·Ï ›« Ê— Â« √Ê·«) Ê«·”‰œ«  Ê«·—’Ìœ «·«›  «ÕÌ «·œ«∆‰", s
End Sub

Private Sub Q_qryAgingAllocations()
    Dim s As String
    s = "SELECT 'C' AS PartyKind, p.CustomerID AS PartyID, a.PaymentID, a.SalesInvoiceID AS InvoiceID, a.Amount" & vbCrLf
    s = s & "FROM CustomerAllocations AS a INNER JOIN CustomerPayments AS p ON a.PaymentID = p.PaymentID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'C', p.CustomerID, p.PaymentID, p.SalesInvoiceID, p.Amount" & vbCrLf
    s = s & "FROM CustomerPayments AS p LEFT JOIN qryCustomerAllocSums AS s ON p.PaymentID = s.PaymentID" & vbCrLf
    s = s & "WHERE p.SalesInvoiceID Is Not Null AND s.PaymentID Is Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'S', p.SupplierID, a.PaymentID, a.PurchaseInvoiceID, a.Amount" & vbCrLf
    s = s & "FROM SupplierAllocations AS a INNER JOIN SupplierPayments AS p ON a.PaymentID = p.PaymentID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'S', p.SupplierID, p.PaymentID, p.PurchaseInvoiceID, p.Amount" & vbCrLf
    s = s & "FROM SupplierPayments AS p LEFT JOIN qrySupplierAllocSums AS s ON p.PaymentID = s.PaymentID" & vbCrLf
    s = s & "WHERE p.PurchaseInvoiceID Is Not Null AND s.PaymentID Is Null" & vbCrLf
    SaveQuery "qryAgingAllocations", "—»ÿ «·”‰œ«  »«·›Ê« Ì— (Ê„‰Â« «·”‰œ «·„”Ã· ⁄‰ ›« Ê—… ﬁ»· «·—»ÿ)", s
End Sub

Private Sub Q_qryInstallmentUpTo()
    Dim s As String
    s = "SELECT l.InstallmentLineID, l.PlanID, l.InstallmentNo, l.DueDate, l.Amount, Sum(e.Amount) AS UpTo" & vbCrLf
    s = s & "FROM InstallmentLines AS l INNER JOIN InstallmentLines AS e ON l.PlanID = e.PlanID" & vbCrLf
    s = s & "WHERE e.InstallmentNo <= l.InstallmentNo" & vbCrLf
    s = s & "GROUP BY l.InstallmentLineID, l.PlanID, l.InstallmentNo, l.DueDate, l.Amount" & vbCrLf
    SaveQuery "qryInstallmentUpTo", "ﬂ· ﬁ”ÿ Ê„Ã„Ê⁄ «·√ﬁ”«ÿ Õ Ï ÂÊ ›Ì ÃœÊ·Â (docs/115)", s
End Sub

Private Sub Q_qryInstallmentPlanPaid()
    Dim s As String
    s = "SELECT p.PlanID, p.SalesInvoiceID, p.CustomerID, p.FinancedAmount," & vbCrLf
    s = s & "       IIf(CCur(Nz(f.Allocated, 0)) + CCur(Nz(f.Returned, 0)) > p.FinancedAmount, p.FinancedAmount," & vbCrLf
    s = s & "           CCur(Nz(f.Allocated, 0)) + CCur(Nz(f.Returned, 0))) AS PaidAmount" & vbCrLf
    s = s & "FROM InstallmentPlans AS p LEFT JOIN qryCustomerInvoiceFree AS f ON p.SalesInvoiceID = f.InvoiceID" & vbCrLf
    SaveQuery "qryInstallmentPlanPaid", "«·„”œÛ¯œ „‰ ﬂ· ÃœÊ· √ﬁ”«ÿ: „« —ı»ÿ »›« Ê— Â „‰ ”‰œ«  «·ﬁ»÷ Ê„— Ã⁄« Â« (docs/115)", s
End Sub

Private Sub Q_qryInstallmentStatus()
    Dim s As String
    s = "SELECT u.InstallmentLineID, u.PlanID, u.InstallmentNo, u.DueDate, u.Amount," & vbCrLf
    s = s & "       IIf(pp.PaidAmount >= u.UpTo, u.Amount," & vbCrLf
    s = s & "           IIf(pp.PaidAmount <= u.UpTo - u.Amount, 0, pp.PaidAmount - u.UpTo + u.Amount)) AS PaidPart," & vbCrLf
    s = s & "       IIf(pp.PaidAmount >= u.UpTo, 0," & vbCrLf
    s = s & "           IIf(pp.PaidAmount <= u.UpTo - u.Amount, u.Amount, u.UpTo - pp.PaidAmount)) AS LeftPart" & vbCrLf
    s = s & "FROM qryInstallmentUpTo AS u INNER JOIN qryInstallmentPlanPaid AS pp ON u.PlanID = pp.PlanID" & vbCrLf
    SaveQuery "qryInstallmentStatus", "ﬂ· ﬁ”ÿ: «·„”œÛ¯œ „‰Â Ê«·»«ﬁÌ° Ê«·„”œÛ¯œ Ì”œœ «·√ﬁ”«ÿ » — Ì»Â« (docs/115)", s
End Sub

Private Sub Q_qryInstallmentPlanDue()
    Dim s As String
    s = "SELECT s.PlanID, Sum(IIf(s.DueDate < Date(), s.LeftPart, 0)) AS LateLeft," & vbCrLf
    s = s & "       Sum(IIf(s.DueDate < Date(), 1, 0)) AS LateParts, Min(s.DueDate) AS NextDue" & vbCrLf
    s = s & "FROM qryInstallmentStatus AS s" & vbCrLf
    s = s & "WHERE s.LeftPart > 0" & vbCrLf
    s = s & "GROUP BY s.PlanID" & vbCrLf
    SaveQuery "qryInstallmentPlanDue", "·ﬂ· ÃœÊ· √ﬁ”«ÿ: «·„ √Œ— Ê⁄œœ √ﬁ”«ÿÂ Ê√ﬁ—» «” Õﬁ«ﬁ »«ﬁÚ (docs/115)", s
End Sub

Private Sub Q_InstallmentPlanQuery()
    Dim s As String
    s = "SELECT p.PlanID, h.InvoiceNumber, h.InvoiceDate, p.CustomerID, c.CustomerName, p.PlanDate, p.FinancedAmount," & vbCrLf
    s = s & "       p.InstallmentCount, pp.PaidAmount, p.FinancedAmount - pp.PaidAmount AS LeftAmount," & vbCrLf
    s = s & "       CCur(Nz(d.LateLeft, 0)) AS LateAmount, CCur(Nz(d.LateParts, 0)) AS LateCount, d.NextDue," & vbCrLf
    s = s & "       IIf(pp.PaidAmount >= p.FinancedAmount, '„ﬂ „·', IIf(CCur(Nz(d.LateParts, 0)) > 0, '„ √Œ—', 'Ã«—Ú')) AS StatusName" & vbCrLf
    s = s & "FROM (((InstallmentPlans AS p INNER JOIN qryInstallmentPlanPaid AS pp ON p.PlanID = pp.PlanID)" & vbCrLf
    s = s & "       INNER JOIN SalesInvoices AS h ON p.SalesInvoiceID = h.SalesInvoiceID)" & vbCrLf
    s = s & "      INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "     LEFT JOIN qryInstallmentPlanDue AS d ON p.PlanID = d.PlanID" & vbCrLf
    s = s & "ORDER BY p.PlanDate DESC, p.PlanID DESC" & vbCrLf
    SaveQuery "InstallmentPlanQuery", "Ãœ«Ê· «·√ﬁ”«ÿ: «·›« Ê—… Ê«·⁄„Ì· Ê«·„”œÛ¯œ Ê«·»«ﬁÌ Ê«·„ √Œ— ÊÕ«·… ﬂ· ÃœÊ· (docs/115)", s
End Sub

Private Sub Q_InstallmentScheduleQuery()
    Dim s As String
    s = "SELECT s.InstallmentLineID, s.PlanID, h.InvoiceNumber, h.InvoiceDate, p.CustomerID, c.CustomerName, c.Mobile," & vbCrLf
    s = s & "       s.InstallmentNo, p.InstallmentCount, s.DueDate, s.Amount, s.PaidPart, s.LeftPart," & vbCrLf
    s = s & "       IIf(s.DueDate < Date(), DateDiff('d', s.DueDate, Date()), 0) AS DaysLate," & vbCrLf
    s = s & "       IIf(s.DueDate < Date(), '„ √Œ—', IIf(s.DueDate = Date(), '„” Õﬁ «·ÌÊ„', 'ﬁ«œ„')) AS StateName" & vbCrLf
    s = s & "FROM ((qryInstallmentStatus AS s INNER JOIN InstallmentPlans AS p ON s.PlanID = p.PlanID)" & vbCrLf
    s = s & "      INNER JOIN SalesInvoices AS h ON p.SalesInvoiceID = h.SalesInvoiceID)" & vbCrLf
    s = s & "     INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE s.LeftPart > 0" & vbCrLf
    s = s & "ORDER BY s.DueDate, h.InvoiceNumber, s.InstallmentNo" & vbCrLf
    SaveQuery "InstallmentScheduleQuery", "«·√ﬁ”«ÿ «·»«ﬁÌ…: «·„ √Œ—… Ê«·„” Õﬁ… «·ÌÊ„ Ê«·ﬁ«œ„…° Ê«·„”œÛ¯œ „‰ ﬂ· ﬁ”ÿ (docs/115)", s
End Sub

Private Sub Q_InstallmentLateQuery()
    Dim s As String
    s = "SELECT s.InstallmentLineID, s.PlanID, h.InvoiceNumber, h.InvoiceDate, p.CustomerID, c.CustomerName, c.Mobile," & vbCrLf
    s = s & "       s.InstallmentNo, p.InstallmentCount, s.DueDate, s.Amount, s.PaidPart, s.LeftPart," & vbCrLf
    s = s & "       IIf(s.DueDate < Date(), DateDiff('d', s.DueDate, Date()), 0) AS DaysLate," & vbCrLf
    s = s & "       IIf(s.DueDate < Date(), '„ √Œ—', IIf(s.DueDate = Date(), '„” Õﬁ «·ÌÊ„', 'ﬁ«œ„')) AS StateName" & vbCrLf
    s = s & "FROM ((qryInstallmentStatus AS s INNER JOIN InstallmentPlans AS p ON s.PlanID = p.PlanID)" & vbCrLf
    s = s & "      INNER JOIN SalesInvoices AS h ON p.SalesInvoiceID = h.SalesInvoiceID)" & vbCrLf
    s = s & "     INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE s.LeftPart > 0 AND s.DueDate < Date()" & vbCrLf
    s = s & "ORDER BY s.DueDate, h.InvoiceNumber, s.InstallmentNo" & vbCrLf
    SaveQuery "InstallmentLateQuery", "«·√ﬁ”«ÿ «·„ √Œ—…: „« ›«  «” Õﬁ«ﬁÂ Ê·„ Ìı”œÛ¯œ ﬂ·Â (docs/115)", s
End Sub

Private Sub Q_qryLoyaltyReturns()
    Dim s As String
    s = "SELECT SalesInvoiceID, Sum(TotalAmount) AS SumReturned" & vbCrLf
    s = s & "FROM SalesReturns" & vbCrLf
    s = s & "GROUP BY SalesInvoiceID" & vbCrLf
    SaveQuery "qryLoyaltyReturns", "„Ã„Ê⁄ „— Ã⁄«  ﬂ· ›« Ê—… »Ì⁄ (·‰ﬁ«ÿ «·Ê·«¡° docs/118)", s
End Sub

Private Sub Q_qryLoyaltyBalance()
    Dim s As String
    s = "SELECT CustomerID, Sum(Points) AS Balance, Sum(IIf(MoveType = 'EARN', Points, 0)) AS Earned," & vbCrLf
    s = s & "       Sum(IIf(MoveType = 'REDEEM', -Points, 0)) AS Redeemed, Sum(IIf(MoveType = 'ADJUST', Points, 0)) AS Adjusted" & vbCrLf
    s = s & "FROM LoyaltyMoves" & vbCrLf
    s = s & "GROUP BY CustomerID" & vbCrLf
    SaveQuery "qryLoyaltyBalance", "—’Ìœ ‰ﬁ«ÿ ﬂ· ⁄„Ì·: «·„ﬂ ”» Ê«·„” »œ· Ê«· ⁄œÌ·«  (docs/118)", s
End Sub

Private Sub Q_LoyaltyBalanceQuery()
    Dim s As String
    s = "SELECT b.CustomerID, c.CustomerName, c.Mobile, b.Earned, b.Redeemed, b.Adjusted, b.Balance AS Points," & vbCrLf
    s = s & "       b.Balance * CCur(Nz(st.LoyaltyPointValue, 0)) AS PointsValue" & vbCrLf
    s = s & "FROM qryLoyaltyBalance AS b INNER JOIN [@Customers] AS c ON b.CustomerID = c.CustomerID, Settings AS st" & vbCrLf
    s = s & "WHERE st.SettingID = 1" & vbCrLf
    s = s & "ORDER BY b.Balance DESC" & vbCrLf
    SaveQuery "LoyaltyBalanceQuery", "√—’œ… ‰ﬁ«ÿ «·Ê·«¡ ··⁄„·«¡ ÊﬁÌ„ Â« (docs/118)", s
End Sub

Private Sub Q_GiftCardQuery()
    Dim s As String
    s = "SELECT g.GiftCardID, g.CardCode, g.HolderName, g.CreatedAt, g.Amount, g.CustomerID," & vbCrLf
    s = s & "       IIf(c.CurrentBalance < 0, -c.CurrentBalance, 0) AS CardBalance," & vbCrLf
    s = s & "       g.Amount + IIf(c.CurrentBalance < 0, c.CurrentBalance, 0) AS SpentAmount" & vbCrLf
    s = s & "FROM GiftCards AS g INNER JOIN Customers AS c ON g.CustomerID = c.CustomerID" & vbCrLf
    s = s & "ORDER BY g.GiftCardID DESC" & vbCrLf
    SaveQuery "GiftCardQuery", "»ÿ«ﬁ«  «·Âœ«Ì«: «·ﬁÌ„… Ê«·„” ⁄„· Ê«·—’Ìœ «·»«ﬁÌ (docs/118)", s
End Sub

Private Sub Q_qrySerialSaleLines()
    Dim s As String
    s = "SELECT d.SalesInvoiceID, d.ProductID, Sum(d.Quantity * d.UnitFactor) AS Pieces" & vbCrLf
    s = s & "FROM SalesInvoiceDetails AS d INNER JOIN Products AS p ON d.ProductID = p.ProductID" & vbCrLf
    s = s & "WHERE p.HasSerial <> 0" & vbCrLf
    s = s & "GROUP BY d.SalesInvoiceID, d.ProductID" & vbCrLf
    SaveQuery "qrySerialSaleLines", "ﬁÿ⁄ ﬂ· ’‰› Ìı  »⁄ »«·—ﬁ„ «· ”·”·Ì ›Ì ﬂ· ›« Ê—… »Ì⁄ (docs/119)", s
End Sub

Private Sub Q_qrySerialSoldCount()
    Dim s As String
    s = "SELECT SalesInvoiceID, ProductID, Count(*) AS SerialCount" & vbCrLf
    s = s & "FROM ProductSerials" & vbCrLf
    s = s & "WHERE SalesInvoiceID Is Not Null" & vbCrLf
    s = s & "GROUP BY SalesInvoiceID, ProductID" & vbCrLf
    SaveQuery "qrySerialSoldCount", "⁄œœ «·√—ﬁ«„ «· ”·”·Ì… «·„—»Êÿ… »ﬂ· ’‰› ›Ì ﬂ· ›« Ê—… »Ì⁄ (docs/119)", s
End Sub

Private Sub Q_SerialsMissingQuery()
    Dim s As String
    s = "SELECT h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, c.CustomerName, p.ProductCode, p.ProductName," & vbCrLf
    s = s & "       l.Pieces, Nz(n.SerialCount, 0) AS LinkedCount, l.Pieces - Nz(n.SerialCount, 0) AS MissingCount" & vbCrLf
    s = s & "FROM (((qrySerialSaleLines AS l INNER JOIN SalesInvoices AS h ON l.SalesInvoiceID = h.SalesInvoiceID)" & vbCrLf
    s = s & "      INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "     INNER JOIN Products AS p ON l.ProductID = p.ProductID)" & vbCrLf
    s = s & "     LEFT JOIN qrySerialSoldCount AS n ON (l.SalesInvoiceID = n.SalesInvoiceID AND l.ProductID = n.ProductID)" & vbCrLf
    s = s & "WHERE l.Pieces > Nz(n.SerialCount, 0)" & vbCrLf
    s = s & "ORDER BY h.InvoiceDate DESC, h.InvoiceNumber" & vbCrLf
    SaveQuery "SerialsMissingQuery", "›Ê« Ì— »Ì⁄ ·√’‰«›  ı  »⁄ »«·—ﬁ„ «· ”·”·Ì ·„  ı—»ÿ ﬂ· ﬁÿ⁄Â« »√—ﬁ«„ (docs/119)", s
End Sub

Private Sub Q_SerialListQuery()
    Dim s As String
    s = "SELECT s.SerialID, s.SerialNo, s.ProductID, p.ProductCode, p.ProductName, s.Status," & vbCrLf
    s = s & "       IIf(s.Status = 'SOLD', '„»«⁄', '›Ì «·„Œ“Ê‰') AS StatusName, s.ReceivedDate, pi.InvoiceNumber AS PurchaseNumber," & vbCrLf
    s = s & "       h.InvoiceNumber AS SaleNumber, s.SoldDate, c.CustomerName, s.WarrantyUntil," & vbCrLf
    s = s & "       IIf(s.Status <> 'SOLD', '', IIf(s.WarrantyUntil Is Null, '»œÊ‰ ÷„«‰'," & vbCrLf
    s = s & "           IIf(s.WarrantyUntil >= Date(), 'œ«Œ· «·÷„«‰', '«‰ ÂÏ «·÷„«‰'))) AS WarrantyState, s.Notes" & vbCrLf
    s = s & "FROM (((ProductSerials AS s INNER JOIN Products AS p ON s.ProductID = p.ProductID)" & vbCrLf
    s = s & "       LEFT JOIN PurchaseInvoices AS pi ON s.PurchaseInvoiceID = pi.PurchaseInvoiceID)" & vbCrLf
    s = s & "      LEFT JOIN SalesInvoices AS h ON s.SalesInvoiceID = h.SalesInvoiceID)" & vbCrLf
    s = s & "     LEFT JOIN [@Customers] AS c ON s.CustomerID = c.CustomerID" & vbCrLf
    s = s & "ORDER BY p.ProductName, s.SerialNo" & vbCrLf
    SaveQuery "SerialListQuery", "«·√—ﬁ«„ «· ”·”·Ì…: «·Õ«·… Ê«·›« Ê—… Ê«·⁄„Ì· Ê‰Â«Ì… «·÷„«‰ (docs/119)", s
End Sub

Private Sub Q_SerialRepairQuery()
    Dim s As String
    s = "SELECT r.RepairID, r.RepairNumber, r.ReceivedDate, s.SerialNo, p.ProductName, c.CustomerName, r.Problem," & vbCrLf
    s = s & "       IIf(r.InWarranty <> 0, 'œ«Œ· «·÷„«‰', 'Œ«—Ã «·÷„«‰') AS WarrantyText, r.Status," & vbCrLf
    s = s & "       IIf(r.Status = 'OPEN', '„› ÊÕ', IIf(r.Status = 'DONE', ' „ «·≈’·«Õ', '”ı·ˆ¯„ ··⁄„Ì·')) AS StatusName," & vbCrLf
    s = s & "       r.Result, r.Cost, r.DoneDate, r.DeliveredDate, r.SerialID" & vbCrLf
    s = s & "FROM ((SerialRepairs AS r INNER JOIN ProductSerials AS s ON r.SerialID = s.SerialID)" & vbCrLf
    s = s & "      INNER JOIN Products AS p ON s.ProductID = p.ProductID)" & vbCrLf
    s = s & "     LEFT JOIN [@Customers] AS c ON s.CustomerID = c.CustomerID" & vbCrLf
    s = s & "ORDER BY r.ReceivedDate DESC, r.RepairID DESC" & vbCrLf
    SaveQuery "SerialRepairQuery", "ÿ·»«  «·’Ì«‰…: «·ﬁÿ⁄… Ê«·⁄„Ì· Ê«·÷„«‰ Ê«·Õ«·… Ê«· ﬂ·›… (docs/119)", s
End Sub

Private Sub Q_VariantStockQuery()
    Dim s As String
    s = "SELECT m.ProductID AS ModelID, m.ProductCode AS ModelCode, m.ProductName AS ModelName, p.ProductID, p.ProductCode," & vbCrLf
    s = s & "       p.ProductName, p.VariantSize, p.VariantColor, p.CurrentQuantity, p.SellingPrice, p.IsActive" & vbCrLf
    s = s & "FROM Products AS p INNER JOIN Products AS m ON p.ParentProductID = m.ProductID" & vbCrLf
    s = s & "ORDER BY m.ProductName, p.VariantSize, p.VariantColor" & vbCrLf
    SaveQuery "VariantStockQuery", "√—’œ… «·„ﬁ«”«  Ê«·√·Ê«‰ ·ﬂ· „ÊœÌ· Ê”⁄—Â« (docs/120)", s
End Sub

Private Sub Q_qryBatchBalance()
    Dim s As String
    s = "SELECT BatchID, Sum(Quantity) AS BatchQty" & vbCrLf
    s = s & "FROM BatchMoves" & vbCrLf
    s = s & "GROUP BY BatchID" & vbCrLf
    SaveQuery "qryBatchBalance", "—’Ìœ ﬂ·  ‘€Ì·… = „Ã„Ê⁄ Õ—ﬂ« Â« (docs/121)", s
End Sub

Private Sub Q_qryBatchState()
    Dim s As String
    s = "SELECT b.BatchID, b.ProductID, b.WarehouseID, b.BatchNo, b.ExpiryDate, b.ProductionDate, b.ReceivedDate," & vbCrLf
    s = s & "       b.PurchaseInvoiceID, b.Notes, Nz(bb.BatchQty, 0) AS Remaining, DateDiff('d', Date(), b.ExpiryDate) AS DaysLeft," & vbCrLf
    s = s & "       p.ExpiryAlertDays AS AlertDays" & vbCrLf
    s = s & "FROM (ProductBatches AS b INNER JOIN Products AS p ON b.ProductID = p.ProductID)" & vbCrLf
    s = s & "     LEFT JOIN qryBatchBalance AS bb ON b.BatchID = bb.BatchID" & vbCrLf
    SaveQuery "qryBatchState", "«· ‘€Ì·«  »—’ÌœÂ« Ê«·√Ì«„ «·»«ﬁÌ… Õ Ï «·«‰ Â«¡ Ê√Ì«„  ‰»ÌÂ «·’‰› (docs/121)", s
End Sub

Private Sub Q_BatchListQuery()
    Dim s As String
    s = "SELECT s.BatchID, s.ProductID, p.ProductCode, p.ProductName, s.WarehouseID, w.WarehouseName, s.BatchNo, s.ExpiryDate," & vbCrLf
    s = s & "       s.ProductionDate, s.ReceivedDate, pi.InvoiceNumber AS PurchaseNumber, s.Remaining, s.DaysLeft, s.AlertDays," & vbCrLf
    s = s & "       IIf(s.Remaining <= 0, 'EMPTY', IIf(s.DaysLeft < 0, 'EXPIRED', IIf(s.DaysLeft <= s.AlertDays, 'NEAR', 'OK')))" & vbCrLf
    s = s & "           AS ExpiryState," & vbCrLf
    s = s & "       IIf(s.Remaining <= 0, '‰›œ ', IIf(s.DaysLeft < 0, '„‰ ÂÌ…', IIf(s.DaysLeft <= s.AlertDays, 'ﬁ—» «·«‰ Â«¡', '”«—Ì…')))" & vbCrLf
    s = s & "           AS StateName, s.Notes" & vbCrLf
    s = s & "FROM ((qryBatchState AS s INNER JOIN Products AS p ON s.ProductID = p.ProductID)" & vbCrLf
    s = s & "      INNER JOIN [@Warehouses] AS w ON s.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "     LEFT JOIN PurchaseInvoices AS pi ON s.PurchaseInvoiceID = pi.PurchaseInvoiceID" & vbCrLf
    s = s & "ORDER BY p.ProductName, s.ExpiryDate, s.BatchID" & vbCrLf
    SaveQuery "BatchListQuery", "«· ‘€Ì·« : «·’‰› Ê«·„Œ“‰ Ê«·—’Ìœ Ê «—ÌŒ «·«‰ Â«¡ ÊÕ«· Â (docs/121)", s
End Sub

Private Sub Q_BatchStockQuery()
    Dim s As String
    s = "SELECT q.BatchID, q.ProductID, q.ProductCode, q.ProductName, q.WarehouseID, q.WarehouseName, q.BatchNo, q.ExpiryDate," & vbCrLf
    s = s & "       q.ReceivedDate, q.PurchaseNumber, q.Remaining, q.DaysLeft, q.ExpiryState, q.StateName" & vbCrLf
    s = s & "FROM BatchListQuery AS q" & vbCrLf
    s = s & "WHERE q.Remaining > 0" & vbCrLf
    s = s & "ORDER BY q.ProductName, q.ExpiryDate, q.BatchID" & vbCrLf
    SaveQuery "BatchStockQuery", "«· ‘€Ì·«  «· Ì ·Â« —’Ìœ° «·√ﬁ—» «‰ Â«¡ √Ê·« ·ﬂ· ’‰› (docs/121)", s
End Sub

Private Sub Q_NearExpiryQuery()
    Dim s As String
    s = "SELECT s.BatchID, s.ProductID, p.ProductCode, p.ProductName, s.WarehouseID, w.WarehouseName, s.BatchNo, s.ExpiryDate," & vbCrLf
    s = s & "       s.Remaining, s.DaysLeft, IIf(s.DaysLeft < 0, '„‰ ÂÌ…', 'ﬁ—» «·«‰ Â«¡') AS StateName," & vbCrLf
    s = s & "       s.Remaining * p.AverageCost AS StockValue" & vbCrLf
    s = s & "FROM (qryBatchState AS s INNER JOIN Products AS p ON s.ProductID = p.ProductID)" & vbCrLf
    s = s & "     INNER JOIN [@Warehouses] AS w ON s.WarehouseID = w.WarehouseID" & vbCrLf
    s = s & "WHERE s.Remaining > 0 AND s.DaysLeft <= s.AlertDays" & vbCrLf
    s = s & "ORDER BY s.ExpiryDate, p.ProductName, s.BatchNo" & vbCrLf
    SaveQuery "NearExpiryQuery", " ‘€Ì·«  »—’Ìœ «‰ Â  √Ê  ‰ ÂÌ Œ·«· √Ì«„ «· ‰»ÌÂ° «·√ﬁ—» «‰ Â«¡ √Ê·« (docs/121)", s
End Sub

Private Sub Q_qryBatchFirstReceived()
    Dim s As String
    s = "SELECT ProductID, WarehouseID, Min(ReceivedDate) AS FirstReceived" & vbCrLf
    s = s & "FROM ProductBatches" & vbCrLf
    s = s & "GROUP BY ProductID, WarehouseID" & vbCrLf
    SaveQuery "qryBatchFirstReceived", "√Ê· «” ·«„ · ‘€Ì·«  ﬂ· ’‰› ›Ì ﬂ· „Œ“‰: «·»Ì⁄ ﬁ»·Â ·« ÌƒŒ– „‰  ‘€Ì·… (docs/121)", s
End Sub

Private Sub Q_qryBatchSaleTaken()
    Dim s As String
    s = "SELECT SalesDetailID, 0 - Sum(Quantity) AS Taken" & vbCrLf
    s = s & "FROM BatchMoves" & vbCrLf
    s = s & "WHERE MoveType = 'SALE'" & vbCrLf
    s = s & "GROUP BY SalesDetailID" & vbCrLf
    SaveQuery "qryBatchSaleTaken", "„« √Œ–Â ﬂ· ”ÿ— »Ì⁄ „‰ «· ‘€Ì·«  (docs/121)", s
End Sub

Private Sub Q_qryBatchSaleLines()
    Dim s As String
    s = "SELECT d.SalesDetailID, d.SalesInvoiceID, d.ProductID, h.WarehouseID, h.InvoiceDate, d.Quantity * d.UnitFactor AS Pieces," & vbCrLf
    s = s & "       Nz(t.Taken, 0) AS TakenQty" & vbCrLf
    s = s & "FROM (((SalesInvoiceDetails AS d INNER JOIN SalesInvoices AS h ON d.SalesInvoiceID = h.SalesInvoiceID)" & vbCrLf
    s = s & "       INNER JOIN Products AS p ON d.ProductID = p.ProductID)" & vbCrLf
    s = s & "      INNER JOIN qryBatchFirstReceived AS f ON (d.ProductID = f.ProductID AND h.WarehouseID = f.WarehouseID))" & vbCrLf
    s = s & "     LEFT JOIN qryBatchSaleTaken AS t ON d.SalesDetailID = t.SalesDetailID" & vbCrLf
    s = s & "WHERE p.HasExpiry <> 0 AND h.InvoiceDate >= f.FirstReceived" & vbCrLf
    SaveQuery "qryBatchSaleLines", "√”ÿ— »Ì⁄ «·√’‰«› «·„  »⁄… »«· ‘€Ì·… „‰– √Ê· «” ·«„ ›Ì „Œ“‰ «·›« Ê—…: «·ﬁÿ⁄ Ê„« √ıŒ– (docs/121)", s
End Sub

Private Sub Q_qryBatchReturnBack()
    Dim s As String
    s = "SELECT ReturnDetailID, Sum(Quantity) AS BackQty" & vbCrLf
    s = s & "FROM BatchMoves" & vbCrLf
    s = s & "WHERE MoveType = 'RETURN'" & vbCrLf
    s = s & "GROUP BY ReturnDetailID" & vbCrLf
    SaveQuery "qryBatchReturnBack", "„« ⁄«œ ·· ‘€Ì·«  „‰ ﬂ· ”ÿ— „— Ã⁄ »Ì⁄ (docs/121)", s
End Sub

Private Sub Q_BatchMoveQuery()
    Dim s As String
    s = "SELECT m.MoveID, m.BatchID, m.MoveDate, m.MoveType," & vbCrLf
    s = s & "       IIf(m.MoveType = 'RECEIVE', '«” ·«„', IIf(m.MoveType = 'SALE', '»Ì⁄', IIf(m.MoveType = 'RETURN', '„— Ã⁄ »Ì⁄'," & vbCrLf
    s = s & "       IIf(m.MoveType = 'WRITE_OFF', '≈ ·«›', IIf(m.MoveType = 'ADJUST', ' ”ÊÌ…', '‰ﬁ·'))))) AS MoveName," & vbCrLf
    s = s & "       m.Quantity, Nz(h.InvoiceNumber, Nz(sr.ReturnNumber, sd.DocNumber)) AS DocRef, m.Notes" & vbCrLf
    s = s & "FROM ((((BatchMoves AS m LEFT JOIN SalesInvoiceDetails AS d ON m.SalesDetailID = d.SalesDetailID)" & vbCrLf
    s = s & "        LEFT JOIN SalesInvoices AS h ON d.SalesInvoiceID = h.SalesInvoiceID)" & vbCrLf
    s = s & "       LEFT JOIN SalesReturnDetails AS r ON m.ReturnDetailID = r.ReturnDetailID)" & vbCrLf
    s = s & "      LEFT JOIN SalesReturns AS sr ON r.SalesReturnID = sr.SalesReturnID)" & vbCrLf
    s = s & "     LEFT JOIN StockDocuments AS sd ON m.StockDocumentID = sd.StockDocumentID" & vbCrLf
    s = s & "ORDER BY m.MoveDate DESC, m.MoveID DESC" & vbCrLf
    SaveQuery "BatchMoveQuery", "Õ—ﬂ«  «· ‘€Ì·«  »‰Ê⁄Â« Ê„” ‰œÂ«: ›« Ê—… «·»Ì⁄ √Ê «·„— Ã⁄ √Ê ”‰œ «·≈ ·«› (docs/121)", s
End Sub

Private Sub Q_BatchesMissingQuery()
    Dim s As String
    s = "SELECT l.SalesDetailID, h.InvoiceNumber, h.InvoiceDate, p.ProductCode, p.ProductName, w.WarehouseName, l.Pieces," & vbCrLf
    s = s & "       l.TakenQty, l.Pieces - l.TakenQty AS MissingQty" & vbCrLf
    s = s & "FROM ((qryBatchSaleLines AS l INNER JOIN SalesInvoices AS h ON l.SalesInvoiceID = h.SalesInvoiceID)" & vbCrLf
    s = s & "      INNER JOIN Products AS p ON l.ProductID = p.ProductID)" & vbCrLf
    s = s & "     INNER JOIN [@Warehouses] AS w ON l.WarehouseID = w.WarehouseID" & vbCrLf
    s = s & "WHERE l.Pieces > l.TakenQty" & vbCrLf
    s = s & "ORDER BY h.InvoiceDate DESC, h.InvoiceNumber" & vbCrLf
    SaveQuery "BatchesMissingQuery", "„»Ì⁄«  √’‰«› „  »⁄… »«· ‘€Ì·… ·„  ƒŒ– ﬂ· ﬁÿ⁄Â« „‰  ‘€Ì·… ”«—Ì… (docs/121)", s
End Sub

Private Sub Q_qryLandedCostStock()
    Dim s As String
    s = "SELECT t.ReferenceID AS LandedCostID, t.WarehouseID, Round(Sum(t.Quantity * t.UnitCost), 2) AS StockValue" & vbCrLf
    s = s & "FROM InventoryTransactions AS t" & vbCrLf
    s = s & "WHERE t.ReferenceType = 'LANDED_COST'" & vbCrLf
    s = s & "GROUP BY t.ReferenceID, t.WarehouseID" & vbCrLf
    SaveQuery "qryLandedCostStock", "„« √÷«› Â  ﬂ«·Ì› «·«” Ì—«œ ·ﬁÌ„… «·„Œ“Ê‰ ›Ì ﬂ· „Œ“‰: Õ—ﬂ «  ⁄œÌ· «· ﬂ·›… (docs/122)", s
End Sub

Private Sub Q_qryLandedCostStockTotal()
    Dim s As String
    s = "SELECT LandedCostID, Sum(StockValue) AS StockTotal" & vbCrLf
    s = s & "FROM qryLandedCostStock" & vbCrLf
    s = s & "GROUP BY LandedCostID" & vbCrLf
    SaveQuery "qryLandedCostStockTotal", "„« √÷«›Â ﬂ· „” ‰œ  ﬂ«·Ì› «” Ì—«œ ·ﬁÌ„… «·„Œ“Ê‰ (docs/122)", s
End Sub

Private Sub Q_LandedCostListQuery()
    Dim s As String
    s = "SELECT l.LandedCostID, l.CostNumber, l.CostDate, l.PurchaseInvoiceID, h.InvoiceNumber AS PurchaseNumber, l.SupplierID," & vbCrLf
    s = s & "       s.SupplierName, l.SupplierInvoiceNo, l.Method, IIf(l.Method = 'QTY', '»«·ﬂ„Ì…', '»«·ﬁÌ„…') AS MethodName, l.Status," & vbCrLf
    s = s & "       IIf(l.Status = 'POSTED', '„ı—ÕÛ¯·', '„”Êœ…') AS StatusName, l.ChargesAmount, l.Tax, l.TotalAmount, l.CurrencyCode," & vbCrLf
    s = s & "       l.ExchangeRate, l.ForeignAmount, l.PostedAt, l.Notes" & vbCrLf
    s = s & "FROM (LandedCosts AS l INNER JOIN PurchaseInvoices AS h ON l.PurchaseInvoiceID = h.PurchaseInvoiceID)" & vbCrLf
    s = s & "     INNER JOIN [@Suppliers] AS s ON l.SupplierID = s.SupplierID" & vbCrLf
    s = s & "ORDER BY l.LandedCostID DESC" & vbCrLf
    SaveQuery "LandedCostListQuery", "„” ‰œ«   ﬂ«·Ì› «·«” Ì—«œ: ›« Ê—… «·‘—«¡ Ê„Ê—œ «·Œœ„… Ê«·ÿ—Ìﬁ… Ê«·Õ«·… Ê«·„»«·€ (docs/122)", s
End Sub

Private Sub Q_LandedCostChargeQuery()
    Dim s As String
    s = "SELECT c.ChargeID, c.LandedCostID, c.ChargeType," & vbCrLf
    s = s & "       IIf(c.ChargeType = 'FREIGHT', '‘Õ‰', IIf(c.ChargeType = 'CUSTOMS', 'Ã„«—ﬂ', IIf(c.ChargeType = 'CLEARANCE', ' Œ·Ì’'," & vbCrLf
    s = s & "       IIf(c.ChargeType = 'INSURANCE', ' √„Ì‰', '√Œ—Ï')))) AS ChargeTypeName, c.Description, c.ForeignAmount, c.Amount" & vbCrLf
    s = s & "FROM LandedCostCharges AS c" & vbCrLf
    s = s & "ORDER BY c.ChargeID" & vbCrLf
    SaveQuery "LandedCostChargeQuery", "»‰Êœ  ﬂ«·Ì› «·«” Ì—«œ »‰Ê⁄Â« (docs/122)", s
End Sub

Private Sub Q_LandedCostLineQuery()
    Dim s As String
    s = "SELECT x.LineID, x.LandedCostID, x.LineNumber, p.ProductCode, p.ProductName, x.Pieces, x.LineValue, x.Allocated," & vbCrLf
    s = s & "       IIf(x.Pieces > 0, Round(x.Allocated / x.Pieces, 4), 0) AS PerPiece, x.OnHandQty, x.StockPart, x.CostPart," & vbCrLf
    s = s & "       x.AvgBefore, x.AvgAfter" & vbCrLf
    s = s & "FROM LandedCostLines AS x INNER JOIN Products AS p ON x.ProductID = p.ProductID" & vbCrLf
    s = s & "ORDER BY x.LandedCostID, x.LineNumber" & vbCrLf
    SaveQuery "LandedCostLineQuery", " Ê“Ì⁄  ﬂ«·Ì› «·«” Ì—«œ ⁄·Ï √’‰«› ›« Ê—… «·‘—«¡: «·‰’Ì» Ê‰’Ì» «·ﬁÿ⁄… Ê√À—Â ⁄·Ï „ Ê”ÿ «· ﬂ·›… (docs/122)", s
End Sub

Private Sub Q_LandedCostReportQuery()
    Dim s As String
    s = "SELECT q.LandedCostID, q.CostNumber, q.CostDate, q.PurchaseNumber, q.SupplierID, q.SupplierName, q.SupplierInvoiceNo," & vbCrLf
    s = s & "       q.MethodName, q.ChargesAmount, q.Tax, q.TotalAmount, q.CurrencyCode" & vbCrLf
    s = s & "FROM LandedCostListQuery AS q" & vbCrLf
    s = s & "WHERE q.Status = 'POSTED' AND q.CostDate >= QDate('PeriodStart') AND q.CostDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY q.CostDate, q.CostNumber" & vbCrLf
    SaveQuery "LandedCostReportQuery", " ﬂ«·Ì› «·«” Ì—«œ «·„—ÕÛ¯·… Œ·«· › —… „⁄ ›« Ê—… «·‘—«¡ Ê„Ê—œ «·Œœ„… (docs/122)", s
End Sub

Private Sub Q_LandedCostItemsQuery()
    Dim s As String
    s = "SELECT l.LandedCostID, l.CostNumber, l.CostDate, l.SupplierID, h.InvoiceNumber AS PurchaseNumber, x.LineNumber, x.ProductCode," & vbCrLf
    s = s & "       x.ProductName, x.Pieces, x.Allocated, x.PerPiece, x.StockPart, x.CostPart, x.AvgBefore, x.AvgAfter" & vbCrLf
    s = s & "FROM (LandedCosts AS l INNER JOIN PurchaseInvoices AS h ON l.PurchaseInvoiceID = h.PurchaseInvoiceID)" & vbCrLf
    s = s & "     INNER JOIN LandedCostLineQuery AS x ON l.LandedCostID = x.LandedCostID" & vbCrLf
    s = s & "WHERE l.Status = 'POSTED' AND l.CostDate >= QDate('PeriodStart') AND l.CostDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY l.CostDate, l.CostNumber, x.LineNumber" & vbCrLf
    SaveQuery "LandedCostItemsQuery", "√À—  ﬂ«·Ì› «·«” Ì—«œ «·„—ÕÛ¯·… ⁄·Ï  ﬂ·›… ﬂ· ’‰› Œ·«· › —… (docs/122)", s
End Sub

Private Sub Q_ProductComponentQuery()
    Dim s As String
    s = "SELECT c.ComponentLineID, c.ProductID, p.ProductCode, p.ProductName, c.ComponentID, k.ProductCode AS ComponentCode," & vbCrLf
    s = s & "       k.ProductName AS ComponentName, u.UnitName, c.Quantity, k.AverageCost, Round(c.Quantity * k.AverageCost, 2) AS EstCost," & vbCrLf
    s = s & "       k.CurrentQuantity AS ComponentStock, c.Notes" & vbCrLf
    s = s & "FROM ((ProductComponents AS c INNER JOIN Products AS p ON c.ProductID = p.ProductID)" & vbCrLf
    s = s & "     INNER JOIN Products AS k ON c.ComponentID = k.ProductID)" & vbCrLf
    s = s & "     LEFT JOIN [@Units] AS u ON k.UnitID = u.UnitID" & vbCrLf
    s = s & "ORDER BY p.ProductName, c.ComponentLineID" & vbCrLf
    SaveQuery "ProductComponentQuery", "„ﬂÊ‰«  ﬂ· ’‰› „Ã„Û¯⁄: «·ﬂ„Ì… ·ﬁÿ⁄… Ê„ Ê”ÿ  ﬂ·›… «·„ﬂÊ¯‰ Ê ﬂ·› Â «· ﬁœÌ—Ì… Ê—’ÌœÂ (docs/123)", s
End Sub

Private Sub Q_AssemblyListQuery()
    Dim s As String
    s = "SELECT o.AssemblyID, o.AssemblyNumber, o.AssemblyDate, o.ProductID, p.ProductCode, p.ProductName, o.Quantity, o.WarehouseID," & vbCrLf
    s = s & "       w.WarehouseName, o.Status, IIf(o.Status = 'POSTED', '„ı—ÕÛ¯·', '„”Êœ…') AS StatusName, o.ComponentsCost, o.UnitCost," & vbCrLf
    s = s & "       o.PostedAt, o.Notes" & vbCrLf
    s = s & "FROM (AssemblyOrders AS o INNER JOIN Products AS p ON o.ProductID = p.ProductID)" & vbCrLf
    s = s & "     INNER JOIN [@Warehouses] AS w ON o.WarehouseID = w.WarehouseID" & vbCrLf
    s = s & "ORDER BY o.AssemblyID DESC" & vbCrLf
    SaveQuery "AssemblyListQuery", "√Ê«„— «· Ã„Ì⁄: «·’‰› Ê«·ﬂ„Ì… Ê«·„Œ“‰ Ê«·Õ«·… Ê ﬂ·›… «·„ﬂÊ‰«  Ê ﬂ·›… «·ﬁÿ⁄… (docs/123)", s
End Sub

Private Sub Q_AssemblyLineQuery()
    Dim s As String
    s = "SELECT x.LineID, x.AssemblyID, x.LineNumber, x.ComponentID, k.ProductCode AS ComponentCode, k.ProductName AS ComponentName," & vbCrLf
    s = s & "       x.QtyPer, x.Quantity, x.UnitCost, x.LineCost" & vbCrLf
    s = s & "FROM AssemblyLines AS x INNER JOIN Products AS k ON x.ComponentID = k.ProductID" & vbCrLf
    s = s & "ORDER BY x.AssemblyID, x.LineNumber" & vbCrLf
    SaveQuery "AssemblyLineQuery", "„ﬂÊ‰«  ﬂ· √„—  Ã„Ì⁄: «·ﬂ„Ì… ·ﬁÿ⁄… Ê«·ﬂ„Ì… «·„’—Ê›… Ê ﬂ·› Â« (docs/123)", s
End Sub

Private Sub Q_AssemblyReportQuery()
    Dim s As String
    s = "SELECT q.AssemblyID, q.AssemblyNumber, q.AssemblyDate, q.ProductID, q.ProductCode, q.ProductName, q.Quantity, q.WarehouseID," & vbCrLf
    s = s & "       q.WarehouseName, q.ComponentsCost, q.UnitCost" & vbCrLf
    s = s & "FROM AssemblyListQuery AS q" & vbCrLf
    s = s & "WHERE q.Status = 'POSTED' AND q.AssemblyDate >= QDate('PeriodStart') AND q.AssemblyDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY q.AssemblyDate, q.AssemblyNumber" & vbCrLf
    SaveQuery "AssemblyReportQuery", "√Ê«„— «· Ã„Ì⁄ «·„—ÕÛ¯·… Œ·«· › —…: «·’‰› Ê«·ﬂ„Ì… Ê ﬂ·›… «·„ﬂÊ‰«  Ê ﬂ·›… «·ﬁÿ⁄… (docs/123)", s
End Sub

Private Sub Q_qryEmployeeDocState()
    Dim s As String
    s = "SELECT d.DocumentID, d.EmployeeID, d.DocType," & vbCrLf
    s = s & "       IIf(d.DocType = 'IQAMA', '≈ﬁ«„…', IIf(d.DocType = 'NATIONAL_ID', 'ÂÊÌ… Êÿ‰Ì…', IIf(d.DocType = 'PASSPORT', 'ÃÊ«“ ”›—'," & vbCrLf
    s = s & "       IIf(d.DocType = 'WORK_PERMIT', '—Œ’… ⁄„·', IIf(d.DocType = 'HEALTH_CARD', '‘Â«œ… ’ÕÌ…'," & vbCrLf
    s = s & "       IIf(d.DocType = 'DRIVING', '—Œ’… ﬁÌ«œ…', 'ÊÀÌﬁ… √Œ—Ï')))))) AS DocTypeName," & vbCrLf
    s = s & "       d.DocNumber, d.IssueDate, d.ExpiryDate, d.IssuePlace, d.Notes, DateDiff('d', Date(), d.ExpiryDate) AS DaysLeft," & vbCrLf
    s = s & "       IIf(d.ExpiryDate Is Null, 'NONE', IIf(DateDiff('d', Date(), d.ExpiryDate) < 0, 'EXPIRED'," & vbCrLf
    s = s & "           IIf(DateDiff('d', Date(), d.ExpiryDate) <= st.HrAlertDays, 'NEAR', 'OK'))) AS ExpiryState," & vbCrLf
    s = s & "       IIf(d.ExpiryDate Is Null, '»·« «‰ Â«¡', IIf(DateDiff('d', Date(), d.ExpiryDate) < 0, '„‰ ÂÌ…'," & vbCrLf
    s = s & "           IIf(DateDiff('d', Date(), d.ExpiryDate) <= st.HrAlertDays, 'ﬁ—» «·«‰ Â«¡', '”«—Ì…'))) AS StateName" & vbCrLf
    s = s & "FROM EmployeeDocuments AS d, Settings AS st" & vbCrLf
    s = s & "WHERE st.SettingID = 1" & vbCrLf
    SaveQuery "qryEmployeeDocState", "ÊÀ«∆ﬁ «·„ÊŸ›Ì‰ »‰Ê⁄Â« Ê«·√Ì«„ «·»«ﬁÌ… Õ Ï «·«‰ Â«¡ ÊÕ«· Â« »√Ì«„ «· ‰»ÌÂ ›Ì «·≈⁄œ«œ«  (docs/124)", s
End Sub

Private Sub Q_EmployeeDocQuery()
    Dim s As String
    s = "SELECT s.DocumentID, s.EmployeeID, e.EmployeeName, e.IsActive, s.DocType, s.DocTypeName, s.DocNumber, s.IssueDate," & vbCrLf
    s = s & "       s.ExpiryDate, s.IssuePlace, s.DaysLeft, s.ExpiryState, s.StateName, s.Notes" & vbCrLf
    s = s & "FROM qryEmployeeDocState AS s INNER JOIN Employees AS e ON s.EmployeeID = e.EmployeeID" & vbCrLf
    s = s & "ORDER BY e.EmployeeName, s.ExpiryDate" & vbCrLf
    SaveQuery "EmployeeDocQuery", "ÊÀ«∆ﬁ «·„ÊŸ›Ì‰: «·„ÊŸ› Ê«·‰Ê⁄ Ê«·—ﬁ„ Ê«·≈’œ«— Ê«·«‰ Â«¡ ÊÕ«· Â« (docs/124)", s
End Sub

Private Sub Q_ContractListQuery()
    Dim s As String
    s = "SELECT c.ContractID, c.ContractNumber, c.EmployeeID, e.EmployeeName, e.IsActive, c.ContractType," & vbCrLf
    s = s & "       IIf(c.ContractType = 'FIXED', '„Õœœ «·„œ…', '€Ì— „Õœœ «·„œ…') AS ContractTypeName, c.StartDate, c.EndDate," & vbCrLf
    s = s & "       c.ProbationDays, DateAdd('d', c.ProbationDays, c.StartDate) AS ProbationEnd, c.JobTitle, c.BasicSalary," & vbCrLf
    s = s & "       c.HousingAllowance, c.TransportAllowance, c.OtherAllowance," & vbCrLf
    s = s & "       c.BasicSalary + c.HousingAllowance + c.TransportAllowance + c.OtherAllowance AS TotalSalary, c.Status," & vbCrLf
    s = s & "       IIf(c.Status = 'ACTIVE', '”«—Ì', IIf(c.Status = 'ENDED', '„‰ ÂÚ', '„”Êœ…')) AS StatusName," & vbCrLf
    s = s & "       DateDiff('d', Date(), c.EndDate) AS DaysLeft, c.ActivatedAt, c.EndedOn, c.EndReason, c.Notes" & vbCrLf
    s = s & "FROM EmployeeContracts AS c INNER JOIN Employees AS e ON c.EmployeeID = e.EmployeeID" & vbCrLf
    s = s & "ORDER BY c.ContractID DESC" & vbCrLf
    SaveQuery "ContractListQuery", "⁄ﬁÊœ «·„ÊŸ›Ì‰: «·‰Ê⁄ Ê«·„œ… Ê› —… «· Ã—»… Ê«·—« » Ê«·Õ«·… Ê«·√Ì«„ «·»«ﬁÌ… (docs/124)", s
End Sub

Private Sub Q_HrExpiringQuery()
    Dim s As String
    s = "SELECT d.EmployeeID, e.EmployeeName, 'DOC' AS ItemKind, 'ÊÀÌﬁ…' AS KindName, d.DocTypeName AS ItemName," & vbCrLf
    s = s & "       d.DocNumber AS ItemNumber, d.ExpiryDate AS DueDate, d.DaysLeft," & vbCrLf
    s = s & "       IIf(d.DaysLeft < 0, '„‰ ÂÌ…', 'ﬁ—» «·«‰ Â«¡') AS DueState" & vbCrLf
    s = s & "FROM qryEmployeeDocState AS d INNER JOIN Employees AS e ON d.EmployeeID = e.EmployeeID" & vbCrLf
    s = s & "WHERE e.IsActive <> 0 AND d.ExpiryState In ('EXPIRED', 'NEAR')" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT c.EmployeeID, c.EmployeeName, 'CONTRACT', '⁄ﬁœ', c.ContractTypeName, c.ContractNumber, c.EndDate, c.DaysLeft," & vbCrLf
    s = s & "       IIf(c.DaysLeft < 0, '„‰ ÂÌ…', 'ﬁ—» «·«‰ Â«¡')" & vbCrLf
    s = s & "FROM ContractListQuery AS c, Settings AS st" & vbCrLf
    s = s & "WHERE st.SettingID = 1 AND c.IsActive <> 0 AND c.Status = 'ACTIVE' AND c.EndDate Is Not Null AND c.DaysLeft <= st.HrAlertDays" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT c.EmployeeID, c.EmployeeName, 'PROBATION', '‰Â«Ì… › —… «· Ã—»…', c.ContractTypeName, c.ContractNumber, c.ProbationEnd," & vbCrLf
    s = s & "       DateDiff('d', Date(), c.ProbationEnd), 'ﬁ—» «·«‰ Â«¡'" & vbCrLf
    s = s & "FROM ContractListQuery AS c, Settings AS st" & vbCrLf
    s = s & "WHERE st.SettingID = 1 AND c.IsActive <> 0 AND c.Status = 'ACTIVE' AND c.ProbationDays > 0" & vbCrLf
    s = s & "  AND DateDiff('d', Date(), c.ProbationEnd) >= 0 AND DateDiff('d', Date(), c.ProbationEnd) <= st.HrAlertDays" & vbCrLf
    s = s & "ORDER BY DueDate, EmployeeName" & vbCrLf
    SaveQuery "HrExpiringQuery", "«·ÊÀ«∆ﬁ Ê«·⁄ﬁÊœ «·„‰ ÂÌ… √Ê «· Ì  ‰ ÂÌ Œ·«· √Ì«„ «· ‰»ÌÂ° Ê‰Â«Ì… › —… «· Ã—»…° ··„ÊŸ›Ì‰ «·‰‘ÿÌ‰ (docs/124)", s
End Sub

Private Sub Q_AttendanceListQuery()
    Dim s As String
    s = "SELECT a.AttendanceID, a.EmployeeID, e.EmployeeName, a.WorkDate, a.Status," & vbCrLf
    s = s & "       IIf(a.Status = 'PRESENT', 'Õ«÷—', IIf(a.Status = 'ABSENT', '€«∆»', '≈Ã«“…')) AS StatusName, a.CheckIn, a.CheckOut," & vbCrLf
    s = s & "       a.WorkedMinutes, a.LateMinutes, a.EarlyMinutes, a.OvertimeMinutes, a.Source," & vbCrLf
    s = s & "       IIf(a.Source = 'SELF', '«·„ÊŸ›', '«·„Ê«—œ «·»‘—Ì…') AS SourceName, a.Notes" & vbCrLf
    s = s & "FROM Attendance AS a INNER JOIN Employees AS e ON a.EmployeeID = e.EmployeeID" & vbCrLf
    s = s & "ORDER BY a.WorkDate DESC, e.EmployeeName" & vbCrLf
    SaveQuery "AttendanceListQuery", "«·Õ÷Ê— Ê«·«‰’—«›: ÌÊ„ ﬂ· „ÊŸ› ÊÕ«· Â ÊÊﬁ «Â Êœﬁ«∆ﬁ «·⁄„· Ê«· √ŒÌ— Ê«·«‰’—«› «·„»ﬂ— Ê«·≈÷«›Ì (docs/124)", s
End Sub

Private Sub Q_AttendanceSummaryQuery()
    Dim s As String
    s = "SELECT a.EmployeeID, e.EmployeeName, Sum(IIf(a.Status = 'PRESENT', 1, 0)) AS DaysPresent," & vbCrLf
    s = s & "       Sum(IIf(a.Status = 'ABSENT', 1, 0)) AS DaysAbsent, Sum(IIf(a.Status = 'LEAVE', 1, 0)) AS DaysLeave," & vbCrLf
    s = s & "       Sum(a.LateMinutes) AS TotalLate, Sum(a.EarlyMinutes) AS TotalEarly, Sum(a.OvertimeMinutes) AS TotalOvertime," & vbCrLf
    s = s & "       Round(Sum(a.WorkedMinutes) / 60, 2) AS WorkedHours" & vbCrLf
    s = s & "FROM Attendance AS a INNER JOIN Employees AS e ON a.EmployeeID = e.EmployeeID" & vbCrLf
    s = s & "WHERE a.WorkDate >= QDate('PeriodStart') AND a.WorkDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "GROUP BY a.EmployeeID, e.EmployeeName" & vbCrLf
    s = s & "ORDER BY e.EmployeeName" & vbCrLf
    SaveQuery "AttendanceSummaryQuery", "„·Œ’ «·Õ÷Ê— ·ﬂ· „ÊŸ› Œ·«· › —…: √Ì«„ «·Õ÷Ê— Ê«·€Ì«» Ê«·≈Ã«“… Êœﬁ«∆ﬁ «· √ŒÌ— Ê«·≈÷«›Ì Ê”«⁄«  «·⁄„· (docs/124)", s
End Sub

Private Sub Q_ApprovalRuleQuery()
    Dim s As String
    s = "SELECT a.RuleID, a.DocType," & vbCrLf
    s = s & "       IIf(a.DocType = 'PURCHASE_ORDER', '√„— ‘—«¡', IIf(a.DocType = 'DISCOUNT', 'Œ’„', '„’—Ê›')) AS DocTypeName," & vbCrLf
    s = s & "       a.LevelNo, a.MinAmount, a.RoleID, ro.RoleName, a.IsActive, a.Notes" & vbCrLf
    s = s & "FROM ApprovalRules AS a INNER JOIN [@Roles] AS ro ON a.RoleID = ro.RoleID" & vbCrLf
    s = s & "ORDER BY a.DocType, a.LevelNo" & vbCrLf
    SaveQuery "ApprovalRuleQuery", "„” ÊÌ«  «·«⁄ „«œ: «·‰Ê⁄ Ê«·„” ÊÏ ÊÕœ «·„»·€ ÊœÊ— «·„⁄ „ˆœ (docs/125)", s
End Sub

Private Sub Q_ApprovalListQuery()
    Dim s As String
    s = "SELECT r.RequestID, r.RequestNumber, r.DocType," & vbCrLf
    s = s & "       IIf(r.DocType = 'PURCHASE_ORDER', '√„— ‘—«¡', IIf(r.DocType = 'DISCOUNT', 'Œ’„', '„’—Ê›')) AS DocTypeName," & vbCrLf
    s = s & "       r.DocID, r.DocNumber, r.Amount, r.DiscountPercent, r.CustomerID, r.ExpenseTypeID, r.Description, r.Status," & vbCrLf
    s = s & "       IIf(r.Status = 'PENDING', '„⁄·¯ﬁ', IIf(r.Status = 'APPROVED', '„⁄ „œ', IIf(r.Status = 'REJECTED', '„—›Ê÷'," & vbCrLf
    s = s & "           IIf(r.Status = 'CANCELLED', '„·€Ï', '„” ⁄„·')))) AS StatusName," & vbCrLf
    s = s & "       r.CurrentLevel, r.LevelCount, r.RequestedBy, e.EmployeeName AS RequesterName, r.RequestedAt, r.DecidedAt," & vbCrLf
    s = s & "       r.UsedDocNumber, r.UsedAt, s.RoleID AS WaitingRoleID, ro.RoleName AS WaitingRoleName" & vbCrLf
    s = s & "FROM ((ApprovalRequests AS r INNER JOIN Employees AS e ON r.RequestedBy = e.EmployeeID)" & vbCrLf
    s = s & "     LEFT JOIN ApprovalSteps AS s ON (r.RequestID = s.RequestID AND r.CurrentLevel = s.LevelNo))" & vbCrLf
    s = s & "     LEFT JOIN [@Roles] AS ro ON s.RoleID = ro.RoleID" & vbCrLf
    s = s & "ORDER BY r.RequestID DESC" & vbCrLf
    SaveQuery "ApprovalListQuery", "ÿ·»«  «·«⁄ „«œ: «·‰Ê⁄ Ê«·„” ‰œ Ê«·„»·€ Ê’«Õ» «·ÿ·» Ê«·Õ«·… Ê«·œÊ— «·–Ì Ì‰ Ÿ— ﬁ—«—Â (docs/125)", s
End Sub

Private Sub Q_ApprovalStepQuery()
    Dim s As String
    s = "SELECT s.StepID, s.RequestID, s.LevelNo, s.RoleID, ro.RoleName, s.Decision," & vbCrLf
    s = s & "       IIf(s.Decision = 'APPROVED', '„⁄ „œ', IIf(s.Decision = 'REJECTED', '„—›Ê÷', '„⁄·¯ﬁ')) AS DecisionName," & vbCrLf
    s = s & "       s.DecidedBy, e.EmployeeName AS DeciderName, s.DecidedAt, s.Comment" & vbCrLf
    s = s & "FROM (ApprovalSteps AS s INNER JOIN [@Roles] AS ro ON s.RoleID = ro.RoleID)" & vbCrLf
    s = s & "     LEFT JOIN Employees AS e ON s.DecidedBy = e.EmployeeID" & vbCrLf
    s = s & "ORDER BY s.RequestID, s.LevelNo" & vbCrLf
    SaveQuery "ApprovalStepQuery", "„” ÊÌ«  ﬂ· ÿ·» «⁄ „«œ: «·œÊ— Ê«·ﬁ—«— Ê„‰ ﬁ——Â Ê„ Ï Ê«· ⁄·Ìﬁ (docs/125)", s
End Sub

Private Sub Q_ApprovalReportQuery()
    Dim s As String
    s = "SELECT q.RequestID, q.RequestNumber, q.DocType, q.DocTypeName, q.DocNumber, q.Amount, q.DiscountPercent, q.Description," & vbCrLf
    s = s & "       q.Status, q.StatusName, q.RequesterName, q.RequestedAt, q.DecidedAt, q.WaitingRoleName, q.UsedDocNumber" & vbCrLf
    s = s & "FROM ApprovalListQuery AS q" & vbCrLf
    s = s & "WHERE q.RequestedAt >= QDate('PeriodStart') AND q.RequestedAt < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY q.RequestedAt, q.RequestNumber" & vbCrLf
    SaveQuery "ApprovalReportQuery", "ÿ·»«  «·«⁄ „«œ Œ·«· › —…: «·‰Ê⁄ Ê«·„” ‰œ Ê«·„»·€ Ê’«Õ» «·ÿ·» Ê«·Õ«·… Ê√Ì‰ «” ı⁄„· (docs/125)", s
End Sub

Private Sub Q_AttachmentListQuery()
    Dim s As String
    s = "SELECT a.AttachmentID, a.DocType, IIf(a.DocType = 'PURCHASE', '›« Ê—… ‘—«¡', IIf(a.DocType = 'SALE', '›« Ê—… »Ì⁄', IIf(a.DocType = 'PURCHASE_ORDER', '√„— ‘—«¡', IIf(a.DocType = 'EXPENSE', '„’—Ê›', IIf(a.DocType = 'CASH_VOUCHER', '”‰œ ‰ﬁœÌ…', IIf(a.DocType = 'CHEQUE', '‘Ìﬂ', IIf(a.DocType = 'MANUAL_ENTRY', 'ﬁÌœ ÌœÊÌ', IIf(a.DocType = 'ASSET', '√’· À«» ', IIf(a.DocType = 'CONTRACT', '⁄ﬁœ „ÊŸ›', IIf(a.DocType = 'EMPLOYEE', '„ÊŸ›', IIf(a.DocType = 'CUSTOMER', '⁄„Ì·', '„Ê—œ'))))))))))) AS DocTypeName, a.DocID," & vbCrLf
    s = s & "       IIf(a.DocType = 'CUSTOMER', c.CustomerName, IIf(a.DocType = 'SUPPLIER', s.SupplierName," & vbCrLf
    s = s & "           IIf(a.DocType = 'EMPLOYEE', w.EmployeeName, a.DocNumber))) AS DocLabel," & vbCrLf
    s = s & "       a.FileName, a.FileExt, a.FileSize, CCur(a.FileSize) / 1024 AS SizeKB, a.Description, a.CreatedBy, e.EmployeeName AS CreatorName," & vbCrLf
    s = s & "       a.CreatedAt" & vbCrLf
    s = s & "FROM (((Attachments AS a INNER JOIN Employees AS e ON a.CreatedBy = e.EmployeeID)" & vbCrLf
    s = s & "     LEFT JOIN [@Customers] AS c ON a.DocID = c.CustomerID)" & vbCrLf
    s = s & "     LEFT JOIN [@Suppliers] AS s ON a.DocID = s.SupplierID)" & vbCrLf
    s = s & "     LEFT JOIN Employees AS w ON a.DocID = w.EmployeeID" & vbCrLf
    s = s & "ORDER BY a.AttachmentID DESC" & vbCrLf
    SaveQuery "AttachmentListQuery", "«·„—›ﬁ« : ‰Ê⁄ «·„” ‰œ Ê—ﬁ„Â √Ê «”„ ’«Õ»Â° Ê«”„ «·„·› ÊÕÃ„Â ÊÊ’›Â Ê„‰ √÷«›Â Ê„ Ï° »·« „Õ ÊÏ «·„·› (docs/126)", s
End Sub

Private Sub Q_AttachmentReportQuery()
    Dim s As String
    s = "SELECT q.AttachmentID, q.DocType, q.DocTypeName, q.DocLabel, q.FileName, q.FileExt, q.SizeKB, q.Description, q.CreatorName," & vbCrLf
    s = s & "       q.CreatedAt" & vbCrLf
    s = s & "FROM AttachmentListQuery AS q" & vbCrLf
    s = s & "WHERE q.CreatedAt >= QDate('PeriodStart') AND q.CreatedAt < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY q.CreatedAt, q.AttachmentID" & vbCrLf
    SaveQuery "AttachmentReportQuery", "«·„—›ﬁ«  «·„÷«›… Œ·«· › —…: ‰Ê⁄ «·„” ‰œ Ê—ﬁ„Â Ê«”„ «·„·› ÊÕÃ„Â Ê„‰ √÷«›Â Ê„ Ï (docs/126)", s
End Sub

Private Sub Q_MessageListQuery()
    Dim s As String
    s = "SELECT m.MessageID, m.MessageKind, IIf(m.MessageKind = 'INVOICE', '›« Ê—… »Ì⁄', IIf(m.MessageKind = 'REMINDER', ' –ﬂÌ— »«·”œ«œ', IIf(m.MessageKind = 'ORDER_READY', 'Ã«Â“Ì… «·ÿ·»Ì…', '—”«·… Õ—…'))) AS KindName, m.Channel," & vbCrLf
    s = s & "       IIf(m.Channel = 'SMS', '—”«·… ‰’Ì…', 'Ê« ”«»') AS ChannelName, m.CustomerID, c.CustomerName, m.DocID, m.DocNumber, m.Phone," & vbCrLf
    s = s & "       m.MessageText, m.Status, IIf(m.Status = 'PENDING', '»«‰ Ÿ«— «·≈—”«·', IIf(m.Status = 'SENT', '√ı—”· ', IIf(m.Status = 'FAILED', '›‘· «·≈—”«·', '„·€«…'))) AS StatusName, m.Attempts, m.LastError," & vbCrLf
    s = s & "       m.CreatedBy, e.EmployeeName AS CreatorName, m.CreatedAt, m.SentAt" & vbCrLf
    s = s & "FROM (Messages AS m INNER JOIN [@Customers] AS c ON m.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "     INNER JOIN Employees AS e ON m.CreatedBy = e.EmployeeID" & vbCrLf
    s = s & "ORDER BY m.MessageID DESC" & vbCrLf
    SaveQuery "MessageListQuery", "—”«∆· «·⁄„·«¡: «·‰Ê⁄ Ê«·ﬁ‰«… Ê«·⁄„Ì· Ê«·ÃÊ«· Ê«·„” ‰œ Ê«·‰’ Ê«·Õ«·… Ê„‰ √÷«›Â« Ê√—”·Â« (docs/127)", s
End Sub

Private Sub Q_MessageReportQuery()
    Dim s As String
    s = "SELECT q.MessageID, q.KindName, q.ChannelName, q.CustomerName, q.Phone, q.DocNumber, q.StatusName, q.Attempts, q.CreatorName," & vbCrLf
    s = s & "       q.CreatedAt, q.SentAt" & vbCrLf
    s = s & "FROM MessageListQuery AS q" & vbCrLf
    s = s & "WHERE q.CreatedAt >= QDate('PeriodStart') AND q.CreatedAt < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY q.CreatedAt, q.MessageID" & vbCrLf
    SaveQuery "MessageReportQuery", "—”«∆· «·⁄„·«¡ «·„÷«›… Œ·«· › —…: «·‰Ê⁄ Ê«·ﬁ‰«… Ê«·⁄„Ì· Ê«·ÃÊ«· Ê«·„” ‰œ Ê«·Õ«·… ÊÊﬁ  «·≈—”«· (docs/127)", s
End Sub

Private Sub Q_ExpensesQuery()
    Dim s As String
    s = "SELECT e.ExpenseID, e.ExpenseNumber, e.ExpenseDate, t.ExpenseTypeName, e.Amount, e.Tax," & vbCrLf
    s = s & "       e.TotalAmount, pm.MethodName, e.Description, em.EmployeeName, e.ExpenseTypeID" & vbCrLf
    s = s & "FROM ((Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID)" & vbCrLf
    s = s & "      INNER JOIN Employees AS em ON e.EmployeeID = em.EmployeeID)" & vbCrLf
    s = s & "     LEFT JOIN [@PaymentMethods] AS pm ON e.PaymentMethodID = pm.PaymentMethodID" & vbCrLf
    s = s & "WHERE e.ExpenseDate >= QDate('PeriodStart') AND e.ExpenseDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY e.ExpenseDate" & vbCrLf
    SaveQuery "ExpensesQuery", "«·„’—Ê›«  Œ·«· › —…", s
End Sub

Private Sub Q_ExpensesByTypeQuery()
    Dim s As String
    s = "SELECT t.ExpenseTypeName, Count(*) AS ExpenseCount, Sum(e.Amount) AS AmountExVAT," & vbCrLf
    s = s & "       Sum(e.Tax) AS InputVAT, Sum(e.TotalAmount) AS AmountTotal" & vbCrLf
    s = s & "FROM Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID" & vbCrLf
    s = s & "WHERE e.ExpenseDate >= QDate('PeriodStart') AND e.ExpenseDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "GROUP BY t.ExpenseTypeName" & vbCrLf
    s = s & "ORDER BY Sum(e.TotalAmount) DESC" & vbCrLf
    SaveQuery "ExpensesByTypeQuery", "«·„’—Ê›«  „Ã„¯⁄… Õ”» «·‰Ê⁄ Œ·«· › —…", s
End Sub

Private Sub Q_qryProfitSales()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(LineNet), 0)) AS PeriodNetSales, CCur(Nz(Sum(LineCost), 0)) AS PeriodCost" & vbCrLf
    s = s & "FROM qrySalesLinesInPeriod" & vbCrLf
    SaveQuery "qryProfitSales", "’«›Ì «·„»Ì⁄«  Ê ﬂ·› Â« Œ·«· «·› —…", s
End Sub

Private Sub Q_qryProfitAdjustments()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(t.Quantity * t.UnitCost), 0)) AS PeriodAdjustments" & vbCrLf
    s = s & "FROM InventoryTransactions AS t INNER JOIN TransactionTypes AS tt" & vbCrLf
    s = s & "     ON t.TransactionTypeID = tt.TransactionTypeID" & vbCrLf
    s = s & "WHERE tt.TypeCode IN ('STOCK_IN', 'STOCK_OUT', 'ADJUSTMENT') AND t.TransactionDate >= QDate('PeriodStart') AND t.TransactionDate < QDate('PeriodEnd')" & vbCrLf
    SaveQuery "qryProfitAdjustments", "ﬁÌ„… ›—Êﬁ«  «·„Œ“Ê‰ (Ã—œ° ≈÷«›…° Œ’„) Œ·«· «·› —…", s
End Sub

Private Sub Q_qryProfitExpenses()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(Amount), 0)) AS PeriodExpenses" & vbCrLf
    s = s & "FROM Expenses" & vbCrLf
    s = s & "WHERE ExpenseDate >= QDate('PeriodStart') AND ExpenseDate < QDate('PeriodEnd')" & vbCrLf
    SaveQuery "qryProfitExpenses", "«·„’—Ê›«  (»œÊ‰ ÷—Ì»…) Œ·«· «·› —…", s
End Sub

Private Sub Q_ProfitQuery()
    Dim s As String
    s = "SELECT QDate('PeriodStart') AS PeriodFrom, DateAdd('d', -1, QDate('PeriodEnd')) AS PeriodTo," & vbCrLf
    s = s & "       s.PeriodNetSales AS NetSales, s.PeriodCost AS CostOfSales," & vbCrLf
    s = s & "       s.PeriodNetSales - s.PeriodCost AS GrossProfit," & vbCrLf
    s = s & "       a.PeriodAdjustments AS InventoryAdjustments, x.PeriodExpenses AS TotalExpenses," & vbCrLf
    s = s & "       s.PeriodNetSales - s.PeriodCost + a.PeriodAdjustments - x.PeriodExpenses AS NetProfit" & vbCrLf
    s = s & "FROM qryProfitSales AS s, qryProfitAdjustments AS a, qryProfitExpenses AS x" & vbCrLf
    SaveQuery "ProfitQuery", "«·√—»«Õ: ’«›Ì «·„»Ì⁄«  - «· ﬂ·›… = „Ã„· «·—»Õ∫ À„ ± ›—Êﬁ«  «·„Œ“Ê‰ - «·„’—Ê›«  = ’«›Ì «·—»Õ", s
End Sub

Private Sub Q_qryVatOutput()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(LineNet), 0)) AS TaxableSales, CCur(Nz(Sum(LineVAT), 0)) AS OutputVAT" & vbCrLf
    s = s & "FROM qrySalesLinesInPeriod" & vbCrLf
    SaveQuery "qryVatOutput", "÷—Ì»… «·„Œ—Ã«  («·„»Ì⁄«  ‰«ﬁ’ «·„— Ã⁄« )", s
End Sub

Private Sub Q_qryVatInputPurchases()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(NetAmount), 0)) AS TaxablePurchases, CCur(Nz(Sum(VATAmount), 0)) AS PurchaseVAT" & vbCrLf
    s = s & "FROM qryPurchaseDocuments" & vbCrLf
    s = s & "WHERE DocDate >= QDate('PeriodStart') AND DocDate < QDate('PeriodEnd')" & vbCrLf
    SaveQuery "qryVatInputPurchases", "÷—Ì»… «·„œŒ·«  „‰ «·„‘ —Ì«  (‰«ﬁ’ «·„— Ã⁄« )", s
End Sub

Private Sub Q_qryVatInputExpenses()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(Tax), 0)) AS ExpenseVAT" & vbCrLf
    s = s & "FROM Expenses" & vbCrLf
    s = s & "WHERE ExpenseDate >= QDate('PeriodStart') AND ExpenseDate < QDate('PeriodEnd')" & vbCrLf
    SaveQuery "qryVatInputExpenses", "÷—Ì»… «·„œŒ·«  „‰ «·„’—Ê›« ", s
End Sub

Private Sub Q_VatSummaryQuery()
    Dim s As String
    s = "SELECT QDate('PeriodStart') AS PeriodFrom, DateAdd('d', -1, QDate('PeriodEnd')) AS PeriodTo," & vbCrLf
    s = s & "       o.TaxableSales, o.OutputVAT, p.TaxablePurchases, p.PurchaseVAT, e.ExpenseVAT," & vbCrLf
    s = s & "       p.PurchaseVAT + e.ExpenseVAT AS InputVAT," & vbCrLf
    s = s & "       o.OutputVAT - p.PurchaseVAT - e.ExpenseVAT AS NetVATDue" & vbCrLf
    s = s & "FROM qryVatOutput AS o, qryVatInputPurchases AS p, qryVatInputExpenses AS e" & vbCrLf
    SaveQuery "VatSummaryQuery", "„·Œ’ ÷—Ì»… «·ﬁÌ„… «·„÷«›… ··› —… (··≈ﬁ—«— «·÷—Ì»Ì)", s
End Sub

Private Sub Q_qryVatReturnLines()
    Dim s As String
    s = "SELECT 'S' AS Side, d.VATCategory AS Category, h.InvoiceDate AS DocDate, d.NetAmount AS Amount," & vbCrLf
    s = s & "       CCur(0) AS Adjust, d.Tax AS VAT" & vbCrLf
    s = s & "FROM SalesInvoices AS h INNER JOIN SalesInvoiceDetails AS d ON h.SalesInvoiceID = d.SalesInvoiceID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'S', d.VATCategory, r.ReturnDate, CCur(0), -d.NetAmount, -d.Tax" & vbCrLf
    s = s & "FROM SalesReturns AS r INNER JOIN SalesReturnDetails AS d ON r.SalesReturnID = d.SalesReturnID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'P', IIf(d.VATRate > 0, 'S', 'Z'), h.InvoiceDate, d.NetAmount, CCur(0), d.Tax" & vbCrLf
    s = s & "FROM PurchaseInvoices AS h INNER JOIN PurchaseInvoiceDetails AS d ON h.PurchaseInvoiceID = d.PurchaseInvoiceID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'P', IIf(d.VATRate > 0, 'S', 'Z'), r.ReturnDate, CCur(0), -d.NetAmount, -d.Tax" & vbCrLf
    s = s & "FROM PurchaseReturns AS r INNER JOIN PurchaseReturnDetails AS d ON r.PurchaseReturnID = d.PurchaseReturnID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'P', 'S', e.ExpenseDate, e.Amount, CCur(0), e.Tax" & vbCrLf
    s = s & "FROM Expenses AS e" & vbCrLf
    s = s & "WHERE e.Tax <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'P', 'S', a.PurchaseDate, a.Cost, CCur(0), a.InputVAT" & vbCrLf
    s = s & "FROM FixedAssets AS a" & vbCrLf
    s = s & "WHERE a.InputVAT <> 0 AND a.SourceType <> 'OPENING'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'S', 'S', a.DisposalDate, a.DisposalProceeds, CCur(0), a.DisposalVAT" & vbCrLf
    s = s & "FROM FixedAssets AS a" & vbCrLf
    s = s & "WHERE a.Status = 'DISPOSED' AND a.DisposalVAT <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'P', 'S', l.CostDate, l.ChargesAmount, CCur(0), l.Tax" & vbCrLf
    s = s & "FROM LandedCosts AS l" & vbCrLf
    s = s & "WHERE l.Status = 'POSTED' AND l.Tax <> 0" & vbCrLf
    SaveQuery "qryVatReturnLines", "√”ÿ— «·≈ﬁ—«— «·÷—Ì»Ì: «·„»Ì⁄«  Ê«·„‘ —Ì«  Ê«·„’—Ê›«  »›∆ Â« «·÷—Ì»Ì…", s
End Sub

Private Sub Q_qryVatReturnTotals()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'S', Amount, 0)), 0)) AS SalesStdAmount," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'S', Adjust, 0)), 0)) AS SalesStdAdjust," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'S', VAT, 0)), 0)) AS SalesStdVAT," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'Z', Amount, 0)), 0)) AS SalesZeroAmount," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'Z', Adjust, 0)), 0)) AS SalesZeroAdjust," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'E', Amount, 0)), 0)) AS SalesExemptAmount," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'E', Adjust, 0)), 0)) AS SalesExemptAdjust," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'P' AND Category = 'S', Amount, 0)), 0)) AS PurchStdAmount," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'P' AND Category = 'S', Adjust, 0)), 0)) AS PurchStdAdjust," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'P' AND Category = 'S', VAT, 0)), 0)) AS PurchStdVAT," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'P' AND Category = 'Z', Amount, 0)), 0)) AS PurchZeroAmount," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(Side = 'P' AND Category = 'Z', Adjust, 0)), 0)) AS PurchZeroAdjust" & vbCrLf
    s = s & "FROM qryVatReturnLines" & vbCrLf
    s = s & "WHERE DocDate >= QDate('PeriodStart') AND DocDate < QDate('PeriodEnd')" & vbCrLf
    SaveQuery "qryVatReturnTotals", "Œ«‰«  «·≈ﬁ—«— «·÷—Ì»Ì ··› —… „Õ”Ê»… „‰ «·„” ‰œ«  (’› Ê«Õœ)", s
End Sub

Private Sub Q_qryVatReturnHead()
    Dim s As String
    s = "SELECT * FROM VatReturns" & vbCrLf
    s = s & "WHERE VatReturnID = QLong('VatReturnID')" & vbCrLf
    SaveQuery "qryVatReturnHead", "«·≈ﬁ—«— «·÷—Ì»Ì «·„Œ «—", s
End Sub

Private Sub Q_VatReturnQuery()
    Dim s As String
    s = "SELECT 1 AS BoxNo, '«·„»Ì⁄«  «·Œ«÷⁄… ··‰”»… «·√”«”Ì… (15%)' AS BoxText, v.SalesStdAmount AS Amount, v.SalesStdAdjust AS Adjust, v.SalesStdVAT AS VAT, 'L' AS RowKind, v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 2, '«·„»Ì⁄«  ··„Ê«ÿ‰Ì‰ («·Œœ„«  «·’ÕÌ… «·Œ«’… Ê«· ⁄·Ì„ «·√Â·Ì Ê«·„”ﬂ‰ «·√Ê·)', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 3, '«·„»Ì⁄«  «·„Õ·Ì… «·Œ«÷⁄… ··‰”»… «·’›—Ì…', v.SalesZeroAmount, v.SalesZeroAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 4, '«·’«œ—« ', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 5, '«·„»Ì⁄«  «·„⁄›«…', v.SalesExemptAmount, v.SalesExemptAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 6, '≈Ã„«·Ì «·„»Ì⁄« ', v.SalesStdAmount + v.SalesZeroAmount + v.SalesExemptAmount, v.SalesStdAdjust + v.SalesZeroAdjust + v.SalesExemptAdjust, v.SalesStdVAT, 'T', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 7, '«·„‘ —Ì«  «·Œ«÷⁄… ··‰”»… «·√”«”Ì… („⁄ «·„’—Ê›«  »›« Ê—… ÷—Ì»Ì…)', v.PurchStdAmount, v.PurchStdAdjust, v.PurchStdVAT, 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 8, '«·«” Ì—«œ«  «·Œ«÷⁄… ··‰”»… «·√”«”Ì… Ê«·„œ›Ê⁄… ÷—Ì» Â« ›Ì «·Ã„«—ﬂ', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 9, '«·«” Ì—«œ«  «·Œ«÷⁄… ··÷—Ì»… »¬·Ì… «·«Õ ”«» «·⁄ﬂ”Ì', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 10, '«·„‘ —Ì«  «·Œ«÷⁄… ··‰”»… «·’›—Ì…', v.PurchZeroAmount, v.PurchZeroAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 11, '«·„‘ —Ì«  «·„⁄›«…', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 12, '≈Ã„«·Ì «·„‘ —Ì« ', v.PurchStdAmount + v.PurchZeroAmount, v.PurchStdAdjust + v.PurchZeroAdjust, v.PurchStdVAT, 'T', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 13, '≈Ã„«·Ì ÷—Ì»… «·ﬁÌ„… «·„÷«›… «·„” Õﬁ… ⁄‰ «·› —… «·Õ«·Ì…', Null, Null, v.SalesStdVAT - v.PurchStdVAT, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 14, ' ’ÕÌÕ«  „‰ «·› —«  «·”«»ﬁ…', Null, Null, v.Corrections, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 15, '÷—Ì»… «·ﬁÌ„… «·„÷«›… «·„—ÕÛ¯·… „‰ «·› —«  «·”«»ﬁ… (—’Ìœ œ«∆‰)', Null, Null, v.CarriedCredit, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 16, '’«›Ì «·÷—Ì»… «·„” Õﬁ… (”«·» = „” —œ…)', Null, Null, v.NetDue, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    SaveQuery "VatReturnQuery", "≈ﬁ—«— ÷—Ì»… «·ﬁÌ„… «·„÷«›… »Œ«‰«  ‰„Ê–Ã «·ÂÌ∆… (1 ≈·Ï 16)", s
End Sub

Private Sub Q_VatReturnQueryEG()
    Dim s As String
    s = "SELECT 1 AS BoxNo, '«·„»Ì⁄«  «·„Õ·Ì… «·Œ«÷⁄… ··÷—Ì»… »«·”⁄— «·⁄«„' AS BoxText, v.SalesStdAmount AS Amount, v.SalesStdAdjust AS Adjust, v.SalesStdVAT AS VAT, 'L' AS RowKind, v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 2, '„»Ì⁄«  ”·⁄ ÊŒœ„«  «·ÃœÊ·', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 3, '«·’«œ—«  (»”⁄— ’›—)', v.SalesZeroAmount, v.SalesZeroAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 4, '«·„»Ì⁄«  «·„⁄›«…', v.SalesExemptAmount, v.SalesExemptAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 5, '≈Ã„«·Ì «·„»Ì⁄« ', v.SalesStdAmount + v.SalesZeroAmount + v.SalesExemptAmount, v.SalesStdAdjust + v.SalesZeroAdjust + v.SalesExemptAdjust, v.SalesStdVAT, 'T', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 6, '«·„‘ —Ì«  «·„Õ·Ì… «·Œ«÷⁄… ··÷—Ì»… »«·”⁄— «·⁄«„ („⁄ «·„’—Ê›«  »›« Ê—… ÷—Ì»Ì…)', v.PurchStdAmount, v.PurchStdAdjust, v.PurchStdVAT, 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 7, '«·Ê«—œ«  „‰ «·”·⁄ («·„”œœ… ÷—Ì» Â« ›Ì «·Ã„«—ﬂ)', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 8, '«·Œœ„«  «·„” Ê—œ… „‰ «·Œ«—Ã', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 9, '«·„‘ —Ì«  «·„⁄›«… Ê€Ì— «·Œ«÷⁄…', v.PurchZeroAmount, v.PurchZeroAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 10, '≈Ã„«·Ì «·„‘ —Ì« ', v.PurchStdAmount + v.PurchZeroAmount, v.PurchStdAdjust + v.PurchZeroAdjust, v.PurchStdVAT, 'T', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 11, '÷—Ì»… «·„»Ì⁄«  ‰«ﬁ’ «·÷—Ì»… «·ﬁ«»·… ··Œ’„ ⁄‰ «·‘Â—', Null, Null, v.SalesStdVAT - v.PurchStdVAT, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 12, ' ”ÊÌ«  Ê ’ÕÌÕ«  „‰ «·› —«  «·”«»ﬁ…', Null, Null, v.Corrections, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 13, '«·—’Ìœ «·œ«∆‰ «·„—ÕÛ¯· „‰ «·‘Â— «·”«»ﬁ', Null, Null, v.CarriedCredit, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 14, '’«›Ì «·÷—Ì»… «·„” Õﬁ… (”«·» = —’Ìœ œ«∆‰ Ìı—ÕÛ¯· ··‘Â— «· «·Ì)', Null, Null, v.NetDue, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount" & vbCrLf
    s = s & "FROM qryVatReturnHead AS v" & vbCrLf
    SaveQuery "VatReturnQueryEG", "≈ﬁ—«— ÷—Ì»… «·ﬁÌ„… «·„÷«›… «·„’—Ì (‰„Ê–Ã 10) »‰›” √—ﬁ«„ «·≈ﬁ—«—", s
End Sub

Private Sub Q_DashboardQuery()
    Dim s As String
    s = "SELECT (SELECT CCur(Nz(Sum(d.GrossAmount), 0)) FROM qrySalesDocuments AS d" & vbCrLf
    s = s & "        WHERE d.DocDate >= QDate('DashDay') AND d.DocDate < QDate('DashEnd')) AS TodaySales," & vbCrLf
    s = s & "       (SELECT Count(*) FROM SalesInvoices AS h" & vbCrLf
    s = s & "        WHERE h.InvoiceDate >= QDate('DashDay') AND h.InvoiceDate < QDate('DashEnd')) AS TodayInvoices," & vbCrLf
    s = s & "       (SELECT CCur(Nz(Sum(d.GrossAmount), 0)) FROM qrySalesDocuments AS d" & vbCrLf
    s = s & "        WHERE d.DocDate >= QDate('DashMonth') AND d.DocDate < QDate('DashEnd')) AS MonthSales," & vbCrLf
    s = s & "       (SELECT CCur(Nz(Sum(d.VATAmount), 0)) FROM qrySalesDocuments AS d" & vbCrLf
    s = s & "        WHERE d.DocDate >= QDate('DashMonth') AND d.DocDate < QDate('DashEnd')) AS MonthVAT," & vbCrLf
    s = s & "       (SELECT Count(*) FROM SalesInvoices AS h" & vbCrLf
    s = s & "        WHERE h.InvoiceDate >= QDate('DashMonth') AND h.InvoiceDate < QDate('DashEnd')) AS MonthInvoices," & vbCrLf
    s = s & "       (SELECT CCur(Nz(Sum(e.Amount), 0)) FROM Expenses AS e" & vbCrLf
    s = s & "        WHERE e.ExpenseDate >= QDate('DashMonth') AND e.ExpenseDate < QDate('DashEnd')) AS MonthExpenses," & vbCrLf
    s = s & "       (SELECT CCur(Nz(Sum(c.CurrentBalance), 0)) FROM Customers AS c WHERE c.CurrentBalance > 0) AS CustomerDebt," & vbCrLf
    s = s & "       (SELECT Count(*) FROM Customers AS c WHERE c.CurrentBalance > 0) AS DebtorCount," & vbCrLf
    s = s & "       (SELECT CCur(Nz(Sum(s.CurrentBalance), 0)) FROM Suppliers AS s WHERE s.CurrentBalance > 0) AS SupplierDue," & vbCrLf
    s = s & "       (SELECT CCur(Nz(Sum(p.CurrentQuantity * p.AverageCost), 0)) FROM Products AS p" & vbCrLf
    s = s & "        WHERE p.IsActive <> 0 AND p.CurrentQuantity > 0) AS StockValue," & vbCrLf
    s = s & "       (SELECT Count(*) FROM LowStockQuery) AS LowStockCount" & vbCrLf
    s = s & "FROM Settings AS st" & vbCrLf
    s = s & "WHERE st.SettingID = 1" & vbCrLf
    SaveQuery "DashboardQuery", "„ƒ‘—«  ·ÊÕ… «· Õﬂ„ ›Ì ”Ã· Ê«Õœ («·ÌÊ„° «·‘Â—° «·√—’œ…° «·„Œ“Ê‰)", s
End Sub

Private Sub Q_qryRepDocs()
    Dim s As String
    s = "SELECT h.SalesRepID, h.InvoiceDate AS DocDate, h.TaxableAmount AS NetSales, h.PaidAmount AS Collected" & vbCrLf
    s = s & "FROM SalesInvoices AS h" & vbCrLf
    s = s & "WHERE h.SalesRepID Is Not Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT r.SalesRepID, r.ReturnDate, -r.TaxableAmount, -r.RefundedAmount" & vbCrLf
    s = s & "FROM SalesReturns AS r" & vbCrLf
    s = s & "WHERE r.SalesRepID Is Not Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT p.SalesRepID, p.PaymentDate, CCur(0), p.Amount" & vbCrLf
    s = s & "FROM CustomerPayments AS p" & vbCrLf
    s = s & "WHERE p.SalesRepID Is Not Null" & vbCrLf
    SaveQuery "qryRepDocs", "⁄„·Ì«  «·„‰œÊ»Ì‰: ’«›Ì «·„»Ì⁄«  »œÊ‰ «·÷—Ì»… Ê«· Õ’Ì·", s
End Sub

Private Sub Q_qryRepPeriodTotals()
    Dim s As String
    s = "SELECT SalesRepID, Sum(NetSales) AS SumSales, Sum(Collected) AS SumCollected" & vbCrLf
    s = s & "FROM qryRepDocs" & vbCrLf
    s = s & "WHERE DocDate >= QDate('PeriodStart') AND DocDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "GROUP BY SalesRepID" & vbCrLf
    SaveQuery "qryRepPeriodTotals", "„»Ì⁄«  Ê Õ’Ì· ﬂ· „‰œÊ» ›Ì «·› —…", s
End Sub

Private Sub Q_qryRepTargetTotals()
    Dim s As String
    s = "SELECT SalesRepID, Sum(TargetAmount) AS SumTarget" & vbCrLf
    s = s & "FROM SalesRepTargets" & vbCrLf
    s = s & "WHERE TargetYear * 100 + TargetMonth >= Year(QDate('PeriodStart')) * 100 + Month(QDate('PeriodStart'))" & vbCrLf
    s = s & "  AND TargetYear * 100 + TargetMonth <= Year(DateAdd('d', -1, QDate('PeriodEnd'))) * 100" & vbCrLf
    s = s & "                                        + Month(DateAdd('d', -1, QDate('PeriodEnd')))" & vbCrLf
    s = s & "GROUP BY SalesRepID" & vbCrLf
    SaveQuery "qryRepTargetTotals", "√Âœ«› ﬂ· „‰œÊ» ›Ì √‘Â— «·› —…", s
End Sub

Private Sub Q_qryRepCommissionPaid()
    Dim s As String
    s = "SELECT SalesRepID, Sum(Amount) AS SumPaid" & vbCrLf
    s = s & "FROM CashVouchers" & vbCrLf
    s = s & "WHERE Category = 'COMMISSION' AND SalesRepID Is Not Null" & vbCrLf
    s = s & "GROUP BY SalesRepID" & vbCrLf
    SaveQuery "qryRepCommissionPaid", "„« ’ı—› ·ﬂ· „‰œÊ» „‰ ⁄„Ê·« Â (”‰œ«  ’—› «·‰ﬁœÌ…)", s
End Sub

Private Sub Q_qryRepCommissionPosted()
    Dim s As String
    s = "SELECT l.SalesRepID, Sum(l.Commission) AS SumPosted" & vbCrLf
    s = s & "FROM CommissionLines AS l INNER JOIN CommissionRuns AS r ON l.CommissionRunID = r.CommissionRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED'" & vbCrLf
    s = s & "GROUP BY l.SalesRepID" & vbCrLf
    SaveQuery "qryRepCommissionPosted", "«·⁄„Ê·«  «·„—ÕÛ¯·… ·ﬂ· „‰œÊ»", s
End Sub

Private Sub Q_RepPerformanceQuery()
    Dim s As String
    s = "SELECT s.SalesRepID, s.RepCode, s.RepName, s.Region, s.IsActive, s.CommissionRate, s.CommissionBase," & vbCrLf
    s = s & "       CCur(Nz(t.SumSales, 0)) AS NetSales, CCur(Nz(t.SumCollected, 0)) AS Collections, CCur(Nz(g.SumTarget, 0)) AS Target," & vbCrLf
    s = s & "       IIf(CCur(Nz(g.SumTarget, 0)) = 0, Null, CCur(Nz(t.SumSales, 0)) / CCur(Nz(g.SumTarget, 0))) AS Achievement," & vbCrLf
    s = s & "       IIf(s.CommissionBase = 'COLLECTION', CCur(Nz(t.SumCollected, 0)), CCur(Nz(t.SumSales, 0))) AS BaseAmount," & vbCrLf
    s = s & "       IIf(IIf(s.CommissionBase = 'COLLECTION', CCur(Nz(t.SumCollected, 0)), CCur(Nz(t.SumSales, 0))) > 0," & vbCrLf
    s = s & "           Round(IIf(s.CommissionBase = 'COLLECTION', CCur(Nz(t.SumCollected, 0)), CCur(Nz(t.SumSales, 0))) * s.CommissionRate, 2)," & vbCrLf
    s = s & "           0) AS Commission" & vbCrLf
    s = s & "FROM ([@SalesReps] AS s LEFT JOIN qryRepPeriodTotals AS t ON s.SalesRepID = t.SalesRepID)" & vbCrLf
    s = s & "     LEFT JOIN qryRepTargetTotals AS g ON s.SalesRepID = g.SalesRepID" & vbCrLf
    s = s & "WHERE s.IsActive <> 0 OR CCur(Nz(t.SumSales, 0)) <> 0 OR CCur(Nz(t.SumCollected, 0)) <> 0" & vbCrLf
    SaveQuery "RepPerformanceQuery", "√œ«¡ «·„‰œÊ»Ì‰ ›Ì «·› —…: «·„»Ì⁄«  Ê«· Õ’Ì· Ê«·Âœ› Ê«·≈‰Ã«“ Ê«·⁄„Ê·… «·„ Êﬁ⁄…", s
End Sub

Private Sub Q_RepCustomersQuery()
    Dim s As String
    s = "SELECT s.SalesRepID, s.RepName, c.CustomerID, c.CustomerName, c.Mobile, b.Balance" & vbCrLf
    s = s & "FROM ([@Customers] AS c INNER JOIN [@SalesReps] AS s ON c.SalesRepID = s.SalesRepID)" & vbCrLf
    s = s & "     INNER JOIN CustomerBalanceQuery AS b ON c.CustomerID = b.CustomerID" & vbCrLf
    SaveQuery "RepCustomersQuery", "⁄„·«¡ ﬂ· „‰œÊ» Ê√—’œ Â„", s
End Sub

Private Sub Q_RepCommissionBalanceQuery()
    Dim s As String
    s = "SELECT s.SalesRepID, s.RepCode, s.RepName, CCur(Nz(p.SumPosted, 0)) AS Posted, CCur(Nz(d.SumPaid, 0)) AS Paid," & vbCrLf
    s = s & "       CCur(Nz(p.SumPosted, 0)) - CCur(Nz(d.SumPaid, 0)) AS Payable" & vbCrLf
    s = s & "FROM ([@SalesReps] AS s LEFT JOIN qryRepCommissionPosted AS p ON s.SalesRepID = p.SalesRepID)" & vbCrLf
    s = s & "     LEFT JOIN qryRepCommissionPaid AS d ON s.SalesRepID = d.SalesRepID" & vbCrLf
    SaveQuery "RepCommissionBalanceQuery", "«·⁄„Ê·«  «·„” Õﬁ… ·ﬂ· „‰œÊ»: «·„—ÕÛ¯· Ê«·„’—Ê› Ê«·»«ﬁÌ", s
End Sub

Private Sub Q_CommissionSheetQuery()
    Dim s As String
    s = "SELECT r.CommissionRunID, r.RunNumber, r.RunMonth, r.Status, l.SalesRepID, l.RepName, l.NetSales, l.Collections," & vbCrLf
    s = s & "       IIf(l.CommissionBase = 'COLLECTION', '«· Õ’Ì·', '«·„»Ì⁄« ') AS BaseName, l.BaseAmount, l.CommissionRate," & vbCrLf
    s = s & "       l.Adjustment, l.Commission, l.Notes" & vbCrLf
    s = s & "FROM CommissionRuns AS r INNER JOIN CommissionLines AS l ON r.CommissionRunID = l.CommissionRunID" & vbCrLf
    s = s & "WHERE r.CommissionRunID = QLong('CommissionRunID')" & vbCrLf
    SaveQuery "CommissionSheetQuery", "„”Ì— «·⁄„Ê·«  «·„Œ «— »√”ÿ— «·„‰œÊ»Ì‰", s
End Sub

Private Sub Q_qryIndicatorLines()
    Dim s As String
    s = "SELECT l.AccountCode, a.Level2Code, e.EntryDate, e.SourceType, l.Debit, l.Credit" & vbCrLf
    s = s & "FROM (JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)" & vbCrLf
    s = s & "     INNER JOIN Accounts AS a ON l.AccountCode = a.AccountCode" & vbCrLf
    SaveQuery "qryIndicatorLines", "√”ÿ— «·ﬁÌÊœ „⁄ „Ã„Ê⁄… «·Õ”«» («·„” ÊÏ 2) ·Õ”«» «·„ƒ‘—«  «·„«·Ì…", s
End Sub

Private Sub Q_FinancialIndicatorsQuery()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(IIf(i.Level2Code = 41 AND i.EntryDate >= QDate('IndMonth') AND i.EntryDate < QDate('IndEnd') AND i.SourceType <> 'YEAR_CLOSE', i.Credit - i.Debit, 0)), 0)) AS MonthSales," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(i.Level2Code = 51 AND i.EntryDate >= QDate('IndMonth') AND i.EntryDate < QDate('IndEnd') AND i.SourceType <> 'YEAR_CLOSE', i.Debit - i.Credit, 0)), 0)) AS MonthCost," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(i.Level2Code = 41 AND i.EntryDate >= QDate('IndPrevMonth') AND i.EntryDate < QDate('IndMonth') AND i.SourceType <> 'YEAR_CLOSE', i.Credit - i.Debit, 0)), 0)) AS PrevSales," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(i.Level2Code = 51 AND i.EntryDate >= QDate('IndPrevMonth') AND i.EntryDate < QDate('IndMonth') AND i.SourceType <> 'YEAR_CLOSE', i.Debit - i.Credit, 0)), 0)) AS PrevCost," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(i.Level2Code = 51 AND i.EntryDate >= QDate('IndYear') AND i.EntryDate < QDate('IndEnd') AND i.SourceType <> 'YEAR_CLOSE', i.Debit - i.Credit, 0)), 0)) AS YearCost," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf((i.AccountCode = 1400 OR i.AccountCode BETWEEN 140001 AND 149999) AND i.EntryDate < QDate('IndYear'), i.Debit - i.Credit, 0)), 0)) AS StockStart," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf((i.AccountCode = 1400 OR i.AccountCode BETWEEN 140001 AND 149999) AND i.EntryDate < QDate('IndEnd'), i.Debit - i.Credit, 0)), 0)) AS StockEnd," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(i.AccountCode = 1300 AND i.EntryDate < QDate('IndEnd'), i.Debit - i.Credit, 0)), 0)) AS Receivables," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(i.AccountCode = 1300 AND i.SourceType = 'SALE' AND i.EntryDate >= QDate('Ind90') AND i.EntryDate < QDate('IndEnd'), i.Debit, 0)), 0)) AS CreditSales," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(i.Level2Code = 11 AND i.EntryDate < QDate('IndEnd'), i.Debit - i.Credit, 0)), 0)) AS CurrentAssets," & vbCrLf
    s = s & "       CCur(Nz(Sum(IIf(i.Level2Code = 21 AND i.EntryDate < QDate('IndEnd'), i.Credit - i.Debit, 0)), 0)) AS CurrentLiabilities" & vbCrLf
    s = s & "FROM qryIndicatorLines AS i" & vbCrLf
    SaveQuery "FinancialIndicatorsQuery", "«·„ƒ‘—«  «·„«·Ì… (’› Ê«Õœ): Â«„‘ «·—»Õ° œÊ—«‰ «·„Œ“Ê‰° › —… «· Õ’Ì·° «·”ÌÊ·…", s
End Sub

Private Sub Q_qryDashboardTopProducts()
    Dim s As String
    s = "SELECT l.ProductID, p.ProductName, Sum(l.SignedQty) AS NetQty, Sum(l.LineGross) AS NetSales" & vbCrLf
    s = s & "FROM qrySalesLineItems AS l INNER JOIN Products AS p ON l.ProductID = p.ProductID" & vbCrLf
    s = s & "WHERE l.DocDate >= QDate('DashMonth') AND l.DocDate < QDate('DashEnd')" & vbCrLf
    s = s & "GROUP BY l.ProductID, p.ProductName" & vbCrLf
    s = s & "HAVING Sum(l.SignedQty) > 0" & vbCrLf
    SaveQuery "qryDashboardTopProducts", "’«›Ì «·ﬂ„Ì… «·„»«⁄… ·ﬂ· „‰ Ã „‰– »œ«Ì… «·‘Â— (·ÊÕ… «· Õﬂ„)", s
End Sub

Private Sub Q_qryEInvoiceDocs()
    Dim s As String
    s = "SELECT 'SALE' AS DocKind, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber, h.InvoiceDate AS DocDate," & vbCrLf
    s = s & "       '›« Ê—… »Ì⁄' AS DocKindName, c.CustomerName, h.TotalAmount, h.ZatcaStatus AS EStatus," & vbCrLf
    s = s & "       IIf(h.ZatcaStatus = 'PENDING', '»«‰ Ÿ«— «·≈—”«·', IIf(h.ZatcaStatus = 'REPORTED', '„ı»·Û¯€', IIf(h.ZatcaStatus = 'CLEARED', '„⁄ „œ', IIf(h.ZatcaStatus = 'WARNING', '„ﬁ»Ê· „⁄  Õ–Ì—', IIf(h.ZatcaStatus = 'REJECTED', '„—›Ê÷', IIf(h.ZatcaStatus = 'SUBMITTED', '„ı—”·', IIf(h.ZatcaStatus = 'VALID', '’«·Õ', IIf(h.ZatcaStatus = 'INVALID', '€Ì— ’«·Õ', IIf(h.ZatcaStatus = 'CANCELLED', '„·€Ï', '·« Ìı—”·'))))))))) AS StatusName," & vbCrLf
    s = s & "       Nz(h.EInvoiceAttempts, 0) AS Attempts, h.EInvoiceError AS LastError, h.ICV, h.InvoiceSubType" & vbCrLf
    s = s & "FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, '„— Ã⁄ »Ì⁄', c.CustomerName, r.TotalAmount," & vbCrLf
    s = s & "       r.ZatcaStatus, IIf(r.ZatcaStatus = 'PENDING', '»«‰ Ÿ«— «·≈—”«·', IIf(r.ZatcaStatus = 'REPORTED', '„ı»·Û¯€', IIf(r.ZatcaStatus = 'CLEARED', '„⁄ „œ', IIf(r.ZatcaStatus = 'WARNING', '„ﬁ»Ê· „⁄  Õ–Ì—', IIf(r.ZatcaStatus = 'REJECTED', '„—›Ê÷', IIf(r.ZatcaStatus = 'SUBMITTED', '„ı—”·', IIf(r.ZatcaStatus = 'VALID', '’«·Õ', IIf(r.ZatcaStatus = 'INVALID', '€Ì— ’«·Õ', IIf(r.ZatcaStatus = 'CANCELLED', '„·€Ï', '·« Ìı—”·')))))))))," & vbCrLf
    s = s & "       Nz(r.EInvoiceAttempts, 0), r.EInvoiceError, r.ICV, r.InvoiceSubType" & vbCrLf
    s = s & "FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID" & vbCrLf
    SaveQuery "qryEInvoiceDocs", "„” ‰œ«  «·»Ì⁄ ÊÕ«·… «·›« Ê—… «·≈·ﬂ —Ê‰Ì… («·›Ê« Ì— Ê«·„— Ã⁄« )", s
End Sub

Private Sub Q_EInvoiceReportQuery()
    Dim s As String
    s = "SELECT d.DocKind, d.DocID, d.DocNumber, d.DocDate, d.DocKindName, d.CustomerName, d.TotalAmount," & vbCrLf
    s = s & "       IIf(d.DocKind = 'RETURN', -d.TotalAmount, d.TotalAmount) AS SignedTotal, d.EStatus, d.StatusName," & vbCrLf
    s = s & "       d.Attempts, d.LastError," & vbCrLf
    s = s & "       IIf(d.EStatus IN ('REJECTED', 'INVALID'), 1, IIf(d.EStatus IN ('PENDING', 'SUBMITTED'), 2," & vbCrLf
    s = s & "       IIf(d.EStatus IN ('REPORTED', 'CLEARED', 'WARNING', 'VALID'), 3, IIf(d.EStatus = 'CANCELLED', 4, 5)))) AS GroupNo" & vbCrLf
    s = s & "FROM qryEInvoiceDocs AS d" & vbCrLf
    SaveQuery "EInvoiceReportQuery", " ﬁ—Ì— „” ‰œ«  «·›« Ê—… «·≈·ﬂ —Ê‰Ì…: «·Õ«·… Ê„Ã„Ê⁄ Â« Ê«·„»·€ »≈‘«— Â", s
End Sub

Private Sub Q_qrySalesDocPrint()
    Dim s As String
    s = "SELECT 'SALE' AS DocKind, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber," & vbCrLf
    s = s & "       h.InvoiceDate AS DocDate, '' AS OriginalNumber, h.InvoiceSubType, h.PaymentType," & vbCrLf
    s = s & "       h.CustomerID, c.CustomerName, c.VATNumber AS CustomerVAT, c.City AS CustomerCity," & vbCrLf
    s = s & "       c.District AS CustomerDistrict, c.StreetName AS CustomerStreet," & vbCrLf
    s = s & "       c.BuildingNo AS CustomerBuilding, c.PostalCode AS CustomerPostal, e.EmployeeName," & vbCrLf
    s = s & "       h.SubTotal AS DocSubTotal, h.Discount AS DocDiscount, h.TaxableAmount, h.Tax AS DocTax," & vbCrLf
    s = s & "       h.TotalAmount, h.PaidAmount, h.RemainingAmount, h.AmountTendered, h.ChangeDue," & vbCrLf
    s = s & "       d.LineNumber, p.ProductName, p.ProductCode, u.UnitName, v.UnitName AS LineUnit," & vbCrLf
    s = s & "       d.Quantity, d.UnitPrice," & vbCrLf
    s = s & "       d.Discount AS LineDiscount, d.NetAmount, d.VATRate, d.Tax AS LineTax, d.LineTotal," & vbCrLf
    s = s & "       h.OrderType, h.TableNo, h.OrderName, d.LineNote" & vbCrLf
    s = s & "FROM (((((SalesInvoices AS h INNER JOIN SalesInvoiceDetails AS d ON h.SalesInvoiceID = d.SalesInvoiceID)" & vbCrLf
    s = s & "       INNER JOIN Products AS p ON d.ProductID = p.ProductID)" & vbCrLf
    s = s & "      INNER JOIN Units AS u ON p.UnitID = u.UnitID)" & vbCrLf
    s = s & "     INNER JOIN Customers AS c ON h.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "    INNER JOIN Employees AS e ON h.EmployeeID = e.EmployeeID)" & vbCrLf
    s = s & "    LEFT JOIN Units AS v ON d.UnitID = v.UnitID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, o.InvoiceNumber, r.InvoiceSubType," & vbCrLf
    s = s & "       r.RefundType, r.CustomerID, c.CustomerName, c.VATNumber, c.City, c.District, c.StreetName," & vbCrLf
    s = s & "       c.BuildingNo, c.PostalCode, e.EmployeeName, r.SubTotal, r.Discount, r.TaxableAmount, r.Tax," & vbCrLf
    s = s & "       r.TotalAmount, r.RefundedAmount, r.TotalAmount - r.RefundedAmount, CCur(0), CCur(0)," & vbCrLf
    s = s & "       rd.ReturnDetailID, p.ProductName, p.ProductCode, u.UnitName, v.UnitName," & vbCrLf
    s = s & "       rd.Quantity, rd.UnitPrice," & vbCrLf
    s = s & "       rd.Discount, rd.NetAmount, rd.VATRate, rd.Tax, rd.LineTotal, o.OrderType, o.TableNo, o.OrderName," & vbCrLf
    s = s & "       od.LineNote" & vbCrLf
    s = s & "FROM (((((((SalesReturns AS r INNER JOIN SalesReturnDetails AS rd ON r.SalesReturnID = rd.SalesReturnID)" & vbCrLf
    s = s & "        INNER JOIN SalesInvoices AS o ON r.SalesInvoiceID = o.SalesInvoiceID)" & vbCrLf
    s = s & "        INNER JOIN SalesInvoiceDetails AS od ON rd.SalesDetailID = od.SalesDetailID)" & vbCrLf
    s = s & "       INNER JOIN Products AS p ON rd.ProductID = p.ProductID)" & vbCrLf
    s = s & "      INNER JOIN Units AS u ON p.UnitID = u.UnitID)" & vbCrLf
    s = s & "     INNER JOIN Customers AS c ON r.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "    INNER JOIN Employees AS e ON r.EmployeeID = e.EmployeeID)" & vbCrLf
    s = s & "    LEFT JOIN Units AS v ON rd.UnitID = v.UnitID" & vbCrLf
    SaveQuery "qrySalesDocPrint", "»Ì«‰«  ÿ»«⁄… ›Ê« Ì— «·»Ì⁄ Ê«·≈‘⁄«—«  «·œ«∆‰… (”ÿ— ·ﬂ· ’‰›)", s
End Sub

Private Sub Q_qryPurchaseDocPrint()
    Dim s As String
    s = "SELECT 'PURCHASE' AS DocKind, h.PurchaseInvoiceID AS DocID, h.InvoiceNumber AS DocNumber," & vbCrLf
    s = s & "       h.InvoiceDate AS DocDate, h.SupplierInvoiceNo, '' AS OriginalNumber, h.PaymentType," & vbCrLf
    s = s & "       '' AS Reason, h.SupplierID, s.SupplierName, s.VATNumber AS SupplierVAT," & vbCrLf
    s = s & "       s.Mobile AS SupplierMobile, e.EmployeeName, h.SubTotal AS DocSubTotal," & vbCrLf
    s = s & "       h.Discount AS DocDiscount, h.TaxableAmount, h.Tax AS DocTax, h.TotalAmount," & vbCrLf
    s = s & "       h.PaidAmount, h.RemainingAmount, d.LineNumber, p.ProductCode, p.ProductName," & vbCrLf
    s = s & "       u.UnitName, v.UnitName AS LineUnit," & vbCrLf
    s = s & "       d.Quantity, d.UnitCost, d.Discount AS LineDiscount, d.NetAmount, d.VATRate," & vbCrLf
    s = s & "       d.Tax AS LineTax, d.LineTotal" & vbCrLf
    s = s & "FROM (((((PurchaseInvoices AS h INNER JOIN PurchaseInvoiceDetails AS d" & vbCrLf
    s = s & "         ON h.PurchaseInvoiceID = d.PurchaseInvoiceID)" & vbCrLf
    s = s & "       INNER JOIN Products AS p ON d.ProductID = p.ProductID)" & vbCrLf
    s = s & "      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)" & vbCrLf
    s = s & "     INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID)" & vbCrLf
    s = s & "    INNER JOIN Employees AS e ON h.EmployeeID = e.EmployeeID)" & vbCrLf
    s = s & "    LEFT JOIN [@Units] AS v ON d.UnitID = v.UnitID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RETURN', r.PurchaseReturnID, r.ReturnNumber, r.ReturnDate, o.SupplierInvoiceNo," & vbCrLf
    s = s & "       o.InvoiceNumber, r.RefundType, r.Reason, r.SupplierID, s.SupplierName, s.VATNumber," & vbCrLf
    s = s & "       s.Mobile, e.EmployeeName, r.SubTotal, r.Discount, r.TaxableAmount, r.Tax, r.TotalAmount," & vbCrLf
    s = s & "       r.RefundedAmount, r.TotalAmount - r.RefundedAmount, od.LineNumber, p.ProductCode," & vbCrLf
    s = s & "       p.ProductName, u.UnitName, v.UnitName, rd.Quantity, rd.UnitCost, rd.Discount, rd.NetAmount," & vbCrLf
    s = s & "       rd.VATRate, rd.Tax, rd.LineTotal" & vbCrLf
    s = s & "FROM (((((((PurchaseReturns AS r INNER JOIN PurchaseReturnDetails AS rd" & vbCrLf
    s = s & "           ON r.PurchaseReturnID = rd.PurchaseReturnID)" & vbCrLf
    s = s & "         INNER JOIN PurchaseInvoiceDetails AS od ON rd.PurchaseDetailID = od.PurchaseDetailID)" & vbCrLf
    s = s & "        INNER JOIN PurchaseInvoices AS o ON r.PurchaseInvoiceID = o.PurchaseInvoiceID)" & vbCrLf
    s = s & "       INNER JOIN Products AS p ON rd.ProductID = p.ProductID)" & vbCrLf
    s = s & "      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)" & vbCrLf
    s = s & "     INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID)" & vbCrLf
    s = s & "    INNER JOIN Employees AS e ON r.EmployeeID = e.EmployeeID)" & vbCrLf
    s = s & "    LEFT JOIN [@Units] AS v ON rd.UnitID = v.UnitID" & vbCrLf
    SaveQuery "qryPurchaseDocPrint", "»Ì«‰«  ÿ»«⁄… ›Ê« Ì— «·‘—«¡ Ê„— Ã⁄« Â« (”ÿ— ·ﬂ· ’‰›)", s
End Sub

Private Sub Q_qryVoucherPrint()
    Dim s As String
    s = "SELECT 'RECEIPT' AS DocKind, p.PaymentID AS DocID, p.PaymentNumber AS DocNumber," & vbCrLf
    s = s & "       p.PaymentDate AS DocDate, 1 AS LineNumber, c.CustomerName AS PartyName," & vbCrLf
    s = s & "       c.Mobile AS PartyMobile, p.Amount, m.MethodName, p.Notes, e.EmployeeName," & vbCrLf
    s = s & "       c.CurrentBalance AS PartyBalance" & vbCrLf
    s = s & "FROM ((CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "      INNER JOIN [@PaymentMethods] AS m ON p.PaymentMethodID = m.PaymentMethodID)" & vbCrLf
    s = s & "     INNER JOIN Employees AS e ON p.EmployeeID = e.EmployeeID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PAYMENT', p.PaymentID, p.PaymentNumber, p.PaymentDate, 1, s.SupplierName, s.Mobile," & vbCrLf
    s = s & "       p.Amount, m.MethodName, p.Notes, e.EmployeeName, s.CurrentBalance" & vbCrLf
    s = s & "FROM ((SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID)" & vbCrLf
    s = s & "      INNER JOIN [@PaymentMethods] AS m ON p.PaymentMethodID = m.PaymentMethodID)" & vbCrLf
    s = s & "     INNER JOIN Employees AS e ON p.EmployeeID = e.EmployeeID" & vbCrLf
    SaveQuery "qryVoucherPrint", "»Ì«‰«  ÿ»«⁄… ”‰œ«  «·ﬁ»÷ („‰ «·⁄„·«¡) Ê”‰œ«  «·’—› (··„Ê—œÌ‰)", s
End Sub

Private Sub Q_qryCashMovements()
    Dim s As String
    s = "SELECT h.CashBoxID, h.InvoiceDate AS MoveDate, 'SALE' AS MoveType, '›« Ê—… »Ì⁄' AS MoveTypeName," & vbCrLf
    s = s & "       h.InvoiceNumber AS DocNumber, c.CustomerName AS PartyName, h.Notes AS Details," & vbCrLf
    s = s & "       h.PaidAmount AS AmountIn, CCur(0) AS AmountOut, h.EmployeeID" & vbCrLf
    s = s & "FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE h.CashBoxID Is Not Null AND h.PaidAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT r.CashBoxID, r.ReturnDate, 'SALES_RETURN', '„— Ã⁄ »Ì⁄ (—œ ‰ﬁœÌ)', r.ReturnNumber," & vbCrLf
    s = s & "       c.CustomerName, r.Reason, CCur(0), r.RefundedAmount, r.EmployeeID" & vbCrLf
    s = s & "FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE r.CashBoxID Is Not Null AND r.RefundedAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT p.CashBoxID, p.PaymentDate, 'CUSTOMER_PAYMENT', '”‰œ ﬁ»÷ „‰ ⁄„Ì·', p.PaymentNumber," & vbCrLf
    s = s & "       c.CustomerName, p.Notes, p.Amount, CCur(0), p.EmployeeID" & vbCrLf
    s = s & "FROM CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE p.CashBoxID Is Not Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT h.CashBoxID, h.InvoiceDate, 'PURCHASE', '›« Ê—… ‘—«¡', h.InvoiceNumber," & vbCrLf
    s = s & "       s.SupplierName, h.Notes, CCur(0), h.PaidAmount, h.EmployeeID" & vbCrLf
    s = s & "FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE h.CashBoxID Is Not Null AND h.PaidAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT r.CashBoxID, r.ReturnDate, 'PURCHASE_RETURN', '„— Ã⁄ ‘—«¡ («” —œ«œ ‰ﬁœÌ)', r.ReturnNumber," & vbCrLf
    s = s & "       s.SupplierName, r.Reason, r.RefundedAmount, CCur(0), r.EmployeeID" & vbCrLf
    s = s & "FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE r.CashBoxID Is Not Null AND r.RefundedAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT p.CashBoxID, p.PaymentDate, 'SUPPLIER_PAYMENT', '”‰œ ’—› ·„Ê—œ', p.PaymentNumber," & vbCrLf
    s = s & "       s.SupplierName, p.Notes, CCur(0), p.Amount, p.EmployeeID" & vbCrLf
    s = s & "FROM SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE p.CashBoxID Is Not Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT e.CashBoxID, e.ExpenseDate, 'EXPENSE', '„’—Ê›', e.ExpenseNumber," & vbCrLf
    s = s & "       t.ExpenseTypeName, e.Description, CCur(0), e.TotalAmount, e.EmployeeID" & vbCrLf
    s = s & "FROM Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID" & vbCrLf
    s = s & "WHERE e.CashBoxID Is Not Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT v.CashBoxID, v.VoucherDate, 'CASH_IN'," & vbCrLf
    s = s & "       IIf(v.Category = 'OWNER', '≈Ìœ«⁄ „‰ «·„«·ﬂ', IIf(v.Category = 'OVERAGE', '“Ì«œ… ›Ì «·’‰œÊﬁ'," & vbCrLf
    s = s & "           '”‰œ ﬁ»÷ ‰ﬁœÌ…'))," & vbCrLf
    s = s & "       v.VoucherNumber, v.PartyName, v.Description, v.Amount, CCur(0), v.EmployeeID" & vbCrLf
    s = s & "FROM CashVouchers AS v" & vbCrLf
    s = s & "WHERE v.VoucherType = 'IN'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT v.CashBoxID, v.VoucherDate, 'CASH_OUT'," & vbCrLf
    s = s & "       IIf(v.Category = 'OWNER', ' ”ÊÌ… „⁄ «·„«·ﬂ', IIf(v.Category = 'EXPENSE', '„’—Ê› (”‰œ ’—›)'," & vbCrLf
    s = s & "           IIf(v.Category = 'ADVANCE', '”·›… „ÊŸ›', IIf(v.Category = 'SHORTAGE', '⁄Ã“ ›Ì «·’‰œÊﬁ'," & vbCrLf
    s = s & "           '”‰œ ’—› ‰ﬁœÌ…'))))," & vbCrLf
    s = s & "       v.VoucherNumber, v.PartyName, v.Description, CCur(0), v.Amount, v.EmployeeID" & vbCrLf
    s = s & "FROM CashVouchers AS v" & vbCrLf
    s = s & "WHERE v.VoucherType = 'OUT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT v.CashBoxID, v.VoucherDate, 'TRANSFER_OUT', ' ÕÊÌ· ≈·Ï ’‰œÊﬁ ¬Œ—', v.VoucherNumber," & vbCrLf
    s = s & "       b.BoxName, v.Description, CCur(0), v.Amount, v.EmployeeID" & vbCrLf
    s = s & "FROM CashVouchers AS v INNER JOIN [@CashBoxes] AS b ON v.ToCashBoxID = b.CashBoxID" & vbCrLf
    s = s & "WHERE v.VoucherType = 'TRANSFER'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT v.ToCashBoxID, IIf(v.InTransit, v.ReceivedAt, v.VoucherDate), 'TRANSFER_IN', ' ÕÊÌ· „‰ ’‰œÊﬁ ¬Œ—'," & vbCrLf
    s = s & "       v.VoucherNumber, b.BoxName, v.Description, v.Amount, CCur(0), v.EmployeeID" & vbCrLf
    s = s & "FROM CashVouchers AS v INNER JOIN [@CashBoxes] AS b ON v.CashBoxID = b.CashBoxID" & vbCrLf
    s = s & "WHERE v.VoucherType = 'TRANSFER' AND (v.InTransit = 0 OR v.ReceivedAt Is Not Null)" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.CashBoxID, t.TxDate, 'BANK_DEPOSIT', '≈Ìœ«⁄ ›Ì «·»‰ﬂ', t.TxNumber, k.BankName, t.Description," & vbCrLf
    s = s & "       CCur(0), t.Amount, t.EmployeeID" & vbCrLf
    s = s & "FROM BankTransactions AS t INNER JOIN [@Banks] AS k ON t.BankID = k.BankID" & vbCrLf
    s = s & "WHERE t.TxType = 'DEPOSIT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT t.CashBoxID, t.TxDate, 'BANK_WITHDRAW', '”Õ» „‰ «·»‰ﬂ', t.TxNumber, k.BankName, t.Description," & vbCrLf
    s = s & "       t.Amount, CCur(0), t.EmployeeID" & vbCrLf
    s = s & "FROM BankTransactions AS t INNER JOIN [@Banks] AS k ON t.BankID = k.BankID" & vbCrLf
    s = s & "WHERE t.TxType = 'WITHDRAW'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT r.CashBoxID, r.PaidDate, 'PAYROLL', '’—› «·—Ê« »', r.RunNumber, '-', r.Notes, CCur(0), r.PaidAmount," & vbCrLf
    s = s & "       r.EmployeeID" & vbCrLf
    s = s & "FROM PayrollRuns AS r" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND r.PaidFrom = 'CASHBOX' AND r.PaidAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT a.CashBoxID, a.PurchaseDate, 'ASSET', '‘—«¡ √’· À«» ', a.AssetCode, a.AssetName, a.Notes," & vbCrLf
    s = s & "       CCur(0), a.Cost + a.InputVAT, a.EmployeeID" & vbCrLf
    s = s & "FROM FixedAssets AS a" & vbCrLf
    s = s & "WHERE a.SourceType = 'CASHBOX'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT a.DisposalCashBoxID, a.DisposalDate, 'ASSET_SALE', '»Ì⁄ √’· À«» ', a.AssetCode, a.AssetName, a.Notes," & vbCrLf
    s = s & "       a.DisposalProceeds + a.DisposalVAT, CCur(0), a.EmployeeID" & vbCrLf
    s = s & "FROM FixedAssets AS a" & vbCrLf
    s = s & "WHERE a.Status = 'DISPOSED' AND a.DisposalTo = 'CASHBOX' AND a.DisposalProceeds <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT b.CashBoxID, b.OpeningDate, 'OPENING', '—’Ìœ «›  «ÕÌ', '-', b.BoxName, b.Notes," & vbCrLf
    s = s & "       b.OpeningBalance, CCur(0), Null" & vbCrLf
    s = s & "FROM [@CashBoxes] AS b" & vbCrLf
    s = s & "WHERE b.OpeningBalance <> 0" & vbCrLf
    SaveQuery "qryCashMovements", "ﬂ· Õ—ﬂ«  «·‰ﬁœÌ… ›Ì «·Œ“Ì‰… Ê«·’‰«œÌﬁ: œ«Œ· (+) ÊŒ«—Ã (-)", s
End Sub

Private Sub Q_qryCashBoxTotals()
    Dim s As String
    s = "SELECT CashBoxID, Sum(AmountIn) AS BoxIn, Sum(AmountOut) AS BoxOut, Max(MoveDate) AS LastMoveDate" & vbCrLf
    s = s & "FROM qryCashMovements" & vbCrLf
    s = s & "GROUP BY CashBoxID" & vbCrLf
    SaveQuery "qryCashBoxTotals", "≈Ã„«·Ì «·œ«Œ· Ê«·Œ«—Ã ·ﬂ· ’‰œÊﬁ", s
End Sub

Private Sub Q_CashBoxBalanceQuery()
    Dim s As String
    s = "SELECT b.CashBoxID, b.BoxName, b.BoxType," & vbCrLf
    s = s & "       IIf(b.BoxType = 'MAIN', 'Œ“Ì‰… —∆Ì”Ì…', IIf(b.BoxType = 'CUSTODY', '⁄Âœ… „‰œÊ»', '’‰œÊﬁ ﬂ«‘Ì—')) AS BoxTypeName," & vbCrLf
    s = s & "       b.IsActive," & vbCrLf
    s = s & "       CCur(Nz(t.BoxIn, 0)) AS TotalIn, CCur(Nz(t.BoxOut, 0)) AS TotalOut," & vbCrLf
    s = s & "       CCur(Nz(t.BoxIn, 0)) - CCur(Nz(t.BoxOut, 0)) AS Balance, t.LastMoveDate" & vbCrLf
    s = s & "FROM [@CashBoxes] AS b LEFT JOIN qryCashBoxTotals AS t ON b.CashBoxID = t.CashBoxID" & vbCrLf
    s = s & "ORDER BY b.BoxType DESC, b.BoxName" & vbCrLf
    SaveQuery "CashBoxBalanceQuery", "√—’œ… «·Œ“Ì‰… Ê«·’‰«œÌﬁ «·¬‰", s
End Sub

Private Sub Q_CashStatementQuery()
    Dim s As String
    s = "SELECT 1 AS SortKey, m.MoveDate, m.MoveType, m.MoveTypeName, m.DocNumber, m.PartyName, m.Details," & vbCrLf
    s = s & "       b.BoxName, m.AmountIn, m.AmountOut, m.CashBoxID" & vbCrLf
    s = s & "FROM qryCashMovements AS m INNER JOIN [@CashBoxes] AS b ON m.CashBoxID = b.CashBoxID" & vbCrLf
    s = s & "WHERE (QLong('CashBoxID') = 0 OR m.CashBoxID = QLong('CashBoxID')) AND m.MoveDate >= QDate('PeriodStart') AND m.MoveDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 0, QDate('PeriodStart'), 'BALANCE_FWD', '—’Ìœ √Ê· «·„œ…', '-', Null, Null, Null," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(o.AmountIn), 0)) - CCur(Nz(Sum(o.AmountOut), 0)) > 0, CCur(Nz(Sum(o.AmountIn), 0)) - CCur(Nz(Sum(o.AmountOut), 0)), 0)," & vbCrLf
    s = s & "       IIf(CCur(Nz(Sum(o.AmountIn), 0)) - CCur(Nz(Sum(o.AmountOut), 0)) < 0, CCur(Nz(Sum(o.AmountOut), 0)) - CCur(Nz(Sum(o.AmountIn), 0)), 0)," & vbCrLf
    s = s & "       QLong('CashBoxID')" & vbCrLf
    s = s & "FROM qryCashMovements AS o" & vbCrLf
    s = s & "WHERE (QLong('CashBoxID') = 0 OR o.CashBoxID = QLong('CashBoxID')) AND o.MoveDate < QDate('PeriodStart')" & vbCrLf
    s = s & "ORDER BY SortKey, MoveDate" & vbCrLf
    SaveQuery "CashStatementQuery", "Õ—ﬂ… «·Œ“Ì‰… / «·’‰œÊﬁ ·› —…: —’Ìœ √Ê· «·„œ… À„ «·Õ—ﬂ«  (0 = ﬂ· «·’‰«œÌﬁ)", s
End Sub

Private Sub Q_qryCashDays()
    Dim s As String
    s = "SELECT DateValue(m.MoveDate) AS CashDay, Sum(m.AmountIn) AS Receipts, Sum(m.AmountOut) AS Payments," & vbCrLf
    s = s & "       Count(*) AS MoveCount" & vbCrLf
    s = s & "FROM qryCashMovements AS m" & vbCrLf
    s = s & "WHERE (QLong('CashBoxID') = 0 OR m.CashBoxID = QLong('CashBoxID')) AND m.MoveDate >= QDate('PeriodStart') AND m.MoveDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "GROUP BY DateValue(m.MoveDate)" & vbCrLf
    SaveQuery "qryCashDays", "„ﬁ»Ê÷«  Ê„œ›Ê⁄«  ﬂ· ÌÊ„ œ«Œ· «·› —…", s
End Sub

Private Sub Q_qryCashDayOpening()
    Dim s As String
    s = "SELECT d.CashDay, Sum(x.AmountIn - x.AmountOut) AS DayOpening" & vbCrLf
    s = s & "FROM qryCashDays AS d, qryCashMovements AS x" & vbCrLf
    s = s & "WHERE (QLong('CashBoxID') = 0 OR x.CashBoxID = QLong('CashBoxID')) AND x.MoveDate < d.CashDay" & vbCrLf
    s = s & "GROUP BY d.CashDay" & vbCrLf
    SaveQuery "qryCashDayOpening", "—’Ìœ √Ê· ﬂ· ÌÊ„ „‰ √Ì«„ «·Õ—ﬂ… (ﬂ· «·Õ—ﬂ«  ﬁ»· –·ﬂ «·ÌÊ„)", s
End Sub

Private Sub Q_CashDailyQuery()
    Dim s As String
    s = "SELECT d.CashDay, CCur(Nz(o.DayOpening, 0)) AS OpeningBalance, d.Receipts, d.Payments," & vbCrLf
    s = s & "       CCur(Nz(o.DayOpening, 0)) + d.Receipts - d.Payments AS ClosingBalance, d.MoveCount" & vbCrLf
    s = s & "FROM qryCashDays AS d LEFT JOIN qryCashDayOpening AS o ON d.CashDay = o.CashDay" & vbCrLf
    s = s & "ORDER BY d.CashDay" & vbCrLf
    SaveQuery "CashDailyQuery", "Õ—ﬂ… «·Œ“Ì‰… «·ÌÊ„Ì…: —’Ìœ √Ê· «·ÌÊ„ Ê«·„ﬁ»Ê÷«  Ê«·„œ›Ê⁄«  Ê—’Ìœ ¬Œ— «·ÌÊ„", s
End Sub

Private Sub Q_qryCashBoxMoves()
    Dim s As String
    s = "SELECT m.CashBoxID, DateValue(m.MoveDate) AS CashDay, m.MoveDate, m.MoveType, m.MoveTypeName, m.DocNumber," & vbCrLf
    s = s & "       m.PartyName, m.Details, m.AmountIn, m.AmountOut" & vbCrLf
    s = s & "FROM qryCashMovements AS m" & vbCrLf
    s = s & "WHERE (QLong('CashBoxID') = 0 OR m.CashBoxID = QLong('CashBoxID')) AND m.MoveDate >= QDate('PeriodStart') AND m.MoveDate < QDate('PeriodEnd')" & vbCrLf
    SaveQuery "qryCashBoxMoves", "Õ—ﬂ«  «·‰ﬁœÌ… œ«Œ· «·› —… ·ﬂ· ’‰œÊﬁ° »ÌÊ„Â«", s
End Sub

Private Sub Q_qryCashBoxDays()
    Dim s As String
    s = "SELECT d.CashBoxID, d.CashDay" & vbCrLf
    s = s & "FROM qryCashBoxMoves AS d" & vbCrLf
    s = s & "GROUP BY d.CashBoxID, d.CashDay" & vbCrLf
    SaveQuery "qryCashBoxDays", "√Ì«„ «·Õ—ﬂ… ·ﬂ· ’‰œÊﬁ œ«Œ· «·› —…", s
End Sub

Private Sub Q_qryCashBoxDayOpening()
    Dim s As String
    s = "SELECT d.CashBoxID, d.CashDay, Sum(x.AmountIn - x.AmountOut) AS BoxOpening" & vbCrLf
    s = s & "FROM qryCashBoxDays AS d, qryCashMovements AS x" & vbCrLf
    s = s & "WHERE x.CashBoxID = d.CashBoxID AND x.MoveDate < d.CashDay" & vbCrLf
    s = s & "GROUP BY d.CashBoxID, d.CashDay" & vbCrLf
    SaveQuery "qryCashBoxDayOpening", "—’Ìœ √Ê· ﬂ· ÌÊ„ ·ﬂ· ’‰œÊﬁ (ﬂ· Õ—ﬂ« Â ﬁ»· –·ﬂ «·ÌÊ„)", s
End Sub

Private Sub Q_qryCashBoxDayClosings()
    Dim s As String
    s = "SELECT c.CashBoxID, DateValue(c.ClosingDate) AS CashDay, Count(*) AS DayClosings," & vbCrLf
    s = s & "       Sum(c.CountedAmount) AS DayCounted, Sum(c.Difference) AS DayDifference" & vbCrLf
    s = s & "FROM CashClosings AS c" & vbCrLf
    s = s & "GROUP BY c.CashBoxID, DateValue(c.ClosingDate)" & vbCrLf
    SaveQuery "qryCashBoxDayClosings", " ’›Ì«  «·ﬂ«‘Ì— ·ﬂ· ’‰œÊﬁ ›Ì ﬂ· ÌÊ„: ⁄œœÂ« Ê«·‰ﬁœÌ… »«·⁄œ¯ Ê«·›—ﬁ", s
End Sub

Private Sub Q_CashDayBookQuery()
    Dim s As String
    s = "SELECT m.CashBoxID * 100000 + DateDiff('d', QDate('PeriodStart'), m.CashDay) AS DayKey, m.CashBoxID, b.BoxName, m.CashDay," & vbCrLf
    s = s & "       IIf(m.AmountIn > 0, 1, 2) AS SideNo, m.MoveDate, m.MoveType, m.MoveTypeName, m.DocNumber, m.PartyName," & vbCrLf
    s = s & "       m.Details, m.AmountIn, m.AmountOut, CCur(Nz(o.BoxOpening, 0)) AS DayOpening," & vbCrLf
    s = s & "       Nz(k.DayClosings, 0) AS ClosingCount, CCur(Nz(k.DayCounted, 0)) AS CountedTotal," & vbCrLf
    s = s & "       CCur(Nz(k.DayDifference, 0)) AS DifferenceTotal" & vbCrLf
    s = s & "FROM ((qryCashBoxMoves AS m INNER JOIN [@CashBoxes] AS b ON m.CashBoxID = b.CashBoxID)" & vbCrLf
    s = s & "      LEFT JOIN qryCashBoxDayOpening AS o ON (m.CashBoxID = o.CashBoxID AND m.CashDay = o.CashDay))" & vbCrLf
    s = s & "     LEFT JOIN qryCashBoxDayClosings AS k ON (m.CashBoxID = k.CashBoxID AND m.CashDay = k.CashDay)" & vbCrLf
    s = s & "ORDER BY m.CashBoxID, m.CashDay, IIf(m.AmountIn > 0, 1, 2), m.MoveDate" & vbCrLf
    SaveQuery "CashDayBookQuery", "ÌÊ„Ì… «·’‰œÊﬁ «· ›’Ì·Ì…: ·ﬂ· ’‰œÊﬁ ÊÌÊ„ —’Ìœ √Ê· «·ÌÊ„ À„ «·„ﬁ»Ê÷«  À„ «·„’—Ê›« ", s
End Sub

Private Sub Q_CashClosingsQuery()
    Dim s As String
    s = "SELECT c.ClosingID, c.ClosingNumber, c.ClosingDate, b.BoxName, e.EmployeeName, c.PeriodStart," & vbCrLf
    s = s & "       c.OpeningBalance, c.CashIn, c.CashOut, c.ExpectedBalance, c.CountedAmount, c.Difference," & vbCrLf
    s = s & "       IIf(c.Destination = 'MAIN', '«·Œ“Ì‰… «·—∆Ì”Ì…', IIf(c.Destination = 'OWNER', ' ”ÊÌ… „⁄ «·„«·ﬂ'," & vbCrLf
    s = s & "           'Ì»ﬁÏ ›Ì «·’‰œÊﬁ')) AS DestinationName," & vbCrLf
    s = s & "       t.BoxName AS ToBoxName, c.TransferAmount, c.KeptAmount, c.Notes, c.CashBoxID" & vbCrLf
    s = s & "FROM ((CashClosings AS c INNER JOIN [@CashBoxes] AS b ON c.CashBoxID = b.CashBoxID)" & vbCrLf
    s = s & "      INNER JOIN Employees AS e ON c.EmployeeID = e.EmployeeID)" & vbCrLf
    s = s & "     LEFT JOIN [@CashBoxes] AS t ON c.ToCashBoxID = t.CashBoxID" & vbCrLf
    s = s & "WHERE (QLong('CashBoxID') = 0 OR c.CashBoxID = QLong('CashBoxID')) AND c.ClosingDate >= QDate('PeriodStart') AND c.ClosingDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY c.ClosingDate" & vbCrLf
    SaveQuery "CashClosingsQuery", " ’›Ì«  ÌÊ„Ì… «·ﬂ«‘Ì— Œ·«· › —… (0 = ﬂ· «·’‰«œÌﬁ)", s
End Sub

Private Sub Q_qryCashClosingPrint()
    Dim s As String
    s = "SELECT c.ClosingID, c.ClosingNumber, c.ClosingDate, b.BoxName, e.EmployeeName, c.PeriodStart," & vbCrLf
    s = s & "       c.OpeningBalance, c.CashIn, c.CashOut, c.ExpectedBalance, c.CountedAmount, c.Difference," & vbCrLf
    s = s & "       IIf(c.Destination = 'MAIN', '«·Œ“Ì‰… «·—∆Ì”Ì…', IIf(c.Destination = 'OWNER', ' ”ÊÌ… „⁄ «·„«·ﬂ'," & vbCrLf
    s = s & "           'Ì»ﬁÏ ›Ì «·’‰œÊﬁ')) AS DestinationName," & vbCrLf
    s = s & "       t.BoxName AS ToBoxName, c.TransferAmount, c.KeptAmount, c.Notes" & vbCrLf
    s = s & "FROM ((CashClosings AS c INNER JOIN [@CashBoxes] AS b ON c.CashBoxID = b.CashBoxID)" & vbCrLf
    s = s & "      INNER JOIN Employees AS e ON c.EmployeeID = e.EmployeeID)" & vbCrLf
    s = s & "     LEFT JOIN [@CashBoxes] AS t ON c.ToCashBoxID = t.CashBoxID" & vbCrLf
    SaveQuery "qryCashClosingPrint", "»Ì«‰«  ÿ»«⁄…  ’›Ì… «·ﬂ«‘Ì—", s
End Sub

Private Sub Q_qryCashVoucherPrint()
    Dim s As String
    s = "SELECT v.CashVoucherID AS DocID, v.VoucherNumber, v.VoucherDate, v.VoucherType," & vbCrLf
    s = s & "       IIf(v.VoucherType = 'IN', '”‰œ ﬁ»÷ ‰ﬁœÌ…', IIf(v.VoucherType = 'OUT', '”‰œ ’—› ‰ﬁœÌ…'," & vbCrLf
    s = s & "           '”‰œ  ÕÊÌ· ‰ﬁœÌ…')) AS VoucherTitle," & vbCrLf
    s = s & "       IIf(v.Category = 'OWNER', IIf(v.VoucherType = 'IN', '≈Ìœ«⁄ „‰ «·„«·ﬂ', ' ”ÊÌ… „⁄ «·„«·ﬂ')," & vbCrLf
    s = s & "           IIf(v.Category = 'EXPENSE', '„’—Ê›', IIf(v.Category = 'ADVANCE', '”·›… „ÊŸ›'," & vbCrLf
    s = s & "           IIf(v.Category = 'SHORTAGE', '⁄Ã“ ›Ì «·’‰œÊﬁ', IIf(v.Category = 'OVERAGE', '“Ì«œ… ›Ì «·’‰œÊﬁ'," & vbCrLf
    s = s & "           IIf(v.Category = 'TRANSFER', ' ÕÊÌ· »Ì‰ «·’‰«œÌﬁ', '√Œ—Ï')))))) AS CategoryName," & vbCrLf
    s = s & "       b.BoxName, t.BoxName AS ToBoxName, v.Amount, v.PartyName, v.Description," & vbCrLf
    s = s & "       x.ExpenseTypeName, e.EmployeeName" & vbCrLf
    s = s & "FROM ((((CashVouchers AS v INNER JOIN [@CashBoxes] AS b ON v.CashBoxID = b.CashBoxID)" & vbCrLf
    s = s & "        INNER JOIN Employees AS e ON v.EmployeeID = e.EmployeeID)" & vbCrLf
    s = s & "       LEFT JOIN [@CashBoxes] AS t ON v.ToCashBoxID = t.CashBoxID)" & vbCrLf
    s = s & "      LEFT JOIN Expenses AS ex ON v.ExpenseID = ex.ExpenseID)" & vbCrLf
    s = s & "     LEFT JOIN [@ExpenseTypes] AS x ON ex.ExpenseTypeID = x.ExpenseTypeID" & vbCrLf
    SaveQuery "qryCashVoucherPrint", "»Ì«‰«  ÿ»«⁄… ”‰œ«  ﬁ»÷ Ê’—› Ê ÕÊÌ· «·‰ﬁœÌ…", s
End Sub

Private Sub Q_qrySaleCost()
    Dim s As String
    s = "SELECT SalesInvoiceID, Sum(Quantity * UnitCost) AS SaleCost" & vbCrLf
    s = s & "FROM SalesInvoiceDetails" & vbCrLf
    s = s & "GROUP BY SalesInvoiceID" & vbCrLf
    SaveQuery "qrySaleCost", " ﬂ·›… ﬂ· ›« Ê—… »Ì⁄", s
End Sub

Private Sub Q_qryReturnCost()
    Dim s As String
    s = "SELECT SalesReturnID, Sum(IIf(ReturnToStock, Quantity * UnitCost, 0)) AS ReturnCost" & vbCrLf
    s = s & "FROM SalesReturnDetails" & vbCrLf
    s = s & "GROUP BY SalesReturnID" & vbCrLf
    SaveQuery "qryReturnCost", " ﬂ·›… „« ⁄«œ ··„Œ“Ê‰ „‰ ﬂ· „— Ã⁄ »Ì⁄", s
End Sub

Private Sub Q_qryStockCountValue()
    Dim s As String
    s = "SELECT ReferenceID AS StockCountID, Max(ReferenceNumber) AS CountNumber, Max(TransactionDate) AS CountDate," & vbCrLf
    s = s & "       Max(WarehouseID) AS CountWarehouse, Sum(Quantity * UnitCost) AS CountValue" & vbCrLf
    s = s & "FROM InventoryTransactions" & vbCrLf
    s = s & "WHERE ReferenceType = 'STOCK_COUNT'" & vbCrLf
    s = s & "GROUP BY ReferenceID" & vbCrLf
    SaveQuery "qryStockCountValue", "ﬁÌ„… ›—Êﬁ«  ﬂ· Ã—œ „ı—Õ¯·", s
End Sub

Private Sub Q_qryStockTransferValue()
    Dim s As String
    s = "SELECT StockTransferID, Sum(CCur(Quantity * UnitCost)) AS TransferValue" & vbCrLf
    s = s & "FROM StockTransferLines" & vbCrLf
    s = s & "GROUP BY StockTransferID" & vbCrLf
    SaveQuery "qryStockTransferValue", "ﬁÌ„… ﬂ·  ÕÊÌ· »Ì‰ «·„Œ«“‰ » ﬂ·›… «· —ÕÌ·", s
End Sub

Private Sub Q_qryStockNoteValue()
    Dim s As String
    s = "SELECT StockNoteID, Sum(Quantity * UnitCost) AS NoteValue" & vbCrLf
    s = s & "FROM StockNoteLines" & vbCrLf
    s = s & "GROUP BY StockNoteID" & vbCrLf
    SaveQuery "qryStockNoteValue", "ﬁÌ„… ﬂ· ≈–‰  ”·Ì„ √Ê «” ·«„ » ﬂ·› Â", s
End Sub

Private Sub Q_qryInvoicedNotes()
    Dim s As String
    s = "SELECT n.StockNoteID, n.SalesInvoiceID, n.PurchaseInvoiceID, v.NoteValue" & vbCrLf
    s = s & "FROM StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID" & vbCrLf
    s = s & "WHERE n.Status = 'INVOICED'" & vbCrLf
    SaveQuery "qryInvoicedNotes", "«·√–Ê‰«  «· Ì ’œ—  „‰Â« ›Ê« Ì—: ›« Ê—… «·»Ì⁄ √Ê «·‘—«¡ ÊﬁÌ„… «·≈–‰", s
End Sub

Private Sub Q_NotesNotInvoicedQuery()
    Dim s As String
    s = "SELECT n.StockNoteID, n.NoteNumber, n.NoteType, n.NoteDate, n.WarehouseID, w.WarehouseName," & vbCrLf
    s = s & "       IIf(n.NoteType = 'DELIVERY', c.CustomerName, s.SupplierName) AS PartyName, v.NoteValue," & vbCrLf
    s = s & "       DateDiff('d', n.NoteDate, Date()) AS DaysOpen, n.Notes" & vbCrLf
    s = s & "FROM (((StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID)" & vbCrLf
    s = s & "       INNER JOIN [@Warehouses] AS w ON n.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "      LEFT JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "     LEFT JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE n.Status = 'POSTED'" & vbCrLf
    s = s & "ORDER BY n.NoteDate" & vbCrLf
    SaveQuery "NotesNotInvoicedQuery", "√–Ê‰«  «· ”·Ì„ Ê«·«” ·«„ «·„—Õ¯·… «· Ì ·„  ’œ— ›Ê« Ì—Â« »⁄œ", s
End Sub

Private Sub Q_qryOrderLineNotes()
    Dim s As String
    s = "SELECT nl.SalesOrderLineID, Sum(nl.Quantity) AS NoteQty," & vbCrLf
    s = s & "       Sum(IIf(n.Status = 'INVOICED', nl.Quantity, 0)) AS InvQty" & vbCrLf
    s = s & "FROM StockNoteLines AS nl INNER JOIN StockNotes AS n ON nl.StockNoteID = n.StockNoteID" & vbCrLf
    s = s & "WHERE n.Status <> 'DRAFT' AND nl.SalesOrderLineID Is Not Null" & vbCrLf
    s = s & "GROUP BY nl.SalesOrderLineID" & vbCrLf
    SaveQuery "qryOrderLineNotes", "„« ”ı·ˆ¯„ Ê„« ›ıÊ — „‰ ﬂ· ”ÿ— ÿ·»Ì…: √”ÿ— √–Ê‰«  «· ”·Ì„ «·„—Õ¯·… «·„— »ÿ… »Â (docs/62)", s
End Sub

Private Sub Q_qrySalesOrderLineStatus()
    Dim s As String
    s = "SELECT l.SalesOrderLineID, l.SalesOrderID, l.ProductID, o.WarehouseID, o.CustomerID, o.Status AS OrderStatus," & vbCrLf
    s = s & "       l.Quantity, l.UnitPrice, Nz(d.NoteQty, 0) AS DeliveredQty, Nz(d.InvQty, 0) AS InvoicedQty," & vbCrLf
    s = s & "       IIf(l.Quantity > Nz(d.NoteQty, 0), l.Quantity - Nz(d.NoteQty, 0), 0) AS RemainingQty" & vbCrLf
    s = s & "FROM (SalesOrderLines AS l INNER JOIN SalesOrders AS o ON l.SalesOrderID = o.SalesOrderID)" & vbCrLf
    s = s & "     LEFT JOIN qryOrderLineNotes AS d ON l.SalesOrderLineID = d.SalesOrderLineID" & vbCrLf
    SaveQuery "qrySalesOrderLineStatus", "ﬂ· ”ÿ— ÿ·»Ì…: «·„ÿ·Ê» Ê«·„ı”·Û¯„ Ê«·„›Ê — Ê«·»«ﬁÌ° Ê„Œ“‰ «·ÿ·»Ì… ÊÕ«· Â«", s
End Sub

Private Sub Q_qryReservedStock()
    Dim s As String
    s = "SELECT ProductID, WarehouseID, Sum(RemainingQty) AS ReservedQty" & vbCrLf
    s = s & "FROM qrySalesOrderLineStatus" & vbCrLf
    s = s & "WHERE OrderStatus In ('APPROVED', 'PREPARING', 'PARTIAL') AND RemainingQty > 0" & vbCrLf
    s = s & "GROUP BY ProductID, WarehouseID" & vbCrLf
    SaveQuery "qryReservedStock", "«·ﬂ„Ì… «·„ÕÃÊ“… ·ﬂ· ’‰› ›Ì ﬂ· „Œ“‰: »«ﬁÌ «·ÿ·»Ì«  «·„⁄ „œ… «· Ì ·„  ı”·Û¯„", s
End Sub

Private Sub Q_ReservedStockQuery()
    Dim s As String
    s = "SELECT r.WarehouseID, w.WarehouseName, p.ProductID, p.ProductCode, p.ProductName," & vbCrLf
    s = s & "       Nz(q.StockQty, 0) AS OnHandQty, r.ReservedQty, Nz(q.StockQty, 0) - r.ReservedQty AS FreeQty" & vbCrLf
    s = s & "FROM ((qryReservedStock AS r INNER JOIN [@Warehouses] AS w ON r.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "      INNER JOIN Products AS p ON r.ProductID = p.ProductID)" & vbCrLf
    s = s & "     LEFT JOIN qryWarehouseStock AS q ON (r.ProductID = q.ProductID AND r.WarehouseID = q.WarehouseID)" & vbCrLf
    s = s & "ORDER BY w.WarehouseName, p.ProductName" & vbCrLf
    SaveQuery "ReservedStockQuery", "«·√’‰«› «·„ÕÃÊ“… ·ÿ·»Ì«  «·⁄„·«¡: «·—’Ìœ Ê«·„ÕÃÊ“ Ê«·„ «Õ ··»Ì⁄ ›Ì ﬂ· „Œ“‰", s
End Sub

Private Sub Q_PendingOrdersQuery()
    Dim s As String
    s = "SELECT o.SalesOrderID, o.OrderNumber, o.OrderDate, o.RequiredDate, o.CustomerID, c.CustomerName, r.RepName," & vbCrLf
    s = s & "       o.WarehouseID, w.WarehouseName, p.ProductCode, p.ProductName, s.Quantity, s.DeliveredQty, s.RemainingQty," & vbCrLf
    s = s & "       s.RemainingQty * s.UnitPrice AS RemainingValue," & vbCrLf
    s = s & "       IIf(o.Status = 'PARTIAL', '„ı”·Û¯„… Ã“∆Ì«', IIf(o.Status = 'PREPARING', 'ﬁÌœ «· ÃÂÌ“', '„⁄ „œ…')) AS StatusName," & vbCrLf
    s = s & "       IIf(o.RequiredDate Is Null, 0, IIf(Date() > o.RequiredDate, DateDiff('d', o.RequiredDate, Date()), 0)) AS DaysLate" & vbCrLf
    s = s & "FROM ((((qrySalesOrderLineStatus AS s INNER JOIN SalesOrders AS o ON s.SalesOrderID = o.SalesOrderID)" & vbCrLf
    s = s & "        INNER JOIN [@Customers] AS c ON o.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "       INNER JOIN [@Warehouses] AS w ON o.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "      INNER JOIN Products AS p ON s.ProductID = p.ProductID)" & vbCrLf
    s = s & "     LEFT JOIN [@SalesReps] AS r ON o.SalesRepID = r.SalesRepID" & vbCrLf
    s = s & "WHERE o.Status In ('APPROVED', 'PREPARING', 'PARTIAL') AND s.RemainingQty > 0" & vbCrLf
    s = s & "ORDER BY o.OrderDate, o.OrderNumber" & vbCrLf
    SaveQuery "PendingOrdersQuery", "√”ÿ— ÿ·»Ì«  «·⁄„·«¡ «·„› ÊÕ… «· Ì ·„  ı”·Û¯„ ﬂ·Â«: «·»«ﬁÌ ÊﬁÌ„ Â Ê«· √ŒÌ— ⁄‰ «·„Ê⁄œ", s
End Sub

Private Sub Q_qryPurchaseOrderLineNotes()
    Dim s As String
    s = "SELECT nl.PurchaseOrderLineID, Sum(nl.Quantity) AS NoteQty," & vbCrLf
    s = s & "       Sum(IIf(n.Status = 'INVOICED', nl.Quantity, 0)) AS InvQty" & vbCrLf
    s = s & "FROM StockNoteLines AS nl INNER JOIN StockNotes AS n ON nl.StockNoteID = n.StockNoteID" & vbCrLf
    s = s & "WHERE n.Status <> 'DRAFT' AND nl.PurchaseOrderLineID Is Not Null" & vbCrLf
    s = s & "GROUP BY nl.PurchaseOrderLineID" & vbCrLf
    SaveQuery "qryPurchaseOrderLineNotes", "„« «” ı·„ Ê„« ›ıÊ — „‰ ﬂ· ”ÿ— √„— ‘—«¡: √”ÿ— √–Ê‰«  «·«” ·«„ «·„—Õ¯·… «·„— »ÿ… »Â (docs/74)", s
End Sub

Private Sub Q_qryPurchaseOrderLineStatus()
    Dim s As String
    s = "SELECT l.PurchaseOrderLineID, l.PurchaseOrderID, l.ProductID, o.WarehouseID, o.SupplierID, o.Status AS OrderStatus," & vbCrLf
    s = s & "       l.Quantity, l.UnitCost, Nz(d.NoteQty, 0) AS ReceivedQty, Nz(d.InvQty, 0) AS InvoicedQty," & vbCrLf
    s = s & "       IIf(l.Quantity > Nz(d.NoteQty, 0), l.Quantity - Nz(d.NoteQty, 0), 0) AS RemainingQty" & vbCrLf
    s = s & "FROM (PurchaseOrderLines AS l INNER JOIN PurchaseOrders AS o ON l.PurchaseOrderID = o.PurchaseOrderID)" & vbCrLf
    s = s & "     LEFT JOIN qryPurchaseOrderLineNotes AS d ON l.PurchaseOrderLineID = d.PurchaseOrderLineID" & vbCrLf
    SaveQuery "qryPurchaseOrderLineStatus", "ﬂ· ”ÿ— √„— ‘—«¡: «·„ÿ·Ê» Ê«·„” ·„ Ê«·„›Ê — Ê«·»«ﬁÌ° Ê„Œ“‰ «·√„— Ê„Ê—œÂ ÊÕ«· Â", s
End Sub

Private Sub Q_qryOnOrderStock()
    Dim s As String
    s = "SELECT ProductID, Sum(RemainingQty) AS OpenQty" & vbCrLf
    s = s & "FROM qryPurchaseOrderLineStatus" & vbCrLf
    s = s & "WHERE OrderStatus In ('APPROVED', 'PARTIAL') AND RemainingQty > 0" & vbCrLf
    s = s & "GROUP BY ProductID" & vbCrLf
    SaveQuery "qryOnOrderStock", "«·ﬂ„Ì…  Õ  «·ÿ·» ·ﬂ· ’‰›: »«ﬁÌ √Ê«„— «·‘—«¡ «·„⁄ „œ… «· Ì ·„  ı” ·„", s
End Sub

Private Sub Q_PurchaseSuggestQuery()
    Dim s As String
    s = "SELECT p.ProductID, p.ProductCode, p.ProductName, p.SupplierID, s.SupplierName, p.CurrentQuantity," & vbCrLf
    s = s & "       Nz(o.OpenQty, 0) AS OnOrderQty, p.MinimumQuantity, p.ReorderQuantity," & vbCrLf
    s = s & "       IIf(p.ReorderQuantity > 0, p.ReorderQuantity," & vbCrLf
    s = s & "           2 * p.MinimumQuantity - p.CurrentQuantity - Nz(o.OpenQty, 0)) AS SuggestQty," & vbCrLf
    s = s & "       p.PurchasePrice," & vbCrLf
    s = s & "       IIf(p.ReorderQuantity > 0, p.ReorderQuantity," & vbCrLf
    s = s & "           2 * p.MinimumQuantity - p.CurrentQuantity - Nz(o.OpenQty, 0)) * p.PurchasePrice AS SuggestValue" & vbCrLf
    s = s & "FROM (Products AS p LEFT JOIN qryOnOrderStock AS o ON p.ProductID = o.ProductID)" & vbCrLf
    s = s & "     LEFT JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE p.IsActive <> 0 AND p.TrackStock <> 0 AND p.MinimumQuantity > 0" & vbCrLf
    s = s & "  AND p.CurrentQuantity + Nz(o.OpenQty, 0) <= p.MinimumQuantity" & vbCrLf
    s = s & "ORDER BY s.SupplierName, p.ProductName" & vbCrLf
    SaveQuery "PurchaseSuggestQuery", "«ﬁ —«Õ «·‘—«¡: «·√’‰«› «· Ì Ê’· —’ÌœÂ« „⁄ „«  Õ  «·ÿ·» ≈·Ï Õœ ≈⁄«œ… «·ÿ·»° Ê«·ﬂ„Ì… «·„ﬁ —Õ… (docs/74)", s
End Sub

Private Sub Q_PendingPurchaseOrdersQuery()
    Dim s As String
    s = "SELECT o.PurchaseOrderID, o.OrderNumber, o.OrderDate, o.ExpectedDate, o.SupplierID, s.SupplierName," & vbCrLf
    s = s & "       o.WarehouseID, w.WarehouseName, p.ProductCode, p.ProductName, l.Quantity, l.ReceivedQty, l.RemainingQty," & vbCrLf
    s = s & "       l.RemainingQty * l.UnitCost AS RemainingValue," & vbCrLf
    s = s & "       IIf(o.Status = 'PARTIAL', '„” ·„ Ã“∆Ì«', '„⁄ „œ') AS StatusName," & vbCrLf
    s = s & "       IIf(o.ExpectedDate Is Null, 0, IIf(Date() > o.ExpectedDate, DateDiff('d', o.ExpectedDate, Date()), 0)) AS DaysLate" & vbCrLf
    s = s & "FROM (((qryPurchaseOrderLineStatus AS l INNER JOIN PurchaseOrders AS o ON l.PurchaseOrderID = o.PurchaseOrderID)" & vbCrLf
    s = s & "       INNER JOIN [@Suppliers] AS s ON o.SupplierID = s.SupplierID)" & vbCrLf
    s = s & "      INNER JOIN [@Warehouses] AS w ON o.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "     INNER JOIN Products AS p ON l.ProductID = p.ProductID" & vbCrLf
    s = s & "WHERE o.Status In ('APPROVED', 'PARTIAL') AND l.RemainingQty > 0" & vbCrLf
    s = s & "ORDER BY o.OrderDate, o.OrderNumber" & vbCrLf
    SaveQuery "PendingPurchaseOrdersQuery", "√”ÿ— √Ê«„— «·‘—«¡ «·„› ÊÕ… «· Ì ·„  ı” ·„ ﬂ·Â«: «·»«ﬁÌ ÊﬁÌ„ Â Ê«· √ŒÌ— ⁄‰ «·„Ê⁄œ", s
End Sub

Private Sub Q_QuotationListQuery()
    Dim s As String
    s = "SELECT q.QuotationID, q.QuotationNumber, q.QuoteDate, q.ValidUntil, q.CustomerID, c.CustomerName, q.Status," & vbCrLf
    s = s & "       q.TotalAmount," & vbCrLf
    s = s & "       IIf(q.Status = 'DRAFT', '„”Êœ…', IIf(q.Status = 'ISSUED', IIf(q.ValidUntil < Date(), '„‰ ÂÌ', '’«œ—')," & vbCrLf
    s = s & "           IIf(q.Status = 'ORDERED', ' ÕÊ¯· ≈·Ï ÿ·»Ì…', IIf(q.Status = 'INVOICED', ' ÕÊ¯· ≈·Ï ›« Ê—…'," & vbCrLf
    s = s & "           '—›÷Â «·⁄„Ì·')))) AS StatusName," & vbCrLf
    s = s & "       IIf(q.Status = 'ORDERED', o.OrderNumber, IIf(q.Status = 'INVOICED', i.InvoiceNumber, '')) AS ConvertedNumber," & vbCrLf
    s = s & "       IIf(q.Status = 'ORDERED' Or q.Status = 'INVOICED', 1, 0) AS IsConverted" & vbCrLf
    s = s & "FROM ((Quotations AS q INNER JOIN [@Customers] AS c ON q.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "      LEFT JOIN SalesOrders AS o ON q.SalesOrderID = o.SalesOrderID)" & vbCrLf
    s = s & "     LEFT JOIN SalesInvoices AS i ON q.SalesInvoiceID = i.SalesInvoiceID" & vbCrLf
    s = s & "ORDER BY q.QuoteDate, q.QuotationNumber" & vbCrLf
    SaveQuery "QuotationListQuery", "⁄—Ê÷ «·√”⁄«— ··⁄„·«¡: ﬁÌ„ Â« Ê’·«ÕÌ Â« ÊÕ«· Â« Ê„«  ÕÊ¯·  ≈·ÌÂ (docs/75)", s
End Sub

Private Sub Q_qryQuotationPrint()
    Dim s As String
    s = "SELECT q.QuotationID, q.QuotationNumber, q.QuoteDate, q.ValidUntil, q.Status, q.SubTotal, q.Tax AS DocTax," & vbCrLf
    s = s & "       q.TotalAmount, q.Terms, q.Notes, c.CustomerName, c.VATNumber AS CustomerVAT, c.Mobile AS CustomerMobile," & vbCrLf
    s = s & "       e.EmployeeName, l.QuotationLineID, p.ProductCode, p.ProductName, u.UnitName, l.Quantity, l.UnitPrice," & vbCrLf
    s = s & "       l.NetAmount, l.Tax AS LineTax, l.LineTotal" & vbCrLf
    s = s & "FROM ((((Quotations AS q INNER JOIN QuotationLines AS l ON q.QuotationID = l.QuotationID)" & vbCrLf
    s = s & "        INNER JOIN Products AS p ON l.ProductID = p.ProductID)" & vbCrLf
    s = s & "       INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)" & vbCrLf
    s = s & "      INNER JOIN [@Customers] AS c ON q.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "     INNER JOIN Employees AS e ON q.EmployeeID = e.EmployeeID" & vbCrLf
    SaveQuery "qryQuotationPrint", "»Ì«‰«  ÿ»«⁄… ⁄—÷ «·”⁄— (”ÿ— ·ﬂ· ’‰›° docs/75)", s
End Sub

Private Sub Q_qryRepDayStock()
    Dim s As String
    s = "SELECT d.RepDayID," & vbCrLf
    s = s & "       Sum(IIf(t.ReferenceType = 'TRANSFER' AND t.Quantity > 0, t.Quantity * t.UnitCost, 0)) AS LoadedVal," & vbCrLf
    s = s & "       Sum(IIf(t.ReferenceType = 'TRANSFER' AND t.Quantity < 0, -t.Quantity * t.UnitCost, 0)) AS UnloadedVal," & vbCrLf
    s = s & "       Sum(IIf(t.ReferenceType = 'SALE', -t.Quantity * t.UnitCost, 0)) AS SoldVal," & vbCrLf
    s = s & "       Sum(IIf(t.ReferenceType = 'SALES_RETURN', t.Quantity * t.UnitCost, 0)) AS ReturnedVal," & vbCrLf
    s = s & "       Sum(IIf(t.ReferenceType = 'STOCK_COUNT', t.Quantity * t.UnitCost, 0)) AS CountDiffVal" & vbCrLf
    s = s & "FROM RepDays AS d, InventoryTransactions AS t" & vbCrLf
    s = s & "WHERE t.WarehouseID = d.WarehouseID AND t.TransactionDate >= d.OpenedAt AND (d.SettledAt Is Null OR t.TransactionDate <= d.SettledAt)" & vbCrLf
    s = s & "GROUP BY d.RepDayID" & vbCrLf
    SaveQuery "qryRepDayStock", "Õ—ﬂ… „Œ“‰ ”Ì«—… «·„‰œÊ» ›Ì ÌÊ„Â »«· ﬂ·›…: «·„Õ„Û¯· Ê«·„›—Û¯€ Ê«·„»«⁄ Ê«·„— Ã⁄ Ê›—ﬁ «·Ã—œ (docs/63)", s
End Sub

Private Sub Q_qryRepDaySales()
    Dim s As String
    s = "SELECT d.RepDayID, Count(s.SalesInvoiceID) AS InvCount, Sum(s.TotalAmount) AS SalesAmt," & vbCrLf
    s = s & "       Sum(IIf(s.CashBoxID = d.CashBoxID, s.PaidAmount, 0)) AS CashSalesAmt" & vbCrLf
    s = s & "FROM RepDays AS d, SalesInvoices AS s" & vbCrLf
    s = s & "WHERE s.WarehouseID = d.WarehouseID AND s.InvoiceDate >= d.OpenedAt AND (d.SettledAt Is Null OR s.InvoiceDate <= d.SettledAt)" & vbCrLf
    s = s & "GROUP BY d.RepDayID" & vbCrLf
    SaveQuery "qryRepDaySales", "›Ê« Ì— «·»Ì⁄ „‰ ”Ì«—… «·„‰œÊ» ›Ì ÌÊ„Â: «·⁄œœ Ê«·ﬁÌ„… Ê„« ﬁı»÷ ‰ﬁœ« ›Ì ’‰œÊﬁ «·⁄Âœ…", s
End Sub

Private Sub Q_qryRepDayReturns()
    Dim s As String
    s = "SELECT d.RepDayID, Sum(r.TotalAmount) AS ReturnsAmt," & vbCrLf
    s = s & "       Sum(IIf(r.CashBoxID = d.CashBoxID, r.RefundedAmount, 0)) AS RefundsAmt" & vbCrLf
    s = s & "FROM RepDays AS d, SalesReturns AS r" & vbCrLf
    s = s & "WHERE r.WarehouseID = d.WarehouseID AND r.ReturnDate >= d.OpenedAt AND (d.SettledAt Is Null OR r.ReturnDate <= d.SettledAt)" & vbCrLf
    s = s & "GROUP BY d.RepDayID" & vbCrLf
    SaveQuery "qryRepDayReturns", "„— Ã⁄«  «·„»Ì⁄«  ≈·Ï ”Ì«—… «·„‰œÊ» ›Ì ÌÊ„Â° Ê„« —ıœ¯ ‰ﬁœ« „‰ ’‰œÊﬁ «·⁄Âœ…", s
End Sub

Private Sub Q_qryRepDayCollections()
    Dim s As String
    s = "SELECT d.RepDayID, Count(p.PaymentID) AS PayCount, Sum(p.Amount) AS CollectedAmt" & vbCrLf
    s = s & "FROM RepDays AS d, CustomerPayments AS p" & vbCrLf
    s = s & "WHERE p.CashBoxID = d.CashBoxID AND p.PaymentDate >= d.OpenedAt AND (d.SettledAt Is Null OR p.PaymentDate <= d.SettledAt)" & vbCrLf
    s = s & "GROUP BY d.RepDayID" & vbCrLf
    SaveQuery "qryRepDayCollections", "”‰œ«  «·ﬁ»÷ „‰ «·⁄„·«¡ ›Ì ’‰œÊﬁ ⁄Âœ… «·„‰œÊ» ›Ì ÌÊ„Â", s
End Sub

Private Sub Q_RepDaySummaryQuery()
    Dim s As String
    s = "SELECT d.RepDayID, d.DayNumber, d.DayDate, d.SalesRepID, r.RepName, d.WarehouseID, w.WarehouseName, d.CashBoxID," & vbCrLf
    s = s & "       b.BoxName, d.Status, IIf(d.Status = 'OPEN', '„› ÊÕ', ' „   ”ÊÌ Â') AS StatusName," & vbCrLf
    s = s & "       Nz(k.LoadedVal, 0) AS LoadedValue, Nz(k.SoldVal, 0) AS SoldCost, Nz(k.ReturnedVal, 0) AS ReturnedCost," & vbCrLf
    s = s & "       Nz(k.UnloadedVal, 0) AS UnloadedValue, Nz(k.CountDiffVal, 0) AS CountDiffValue," & vbCrLf
    s = s & "       Nz(s.InvCount, 0) AS InvoiceCount, Nz(s.SalesAmt, 0) AS SalesTotal, Nz(s.CashSalesAmt, 0) AS CashSales," & vbCrLf
    s = s & "       Nz(t.ReturnsAmt, 0) AS ReturnsTotal, Nz(t.RefundsAmt, 0) AS CashRefunds," & vbCrLf
    s = s & "       Nz(p.CollectedAmt, 0) AS Collections, c.ExpectedBalance AS CashExpected, c.CountedAmount AS CashCounted," & vbCrLf
    s = s & "       c.Difference AS CashDifference, c.TransferAmount AS CashHandedOver, d.ClosingID, d.GoodsShortage" & vbCrLf
    s = s & "FROM (((((((RepDays AS d INNER JOIN [@SalesReps] AS r ON d.SalesRepID = r.SalesRepID)" & vbCrLf
    s = s & "            INNER JOIN [@Warehouses] AS w ON d.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "           INNER JOIN [@CashBoxes] AS b ON d.CashBoxID = b.CashBoxID)" & vbCrLf
    s = s & "          LEFT JOIN qryRepDayStock AS k ON d.RepDayID = k.RepDayID)" & vbCrLf
    s = s & "         LEFT JOIN qryRepDaySales AS s ON d.RepDayID = s.RepDayID)" & vbCrLf
    s = s & "        LEFT JOIN qryRepDayReturns AS t ON d.RepDayID = t.RepDayID)" & vbCrLf
    s = s & "       LEFT JOIN qryRepDayCollections AS p ON d.RepDayID = p.RepDayID)" & vbCrLf
    s = s & "      LEFT JOIN CashClosings AS c ON d.ClosingID = c.ClosingID" & vbCrLf
    s = s & "ORDER BY d.DayDate, d.DayNumber" & vbCrLf
    SaveQuery "RepDaySummaryQuery", " ”ÊÌ… ÌÊ„ «·„‰œÊ»: «·»÷«⁄… («·„Õ„Û¯· Ê«·„»«⁄ Ê«·„— Ã⁄ Ê«·„›—Û¯€ Ê›—ﬁ «·Ã—œ) Ê«·‰ﬁœÌ… («·„»Ì⁄«  Ê«· Õ’Ì· Ê«·„ Êﬁ⁄ Ê«·›⁄·Ì Ê«·›—ﬁ)", s
End Sub

Private Sub Q_RepVisitListQuery()
    Dim s As String
    s = "SELECT v.RepVisitID, v.VisitDate, v.SalesRepID, r.RepName, v.CustomerID, c.CustomerName, v.StopOrder, v.IsPlanned," & vbCrLf
    s = s & "       IIf(v.IsPlanned, '„‰ Œÿ «·”Ì—', 'Œ«—Ã «·Œÿ') AS PlanName, v.Result," & vbCrLf
    s = s & "       IIf(v.Result = 'PENDING', '·„   „', IIf(v.Result = 'ORDER', 'ÿ·»Ì…', IIf(v.Result = 'SALE', '»Ì⁄'," & vbCrLf
    s = s & "       IIf(v.Result = 'PAYMENT', ' Õ’Ì·', IIf(v.Result = 'NO_SALE', '»·« ‰ ÌÃ…', '«·„Õ· „€·ﬁ'))))) AS ResultName," & vbCrLf
    s = s & "       v.VisitedAt, v.Notes" & vbCrLf
    s = s & "FROM (RepVisits AS v INNER JOIN [@SalesReps] AS r ON v.SalesRepID = r.SalesRepID)" & vbCrLf
    s = s & "     INNER JOIN [@Customers] AS c ON v.CustomerID = c.CustomerID" & vbCrLf
    SaveQuery "RepVisitListQuery", "“Ì«—«  «·„‰œÊ»Ì‰: «·„Œÿÿ… „‰ Œÿ «·”Ì— ÊŒ«—ÃÂ Ê‰ ÌÃ… ﬂ· “Ì«—… (docs/64)", s
End Sub

Private Sub Q_RouteExecutionQuery()
    Dim s As String
    s = "SELECT v.VisitDate, v.SalesRepID, r.RepName, Count(*) AS VisitCount," & vbCrLf
    s = s & "       Sum(IIf(v.IsPlanned, 1, 0)) AS PlannedCount," & vbCrLf
    s = s & "       Sum(IIf(v.Result <> 'PENDING', 1, 0)) AS DoneCount," & vbCrLf
    s = s & "       Sum(IIf(v.Result = 'PENDING', 1, 0)) AS MissedCount," & vbCrLf
    s = s & "       Sum(IIf(v.Result = 'ORDER', 1, 0)) AS OrderCount," & vbCrLf
    s = s & "       Sum(IIf(v.Result = 'SALE', 1, 0)) AS SaleCount," & vbCrLf
    s = s & "       Sum(IIf(v.Result = 'PAYMENT', 1, 0)) AS PaymentCount," & vbCrLf
    s = s & "       Sum(IIf(v.Result = 'NO_SALE', 1, 0)) AS NoSaleCount," & vbCrLf
    s = s & "       Sum(IIf(v.Result = 'CLOSED', 1, 0)) AS ClosedCount," & vbCrLf
    s = s & "       Sum(IIf(v.Result <> 'PENDING', 1.0, 0)) / Count(*) AS DoneRate" & vbCrLf
    s = s & "FROM RepVisits AS v INNER JOIN [@SalesReps] AS r ON v.SalesRepID = r.SalesRepID" & vbCrLf
    s = s & "GROUP BY v.VisitDate, v.SalesRepID, r.RepName" & vbCrLf
    SaveQuery "RouteExecutionQuery", " ‰›Ì– Œÿ «·”Ì— ·ﬂ· „‰œÊ» ÊÌÊ„: «·„Œÿÿ Ê«·„‰›– Ê«·›«∆  Ê‰ «∆Ã «·“Ì«—«  (docs/64)", s
End Sub

Private Sub Q_PriceListQuery()
    Dim s As String
    s = "SELECT i.PriceListItemID, l.PriceListID, l.ListName, p.ProductCode, p.ProductName," & vbCrLf
    s = s & "       IIf(i.UnitID Is Null, u.UnitName, v.UnitName) AS PriceUnit, i.UnitPrice," & vbCrLf
    s = s & "       IIf(i.UnitID Is Null, p.SellingPrice," & vbCrLf
    s = s & "           IIf(CCur(Nz(pu.SellingPrice, 0)) > 0, pu.SellingPrice, p.SellingPrice * CCur(Nz(pu.UnitFactor, 1)))) AS UsualPrice," & vbCrLf
    s = s & "       i.ValidFrom, i.ValidTo," & vbCrLf
    s = s & "       IIf(i.ValidTo < Date(), '«‰ ÂÏ ”—Ì«‰Â', IIf(i.ValidFrom > Date(), '·„ Ì»œ√ »⁄œ', '”«—Ì')) AS StatusName" & vbCrLf
    s = s & "FROM ((((PriceListItems AS i INNER JOIN [@PriceLists] AS l ON i.PriceListID = l.PriceListID)" & vbCrLf
    s = s & "      INNER JOIN Products AS p ON i.ProductID = p.ProductID)" & vbCrLf
    s = s & "      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)" & vbCrLf
    s = s & "      LEFT JOIN [@Units] AS v ON i.UnitID = v.UnitID)" & vbCrLf
    s = s & "     LEFT JOIN ProductUnits AS pu ON (i.ProductID = pu.ProductID AND i.UnitID = pu.UnitID)" & vbCrLf
    s = s & "WHERE l.IsActive <> 0" & vbCrLf
    SaveQuery "PriceListQuery", "√”⁄«— ﬁÊ«∆„ «·√”⁄«—: ”⁄— ﬂ· ’‰› ›Ì ﬂ· ﬁ«∆„… ·ﬂ· ÊÕœ…° Ê”⁄— «·»Ì⁄ «·„⁄ «œ° Ê«·”—Ì«‰ (docs/73)", s
End Sub

Private Sub Q_RepVanStockQuery()
    Dim s As String
    s = "SELECT q.WarehouseID, w.SalesRepID, r.RepName, w.WarehouseName, p.ProductID, p.ProductCode, p.ProductName," & vbCrLf
    s = s & "       q.StockQty, p.AverageCost, q.StockQty * p.AverageCost AS StockCostValue" & vbCrLf
    s = s & "FROM ((qryWarehouseStock AS q INNER JOIN [@Warehouses] AS w ON q.WarehouseID = w.WarehouseID)" & vbCrLf
    s = s & "      INNER JOIN [@SalesReps] AS r ON w.SalesRepID = r.SalesRepID)" & vbCrLf
    s = s & "     INNER JOIN Products AS p ON q.ProductID = p.ProductID" & vbCrLf
    s = s & "WHERE w.WarehouseType = 'VAN' AND q.StockQty <> 0" & vbCrLf
    SaveQuery "RepVanStockQuery", "—’Ìœ ”Ì«—… ﬂ· „‰œÊ»: «·ﬂ„Ì… Ê«·ﬁÌ„… »„ Ê”ÿ «· ﬂ·›… (docs/64)", s
End Sub

Private Sub Q_qryJournalStockTransfer()
    Dim s As String
    s = "SELECT 'STOCK_TRANSFER' AS SourceType, t.StockTransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, ' ÕÊÌ· »Ì‰ «·„Œ«“‰' AS Party, 1 AS LineOrder, IIf(t.InTransit, 1410, IIf(t.ToWarehouseID = 1, 1400, 140000 + t.ToWarehouseID)) AS AccountCode, v.TransferValue AS Debit, CCur(0) AS Credit, t.Notes AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM StockTransfers AS t INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID" & vbCrLf
    s = s & "WHERE t.Status <> 'DRAFT' AND v.TransferValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'STOCK_TRANSFER' AS SourceType, t.StockTransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, ' ÕÊÌ· »Ì‰ «·„Œ«“‰' AS Party, 2 AS LineOrder, IIf(t.FromWarehouseID = 1, 1400, 140000 + t.FromWarehouseID) AS AccountCode, CCur(0) AS Debit, v.TransferValue AS Credit, t.Notes AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM StockTransfers AS t INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID" & vbCrLf
    s = s & "WHERE t.Status <> 'DRAFT' AND v.TransferValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'STOCK_RECEIVE' AS SourceType, t.StockTransferID AS SourceID, t.TransferNumber AS SourceNumber, t.ReceivedAt AS SourceDate, '«” ·«„  ÕÊÌ· „Œ“‰Ì' AS Party, 1 AS LineOrder, IIf(t.ToWarehouseID = 1, 1400, 140000 + t.ToWarehouseID) AS AccountCode, v.TransferValue AS Debit, CCur(0) AS Credit, t.Notes AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM StockTransfers AS t INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID" & vbCrLf
    s = s & "WHERE t.Status = 'RECEIVED' AND t.InTransit <> 0 AND v.TransferValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'STOCK_RECEIVE' AS SourceType, t.StockTransferID AS SourceID, t.TransferNumber AS SourceNumber, t.ReceivedAt AS SourceDate, '«” ·«„  ÕÊÌ· „Œ“‰Ì' AS Party, 2 AS LineOrder, 1410 AS AccountCode, CCur(0) AS Debit, v.TransferValue AS Credit, '»÷«⁄… »«·ÿ—Ìﬁ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM StockTransfers AS t INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID" & vbCrLf
    s = s & "WHERE t.Status = 'RECEIVED' AND t.InTransit <> 0 AND v.TransferValue <> 0" & vbCrLf
    SaveQuery "qryJournalStockTransfer", "√”ÿ— ﬁÌÊœ «· ÕÊÌ· »Ì‰ «·„Œ«“‰ Ê«” ·«„Â«", s
End Sub

Private Sub Q_qryJournalStockNote()
    Dim s As String
    s = "SELECT 'DELIVERY_NOTE' AS SourceType, n.StockNoteID AS SourceID, n.NoteNumber AS SourceNumber, n.NoteDate AS SourceDate, c.CustomerName AS Party, 1 AS LineOrder, 1430 AS AccountCode, v.NoteValue AS Debit, CCur(0) AS Credit, c.CustomerName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM (StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID) INNER JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE n.Status <> 'DRAFT' AND n.NoteType = 'DELIVERY' AND v.NoteValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'DELIVERY_NOTE' AS SourceType, n.StockNoteID AS SourceID, n.NoteNumber AS SourceNumber, n.NoteDate AS SourceDate, c.CustomerName AS Party, 2 AS LineOrder, IIf(n.WarehouseID = 1, 1400, 140000 + n.WarehouseID) AS AccountCode, CCur(0) AS Debit, v.NoteValue AS Credit, '«·„Œ“Ê‰' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM (StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID) INNER JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE n.Status <> 'DRAFT' AND n.NoteType = 'DELIVERY' AND v.NoteValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RECEIPT_NOTE' AS SourceType, n.StockNoteID AS SourceID, n.NoteNumber AS SourceNumber, n.NoteDate AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, IIf(n.WarehouseID = 1, 1400, 140000 + n.WarehouseID) AS AccountCode, v.NoteValue AS Debit, CCur(0) AS Credit, '«·„Œ“Ê‰' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM (StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID) INNER JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE n.Status <> 'DRAFT' AND n.NoteType = 'RECEIPT' AND v.NoteValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RECEIPT_NOTE' AS SourceType, n.StockNoteID AS SourceID, n.NoteNumber AS SourceNumber, n.NoteDate AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, 2150 AS AccountCode, CCur(0) AS Debit, v.NoteValue AS Credit, s.SupplierName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM (StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID) INNER JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE n.Status <> 'DRAFT' AND n.NoteType = 'RECEIPT' AND v.NoteValue <> 0" & vbCrLf
    SaveQuery "qryJournalStockNote", "√”ÿ— ﬁÌÊœ √–Ê‰«  «· ”·Ì„ Ê«·«” ·«„ (1430 Ê2150)", s
End Sub

Private Sub Q_TransfersInTransitQuery()
    Dim s As String
    s = "SELECT t.StockTransferID, t.TransferNumber, t.TransferDate, t.FromWarehouseID, f.WarehouseName AS FromName," & vbCrLf
    s = s & "       t.ToWarehouseID, d.WarehouseName AS ToName, v.TransferValue," & vbCrLf
    s = s & "       DateDiff('d', t.TransferDate, Date()) AS DaysInTransit, t.Notes" & vbCrLf
    s = s & "FROM ((StockTransfers AS t INNER JOIN [@Warehouses] AS f ON t.FromWarehouseID = f.WarehouseID)" & vbCrLf
    s = s & "      INNER JOIN [@Warehouses] AS d ON t.ToWarehouseID = d.WarehouseID)" & vbCrLf
    s = s & "     INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID" & vbCrLf
    s = s & "WHERE t.Status = 'SENT'" & vbCrLf
    s = s & "ORDER BY t.TransferDate" & vbCrLf
    SaveQuery "TransfersInTransitQuery", "«· ÕÊÌ·«  »Ì‰ «·„Œ«“‰ «·„—”·… Ê·„  ı” ·„ »⁄œ° »ﬁÌ„ Â« Ê⁄œœ √Ì«„Â« »«·ÿ—Ìﬁ", s
End Sub

Private Sub Q_qryStockPartyAccounts()
    Dim s As String
    s = "SELECT p.StockPartyID, p.PartyName, p.CostCenterID," & vbCrLf
    s = s & "       IIf(p.AccountCode Is Null, IIf(p.PartyType = 'PRODUCTION', 1420, IIf(p.PartyType = 'WASTE', 5250," & vbCrLf
    s = s & "       IIf(p.PartyType = 'DEPARTMENT', 5640, 5900))), p.AccountCode) AS PartyAccount" & vbCrLf
    s = s & "FROM [@StockParties] AS p" & vbCrLf
    SaveQuery "qryStockPartyAccounts", "Õ”«» ﬂ· ÃÂ… ’—› Ê«” ·«„: Õ”«»Â«° Ê≈·« Õ”«» ‰Ê⁄Â«", s
End Sub

Private Sub Q_qryStockDocumentValue()
    Dim s As String
    s = "SELECT StockDocumentID, Sum(CCur(Quantity * UnitCost)) AS DocValue" & vbCrLf
    s = s & "FROM StockDocumentLines" & vbCrLf
    s = s & "GROUP BY StockDocumentID" & vbCrLf
    SaveQuery "qryStockDocumentValue", "ﬁÌ„… ﬂ· ”‰œ ’—› √Ê «” ·«„ „Œ“‰Ì", s
End Sub

Private Sub Q_qryJournalStockDocument()
    Dim s As String
    s = "SELECT 'STOCK_ISSUE' AS SourceType, d.StockDocumentID AS SourceID, d.DocNumber AS SourceNumber, d.DocDate AS SourceDate, p.PartyName AS Party, 1 AS LineOrder, p.PartyAccount AS AccountCode, v.DocValue AS Debit, CCur(0) AS Credit, d.Notes AS LineText, IIf(p.CostCenterID Is Null, 0, p.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM (StockDocuments AS d INNER JOIN qryStockDocumentValue AS v ON d.StockDocumentID = v.StockDocumentID) INNER JOIN qryStockPartyAccounts AS p ON d.StockPartyID = p.StockPartyID" & vbCrLf
    s = s & "WHERE d.Status = 'POSTED' AND d.DocType = 'ISSUE' AND v.DocValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'STOCK_ISSUE' AS SourceType, d.StockDocumentID AS SourceID, d.DocNumber AS SourceNumber, d.DocDate AS SourceDate, p.PartyName AS Party, 2 AS LineOrder, IIf(d.WarehouseID = 1, 1400, 140000 + d.WarehouseID) AS AccountCode, CCur(0) AS Debit, v.DocValue AS Credit, '«·„Œ“Ê‰' AS LineText, IIf(p.CostCenterID Is Null, 0, p.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM (StockDocuments AS d INNER JOIN qryStockDocumentValue AS v ON d.StockDocumentID = v.StockDocumentID) INNER JOIN qryStockPartyAccounts AS p ON d.StockPartyID = p.StockPartyID" & vbCrLf
    s = s & "WHERE d.Status = 'POSTED' AND d.DocType = 'ISSUE' AND v.DocValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'STOCK_RECEIPT' AS SourceType, d.StockDocumentID AS SourceID, d.DocNumber AS SourceNumber, d.DocDate AS SourceDate, p.PartyName AS Party, 1 AS LineOrder, IIf(d.WarehouseID = 1, 1400, 140000 + d.WarehouseID) AS AccountCode, v.DocValue AS Debit, CCur(0) AS Credit, '«·„Œ“Ê‰' AS LineText, IIf(p.CostCenterID Is Null, 0, p.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM (StockDocuments AS d INNER JOIN qryStockDocumentValue AS v ON d.StockDocumentID = v.StockDocumentID) INNER JOIN qryStockPartyAccounts AS p ON d.StockPartyID = p.StockPartyID" & vbCrLf
    s = s & "WHERE d.Status = 'POSTED' AND d.DocType = 'RECEIPT' AND v.DocValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'STOCK_RECEIPT' AS SourceType, d.StockDocumentID AS SourceID, d.DocNumber AS SourceNumber, d.DocDate AS SourceDate, p.PartyName AS Party, 2 AS LineOrder, p.PartyAccount AS AccountCode, CCur(0) AS Debit, v.DocValue AS Credit, d.Notes AS LineText, IIf(p.CostCenterID Is Null, 0, p.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM (StockDocuments AS d INNER JOIN qryStockDocumentValue AS v ON d.StockDocumentID = v.StockDocumentID) INNER JOIN qryStockPartyAccounts AS p ON d.StockPartyID = p.StockPartyID" & vbCrLf
    s = s & "WHERE d.Status = 'POSTED' AND d.DocType = 'RECEIPT' AND v.DocValue <> 0" & vbCrLf
    SaveQuery "qryJournalStockDocument", "√”ÿ— ﬁÌÊœ ”‰œ«  «·’—› Ê«·«” ·«„ «·„Œ“‰Ì", s
End Sub

Private Sub Q_qryJournalSale()
    Dim s As String
    s = "SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 1 AS LineOrder, IIf(h.CashBoxID Is Null, IIf(h.PaymentMethodID Is Null Or h.PaymentMethodID = 1, 1190, IIf(h.BankID Is Null, 1200, 120000 + h.BankID)), 110000 + h.CashBoxID) AS AccountCode, h.PaidAmount AS Debit, CCur(0) AS Credit, c.CustomerName AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE h.PaidAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 2 AS LineOrder, 1300 AS AccountCode, h.RemainingAmount AS Debit, CCur(0) AS Credit, c.CustomerName AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE h.RemainingAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 3 AS LineOrder, 4100 AS AccountCode, CCur(0) AS Debit, h.TaxableAmount AS Credit, '«·„»Ì⁄« ' AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE h.TaxableAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 4 AS LineOrder, 2200 AS AccountCode, CCur(0) AS Debit, h.Tax AS Credit, '÷—Ì»… «·„Œ—Ã« ' AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE h.Tax <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 5 AS LineOrder, 5100 AS AccountCode, k.SaleCost AS Debit, CCur(0) AS Credit, ' ﬂ·›… «·»÷«⁄… «·„»«⁄…' AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM ((SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID) INNER JOIN qrySaleCost AS k ON h.SalesInvoiceID = k.SalesInvoiceID) LEFT JOIN qryInvoicedNotes AS nv ON h.SalesInvoiceID = nv.SalesInvoiceID" & vbCrLf
    s = s & "WHERE k.SaleCost <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 6 AS LineOrder, IIf(nv.StockNoteID Is Null, IIf(h.WarehouseID = 1, 1400, 140000 + h.WarehouseID), 1430) AS AccountCode, CCur(0) AS Debit, k.SaleCost AS Credit, '«·„Œ“Ê‰' AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM ((SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID) INNER JOIN qrySaleCost AS k ON h.SalesInvoiceID = k.SalesInvoiceID) LEFT JOIN qryInvoicedNotes AS nv ON h.SalesInvoiceID = nv.SalesInvoiceID" & vbCrLf
    s = s & "WHERE k.SaleCost <> 0" & vbCrLf
    SaveQuery "qryJournalSale", "√”ÿ— ﬁÌÊœ ›Ê« Ì— «·»Ì⁄", s
End Sub

Private Sub Q_qryJournalSalesReturn()
    Dim s As String
    s = "SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 1 AS LineOrder, 4110 AS AccountCode, r.TaxableAmount AS Debit, CCur(0) AS Credit, '„—œÊœ«  «·„»Ì⁄« ' AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE r.TaxableAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 2 AS LineOrder, 2200 AS AccountCode, r.Tax AS Debit, CCur(0) AS Credit, '÷—Ì»… «·„Œ—Ã« ' AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE r.Tax <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 3 AS LineOrder, IIf(r.CashBoxID Is Null, IIf(r.PaymentMethodID Is Null Or r.PaymentMethodID = 1, 1190, IIf(r.BankID Is Null, 1200, 120000 + r.BankID)), 110000 + r.CashBoxID) AS AccountCode, CCur(0) AS Debit, r.RefundedAmount AS Credit, c.CustomerName AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE r.RefundedAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 4 AS LineOrder, 1300 AS AccountCode, CCur(0) AS Debit, r.TotalAmount - r.RefundedAmount AS Credit, c.CustomerName AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE r.TotalAmount - r.RefundedAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 5 AS LineOrder, IIf(r.WarehouseID = 1, 1400, 140000 + r.WarehouseID) AS AccountCode, k.ReturnCost AS Debit, CCur(0) AS Credit, '«·„Œ“Ê‰' AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM (SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID) INNER JOIN qryReturnCost AS k ON r.SalesReturnID = k.SalesReturnID" & vbCrLf
    s = s & "WHERE k.ReturnCost <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 6 AS LineOrder, 5100 AS AccountCode, CCur(0) AS Debit, k.ReturnCost AS Credit, ' ﬂ·›… «·»÷«⁄… «·„»«⁄…' AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM (SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID) INNER JOIN qryReturnCost AS k ON r.SalesReturnID = k.SalesReturnID" & vbCrLf
    s = s & "WHERE k.ReturnCost <> 0" & vbCrLf
    SaveQuery "qryJournalSalesReturn", "√”ÿ— ﬁÌÊœ „— Ã⁄«  «·»Ì⁄", s
End Sub

Private Sub Q_qryJournalPurchase()
    Dim s As String
    s = "SELECT 'PURCHASE' AS SourceType, h.PurchaseInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, IIf(h.WarehouseID = 1, 1400, 140000 + h.WarehouseID) AS AccountCode, h.TaxableAmount - CCur(Nz(nv.NoteValue, 0)) AS Debit, CCur(0) AS Credit, '«·„Œ“Ê‰' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM (PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID) LEFT JOIN qryInvoicedNotes AS nv ON h.PurchaseInvoiceID = nv.PurchaseInvoiceID" & vbCrLf
    s = s & "WHERE h.TaxableAmount - CCur(Nz(nv.NoteValue, 0)) <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PURCHASE' AS SourceType, h.PurchaseInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, s.SupplierName AS Party, 5 AS LineOrder, 2150 AS AccountCode, nv.NoteValue AS Debit, CCur(0) AS Credit, '»÷«⁄… „” ·„… ·„  ı›Ê —' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM (PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID) LEFT JOIN qryInvoicedNotes AS nv ON h.PurchaseInvoiceID = nv.PurchaseInvoiceID" & vbCrLf
    s = s & "WHERE nv.NoteValue Is Not Null AND nv.NoteValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PURCHASE' AS SourceType, h.PurchaseInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, 1500 AS AccountCode, h.Tax AS Debit, CCur(0) AS Credit, '÷—Ì»… «·„œŒ·« ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE h.Tax <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PURCHASE' AS SourceType, h.PurchaseInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, s.SupplierName AS Party, 3 AS LineOrder, IIf(h.CashBoxID Is Null, IIf(h.PaymentMethodID Is Null Or h.PaymentMethodID = 1, 1190, IIf(h.BankID Is Null, 1200, 120000 + h.BankID)), 110000 + h.CashBoxID) AS AccountCode, CCur(0) AS Debit, h.PaidAmount AS Credit, s.SupplierName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE h.PaidAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PURCHASE' AS SourceType, h.PurchaseInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, s.SupplierName AS Party, 4 AS LineOrder, 2100 AS AccountCode, CCur(0) AS Debit, h.RemainingAmount AS Credit, s.SupplierName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE h.RemainingAmount <> 0" & vbCrLf
    SaveQuery "qryJournalPurchase", "√”ÿ— ﬁÌÊœ ›Ê« Ì— «·‘—«¡", s
End Sub

Private Sub Q_qryJournalPurchaseReturn()
    Dim s As String
    s = "SELECT 'PURCHASE_RETURN' AS SourceType, r.PurchaseReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, IIf(r.CashBoxID Is Null, IIf(r.PaymentMethodID Is Null Or r.PaymentMethodID = 1, 1190, IIf(r.BankID Is Null, 1200, 120000 + r.BankID)), 110000 + r.CashBoxID) AS AccountCode, r.RefundedAmount AS Debit, CCur(0) AS Credit, s.SupplierName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE r.RefundedAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PURCHASE_RETURN' AS SourceType, r.PurchaseReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, 2100 AS AccountCode, r.TotalAmount - r.RefundedAmount AS Debit, CCur(0) AS Credit, s.SupplierName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE r.TotalAmount - r.RefundedAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PURCHASE_RETURN' AS SourceType, r.PurchaseReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, s.SupplierName AS Party, 3 AS LineOrder, IIf(r.WarehouseID = 1, 1400, 140000 + r.WarehouseID) AS AccountCode, CCur(0) AS Debit, r.TaxableAmount AS Credit, '«·„Œ“Ê‰' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE r.TaxableAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PURCHASE_RETURN' AS SourceType, r.PurchaseReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, s.SupplierName AS Party, 4 AS LineOrder, 1500 AS AccountCode, CCur(0) AS Debit, r.Tax AS Credit, '÷—Ì»… «·„œŒ·« ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE r.Tax <> 0" & vbCrLf
    SaveQuery "qryJournalPurchaseReturn", "√”ÿ— ﬁÌÊœ „— Ã⁄«  «·‘—«¡", s
End Sub

Private Sub Q_qryJournalPayments()
    Dim s As String
    s = "SELECT 'CUSTOMER_PAYMENT' AS SourceType, p.PaymentID AS SourceID, p.PaymentNumber AS SourceNumber, p.PaymentDate AS SourceDate, c.CustomerName AS Party, 1 AS LineOrder, IIf(p.CashBoxID Is Null, IIf(p.PaymentMethodID Is Null Or p.PaymentMethodID = 1, 1190, IIf(p.BankID Is Null, 1200, 120000 + p.BankID)), 110000 + p.CashBoxID) AS AccountCode, p.Amount AS Debit, CCur(0) AS Credit, c.CustomerName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE p.Amount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CUSTOMER_PAYMENT' AS SourceType, p.PaymentID AS SourceID, p.PaymentNumber AS SourceNumber, p.PaymentDate AS SourceDate, c.CustomerName AS Party, 2 AS LineOrder, 1300 AS AccountCode, CCur(0) AS Debit, p.Amount AS Credit, c.CustomerName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE p.Amount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SUPPLIER_PAYMENT' AS SourceType, p.PaymentID AS SourceID, p.PaymentNumber AS SourceNumber, p.PaymentDate AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, 2100 AS AccountCode, p.Amount AS Debit, CCur(0) AS Credit, s.SupplierName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE p.Amount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SUPPLIER_PAYMENT' AS SourceType, p.PaymentID AS SourceID, p.PaymentNumber AS SourceNumber, p.PaymentDate AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, IIf(p.CashBoxID Is Null, IIf(p.PaymentMethodID Is Null Or p.PaymentMethodID = 1, 1190, IIf(p.BankID Is Null, 1200, 120000 + p.BankID)), 110000 + p.CashBoxID) AS AccountCode, CCur(0) AS Debit, p.Amount AS Credit, s.SupplierName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE p.Amount <> 0" & vbCrLf
    SaveQuery "qryJournalPayments", "√”ÿ— ﬁÌÊœ ”‰œ«  «·ﬁ»÷ „‰ «·⁄„·«¡ Ê«·’—› ··„Ê—œÌ‰", s
End Sub

Private Sub Q_qryJournalExpense()
    Dim s As String
    s = "SELECT 'EXPENSE' AS SourceType, e.ExpenseID AS SourceID, e.ExpenseNumber AS SourceNumber, e.ExpenseDate AS SourceDate, t.ExpenseTypeName AS Party, 1 AS LineOrder, 530000 + e.ExpenseTypeID AS AccountCode, e.Amount AS Debit, CCur(0) AS Credit, t.ExpenseTypeName AS LineText, IIf(e.CostCenterID Is Null, 0, e.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM (Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID) LEFT JOIN CashVouchers AS v ON e.ExpenseID = v.ExpenseID" & vbCrLf
    s = s & "WHERE v.CashVoucherID Is Null AND e.Amount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'EXPENSE' AS SourceType, e.ExpenseID AS SourceID, e.ExpenseNumber AS SourceNumber, e.ExpenseDate AS SourceDate, t.ExpenseTypeName AS Party, 2 AS LineOrder, 1500 AS AccountCode, e.Tax AS Debit, CCur(0) AS Credit, '÷—Ì»… «·„œŒ·« ' AS LineText, IIf(e.CostCenterID Is Null, 0, e.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM (Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID) LEFT JOIN CashVouchers AS v ON e.ExpenseID = v.ExpenseID" & vbCrLf
    s = s & "WHERE v.CashVoucherID Is Null AND e.Tax <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'EXPENSE' AS SourceType, e.ExpenseID AS SourceID, e.ExpenseNumber AS SourceNumber, e.ExpenseDate AS SourceDate, t.ExpenseTypeName AS Party, 3 AS LineOrder, IIf(e.CashBoxID Is Null, IIf(e.PaymentMethodID Is Null Or e.PaymentMethodID = 1, 1190, IIf(e.BankID Is Null, 1200, 120000 + e.BankID)), 110000 + e.CashBoxID) AS AccountCode, CCur(0) AS Debit, e.TotalAmount AS Credit, e.Description AS LineText, IIf(e.CostCenterID Is Null, 0, e.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM (Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID) LEFT JOIN CashVouchers AS v ON e.ExpenseID = v.ExpenseID" & vbCrLf
    s = s & "WHERE v.CashVoucherID Is Null AND e.TotalAmount <> 0" & vbCrLf
    SaveQuery "qryJournalExpense", "√”ÿ— ﬁÌÊœ «·„’—Ê›«  (⁄œ« «·„”Ã·… »”‰œ ‰ﬁœÌ…)", s
End Sub

Private Sub Q_qryJournalCashVoucher()
    Dim s As String
    s = "SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 1 AS LineOrder, 110000 + v.CashBoxID AS AccountCode, v.Amount AS Debit, CCur(0) AS Credit, v.PartyName AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM CashVouchers AS v" & vbCrLf
    s = s & "WHERE v.VoucherType = 'IN'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 2 AS LineOrder, IIf(v.Category = 'OWNER', 3100, IIf(v.Category = 'OVERAGE', 4300, IIf(v.Category = 'ADVANCE', 1600, 4200))) AS AccountCode, CCur(0) AS Debit, v.Amount AS Credit, v.Description AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM CashVouchers AS v" & vbCrLf
    s = s & "WHERE v.VoucherType = 'IN'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 1 AS LineOrder, IIf(v.Category = 'OWNER', 3100, IIf(v.Category = 'ADVANCE', 1600, IIf(v.Category = 'SHORTAGE', 5400, IIf(v.Category = 'COMMISSION', 2330, IIf(v.Category = 'EXPENSE' AND x.ExpenseTypeID Is Not Null, 530000 + x.ExpenseTypeID, 5900))))) AS AccountCode, v.Amount - CCur(Nz(x.Tax, 0)) AS Debit, CCur(0) AS Credit, v.Description AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM CashVouchers AS v LEFT JOIN Expenses AS x ON v.ExpenseID = x.ExpenseID" & vbCrLf
    s = s & "WHERE v.VoucherType = 'OUT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 2 AS LineOrder, 110000 + v.CashBoxID AS AccountCode, CCur(0) AS Debit, v.Amount AS Credit, v.PartyName AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM CashVouchers AS v LEFT JOIN Expenses AS x ON v.ExpenseID = x.ExpenseID" & vbCrLf
    s = s & "WHERE v.VoucherType = 'OUT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 3 AS LineOrder, 1500 AS AccountCode, x.Tax AS Debit, CCur(0) AS Credit, '÷—Ì»… «·„œŒ·« ' AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM CashVouchers AS v LEFT JOIN Expenses AS x ON v.ExpenseID = x.ExpenseID" & vbCrLf
    s = s & "WHERE v.VoucherType = 'OUT' AND x.Tax <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 1 AS LineOrder, IIf(v.InTransit, 1195, 110000 + v.ToCashBoxID) AS AccountCode, v.Amount AS Debit, CCur(0) AS Credit, v.Description AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM CashVouchers AS v" & vbCrLf
    s = s & "WHERE v.VoucherType = 'TRANSFER'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 2 AS LineOrder, 110000 + v.CashBoxID AS AccountCode, CCur(0) AS Debit, v.Amount AS Credit, v.Description AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM CashVouchers AS v" & vbCrLf
    s = s & "WHERE v.VoucherType = 'TRANSFER'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CASH_RECEIVE' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.ReceivedAt AS SourceDate, v.Description AS Party, 1 AS LineOrder, 110000 + v.ToCashBoxID AS AccountCode, v.Amount AS Debit, CCur(0) AS Credit, v.Description AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM CashVouchers AS v" & vbCrLf
    s = s & "WHERE v.VoucherType = 'TRANSFER' AND v.InTransit <> 0 AND v.ReceivedAt Is Not Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CASH_RECEIVE' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.ReceivedAt AS SourceDate, v.Description AS Party, 2 AS LineOrder, 1195 AS AccountCode, CCur(0) AS Debit, v.Amount AS Credit, '‰ﬁœÌ… »«·ÿ—Ìﬁ' AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM CashVouchers AS v" & vbCrLf
    s = s & "WHERE v.VoucherType = 'TRANSFER' AND v.InTransit <> 0 AND v.ReceivedAt Is Not Null" & vbCrLf
    SaveQuery "qryJournalCashVoucher", "√”ÿ— ﬁÌÊœ ”‰œ«  «·‰ﬁœÌ… (ﬁ»÷ Ê’—› Ê ÕÊÌ·)", s
End Sub

Private Sub Q_qryJournalStock()
    Dim s As String
    s = "SELECT 'STOCK_MOVE' AS SourceType, i.TransactionID AS SourceID, i.ReferenceNumber AS SourceNumber, i.TransactionDate AS SourceDate, p.ProductName AS Party, 1 AS LineOrder, IIf(i.WarehouseID = 1, 1400, 140000 + i.WarehouseID) AS AccountCode, IIf(i.Quantity * i.UnitCost > 0, i.Quantity * i.UnitCost, 0) AS Debit, IIf(i.Quantity * i.UnitCost < 0, -i.Quantity * i.UnitCost, 0) AS Credit, i.Notes AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM InventoryTransactions AS i INNER JOIN Products AS p ON i.ProductID = p.ProductID" & vbCrLf
    s = s & "WHERE i.ReferenceType = 'MANUAL' AND i.Quantity * i.UnitCost <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'STOCK_MOVE' AS SourceType, i.TransactionID AS SourceID, i.ReferenceNumber AS SourceNumber, i.TransactionDate AS SourceDate, p.ProductName AS Party, 2 AS LineOrder, IIf(i.TransactionTypeID = 8, 3900, 5200) AS AccountCode, IIf(i.Quantity * i.UnitCost < 0, -i.Quantity * i.UnitCost, 0) AS Debit, IIf(i.Quantity * i.UnitCost > 0, i.Quantity * i.UnitCost, 0) AS Credit, i.Notes AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM InventoryTransactions AS i INNER JOIN Products AS p ON i.ProductID = p.ProductID" & vbCrLf
    s = s & "WHERE i.ReferenceType = 'MANUAL' AND i.Quantity * i.UnitCost <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'STOCK_COUNT' AS SourceType, k.StockCountID AS SourceID, k.CountNumber AS SourceNumber, k.CountDate AS SourceDate, ' ”ÊÌ… «·Ã—œ' AS Party, 1 AS LineOrder, IIf(k.CountWarehouse = 1, 1400, 140000 + k.CountWarehouse) AS AccountCode, IIf(k.CountValue > 0, k.CountValue, 0) AS Debit, IIf(k.CountValue < 0, -k.CountValue, 0) AS Credit, '«·„Œ“Ê‰' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM qryStockCountValue AS k" & vbCrLf
    s = s & "WHERE k.CountValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'STOCK_COUNT' AS SourceType, k.StockCountID AS SourceID, k.CountNumber AS SourceNumber, k.CountDate AS SourceDate, ' ”ÊÌ… «·Ã—œ' AS Party, 2 AS LineOrder, 5200 AS AccountCode, IIf(k.CountValue < 0, -k.CountValue, 0) AS Debit, IIf(k.CountValue > 0, k.CountValue, 0) AS Credit, '›—Êﬁ«  «·Ã—œ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM qryStockCountValue AS k" & vbCrLf
    s = s & "WHERE k.CountValue <> 0" & vbCrLf
    SaveQuery "qryJournalStock", "√”ÿ— ﬁÌÊœ Õ—ﬂ«  «·„Œ“Ê‰ «·ÌœÊÌ… Ê ”ÊÌ«  «·Ã—œ", s
End Sub

Private Sub Q_qryJournalOpening()
    Dim s As String
    s = "SELECT 'BOX_OPENING' AS SourceType, b.CashBoxID AS SourceID, b.BoxName AS SourceNumber, b.OpeningDate AS SourceDate, b.BoxName AS Party, 1 AS LineOrder, 110000 + b.CashBoxID AS AccountCode, b.OpeningBalance AS Debit, CCur(0) AS Credit, b.BoxName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM [@CashBoxes] AS b" & vbCrLf
    s = s & "WHERE b.OpeningBalance <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BOX_OPENING' AS SourceType, b.CashBoxID AS SourceID, b.BoxName AS SourceNumber, b.OpeningDate AS SourceDate, b.BoxName AS Party, 2 AS LineOrder, 3900 AS AccountCode, CCur(0) AS Debit, b.OpeningBalance AS Credit, '—’Ìœ «›  «ÕÌ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM [@CashBoxes] AS b" & vbCrLf
    s = s & "WHERE b.OpeningBalance <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CUSTOMER_OPENING' AS SourceType, c.CustomerID AS SourceID, c.CustomerName AS SourceNumber, c.OpeningOn AS SourceDate, c.CustomerName AS Party, 1 AS LineOrder, 1300 AS AccountCode, IIf(c.OpeningBalance > 0, c.OpeningBalance, 0) AS Debit, IIf(c.OpeningBalance < 0, -c.OpeningBalance, 0) AS Credit, c.CustomerName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM qryCustomerOpening AS c" & vbCrLf
    s = s & "WHERE c.OpeningBalance <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CUSTOMER_OPENING' AS SourceType, c.CustomerID AS SourceID, c.CustomerName AS SourceNumber, c.OpeningOn AS SourceDate, c.CustomerName AS Party, 2 AS LineOrder, 3900 AS AccountCode, IIf(c.OpeningBalance < 0, -c.OpeningBalance, 0) AS Debit, IIf(c.OpeningBalance > 0, c.OpeningBalance, 0) AS Credit, '—’Ìœ «›  «ÕÌ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM qryCustomerOpening AS c" & vbCrLf
    s = s & "WHERE c.OpeningBalance <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SUPPLIER_OPENING' AS SourceType, s.SupplierID AS SourceID, s.SupplierName AS SourceNumber, s.OpeningOn AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, 2100 AS AccountCode, IIf(s.OpeningBalance < 0, -s.OpeningBalance, 0) AS Debit, IIf(s.OpeningBalance > 0, s.OpeningBalance, 0) AS Credit, s.SupplierName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM qrySupplierOpening AS s" & vbCrLf
    s = s & "WHERE s.OpeningBalance <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SUPPLIER_OPENING' AS SourceType, s.SupplierID AS SourceID, s.SupplierName AS SourceNumber, s.OpeningOn AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, 3900 AS AccountCode, IIf(s.OpeningBalance > 0, s.OpeningBalance, 0) AS Debit, IIf(s.OpeningBalance < 0, -s.OpeningBalance, 0) AS Credit, '—’Ìœ «›  «ÕÌ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM qrySupplierOpening AS s" & vbCrLf
    s = s & "WHERE s.OpeningBalance <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ACCOUNT_OPENING' AS SourceType, o.OpeningLineID AS SourceID, o.AccountName AS SourceNumber, o.OpeningOn AS SourceDate, o.AccountName AS Party, 1 AS LineOrder, o.LineAccount AS AccountCode, o.LineDebit AS Debit, o.LineCredit AS Credit, o.AccountName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM qryOpeningAccountLines AS o" & vbCrLf
    s = s & "WHERE o.LineDebit + o.LineCredit <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ACCOUNT_OPENING' AS SourceType, o.OpeningLineID AS SourceID, o.AccountName AS SourceNumber, o.OpeningOn AS SourceDate, o.AccountName AS Party, 2 AS LineOrder, 3900 AS AccountCode, o.LineCredit AS Debit, o.LineDebit AS Credit, '—’Ìœ «›  «ÕÌ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM qryOpeningAccountLines AS o" & vbCrLf
    s = s & "WHERE o.LineDebit + o.LineCredit <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_OPENING' AS SourceType, k.BankID AS SourceID, k.BankName AS SourceNumber, k.OpeningDate AS SourceDate, k.BankName AS Party, 1 AS LineOrder, 120000 + k.BankID AS AccountCode, IIf(k.OpeningBalance > 0, k.OpeningBalance, 0) AS Debit, IIf(k.OpeningBalance < 0, -k.OpeningBalance, 0) AS Credit, k.BankName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM [@Banks] AS k" & vbCrLf
    s = s & "WHERE k.OpeningBalance <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_OPENING' AS SourceType, k.BankID AS SourceID, k.BankName AS SourceNumber, k.OpeningDate AS SourceDate, k.BankName AS Party, 2 AS LineOrder, 3900 AS AccountCode, IIf(k.OpeningBalance < 0, -k.OpeningBalance, 0) AS Debit, IIf(k.OpeningBalance > 0, k.OpeningBalance, 0) AS Credit, '—’Ìœ «›  «ÕÌ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM [@Banks] AS k" & vbCrLf
    s = s & "WHERE k.OpeningBalance <> 0" & vbCrLf
    SaveQuery "qryJournalOpening", "√”ÿ— ﬁÌÊœ «·√—’œ… «·«›  «ÕÌ… ··’‰«œÌﬁ Ê«·⁄„·«¡ Ê«·„Ê—œÌ‰ Ê«·»‰Êﬂ Ê«·Õ”«»« ", s
End Sub

Private Sub Q_qryManualEntryLines()
    Dim s As String
    s = "SELECT h.ManualEntryID, h.EntryNumber, h.EntryDate, h.Description, l.LineNumber AS LineNo," & vbCrLf
    s = s & "       l.AccountCode AS LineAccount, l.Debit AS LineDebit, l.Credit AS LineCredit, l.LineText AS LineNote," & vbCrLf
    s = s & "       IIf(l.CostCenterID Is Null, 0, l.CostCenterID) AS LineCenter" & vbCrLf
    s = s & "FROM ManualEntries AS h INNER JOIN ManualEntryLines AS l ON h.ManualEntryID = l.ManualEntryID" & vbCrLf
    SaveQuery "qryManualEntryLines", "√”ÿ— «·ﬁÌÊœ «·ÌœÊÌ… „⁄ —√” ﬂ· ﬁÌœ", s
End Sub

Private Sub Q_qryJournalManual()
    Dim s As String
    s = "SELECT 'MANUAL' AS SourceType, m.ManualEntryID AS SourceID, m.EntryNumber AS SourceNumber, m.EntryDate AS SourceDate, m.Description AS Party, m.LineNo AS LineOrder, m.LineAccount AS AccountCode, m.LineDebit AS Debit, m.LineCredit AS Credit, m.LineNote AS LineText, m.LineCenter AS CostCenter" & vbCrLf
    s = s & "FROM qryManualEntryLines AS m" & vbCrLf
    s = s & "WHERE m.LineDebit + m.LineCredit <> 0" & vbCrLf
    SaveQuery "qryJournalManual", "√”ÿ— «·ﬁÌÊœ «·ÌœÊÌ…", s
End Sub

Private Sub Q_qryYearCloseLines()
    Dim s As String
    s = "SELECT h.YearClosingID, h.ClosingNumber, h.ClosingDate, h.Notes, l.LineNumber AS LineNo," & vbCrLf
    s = s & "       l.AccountCode AS LineAccount, l.Debit AS LineDebit, l.Credit AS LineCredit, l.LineText AS LineNote" & vbCrLf
    s = s & "FROM FiscalYearClosings AS h INNER JOIN FiscalYearClosingLines AS l ON h.YearClosingID = l.YearClosingID" & vbCrLf
    SaveQuery "qryYearCloseLines", "√”ÿ— ﬁÌÊœ ≈ﬁ›«· «·”‰Ê«  „⁄ —√” ﬂ· ≈ﬁ›«·", s
End Sub

Private Sub Q_qryJournalYearClose()
    Dim s As String
    s = "SELECT 'YEAR_CLOSE' AS SourceType, y.YearClosingID AS SourceID, y.ClosingNumber AS SourceNumber, y.ClosingDate AS SourceDate, y.Notes AS Party, y.LineNo AS LineOrder, y.LineAccount AS AccountCode, y.LineDebit AS Debit, y.LineCredit AS Credit, y.LineNote AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM qryYearCloseLines AS y" & vbCrLf
    s = s & "WHERE y.LineDebit + y.LineCredit <> 0" & vbCrLf
    SaveQuery "qryJournalYearClose", "√”ÿ— ﬁÌÊœ ≈ﬁ›«· «·”‰Ê« : «·≈Ì—«œ«  Ê«·„’—Ê›«  ≈·Ï «·√—»«Õ «·„Õ Ã“…", s
End Sub

Private Sub Q_qryJournalVatReturn()
    Dim s As String
    s = "SELECT 'VAT_RETURN' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.FiledDate AS SourceDate, v.ReturnNumber AS Party, 1 AS LineOrder, 2200 AS AccountCode, IIf(v.SalesStdVAT > 0, v.SalesStdVAT, 0) AS Debit, IIf(v.SalesStdVAT < 0, -v.SalesStdVAT, 0) AS Credit, '÷—Ì»… «·„Œ—Ã«  ··› —…' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM VatReturns AS v" & vbCrLf
    s = s & "WHERE v.Status = 'FILED' AND v.SalesStdVAT <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'VAT_RETURN' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.FiledDate AS SourceDate, v.ReturnNumber AS Party, 2 AS LineOrder, 1500 AS AccountCode, IIf(v.PurchStdVAT < 0, -v.PurchStdVAT, 0) AS Debit, IIf(v.PurchStdVAT > 0, v.PurchStdVAT, 0) AS Credit, '÷—Ì»… «·„œŒ·«  ··› —…' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM VatReturns AS v" & vbCrLf
    s = s & "WHERE v.Status = 'FILED' AND v.PurchStdVAT <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'VAT_RETURN' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.FiledDate AS SourceDate, v.ReturnNumber AS Party, 3 AS LineOrder, 2200 AS AccountCode, IIf(v.Corrections > 0, v.Corrections, 0) AS Debit, IIf(v.Corrections < 0, -v.Corrections, 0) AS Credit, ' ’ÕÌÕ«  „‰ «·› —«  «·”«»ﬁ…' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM VatReturns AS v" & vbCrLf
    s = s & "WHERE v.Status = 'FILED' AND v.Corrections <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'VAT_RETURN' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.FiledDate AS SourceDate, v.ReturnNumber AS Party, 4 AS LineOrder, 2250 AS AccountCode, IIf((v.SalesStdVAT - v.PurchStdVAT + v.Corrections) < 0, -(v.SalesStdVAT - v.PurchStdVAT + v.Corrections), 0) AS Debit, IIf((v.SalesStdVAT - v.PurchStdVAT + v.Corrections) > 0, (v.SalesStdVAT - v.PurchStdVAT + v.Corrections), 0) AS Credit, '’«›Ì ÷—Ì»… «·› —…' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM VatReturns AS v" & vbCrLf
    s = s & "WHERE v.Status = 'FILED' AND (v.SalesStdVAT - v.PurchStdVAT + v.Corrections) <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'VAT_PAYMENT' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.PaidDate AS SourceDate, v.ReturnNumber AS Party, 1 AS LineOrder, 2250 AS AccountCode, v.PaidAmount AS Debit, CCur(0) AS Credit, '”œ«œ ÷—Ì»… «·ﬁÌ„… «·„÷«›…' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM VatReturns AS v" & vbCrLf
    s = s & "WHERE v.Status = 'FILED' AND v.PaidAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'VAT_PAYMENT' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.PaidDate AS SourceDate, v.ReturnNumber AS Party, 2 AS LineOrder, v.PaidAccount AS AccountCode, CCur(0) AS Debit, v.PaidAmount AS Credit, v.FilingRef AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM VatReturns AS v" & vbCrLf
    s = s & "WHERE v.Status = 'FILED' AND v.PaidAmount <> 0" & vbCrLf
    SaveQuery "qryJournalVatReturn", "√”ÿ— ﬁÌÊœ «·≈ﬁ—«— «·÷—Ì»Ì «·„⁄ „œ («· ”ÊÌ…) Ê”œ«œÂ", s
End Sub

Private Sub Q_qryJournalCheque()
    Dim s As String
    s = "SELECT 'CHEQUE' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.IssueDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 1250 AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, '‘Ìﬂ Ê«—œ  Õ  «· Õ’Ì·' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'IN'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.IssueDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 1300 AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'IN'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.IssueDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 2100 AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'OUT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.IssueDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 2110 AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, '‘Ìﬂ ’«œ—' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'OUT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 120000 + q.BankID AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, ' Õ’Ì· ‘Ìﬂ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'IN' AND q.Status = 'COLLECTED'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 1250 AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'IN' AND q.Status = 'COLLECTED'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 1300 AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, '‘Ìﬂ „— œ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'IN' AND q.Status = 'BOUNCED'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 1250 AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'IN' AND q.Status = 'BOUNCED'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 2110 AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'OUT' AND q.Status = 'COLLECTED'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 120000 + q.BankID AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, '’—› ‘Ìﬂ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'OUT' AND q.Status = 'COLLECTED'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 2110 AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'OUT' AND q.Status = 'BOUNCED'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 2100 AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, '‘Ìﬂ „— œ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM Cheques AS q" & vbCrLf
    s = s & "WHERE q.Direction = 'OUT' AND q.Status = 'BOUNCED'" & vbCrLf
    SaveQuery "qryJournalCheque", "√”ÿ— ﬁÌÊœ «·‘Ìﬂ« : «·«” ·«„ √Ê «·≈’œ«—° À„ «· Õ’Ì· √Ê «·«— œ«œ", s
End Sub

Private Sub Q_qryAssetRevalTotals()
    Dim s As String
    s = "SELECT AssetID, Sum(ValueChange) AS SumReval, Sum(SurplusPart) AS SumSurplus, Sum(LossPart) AS SumLoss, Count(*) AS RevalCount" & vbCrLf
    s = s & "FROM AssetRevaluations" & vbCrLf
    s = s & "GROUP BY AssetID" & vbCrLf
    SaveQuery "qryAssetRevalTotals", "„Ã„Ê⁄ ≈⁄«œ…  ﬁÌÌ„ ﬂ· √’·: «·›—ﬁ° Ê«·›«∆÷° ÊŒ”«∆— «·«‰Œ›«÷", s
End Sub

Private Sub Q_qryAssetLastReval()
    Dim s As String
    s = "SELECT r.AssetID, r.RevalDate, r.NewValue, r.MonthsLeft" & vbCrLf
    s = s & "FROM AssetRevaluations AS r" & vbCrLf
    s = s & "WHERE r.RevaluationID IN (SELECT Max(x.RevaluationID) FROM AssetRevaluations AS x GROUP BY x.AssetID)" & vbCrLf
    SaveQuery "qryAssetLastReval", "¬Œ— ≈⁄«œ…  ﬁÌÌ„ ·ﬂ· √’·: «·ﬁÌ„… «·ÃœÌœ… Ê«·⁄„— «·»«ﬁÌ", s
End Sub

Private Sub Q_qryAssetFirstCenter()
    Dim s As String
    s = "SELECT t.AssetID, t.FromCenterID" & vbCrLf
    s = s & "FROM AssetTransfers AS t" & vbCrLf
    s = s & "WHERE t.TransferID IN (SELECT Min(x.TransferID) FROM AssetTransfers AS x GROUP BY x.AssetID)" & vbCrLf
    SaveQuery "qryAssetFirstCenter", "„—ﬂ“  ﬂ·›… «·√’· Êﬁ  ‘—«∆Â: „’œ— √Ê· ‰ﬁ· ·Â", s
End Sub

Private Sub Q_qryJournalAsset()
    Dim s As String
    s = "SELECT 'ASSET' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.PurchaseDate AS SourceDate, a.AssetName AS Party, 1 AS LineOrder, a.AssetAccount AS AccountCode, a.Cost AS Debit, CCur(0) AS Credit, a.AssetName AS LineText, IIf(pc.AssetID Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), IIf(pc.FromCenterID Is Null, 0, pc.FromCenterID)) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetFirstCenter AS pc ON a.AssetID = pc.AssetID" & vbCrLf
    s = s & "WHERE a.Cost <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.PurchaseDate AS SourceDate, a.AssetName AS Party, 2 AS LineOrder, 1500 AS AccountCode, a.InputVAT AS Debit, CCur(0) AS Credit, '÷—Ì»… «·„œŒ·« ' AS LineText, IIf(pc.AssetID Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), IIf(pc.FromCenterID Is Null, 0, pc.FromCenterID)) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetFirstCenter AS pc ON a.AssetID = pc.AssetID" & vbCrLf
    s = s & "WHERE a.InputVAT <> 0 AND a.SourceType <> 'OPENING'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.PurchaseDate AS SourceDate, a.AssetName AS Party, 3 AS LineOrder, IIf(a.SourceType = 'BANK', 120000 + a.BankID, IIf(a.SourceType = 'CASHBOX', 110000 + a.CashBoxID, IIf(a.SourceType = 'ACCOUNT', a.CounterAccount, 3900))) AS AccountCode, CCur(0) AS Debit, IIf(a.SourceType = 'OPENING', a.Cost - a.OpeningAccumDep, a.Cost + a.InputVAT) AS Credit, a.Notes AS LineText, IIf(pc.AssetID Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), IIf(pc.FromCenterID Is Null, 0, pc.FromCenterID)) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetFirstCenter AS pc ON a.AssetID = pc.AssetID" & vbCrLf
    s = s & "WHERE IIf(a.SourceType = 'OPENING', a.Cost - a.OpeningAccumDep, a.Cost + a.InputVAT) <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.PurchaseDate AS SourceDate, a.AssetName AS Party, 4 AS LineOrder, 1790 AS AccountCode, CCur(0) AS Debit, a.OpeningAccumDep AS Credit, '≈Â·«ﬂ ”«»ﬁ' AS LineText, IIf(pc.AssetID Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), IIf(pc.FromCenterID Is Null, 0, pc.FromCenterID)) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetFirstCenter AS pc ON a.AssetID = pc.AssetID" & vbCrLf
    s = s & "WHERE a.SourceType = 'OPENING' AND a.OpeningAccumDep <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 1 AS LineOrder, 1790 AS AccountCode, a.DisposalAccumDep AS Debit, CCur(0) AS Credit, '„Ã„⁄ ≈Â·«ﬂ «·√’·' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID" & vbCrLf
    s = s & "WHERE a.Status = 'DISPOSED' AND a.DisposalAccumDep <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 2 AS LineOrder, IIf(a.DisposalTo = 'BANK', 120000 + a.DisposalBankID, 110000 + a.DisposalCashBoxID) AS AccountCode, a.DisposalProceeds + a.DisposalVAT AS Debit, CCur(0) AS Credit, 'À„‰ »Ì⁄ «·√’·' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID" & vbCrLf
    s = s & "WHERE a.Status = 'DISPOSED' AND a.DisposalProceeds <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 3 AS LineOrder, a.AssetAccount AS AccountCode, CCur(0) AS Debit, (a.Cost + CCur(Nz(rv.SumReval, 0))) AS Credit, a.AssetName AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID" & vbCrLf
    s = s & "WHERE a.Status = 'DISPOSED'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 4 AS LineOrder, 4500 AS AccountCode, CCur(0) AS Debit, (a.DisposalProceeds + a.DisposalAccumDep - (a.Cost + CCur(Nz(rv.SumReval, 0)))) AS Credit, '—»Õ »Ì⁄ «·√’·' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID" & vbCrLf
    s = s & "WHERE a.Status = 'DISPOSED' AND (a.DisposalProceeds + a.DisposalAccumDep - (a.Cost + CCur(Nz(rv.SumReval, 0)))) > 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 5 AS LineOrder, 5650 AS AccountCode, -(a.DisposalProceeds + a.DisposalAccumDep - (a.Cost + CCur(Nz(rv.SumReval, 0)))) AS Debit, CCur(0) AS Credit, 'Œ”«—… »Ì⁄ / «” »⁄«œ «·√’·' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID" & vbCrLf
    s = s & "WHERE a.Status = 'DISPOSED' AND (a.DisposalProceeds + a.DisposalAccumDep - (a.Cost + CCur(Nz(rv.SumReval, 0)))) < 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 6 AS LineOrder, 2200 AS AccountCode, CCur(0) AS Debit, a.DisposalVAT AS Credit, '÷—Ì»… «·„Œ—Ã«  ⁄·Ï »Ì⁄ «·√’·' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID" & vbCrLf
    s = s & "WHERE a.Status = 'DISPOSED' AND a.DisposalVAT <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 7 AS LineOrder, 3500 AS AccountCode, CCur(Nz(rv.SumSurplus, 0)) AS Debit, CCur(0) AS Credit, '›«∆÷ ≈⁄«œ…  ﬁÌÌ„ «·√’· «·„” »⁄œ' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID" & vbCrLf
    s = s & "WHERE a.Status = 'DISPOSED' AND CCur(Nz(rv.SumSurplus, 0)) > 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 8 AS LineOrder, 3300 AS AccountCode, CCur(0) AS Debit, CCur(Nz(rv.SumSurplus, 0)) AS Credit, '›«∆÷ ≈⁄«œ…  ﬁÌÌ„ «·√’· «·„” »⁄œ' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID" & vbCrLf
    s = s & "WHERE a.Status = 'DISPOSED' AND CCur(Nz(rv.SumSurplus, 0)) > 0" & vbCrLf
    SaveQuery "qryJournalAsset", "√”ÿ— ﬁÌÊœ «ﬁ ‰«¡ «·√’Ê· «·À«» … Ê»Ì⁄Â« √Ê «” »⁄«œÂ«", s
End Sub

Private Sub Q_qryJournalAssetReval()
    Dim s As String
    s = "SELECT 'ASSET_REVAL' AS SourceType, r.RevaluationID AS SourceID, r.RevalNumber AS SourceNumber, r.RevalDate AS SourceDate, a.AssetName AS Party, 1 AS LineOrder, a.AssetAccount AS AccountCode, IIf(r.ValueChange > 0, r.ValueChange, 0) AS Debit, IIf(r.ValueChange < 0, -r.ValueChange, 0) AS Credit, a.AssetName AS LineText, IIf(r.RevalCenter Is Null, 0, r.RevalCenter) AS CostCenter" & vbCrLf
    s = s & "FROM AssetRevaluations AS r INNER JOIN FixedAssets AS a ON r.AssetID = a.AssetID" & vbCrLf
    s = s & "WHERE r.ValueChange <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_REVAL' AS SourceType, r.RevaluationID AS SourceID, r.RevalNumber AS SourceNumber, r.RevalDate AS SourceDate, a.AssetName AS Party, 2 AS LineOrder, 3500 AS AccountCode, IIf(r.SurplusPart < 0, -r.SurplusPart, 0) AS Debit, IIf(r.SurplusPart > 0, r.SurplusPart, 0) AS Credit, '›«∆÷ ≈⁄«œ…  ﬁÌÌ„ «·√’Ê·' AS LineText, IIf(r.RevalCenter Is Null, 0, r.RevalCenter) AS CostCenter" & vbCrLf
    s = s & "FROM AssetRevaluations AS r INNER JOIN FixedAssets AS a ON r.AssetID = a.AssetID" & vbCrLf
    s = s & "WHERE r.SurplusPart <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_REVAL' AS SourceType, r.RevaluationID AS SourceID, r.RevalNumber AS SourceNumber, r.RevalDate AS SourceDate, a.AssetName AS Party, 3 AS LineOrder, 5660 AS AccountCode, IIf(r.LossPart > 0, r.LossPart, 0) AS Debit, IIf(r.LossPart < 0, -r.LossPart, 0) AS Credit, '«‰Œ›«÷ ﬁÌ„… √’· À«» ' AS LineText, IIf(r.RevalCenter Is Null, 0, r.RevalCenter) AS CostCenter" & vbCrLf
    s = s & "FROM AssetRevaluations AS r INNER JOIN FixedAssets AS a ON r.AssetID = a.AssetID" & vbCrLf
    s = s & "WHERE r.LossPart <> 0" & vbCrLf
    SaveQuery "qryJournalAssetReval", "√”ÿ— ﬁÌÊœ ≈⁄«œ…  ﬁÌÌ„ «·√’Ê· «·À«» …", s
End Sub

Private Sub Q_qryJournalAssetTransfer()
    Dim s As String
    s = "SELECT 'ASSET_TRANSFER' AS SourceType, t.TransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, a.AssetName AS Party, 1 AS LineOrder, a.AssetAccount AS AccountCode, t.AssetValue AS Debit, CCur(0) AS Credit, a.AssetName AS LineText, IIf(t.ToCenterID Is Null, 0, t.ToCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM AssetTransfers AS t INNER JOIN FixedAssets AS a ON t.AssetID = a.AssetID" & vbCrLf
    s = s & "WHERE t.AssetValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_TRANSFER' AS SourceType, t.TransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, a.AssetName AS Party, 2 AS LineOrder, a.AssetAccount AS AccountCode, CCur(0) AS Debit, t.AssetValue AS Credit, a.AssetName AS LineText, IIf(t.FromCenterID Is Null, 0, t.FromCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM AssetTransfers AS t INNER JOIN FixedAssets AS a ON t.AssetID = a.AssetID" & vbCrLf
    s = s & "WHERE t.AssetValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_TRANSFER' AS SourceType, t.TransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, a.AssetName AS Party, 3 AS LineOrder, 1790 AS AccountCode, t.AccumDep AS Debit, CCur(0) AS Credit, '„Ã„⁄ ≈Â·«ﬂ «·√’·' AS LineText, IIf(t.FromCenterID Is Null, 0, t.FromCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM AssetTransfers AS t INNER JOIN FixedAssets AS a ON t.AssetID = a.AssetID" & vbCrLf
    s = s & "WHERE t.AccumDep <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'ASSET_TRANSFER' AS SourceType, t.TransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, a.AssetName AS Party, 4 AS LineOrder, 1790 AS AccountCode, CCur(0) AS Debit, t.AccumDep AS Credit, '„Ã„⁄ ≈Â·«ﬂ «·√’·' AS LineText, IIf(t.ToCenterID Is Null, 0, t.ToCenterID) AS CostCenter" & vbCrLf
    s = s & "FROM AssetTransfers AS t INNER JOIN FixedAssets AS a ON t.AssetID = a.AssetID" & vbCrLf
    s = s & "WHERE t.AccumDep <> 0" & vbCrLf
    SaveQuery "qryJournalAssetTransfer", "√”ÿ— ﬁÌÊœ ‰ﬁ· «·√’Ê· «·À«» … »Ì‰ „—«ﬂ“ «· ﬂ·›…", s
End Sub

Private Sub Q_qryJournalRepShortage()
    Dim s As String
    s = "SELECT 'REP_SHORTAGE' AS SourceType, d.RepDayID AS SourceID, d.DayNumber AS SourceNumber, d.SettledAt AS SourceDate, r.RepName AS Party, 1 AS LineOrder, 1600 AS AccountCode, d.GoodsShortage AS Debit, CCur(0) AS Credit, '⁄Ã“ »÷«⁄… «·”Ì«—… ”·›… ⁄·Ï «·„‰œÊ»' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM RepDays AS d INNER JOIN [@SalesReps] AS r ON d.SalesRepID = r.SalesRepID" & vbCrLf
    s = s & "WHERE d.Status = 'SETTLED' AND d.GoodsShortage <> 0 AND d.AdvanceEmployeeID Is Not Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'REP_SHORTAGE' AS SourceType, d.RepDayID AS SourceID, d.DayNumber AS SourceNumber, d.SettledAt AS SourceDate, r.RepName AS Party, 2 AS LineOrder, 5200 AS AccountCode, CCur(0) AS Debit, d.GoodsShortage AS Credit, '⁄Ã“ »÷«⁄… «·”Ì«—… ”·›… ⁄·Ï «·„‰œÊ»' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM RepDays AS d INNER JOIN [@SalesReps] AS r ON d.SalesRepID = r.SalesRepID" & vbCrLf
    s = s & "WHERE d.Status = 'SETTLED' AND d.GoodsShortage <> 0 AND d.AdvanceEmployeeID Is Not Null" & vbCrLf
    SaveQuery "qryJournalRepShortage", "√”ÿ— ﬁÌÊœ ⁄Ã“ »÷«⁄… «·„‰œÊ» «·„Õ„Û¯· ⁄·ÌÂ ”·›…", s
End Sub

Private Sub Q_qryJournalLandedCost()
    Dim s As String
    s = "SELECT 'LANDED_COST' AS SourceType, h.LandedCostID AS SourceID, h.CostNumber AS SourceNumber, h.CostDate AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, IIf(k.WarehouseID = 1, 1400, 140000 + k.WarehouseID) AS AccountCode, IIf(k.StockValue > 0, k.StockValue, 0) AS Debit, IIf(k.StockValue < 0, -k.StockValue, 0) AS Credit, '«·„Œ“Ê‰' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM (LandedCosts AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID) INNER JOIN qryLandedCostStock AS k ON h.LandedCostID = k.LandedCostID" & vbCrLf
    s = s & "WHERE h.Status = 'POSTED' AND k.StockValue <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'LANDED_COST' AS SourceType, h.LandedCostID AS SourceID, h.CostNumber AS SourceNumber, h.CostDate AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, 5100 AS AccountCode, IIf(h.ChargesAmount - CCur(Nz(t.StockTotal, 0)) > 0, h.ChargesAmount - CCur(Nz(t.StockTotal, 0)), 0) AS Debit, IIf(h.ChargesAmount - CCur(Nz(t.StockTotal, 0)) < 0, -(h.ChargesAmount - CCur(Nz(t.StockTotal, 0))), 0) AS Credit, ' ﬂ·›… «·»÷«⁄… «·„»«⁄…' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM (LandedCosts AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID) LEFT JOIN qryLandedCostStockTotal AS t ON h.LandedCostID = t.LandedCostID" & vbCrLf
    s = s & "WHERE h.Status = 'POSTED' AND h.ChargesAmount - CCur(Nz(t.StockTotal, 0)) <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'LANDED_COST' AS SourceType, h.LandedCostID AS SourceID, h.CostNumber AS SourceNumber, h.CostDate AS SourceDate, s.SupplierName AS Party, 3 AS LineOrder, 1500 AS AccountCode, h.Tax AS Debit, CCur(0) AS Credit, '÷—Ì»… «·„œŒ·« ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM LandedCosts AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE h.Status = 'POSTED' AND h.Tax <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'LANDED_COST' AS SourceType, h.LandedCostID AS SourceID, h.CostNumber AS SourceNumber, h.CostDate AS SourceDate, s.SupplierName AS Party, 4 AS LineOrder, 2100 AS AccountCode, CCur(0) AS Debit, h.TotalAmount AS Credit, s.SupplierName AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM LandedCosts AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE h.Status = 'POSTED' AND h.TotalAmount <> 0" & vbCrLf
    SaveQuery "qryJournalLandedCost", "√”ÿ— ﬁÌÊœ  ﬂ«·Ì› «·«” Ì—«œ ⁄·Ï ›Ê« Ì— «·‘—«¡ (docs/122)", s
End Sub

Private Sub Q_qryDepreciationLines()
    Dim s As String
    s = "SELECT r.RunID, r.RunNumber, r.RunMonth, d.LineNo, d.AssetID, d.Amount, a.AssetName," & vbCrLf
    s = s & "       IIf(d.DepCenter Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), d.DepCenter) AS LineCenter" & vbCrLf
    s = s & "FROM (DepreciationRuns AS r INNER JOIN AssetDepreciations AS d ON r.RunID = d.RunID)" & vbCrLf
    s = s & "     INNER JOIN FixedAssets AS a ON d.AssetID = a.AssetID" & vbCrLf
    SaveQuery "qryDepreciationLines", "√”ÿ— ﬁÌÊœ «·≈Â·«ﬂ «·‘Â—Ì… „⁄ «”„ «·√’·", s
End Sub

Private Sub Q_qryJournalDepreciation()
    Dim s As String
    s = "SELECT 'DEPRECIATION' AS SourceType, d.RunID AS SourceID, d.RunNumber AS SourceNumber, d.RunMonth AS SourceDate, '«·≈Â·«ﬂ «·‘Â—Ì' AS Party, 2 * d.LineNo - 1 AS LineOrder, 5600 AS AccountCode, d.Amount AS Debit, CCur(0) AS Credit, d.AssetName AS LineText, d.LineCenter AS CostCenter" & vbCrLf
    s = s & "FROM qryDepreciationLines AS d" & vbCrLf
    s = s & "WHERE d.Amount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'DEPRECIATION' AS SourceType, d.RunID AS SourceID, d.RunNumber AS SourceNumber, d.RunMonth AS SourceDate, '«·≈Â·«ﬂ «·‘Â—Ì' AS Party, 2 * d.LineNo AS LineOrder, 1790 AS AccountCode, CCur(0) AS Debit, d.Amount AS Credit, d.AssetName AS LineText, d.LineCenter AS CostCenter" & vbCrLf
    s = s & "FROM qryDepreciationLines AS d" & vbCrLf
    s = s & "WHERE d.Amount <> 0" & vbCrLf
    SaveQuery "qryJournalDepreciation", "√”ÿ— ﬁÌÊœ «·≈Â·«ﬂ «·‘Â—Ì…: „’—Ê› «·≈Â·«ﬂ Ê„Ã„⁄ «·≈Â·«ﬂ ·ﬂ· √’·", s
End Sub

Private Sub Q_qryPayrollTotals()
    Dim s As String
    s = "SELECT PayrollRunID, Sum(Basic + Housing - AbsenceDeduction) AS SumSalaries," & vbCrLf
    s = s & "       Sum(OtherAllow + Overtime + Additions) AS SumAllowances, Sum(GosiEmployer) AS SumGosiER," & vbCrLf
    s = s & "       Sum(GosiEmployee + GosiEmployer) AS SumGosi, Sum(AdvanceDeduction) AS SumAdvance," & vbCrLf
    s = s & "       Sum(OtherDeduction) AS SumOtherDed, Sum(NetPay) AS SumNet, Sum(SalaryTax) AS SumTax, Count(*) AS LineCount" & vbCrLf
    s = s & "FROM PayrollLines" & vbCrLf
    s = s & "GROUP BY PayrollRunID" & vbCrLf
    SaveQuery "qryPayrollTotals", "„Ã«„Ì⁄ ﬂ· „”Ì— —Ê« » ·ﬁÌœÂ", s
End Sub

Private Sub Q_qryPayrollCenterTotals()
    Dim s As String
    s = "SELECT PayrollRunID, IIf(CostCenterID Is Null, 0, CostCenterID) AS CenterKey," & vbCrLf
    s = s & "       Sum(Basic + Housing - AbsenceDeduction) AS SumSalaries, Sum(OtherAllow + Overtime + Additions) AS SumAllowances," & vbCrLf
    s = s & "       Sum(GosiEmployer) AS SumGosiER, Sum(GosiEmployee + GosiEmployer) AS SumGosi, Sum(AdvanceDeduction) AS SumAdvance," & vbCrLf
    s = s & "       Sum(OtherDeduction) AS SumOtherDed, Sum(NetPay) AS SumNet, Sum(SalaryTax) AS SumTax" & vbCrLf
    s = s & "FROM PayrollLines" & vbCrLf
    s = s & "GROUP BY PayrollRunID, IIf(CostCenterID Is Null, 0, CostCenterID)" & vbCrLf
    SaveQuery "qryPayrollCenterTotals", "„Ã«„Ì⁄ ﬂ· „”Ì— —Ê« » ·ﬂ· „—ﬂ“  ﬂ·›… ·ﬁÌœÂ", s
End Sub

Private Sub Q_qryJournalPayroll()
    Dim s As String
    s = "SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, '„”Ì— «·—Ê« »' AS Party, 1 + 10 * t.CenterKey AS LineOrder, 5500 AS AccountCode, t.SumSalaries AS Debit, CCur(0) AS Credit, '«·—Ê« »' AS LineText, t.CenterKey AS CostCenter" & vbCrLf
    s = s & "FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND t.SumSalaries <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, '„”Ì— «·—Ê« »' AS Party, 2 + 10 * t.CenterKey AS LineOrder, 5510 AS AccountCode, t.SumAllowances AS Debit, CCur(0) AS Credit, '«·»œ·«  Ê«·≈÷«›Ì' AS LineText, t.CenterKey AS CostCenter" & vbCrLf
    s = s & "FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND t.SumAllowances <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, '„”Ì— «·—Ê« »' AS Party, 3 + 10 * t.CenterKey AS LineOrder, 5520 AS AccountCode, t.SumGosiER AS Debit, CCur(0) AS Credit, '«· √„Ì‰«  - Õ’… «·„‰‘√…' AS LineText, t.CenterKey AS CostCenter" & vbCrLf
    s = s & "FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND t.SumGosiER <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, '„”Ì— «·—Ê« »' AS Party, 4 + 10 * t.CenterKey AS LineOrder, 2320 AS AccountCode, CCur(0) AS Debit, t.SumGosi AS Credit, '«· √„Ì‰«  «·„” Õﬁ…' AS LineText, t.CenterKey AS CostCenter" & vbCrLf
    s = s & "FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND t.SumGosi <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, '„”Ì— «·—Ê« »' AS Party, 5 + 10 * t.CenterKey AS LineOrder, 1600 AS AccountCode, CCur(0) AS Debit, t.SumAdvance AS Credit, 'Œ’„ «·”·›' AS LineText, t.CenterKey AS CostCenter" & vbCrLf
    s = s & "FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND t.SumAdvance <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, '„”Ì— «·—Ê« »' AS Party, 6 + 10 * t.CenterKey AS LineOrder, 4200 AS AccountCode, CCur(0) AS Debit, t.SumOtherDed AS Credit, 'Ã“«¡«  ÊŒ’Ê„« ' AS LineText, t.CenterKey AS CostCenter" & vbCrLf
    s = s & "FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND t.SumOtherDed <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, '„”Ì— «·—Ê« »' AS Party, 7 + 10 * t.CenterKey AS LineOrder, 2310 AS AccountCode, CCur(0) AS Debit, t.SumNet AS Credit, '’«›Ì «·—Ê« »' AS LineText, t.CenterKey AS CostCenter" & vbCrLf
    s = s & "FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND t.SumNet <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, '„”Ì— «·—Ê« »' AS Party, 8 + 10 * t.CenterKey AS LineOrder, 2340 AS AccountCode, CCur(0) AS Debit, t.SumTax AS Credit, '÷—Ì»… ﬂ”» «·⁄„·' AS LineText, t.CenterKey AS CostCenter" & vbCrLf
    s = s & "FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND t.SumTax <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PAYROLL_PAYMENT' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PaidDate AS SourceDate, '’—› «·—Ê« »' AS Party, 1 AS LineOrder, 2310 AS AccountCode, r.PaidAmount AS Debit, CCur(0) AS Credit, '’«›Ì «·—Ê« »' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM PayrollRuns AS r" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND r.PaidAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PAYROLL_PAYMENT' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PaidDate AS SourceDate, '’—› «·—Ê« »' AS Party, 2 AS LineOrder, IIf(r.PaidFrom = 'BANK', 120000 + r.BankID, 110000 + r.CashBoxID) AS AccountCode, CCur(0) AS Debit, r.PaidAmount AS Credit, '’—› «·—Ê« »' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM PayrollRuns AS r" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND r.PaidAmount <> 0" & vbCrLf
    SaveQuery "qryJournalPayroll", "√”ÿ— ﬁÌÊœ „”Ì—«  «·—Ê« » «·„—ÕÛ¯·… Ê’—›Â«", s
End Sub

Private Sub Q_qryCommissionCenterTotals()
    Dim s As String
    s = "SELECT CommissionRunID, IIf(CostCenterID Is Null, 0, CostCenterID) AS CenterKey, Sum(Commission) AS SumCommission" & vbCrLf
    s = s & "FROM CommissionLines" & vbCrLf
    s = s & "GROUP BY CommissionRunID, IIf(CostCenterID Is Null, 0, CostCenterID)" & vbCrLf
    SaveQuery "qryCommissionCenterTotals", "⁄„Ê·«  ﬂ· „”Ì— ·ﬂ· „—ﬂ“  ﬂ·›… ·ﬁÌœÂ", s
End Sub

Private Sub Q_qryJournalCommission()
    Dim s As String
    s = "SELECT 'COMMISSION' AS SourceType, r.CommissionRunID AS SourceID, r.RunNumber AS SourceNumber, r.RunMonth AS SourceDate, '⁄„Ê·«  «·„‰œÊ»Ì‰' AS Party, 1 + 10 * t.CenterKey AS LineOrder, 5530 AS AccountCode, t.SumCommission AS Debit, CCur(0) AS Credit, '⁄„Ê·«  «·„‰œÊ»Ì‰' AS LineText, t.CenterKey AS CostCenter" & vbCrLf
    s = s & "FROM CommissionRuns AS r INNER JOIN qryCommissionCenterTotals AS t ON r.CommissionRunID = t.CommissionRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND t.SumCommission <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'COMMISSION' AS SourceType, r.CommissionRunID AS SourceID, r.RunNumber AS SourceNumber, r.RunMonth AS SourceDate, '⁄„Ê·«  «·„‰œÊ»Ì‰' AS Party, 2 + 10 * t.CenterKey AS LineOrder, 2330 AS AccountCode, CCur(0) AS Debit, t.SumCommission AS Credit, '⁄„Ê·«  „” Õﬁ…' AS LineText, t.CenterKey AS CostCenter" & vbCrLf
    s = s & "FROM CommissionRuns AS r INNER JOIN qryCommissionCenterTotals AS t ON r.CommissionRunID = t.CommissionRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND t.SumCommission <> 0" & vbCrLf
    SaveQuery "qryJournalCommission", "√”ÿ— ﬁÌÊœ „”Ì—«  «·⁄„Ê·«  «·„—ÕÛ¯·…", s
End Sub

Private Sub Q_qryJournalBankTx()
    Dim s As String
    s = "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, 120000 + t.BankID AS AccountCode, t.Amount AS Debit, CCur(0) AS Credit, '≈Ìœ«⁄ ‰ﬁœÌ…' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'DEPOSIT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, 110000 + t.CashBoxID AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, '≈Ìœ«⁄ ›Ì «·»‰ﬂ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'DEPOSIT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, 110000 + t.CashBoxID AS AccountCode, t.Amount AS Debit, CCur(0) AS Credit, '”Õ» „‰ «·»‰ﬂ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'WITHDRAW'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, 120000 + t.BankID AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, '”Õ» ‰ﬁœÌ…' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'WITHDRAW'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, 120000 + t.BankID AS AccountCode, t.Amount - t.FeeAmount - t.FeeVAT AS Debit, CCur(0) AS Credit, '’«›Ì  ”ÊÌ… „œÏ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'SETTLEMENT' AND t.Amount - t.FeeAmount - t.FeeVAT <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, 5610 AS AccountCode, t.FeeAmount AS Debit, CCur(0) AS Credit, '⁄„Ê·… „œÏ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'SETTLEMENT' AND t.FeeAmount <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 3 AS LineOrder, 1500 AS AccountCode, t.FeeVAT AS Debit, CCur(0) AS Credit, '÷—Ì»… «·⁄„Ê·…' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.FeeVAT <> 0 AND (t.TxType = 'SETTLEMENT' OR t.TxType = 'OTHER_OUT')" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 4 AS LineOrder, 1200 AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, ' Õ’Ì·«  „œÏ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'SETTLEMENT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, 120000 + t.ToBankID AS AccountCode, t.Amount AS Debit, CCur(0) AS Credit, ' ÕÊÌ· Ê«—œ' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'TRANSFER'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, 120000 + t.BankID AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, ' ÕÊÌ· ’«œ—' AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'TRANSFER'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, 120000 + t.BankID AS AccountCode, t.Amount AS Debit, CCur(0) AS Credit, t.Reference AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'OTHER_IN'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, t.CounterAccount AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, t.Description AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'OTHER_IN'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, t.CounterAccount AS AccountCode, t.Amount - t.FeeVAT AS Debit, CCur(0) AS Credit, t.Description AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'OTHER_OUT'" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, 120000 + t.BankID AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, t.Reference AS LineText, 0 AS CostCenter" & vbCrLf
    s = s & "FROM BankTransactions AS t" & vbCrLf
    s = s & "WHERE t.TxType = 'OTHER_OUT'" & vbCrLf
    SaveQuery "qryJournalBankTx", "√”ÿ— ﬁÌÊœ «·Õ—ﬂ«  «·»‰ﬂÌ…: «·≈Ìœ«⁄ Ê«·”Õ» Ê ”ÊÌ… „œÏ Ê«· ÕÊÌ· Ê«·Õ—ﬂ«  «·√Œ—Ï", s
End Sub

Private Sub Q_qryBankItemSums()
    Dim s As String
    s = "SELECT l.AccountCode - 120000 AS BankID, e.SourceType, e.SourceID, Max(e.EntryDate) AS ItemDate," & vbCrLf
    s = s & "       Max(e.SourceNumber) AS ItemNumber, Max(e.Description) AS ItemText, Sum(l.Debit) - Sum(l.Credit) AS ItemAmount" & vbCrLf
    s = s & "FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID" & vbCrLf
    s = s & "WHERE l.AccountCode > 120000 AND l.AccountCode < 130000" & vbCrLf
    s = s & "GROUP BY l.AccountCode, e.SourceType, e.SourceID" & vbCrLf
    SaveQuery "qryBankItemSums", "’«›Ì ﬂ· ⁄„·Ì… ⁄·Ï Õ”«» ﬂ· »‰ﬂ ›Ì «·ﬁÌÊœ", s
End Sub

Private Sub Q_qryBankItems()
    Dim s As String
    s = "SELECT i.BankID, i.SourceType, i.SourceID, i.ItemDate, i.ItemNumber, i.ItemText, i.ItemAmount," & vbCrLf
    s = s & "       t.TypeName, c.ReconciliationID, c.ClearedAmount, IIf(c.ClearingID Is Null, 0, 1) AS IsCleared" & vbCrLf
    s = s & "FROM (qryBankItemSums AS i INNER JOIN [@JournalSourceTypes] AS t ON i.SourceType = t.SourceType)" & vbCrLf
    s = s & "     LEFT JOIN BankClearings AS c ON (i.BankID = c.BankID AND i.SourceType = c.SourceType AND i.SourceID = c.SourceID)" & vbCrLf
    s = s & "WHERE i.ItemAmount <> 0" & vbCrLf
    SaveQuery "qryBankItems", "⁄„·Ì«  «·»‰Êﬂ: «·„»·€° ÊÂ· ÿ«»ﬁ  ﬂ‘› «·»‰ﬂ Ê„»·€Â« ÌÊ„ «·„ÿ«»ﬁ…", s
End Sub

Private Sub Q_qryBankTotals()
    Dim s As String
    s = "SELECT BankID, Sum(ItemAmount) AS BookBalance, Max(ItemDate) AS LastItemDate" & vbCrLf
    s = s & "FROM qryBankItemSums" & vbCrLf
    s = s & "GROUP BY BankID" & vbCrLf
    SaveQuery "qryBankTotals", "—’Ìœ ﬂ· »‰ﬂ ›Ì «·œ›« —", s
End Sub

Private Sub Q_BankBalanceQuery()
    Dim s As String
    s = "SELECT k.BankID, k.BankName, k.AccountNo, k.IBAN, k.IsActive, CCur(Nz(t.BookBalance, 0)) AS Balance, t.LastItemDate" & vbCrLf
    s = s & "FROM [@Banks] AS k LEFT JOIN qryBankTotals AS t ON k.BankID = t.BankID" & vbCrLf
    s = s & "ORDER BY k.BankName" & vbCrLf
    SaveQuery "BankBalanceQuery", "√—’œ… «·»‰Êﬂ ›Ì «·œ›« —", s
End Sub

Private Sub Q_qryAssetDepTotals()
    Dim s As String
    s = "SELECT AssetID, Sum(Amount) AS SumDep, Count(*) AS DepCount" & vbCrLf
    s = s & "FROM AssetDepreciations" & vbCrLf
    s = s & "GROUP BY AssetID" & vbCrLf
    SaveQuery "qryAssetDepTotals", "„Ã„Ê⁄ ≈Â·«ﬂ ﬂ· √’· ›Ì «·ﬁÌÊœ «·‘Â—Ì…", s
End Sub

Private Sub Q_FixedAssetsQuery()
    Dim s As String
    s = "SELECT a.AssetID, a.AssetCode, a.AssetName, a.AssetAccount, c.AccountName AS AssetGroup, a.PurchaseDate, a.Cost," & vbCrLf
    s = s & "       a.SalvageValue, a.UsefulLifeMonths, a.DepStartDate, a.Status, IIf(a.Status = 'ACTIVE', 'ﬁ«∆„', '„” »⁄œ') AS StatusName," & vbCrLf
    s = s & "       a.DepMethod, IIf(a.DepMethod = 'DB', '„ ‰«ﬁ’', 'À«» ') AS MethodName, CCur(Nz(rv.SumReval, 0)) AS RevalTotal," & vbCrLf
    s = s & "       a.OpeningAccumDep + CCur(Nz(t.SumDep, 0)) AS AccumDep, a.Cost + CCur(Nz(rv.SumReval, 0)) - a.OpeningAccumDep - CCur(Nz(t.SumDep, 0)) AS BookValue," & vbCrLf
    s = s & "       IIf(a.DepMethod = 'DB', Round((a.Cost + CCur(Nz(rv.SumReval, 0)) - a.OpeningAccumDep - CCur(Nz(t.SumDep, 0))) * IIf(a.DepRate > 0, a.DepRate, 24 / a.UsefulLifeMonths) / 12, 2)," & vbCrLf
    s = s & "           IIf(lr.AssetID Is Null, Round((a.Cost - a.SalvageValue) / a.UsefulLifeMonths, 2)," & vbCrLf
    s = s & "               Round((lr.NewValue - a.SalvageValue) / lr.MonthsLeft, 2))) AS MonthlyDep," & vbCrLf
    s = s & "       CCur(Nz(t.DepCount, 0)) AS DepMonths, a.DisposalDate, a.DisposalProceeds" & vbCrLf
    s = s & "FROM (((FixedAssets AS a INNER JOIN [@Accounts] AS c ON a.AssetAccount = c.AccountCode)" & vbCrLf
    s = s & "     LEFT JOIN qryAssetDepTotals AS t ON a.AssetID = t.AssetID)" & vbCrLf
    s = s & "     LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID)" & vbCrLf
    s = s & "     LEFT JOIN qryAssetLastReval AS lr ON a.AssetID = lr.AssetID" & vbCrLf
    SaveQuery "FixedAssetsQuery", "”Ã· «·√’Ê· «·À«» …: «· ﬂ·›… Ê„Ã„⁄ «·≈Â·«ﬂ Ê«·ﬁÌ„… «·œ› —Ì… Ê«·ﬁ”ÿ «·‘Â—Ì", s
End Sub

Private Sub Q_AuditTrailQuery()
    Dim s As String
    s = "SELECT a.LogID, a.LogDate, a.EmployeeID, IIf(e.EmployeeName Is Null, '-', e.EmployeeName) AS UserName, a.ActionType," & vbCrLf
    s = s & "       IIf(a.ActionType = 'ADD', '≈÷«›…', IIf(a.ActionType = 'EDIT', ' ⁄œÌ·', IIf(a.ActionType = 'DELETE', 'Õ–›'," & vbCrLf
    s = s & "       IIf(a.ActionType = 'LOGIN', 'œŒÊ·', IIf(a.ActionType = 'LOGOUT', 'Œ—ÊÃ', a.ActionType))))) AS ActionLabel," & vbCrLf
    s = s & "       a.ObjectName, a.RecordID, a.RecordLabel, a.ComputerName, a.Details," & vbCrLf
    s = s & "       c.LineNo, c.FieldCaption, c.OldValue, c.NewValue" & vbCrLf
    s = s & "FROM (AuditLog AS a LEFT JOIN Employees AS e ON a.EmployeeID = e.EmployeeID)" & vbCrLf
    s = s & "     LEFT JOIN AuditChanges AS c ON a.LogID = c.LogID" & vbCrLf
    SaveQuery "AuditTrailQuery", "”Ã· «· œﬁÌﬁ: ﬂ· ⁄„·Ì… »„‰ ﬁ«„ »Â« ÊÊﬁ Â«° ÊÕﬁÊ·Â« »«·ﬁÌ„… ﬁ»· Ê»⁄œ", s
End Sub

Private Sub Q_qryAdvanceMoves()
    Dim s As String
    s = "SELECT v.AdvanceEmployeeID AS EmployeeID, v.VoucherDate AS MoveDate, IIf(v.VoucherType = 'OUT', v.Amount, -v.Amount) AS MoveAmount" & vbCrLf
    s = s & "FROM CashVouchers AS v" & vbCrLf
    s = s & "WHERE v.Category = 'ADVANCE' AND v.AdvanceEmployeeID Is Not Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.EmployeeID, r.PayMonth, -l.AdvanceDeduction" & vbCrLf
    s = s & "FROM PayrollLines AS l INNER JOIN PayrollRuns AS r ON l.PayrollRunID = r.PayrollRunID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND l.AdvanceDeduction <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT d.AdvanceEmployeeID, d.SettledAt, d.GoodsShortage" & vbCrLf
    s = s & "FROM RepDays AS d" & vbCrLf
    s = s & "WHERE d.Status = 'SETTLED' AND d.GoodsShortage <> 0 AND d.AdvanceEmployeeID Is Not Null" & vbCrLf
    SaveQuery "qryAdvanceMoves", "Õ—ﬂ«  ”·› «·„ÊŸ›Ì‰: «·’—› Ê«·”œ«œ «·‰ﬁœÌ Ê«·Œ’„ „‰ «·—Ê« »", s
End Sub

Private Sub Q_qryAdvanceTotals()
    Dim s As String
    s = "SELECT EmployeeID, Sum(MoveAmount) AS AdvanceBalance" & vbCrLf
    s = s & "FROM qryAdvanceMoves" & vbCrLf
    s = s & "GROUP BY EmployeeID" & vbCrLf
    SaveQuery "qryAdvanceTotals", "—’Ìœ ”·› ﬂ· „ÊŸ›", s
End Sub

Private Sub Q_AdvanceBalanceQuery()
    Dim s As String
    s = "SELECT e.EmployeeID, e.EmployeeName, e.AdvanceInstallment, CCur(Nz(t.AdvanceBalance, 0)) AS Balance" & vbCrLf
    s = s & "FROM Employees AS e LEFT JOIN qryAdvanceTotals AS t ON e.EmployeeID = t.EmployeeID" & vbCrLf
    s = s & "WHERE t.AdvanceBalance <> 0" & vbCrLf
    SaveQuery "AdvanceBalanceQuery", "√—’œ… ”·› «·„ÊŸ›Ì‰", s
End Sub

Private Sub Q_PayrollSheetQuery()
    Dim s As String
    s = "SELECT r.PayrollRunID, r.RunNumber, r.PayMonth, r.Status, l.EmployeeName, l.Basic, l.Housing, l.OtherAllow, l.Overtime," & vbCrLf
    s = s & "       l.Additions, l.Basic + l.Housing + l.OtherAllow + l.Overtime + l.Additions AS Gross, l.AbsenceDeduction," & vbCrLf
    s = s & "       l.AdvanceDeduction, l.OtherDeduction, l.GosiEmployee, l.GosiEmployer, l.SalaryTax, l.NetPay" & vbCrLf
    s = s & "FROM PayrollRuns AS r INNER JOIN PayrollLines AS l ON r.PayrollRunID = l.PayrollRunID" & vbCrLf
    s = s & "WHERE r.PayrollRunID = QLong('PayrollRunID')" & vbCrLf
    SaveQuery "PayrollSheetQuery", "„”Ì— «·—Ê« » «·„Œ «— »√”ÿ— «·„ÊŸ›Ì‰", s
End Sub

Private Sub Q_InsuranceContributionsQuery()
    Dim s As String
    s = "SELECT r.PayMonth, l.EmployeeName, e.NationalID, l.GosiWage, l.GosiEmployee, l.GosiEmployer," & vbCrLf
    s = s & "       l.GosiEmployee + l.GosiEmployer AS GosiTotal" & vbCrLf
    s = s & "FROM (PayrollRuns AS r INNER JOIN PayrollLines AS l ON r.PayrollRunID = l.PayrollRunID)" & vbCrLf
    s = s & "     INNER JOIN Employees AS e ON l.EmployeeID = e.EmployeeID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND l.GosiEmployee + l.GosiEmployer <> 0 AND r.PayMonth >= QDate('PeriodStart') AND r.PayMonth < QDate('PeriodEnd')" & vbCrLf
    SaveQuery "InsuranceContributionsQuery", "«‘ —«ﬂ«  «· √„Ì‰«  «·«Ã „«⁄Ì… „‰ «·„”Ì—«  «·„—ÕÛ¯·…: ·ﬂ· ‘Â— Ê„ÊŸ› (docs/116)", s
End Sub

Private Sub Q_SalaryTaxQuery()
    Dim s As String
    s = "SELECT r.PayMonth, l.EmployeeName, e.NationalID," & vbCrLf
    s = s & "       l.Basic + l.Housing + l.OtherAllow + l.Overtime + l.Additions - l.AbsenceDeduction AS TaxGross," & vbCrLf
    s = s & "       l.GosiEmployee, l.Basic + l.Housing + l.OtherAllow + l.Overtime + l.Additions - l.AbsenceDeduction - l.GosiEmployee AS TaxBase," & vbCrLf
    s = s & "       l.SalaryTax" & vbCrLf
    s = s & "FROM (PayrollRuns AS r INNER JOIN PayrollLines AS l ON r.PayrollRunID = l.PayrollRunID)" & vbCrLf
    s = s & "     INNER JOIN Employees AS e ON l.EmployeeID = e.EmployeeID" & vbCrLf
    s = s & "WHERE r.Status = 'POSTED' AND l.SalaryTax <> 0 AND r.PayMonth >= QDate('PeriodStart') AND r.PayMonth < QDate('PeriodEnd')" & vbCrLf
    SaveQuery "SalaryTaxQuery", "÷—Ì»… ﬂ”» «·⁄„· „‰ «·„”Ì—«  «·„—ÕÛ¯·…: ·ﬂ· ‘Â— Ê„ÊŸ› (docs/117)", s
End Sub

Private Sub Q_ChequesQuery()
    Dim s As String
    s = "SELECT q.ChequeID, q.ChequeRef, q.Direction, IIf(q.Direction = 'IN', 'Ê«—œ', '’«œ—') AS DirectionName," & vbCrLf
    s = s & "       IIf(q.Direction = 'IN', c.CustomerName, s.SupplierName) AS PartyName, q.ChequeNo, q.DrawerBank," & vbCrLf
    s = s & "       k.BankName, q.IssueDate, q.DueDate, q.Amount, q.Status," & vbCrLf
    s = s & "       IIf(q.Status = 'PENDING', ' Õ  «· Õ’Ì·', IIf(q.Status = 'COLLECTED', IIf(q.Direction = 'IN', '„Õ’Û¯·', '„’—Ê›')," & vbCrLf
    s = s & "           '„— œ')) AS StatusName, q.StatusDate, q.Notes" & vbCrLf
    s = s & "FROM ((Cheques AS q LEFT JOIN [@Customers] AS c ON q.CustomerID = c.CustomerID)" & vbCrLf
    s = s & "      LEFT JOIN [@Suppliers] AS s ON q.SupplierID = s.SupplierID)" & vbCrLf
    s = s & "     LEFT JOIN [@Banks] AS k ON q.BankID = k.BankID" & vbCrLf
    SaveQuery "ChequesQuery", "«·‘Ìﬂ«  «·Ê«—œ… Ê«·’«œ—… „⁄ «·⁄„Ì· √Ê «·„Ê—œ ÊÕ«· Â«", s
End Sub

Private Sub Q_JournalLinesQuery()
    Dim s As String
    s = "SELECT e.EntryID, e.EntryNumber, e.EntryDate, e.SourceType, t.TypeName, e.SourceID, e.SourceNumber," & vbCrLf
    s = s & "       e.Description, l.LineNumber, l.AccountCode, a.AccountName, l.LineText, l.Debit, l.Credit" & vbCrLf
    s = s & "FROM ((JournalEntries AS e INNER JOIN [@JournalSourceTypes] AS t ON e.SourceType = t.SourceType)" & vbCrLf
    s = s & "      INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID)" & vbCrLf
    s = s & "     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode" & vbCrLf
    s = s & "WHERE e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "ORDER BY e.EntryDate, e.EntryNumber, l.LineNumber" & vbCrLf
    SaveQuery "JournalLinesQuery", "ﬁÌÊœ «·ÌÊ„Ì… Œ·«· › —… »√”ÿ—Â«", s
End Sub

Private Sub Q_qryJournalEntryPrint()
    Dim s As String
    s = "SELECT e.EntryID, e.EntryNumber, e.EntryDate, t.TypeName, e.SourceNumber, e.Description, e.TotalDebit," & vbCrLf
    s = s & "       l.LineNumber, l.AccountCode, a.AccountName, l.LineText, l.Debit, l.Credit" & vbCrLf
    s = s & "FROM ((JournalEntries AS e INNER JOIN [@JournalSourceTypes] AS t ON e.SourceType = t.SourceType)" & vbCrLf
    s = s & "      INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID)" & vbCrLf
    s = s & "     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode" & vbCrLf
    SaveQuery "qryJournalEntryPrint", "»Ì«‰«  ÿ»«⁄… ﬁÌœ", s
End Sub

Private Sub Q_qryTrialBefore()
    Dim s As String
    s = "SELECT l.AccountCode, Sum(l.Debit) AS DebitBefore, Sum(l.Credit) AS CreditBefore" & vbCrLf
    s = s & "FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID" & vbCrLf
    s = s & "WHERE e.EntryDate < QDate('PeriodStart')" & vbCrLf
    s = s & "GROUP BY l.AccountCode" & vbCrLf
    SaveQuery "qryTrialBefore", "„Ã„Ê⁄ «·Õ”«»«  ﬁ»· «·› —…", s
End Sub

Private Sub Q_qryTrialPeriod()
    Dim s As String
    s = "SELECT l.AccountCode, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit" & vbCrLf
    s = s & "FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID" & vbCrLf
    s = s & "WHERE e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "GROUP BY l.AccountCode" & vbCrLf
    SaveQuery "qryTrialPeriod", "Õ—ﬂ… «·Õ”«»«  Œ·«· «·› —…", s
End Sub

Private Sub Q_TrialBalanceQuery()
    Dim s As String
    s = "SELECT a.AccountCode, a.AccountName, a.AccountType," & vbCrLf
    s = s & "       CCur(Nz(b.DebitBefore, 0)) - CCur(Nz(b.CreditBefore, 0)) AS OpeningBalance," & vbCrLf
    s = s & "       CCur(Nz(p.SumDebit, 0)) AS PeriodDebit, CCur(Nz(p.SumCredit, 0)) AS PeriodCredit," & vbCrLf
    s = s & "       CCur(Nz(b.DebitBefore, 0)) - CCur(Nz(b.CreditBefore, 0)) + CCur(Nz(p.SumDebit, 0)) - CCur(Nz(p.SumCredit, 0)) AS ClosingBalance" & vbCrLf
    s = s & "FROM ([@Accounts] AS a LEFT JOIN qryTrialBefore AS b ON a.AccountCode = b.AccountCode)" & vbCrLf
    s = s & "     LEFT JOIN qryTrialPeriod AS p ON a.AccountCode = p.AccountCode" & vbCrLf
    s = s & "WHERE b.AccountCode Is Not Null OR p.AccountCode Is Not Null" & vbCrLf
    s = s & "ORDER BY a.AccountCode" & vbCrLf
    SaveQuery "TrialBalanceQuery", "„Ì“«‰ «·„—«Ã⁄…: —’Ìœ √Ê· «·„œ… ÊÕ—ﬂ… «·› —… Ê«·—’Ìœ «·Œ «„Ì («·„œÌ‰ „ÊÃ»)", s
End Sub

Private Sub Q_qryStatementBefore()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)) AS SumBefore" & vbCrLf
    s = s & "FROM (JournalLines AS o INNER JOIN JournalEntries AS f ON o.EntryID = f.EntryID)" & vbCrLf
    s = s & "     INNER JOIN Accounts AS b ON o.AccountCode = b.AccountCode" & vbCrLf
    s = s & "WHERE (b.Level1Code = QLong('AccountCode') OR b.Level2Code = QLong('AccountCode') OR b.Level3Code = QLong('AccountCode') OR b.Level4Code = QLong('AccountCode') OR b.Level5Code = QLong('AccountCode')) AND f.EntryDate < QDate('PeriodStart')" & vbCrLf
    SaveQuery "qryStatementBefore", "—’Ìœ «·Õ”«» «·„Œ «— („⁄ Õ”«»« Â «· «»⁄…) ﬁ»· »œ«Ì… «·› —…", s
End Sub

Private Sub Q_AccountStatementQuery()
    Dim s As String
    s = "SELECT 1 AS SortKey, s.AccountCode AS StatementAccount, s.AccountName AS StatementName, e.EntryDate AS LineDate," & vbCrLf
    s = s & "       e.EntryNumber AS EntryNo, e.EntryID AS EntryRef, k.TypeName AS KindName, e.SourceNumber AS DocNo," & vbCrLf
    s = s & "       e.Description AS Details, a.AccountCode AS SubCode, a.AccountName AS SubName, l.Debit AS LineDebit," & vbCrLf
    s = s & "       l.Credit AS LineCredit" & vbCrLf
    s = s & "FROM (((JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)" & vbCrLf
    s = s & "      INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode)" & vbCrLf
    s = s & "     INNER JOIN [@JournalSourceTypes] AS k ON e.SourceType = k.SourceType), [@Accounts] AS s" & vbCrLf
    s = s & "WHERE s.AccountCode = QLong('AccountCode') AND (a.Level1Code = QLong('AccountCode') OR a.Level2Code = QLong('AccountCode') OR a.Level3Code = QLong('AccountCode') OR a.Level4Code = QLong('AccountCode') OR a.Level5Code = QLong('AccountCode')) AND e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 0, s.AccountCode, s.AccountName, QDate('PeriodStart'), '-', 0, '—’Ìœ √Ê· «·„œ…', Null, Null, Null, Null," & vbCrLf
    s = s & "       IIf(x.SumBefore > 0, x.SumBefore, 0), IIf(x.SumBefore < 0, -x.SumBefore, 0)" & vbCrLf
    s = s & "FROM [@Accounts] AS s, qryStatementBefore AS x" & vbCrLf
    s = s & "WHERE s.AccountCode = QLong('AccountCode')" & vbCrLf
    s = s & "ORDER BY SortKey, LineDate, EntryNo" & vbCrLf
    SaveQuery "AccountStatementQuery", "ﬂ‘› Õ”«» ·› —…: —’Ìœ √Ê· «·„œ… À„ ﬂ· ”ÿ— ﬁÌœ («·Õ”«» «·—∆Ì”Ì Ì‘„· Õ”«»« Â «· «»⁄…)", s
End Sub

Private Sub Q_GeneralLedgerQuery()
    Dim s As String
    s = "SELECT 1 AS SortKey, a.TreeKey AS AccountKey, a.AccountCode AS LedgerCode, a.AccountName AS LedgerName," & vbCrLf
    s = s & "       e.EntryDate AS LineDate, e.EntryNumber AS EntryNo, e.EntryID AS EntryRef, k.TypeName AS KindName," & vbCrLf
    s = s & "       e.SourceNumber AS DocNo, e.Description AS Details, l.Debit AS LineDebit, l.Credit AS LineCredit" & vbCrLf
    s = s & "FROM ((JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)" & vbCrLf
    s = s & "      INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode)" & vbCrLf
    s = s & "     INNER JOIN [@JournalSourceTypes] AS k ON e.SourceType = k.SourceType" & vbCrLf
    s = s & "WHERE (QLong('AccountCode') = 0 OR (a.Level1Code = QLong('AccountCode') OR a.Level2Code = QLong('AccountCode') OR a.Level3Code = QLong('AccountCode') OR a.Level4Code = QLong('AccountCode') OR a.Level5Code = QLong('AccountCode'))) AND e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 0, b.TreeKey, b.AccountCode, b.AccountName, QDate('PeriodStart'), '-', 0, '—’Ìœ √Ê· «·„œ…', Null, Null," & vbCrLf
    s = s & "       IIf(t.OpeningBalance > 0, t.OpeningBalance, 0), IIf(t.OpeningBalance < 0, -t.OpeningBalance, 0)" & vbCrLf
    s = s & "FROM TrialBalanceQuery AS t INNER JOIN [@Accounts] AS b ON t.AccountCode = b.AccountCode" & vbCrLf
    s = s & "WHERE QLong('AccountCode') = 0 OR (b.Level1Code = QLong('AccountCode') OR b.Level2Code = QLong('AccountCode') OR b.Level3Code = QLong('AccountCode') OR b.Level4Code = QLong('AccountCode') OR b.Level5Code = QLong('AccountCode'))" & vbCrLf
    s = s & "ORDER BY AccountKey, SortKey, LineDate, EntryNo" & vbCrLf
    SaveQuery "GeneralLedgerQuery", "œ› — «·√” «– ·› —…: ·ﬂ· Õ”«» ›—⁄Ì —’Ìœ √Ê· «·„œ… À„ √”ÿ— ﬁÌÊœÂ (0 = ﬂ· «·Õ”«»« )", s
End Sub

Private Sub Q_qryTreeRollup()
    Dim s As String
    s = "SELECT d.Level1Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit," & vbCrLf
    s = s & "       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing" & vbCrLf
    s = s & "FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode" & vbCrLf
    s = s & "WHERE d.Level1Code Is Not Null" & vbCrLf
    s = s & "GROUP BY d.Level1Code" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT d.Level2Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit," & vbCrLf
    s = s & "       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing" & vbCrLf
    s = s & "FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode" & vbCrLf
    s = s & "WHERE d.Level2Code Is Not Null" & vbCrLf
    s = s & "GROUP BY d.Level2Code" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT d.Level3Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit," & vbCrLf
    s = s & "       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing" & vbCrLf
    s = s & "FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode" & vbCrLf
    s = s & "WHERE d.Level3Code Is Not Null" & vbCrLf
    s = s & "GROUP BY d.Level3Code" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT d.Level4Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit," & vbCrLf
    s = s & "       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing" & vbCrLf
    s = s & "FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode" & vbCrLf
    s = s & "WHERE d.Level4Code Is Not Null" & vbCrLf
    s = s & "GROUP BY d.Level4Code" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT d.Level5Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit," & vbCrLf
    s = s & "       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing" & vbCrLf
    s = s & "FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode" & vbCrLf
    s = s & "WHERE d.Level5Code Is Not Null" & vbCrLf
    s = s & "GROUP BY d.Level5Code" & vbCrLf
    SaveQuery "qryTreeRollup", "√—’œ… „Ì“«‰ «·„—«Ã⁄… „Ã„¯⁄… ⁄·Ï ﬂ· „” ÊÏ „‰ ‘Ã—… «·Õ”«»« ", s
End Sub

Private Sub Q_TrialBalanceTreeQuery()
    Dim s As String
    s = "SELECT a.AccountCode, a.AccountName, IIf(a.AccountType = 'ASSET', '√’Ê·', IIf(a.AccountType = 'LIABILITY', 'Œ’Ê„', IIf(a.AccountType = 'EQUITY', 'ÕﬁÊﬁ „·ﬂÌ…', IIf(a.AccountType = 'REVENUE', '≈Ì—«œ« ', '„’—Ê›« ')))) AS TypeName, a.AccountLevel, a.TreeKey, a.IsPosting," & vbCrLf
    s = s & "       r.SumOpening AS OpeningBalance, r.SumDebit AS PeriodDebit, r.SumCredit AS PeriodCredit," & vbCrLf
    s = s & "       r.SumClosing AS ClosingBalance" & vbCrLf
    s = s & "FROM [@Accounts] AS a INNER JOIN qryTreeRollup AS r ON a.AccountCode = r.TreeCode" & vbCrLf
    s = s & "ORDER BY a.TreeKey" & vbCrLf
    SaveQuery "TrialBalanceTreeQuery", "„Ì“«‰ «·„—«Ã⁄… »«·„” ÊÌ« : ﬂ· Õ”«» —∆Ì”Ì »„Ã„Ê⁄ Õ”«»« Â «· «»⁄…", s
End Sub

Private Sub Q_qryIncomeMoves()
    Dim s As String
    s = "SELECT l.AccountCode, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit" & vbCrLf
    s = s & "FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID" & vbCrLf
    s = s & "WHERE e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd') AND e.SourceType <> 'YEAR_CLOSE'" & vbCrLf
    s = s & "GROUP BY l.AccountCode" & vbCrLf
    SaveQuery "qryIncomeMoves", "Õ—ﬂ… «·Õ”«»«  ›Ì «·› —… »œÊ‰ ﬁÌÊœ ≈ﬁ›«· «·”‰…", s
End Sub

Private Sub Q_qryCompareMoves()
    Dim s As String
    s = "SELECT l.AccountCode, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit" & vbCrLf
    s = s & "FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID" & vbCrLf
    s = s & "WHERE e.EntryDate >= QDate('CompareStart') AND e.EntryDate < QDate('CompareEnd') AND e.SourceType <> 'YEAR_CLOSE'" & vbCrLf
    s = s & "GROUP BY l.AccountCode" & vbCrLf
    SaveQuery "qryCompareMoves", "Õ—ﬂ… «·Õ”«»«  ›Ì › —… «·„ﬁ«—‰… »œÊ‰ ﬁÌÊœ ≈ﬁ›«· «·”‰…", s
End Sub

Private Sub Q_qryIncomeAccounts()
    Dim s As String
    s = "SELECT a.AccountCode, a.AccountName, a.TreeKey," & vbCrLf
    s = s & "       IIf(a.Level2Code = 41, 1, IIf(a.Level2Code = 51, 2, IIf(a.Level2Code = 52, 3," & vbCrLf
    s = s & "           IIf(a.AccountType = 'REVENUE', 4, 5)))) AS SectionNo," & vbCrLf
    s = s & "       IIf(a.AccountType = 'REVENUE', 1, -1) * (CCur(Nz(c.SumCredit, 0)) - CCur(Nz(c.SumDebit, 0))) AS CurrentAmount," & vbCrLf
    s = s & "       IIf(a.AccountType = 'REVENUE', 1, -1) * (CCur(Nz(p.SumCredit, 0)) - CCur(Nz(p.SumDebit, 0))) AS PriorAmount" & vbCrLf
    s = s & "FROM ([@Accounts] AS a LEFT JOIN qryIncomeMoves AS c ON a.AccountCode = c.AccountCode)" & vbCrLf
    s = s & "     LEFT JOIN qryCompareMoves AS p ON a.AccountCode = p.AccountCode" & vbCrLf
    s = s & "WHERE a.AccountType IN ('REVENUE', 'EXPENSE') AND (c.AccountCode Is Not Null OR p.AccountCode Is Not Null)" & vbCrLf
    SaveQuery "qryIncomeAccounts", "Õ”«»«  ﬁ«∆„… «·œŒ·: ’«›Ì Õ—ﬂ… ﬂ· Õ”«» ≈Ì—«œ«  √Ê „’—Ê›«  ›Ì «·› —… Ê› —… «·„ﬁ«—‰…", s
End Sub

Private Sub Q_IncomeStatementQuery()
    Dim s As String
    s = "SELECT q.SectionNo * 10 + 1 AS Block, q.TreeKey AS AccountKey, 'A' AS RowKind, q.AccountName AS Caption," & vbCrLf
    s = s & "       q.AccountCode AS LineAccount, q.CurrentAmount AS CurrentValue, q.PriorAmount AS PriorValue" & vbCrLf
    s = s & "FROM qryIncomeAccounts AS q" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 10, '', 'H', '≈Ì—«œ«  «·‰‘«ÿ', Null, Null, Null" & vbCrLf
    s = s & "FROM Settings AS z WHERE z.SettingID = 1" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 12, '', 'T', '’«›Ì ≈Ì—«œ«  «·‰‘«ÿ', Null, CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.PriorAmount, 0)), 0))" & vbCrLf
    s = s & "FROM qryIncomeAccounts AS q" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 20, '', 'H', ' ﬂ·›… «·„»Ì⁄« ', Null, Null, Null" & vbCrLf
    s = s & "FROM Settings AS z WHERE z.SettingID = 1" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 22, '', 'T', '≈Ã„«·Ì  ﬂ·›… «·„»Ì⁄« ', Null, CCur(Nz(Sum(IIf(q.SectionNo = 2, 1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 2, 1 * q.PriorAmount, 0)), 0))" & vbCrLf
    s = s & "FROM qryIncomeAccounts AS q" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 30, '', 'H', '«·„’—Ê›«  «· ‘€Ì·Ì… Ê«·≈œ«—Ì…', Null, Null, Null" & vbCrLf
    s = s & "FROM Settings AS z WHERE z.SettingID = 1" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 32, '', 'T', '≈Ã„«·Ì «·„’—Ê›«  «· ‘€Ì·Ì… Ê«·≈œ«—Ì…', Null, CCur(Nz(Sum(IIf(q.SectionNo = 3, 1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 3, 1 * q.PriorAmount, 0)), 0))" & vbCrLf
    s = s & "FROM qryIncomeAccounts AS q" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 40, '', 'H', '≈Ì—«œ«  √Œ—Ï', Null, Null, Null" & vbCrLf
    s = s & "FROM Settings AS z WHERE z.SettingID = 1" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 42, '', 'T', '≈Ã„«·Ì «·≈Ì—«œ«  «·√Œ—Ï', Null, CCur(Nz(Sum(IIf(q.SectionNo = 4, 1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 4, 1 * q.PriorAmount, 0)), 0))" & vbCrLf
    s = s & "FROM qryIncomeAccounts AS q" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 50, '', 'H', '„’—Ê›«  √Œ—Ï', Null, Null, Null" & vbCrLf
    s = s & "FROM Settings AS z WHERE z.SettingID = 1" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 52, '', 'T', '≈Ã„«·Ì «·„’—Ê›«  «·√Œ—Ï', Null, CCur(Nz(Sum(IIf(q.SectionNo = 5, 1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 5, 1 * q.PriorAmount, 0)), 0))" & vbCrLf
    s = s & "FROM qryIncomeAccounts AS q" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 25, '', 'R', '„Ã„· «·—»Õ', Null, CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 2, -1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.PriorAmount, 0) + IIf(q.SectionNo = 2, -1 * q.PriorAmount, 0)), 0))" & vbCrLf
    s = s & "FROM qryIncomeAccounts AS q" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 35, '', 'R', '«·—»Õ «· ‘€Ì·Ì', Null, CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 2, -1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 3, -1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.PriorAmount, 0) + IIf(q.SectionNo = 2, -1 * q.PriorAmount, 0) + IIf(q.SectionNo = 3, -1 * q.PriorAmount, 0)), 0))" & vbCrLf
    s = s & "FROM qryIncomeAccounts AS q" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 60, '', 'R', '’«›Ì «·—»Õ («·Œ”«—…)', Null, CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 2, -1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 3, -1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 4, 1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 5, -1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.PriorAmount, 0) + IIf(q.SectionNo = 2, -1 * q.PriorAmount, 0) + IIf(q.SectionNo = 3, -1 * q.PriorAmount, 0) + IIf(q.SectionNo = 4, 1 * q.PriorAmount, 0) + IIf(q.SectionNo = 5, -1 * q.PriorAmount, 0)), 0))" & vbCrLf
    s = s & "FROM qryIncomeAccounts AS q" & vbCrLf
    s = s & "ORDER BY Block, AccountKey" & vbCrLf
    SaveQuery "IncomeStatementQuery", "ﬁ«∆„… «·œŒ·: «·≈Ì—«œ«  Ê«· ﬂ«·Ì› Ê«·„’—Ê›«  Ê„Ã„· Ê’«›Ì «·—»Õ° „⁄ › —… «·„ﬁ«—‰…", s
End Sub

Private Sub Q_qryCenterMoves()
    Dim s As String
    s = "SELECT IIf(l.CostCenterID Is Null, 0, l.CostCenterID) AS CenterKey, l.AccountCode, a.AccountName, a.TreeKey," & vbCrLf
    s = s & "       a.Level2Code, IIf(a.AccountType = 'REVENUE', 1, -1) * (Sum(l.Credit) - Sum(l.Debit)) AS CenterAmount" & vbCrLf
    s = s & "FROM (JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID)" & vbCrLf
    s = s & "     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode" & vbCrLf
    s = s & "WHERE e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd') AND e.SourceType <> 'YEAR_CLOSE' AND a.AccountType IN ('REVENUE', 'EXPENSE')" & vbCrLf
    s = s & "GROUP BY IIf(l.CostCenterID Is Null, 0, l.CostCenterID), l.AccountCode, a.AccountName, a.TreeKey, a.Level2Code," & vbCrLf
    s = s & "         a.AccountType" & vbCrLf
    SaveQuery "qryCenterMoves", "’«›Ì Õ—ﬂ… ﬂ· Õ”«» ≈Ì—«œ«  √Ê „’—Ê›«  ·ﬂ· „—ﬂ“  ﬂ·›… ›Ì «·› —…", s
End Sub

Private Sub Q_qryCenterNames()
    Dim s As String
    s = "SELECT CostCenterID AS CenterKey, CenterCode, CenterName" & vbCrLf
    s = s & "FROM [@CostCenters]" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 0, '-', '€Ì— „Ê“⁄'" & vbCrLf
    s = s & "FROM Settings AS z" & vbCrLf
    s = s & "WHERE z.SettingID = 1" & vbCrLf
    SaveQuery "qryCenterNames", "„—«ﬂ“ «· ﬂ·›… Ê„⁄Â« ´€Ì— „Ê“⁄ª", s
End Sub

Private Sub Q_qryCenterSums()
    Dim s As String
    s = "SELECT CenterKey, Sum(IIf(Level2Code = 41 Or Level2Code = 42, CenterAmount, 0)) AS SumRevenue," & vbCrLf
    s = s & "       Sum(IIf(Level2Code = 51, CenterAmount, 0)) AS SumCostOfSales," & vbCrLf
    s = s & "       Sum(IIf(Level2Code = 52 Or Level2Code = 53, CenterAmount, 0)) AS SumExpenses" & vbCrLf
    s = s & "FROM qryCenterMoves" & vbCrLf
    s = s & "GROUP BY CenterKey" & vbCrLf
    SaveQuery "qryCenterSums", "«·≈Ì—«œ«  Ê ﬂ·›… «·„»Ì⁄«  Ê«·„’—Ê›«  ·ﬂ· „—ﬂ“  ﬂ·›…", s
End Sub

Private Sub Q_CostCenterProfitQuery()
    Dim s As String
    s = "SELECT n.CenterKey, n.CenterCode, n.CenterName, s.SumRevenue AS Revenue, s.SumCostOfSales AS CostOfSales," & vbCrLf
    s = s & "       s.SumRevenue - s.SumCostOfSales AS GrossProfit, s.SumExpenses AS Expenses," & vbCrLf
    s = s & "       s.SumRevenue - s.SumCostOfSales - s.SumExpenses AS NetProfit" & vbCrLf
    s = s & "FROM qryCenterNames AS n INNER JOIN qryCenterSums AS s ON n.CenterKey = s.CenterKey" & vbCrLf
    SaveQuery "CostCenterProfitQuery", "ﬁ«∆„… «·œŒ· ·ﬂ· „—ﬂ“  ﬂ·›…: «·≈Ì—«œ« °  ﬂ·›… «·„»Ì⁄« ° „Ã„· «·—»Õ° «·„’—Ê›« ° ’«›Ì «·—»Õ", s
End Sub

Private Sub Q_CostCenterAccountsQuery()
    Dim s As String
    s = "SELECT n.CenterKey, n.CenterName, m.AccountCode, m.AccountName, m.TreeKey," & vbCrLf
    s = s & "       IIf(m.Level2Code = 41 Or m.Level2Code = 42, '≈Ì—«œ« ', IIf(m.Level2Code = 51, ' ﬂ·›… «·„»Ì⁄« ', '„’—Ê›« '))" & vbCrLf
    s = s & "           AS SectionName, m.CenterAmount" & vbCrLf
    s = s & "FROM qryCenterNames AS n INNER JOIN qryCenterMoves AS m ON n.CenterKey = m.CenterKey" & vbCrLf
    SaveQuery "CostCenterAccountsQuery", "≈Ì—«œ«  Ê„’—Ê›«  ﬂ· „—ﬂ“  ﬂ·›… »«·Õ”«»« ", s
End Sub

Private Sub Q_qryBudgetMonths()
    Dim s As String
    s = "SELECT l.BudgetLineID, h.BudgetYear, 1 AS MonthNo, h.BudgetYear * 100 + 1 AS MonthKey, l.M1 AS PlanAmount" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 2, h.BudgetYear * 100 + 2, l.M2" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 3, h.BudgetYear * 100 + 3, l.M3" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 4, h.BudgetYear * 100 + 4, l.M4" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 5, h.BudgetYear * 100 + 5, l.M5" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 6, h.BudgetYear * 100 + 6, l.M6" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 7, h.BudgetYear * 100 + 7, l.M7" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 8, h.BudgetYear * 100 + 8, l.M8" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 9, h.BudgetYear * 100 + 9, l.M9" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 10, h.BudgetYear * 100 + 10, l.M10" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 11, h.BudgetYear * 100 + 11, l.M11" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT l.BudgetLineID, h.BudgetYear, 12, h.BudgetYear * 100 + 12, l.M12" & vbCrLf
    s = s & "FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID" & vbCrLf
    SaveQuery "qryBudgetMonths", "√‘Â— «·„Ê«“‰…: ”ÿ— ·ﬂ· ‘Â— „‰ ﬂ· ”ÿ— „Ê«“‰…", s
End Sub

Private Sub Q_qryBudgetPlanned()
    Dim s As String
    s = "SELECT BudgetLineID, Sum(PlanAmount) AS SumPlan" & vbCrLf
    s = s & "FROM qryBudgetMonths" & vbCrLf
    s = s & "WHERE BudgetYear = Year(QDate('PeriodStart')) AND MonthKey >= Year(QDate('PeriodStart')) * 100 + Month(QDate('PeriodStart'))" & vbCrLf
    s = s & "      AND MonthKey <= Year(DateAdd('d', -1, QDate('PeriodEnd'))) * 100 + Month(DateAdd('d', -1, QDate('PeriodEnd')))" & vbCrLf
    s = s & "GROUP BY BudgetLineID" & vbCrLf
    SaveQuery "qryBudgetPlanned", "„»·€ «·„Ê«“‰… ·ﬂ· ”ÿ— ›Ì √‘Â— «·› —…", s
End Sub

Private Sub Q_qryBudgetActual()
    Dim s As String
    s = "SELECT b.BudgetLineID, Sum(IIf(a.AccountType = 'REVENUE', l.Credit - l.Debit, l.Debit - l.Credit)) AS SumActual" & vbCrLf
    s = s & "FROM Budgets AS h, BudgetLines AS b, Accounts AS a, JournalEntries AS e, JournalLines AS l, Accounts AS d" & vbCrLf
    s = s & "WHERE h.BudgetYear = Year(QDate('PeriodStart')) AND b.BudgetID = h.BudgetID AND a.AccountCode = b.AccountCode" & vbCrLf
    s = s & "      AND l.EntryID = e.EntryID AND d.AccountCode = l.AccountCode AND (d.Level1Code = b.AccountCode OR d.Level2Code = b.AccountCode OR d.Level3Code = b.AccountCode OR d.Level4Code = b.AccountCode OR d.Level5Code = b.AccountCode)" & vbCrLf
    s = s & "      AND (b.CostCenterID Is Null OR l.CostCenterID = b.CostCenterID)" & vbCrLf
    s = s & "      AND e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd') AND e.SourceType <> 'YEAR_CLOSE'" & vbCrLf
    s = s & "GROUP BY b.BudgetLineID" & vbCrLf
    SaveQuery "qryBudgetActual", "«·›⁄·Ì ·ﬂ· ”ÿ— „Ê«“‰… ›Ì «·› —… „‰ «·ﬁÌÊœ", s
End Sub

Private Sub Q_BudgetVsActualQuery()
    Dim s As String
    s = "SELECT b.BudgetLineID, b.AccountCode, a.AccountName, a.TreeKey, a.AccountType," & vbCrLf
    s = s & "       IIf(a.AccountType = 'REVENUE', '«·≈Ì—«œ« ', '«·„’—Ê›« ') AS SectionName," & vbCrLf
    s = s & "       IIf(c.CenterName Is Null, 'ﬂ· «·„—«ﬂ“', c.CenterName) AS BudgetCenter," & vbCrLf
    s = s & "       CCur(Nz(p.SumPlan, 0)) AS BudgetAmount, CCur(Nz(x.SumActual, 0)) AS ActualAmount," & vbCrLf
    s = s & "       CCur(Nz(x.SumActual, 0)) - CCur(Nz(p.SumPlan, 0)) AS Variance," & vbCrLf
    s = s & "       IIf(CCur(Nz(p.SumPlan, 0)) = 0, Null, (CCur(Nz(x.SumActual, 0)) - CCur(Nz(p.SumPlan, 0))) / CCur(Nz(p.SumPlan, 0))) AS VariancePct," & vbCrLf
    s = s & "       IIf(CCur(Nz(x.SumActual, 0)) = CCur(Nz(p.SumPlan, 0)), '„ÿ«»ﬁ', IIf(IIf(a.AccountType = 'REVENUE', 1, 0) =" & vbCrLf
    s = s & "           IIf(CCur(Nz(x.SumActual, 0)) > CCur(Nz(p.SumPlan, 0)), 1, 0), '„·«∆„', '€Ì— „·«∆„')) AS VarianceNote" & vbCrLf
    s = s & "FROM ((((Budgets AS h INNER JOIN BudgetLines AS b ON h.BudgetID = b.BudgetID)" & vbCrLf
    s = s & "       INNER JOIN [@Accounts] AS a ON b.AccountCode = a.AccountCode)" & vbCrLf
    s = s & "      LEFT JOIN [@CostCenters] AS c ON b.CostCenterID = c.CostCenterID)" & vbCrLf
    s = s & "     LEFT JOIN qryBudgetPlanned AS p ON b.BudgetLineID = p.BudgetLineID)" & vbCrLf
    s = s & "     LEFT JOIN qryBudgetActual AS x ON b.BudgetLineID = x.BudgetLineID" & vbCrLf
    s = s & "WHERE h.BudgetYear = Year(QDate('PeriodStart'))" & vbCrLf
    SaveQuery "BudgetVsActualQuery", "«·„Ê«“‰… „ﬁ«»· «·›⁄·Ì ›Ì «·› —…: «·«‰Õ—«› Ê‰”» Â° ÊÂ· ÂÊ „·«∆„", s
End Sub

Private Sub Q_qryBalanceAt()
    Dim s As String
    s = "SELECT l.AccountCode, Sum(l.Debit) - Sum(l.Credit) AS NetAt" & vbCrLf
    s = s & "FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID" & vbCrLf
    s = s & "WHERE e.EntryDate < QDate('PeriodEnd')" & vbCrLf
    s = s & "GROUP BY l.AccountCode" & vbCrLf
    SaveQuery "qryBalanceAt", "—’Ìœ ﬂ· Õ”«» ›Ì ‰Â«Ì… «·› —… („œÌ‰ „ÊÃ»)", s
End Sub

Private Sub Q_qryBalanceCompare()
    Dim s As String
    s = "SELECT l.AccountCode, Sum(l.Debit) - Sum(l.Credit) AS NetCompare" & vbCrLf
    s = s & "FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID" & vbCrLf
    s = s & "WHERE e.EntryDate < QDate('CompareEnd')" & vbCrLf
    s = s & "GROUP BY l.AccountCode" & vbCrLf
    SaveQuery "qryBalanceCompare", "—’Ìœ ﬂ· Õ”«» ›Ì ‰Â«Ì… › —… «·„ﬁ«—‰… („œÌ‰ „ÊÃ»)", s
End Sub

Private Sub Q_qryBalanceAccounts()
    Dim s As String
    s = "SELECT a.AccountCode, a.AccountName, a.TreeKey, a.Level1Code, a.Level2Code," & vbCrLf
    s = s & "       IIf(a.AccountType = 'ASSET', 1, -1) * CCur(Nz(b.NetAt, 0)) AS CurrentAmount," & vbCrLf
    s = s & "       IIf(a.AccountType = 'ASSET', 1, -1) * CCur(Nz(c.NetCompare, 0)) AS PriorAmount" & vbCrLf
    s = s & "FROM ([@Accounts] AS a LEFT JOIN qryBalanceAt AS b ON a.AccountCode = b.AccountCode)" & vbCrLf
    s = s & "     LEFT JOIN qryBalanceCompare AS c ON a.AccountCode = c.AccountCode" & vbCrLf
    s = s & "WHERE a.AccountType IN ('ASSET', 'LIABILITY', 'EQUITY') AND (CCur(Nz(b.NetAt, 0)) <> 0 OR CCur(Nz(c.NetCompare, 0)) <> 0)" & vbCrLf
    SaveQuery "qryBalanceAccounts", "Õ”«»«  «·„Ì“«‰Ì…: —’Ìœ ﬂ· Õ”«» √’Ê· √Ê Œ’Ê„ √Ê ÕﬁÊﬁ „·ﬂÌ… (»ÿ»Ì⁄ Â „ÊÃ»)", s
End Sub

Private Sub Q_qryProfitAt()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(b.NetAt), 0)) AS NetProfitSum" & vbCrLf
    s = s & "FROM qryBalanceAt AS b INNER JOIN Accounts AS a ON b.AccountCode = a.AccountCode" & vbCrLf
    s = s & "WHERE a.AccountType IN ('REVENUE', 'EXPENSE')" & vbCrLf
    SaveQuery "qryProfitAt", "’«›Ì —»Õ «·› —«  €Ì— «·„ﬁ›·… Õ Ï ‰Â«Ì… «·› —… („œÌ‰ „ÊÃ»)", s
End Sub

Private Sub Q_qryProfitCompare()
    Dim s As String
    s = "SELECT CCur(Nz(Sum(c.NetCompare), 0)) AS NetCompareSum" & vbCrLf
    s = s & "FROM qryBalanceCompare AS c INNER JOIN Accounts AS a ON c.AccountCode = a.AccountCode" & vbCrLf
    s = s & "WHERE a.AccountType IN ('REVENUE', 'EXPENSE')" & vbCrLf
    SaveQuery "qryProfitCompare", "’«›Ì —»Õ «·› —«  €Ì— «·„ﬁ›·… Õ Ï ‰Â«Ì… › —… «·„ﬁ«—‰… („œÌ‰ „ÊÃ»)", s
End Sub

Private Sub Q_qryBalanceItems()
    Dim s As String
    s = "SELECT q.Level1Code AS ClassNo, q.Level2Code AS GroupCode, q.CurrentAmount AS CurrentValue, q.PriorAmount AS PriorValue" & vbCrLf
    s = s & "FROM qryBalanceAccounts AS q" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 3, 32, -x.NetProfitSum, -y.NetCompareSum" & vbCrLf
    s = s & "FROM qryProfitAt AS x, qryProfitCompare AS y" & vbCrLf
    SaveQuery "qryBalanceItems", "»‰Êœ «·„Ì“«‰Ì… »„Ã„Ê⁄« Â«° Ê„⁄Â« ’«›Ì «·—»Õ €Ì— «·„ﬁ›· ›Ì «·√—»«Õ «·„Õ Ã“… (32)", s
End Sub

Private Sub Q_BalanceSheetQuery()
    Dim s As String
    s = "SELECT q.Level1Code AS ClassNo, g.TreeKey AS GroupKey, 1 AS Pos, q.TreeKey AS AccountKey, 'A' AS RowKind," & vbCrLf
    s = s & "       q.AccountName AS Caption, q.AccountCode AS LineAccount, q.CurrentAmount AS CurrentValue," & vbCrLf
    s = s & "       q.PriorAmount AS PriorValue" & vbCrLf
    s = s & "FROM qryBalanceAccounts AS q INNER JOIN [@Accounts] AS g ON q.Level2Code = g.AccountCode" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 3, g.TreeKey, 1, 'Z', 'A', '’«›Ì —»Õ (Œ”«—…) «·› —«  €Ì— «·„ﬁ›·…', Null, -x.NetProfitSum, -y.NetCompareSum" & vbCrLf
    s = s & "FROM [@Accounts] AS g, qryProfitAt AS x, qryProfitCompare AS y" & vbCrLf
    s = s & "WHERE g.AccountCode = 32" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT c.AccountCode, '', 0, '', 'C', c.AccountName, Null, Null, Null" & vbCrLf
    s = s & "FROM [@Accounts] AS c" & vbCrLf
    s = s & "WHERE c.AccountCode IN (1, 2, 3)" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT g.Level1Code, g.TreeKey, 0, '', 'G', g.AccountName, Null, Null, Null" & vbCrLf
    s = s & "FROM [@Accounts] AS g" & vbCrLf
    s = s & "WHERE g.AccountCode IN (SELECT GroupCode FROM qryBalanceItems)" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT g.Level1Code, g.TreeKey, 2, '', 'S', g.AccountName, Null, Sum(i.CurrentValue), Sum(i.PriorValue)" & vbCrLf
    s = s & "FROM [@Accounts] AS g INNER JOIN qryBalanceItems AS i ON g.AccountCode = i.GroupCode" & vbCrLf
    s = s & "GROUP BY g.Level1Code, g.TreeKey, g.AccountName" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT i.ClassNo, '~', 9, '', 'T', IIf(i.ClassNo = 1, '≈Ã„«·Ì «·√’Ê·', IIf(i.ClassNo = 2, '≈Ã„«·Ì «·Œ’Ê„', '≈Ã„«·Ì ÕﬁÊﬁ «·„·ﬂÌ…')), Null, Sum(i.CurrentValue), Sum(i.PriorValue)" & vbCrLf
    s = s & "FROM qryBalanceItems AS i" & vbCrLf
    s = s & "GROUP BY i.ClassNo" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 4, '', 9, '', 'T', '≈Ã„«·Ì «·Œ’Ê„ ÊÕﬁÊﬁ «·„·ﬂÌ…', Null, CCur(Nz(Sum(i.CurrentValue), 0)), CCur(Nz(Sum(i.PriorValue), 0))" & vbCrLf
    s = s & "FROM qryBalanceItems AS i" & vbCrLf
    s = s & "WHERE i.ClassNo IN (2, 3)" & vbCrLf
    s = s & "ORDER BY ClassNo, GroupKey, Pos, AccountKey" & vbCrLf
    SaveQuery "BalanceSheetQuery", "«·„Ì“«‰Ì… «·⁄„Ê„Ì… ›Ì ‰Â«Ì… «·› —…: «·√’Ê· = «·Œ’Ê„ + ÕﬁÊﬁ «·„·ﬂÌ…° „⁄ › —… «·„ﬁ«—‰…", s
End Sub

Private Sub Q_OpeningBalancesReportQuery()
    Dim s As String
    s = "SELECT 1 AS SectionNo, '«·Õ”«»« ' AS SectionName, CStr(a.AccountCode) AS ItemCode, a.AccountName AS ItemName," & vbCrLf
    s = s & "       IIf(Sum(l.Debit) - Sum(l.Credit) > 0, Sum(l.Debit) - Sum(l.Credit), 0) AS DebitBalance," & vbCrLf
    s = s & "       IIf(Sum(l.Debit) - Sum(l.Credit) < 0, Sum(l.Credit) - Sum(l.Debit), 0) AS CreditBalance, 0 AS ItemQty" & vbCrLf
    s = s & "FROM (JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)" & vbCrLf
    s = s & "     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode" & vbCrLf
    s = s & "WHERE e.EntryDate < QDate('PeriodStart')" & vbCrLf
    s = s & "GROUP BY a.AccountCode, a.AccountName" & vbCrLf
    s = s & "HAVING Round(Sum(l.Debit) - Sum(l.Credit), 2) <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 2, '«·⁄„·«¡', CStr(c.CustomerID), c.CustomerName," & vbCrLf
    s = s & "       IIf(Sum(g.Debit) - Sum(g.Credit) > 0, Sum(g.Debit) - Sum(g.Credit), 0)," & vbCrLf
    s = s & "       IIf(Sum(g.Debit) - Sum(g.Credit) < 0, Sum(g.Credit) - Sum(g.Debit), 0), 0" & vbCrLf
    s = s & "FROM qryCustomerLedger AS g INNER JOIN [@Customers] AS c ON g.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE g.EntryDate < QDate('PeriodStart')" & vbCrLf
    s = s & "GROUP BY c.CustomerID, c.CustomerName" & vbCrLf
    s = s & "HAVING Round(Sum(g.Debit) - Sum(g.Credit), 2) <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 3, '«·„Ê—œÊ‰', CStr(s.SupplierID), s.SupplierName," & vbCrLf
    s = s & "       IIf(Sum(g.Debit) - Sum(g.Credit) > 0, Sum(g.Debit) - Sum(g.Credit), 0)," & vbCrLf
    s = s & "       IIf(Sum(g.Debit) - Sum(g.Credit) < 0, Sum(g.Credit) - Sum(g.Debit), 0), 0" & vbCrLf
    s = s & "FROM qrySupplierLedger AS g INNER JOIN [@Suppliers] AS s ON g.SupplierID = s.SupplierID" & vbCrLf
    s = s & "WHERE g.EntryDate < QDate('PeriodStart')" & vbCrLf
    s = s & "GROUP BY s.SupplierID, s.SupplierName" & vbCrLf
    s = s & "HAVING Round(Sum(g.Debit) - Sum(g.Credit), 2) <> 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 4, '«·„Œ“Ê‰', p.ProductCode, p.ProductName, Round(Sum(t.Quantity * t.UnitCost), 2), 0, Sum(t.Quantity)" & vbCrLf
    s = s & "FROM InventoryTransactions AS t INNER JOIN Products AS p ON t.ProductID = p.ProductID" & vbCrLf
    s = s & "WHERE t.TransactionDate < QDate('PeriodStart')" & vbCrLf
    s = s & "GROUP BY p.ProductID, p.ProductCode, p.ProductName" & vbCrLf
    s = s & "HAVING Round(Sum(t.Quantity), 3) <> 0" & vbCrLf
    SaveQuery "OpeningBalancesReportQuery", "√—’œ… √Ê· «·„œ… ›Ì »œ«Ì… ÌÊ„ PeriodStart: «·Õ”«»« ° Ê«·⁄„·«¡° Ê«·„Ê—œÊ‰° Ê«·„Œ“Ê‰ »«·ﬂ„Ì… Ê«·ﬁÌ„… (docs/54)", s
End Sub

Private Sub Q_AccountTreeQuery()
    Dim s As String
    s = "SELECT a.AccountCode, a.AccountName, IIf(a.AccountType = 'ASSET', '√’Ê·', IIf(a.AccountType = 'LIABILITY', 'Œ’Ê„', IIf(a.AccountType = 'EQUITY', 'ÕﬁÊﬁ „·ﬂÌ…', IIf(a.AccountType = 'REVENUE', '≈Ì—«œ« ', '„’—Ê›« ')))) AS TypeName, a.AccountLevel, a.TreeKey," & vbCrLf
    s = s & "       a.ParentCode, IIf(a.IsPosting, '›—⁄Ì', '—∆Ì”Ì') AS KindName, a.IsPosting, a.IsActive" & vbCrLf
    s = s & "FROM [@Accounts] AS a" & vbCrLf
    s = s & "ORDER BY a.TreeKey" & vbCrLf
    SaveQuery "AccountTreeQuery", "‘Ã—… «·Õ”«»« : ﬂ· Õ”«» »„” Ê«Â Ê‰Ê⁄Â ÊÂ· Ìﬁ»· «·ﬁÌÊœ", s
End Sub

Private Sub Q_qrySalesInvoiceLineTotals()
    Dim s As String
    s = "SELECT SalesInvoiceID, Sum(LineTotal) AS LinesTotal" & vbCrLf
    s = s & "FROM SalesInvoiceDetails" & vbCrLf
    s = s & "GROUP BY SalesInvoiceID" & vbCrLf
    SaveQuery "qrySalesInvoiceLineTotals", "„Ã„Ê⁄ √”ÿ— ﬂ· ›« Ê—… »Ì⁄", s
End Sub

Private Sub Q_qryPurchaseInvoiceLineTotals()
    Dim s As String
    s = "SELECT PurchaseInvoiceID, Sum(LineTotal) AS LinesTotal" & vbCrLf
    s = s & "FROM PurchaseInvoiceDetails" & vbCrLf
    s = s & "GROUP BY PurchaseInvoiceID" & vbCrLf
    SaveQuery "qryPurchaseInvoiceLineTotals", "„Ã„Ê⁄ √”ÿ— ﬂ· ›« Ê—… ‘—«¡", s
End Sub

Private Sub Q_qrySalesReturnedQty()
    Dim s As String
    s = "SELECT SalesDetailID, Sum(Quantity) AS QtyReturned" & vbCrLf
    s = s & "FROM SalesReturnDetails" & vbCrLf
    s = s & "GROUP BY SalesDetailID" & vbCrLf
    SaveQuery "qrySalesReturnedQty", "«·ﬂ„Ì… «·„— Ã⁄… „‰ ﬂ· ”ÿ— ›« Ê—… »Ì⁄", s
End Sub

Private Sub Q_qryPurchaseReturnedQty()
    Dim s As String
    s = "SELECT PurchaseDetailID, Sum(Quantity) AS QtyReturned" & vbCrLf
    s = s & "FROM PurchaseReturnDetails" & vbCrLf
    s = s & "GROUP BY PurchaseDetailID" & vbCrLf
    SaveQuery "qryPurchaseReturnedQty", "«·ﬂ„Ì… «·„— Ã⁄… ··„Ê—œ „‰ ﬂ· ”ÿ— ›« Ê—… ‘—«¡", s
End Sub

Private Sub Q_IntegrityCheckQuery()
    Dim s As String
    s = "SELECT 'STOCK_MISMATCH' AS IssueCode, '«·ﬂ„Ì… «·„”Ã·… ·«  ÿ«»ﬁ Õ—ﬂ«  «·„Œ“Ê‰' AS IssueText," & vbCrLf
    s = s & "       'Products' AS SourceTable, p.ProductID AS RecordID," & vbCrLf
    s = s & "       CCur(Nz(l.LedgerQty, 0)) AS ExpectedValue, CCur(p.CurrentQuantity) AS ActualValue" & vbCrLf
    s = s & "FROM Products AS p LEFT JOIN qryProductLedger AS l ON p.ProductID = l.ProductID" & vbCrLf
    s = s & "WHERE p.CurrentQuantity <> CCur(Nz(l.LedgerQty, 0))" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'NEGATIVE_STOCK', '—’Ìœ «·„‰ Ã ”«·»', 'Products', p.ProductID, CCur(0)," & vbCrLf
    s = s & "       CCur(p.CurrentQuantity)" & vbCrLf
    s = s & "FROM Products AS p" & vbCrLf
    s = s & "WHERE p.CurrentQuantity < 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CUSTOMER_BALANCE', '—’Ìœ «·⁄„Ì· «·„”Ã· ·« Ìÿ«»ﬁ «·Õ—ﬂ« ', 'Customers', b.CustomerID," & vbCrLf
    s = s & "       CCur(b.Balance), CCur(b.CachedBalance)" & vbCrLf
    s = s & "FROM CustomerBalanceQuery AS b" & vbCrLf
    s = s & "WHERE b.Balance <> b.CachedBalance" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SUPPLIER_BALANCE', '—’Ìœ «·„Ê—œ «·„”Ã· ·« Ìÿ«»ﬁ «·Õ—ﬂ« ', 'Suppliers', b.SupplierID," & vbCrLf
    s = s & "       CCur(b.Balance), CCur(b.CachedBalance)" & vbCrLf
    s = s & "FROM SupplierBalanceQuery AS b" & vbCrLf
    s = s & "WHERE b.Balance <> b.CachedBalance" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALE_TOTAL', '≈Ã„«·Ì ›« Ê—… «·»Ì⁄ ·« Ì”«ÊÌ „Ã„Ê⁄ √”ÿ—Â«', 'SalesInvoices'," & vbCrLf
    s = s & "       h.SalesInvoiceID, CCur(Nz(t.LinesTotal, 0)), CCur(h.TotalAmount)" & vbCrLf
    s = s & "FROM SalesInvoices AS h LEFT JOIN qrySalesInvoiceLineTotals AS t" & vbCrLf
    s = s & "     ON h.SalesInvoiceID = t.SalesInvoiceID" & vbCrLf
    s = s & "WHERE h.TotalAmount <> CCur(Nz(t.LinesTotal, 0)) OR t.SalesInvoiceID Is Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PURCHASE_TOTAL', '≈Ã„«·Ì ›« Ê—… «·‘—«¡ ·« Ì”«ÊÌ „Ã„Ê⁄ √”ÿ—Â«', 'PurchaseInvoices'," & vbCrLf
    s = s & "       h.PurchaseInvoiceID, CCur(Nz(t.LinesTotal, 0)), CCur(h.TotalAmount)" & vbCrLf
    s = s & "FROM PurchaseInvoices AS h LEFT JOIN qryPurchaseInvoiceLineTotals AS t" & vbCrLf
    s = s & "     ON h.PurchaseInvoiceID = t.PurchaseInvoiceID" & vbCrLf
    s = s & "WHERE h.TotalAmount <> CCur(Nz(t.LinesTotal, 0)) OR t.PurchaseInvoiceID Is Null" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'CREDIT_NOT_ALLOWED', '»Ì⁄ ¬Ã· ·⁄„Ì· €Ì— „”„ÊÕ ·Â »«·¬Ã·', 'SalesInvoices'," & vbCrLf
    s = s & "       h.SalesInvoiceID, CCur(0), CCur(h.RemainingAmount)" & vbCrLf
    s = s & "FROM SalesInvoices AS h INNER JOIN Customers AS c ON h.CustomerID = c.CustomerID" & vbCrLf
    s = s & "WHERE h.RemainingAmount > 0 AND c.AllowCredit = 0" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RETURN_CUSTOMER', '⁄„Ì· «·„— Ã⁄ ÌŒ ·› ⁄‰ ⁄„Ì· «·›« Ê—… «·√’·Ì…', 'SalesReturns'," & vbCrLf
    s = s & "       r.SalesReturnID, CCur(h.CustomerID), CCur(r.CustomerID)" & vbCrLf
    s = s & "FROM SalesReturns AS r INNER JOIN SalesInvoices AS h ON r.SalesInvoiceID = h.SalesInvoiceID" & vbCrLf
    s = s & "WHERE r.CustomerID <> h.CustomerID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RETURN_LINE_INVOICE', '”ÿ— «·„— Ã⁄ „‰ ›« Ê—… €Ì— ›« Ê—… «·„— Ã⁄', 'SalesReturnDetails'," & vbCrLf
    s = s & "       d.ReturnDetailID, CCur(r.SalesInvoiceID), CCur(o.SalesInvoiceID)" & vbCrLf
    s = s & "FROM (SalesReturnDetails AS d INNER JOIN SalesReturns AS r ON d.SalesReturnID = r.SalesReturnID)" & vbCrLf
    s = s & "     INNER JOIN SalesInvoiceDetails AS o ON d.SalesDetailID = o.SalesDetailID" & vbCrLf
    s = s & "WHERE o.SalesInvoiceID <> r.SalesInvoiceID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'RETURN_LINE_PRODUCT', '„‰ Ã ”ÿ— «·„— Ã⁄ ÌŒ ·› ⁄‰ „‰ Ã «·”ÿ— «·√’·Ì', 'SalesReturnDetails'," & vbCrLf
    s = s & "       d.ReturnDetailID, CCur(o.ProductID), CCur(d.ProductID)" & vbCrLf
    s = s & "FROM SalesReturnDetails AS d INNER JOIN SalesInvoiceDetails AS o" & vbCrLf
    s = s & "     ON d.SalesDetailID = o.SalesDetailID" & vbCrLf
    s = s & "WHERE d.ProductID <> o.ProductID" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'SALE_RETURN_QTY', '«·ﬂ„Ì… «·„— Ã⁄… √ﬂ»— „‰ «·ﬂ„Ì… «·„»«⁄…', 'SalesInvoiceDetails'," & vbCrLf
    s = s & "       o.SalesDetailID, CCur(o.Quantity), CCur(q.QtyReturned)" & vbCrLf
    s = s & "FROM SalesInvoiceDetails AS o INNER JOIN qrySalesReturnedQty AS q" & vbCrLf
    s = s & "     ON o.SalesDetailID = q.SalesDetailID" & vbCrLf
    s = s & "WHERE q.QtyReturned > o.Quantity" & vbCrLf
    s = s & "UNION ALL" & vbCrLf
    s = s & "SELECT 'PURCHASE_RETURN_QTY', '«·ﬂ„Ì… «·„— Ã⁄… ··„Ê—œ √ﬂ»— „‰ «·ﬂ„Ì… «·„‘ —«…', 'PurchaseInvoiceDetails'," & vbCrLf
    s = s & "       o.PurchaseDetailID, CCur(o.Quantity), CCur(q.QtyReturned)" & vbCrLf
    s = s & "FROM PurchaseInvoiceDetails AS o INNER JOIN qryPurchaseReturnedQty AS q" & vbCrLf
    s = s & "     ON o.PurchaseDetailID = q.PurchaseDetailID" & vbCrLf
    s = s & "WHERE q.QtyReturned > o.Quantity" & vbCrLf
    s = s & "ORDER BY IssueCode, RecordID" & vbCrLf
    SaveQuery "IntegrityCheckQuery", "›Õ’ ”·«„… «·»Ì«‰« : √Ì ”ÿ— Â‰« „‘ﬂ·… ÌÃ» „—«Ã⁄ Â« («·‰ ÌÃ… «·›«—€… = ”·Ì„)", s
End Sub
