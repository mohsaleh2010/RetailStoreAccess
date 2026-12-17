Attribute VB_Name = "modAppData"
'==============================================================================
' modAppData  -  Retail Store Management System (Phase 5)
'
' GENERATED FILE - do not edit by hand.  Source: tools/forms.py
' Runtime data used by modScreens: search SQL templates and the report catalogue.
' Search tokens: {LIKE} quoted Like pattern, {NUM} record number or -1,
'                {FROM} / {TO} date literals (TO is exclusive).
'==============================================================================
Option Compare Database
Option Explicit

Public Function SearchTemplate(ByVal Kind As String) As String
    Dim s As String
    Select Case Kind
        Case "PRODUCT"
            s = "SELECT p.ProductID, p.ProductCode AS [الكود], p.Barcode AS [رقم الباركود], p.ProductName AS [المنتج], p.CurrentQuantity AS [الكمية], p.SellingPrice AS "
            s = s & "[السعر] FROM Products AS p WHERE p.ProductName Like {LIKE} OR p.ProductCode Like {LIKE} OR p.Barcode Like {LIKE} OR p.ProductNameEn Like {LIKE} OR "
            s = s & "p.ProductID = {NUM} ORDER BY p.ProductName"
        Case "CUSTOMER"
            s = "SELECT c.CustomerID, c.CustomerName AS [العميل], c.Mobile AS [رقم الجوال], c.VATNumber AS [الرقم الضريبي], c.CurrentBalance AS [الرصيد] FROM "
            s = s & "[@Customers] AS c WHERE c.CustomerName Like {LIKE} OR c.CustomerNameEn Like {LIKE} OR c.Mobile Like {LIKE} OR c.Phone Like {LIKE} OR c.VATNumber Like "
            s = s & "{LIKE} OR c.CustomerID = {NUM} ORDER BY c.CustomerName"
        Case "SUPPLIER"
            s = "SELECT s.SupplierID, s.SupplierName AS [المورد], s.ContactPerson AS [المسؤول], s.Mobile AS [رقم الجوال], s.CurrentBalance AS [الرصيد] FROM "
            s = s & "[@Suppliers] AS s WHERE s.SupplierName Like {LIKE} OR s.SupplierNameEn Like {LIKE} OR s.ContactPerson Like {LIKE} OR s.Mobile Like {LIKE} OR "
            s = s & "s.VATNumber Like {LIKE} OR s.SupplierID = {NUM} ORDER BY s.SupplierName"
        Case "SALE"
            s = "SELECT h.SalesInvoiceID, h.InvoiceNumber AS [رقم الفاتورة], h.InvoiceDate AS [التاريخ], c.CustomerName AS [العميل], h.TotalAmount AS [الإجمالي], "
            s = s & "h.RemainingAmount AS [المتبقي] FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID WHERE (h.InvoiceNumber Like {LIKE} "
            s = s & "OR c.CustomerName Like {LIKE} OR c.CustomerNameEn Like {LIKE} OR c.Mobile Like {LIKE}) AND h.InvoiceDate >= {FROM} AND h.InvoiceDate < {TO} ORDER BY "
            s = s & "h.InvoiceDate DESC"
        Case "PURCHASE"
            s = "SELECT h.PurchaseInvoiceID, h.InvoiceNumber AS [رقم الفاتورة], h.SupplierInvoiceNo AS [فاتورة المورد], h.InvoiceDate AS [التاريخ], s.SupplierName AS "
            s = s & "[المورد], h.TotalAmount AS [الإجمالي] FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID WHERE (h.InvoiceNumber "
            s = s & "Like {LIKE} OR h.SupplierInvoiceNo Like {LIKE} OR s.SupplierName Like {LIKE} OR s.SupplierNameEn Like {LIKE}) AND h.InvoiceDate >= {FROM} AND "
            s = s & "h.InvoiceDate < {TO} ORDER BY h.InvoiceDate DESC"
    End Select
    SearchTemplate = s
End Function

Public Function SearchColumnCount(ByVal Kind As String) As Integer
    Select Case Kind
        Case "PRODUCT": SearchColumnCount = 6
        Case "CUSTOMER": SearchColumnCount = 5
        Case "SUPPLIER": SearchColumnCount = 5
        Case "SALE": SearchColumnCount = 6
        Case "PURCHASE": SearchColumnCount = 6
    End Select
End Function

Public Function SearchColumnWidths(ByVal Kind As String) As String
    Select Case Kind
        Case "PRODUCT": SearchColumnWidths = "0;1418;1984;5103;1418;1418"
        Case "CUSTOMER": SearchColumnWidths = "0;5103;1984;2552;1701"
        Case "SUPPLIER": SearchColumnWidths = "0;4536;2835;1984;1701"
        Case "SALE": SearchColumnWidths = "0;1984;2268;4536;1701;1701"
        Case "PURCHASE": SearchColumnWidths = "0;1984;1984;2268;3969;1701"
    End Select
End Function

Public Function ReportCount() As Long
    ReportCount = 83
End Function

Public Function ScreenPermission(ByVal FormName As String) As String
    ' Permission needed to open a screen ("" = any logged-in user). Source: forms.SCREEN_PERMISSIONS
    Select Case FormName
        Case "frmPOS": ScreenPermission = "SALES_POS"
        Case "frmSalesInvoice": ScreenPermission = "SALES_VIEW"
        Case "frmSalesReturn": ScreenPermission = "SALES_RETURN"
        Case "frmCustomerPayment": ScreenPermission = "CUSTOMER_PAYMENTS"
        Case "frmCustomers": ScreenPermission = "CUSTOMERS"
        Case "frmSuppliers": ScreenPermission = "SUPPLIERS"
        Case "frmSupplierPayment": ScreenPermission = "SUPPLIER_PAYMENTS"
        Case "frmPurchaseInvoice": ScreenPermission = "PURCHASES"
        Case "frmPurchaseView": ScreenPermission = "PURCHASES"
        Case "frmPurchaseReturn": ScreenPermission = "PURCHASE_RETURN"
        Case "frmProducts": ScreenPermission = "PRODUCTS"
        Case "frmCategories": ScreenPermission = "PRODUCTS"
        Case "frmUnits": ScreenPermission = "PRODUCTS"
        Case "frmProductUnits": ScreenPermission = "PRODUCTS"
        Case "frmPriceLists": ScreenPermission = "PRODUCTS"
        Case "frmPriceListItems": ScreenPermission = "PRODUCTS"
        Case "frmPromotions": ScreenPermission = "PRODUCTS"
        Case "frmCoupons": ScreenPermission = "PRODUCTS"
        Case "frmInventory": ScreenPermission = "PRODUCTS"
        Case "frmStockCount": ScreenPermission = "STOCK_COUNT"
        Case "frmExpenses": ScreenPermission = "EXPENSES"
        Case "frmExpenseTypes": ScreenPermission = "EXPENSES"
        Case "frmReportCenter": ScreenPermission = "REPORTS"
        Case "frmSettings": ScreenPermission = "SETTINGS"
        Case "frmUsers": ScreenPermission = "USERS"
        Case "frmRoles": ScreenPermission = "USERS"
        Case "frmUserScreens": ScreenPermission = "USERS"
        Case "frmBackup": ScreenPermission = "BACKUP"
        Case "frmSqlServer": ScreenPermission = "SQL_SERVER"
        Case "frmOfficeSync": ScreenPermission = "OFFICE_SYNC"
        Case "frmBarcodeLabels": ScreenPermission = "PRODUCTS"
        Case "frmLabelSettings": ScreenPermission = "PRODUCTS"
        Case "frmTouchPOS": ScreenPermission = "SALES_POS"
        Case "frmTouchPay": ScreenPermission = "SALES_POS"
        Case "frmCafePOS": ScreenPermission = "SALES_POS"
        Case "frmCafeItem": ScreenPermission = "SALES_POS"
        Case "frmTreasury": ScreenPermission = "CASH_CLOSING"
        Case "frmCashClosing": ScreenPermission = "CASH_CLOSING"
        Case "frmCashVoucher": ScreenPermission = "CASH_BOX"
        Case "frmCashBoxes": ScreenPermission = "CASH_BOX"
        Case "frmCashBoxUsers": ScreenPermission = "CASH_ALL_BOXES"
        Case "frmCashTransfers": ScreenPermission = "CASH_CLOSING"
        Case "frmWarehouses": ScreenPermission = "PRODUCTS"
        Case "frmStockTransfer": ScreenPermission = "STOCK_TRANSFER"
        Case "frmStockParties": ScreenPermission = "STOCK_DOCS"
        Case "frmStockDocument": ScreenPermission = "STOCK_DOCS"
        Case "frmStockNote": ScreenPermission = "STOCK_NOTES"
        Case "frmSalesOrder": ScreenPermission = "SALES_ORDERS"
        Case "frmPurchaseOrder": ScreenPermission = "PURCHASE_ORDERS"
        Case "frmQuotation": ScreenPermission = "QUOTATIONS"
        Case "frmRepDay": ScreenPermission = "REP_DAYS"
        Case "frmRepVisits": ScreenPermission = "REP_ROUTES"
        Case "frmRouteStops": ScreenPermission = "REP_ROUTES"
        Case "frmRepPrices": ScreenPermission = "REP_ROUTES"
        Case "frmJournal": ScreenPermission = "JOURNAL"
        Case "frmJournalEntry": ScreenPermission = "JOURNAL"
        Case "frmAccounts": ScreenPermission = "JOURNAL"
        Case "frmManualEntry": ScreenPermission = "MANUAL_ENTRY"
        Case "frmLedger": ScreenPermission = "JOURNAL"
        Case "frmFinancials": ScreenPermission = "REPORTS_PROFIT"
        Case "frmPeriodClosing": ScreenPermission = "PERIOD_CLOSE"
        Case "frmFiscalPeriods": ScreenPermission = "PERIOD_CLOSE"
        Case "frmVatReturn": ScreenPermission = "VAT_RETURN"
        Case "frmOpeningBalances": ScreenPermission = "OPENING_BALANCES"
        Case "frmOpeningCustomers": ScreenPermission = "OPENING_BALANCES"
        Case "frmOpeningSuppliers": ScreenPermission = "OPENING_BALANCES"
        Case "frmOpeningBoxes": ScreenPermission = "OPENING_BALANCES"
        Case "frmOpeningBanks": ScreenPermission = "OPENING_BALANCES"
        Case "frmOpeningStock": ScreenPermission = "OPENING_BALANCES"
        Case "frmAging": ScreenPermission = "REPORTS"
        Case "frmAllocation": ScreenPermission = "CUSTOMER_PAYMENTS"
        Case "frmInstallments": ScreenPermission = "INSTALLMENTS"
        Case "frmLoyalty": ScreenPermission = "LOYALTY"
        Case "frmSerials": ScreenPermission = "SERIALS"
        Case "frmBatches": ScreenPermission = "BATCHES"
        Case "frmLandedCosts": ScreenPermission = "LANDED_COSTS"
        Case "frmAssembly": ScreenPermission = "ASSEMBLY"
        Case "frmHR": ScreenPermission = "HR"
        Case "frmAttendance": ScreenPermission = "HR"
        Case "frmAttachments": ScreenPermission = "ATTACHMENTS"
        Case "frmMessages": ScreenPermission = "MESSAGES"
        Case "frmMessageSettings": ScreenPermission = "MESSAGES"
        Case "frmProductVariants": ScreenPermission = "PRODUCTS"
        Case "frmBanks": ScreenPermission = "BANKS"
        Case "frmBankTx": ScreenPermission = "BANKS"
        Case "frmBankRecon": ScreenPermission = "BANKS"
        Case "frmCheques": ScreenPermission = "CHEQUES"
        Case "frmAssets": ScreenPermission = "FIXED_ASSETS"
        Case "frmDepreciation": ScreenPermission = "FIXED_ASSETS"
        Case "frmAssetChanges": ScreenPermission = "FIXED_ASSETS"
        Case "frmPayroll": ScreenPermission = "PAYROLL"
        Case "frmEmployeePay": ScreenPermission = "PAYROLL"
        Case "frmSalaryTaxBrackets": ScreenPermission = "PAYROLL"
        Case "frmCostCenters": ScreenPermission = "JOURNAL"
        Case "frmBudget": ScreenPermission = "BUDGET"
        Case "frmRecurring": ScreenPermission = "EXPENSES"
        Case "frmAuditLog": ScreenPermission = "AUDIT_LOG"
        Case "frmCurrencies": ScreenPermission = "CURRENCIES"
        Case "frmCurrencyRates": ScreenPermission = "CURRENCIES"
        Case "frmSalesReps": ScreenPermission = "SALES_REPS"
        Case "frmRepTargets": ScreenPermission = "SALES_REPS"
        Case "frmCommissions": ScreenPermission = "SALES_REPS"
        Case "frmEnglishNames": ScreenPermission = "SETTINGS"
        Case "frmEInvoices": ScreenPermission = "EINVOICE"
        Case "frmZatcaSetup": ScreenPermission = "SETTINGS"
        Case "frmEtaSetup": ScreenPermission = "SETTINGS"
    End Select
End Function

Public Function ReportRow(ByVal Index As Long) As Variant
    ' Array(Key, Title, QueryName, ReportName, Needs, DateColumn)
    Select Case Index
        Case 1: ReportRow = Array("STATISTICS", "الإحصائيات والرسوم البيانية", "SalesByCategoryQuery", "rptStatistics", "P", "")
        Case 2: ReportRow = Array("DAILY_SALES", "المبيعات اليومية", "DailySalesQuery", "rptDailySales", "D", "SaleDate")
        Case 3: ReportRow = Array("MONTHLY_SALES", "المبيعات الشهرية", "MonthlySalesQuery", "rptMonthlySales", "$", "")
        Case 4: ReportRow = Array("SALES_PERIOD", "المبيعات حسب فترة", "SalesByPeriodQuery", "rptSalesByPeriod", "Pc", "")
        Case 5: ReportRow = Array("SALES_PRODUCT", "المبيعات حسب المنتج", "SalesByProductQuery", "rptSalesByProduct", "Pr$", "")
        Case 6: ReportRow = Array("BEST_SELLING", "أفضل المنتجات مبيعًا", "BestSellingProductsQuery", "rptBestSelling", "P$", "")
        Case 7: ReportRow = Array("LEAST_SELLING", "أقل المنتجات مبيعًا", "LeastSellingProductsQuery", "rptLeastSelling", "P", "")
        Case 8: ReportRow = Array("PURCHASES", "المشتريات", "PurchasesQuery", "rptPurchases", "Ps", "")
        Case 9: ReportRow = Array("STOCK", "المخزون الحالي", "StockBalanceQuery", "rptStockBalance", "", "")
        Case 10: ReportRow = Array("STOCK_WAREHOUSE", "أرصدة الأصناف لكل مخزن", "StockByWarehouseQuery", "rptStockByWarehouse", "w", "")
        Case 11: ReportRow = Array("STOCK_VALUE_WAREHOUSE", "تقييم المخزون لكل مخزن", "StockValueByWarehouseQuery", "rptStockValueByWarehouse", "", "")
        Case 12: ReportRow = Array("TRANSFERS_IN_TRANSIT", "التحويلات بين المخازن بالطريق", "TransfersInTransitQuery", "rptTransfersInTransit", "", "")
        Case 13: ReportRow = Array("NOTES_NOT_INVOICED", "أذونات التسليم والاستلام التي لم تُفوتر", "NotesNotInvoicedQuery", "rptNotesNotInvoiced", "w", "")
        Case 14: ReportRow = Array("PENDING_ORDERS", "طلبيات العملاء المفتوحة: الباقي بلا تسليم", "PendingOrdersQuery", "rptPendingOrders", "Dcw", "OrderDate")
        Case 15: ReportRow = Array("RESERVED_STOCK", "الأصناف المحجوزة للطلبيات والمتاح للبيع", "ReservedStockQuery", "rptReservedStock", "w", "")
        Case 16: ReportRow = Array("REP_DAYS", "تسوية أيام المندوبين: البضاعة والنقدية", "RepDaySummaryQuery", "rptRepDays", "D", "DayDate")
        Case 17: ReportRow = Array("ROUTE_EXECUTION", "تنفيذ خط السير: الزيارات المخططة والمنفذة ونتائجها", "RouteExecutionQuery", "rptRouteExecution", "D", "VisitDate")
        Case 18: ReportRow = Array("REP_VISITS", "زيارات المندوبين بالتفصيل", "RepVisitListQuery", "rptRepVisits", "Dc", "VisitDate")
        Case 19: ReportRow = Array("REP_VAN_STOCK", "رصيد سيارات المندوبين", "RepVanStockQuery", "rptRepVanStock", "w", "")
        Case 20: ReportRow = Array("PURCHASE_SUGGEST", "اقتراح الشراء: الأصناف التي وصلت لحد إعادة الطلب", "PurchaseSuggestQuery", "rptPurchaseSuggest", "", "")
        Case 21: ReportRow = Array("PENDING_PURCHASE_ORDERS", "أوامر الشراء المفتوحة: الباقي بلا استلام", "PendingPurchaseOrdersQuery", "rptPendingPurchaseOrders", "Dw", "OrderDate")
        Case 22: ReportRow = Array("QUOTATIONS", "عروض الأسعار للعملاء: الصادرة والمنتهية والمحوّلة", "QuotationListQuery", "rptQuotations", "Dc", "QuoteDate")
        Case 23: ReportRow = Array("PRICE_LISTS", "قوائم الأسعار: أسعار الأصناف في كل قائمة", "PriceListQuery", "rptPriceLists", "", "")
        Case 24: ReportRow = Array("INSTALLMENTS", "الأقساط الباقية: المتأخرة والمستحقة والقادمة", "InstallmentScheduleQuery", "rptInstallments", "c", "")
        Case 25: ReportRow = Array("INSTALLMENTS_LATE", "الأقساط المتأخرة على العملاء", "InstallmentLateQuery", "rptInstallmentsLate", "c", "")
        Case 26: ReportRow = Array("LOYALTY_POINTS", "أرصدة نقاط الولاء للعملاء", "LoyaltyBalanceQuery", "rptLoyaltyPoints", "", "")
        Case 27: ReportRow = Array("GIFT_CARDS", "بطاقات الهدايا وأرصدتها", "GiftCardQuery", "rptGiftCards", "", "")
        Case 28: ReportRow = Array("SERIALS", "الأرقام التسلسلية وضمانها", "SerialListQuery", "rptSerials", "", "")
        Case 29: ReportRow = Array("SERIALS_MISSING", "فواتير بيع لم تُربط قطعها بأرقام تسلسلية", "SerialsMissingQuery", "rptSerialsMissing", "", "")
        Case 30: ReportRow = Array("SERIAL_REPAIRS", "طلبات الصيانة والضمان", "SerialRepairQuery", "rptSerialRepairs", "", "")
        Case 31: ReportRow = Array("BATCH_STOCK", "التشغيلات وأرصدتها وتواريخ انتهائها", "BatchStockQuery", "rptBatchStock", "w", "")
        Case 32: ReportRow = Array("NEAR_EXPIRY", "التشغيلات المنتهية وقريبة الانتهاء", "NearExpiryQuery", "rptNearExpiry", "w", "")
        Case 33: ReportRow = Array("BATCHES_MISSING", "مبيعات لم تؤخذ من تشغيلة", "BatchesMissingQuery", "rptBatchesMissing", "", "")
        Case 34: ReportRow = Array("LANDED_COSTS", "تكاليف الاستيراد المرحَّلة", "LandedCostReportQuery", "rptLandedCosts", "Ps", "")
        Case 35: ReportRow = Array("LANDED_COST_ITEMS", "أثر تكاليف الاستيراد على تكلفة الأصناف", "LandedCostItemsQuery", "rptLandedCostItems", "Ps", "")
        Case 36: ReportRow = Array("VARIANT_STOCK", "أرصدة المقاسات والألوان", "VariantStockQuery", "rptVariantStock", "", "")
        Case 37: ReportRow = Array("ASSEMBLY_ORDERS", "أوامر التجميع المرحَّلة وتكلفتها", "AssemblyReportQuery", "rptAssemblyOrders", "Prw$", "")
        Case 38: ReportRow = Array("PRODUCT_COMPONENTS", "مكونات الأصناف وتكلفتها التقديرية", "ProductComponentQuery", "rptProductComponents", "r$", "")
        Case 39: ReportRow = Array("HR_EXPIRING", "الوثائق والعقود المنتهية وقريبة الانتهاء", "HrExpiringQuery", "rptHrExpiring", "", "")
        Case 40: ReportRow = Array("HR_ATTENDANCE", "ملخص الحضور والانصراف لكل موظف", "AttendanceSummaryQuery", "rptAttendanceSummary", "P", "")
        Case 41: ReportRow = Array("APPROVAL_REQUESTS", "طلبات الاعتماد وقراراتها", "ApprovalReportQuery", "rptApprovalRequests", "P", "")
        Case 42: ReportRow = Array("ATTACHMENTS", "المرفقات المضافة على المستندات", "AttachmentReportQuery", "rptAttachments", "P", "")
        Case 43: ReportRow = Array("MESSAGES", "رسائل العملاء SMS وواتساب وحالتها", "MessageReportQuery", "rptMessages", "P", "")
        Case 44: ReportRow = Array("STOCK_COUNT_DIFF", "فروقات الجرد المرحّلة لكل مخزن", "StockCountDiffQuery", "rptStockCountDiff", "Dw", "CountDate")
        Case 45: ReportRow = Array("LOW_STOCK", "المنتجات منخفضة المخزون", "LowStockQuery", "rptLowStock", "", "")
        Case 46: ReportRow = Array("ITEM_CARD", "كارت الصنف (الكمية والقيمة لكل مخزن)", "ItemCardQuery", "rptItemCard", "PRW", "")
        Case 47: ReportRow = Array("PRODUCT_MOVEMENT", "حركة منتج", "ProductMovementQuery", "rptProductMovement", "PR", "")
        Case 48: ReportRow = Array("CUSTOMER_STATEMENT", "كشف حساب عميل", "CustomerStatementQuery", "rptCustomerStatement", "PC", "")
        Case 49: ReportRow = Array("SUPPLIER_STATEMENT", "كشف حساب مورد", "SupplierStatementQuery", "rptSupplierStatement", "PS", "")
        Case 50: ReportRow = Array("EXPENSES", "المصروفات (تفصيلي)", "ExpensesQuery", "rptExpenses", "Pe", "")
        Case 51: ReportRow = Array("EXPENSES_BY_TYPE", "المصروفات (إجمالي حسب النوع)", "ExpensesByTypeQuery", "rptExpensesByType", "P", "")
        Case 52: ReportRow = Array("CASH_STATEMENT", "حركة الخزينة / الصندوق (تفصيلي)", "CashStatementQuery", "rptCashStatement", "Pb#", "")
        Case 53: ReportRow = Array("CASH_DAILY", "حركة الخزينة اليومية (أول اليوم وآخره)", "CashDailyQuery", "rptCashDaily", "Pb#", "")
        Case 54: ReportRow = Array("CASH_DAYBOOK", "يومية الصندوق التفصيلية (صفحة لكل صندوق ويوم)", "CashDayBookQuery", "rptCashDayBook", "Pb#", "")
        Case 55: ReportRow = Array("CASH_BALANCES", "أرصدة الخزينة والصناديق", "CashBoxBalanceQuery", "rptCashBalances", "#", "")
        Case 56: ReportRow = Array("CASH_CLOSINGS", "تصفيات يومية الكاشير", "CashClosingsQuery", "rptCashClosings", "Pb#", "")
        Case 57: ReportRow = Array("PROFIT", "الأرباح", "ProfitQuery", "rptProfit", "P$", "")
        Case 58: ReportRow = Array("JOURNAL", "قيود اليومية", "JournalLinesQuery", "rptJournal", "PJ", "")
        Case 59: ReportRow = Array("TRIAL_BALANCE", "ميزان المراجعة", "TrialBalanceQuery", "rptTrialBalance", "PJ", "")
        Case 60: ReportRow = Array("TRIAL_BALANCE_TREE", "ميزان المراجعة بالمستويات", "TrialBalanceTreeQuery", "rptTrialBalanceTree", "PJ", "")
        Case 61: ReportRow = Array("ACCOUNT_TREE", "دليل الحسابات (شجرة الحسابات)", "AccountTreeQuery", "rptAccountTree", "J", "")
        Case 62: ReportRow = Array("GENERAL_LEDGER", "دفتر الأستاذ (كل الحسابات)", "GeneralLedgerQuery", "rptGeneralLedger", "PJ", "")
        Case 63: ReportRow = Array("INCOME_STATEMENT", "قائمة الدخل", "IncomeStatementQuery", "rptIncomeStatement", "PJ$F", "")
        Case 64: ReportRow = Array("BALANCE_SHEET", "الميزانية العمومية", "BalanceSheetQuery", "rptBalanceSheet", "PJ$F", "")
        Case 65: ReportRow = Array("OPENING_BALANCES", "أرصدة أول المدة (في بداية تاريخ البداية)", "OpeningBalancesReportQuery", "rptOpeningBalances", "PJ", "")
        Case 66: ReportRow = Array("COST_CENTER_PROFIT", "قائمة الدخل حسب مركز التكلفة", "CostCenterProfitQuery", "rptCostCenterProfit", "PJ", "")
        Case 67: ReportRow = Array("COST_CENTER_ACCOUNTS", "إيرادات ومصروفات كل مركز تكلفة", "CostCenterAccountsQuery", "rptCostCenterAccounts", "PJ", "")
        Case 68: ReportRow = Array("BUDGET_VS_ACTUAL", "الموازنة مقابل الفعلي", "BudgetVsActualQuery", "rptBudgetVsActual", "PJ", "")
        Case 69: ReportRow = Array("FIXED_ASSETS", "سجل الأصول الثابتة", "FixedAssetsQuery", "rptFixedAssets", "J", "")
        Case 70: ReportRow = Array("INSURANCE", "اشتراكات التأمينات الاجتماعية (حصة الموظف والمنشأة)", "InsuranceContributionsQuery", "rptInsurance", "P", "")
        Case 71: ReportRow = Array("SALARY_TAX", "ضريبة كسب العمل على المرتبات", "SalaryTaxQuery", "rptSalaryTax", "P", "")
        Case 72: ReportRow = Array("AUDIT_TRAIL", "سجل التدقيق", "AuditTrailQuery", "rptAuditTrail", "DA", "LogDate")
        Case 73: ReportRow = Array("SLOW_MOVING", "المنتجات غير المتحركة", "SlowMovingProductsQuery", "rptSlowMoving", "", "")
        Case 74: ReportRow = Array("STOCK_BY_CATEGORY", "المخزون حسب التصنيف", "StockByCategoryQuery", "rptStockByCategory", "", "")
        Case 75: ReportRow = Array("VAT_SUMMARY", "ملخص ضريبة القيمة المضافة", "VatSummaryQuery", "rptVatSummary", "P$", "")
        Case 76: ReportRow = Array("EINVOICE_DOCS", "مستندات الفاتورة الإلكترونية (المقبولة والمرفوضة)", "EInvoiceReportQuery", "rptEInvoiceDocs", "D", "DocDate")
        Case 77: ReportRow = Array("CUSTOMER_BALANCES", "أرصدة العملاء", "CustomerBalanceQuery", "rptCustomerBalances", "", "")
        Case 78: ReportRow = Array("SUPPLIER_BALANCES", "أرصدة الموردين", "SupplierBalanceQuery", "rptSupplierBalances", "", "")
        Case 79: ReportRow = Array("SUPPLIER_FX", "أرصدة الموردين بالعملات وفروق العملة", "SupplierFxBalanceQuery", "rptSupplierFx", "", "")
        Case 80: ReportRow = Array("REP_PERFORMANCE", "أداء المندوبين: المبيعات والتحصيل والهدف والعمولة", "RepPerformanceQuery", "rptRepPerformance", "P", "")
        Case 81: ReportRow = Array("REP_CUSTOMERS", "عملاء المندوبين وأرصدتهم", "RepCustomersQuery", "rptRepCustomers", "", "")
        Case 82: ReportRow = Array("REP_COMMISSION_BALANCE", "عمولات المندوبين المستحقة", "RepCommissionBalanceQuery", "rptRepCommissionBalance", "", "")
        Case 83: ReportRow = Array("INTEGRITY", "فحص سلامة البيانات", "IntegrityCheckQuery", "rptIntegrityCheck", "", "")
    End Select
End Function
