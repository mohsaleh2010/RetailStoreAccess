# فهرس الشاشات (Screens Index)

> ملف مُولَّد تلقائيًا من `tools/forms*.py` بواسطة `tools/generate.py` – لا تعدّله يدويًا.

عدد الشاشات: **118**. شرح طريقة بناء الشاشات في [03-Forms.md](03-Forms.md).

عمود «على الويب»: صفحة الشاشة على موقع الويب (الخطة 8، `docs/89`)، أو «ضمن» الصفحة التي هي جزء منها: نافذة أو تبويب أو أسطر مستند. دليل استعمال الويب في [`docs/111`](../111-Web-Closing-User-Guide.md).

| # | الشاشة | العنوان | النوع | الجدول | الصلاحية | تُفتح من | على الويب |
|---|---|---|---|---|---|---|---|
| 1 | `frmMain` | نظام إدارة المحل | الشاشة الرئيسية | - | الكل | - | ضمن `/` |
| 2 | `frmProducts` | المنتجات | نافذة منبثقة | Products | PRODUCTS | frmInventory، frmMain، frmPurchaseInvoice، القائمة الجانبية | `/products` |
| 3 | `frmCustomers` | العملاء | نافذة منبثقة | Customers | CUSTOMERS | frmMain، القائمة الجانبية | `/customers` |
| 4 | `frmSuppliers` | الموردون | نافذة منبثقة | Suppliers | SUPPLIERS | frmMain، القائمة الجانبية | `/suppliers` |
| 5 | `frmExpenses` | المصروفات | نافذة منبثقة | Expenses | EXPENSES | frmMain، frmRecurring، القائمة الجانبية | `/expenses` |
| 6 | `frmCurrencies` | العملات | نافذة منبثقة | Currencies | CURRENCIES | frmAccounting | `/currencies` |
| 7 | `frmCurrencyRates` | أسعار العملات | نافذة منبثقة | CurrencyRates | CURRENCIES | frmCurrencies | `/currency-rates` |
| 8 | `frmSalesReps` | المندوبين | نافذة منبثقة | SalesReps | SALES_REPS | frmAccounting، frmCommissions | `/sales-reps` |
| 9 | `frmRepTargets` | أهداف المندوبين | نافذة منبثقة | SalesRepTargets | SALES_REPS | frmSalesReps | `/rep-targets` |
| 10 | `frmRouteStops` | خط سير المندوبين | نافذة منبثقة | RouteStops | REP_ROUTES | frmRepVisits | `/route-stops` |
| 11 | `frmRepPrices` | أسعار المندوبين | نافذة منبثقة | RepPrices | REP_ROUTES | frmRepVisits | `/rep-prices` |
| 12 | `frmRecurring` | المصروفات المتكررة | نافذة منبثقة | RecurringExpenses | EXPENSES | frmAccounting | `/recurring-expenses` |
| 13 | `frmUsers` | المستخدمون | نافذة منبثقة | Employees | USERS | frmMain، القائمة الجانبية | `/users` |
| 14 | `frmCostCenters` | مراكز التكلفة | نافذة منبثقة | CostCenters | JOURNAL | frmAccounting، frmAccounts | `/cost-centers` |
| 15 | `frmEmployeePay` | رواتب الموظفين | نافذة منبثقة | Employees | PAYROLL | frmPayroll | `/employee-pay` |
| 16 | `frmCategories` | التصنيفات | نافذة منبثقة | Categories | PRODUCTS | frmSettings | `/categories` |
| 17 | `frmUnits` | وحدات القياس | نافذة منبثقة | Units | PRODUCTS | frmSettings | `/units` |
| 18 | `frmProductUnits` | وحدات الأصناف | نافذة منبثقة | ProductUnits | PRODUCTS | - | `/product-units` |
| 19 | `frmPriceLists` | قوائم الأسعار | نافذة منبثقة | PriceLists | PRODUCTS | frmProducts | `/price-lists` |
| 20 | `frmPriceListItems` | أسعار قوائم الأسعار | نافذة منبثقة | PriceListItems | PRODUCTS | - | `/price-list-items` |
| 21 | `frmExpenseTypes` | أنواع المصروفات | نافذة منبثقة | ExpenseTypes | EXPENSES | frmExpenses، frmSettings | `/expense-types` |
| 22 | `frmCashBoxes` | الصناديق | نافذة منبثقة | CashBoxes | CASH_BOX | frmCashBoxUsers، frmTreasury | `/cash-boxes` |
| 23 | `frmCashBoxUsers` | أمناء الصناديق | نافذة منبثقة | CashBoxUsers | CASH_ALL_BOXES | frmCashBoxes | `/cash-box-users` |
| 24 | `frmWarehouses` | المخازن | نافذة منبثقة | Warehouses | PRODUCTS | frmInventory | `/warehouses` |
| 25 | `frmStockParties` | جهات الصرف والاستلام المخزني | نافذة منبثقة | StockParties | STOCK_DOCS | frmStockDocument | `/stock-parties` |
| 26 | `frmBanks` | البنوك | نافذة منبثقة | Banks | BANKS | frmAccounting، frmTreasury | `/banks` |
| 27 | `frmAccounts` | دليل الحسابات | نافذة منبثقة | Accounts | JOURNAL | frmAccounting، frmJournal، frmLedger، frmManualEntry | `/accounts` |
| 28 | `frmSettings` | الإعدادات | نافذة منبثقة | Settings | SETTINGS | frmMain، القائمة الجانبية | `/settings` |
| 29 | `frmLabelSettings` | إعدادات ملصقات الباركود | نافذة منبثقة | LabelSettings | PRODUCTS | frmBarcodeLabels، frmSettings | `/label-settings` |
| 30 | `frmSearch` | البحث المتقدم | شاشة كاملة | - | الكل | frmMain، القائمة الجانبية | `/search` |
| 31 | `frmReportCenter` | التقارير | شاشة كاملة | - | REPORTS | frmMain، frmProducts، frmPurchaseOrder، frmQuotation، frmRepVisits، frmSalesReps، frmWarehouses، القائمة الجانبية | `/reports` |
| 32 | `frmPOSLines` | أسطر الفاتورة | شاشة فرعية في frmPOS | tmpPOSLines | مع الشاشة الأم | - | ضمن `/pos` |
| 33 | `frmPOS` | نقطة البيع | شاشة كاملة | - | SALES_POS | frmMain، القائمة الجانبية | `/pos` |
| 34 | `frmReturnLines` | أسطر المرتجع | شاشة فرعية في frmSalesReturn | tmpReturnLines | مع الشاشة الأم | - | ضمن `/sales-returns` |
| 35 | `frmSalesReturn` | مرتجع مبيعات | نافذة منبثقة | - | SALES_RETURN | frmPOS، frmSalesInvoice | `/sales-returns` |
| 36 | `frmCustomerPayment` | سند قبض | نافذة منبثقة | - | CUSTOMER_PAYMENTS | frmCustomers، frmPOS | `/payments` |
| 37 | `frmSalesInvoice` | فاتورة بيع | نافذة منبثقة | - | SALES_VIEW | - | `/sales` |
| 38 | `frmPurchaseLines` | أسطر فاتورة الشراء | شاشة فرعية في frmPurchaseInvoice | tmpPurchaseLines | مع الشاشة الأم | - | ضمن `/purchase` |
| 39 | `frmPurchaseInvoice` | فاتورة مشتريات | شاشة كاملة | - | PURCHASES | frmInventory، frmMain، القائمة الجانبية | `/purchase` |
| 40 | `frmPurchaseReturnLines` | أسطر مرتجع المشتريات | شاشة فرعية في frmPurchaseReturn | tmpPurchaseReturnLines | مع الشاشة الأم | - | ضمن `/purchase-returns` |
| 41 | `frmPurchaseReturn` | مرتجع مشتريات | نافذة منبثقة | - | PURCHASE_RETURN | frmPurchaseInvoice، frmPurchaseView | `/purchase-returns` |
| 42 | `frmSupplierPayment` | سند صرف | نافذة منبثقة | - | SUPPLIER_PAYMENTS | frmPurchaseInvoice، frmPurchaseView، frmSuppliers | `/supplier-payments` |
| 43 | `frmPurchaseView` | فاتورة شراء | نافذة منبثقة | - | PURCHASES | - | `/purchases` |
| 44 | `frmInventory` | المخزون | شاشة كاملة | - | PRODUCTS | frmMain، frmWarehouses، القائمة الجانبية | `/stock` |
| 45 | `frmStockCountLines` | أسطر الجرد | شاشة فرعية في frmStockCount | StockCountDetails | مع الشاشة الأم | - | ضمن `/stock-count` |
| 46 | `frmStockCount` | الجرد | شاشة كاملة | - | STOCK_COUNT | frmInventory، frmMain، القائمة الجانبية | `/stock-count` |
| 47 | `frmStockTransferLines` | أسطر التحويل | شاشة فرعية في frmStockTransfer | StockTransferLines | مع الشاشة الأم | - | ضمن `/transfers` |
| 48 | `frmStockTransfer` | التحويل بين المخازن | نافذة منبثقة | - | STOCK_TRANSFER | frmInventory، frmWarehouses | `/transfers` |
| 49 | `frmStockDocumentLines` | أسطر السند المخزني | شاشة فرعية في frmStockDocument | StockDocumentLines | مع الشاشة الأم | - | ضمن `/stock-documents` |
| 50 | `frmStockDocument` | سندات الصرف والاستلام المخزني | نافذة منبثقة | - | STOCK_DOCS | frmInventory، frmStockParties، frmWarehouses | `/stock-documents` |
| 51 | `frmStockNoteLines` | أسطر إذن التسليم أو الاستلام | شاشة فرعية في frmStockNote | StockNoteLines | مع الشاشة الأم | - | ضمن `/stock-notes` |
| 52 | `frmStockNote` | أذونات التسليم والاستلام | نافذة منبثقة | - | STOCK_NOTES | frmInventory | `/stock-notes` |
| 53 | `frmLogin` | تسجيل الدخول | نافذة منبثقة | - | الكل | - | ضمن `/account/login` |
| 54 | `frmChangePassword` | كلمة المرور | نافذة منبثقة | - | الكل | frmMain، frmUsers | ضمن `/account/change-password` |
| 55 | `frmRolePermLines` | صلاحيات الدور | شاشة فرعية في frmRoles | tmpRolePermissions | مع الشاشة الأم | - | ضمن `/roles` |
| 56 | `frmRoles` | الأدوار والصلاحيات | نافذة منبثقة | - | USERS | frmUsers | `/roles` |
| 57 | `frmUserScreenLines` | شاشات المستخدم | شاشة فرعية في frmUserScreens | tmpUserScreens | مع الشاشة الأم | - | ضمن `/user-screens` |
| 58 | `frmUserScreens` | صلاحيات الشاشات | نافذة منبثقة | - | USERS | frmUsers | `/user-screens` |
| 59 | `frmActivation` | تفعيل البرنامج | نافذة منبثقة | - | الكل | frmSettings | `/activation` |
| 60 | `frmBackup` | النسخ الاحتياطي | نافذة منبثقة | - | BACKUP | frmMain، القائمة الجانبية | `/backup` |
| 61 | `frmLabelLines` | أسطر الملصقات | شاشة فرعية في frmBarcodeLabels | - | مع الشاشة الأم | - | ضمن `/barcode-labels` |
| 62 | `frmBarcodeLabels` | طباعة ملصقات الباركود | شاشة كاملة | - | PRODUCTS | frmInventory | `/barcode-labels` |
| 63 | `frmTouchLines` | أسطر الطلب | شاشة فرعية في frmCafePOS | tmpPOSLines | مع الشاشة الأم | - | ضمن `/touch` |
| 64 | `frmTouchPOS` | نقطة بيع المطعم | شاشة كاملة | - | SALES_POS | - | `/touch` |
| 65 | `frmTouchPay` | الدفع نقدًا | نافذة منبثقة | - | SALES_POS | - | ضمن `/touch` |
| 66 | `frmCafePOS` | نقطة بيع الكافيه | شاشة كاملة | - | SALES_POS | - | `/cafe` |
| 67 | `frmCafeItem` | خيارات المشروب | نافذة منبثقة | - | SALES_POS | - | ضمن `/cafe` |
| 68 | `frmTreasury` | الخزينة | شاشة كاملة | - | CASH_CLOSING | frmCashBoxes، frmExpenses، frmMain، القائمة الجانبية | `/treasury` |
| 69 | `frmCashVoucher` | سند نقدية | نافذة منبثقة | - | CASH_BOX | frmCommissions | `/cash-vouchers` |
| 70 | `frmCashClosing` | تصفية يومية الكاشير | نافذة منبثقة | - | CASH_CLOSING | - | `/cash-closing` |
| 71 | `frmCashTransfers` | التحويلات بالطريق | نافذة منبثقة | - | CASH_CLOSING | frmTreasury | `/cash-transfers` |
| 72 | `frmJournal` | قيود اليومية | شاشة كاملة | - | JOURNAL | frmAccounting، frmAccounts، frmFinancials | `/journal` |
| 73 | `frmJournalEntry` | قيد يومية | نافذة منبثقة | - | JOURNAL | - | ضمن `/journal` |
| 74 | `frmManualLines` | أسطر القيد اليدوي | شاشة فرعية في frmManualEntry | tmpManualLines | مع الشاشة الأم | - | ضمن `/manual-entries` |
| 75 | `frmManualEntry` | القيود اليدوية | شاشة كاملة | - | MANUAL_ENTRY | frmAccounting، frmAccounts، frmJournal، frmLedger | `/manual-entries` |
| 76 | `frmLedger` | كشف حساب | شاشة كاملة | - | JOURNAL | frmAccounting، frmAccounts، frmBanks، frmJournal | `/ledger`، `/trial-balance` |
| 77 | `frmFinancials` | القوائم المالية | شاشة كاملة | - | REPORTS_PROFIT | frmAccounting، frmLedger | `/financials` |
| 78 | `frmPeriodClosing` | إقفال الفترات والسنة المالية | نافذة منبثقة | - | PERIOD_CLOSE | frmAccounting، frmFinancials، frmFiscalPeriods | `/period-closing` |
| 79 | `frmFiscalPeriods` | الفترات المالية | نافذة منبثقة | - | PERIOD_CLOSE | frmPeriodClosing | `/fiscal-periods` |
| 80 | `frmVatReturn` | إقرار ضريبة القيمة المضافة | نافذة منبثقة | - | VAT_RETURN | frmAccounting، frmFinancials | `/vat-return` |
| 81 | `frmAging` | أعمار الديون | نافذة منبثقة | - | REPORTS | frmAccounting، frmCustomers، frmSuppliers | `/aging` |
| 82 | `frmAllocation` | ربط السداد بالفواتير | نافذة منبثقة | - | CUSTOMER_PAYMENTS | frmCustomers، frmSuppliers | `/allocation` |
| 83 | `frmBankTx` | الحركات البنكية | نافذة منبثقة | - | BANKS | frmBanks | `/bank-transactions` |
| 84 | `frmBankRecon` | التسوية البنكية | نافذة منبثقة | - | BANKS | frmBankTx، frmBanks | `/bank-reconciliation` |
| 85 | `frmCheques` | الشيكات | نافذة منبثقة | - | CHEQUES | frmAccounting، frmBanks، frmTreasury | `/cheques` |
| 86 | `frmAssets` | الأصول الثابتة | نافذة منبثقة | - | FIXED_ASSETS | frmAccounting، frmDepreciation، frmFinancials | `/fixed-assets` |
| 87 | `frmDepreciation` | الإهلاك الشهري | نافذة منبثقة | - | FIXED_ASSETS | frmAccounting، frmAssets | `/depreciation` |
| 88 | `frmAssetChanges` | إعادة تقييم الأصول ونقلها | نافذة منبثقة | - | FIXED_ASSETS | - | `/asset-changes` |
| 89 | `frmPayrollLines` | أسطر مسير الرواتب | شاشة فرعية في frmPayroll | PayrollLines | مع الشاشة الأم | - | ضمن `/payroll` |
| 90 | `frmPayroll` | مسير الرواتب | نافذة منبثقة | - | PAYROLL | frmAccounting، frmEmployeePay، frmFinancials | `/payroll` |
| 91 | `frmBudgetLines` | أسطر الموازنة | شاشة فرعية في frmBudget | BudgetLines | مع الشاشة الأم | - | ضمن `/budget` |
| 92 | `frmBudget` | الموازنة التقديرية | نافذة منبثقة | - | BUDGET | frmAccounting، frmFinancials | `/budget` |
| 93 | `frmAccounting` | المحاسبة والمالية | شاشة كاملة | - | الكل | frmMain، القائمة الجانبية | `/accounting` |
| 94 | `frmAuditLog` | سجل التدقيق | نافذة منبثقة | - | AUDIT_LOG | frmAccounting، frmUsers | `/audit-log` |
| 95 | `frmCommissionLines` | أسطر مسير العمولات | شاشة فرعية في frmCommissions | CommissionLines | مع الشاشة الأم | - | ضمن `/commissions` |
| 96 | `frmCommissions` | عمولات المندوبين | نافذة منبثقة | - | SALES_REPS | frmAccounting، frmSalesReps | `/commissions` |
| 97 | `frmEnglishNameLines` | الأسماء الإنجليزية | شاشة فرعية في frmEnglishNames | tmpEnglishNames | مع الشاشة الأم | - | ضمن `/english-names` |
| 98 | `frmEnglishNames` | الأسماء الإنجليزية | نافذة منبثقة | - | SETTINGS | frmSettings | `/english-names` |
| 99 | `frmEInvoices` | الفاتورة الإلكترونية | نافذة منبثقة | - | EINVOICE | frmOfficeSync، frmSettings | `/einvoices` |
| 100 | `frmZatcaSetup` | إعداد ربط منصة فاتورة | نافذة منبثقة | - | SETTINGS | - | `/zatca-setup` |
| 101 | `frmEtaSetup` | إعداد ربط منظومة الإيصال الإلكتروني | نافذة منبثقة | - | SETTINGS | - | `/eta-setup` |
| 102 | `frmOpeningAccountLines` | الأرصدة الافتتاحية للحسابات | شاشة فرعية في frmOpeningBalances | OpeningBalances | مع الشاشة الأم | - | ضمن `/opening-balances` |
| 103 | `frmOpeningCustomers` | الأرصدة الافتتاحية | شاشة كاملة | Customers | OPENING_BALANCES | - | ضمن `/opening-balances` |
| 104 | `frmOpeningSuppliers` | الأرصدة الافتتاحية | شاشة كاملة | Suppliers | OPENING_BALANCES | - | ضمن `/opening-balances` |
| 105 | `frmOpeningBoxes` | الأرصدة الافتتاحية | شاشة كاملة | CashBoxes | OPENING_BALANCES | - | ضمن `/opening-balances` |
| 106 | `frmOpeningBanks` | الأرصدة الافتتاحية | شاشة كاملة | Banks | OPENING_BALANCES | - | ضمن `/opening-balances` |
| 107 | `frmOpeningStock` | الرصيد الافتتاحي للمخزون | شاشة كاملة | OpeningStock | OPENING_BALANCES | - | ضمن `/opening-balances` |
| 108 | `frmOpeningBalances` | أرصدة بداية التشغيل | شاشة كاملة | - | OPENING_BALANCES | frmAccounting | `/opening-balances` |
| 109 | `frmSalesOrderLines` | أسطر طلبية العميل | شاشة فرعية في frmSalesOrder | SalesOrderLines | مع الشاشة الأم | - | ضمن `/sales-orders` |
| 110 | `frmSalesOrder` | طلبيات العملاء | نافذة منبثقة | - | SALES_ORDERS | frmAccounting، frmSalesReps | `/sales-orders` |
| 111 | `frmPurchaseOrderLines` | أسطر أمر الشراء | شاشة فرعية في frmPurchaseOrder | PurchaseOrderLines | مع الشاشة الأم | - | ضمن `/purchase-orders` |
| 112 | `frmPurchaseOrder` | أوامر الشراء | نافذة منبثقة | - | PURCHASE_ORDERS | frmInventory | `/purchase-orders` |
| 113 | `frmQuotationLines` | أسطر عرض السعر | شاشة فرعية في frmQuotation | QuotationLines | مع الشاشة الأم | - | ضمن `/quotations` |
| 114 | `frmQuotation` | عروض الأسعار للعملاء | نافذة منبثقة | - | QUOTATIONS | frmSalesOrder | `/quotations` |
| 115 | `frmRepDay` | يوم المندوب | شاشة كاملة | - | REP_DAYS | frmAccounting | `/rep-day` |
| 116 | `frmRepVisits` | زيارات المندوبين | شاشة كاملة | - | REP_ROUTES | frmAccounting | `/rep-visits` |
| 117 | `frmSqlServer` | قاعدة البيانات على SQL Server | نافذة منبثقة | - | SQL_SERVER | frmBackup | `/database` |
| 118 | `frmOfficeSync` | مهام المكتب | نافذة منبثقة | - | OFFICE_SYNC | frmBackup | `/office-sync` |
