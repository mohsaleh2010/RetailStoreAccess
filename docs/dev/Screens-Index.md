# فهرس الشاشات (Screens Index)

> ملف مُولَّد تلقائيًا من `tools/forms*.py` بواسطة `tools/generate.py` – لا تعدّله يدويًا.

عدد الشاشات: **121**. شرح طريقة بناء الشاشات في [03-Forms.md](03-Forms.md).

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
| 20 | `frmPromotions` | العروض والخصومات | نافذة منبثقة | Promotions | PRODUCTS | frmProducts | `/promotions` |
| 21 | `frmCoupons` | كوبونات الخصم | نافذة منبثقة | Coupons | PRODUCTS | frmPromotions | `/coupons` |
| 22 | `frmPriceListItems` | أسعار قوائم الأسعار | نافذة منبثقة | PriceListItems | PRODUCTS | - | `/price-list-items` |
| 23 | `frmExpenseTypes` | أنواع المصروفات | نافذة منبثقة | ExpenseTypes | EXPENSES | frmExpenses، frmSettings | `/expense-types` |
| 24 | `frmCashBoxes` | الصناديق | نافذة منبثقة | CashBoxes | CASH_BOX | frmCashBoxUsers، frmTreasury | `/cash-boxes` |
| 25 | `frmCashBoxUsers` | أمناء الصناديق | نافذة منبثقة | CashBoxUsers | CASH_ALL_BOXES | frmCashBoxes | `/cash-box-users` |
| 26 | `frmWarehouses` | المخازن | نافذة منبثقة | Warehouses | PRODUCTS | frmInventory | `/warehouses` |
| 27 | `frmStockParties` | جهات الصرف والاستلام المخزني | نافذة منبثقة | StockParties | STOCK_DOCS | frmStockDocument | `/stock-parties` |
| 28 | `frmBanks` | البنوك | نافذة منبثقة | Banks | BANKS | frmAccounting، frmTreasury | `/banks` |
| 29 | `frmAccounts` | دليل الحسابات | نافذة منبثقة | Accounts | JOURNAL | frmAccounting، frmJournal، frmLedger، frmManualEntry | `/accounts` |
| 30 | `frmSettings` | الإعدادات | نافذة منبثقة | Settings | SETTINGS | frmMain، القائمة الجانبية | `/settings` |
| 31 | `frmLabelSettings` | إعدادات ملصقات الباركود | نافذة منبثقة | LabelSettings | PRODUCTS | frmBarcodeLabels، frmSettings | `/label-settings` |
| 32 | `frmSearch` | البحث المتقدم | شاشة كاملة | - | الكل | frmMain، القائمة الجانبية | `/search` |
| 33 | `frmReportCenter` | التقارير | شاشة كاملة | - | REPORTS | frmMain، frmProducts، frmPurchaseOrder، frmQuotation، frmRepVisits، frmSalesReps، frmWarehouses، القائمة الجانبية | `/reports` |
| 34 | `frmPOSLines` | أسطر الفاتورة | شاشة فرعية في frmPOS | tmpPOSLines | مع الشاشة الأم | - | ضمن `/pos` |
| 35 | `frmPOS` | نقطة البيع | شاشة كاملة | - | SALES_POS | frmMain، القائمة الجانبية | `/pos` |
| 36 | `frmReturnLines` | أسطر المرتجع | شاشة فرعية في frmSalesReturn | tmpReturnLines | مع الشاشة الأم | - | ضمن `/sales-returns` |
| 37 | `frmSalesReturn` | مرتجع مبيعات | نافذة منبثقة | - | SALES_RETURN | frmPOS، frmSalesInvoice | `/sales-returns` |
| 38 | `frmCustomerPayment` | سند قبض | نافذة منبثقة | - | CUSTOMER_PAYMENTS | frmCustomers، frmPOS | `/payments` |
| 39 | `frmSalesInvoice` | فاتورة بيع | نافذة منبثقة | - | SALES_VIEW | - | `/sales` |
| 40 | `frmPurchaseLines` | أسطر فاتورة الشراء | شاشة فرعية في frmPurchaseInvoice | tmpPurchaseLines | مع الشاشة الأم | - | ضمن `/purchase` |
| 41 | `frmPurchaseInvoice` | فاتورة مشتريات | شاشة كاملة | - | PURCHASES | frmInventory، frmMain، القائمة الجانبية | `/purchase` |
| 42 | `frmPurchaseReturnLines` | أسطر مرتجع المشتريات | شاشة فرعية في frmPurchaseReturn | tmpPurchaseReturnLines | مع الشاشة الأم | - | ضمن `/purchase-returns` |
| 43 | `frmPurchaseReturn` | مرتجع مشتريات | نافذة منبثقة | - | PURCHASE_RETURN | frmPurchaseInvoice، frmPurchaseView | `/purchase-returns` |
| 44 | `frmSupplierPayment` | سند صرف | نافذة منبثقة | - | SUPPLIER_PAYMENTS | frmPurchaseInvoice، frmPurchaseView، frmSuppliers | `/supplier-payments` |
| 45 | `frmPurchaseView` | فاتورة شراء | نافذة منبثقة | - | PURCHASES | - | `/purchases` |
| 46 | `frmInventory` | المخزون | شاشة كاملة | - | PRODUCTS | frmMain، frmWarehouses، القائمة الجانبية | `/stock` |
| 47 | `frmStockCountLines` | أسطر الجرد | شاشة فرعية في frmStockCount | StockCountDetails | مع الشاشة الأم | - | ضمن `/stock-count` |
| 48 | `frmStockCount` | الجرد | شاشة كاملة | - | STOCK_COUNT | frmInventory، frmMain، القائمة الجانبية | `/stock-count` |
| 49 | `frmStockTransferLines` | أسطر التحويل | شاشة فرعية في frmStockTransfer | StockTransferLines | مع الشاشة الأم | - | ضمن `/transfers` |
| 50 | `frmStockTransfer` | التحويل بين المخازن | نافذة منبثقة | - | STOCK_TRANSFER | frmInventory، frmWarehouses | `/transfers` |
| 51 | `frmStockDocumentLines` | أسطر السند المخزني | شاشة فرعية في frmStockDocument | StockDocumentLines | مع الشاشة الأم | - | ضمن `/stock-documents` |
| 52 | `frmStockDocument` | سندات الصرف والاستلام المخزني | نافذة منبثقة | - | STOCK_DOCS | frmInventory، frmStockParties، frmWarehouses | `/stock-documents` |
| 53 | `frmStockNoteLines` | أسطر إذن التسليم أو الاستلام | شاشة فرعية في frmStockNote | StockNoteLines | مع الشاشة الأم | - | ضمن `/stock-notes` |
| 54 | `frmStockNote` | أذونات التسليم والاستلام | نافذة منبثقة | - | STOCK_NOTES | frmInventory | `/stock-notes` |
| 55 | `frmLogin` | تسجيل الدخول | نافذة منبثقة | - | الكل | - | ضمن `/account/login` |
| 56 | `frmChangePassword` | كلمة المرور | نافذة منبثقة | - | الكل | frmMain، frmUsers | ضمن `/account/change-password` |
| 57 | `frmRolePermLines` | صلاحيات الدور | شاشة فرعية في frmRoles | tmpRolePermissions | مع الشاشة الأم | - | ضمن `/roles` |
| 58 | `frmRoles` | الأدوار والصلاحيات | نافذة منبثقة | - | USERS | frmUsers | `/roles` |
| 59 | `frmUserScreenLines` | شاشات المستخدم | شاشة فرعية في frmUserScreens | tmpUserScreens | مع الشاشة الأم | - | ضمن `/user-screens` |
| 60 | `frmUserScreens` | صلاحيات الشاشات | نافذة منبثقة | - | USERS | frmUsers | `/user-screens` |
| 61 | `frmActivation` | تفعيل البرنامج | نافذة منبثقة | - | الكل | frmSettings | `/activation` |
| 62 | `frmBackup` | النسخ الاحتياطي | نافذة منبثقة | - | BACKUP | frmMain، القائمة الجانبية | `/backup` |
| 63 | `frmLabelLines` | أسطر الملصقات | شاشة فرعية في frmBarcodeLabels | - | مع الشاشة الأم | - | ضمن `/barcode-labels` |
| 64 | `frmBarcodeLabels` | طباعة ملصقات الباركود | شاشة كاملة | - | PRODUCTS | frmInventory | `/barcode-labels` |
| 65 | `frmTouchLines` | أسطر الطلب | شاشة فرعية في frmCafePOS | tmpPOSLines | مع الشاشة الأم | - | ضمن `/touch` |
| 66 | `frmTouchPOS` | نقطة بيع المطعم | شاشة كاملة | - | SALES_POS | - | `/touch` |
| 67 | `frmTouchPay` | الدفع نقدًا | نافذة منبثقة | - | SALES_POS | - | ضمن `/touch` |
| 68 | `frmCafePOS` | نقطة بيع الكافيه | شاشة كاملة | - | SALES_POS | - | `/cafe` |
| 69 | `frmCafeItem` | خيارات المشروب | نافذة منبثقة | - | SALES_POS | - | ضمن `/cafe` |
| 70 | `frmTreasury` | الخزينة | شاشة كاملة | - | CASH_CLOSING | frmCashBoxes، frmExpenses، frmMain، القائمة الجانبية | `/treasury` |
| 71 | `frmCashVoucher` | سند نقدية | نافذة منبثقة | - | CASH_BOX | frmCommissions | `/cash-vouchers` |
| 72 | `frmCashClosing` | تصفية يومية الكاشير | نافذة منبثقة | - | CASH_CLOSING | - | `/cash-closing` |
| 73 | `frmCashTransfers` | التحويلات بالطريق | نافذة منبثقة | - | CASH_CLOSING | frmTreasury | `/cash-transfers` |
| 74 | `frmJournal` | قيود اليومية | شاشة كاملة | - | JOURNAL | frmAccounting، frmAccounts، frmFinancials | `/journal` |
| 75 | `frmJournalEntry` | قيد يومية | نافذة منبثقة | - | JOURNAL | - | ضمن `/journal` |
| 76 | `frmManualLines` | أسطر القيد اليدوي | شاشة فرعية في frmManualEntry | tmpManualLines | مع الشاشة الأم | - | ضمن `/manual-entries` |
| 77 | `frmManualEntry` | القيود اليدوية | شاشة كاملة | - | MANUAL_ENTRY | frmAccounting، frmAccounts، frmJournal، frmLedger | `/manual-entries` |
| 78 | `frmLedger` | كشف حساب | شاشة كاملة | - | JOURNAL | frmAccounting، frmAccounts، frmBanks، frmJournal | `/ledger`، `/trial-balance` |
| 79 | `frmFinancials` | القوائم المالية | شاشة كاملة | - | REPORTS_PROFIT | frmAccounting، frmLedger | `/financials` |
| 80 | `frmPeriodClosing` | إقفال الفترات والسنة المالية | نافذة منبثقة | - | PERIOD_CLOSE | frmAccounting، frmFinancials، frmFiscalPeriods | `/period-closing` |
| 81 | `frmFiscalPeriods` | الفترات المالية | نافذة منبثقة | - | PERIOD_CLOSE | frmPeriodClosing | `/fiscal-periods` |
| 82 | `frmVatReturn` | إقرار ضريبة القيمة المضافة | نافذة منبثقة | - | VAT_RETURN | frmAccounting، frmFinancials | `/vat-return` |
| 83 | `frmAging` | أعمار الديون | نافذة منبثقة | - | REPORTS | frmAccounting، frmCustomers، frmSuppliers | `/aging` |
| 84 | `frmAllocation` | ربط السداد بالفواتير | نافذة منبثقة | - | CUSTOMER_PAYMENTS | frmCustomers، frmSuppliers | `/allocation` |
| 85 | `frmBankTx` | الحركات البنكية | نافذة منبثقة | - | BANKS | frmBanks | `/bank-transactions` |
| 86 | `frmBankRecon` | التسوية البنكية | نافذة منبثقة | - | BANKS | frmBankTx، frmBanks | `/bank-reconciliation` |
| 87 | `frmCheques` | الشيكات | نافذة منبثقة | - | CHEQUES | frmAccounting، frmBanks، frmTreasury | `/cheques` |
| 88 | `frmAssets` | الأصول الثابتة | نافذة منبثقة | - | FIXED_ASSETS | frmAccounting، frmDepreciation، frmFinancials | `/fixed-assets` |
| 89 | `frmDepreciation` | الإهلاك الشهري | نافذة منبثقة | - | FIXED_ASSETS | frmAccounting، frmAssets | `/depreciation` |
| 90 | `frmAssetChanges` | إعادة تقييم الأصول ونقلها | نافذة منبثقة | - | FIXED_ASSETS | - | `/asset-changes` |
| 91 | `frmPayrollLines` | أسطر مسير الرواتب | شاشة فرعية في frmPayroll | PayrollLines | مع الشاشة الأم | - | ضمن `/payroll` |
| 92 | `frmPayroll` | مسير الرواتب | نافذة منبثقة | - | PAYROLL | frmAccounting، frmEmployeePay، frmFinancials | `/payroll` |
| 93 | `frmBudgetLines` | أسطر الموازنة | شاشة فرعية في frmBudget | BudgetLines | مع الشاشة الأم | - | ضمن `/budget` |
| 94 | `frmBudget` | الموازنة التقديرية | نافذة منبثقة | - | BUDGET | frmAccounting، frmFinancials | `/budget` |
| 95 | `frmAccounting` | المحاسبة والمالية | شاشة كاملة | - | الكل | frmMain، القائمة الجانبية | `/accounting` |
| 96 | `frmAuditLog` | سجل التدقيق | نافذة منبثقة | - | AUDIT_LOG | frmAccounting، frmUsers | `/audit-log` |
| 97 | `frmCommissionLines` | أسطر مسير العمولات | شاشة فرعية في frmCommissions | CommissionLines | مع الشاشة الأم | - | ضمن `/commissions` |
| 98 | `frmCommissions` | عمولات المندوبين | نافذة منبثقة | - | SALES_REPS | frmAccounting، frmSalesReps | `/commissions` |
| 99 | `frmEnglishNameLines` | الأسماء الإنجليزية | شاشة فرعية في frmEnglishNames | tmpEnglishNames | مع الشاشة الأم | - | ضمن `/english-names` |
| 100 | `frmEnglishNames` | الأسماء الإنجليزية | نافذة منبثقة | - | SETTINGS | frmSettings | `/english-names` |
| 101 | `frmEInvoices` | الفاتورة الإلكترونية | نافذة منبثقة | - | EINVOICE | frmOfficeSync، frmSettings | `/einvoices` |
| 102 | `frmZatcaSetup` | إعداد ربط منصة فاتورة | نافذة منبثقة | - | SETTINGS | - | `/zatca-setup` |
| 103 | `frmEtaSetup` | إعداد ربط منظومة الإيصال الإلكتروني | نافذة منبثقة | - | SETTINGS | - | `/eta-setup` |
| 104 | `frmOpeningAccountLines` | الأرصدة الافتتاحية للحسابات | شاشة فرعية في frmOpeningBalances | OpeningBalances | مع الشاشة الأم | - | ضمن `/opening-balances` |
| 105 | `frmOpeningCustomers` | الأرصدة الافتتاحية | شاشة كاملة | Customers | OPENING_BALANCES | - | ضمن `/opening-balances` |
| 106 | `frmOpeningSuppliers` | الأرصدة الافتتاحية | شاشة كاملة | Suppliers | OPENING_BALANCES | - | ضمن `/opening-balances` |
| 107 | `frmOpeningBoxes` | الأرصدة الافتتاحية | شاشة كاملة | CashBoxes | OPENING_BALANCES | - | ضمن `/opening-balances` |
| 108 | `frmOpeningBanks` | الأرصدة الافتتاحية | شاشة كاملة | Banks | OPENING_BALANCES | - | ضمن `/opening-balances` |
| 109 | `frmOpeningStock` | الرصيد الافتتاحي للمخزون | شاشة كاملة | OpeningStock | OPENING_BALANCES | - | ضمن `/opening-balances` |
| 110 | `frmOpeningBalances` | أرصدة بداية التشغيل | شاشة كاملة | - | OPENING_BALANCES | frmAccounting | `/opening-balances` |
| 111 | `frmSalesOrderLines` | أسطر طلبية العميل | شاشة فرعية في frmSalesOrder | SalesOrderLines | مع الشاشة الأم | - | ضمن `/sales-orders` |
| 112 | `frmSalesOrder` | طلبيات العملاء | نافذة منبثقة | - | SALES_ORDERS | frmAccounting، frmSalesReps | `/sales-orders` |
| 113 | `frmPurchaseOrderLines` | أسطر أمر الشراء | شاشة فرعية في frmPurchaseOrder | PurchaseOrderLines | مع الشاشة الأم | - | ضمن `/purchase-orders` |
| 114 | `frmPurchaseOrder` | أوامر الشراء | نافذة منبثقة | - | PURCHASE_ORDERS | frmInventory | `/purchase-orders` |
| 115 | `frmQuotationLines` | أسطر عرض السعر | شاشة فرعية في frmQuotation | QuotationLines | مع الشاشة الأم | - | ضمن `/quotations` |
| 116 | `frmQuotation` | عروض الأسعار للعملاء | نافذة منبثقة | - | QUOTATIONS | frmSalesOrder | `/quotations` |
| 117 | `frmRepDay` | يوم المندوب | شاشة كاملة | - | REP_DAYS | frmAccounting | `/rep-day` |
| 118 | `frmRepVisits` | زيارات المندوبين | شاشة كاملة | - | REP_ROUTES | frmAccounting | `/rep-visits` |
| 119 | `frmSqlServer` | قاعدة البيانات على SQL Server | نافذة منبثقة | - | SQL_SERVER | frmBackup | `/database` |
| 120 | `frmOfficeSync` | مهام المكتب | نافذة منبثقة | - | OFFICE_SYNC | frmBackup | `/office-sync` |
| 121 | `frmInstallments` | البيع بالتقسيط | نافذة منبثقة | - | INSTALLMENTS | frmAccounting | `/installments` |
