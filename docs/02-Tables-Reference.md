# مرجع الجداول (Tables Reference)

> ملف مُولَّد تلقائيًا من `tools/schema.py` بواسطة `tools/generate.py` – لا تعدّله يدويًا.

عدد الجداول: **124** | عدد الحقول: **1584**

## الفهرس

1. [`Settings`](#settings) – إعدادات المحل
2. [`Sequences`](#sequences) – عدّادات الترقيم
3. [`Roles`](#roles) – الأدوار
4. [`Permissions`](#permissions) – الصلاحيات
5. [`RolePermissions`](#rolepermissions) – صلاحيات الأدوار
6. [`Employees`](#employees) – الموظفون والمستخدمون
7. [`Screens`](#screens) – الشاشات
8. [`UserScreens`](#userscreens) – صلاحيات الشاشات للمستخدم
9. [`Activations`](#activations) – تفعيل البرنامج
10. [`Categories`](#categories) – التصنيفات
11. [`Units`](#units) – وحدات القياس
12. [`PaymentMethods`](#paymentmethods) – طرق الدفع
13. [`Currencies`](#currencies) – العملات
14. [`CurrencyRates`](#currencyrates) – أسعار العملات
15. [`CashBoxes`](#cashboxes) – الخزينة والصناديق
16. [`CashBoxUsers`](#cashboxusers) – أمناء الصناديق
17. [`Warehouses`](#warehouses) – المخازن
18. [`Suppliers`](#suppliers) – الموردون
19. [`PriceLists`](#pricelists) – قوائم الأسعار
20. [`Customers`](#customers) – العملاء
21. [`Products`](#products) – المنتجات
22. [`ProductUnits`](#productunits) – وحدات الأصناف
23. [`PriceListItems`](#pricelistitems) – أسعار قوائم الأسعار
24. [`Promotions`](#promotions) – العروض والخصومات
25. [`Coupons`](#coupons) – الكوبونات
26. [`SalesInvoices`](#salesinvoices) – فواتير المبيعات
27. [`SalesInvoiceDetails`](#salesinvoicedetails) – تفاصيل فواتير المبيعات
28. [`SalesReturns`](#salesreturns) – مرتجعات المبيعات
29. [`SalesReturnDetails`](#salesreturndetails) – تفاصيل مرتجعات المبيعات
30. [`PurchaseInvoices`](#purchaseinvoices) – فواتير المشتريات
31. [`PurchaseInvoiceDetails`](#purchaseinvoicedetails) – تفاصيل فواتير المشتريات
32. [`PurchaseReturns`](#purchasereturns) – مرتجعات المشتريات
33. [`PurchaseReturnDetails`](#purchasereturndetails) – تفاصيل مرتجعات المشتريات
34. [`CustomerPayments`](#customerpayments) – دفعات العملاء (سندات القبض)
35. [`SupplierPayments`](#supplierpayments) – دفعات الموردين (سندات الصرف)
36. [`Banks`](#banks) – البنوك
37. [`BankTransactions`](#banktransactions) – الحركات البنكية
38. [`Cheques`](#cheques) – الشيكات الواردة والصادرة
39. [`FixedAssets`](#fixedassets) – الأصول الثابتة
40. [`DepreciationRuns`](#depreciationruns) – قيود الإهلاك الشهرية
41. [`AssetDepreciations`](#assetdepreciations) – إهلاك كل أصل في كل شهر
42. [`AssetRevaluations`](#assetrevaluations) – إعادة تقييم الأصول الثابتة
43. [`AssetTransfers`](#assettransfers) – نقل الأصول الثابتة بين مراكز التكلفة
44. [`CostCenters`](#costcenters) – مراكز التكلفة والفروع
45. [`SalesReps`](#salesreps) – المندوبين
46. [`SalesRepTargets`](#salesreptargets) – أهداف المندوبين
47. [`CommissionRuns`](#commissionruns) – مسيرات العمولات
48. [`CommissionLines`](#commissionlines) – أسطر مسير العمولات
49. [`Budgets`](#budgets) – الموازنات التقديرية
50. [`BudgetLines`](#budgetlines) – أسطر الموازنة
51. [`PayrollRuns`](#payrollruns) – مسيرات الرواتب
52. [`PayrollLines`](#payrolllines) – أسطر مسير الرواتب
53. [`SalaryTaxBrackets`](#salarytaxbrackets) – شرائح ضريبة كسب العمل
54. [`BankReconciliations`](#bankreconciliations) – التسويات البنكية
55. [`BankClearings`](#bankclearings) – حركات الدفاتر المطابقة لكشف البنك
56. [`CustomerAllocations`](#customerallocations) – ربط سندات القبض بالفواتير
57. [`InstallmentPlans`](#installmentplans) – جداول أقساط فواتير البيع
58. [`InstallmentLines`](#installmentlines) – أقساط الجداول
59. [`LoyaltyMoves`](#loyaltymoves) – حركات نقاط الولاء
60. [`ProductSerials`](#productserials) – الأرقام التسلسلية
61. [`ProductBatches`](#productbatches) – التشغيلات
62. [`BatchMoves`](#batchmoves) – حركات التشغيلات
63. [`LandedCosts`](#landedcosts) – تكاليف الاستيراد
64. [`LandedCostCharges`](#landedcostcharges) – بنود تكاليف الاستيراد
65. [`LandedCostLines`](#landedcostlines) – توزيع تكاليف الاستيراد
66. [`ProductComponents`](#productcomponents) – مكونات الأصناف
67. [`AssemblyOrders`](#assemblyorders) – أوامر التجميع
68. [`AssemblyLines`](#assemblylines) – مكونات أمر التجميع
69. [`EmployeeDocuments`](#employeedocuments) – وثائق الموظفين
70. [`EmployeeContracts`](#employeecontracts) – عقود الموظفين
71. [`Attendance`](#attendance) – الحضور والانصراف
72. [`ApprovalRules`](#approvalrules) – مستويات الاعتماد
73. [`ApprovalRequests`](#approvalrequests) – طلبات الاعتماد
74. [`ApprovalSteps`](#approvalsteps) – مستويات طلب الاعتماد
75. [`Attachments`](#attachments) – المرفقات
76. [`MessageTemplates`](#messagetemplates) – قوالب الرسائل
77. [`Messages`](#messages) – الرسائل
78. [`SerialRepairs`](#serialrepairs) – طلبات الصيانة
79. [`GiftCards`](#giftcards) – بطاقات الهدايا
80. [`SupplierAllocations`](#supplierallocations) – ربط سندات الصرف بفواتير الشراء
81. [`ExpenseTypes`](#expensetypes) – أنواع المصروفات
82. [`Expenses`](#expenses) – المصروفات
83. [`RecurringExpenses`](#recurringexpenses) – المصروفات المتكررة
84. [`CashVouchers`](#cashvouchers) – سندات النقدية
85. [`CashClosings`](#cashclosings) – تصفية يومية الكاشير
86. [`Accounts`](#accounts) – دليل الحسابات (شجرة الحسابات)
87. [`JournalSourceTypes`](#journalsourcetypes) – أنواع مصادر القيود
88. [`JournalEntries`](#journalentries) – قيود اليومية
89. [`JournalLines`](#journallines) – أسطر القيود
90. [`PeriodClosings`](#periodclosings) – سجل إقفال الفترات
91. [`FiscalPeriods`](#fiscalperiods) – الفترات المالية
92. [`FiscalYearClosings`](#fiscalyearclosings) – إقفال السنوات المالية
93. [`FiscalYearClosingLines`](#fiscalyearclosinglines) – أسطر قيود إقفال السنوات
94. [`VatReturns`](#vatreturns) – إقرارات ضريبة القيمة المضافة
95. [`ManualEntries`](#manualentries) – القيود اليدوية
96. [`ManualEntryLines`](#manualentrylines) – أسطر القيود اليدوية
97. [`OpeningBalances`](#openingbalances) – الأرصدة الافتتاحية للحسابات
98. [`OpeningStock`](#openingstock) – الرصيد الافتتاحي للمخزون
99. [`TransactionTypes`](#transactiontypes) – أنواع حركات المخزون
100. [`InventoryTransactions`](#inventorytransactions) – حركة المخزون
101. [`StockTransfers`](#stocktransfers) – التحويل بين المخازن
102. [`StockTransferLines`](#stocktransferlines) – أسطر التحويل بين المخازن
103. [`StockParties`](#stockparties) – جهات الصرف والاستلام المخزني
104. [`StockDocuments`](#stockdocuments) – سندات الصرف والاستلام المخزني
105. [`StockDocumentLines`](#stockdocumentlines) – أسطر سندات الصرف والاستلام المخزني
106. [`StockNotes`](#stocknotes) – أذونات التسليم والاستلام
107. [`StockNoteLines`](#stocknotelines) – أسطر أذونات التسليم والاستلام
108. [`SalesOrders`](#salesorders) – طلبيات العملاء
109. [`Quotations`](#quotations) – عروض الأسعار للعملاء
110. [`QuotationLines`](#quotationlines) – أسطر عروض الأسعار
111. [`PurchaseOrders`](#purchaseorders) – أوامر الشراء
112. [`PurchaseOrderLines`](#purchaseorderlines) – أسطر أوامر الشراء
113. [`RepDays`](#repdays) – أيام المندوبين
114. [`RouteStops`](#routestops) – خط سير المندوبين
115. [`RepVisits`](#repvisits) – زيارات المندوبين
116. [`RepPrices`](#repprices) – أسعار المندوبين
117. [`SalesOrderLines`](#salesorderlines) – أسطر طلبيات العملاء
118. [`StockCounts`](#stockcounts) – جلسات الجرد
119. [`StockCountDetails`](#stockcountdetails) – تفاصيل الجرد
120. [`AuditLog`](#auditlog) – سجل العمليات
121. [`AuditChanges`](#auditchanges) – تفاصيل سجل التدقيق
122. [`LabelSettings`](#labelsettings) – إعدادات ملصقات الباركود
123. [`EInvoiceLog`](#einvoicelog) – سجل الفاتورة الإلكترونية
124. [`OfficeSyncLog`](#officesynclog) – سجل مهام المكتب

## Settings

**إعدادات المحل** – سجل واحد فقط يحتوي بيانات المحل الضريبية وإعدادات التشغيل.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SettingID** 🔑 | Number (Long) |  | ✔ | `1` | `=1` |  | رقم الإعداد |
| 2 | StoreName | Short Text | 150 | ✔ |  |  |  | اسم المحل |
| 3 | StoreNameEn | Short Text | 150 |  |  |  |  | اسم المحل بالإنجليزية |
| 4 | VATNumber | Short Text | 15 |  |  | `Is Null Or Like "3#############3" Or Like "#########"` |  | الرقم الضريبي |
| 5 | CRNumber | Short Text | 20 |  |  |  |  | السجل التجاري |
| 6 | BuildingNo | Short Text | 10 |  |  |  |  | رقم المبنى |
| 7 | StreetName | Short Text | 100 |  |  |  |  | الشارع |
| 8 | District | Short Text | 100 |  |  |  |  | الحي |
| 9 | City | Short Text | 50 |  |  |  |  | المدينة |
| 10 | PostalCode | Short Text | 10 |  |  |  |  | الرمز البريدي |
| 11 | AdditionalNo | Short Text | 10 |  |  |  |  | الرقم الإضافي |
| 12 | CountryCode | Short Text | 2 | ✔ | `"SA"` | `In ("SA","EG")` |  | دولة التشغيل – تحدد عملة البرنامج والضريبة والرقم الضريبي والفاتورة الإلكترونية (docs/44) |
| 13 | Phone | Short Text | 20 |  |  |  |  | الهاتف |
| 14 | Email | Short Text | 100 |  |  |  |  | البريد الإلكتروني |
| 15 | VATRate | Currency (نسبة) |  | ✔ | `0.15` | `>=0 And <1` |  | نسبة الضريبة |
| 16 | PricesIncludeVAT | Yes/No |  |  | `True` |  |  | الأسعار شاملة الضريبة |
| 17 | AllowNegativeStock | Yes/No |  |  | `False` |  |  | السماح بالبيع بالسالب |
| 18 | CurrencyCode | Short Text | 3 | ✔ | `"SAR"` |  |  | العملة |
| 19 | DefaultCustomerID | Number (Long) |  | ✔ | `1` |  | `Customers.CustomerID` | العميل الافتراضي |
| 20 | ZatcaPhase | Number (Byte) |  | ✔ | `1` | `In (1,2)` |  | مرحلة فاتورة |
| 21 | ZatcaEnvironment | Short Text | 20 |  |  |  |  | بيئة الربط مع الهيئة – غير مستخدم: EInvoiceEnvironment |
| 22 | LastInvoiceHash | Short Text | 255 |  |  |  |  | بصمة آخر مستند – تبدأ بالقيمة الافتراضية التي تحددها الهيئة لأول فاتورة |
| 23 | BackupFolder | Short Text | 255 |  |  |  |  | مجلد النسخ الاحتياطي |
| 24 | BackupKeepCount | Number (Integer) |  | ✔ | `30` | `>=1` |  | عدد النسخ المحتفظ بها |
| 25 | SlowMovingDays | Number (Integer) |  | ✔ | `90` | `>=1` |  | أيام عدم الحركة |
| 26 | ReceiptFooter | Short Text | 255 |  |  |  |  | تذييل الفاتورة |
| 27 | LogoPath | Short Text | 255 |  |  |  |  | مسار الشعار |
| 28 | UpdatedAt | Date/Time |  |  |  |  |  | آخر تعديل |
| 29 | POSMode | Short Text | 10 | ✔ | `"RETAIL"` | `In ("RETAIL","RESTAURANT","CAFE")` |  | شاشة البيع – RETAIL = المحلات (باركود)، RESTAURANT = المطاعم (لمس)، CAFE = الكافيهات (لمس) |
| 30 | ImagesFolder | Short Text | 255 |  |  |  |  | مجلد صور المنتجات – المسارات النسبية للصور تُقرأ منه؛ فارغ = مجلد Images بجانب ملف البيانات |
| 31 | InvoicePrintMode | Short Text | 10 | ✔ | `"PREVIEW"` | `In ("DIRECT","PREVIEW","NONE")` |  | الطباعة عند حفظ الفاتورة – DIRECT = طباعة مباشرة بدون معاينة، PREVIEW = عرض المعاينة، NONE = بدون طباعة |
| 32 | AllowAdminCompanyName | Yes/No |  |  | `False` |  |  | السماح لمدير النظام بتغيير اسم المحل |
| 33 | ClosedThrough | Date/Time |  |  |  |  |  | الفترة مقفلة حتى (لا يُضاف ولا يُعدَّل مستند بتاريخ حتى هذا اليوم) |
| 34 | OpeningDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ بدء التشغيل (تاريخ كل الأرصدة الافتتاحية، docs/52) |
| 35 | DefaultBankID | Number (Long) |  |  |  |  | `Banks.BankID` | البنك الافتراضي للتحويلات البنكية – المبالغ المدفوعة أو المستلمة بطريقة «تحويل بنكي» تُقيَّد في حساب هذا البنك |
| 36 | GosiEmployeeRate | Currency (نسبة) |  | ✔ | `0.0975` | `>=0 And <1` |  | التأمينات: حصة الموظف المواطن |
| 37 | GosiEmployerRate | Currency (نسبة) |  | ✔ | `0.1175` | `>=0 And <1` |  | التأمينات: حصة المنشأة عن المواطن |
| 38 | GosiNonSaudiRate | Currency (نسبة) |  | ✔ | `0.02` | `>=0 And <1` |  | التأمينات: حصة المنشأة عن غير المواطن (الأخطار المهنية) |
| 39 | GosiMaxWage | Currency |  | ✔ | `45000` | `>=0` |  | التأمينات: الحد الأعلى للأجر الخاضع |
| 40 | GosiMinWage | Currency |  | ✔ | `0` | `>=0` |  | التأمينات: الحد الأدنى لأجر الاشتراك – 0 = بلا حد أدنى؛ مصر: الحد الأدنى لأجر الاشتراك في السنة (docs/116) |
| 41 | SalaryTaxExemption | Currency |  | ✔ | `20000` | `>=0` |  | ضريبة كسب العمل: الإعفاء الشخصي السنوي – مصر فقط (docs/117): يُطرح من الدخل السنوي قبل الشرائح |
| 42 | LoyaltyEnabled | Yes/No |  |  | `False` |  |  | تفعيل نقاط الولاء |
| 43 | LoyaltyEarnAmount | Currency |  | ✔ | `10` | `>0` |  | نقاط الولاء: كل مبلغ مشتريات يكسب نقطة |
| 44 | LoyaltyPointValue | Currency |  | ✔ | `0.1` | `>=0` |  | نقاط الولاء: قيمة النقطة عند الاستبدال |
| 45 | LoyaltyMinRedeem | Number (Long) |  |  | `100` | `>=1` |  | نقاط الولاء: أقل عدد يُستبدل |
| 46 | LoyaltyCouponDays | Number (Integer) |  |  | `30` | `>=1` |  | نقاط الولاء: صلاحية كوبون الاستبدال (يوم) |
| 47 | LoyaltyStartDate | Date/Time (تاريخ) |  |  |  |  |  | نقاط الولاء: تحتسب الفواتير من |
| 48 | CreditBlockDays | Number (Integer) |  |  | `0` | `>=0` |  | إيقاف البيع الآجل لعميل متأخر أكثر من (يوم) |
| 49 | EInvoiceEnabled | Yes/No |  |  | `False` |  |  | تفعيل الفاتورة الإلكترونية |
| 50 | OpenSslPath | Short Text | 255 |  |  |  |  | مسار برنامج OpenSSL – فارغ = openssl في مسار النظام (docs/46) |
| 51 | ZatcaKeyFile | Short Text | 255 |  |  |  |  | ملف المفتاح الخاص للجهاز – secp256k1، على جهاز آمن؛ لا يُحفظ في البيانات |
| 52 | ZatcaCertificate | Long Text |  |  |  |  |  | شهادة الجهاز (CSID) |
| 53 | ZatcaDeviceSerial | Short Text | 36 |  |  |  |  | الرقم التسلسلي للجهاز لدى الهيئة – UUID يُنشأ عند أول تسجيل (docs/47) |
| 54 | ZatcaBranchName | Short Text | 100 |  |  |  |  | اسم الفرع في شهادة الجهاز |
| 55 | ZatcaIndustry | Short Text | 100 |  |  |  |  | نشاط المنشأة في شهادة الجهاز |
| 56 | ZatcaCsr | Long Text |  |  |  |  |  | طلب شهادة الجهاز (CSR) |
| 57 | ZatcaComplianceToken | Long Text |  |  |  |  |  | شهادة الامتثال (binarySecurityToken) |
| 58 | ZatcaComplianceSecret | Short Text | 255 |  |  |  |  | الكلمة السرية لشهادة الامتثال – لا تُكتب في سجل الإرسال |
| 59 | ZatcaRequestId | Short Text | 30 |  |  |  |  | رقم طلب شهادة الامتثال |
| 60 | ZatcaProductionToken | Long Text |  |  |  |  |  | الشهادة الفعلية (binarySecurityToken) |
| 61 | ZatcaProductionSecret | Short Text | 255 |  |  |  |  | الكلمة السرية للشهادة الفعلية – لا تُكتب في سجل الإرسال |
| 62 | ZatcaOnboardEnv | Short Text | 12 |  |  |  |  | البيئة التي سُجّل فيها الجهاز |
| 63 | ZatcaOnboardStage | Short Text | 20 |  |  |  |  | مرحلة تسجيل الجهاز – COMPLIANCE ثم CHECKED ثم PRODUCTION (docs/47) |
| 64 | EtaClientId | Short Text | 100 |  |  |  |  | مصر: Client ID لجهاز نقطة البيع – من بوابة المصلحة عند تسجيل الجهاز (docs/48) |
| 65 | EtaClientSecret | Short Text | 255 |  |  |  |  | مصر: Client Secret لجهاز نقطة البيع – لا يُكتب في سجل الإرسال |
| 66 | EtaPosSerial | Short Text | 100 |  |  |  |  | مصر: الرقم التسلسلي لجهاز نقطة البيع |
| 67 | EtaPosOsVersion | Short Text | 50 |  |  |  |  | مصر: نظام تشغيل الجهاز – فارغ = Windows |
| 68 | EtaPreSharedKey | Short Text | 255 |  |  |  |  | مصر: المفتاح المشترك للجهاز (إن وُجد) |
| 69 | EtaBranchCode | Short Text | 10 |  |  |  |  | مصر: كود الفرع – فارغ = 0 (الفرع الرئيسي) |
| 70 | EtaActivityCode | Short Text | 8 |  |  |  |  | مصر: كود النشاط |
| 71 | EtaGovernate | Short Text | 50 |  |  |  |  | مصر: المحافظة |
| 72 | EtaLastUUID | Short Text | 64 |  |  |  |  | مصر: معرّف آخر إيصال للجهاز – سلسلة الإيصالات (previousUUID) |
| 73 | EtaErpClientId | Short Text | 100 |  |  |  |  | مصر: Client ID للبرنامج (الفاتورة الإلكترونية) – docs/49 |
| 74 | EtaErpClientSecret | Short Text | 255 |  |  |  |  | مصر: Client Secret للبرنامج – لا يُكتب في سجل الإرسال |
| 75 | EtaSignerPath | Short Text | 255 |  |  |  |  | مصر: برنامج التوقيع (فلاشة التوقيع) – فارغ = النسخة 0.9 بلا توقيع، في بيئة ما قبل الإنتاج فقط |
| 76 | EtaSignerArgs | Short Text | 255 |  |  |  |  | مصر: معاملات برنامج التوقيع – فارغ = "{IN}" "{OUT}" "{PIN}" |
| 77 | EtaTokenPin | Short Text | 50 |  |  |  |  | مصر: الرقم السري لفلاشة التوقيع – فارغ إذا كان برنامج التوقيع يطلبه بنفسه |
| 78 | EInvoiceEnvironment | Short Text | 12 | ✔ | `"TEST"` | `In ("TEST","SIMULATION","PRODUCTION")` |  | بيئة الفاتورة الإلكترونية – السعودية: بوابة المطورين / المحاكاة / الفعلية؛ مصر: ما قبل الإنتاج / الفعلية (docs/45) |
| 79 | ServerLiveSince | Date/Time |  |  |  |  |  | البيانات الفعلية على SQL Server منذ – يُكتب على الخادم عند ربط البرنامج به (docs/70): لا يُنقل فوقه من ملف Access، والأجهزة الأخرى تُربط بلا مطابقة |
| 80 | OfficeSyncComputer | Short Text | 64 |  |  |  |  | جهاز مهام المكتب – اسم جهاز Access الذي يحدّث القيود ويرسل الفواتير الإلكترونية تلقائيًا (docs/84)؛ فارغ = لا تشغيل تلقائي |
| 81 | OfficeSyncMinutes | Number (Integer) |  |  | `15` | `>=0 And <=1440` |  | تشغيل مهام المكتب كل (دقيقة) |
| 82 | OfficeSyncLastAt | Date/Time |  |  |  |  |  | آخر تشغيل لمهام المكتب |
| 83 | OfficeSyncLastResult | Short Text | 255 |  |  |  |  | نتيجة آخر تشغيل لمهام المكتب – فارغ = بلا مشكلة |
| 84 | HrWorkStart | Short Text | 5 | ✔ | `"08:00"` |  |  | بداية الدوام – ساعة:دقيقة، مثل 08:30؛ التأخير يُحسب منه، وتفحص صيغته الشاشة (docs/124) |
| 85 | HrWorkEnd | Short Text | 5 | ✔ | `"17:00"` |  |  | نهاية الدوام – الانصراف المبكر والعمل الإضافي يُحسبان منه |
| 86 | HrGraceMinutes | Number (Integer) |  | ✔ | `15` | `>=0 And <=240` |  | سماح التأخير (دقيقة) |
| 87 | HrAlertDays | Number (Integer) |  | ✔ | `30` | `>=0 And <=365` |  | التنبيه قبل انتهاء الوثائق والعقود (أيام) |
| 88 | HrSelfAttendance | Yes/No |  |  | `True` |  |  | يسجّل الموظف حضوره وانصرافه بنفسه |
| 89 | AttachMaxKB | Number (Long) |  | ✔ | `2048` | `>=10 And <=10240` |  | الحد الأقصى لحجم المرفق (كيلوبايت) – يغيّره من يملك صلاحية الإعدادات من شاشة المرفقات (docs/126) |
| 90 | MsgSmsUrl | Short Text | 255 |  |  |  |  | عنوان بوابة الرسائل النصية – https://... بالرموز {PHONE} و{TEXT} و{SENDER}؛ فارغ = لم تُضبط (docs/127) |
| 91 | MsgSmsBody | Short Text | 255 |  |  |  |  | محتوى طلب الرسائل النصية – فارغ = طلب GET؛ يبدأ بـ { = JSON، وإلا نموذج؛ بالرموز نفسها |
| 92 | MsgSmsToken | Short Text | 255 |  |  |  |  | مفتاح بوابة الرسائل النصية – سرّي: لا يظهر في سجل التدقيق ولا يخرج من الخادم |
| 93 | MsgSmsSender | Short Text | 30 |  |  |  |  | اسم المرسل في الرسائل النصية |
| 94 | MsgWaMode | Short Text | 10 | ✔ | `"LINK"` | `In ("LINK","API")` |  | طريقة واتساب |
| 95 | MsgWaUrl | Short Text | 255 |  |  |  |  | عنوان بوابة واتساب – للطريقة API فقط، بالرموز نفسها |
| 96 | MsgWaBody | Short Text | 255 |  |  |  |  | محتوى طلب واتساب |
| 97 | MsgWaToken | Short Text | 255 |  |  |  |  | مفتاح بوابة واتساب – سرّي مثل مفتاح الرسائل النصية |

- المفتاح الأساسي: `SettingID`
- بيانات أساسية: 1 سجل

## Sequences

**عدّادات الترقيم** – يولّد أرقامًا تسلسلية بدون فجوات للفواتير والسندات (يُزاد داخل نفس معاملة الحفظ).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SequenceName** 🔑 | Short Text | 30 | ✔ |  |  |  | اسم العدّاد |
| 2 | Prefix | Short Text | 10 |  |  |  |  | البادئة |
| 3 | NextValue | Number (Long) |  | ✔ | `1` | `>=1` |  | الرقم التالي |
| 4 | PadLength | Number (Byte) |  | ✔ | `6` | `Between 0 And 12` |  | عدد الخانات |
| 5 | Description | Short Text | 100 |  |  |  |  | الوصف |

- المفتاح الأساسي: `SequenceName`
- بيانات أساسية: 43 سجل

## Roles

**الأدوار** – مستويات الصلاحيات: مدير النظام، مدير، كاشير.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RoleID** 🔑 | Number (Long) |  | ✔ |  |  |  | رقم الدور |
| 2 | RoleCode | Short Text | 20 | ✔ |  |  |  | رمز الدور |
| 3 | RoleName | Short Text | 50 | ✔ |  |  |  | اسم الدور |
| 4 | RoleNameEn | Short Text | 50 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 5 | Description | Short Text | 255 |  |  |  |  | الوصف |

- المفتاح الأساسي: `RoleID`
- فهرس فريد: `RoleCode`
- بيانات أساسية: 3 سجل

## Permissions

**الصلاحيات** – قائمة الصلاحيات التي يمكن منحها للأدوار.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PermissionKey** 🔑 | Short Text | 50 | ✔ |  |  |  | رمز الصلاحية |
| 2 | PermissionName | Short Text | 100 | ✔ |  |  |  | اسم الصلاحية |
| 3 | PermissionNameEn | Short Text | 100 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | ModuleName | Short Text | 50 |  |  |  |  | القسم |
| 5 | ModuleNameEn | Short Text | 50 |  |  |  |  | القسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 6 | SortOrder | Number (Integer) |  | ✔ | `0` |  |  | الترتيب |

- المفتاح الأساسي: `PermissionKey`
- بيانات أساسية: 59 سجل

## RolePermissions

**صلاحيات الأدوار** – ربط كل دور بالصلاحيات الممنوحة له (علاقة متعدد لمتعدد).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RoleID** 🔑 | Number (Long) |  | ✔ |  |  | `Roles.RoleID` | الدور |
| 2 | **PermissionKey** 🔑 | Short Text | 50 | ✔ |  |  | `Permissions.PermissionKey` | الصلاحية |

- المفتاح الأساسي: `RoleID, PermissionKey`
- بيانات أساسية: 114 سجل

## Employees

**الموظفون والمستخدمون** – كل موظف هو مستخدم للنظام؛ لا يُحذف بل يُعطَّل للحفاظ على سجل عملياته.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **EmployeeID** 🔑 | AutoNumber |  |  |  |  |  | رقم الموظف |
| 2 | EmployeeName | Short Text | 100 | ✔ |  |  |  | اسم الموظف |
| 3 | JobTitle | Short Text | 50 |  |  |  |  | المسمى الوظيفي |
| 4 | Mobile | Short Text | 20 |  |  |  |  | الجوال |
| 5 | Username | Short Text | 30 | ✔ |  |  |  | اسم المستخدم |
| 6 | PasswordHash | Short Text | 64 |  |  |  |  | بصمة كلمة المرور – SHA-256 بصيغة hex؛ كلمة المرور نفسها لا تُحفظ أبدًا |
| 7 | PasswordSalt | Short Text | 32 |  |  |  |  | ملح التشفير |
| 8 | RoleID | Number (Long) |  | ✔ |  |  | `Roles.RoleID` | الدور |
| 9 | MaxDiscountPercent | Currency (نسبة) |  | ✔ | `0` | `>=0 And <=1` |  | أقصى نسبة خصم |
| 10 | MustChangePassword | Yes/No |  |  | `True` |  |  | يجب تغيير كلمة المرور |
| 11 | FailedLoginCount | Number (Integer) |  | ✔ | `0` |  |  | محاولات الدخول الفاشلة |
| 12 | LockedUntil | Date/Time |  |  |  |  |  | مقفل حتى |
| 13 | LastLoginAt | Date/Time |  |  |  |  |  | آخر دخول |
| 14 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 15 | Notes | Long Text |  |  |  |  |  | ملاحظات |
| 16 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 17 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | صندوق النقدية – تدخل فيه نقدية مبيعاته وسنداته؛ فارغ = أول صندوق كاشير نشط |
| 18 | IsDeveloper | Yes/No |  |  | `False` |  |  | المبرمج |
| 19 | CustomScreens | Yes/No |  |  | `False` |  |  | صلاحيات شاشات خاصة |
| 20 | OnPayroll | Yes/No |  |  | `False` |  |  | في مسير الرواتب |
| 21 | BasicSalary | Currency |  | ✔ | `0` | `>=0` |  | الراتب الأساسي |
| 22 | HousingAllowance | Currency |  | ✔ | `0` | `>=0` |  | بدل السكن |
| 23 | TransportAllowance | Currency |  | ✔ | `0` | `>=0` |  | بدل النقل |
| 24 | OtherAllowance | Currency |  | ✔ | `0` | `>=0` |  | بدلات أخرى |
| 25 | IsSaudi | Yes/No |  |  | `False` |  |  | مواطن (التأمينات بحصتي الموظف والمنشأة) |
| 26 | AdvanceInstallment | Currency |  | ✔ | `0` | `>=0` |  | قسط السلفة الشهري – 0 = يُخصم كل الرصيد في أول مسير |
| 27 | InsuredWage | Currency |  | ✔ | `0` | `>=0` |  | أجر الاشتراك في التأمينات – 0 = يُحسب من الراتب (السعودية: الأساسي + السكن، مصر: الأساسي + كل البدلات الثابتة)؛ docs/116 |
| 28 | SalaryTaxExempt | Yes/No |  |  | `False` |  |  | معفى من ضريبة كسب العمل |
| 29 | NationalID | Short Text | 15 |  |  |  |  | رقم الهوية / الإقامة |
| 30 | IBAN | Short Text | 34 |  |  |  |  | آيبان الموظف |
| 31 | HireDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ التعيين |
| 32 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة – مبيعاته ومسير راتبه على هذا المركز |
| 33 | WarehouseID | Number (Long) |  |  |  |  | `Warehouses.WarehouseID` | مخزن المستخدم – فارغ = المخزن الرئيسي |

- المفتاح الأساسي: `EmployeeID`
- فهرس فريد: `Username`
- بيانات أساسية: 1 سجل

## Screens

**الشاشات** – كل شاشة في البرنامج، وما ينطبق عليها من إضافة وتعديل وحذف، وصلاحية الدور التي تفتحها.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ScreenName** 🔑 | Short Text | 64 | ✔ |  |  |  | اسم الشاشة في Access |
| 2 | ScreenTitle | Short Text | 100 | ✔ |  |  |  | الشاشة |
| 3 | ScreenTitleEn | Short Text | 100 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | ModuleName | Short Text | 50 |  |  |  |  | القسم |
| 5 | ModuleNameEn | Short Text | 50 |  |  |  |  | القسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 6 | SortOrder | Number (Integer) |  | ✔ | `0` |  |  | الترتيب |
| 7 | PermissionKey | Short Text | 50 |  |  |  |  | صلاحية الدور – فارغ = متاحة لكل المستخدمين؛ تُستخدم للمستخدم الذي ليست له صلاحيات شاشات خاصة |
| 8 | HasAdd | Yes/No |  |  | `False` |  |  | فيها إضافة / حفظ مستند |
| 9 | HasEdit | Yes/No |  |  | `False` |  |  | فيها تعديل |
| 10 | HasDelete | Yes/No |  |  | `False` |  |  | فيها حذف |

- المفتاح الأساسي: `ScreenName`
- بيانات أساسية: 98 سجل

## UserScreens

**صلاحيات الشاشات للمستخدم** – للمستخدم الذي فُعّلت له «صلاحيات شاشات خاصة»: الشاشات التي يفتحها، والإضافة والتعديل والحذف في كل شاشة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **EmployeeID** 🔑 | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | المستخدم |
| 2 | **ScreenName** 🔑 | Short Text | 64 | ✔ |  |  | `Screens.ScreenName` | الشاشة |
| 3 | CanOpen | Yes/No |  |  | `False` |  |  | فتح |
| 4 | CanAdd | Yes/No |  |  | `False` |  |  | إضافة |
| 5 | CanEdit | Yes/No |  |  | `False` |  |  | تعديل |
| 6 | CanDelete | Yes/No |  |  | `False` |  |  | حذف |

- المفتاح الأساسي: `EmployeeID, ScreenName`

## Activations

**تفعيل البرنامج** – الأجهزة المفعّل عليها البرنامج: رقم الجهاز وكود التفعيل الصادر من المبرمج.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ActivationID** 🔑 | AutoNumber |  |  |  |  |  | رقم التفعيل |
| 2 | MachineID | Short Text | 24 | ✔ |  |  |  | رقم الجهاز – بصمة لوحة الأم والمعالج وقرص النظام (modActivation.MachineID) |
| 3 | ActivationCode | Short Text | 30 | ✔ |  |  |  | كود التفعيل |
| 4 | ComputerName | Short Text | 64 |  |  |  |  | اسم الجهاز |
| 5 | ActivatedAt | Date/Time |  |  | `Now()` |  |  | تاريخ التفعيل |
| 6 | EmployeeID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | فعّله |

- المفتاح الأساسي: `ActivationID`
- فهرس فريد: `MachineID`

## Categories

**التصنيفات** – تصنيفات المنتجات (إلكترونيات، مواد غذائية، ...).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CategoryID** 🔑 | AutoNumber |  |  |  |  |  | رقم التصنيف |
| 2 | CategoryName | Short Text | 100 | ✔ |  |  |  | اسم التصنيف |
| 3 | CategoryNameEn | Short Text | 100 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | Description | Short Text | 255 |  |  |  |  | الوصف |
| 5 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 6 | ImagePath | Short Text | 255 |  |  |  |  | صورة التصنيف |
| 7 | TileColor | Short Text | 10 | ✔ | `"BLUE"` | `In ("BLUE","GREEN","ORANGE","PURPLE","RED","INDIGO","TEAL","PINK","BROWN","GREY")` |  | لون الزر |
| 8 | SortOrder | Number (Integer) |  | ✔ | `0` |  |  | ترتيب العرض |
| 9 | IsAddOn | Yes/No |  |  | `False` |  |  | فئة إضافات |

- المفتاح الأساسي: `CategoryID`
- فهرس فريد: `CategoryName`
- بيانات أساسية: 1 سجل

## Units

**وحدات القياس** – وحدات البيع (حبة، كرتون، كيلو، ...) مع رمزها في فاتورة الهيئة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **UnitID** 🔑 | AutoNumber |  |  |  |  |  | رقم الوحدة |
| 2 | UnitName | Short Text | 30 | ✔ |  |  |  | اسم الوحدة |
| 3 | UnitNameEn | Short Text | 30 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | ZatcaUnitCode | Short Text | 10 |  |  |  |  | رمز الوحدة (UN/ECE) |
| 5 | EtaUnitCode | Short Text | 10 |  |  |  |  | رمز الوحدة لدى مصلحة الضرائب المصرية – فارغ = EA (docs/48) |
| 6 | IsActive | Yes/No |  |  | `True` |  |  | نشط |

- المفتاح الأساسي: `UnitID`
- فهرس فريد: `UnitName`
- بيانات أساسية: 8 سجل

## PaymentMethods

**طرق الدفع** – طرق دفع المبالغ المسددة مع رمزها في فاتورة الهيئة (UNTDID 4461).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PaymentMethodID** 🔑 | Number (Long) |  | ✔ |  |  |  | رقم الطريقة |
| 2 | MethodName | Short Text | 50 | ✔ |  |  |  | طريقة الدفع |
| 3 | MethodNameEn | Short Text | 50 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | ZatcaCode | Short Text | 5 |  |  |  |  | رمز الهيئة |
| 5 | SortOrder | Number (Integer) |  | ✔ | `0` |  |  | الترتيب |
| 6 | IsActive | Yes/No |  |  | `True` |  |  | نشط |

- المفتاح الأساسي: `PaymentMethodID`
- فهرس فريد: `MethodName`
- بيانات أساسية: 4 سجل

## Currencies

**العملات** – عملات التعامل. عملة البرنامج هي Settings.CurrencyCode (الريال)، وكل المبالغ تُحفظ بها؛ المستند بعملة أخرى يحفظ عملته ومعامله ومبلغه بها.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CurrencyCode** 🔑 | Short Text | 3 | ✔ |  | `Len([CurrencyCode])=3` |  | رمز العملة |
| 2 | CurrencyName | Short Text | 50 | ✔ |  |  |  | اسم العملة |
| 3 | CurrencyNameEn | Short Text | 50 |  |  |  |  | اسم العملة بالإنجليزية |
| 4 | Symbol | Short Text | 10 |  |  |  |  | الرمز المختصر |
| 5 | DecimalPlaces | Number (Byte) |  | ✔ | `2` | `Between 0 And 3` |  | عدد الخانات العشرية |
| 6 | SortOrder | Number (Integer) |  | ✔ | `0` |  |  | الترتيب |
| 7 | IsActive | Yes/No |  |  | `True` |  |  | نشط |

- المفتاح الأساسي: `CurrencyCode`
- فهرس فريد: `CurrencyName`
- بيانات أساسية: 11 سجل

## CurrencyRates

**أسعار العملات** – معامل كل عملة في تاريخ: قيمة وحدة واحدة منها بعملة البرنامج. المستند يأخذ آخر سعر في تاريخه أو قبله.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CurrencyRateID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | CurrencyCode | Short Text | 3 | ✔ |  |  | `Currencies.CurrencyCode` | العملة |
| 3 | RateDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | التاريخ |
| 4 | Rate | Currency (نسبة) |  | ✔ | `1` | `>0` |  | المعامل |
| 5 | Notes | Short Text | 100 |  |  |  |  | ملاحظات |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `CurrencyRateID`
- فهرس فريد: `CurrencyCode, RateDate`
- بيانات أساسية: 5 سجل

## CashBoxes

**الخزينة والصناديق** – الخزينة الرئيسية وصناديق الكاشير. الرصيد لا يُخزَّن: يُحسب من الحركات (qryCashMovements).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CashBoxID** 🔑 | AutoNumber |  |  |  |  |  | رقم الصندوق |
| 2 | BoxName | Short Text | 50 | ✔ |  |  |  | اسم الصندوق |
| 3 | BoxNameEn | Short Text | 50 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | BoxType | Short Text | 10 | ✔ | `"CASHIER"` | `In ("MAIN","CASHIER","CUSTODY")` |  | النوع |
| 5 | OpeningBalance | Currency |  | ✔ | `0` | `>=0` |  | الرصيد الافتتاحي |
| 6 | OpeningDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ الرصيد الافتتاحي |
| 7 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 8 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 9 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 10 | SalesRepID | Number (Long) |  |  |  |  | `SalesReps.SalesRepID` | المندوب صاحب العهدة – لصندوق عهدة المندوب |
| 11 | ConfirmReceipt | Yes/No |  |  | `False` |  |  | التحويل إليه يحتاج تأكيد الاستلام |

- المفتاح الأساسي: `CashBoxID`
- فهرس فريد: `BoxName`
- بيانات أساسية: 2 سجل

## CashBoxUsers

**أمناء الصناديق** – المستخدمون المسؤولون عن كل صندوق: يصرفون منه ويحوّلون ويصفّونه ويستلمون التحويلات إليه. صندوق بلا أمناء يصرف منه كل من له صلاحية الخزينة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CashBoxUserID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | CashBoxID | Number (Long) |  | ✔ |  |  | `CashBoxes.CashBoxID` | الصندوق |
| 3 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | المستخدم |
| 4 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `CashBoxUserID`
- فهرس فريد: `CashBoxID, EmployeeID`

## Warehouses

**المخازن** – المخزن الرئيسي والفروع وسيارات المندوبين وتحت التشغيل. رصيد الصنف في المخزن = مجموع حركاته فيه (InventoryTransactions.WarehouseID)؛ والتكلفة متوسط واحد للصنف في كل المخازن (docs/57). حساب مخزون المخزن الرئيسي 1400، وغيره 140000 + رقمه (docs/58).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **WarehouseID** 🔑 | AutoNumber |  |  |  |  |  | رقم المخزن |
| 2 | WarehouseCode | Short Text | 20 |  |  |  |  | كود المخزن |
| 3 | WarehouseName | Short Text | 50 | ✔ |  |  |  | اسم المخزن |
| 4 | WarehouseNameEn | Short Text | 50 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 5 | WarehouseType | Short Text | 10 | ✔ | `"MAIN"` | `In ("MAIN","BRANCH","VAN","WIP")` |  | النوع |
| 6 | KeeperID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | أمين المخزن |
| 7 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة |
| 8 | SalesRepID | Number (Long) |  |  |  |  | `SalesReps.SalesRepID` | المندوب (سيارة) |
| 9 | ConfirmReceipt | Yes/No |  |  | `False` |  |  | التحويل إليه يحتاج تأكيد الاستلام |
| 10 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 11 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 12 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `WarehouseID`
- فهرس فريد: `WarehouseName`
- بيانات أساسية: 1 سجل

## Suppliers

**الموردون** – بيانات الموردين. الرصيد الحالي قيمة مساعدة تُحدَّث بالكود ويمكن إعادة احتسابها من الحركات.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SupplierID** 🔑 | AutoNumber |  |  |  |  |  | رقم المورد |
| 2 | SupplierName | Short Text | 150 | ✔ |  |  |  | اسم المورد |
| 3 | SupplierNameEn | Short Text | 150 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | ContactPerson | Short Text | 100 |  |  |  |  | الشخص المسؤول |
| 5 | Mobile | Short Text | 20 |  |  |  |  | الجوال |
| 6 | Phone | Short Text | 20 |  |  |  |  | الهاتف |
| 7 | Email | Short Text | 100 |  |  |  |  | البريد الإلكتروني |
| 8 | VATNumber | Short Text | 15 |  |  | `Is Null Or Like "3#############3" Or Like "#########"` |  | الرقم الضريبي |
| 9 | CRNumber | Short Text | 20 |  |  |  |  | السجل التجاري |
| 10 | Address | Short Text | 255 |  |  |  |  | العنوان |
| 11 | City | Short Text | 50 |  |  |  |  | المدينة |
| 12 | OpeningBalance | Currency |  | ✔ | `0` |  |  | الرصيد الافتتاحي – موجب = المحل مدين للمورد |
| 13 | CurrentBalance | Currency |  | ✔ | `0` |  |  | الرصيد الحالي – قيمة مساعدة؛ المرجع هو SupplierBalanceQuery |
| 14 | PaymentTermsDays | Number (Integer) |  |  | `30` | `>=0` |  | مدة السداد (يوم) |
| 15 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 16 | Notes | Long Text |  |  |  |  |  | ملاحظات |
| 17 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 18 | CurrencyCode | Short Text | 3 |  | `"SAR"` |  | `Currencies.CurrencyCode` | عملة التعامل – تُقترح في فواتيره وسنداته |

- المفتاح الأساسي: `SupplierID`
- فهرس عادي: `SupplierName`
- فهرس عادي: `Mobile`

## PriceLists

**قوائم الأسعار** – قوائم أسعار البيع (docs/73): تجزئة / جملة / موزع. تُسند للعميل (Customers.PriceListID)؛ أسعار أصنافها في PriceListItems، والصنف الذي ليس فيها يُباع بسعره المعتاد ناقص نسبة خصم القائمة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PriceListID** 🔑 | AutoNumber |  |  |  |  |  | رقم القائمة |
| 2 | ListName | Short Text | 100 | ✔ |  |  |  | اسم القائمة |
| 3 | ListNameEn | Short Text | 100 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | DiscountPercent | Currency (نسبة) |  | ✔ | `0` | `>=0 And <1` |  | خصم الأصناف غير المسعّرة فيها |
| 5 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 6 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 7 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `PriceListID`
- فهرس فريد: `ListName`

## Customers

**العملاء** – بيانات العملاء. السجل رقم 1 هو "عميل نقدي" الافتراضي ولا يُحذف.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CustomerID** 🔑 | AutoNumber |  |  |  |  |  | رقم العميل |
| 2 | CustomerName | Short Text | 150 | ✔ |  |  |  | اسم العميل |
| 3 | CustomerNameEn | Short Text | 150 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | Mobile | Short Text | 20 |  |  |  |  | الجوال |
| 5 | Phone | Short Text | 20 |  |  |  |  | الهاتف |
| 6 | Email | Short Text | 100 |  |  |  |  | البريد الإلكتروني |
| 7 | VATNumber | Short Text | 15 |  |  | `Is Null Or Like "3#############3" Or Like "#########"` |  | الرقم الضريبي – إذا وُجد تصدر للعميل فاتورة ضريبية B2B |
| 8 | CRNumber | Short Text | 20 |  |  |  |  | السجل التجاري |
| 9 | BuildingNo | Short Text | 10 |  |  |  |  | رقم المبنى |
| 10 | StreetName | Short Text | 100 |  |  |  |  | الشارع |
| 11 | District | Short Text | 100 |  |  |  |  | الحي |
| 12 | City | Short Text | 50 |  |  |  |  | المدينة |
| 13 | PostalCode | Short Text | 10 |  |  |  |  | الرمز البريدي |
| 14 | Address | Short Text | 255 |  |  |  |  | العنوان |
| 15 | NationalID | Short Text | 20 |  |  |  |  | رقم الهوية / الرقم القومي – مصر: للإيصال 150 ألف جنيه أو أكثر (docs/48) |
| 16 | OpeningBalance | Currency |  | ✔ | `0` |  |  | الرصيد الافتتاحي – موجب = العميل مدين للمحل |
| 17 | CurrentBalance | Currency |  | ✔ | `0` |  |  | الرصيد الحالي – قيمة مساعدة؛ المرجع هو CustomerBalanceQuery |
| 18 | AllowCredit | Yes/No |  |  | `True` |  |  | يسمح بالبيع الآجل |
| 19 | CreditLimit | Currency |  | ✔ | `0` | `>=0` |  | حد الائتمان – 0 = بدون حد |
| 20 | PaymentTermsDays | Number (Integer) |  |  | `30` | `>=0` |  | مدة السداد (يوم) |
| 21 | IsSystem | Yes/No |  |  | `False` |  |  | سجل نظام |
| 22 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 23 | Notes | Long Text |  |  |  |  |  | ملاحظات |
| 24 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 25 | SalesRepID | Number (Long) |  |  |  |  | `SalesReps.SalesRepID` | المندوب – المندوب المسؤول عن العميل: تُنسب له فواتيره وتحصيلاته |
| 26 | PriceListID | Number (Long) |  |  |  |  | `PriceLists.PriceListID` | قائمة الأسعار – فارغ = سعر البيع المعتاد (docs/73)؛ القائمة هي فئة العميل: تجزئة / جملة / موزع |

- المفتاح الأساسي: `CustomerID`
- فهرس عادي: `CustomerName`
- فهرس عادي: `Mobile`
- بيانات أساسية: 1 سجل

## Products

**المنتجات** – الأصناف وأسعارها. CurrentQuantity قيمة مساعدة؛ المرجع هو مجموع InventoryTransactions.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ProductID** 🔑 | AutoNumber |  |  |  |  |  | رقم المنتج |
| 2 | ProductCode | Short Text | 30 | ✔ |  |  |  | كود المنتج |
| 3 | Barcode | Short Text | 50 |  |  |  |  | الباركود |
| 4 | ProductName | Short Text | 150 | ✔ |  |  |  | اسم المنتج |
| 5 | ProductNameEn | Short Text | 150 |  |  |  |  | الاسم بالإنجليزية |
| 6 | CategoryID | Number (Long) |  | ✔ | `1` |  | `Categories.CategoryID` | التصنيف |
| 7 | UnitID | Number (Long) |  | ✔ | `1` |  | `Units.UnitID` | الوحدة |
| 8 | PurchasePrice | Currency |  | ✔ | `0` | `>=0` |  | آخر سعر شراء – بدون ضريبة |
| 9 | AverageCost | Currency |  | ✔ | `0` | `>=0` |  | متوسط التكلفة – المتوسط المرجّح، يُحدَّث مع كل شراء |
| 10 | SellingPrice | Currency |  | ✔ | `0` | `>=0` |  | سعر البيع – شامل الضريبة إذا كان الإعداد PricesIncludeVAT مفعّلًا |
| 11 | VATCategory | Short Text | 1 | ✔ | `"S"` | `In ("S","Z","E")` |  | الفئة الضريبية |
| 12 | CurrentQuantity | Currency (كمية) |  | ✔ | `0` |  |  | الكمية الحالية |
| 13 | MinimumQuantity | Currency (كمية) |  | ✔ | `0` | `>=0` |  | حد إعادة الطلب |
| 14 | SupplierID | Number (Long) |  |  |  |  | `Suppliers.SupplierID` | المورد الافتراضي |
| 15 | ProductLocation | Short Text | 50 |  |  |  |  | مكان المنتج |
| 16 | Notes | Long Text |  |  |  |  |  | ملاحظات |
| 17 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 18 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 19 | UpdatedAt | Date/Time |  |  |  |  |  | آخر تعديل |
| 20 | ImagePath | Short Text | 255 |  |  |  |  | صورة المنتج – لشاشات اللمس؛ مسار كامل أو اسم ملف في مجلد الصور |
| 21 | TrackStock | Yes/No |  |  | `True` |  |  | يتابع المخزون |
| 22 | HasSerial | Yes/No |  |  | `False` |  |  | يُتتبع بالرقم التسلسلي |
| 23 | WarrantyMonths | Number (Integer) |  |  | `0` | `>=0` |  | مدة الضمان (شهور) |
| 24 | SizePriceM | Currency |  |  |  | `>=0` |  | سعر الحجم الوسط |
| 25 | SizePriceL | Currency |  |  |  | `>=0` |  | سعر الحجم الكبير |
| 26 | EtaItemType | Short Text | 3 |  |  |  |  | مصر: نوع كود الصنف – EGS (كود داخلي مسجّل) أو GS1؛ فارغ = EGS (docs/48) |
| 27 | EtaItemCode | Short Text | 100 |  |  |  |  | مصر: كود الصنف لدى المصلحة – مثل EG-123456789-1001، مسجّل في بوابة المصلحة |
| 28 | ReorderQuantity | Currency (كمية) |  | ✔ | `0` | `>=0` |  | كمية إعادة الطلب – docs/74: ما يُقترح شراؤه حين يصل الرصيد لحد إعادة الطلب؛ 0 = ما يرفع الرصيد لضعف الحد |
| 29 | HasVariants | Yes/No |  |  | `False` |  |  | له مقاسات وألوان |
| 30 | ParentProductID | Number (Long) |  |  |  |  |  | الموديل – بدون علاقة: الصنف الأب لمقاس أو لون (docs/120) |
| 31 | VariantSize | Short Text | 20 |  |  |  |  | المقاس |
| 32 | VariantColor | Short Text | 30 |  |  |  |  | اللون |
| 33 | HasExpiry | Yes/No |  |  | `False` |  |  | يُتتبع بالتشغيلة وتاريخ الانتهاء |
| 34 | ExpiryAlertDays | Number (Integer) |  |  | `30` | `>=0` |  | التنبيه قبل الانتهاء (أيام) |

- المفتاح الأساسي: `ProductID`
- فهرس فريد: `ProductCode`
- فهرس فريد (يتجاهل الفارغ): `Barcode`
- فهرس عادي: `ProductName`
- فهرس عادي: `ParentProductID`

## ProductUnits

**وحدات الأصناف** – الوحدات الأكبر للصنف (docs/72): كرتونة أو علبة = عدد من وحدته الصغرى (Products.UnitID)، ولها باركودها وسعرها. المخزون والتكلفة بالوحدة الصغرى دائمًا؛ سطر البيع أو الشراء بأي وحدة يحفظ كميتها وسعرها ومعاملها.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ProductUnitID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 3 | UnitID | Number (Long) |  | ✔ |  |  | `Units.UnitID` | الوحدة |
| 4 | UnitFactor | Currency (كمية) |  | ✔ |  | `>0 And <>1` |  | عدد الوحدات الصغرى فيها |
| 5 | Barcode | Short Text | 50 |  |  |  |  | باركود الوحدة |
| 6 | SellingPrice | Currency |  | ✔ | `0` | `>=0` |  | سعر بيع الوحدة – 0 = سعر بيع الصنف × العدد |
| 7 | PurchasePrice | Currency |  | ✔ | `0` | `>=0` |  | سعر شراء الوحدة – بدون ضريبة؛ 0 = آخر سعر شراء للصنف × العدد |
| 8 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 9 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `ProductUnitID`
- فهرس فريد: `ProductID, UnitID`
- فهرس فريد (يتجاهل الفارغ): `Barcode`

## PriceListItems

**أسعار قوائم الأسعار** – سعر الصنف في قائمة أسعار (docs/73) لوحدة منه (فارغ = الوحدة الصغرى)، شامل الضريبة كسعر الصنف، ساريًا من تاريخ إلى تاريخ (فارغ = بلا حد). بين الأسعار السارية في يوم يُؤخذ الذي بدأ آخرًا.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PriceListItemID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | PriceListID | Number (Long) |  | ✔ |  |  | `PriceLists.PriceListID` | قائمة الأسعار |
| 3 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 4 | UnitID | Number (Long) |  |  |  |  | `Units.UnitID` | الوحدة – فارغ = الوحدة الصغرى للصنف |
| 5 | UnitPrice | Currency |  | ✔ | `0` | `>0` |  | السعر في القائمة |
| 6 | ValidFrom | Date/Time (تاريخ) |  |  |  |  |  | ساري من |
| 7 | ValidTo | Date/Time (تاريخ) |  |  |  |  |  | ساري حتى |
| 8 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `PriceListItemID`
- فهرس عادي: `PriceListID, ProductID`
- فهرس عادي: `ProductID`

## Promotions

**العروض والخصومات** – عروض البيع (docs/114): PERCENT = نسبة خصم على صنف أو تصنيف أو كل الأصناف، BUY_GET = اشترِ كمية من صنف واحصل على كمية من صنف (أو منه) بخصم (100% = مجانًا). يُطبّق في نقطة البيع العرض الساري يوم البيع، ولكل سطر عرض واحد: الأكبر خصمًا. خصم العرض لا يُحسب من حد خصم المستخدم.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PromotionID** 🔑 | AutoNumber |  |  |  |  |  | رقم العرض |
| 2 | PromoName | Short Text | 100 | ✔ |  |  |  | اسم العرض |
| 3 | PromoType | Short Text | 10 | ✔ | `"PERCENT"` | `In ("PERCENT","BUY_GET")` |  | نوع العرض |
| 4 | ProductID | Number (Long) |  |  |  |  | `Products.ProductID` | الصنف – نسبة الخصم: فارغ مع فراغ التصنيف = كل الأصناف؛ اشترِ واحصل: الصنف الذي يُشترى |
| 5 | CategoryID | Number (Long) |  |  |  |  | `Categories.CategoryID` | التصنيف – نسبة الخصم فقط |
| 6 | DiscountPercent | Currency (نسبة) |  | ✔ | `0` | `>=0 And <1` |  | نسبة الخصم |
| 7 | MinQty | Currency (كمية) |  | ✔ | `0` | `>=0` |  | أقل كمية في السطر – نسبة الخصم: بالوحدة الصغرى؛ 0 = أي كمية |
| 8 | BuyQty | Currency (كمية) |  | ✔ | `0` | `>=0` |  | كمية الشراء – بالوحدة الصغرى |
| 9 | GetProductID | Number (Long) |  |  |  |  | `Products.ProductID` | صنف الهدية – فارغ = الصنف نفسه |
| 10 | GetQty | Currency (كمية) |  | ✔ | `0` | `>=0` |  | كمية الهدية – بالوحدة الصغرى |
| 11 | GetPercent | Currency (نسبة) |  | ✔ | `1` | `>0 And <=1` |  | خصم الهدية |
| 12 | ValidFrom | Date/Time (تاريخ) |  |  |  |  |  | ساري من |
| 13 | ValidTo | Date/Time (تاريخ) |  |  |  |  |  | ساري حتى |
| 14 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 15 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 16 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `PromotionID`
- فهرس فريد: `PromoName`

## Coupons

**الكوبونات** – كوبونات الخصم (docs/114): كود يكتبه الكاشير فيُخصم من الفاتورة نسبة منها أو مبلغ، بعد خصومات الأسطر والعروض، بحد أدنى للفاتورة وعدد مرات استعمال (0 = بلا حد) وفترة سريان. خصم الكوبون لا يُحسب من حد خصم المستخدم.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CouponID** 🔑 | AutoNumber |  |  |  |  |  | رقم الكوبون |
| 2 | CouponCode | Short Text | 30 | ✔ |  |  |  | كود الكوبون |
| 3 | CouponName | Short Text | 100 |  |  |  |  | وصف الكوبون |
| 4 | DiscountPercent | Currency (نسبة) |  | ✔ | `0` | `>=0 And <1` |  | نسبة الخصم |
| 5 | DiscountAmount | Currency |  | ✔ | `0` | `>=0` |  | مبلغ الخصم |
| 6 | MinInvoice | Currency |  | ✔ | `0` | `>=0` |  | أقل قيمة للفاتورة |
| 7 | MaxUses | Number (Long) |  |  | `0` | `>=0` |  | عدد مرات الاستعمال |
| 8 | ValidFrom | Date/Time (تاريخ) |  |  |  |  |  | ساري من |
| 9 | ValidTo | Date/Time (تاريخ) |  |  |  |  |  | ساري حتى |
| 10 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 11 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 12 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `CouponID`
- فهرس فريد: `CouponCode`

## SalesInvoices

**فواتير المبيعات** – رأس فاتورة البيع. لا تُحذف ولا تُعدَّل بعد الحفظ؛ التصحيح بمرتجع.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SalesInvoiceID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | InvoiceNumber | Short Text | 20 | ✔ |  |  |  | رقم الفاتورة |
| 3 | InvoiceDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ ووقت الفاتورة |
| 4 | CustomerID | Number (Long) |  | ✔ | `1` |  | `Customers.CustomerID` | العميل |
| 5 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الكاشير |
| 6 | PaymentType | Short Text | 10 | ✔ | `"CASH"` | `In ("CASH","CREDIT")` |  | نوع البيع |
| 7 | PaymentMethodID | Number (Long) |  |  |  |  | `PaymentMethods.PaymentMethodID` | طريقة الدفع |
| 8 | SubTotal | Currency |  | ✔ | `0` | `>=0` |  | المجموع قبل الخصم – مجموع (الكمية × سعر الوحدة) بدون ضريبة |
| 9 | Discount | Currency |  | ✔ | `0` | `>=0` |  | الخصم – مجموع خصومات الأسطر (خصم الفاتورة يوزَّع على الأسطر) |
| 10 | TaxableAmount | Currency |  | ✔ | `0` | `>=0` |  | الخاضع للضريبة – SubTotal − Discount |
| 11 | Tax | Currency |  | ✔ | `0` | `>=0` |  | ضريبة القيمة المضافة – مجموع ضريبة الأسطر |
| 12 | TotalAmount | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي شامل الضريبة – TaxableAmount + Tax |
| 13 | PaidAmount | Currency |  | ✔ | `0` | `>=0` |  | المدفوع – المبلغ المحتسب من الفاتورة (لا يتجاوز الإجمالي) |
| 14 | RemainingAmount | Currency |  | ✔ | `0` | `>=0` |  | المتبقي – يُضاف إلى رصيد العميل في البيع الآجل |
| 15 | AmountTendered | Currency |  | ✔ | `0` | `>=0` |  | المبلغ المستلم – ما سلّمه العميل نقدًا |
| 16 | ChangeDue | Currency |  | ✔ | `0` | `>=0` |  | الباقي للعميل |
| 17 | DueDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ الاستحقاق |
| 18 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 19 | InvoiceSubType | Short Text | 10 | ✔ | `"SIMPLIFIED"` | `In ("SIMPLIFIED","STANDARD")` |  | نوع الفاتورة الضريبية – مبسطة للأفراد B2C، ضريبية للمنشآت B2B (للعميل رقم ضريبي) |
| 20 | InvoiceTypeCode | Short Text | 3 | ✔ | `"388"` | `In ("388","381","383")` |  | رمز نوع المستند |
| 21 | InvoiceUUID | Short Text | 36 |  |  |  |  | المعرّف الفريد UUID |
| 22 | ICV | Number (Long) |  |  |  |  |  | عدّاد الفواتير ICV – تسلسل مشترك لكل المستندات المرسلة للهيئة |
| 23 | InvoiceHash | Short Text | 255 |  |  |  |  | بصمة المستند |
| 24 | PreviousInvoiceHash | Short Text | 255 |  |  |  |  | بصمة المستند السابق |
| 25 | QRCodeData | Long Text |  |  |  |  |  | بيانات رمز QR |
| 26 | ZatcaStatus | Short Text | 20 | ✔ | `"NOT_SENT"` | `In ("NOT_SENT","PENDING","REPORTED","CLEARED","WARNING","REJECTED","SUBMITTED","VALID","INVALID","CANCELLED")` |  | حالة الفاتورة الإلكترونية – السعودية: REPORTED / CLEARED، مصر: SUBMITTED / VALID / INVALID (docs/45) |
| 27 | ZatcaSubmittedAt | Date/Time |  |  |  |  |  | تاريخ الإرسال للهيئة |
| 28 | ZatcaResponse | Long Text |  |  |  |  |  | رد الهيئة |
| 29 | SignedXmlPath | Short Text | 255 |  |  |  |  | مسار ملف XML الموقّع |
| 30 | EInvoiceAttempts | Number (Integer) |  |  | `0` |  |  | محاولات الإرسال |
| 31 | EInvoiceXml | Long Text |  |  |  |  |  | ملف الفاتورة الإلكترونية الموقّع |
| 32 | EInvoiceError | Short Text | 255 |  |  |  |  | آخر خطأ في الإرسال |
| 33 | EtaUUID | Short Text | 64 |  |  |  |  | معرّف الإيصال الإلكتروني المصري – SHA-256 للإيصال (docs/48) |
| 34 | EtaPreviousUUID | Short Text | 64 |  |  |  |  | معرّف الإيصال السابق للجهاز |
| 35 | EtaSubmissionId | Short Text | 50 |  |  |  |  | رقم الإرسال لدى المصلحة |
| 36 | EtaLongId | Short Text | 100 |  |  |  |  | الرقم الطويل للفاتورة الإلكترونية المصرية – لرابط المستند ورمز QR (docs/49) |
| 37 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 38 | OrderType | Short Text | 10 |  |  | `Is Null Or In ("DINE_IN","TAKEAWAY","DELIVERY")` |  | نوع الطلب |
| 39 | TableNo | Short Text | 10 |  |  |  |  | رقم الطاولة |
| 40 | DeliveryPhone | Short Text | 20 |  |  |  |  | جوال التوصيل |
| 41 | DeliveryAddress | Short Text | 255 |  |  |  |  | عنوان التوصيل |
| 42 | OrderName | Short Text | 50 |  |  |  |  | اسم العميل على الطلب |
| 43 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | صندوق النقدية – يُملأ عند الدفع النقدي: المبلغ المدفوع يدخل هذا الصندوق |
| 44 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | البنك – المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك |
| 45 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة – من مركز الكاشير، وإلا المركز الافتراضي |
| 46 | SalesRepID | Number (Long) |  |  |  |  | `SalesReps.SalesRepID` | المندوب – من مندوب العميل، وإلا مندوب المستخدم |
| 47 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |
| 48 | ClientRef | Short Text | 40 |  |  |  |  | رقم الفاتورة في جهاز نقطة البيع – من نقطة البيع على Windows (docs/83): يمنع تكرار الفاتورة إذا أُعيد إرسالها بعد انقطاع الاتصال |
| 49 | CouponID | Number (Long) |  |  |  |  | `Coupons.CouponID` | الكوبون – docs/114: الكوبون الذي خُصم من الفاتورة |

- المفتاح الأساسي: `SalesInvoiceID`
- فهرس فريد: `InvoiceNumber`
- فهرس عادي: `InvoiceDate`
- فهرس فريد (يتجاهل الفارغ): `InvoiceUUID`
- فهرس عادي: `ZatcaStatus`
- فهرس فريد (يتجاهل الفارغ): `ClientRef`
- قاعدة تحقق على مستوى الجدول: `[PaidAmount]<=[TotalAmount] And [RemainingAmount]=[TotalAmount]-[PaidAmount]` – المدفوع لا يتجاوز الإجمالي، والمتبقي = الإجمالي − المدفوع

## SalesInvoiceDetails

**تفاصيل فواتير المبيعات** – أسطر فاتورة البيع، مع حفظ تكلفة الصنف لحظة البيع لحساب الربح بدقة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SalesDetailID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر الداخلي |
| 2 | SalesInvoiceID | Number (Long) |  | ✔ |  |  | `SalesInvoices.SalesInvoiceID` | الفاتورة |
| 3 | LineNumber | Number (Integer) |  | ✔ |  |  |  | رقم السطر |
| 4 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | المنتج |
| 5 | Quantity | Currency (كمية) |  | ✔ |  | `>0` |  | الكمية |
| 6 | UnitPrice | Currency |  | ✔ | `0` | `>=0` |  | سعر الوحدة – بدون ضريبة |
| 7 | Discount | Currency |  | ✔ | `0` | `>=0` |  | الخصم – قيمة الخصم على السطر بدون ضريبة |
| 8 | NetAmount | Currency |  | ✔ | `0` | `>=0` |  | الصافي قبل الضريبة – Quantity × UnitPrice − Discount |
| 9 | VATCategory | Short Text | 1 | ✔ | `"S"` | `In ("S","Z","E")` |  | الفئة الضريبية |
| 10 | VATRate | Currency (نسبة) |  | ✔ | `0.15` | `>=0 And <1` |  | نسبة الضريبة |
| 11 | Tax | Currency |  | ✔ | `0` | `>=0` |  | الضريبة |
| 12 | LineTotal | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي شامل الضريبة – NetAmount + Tax |
| 13 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة الوحدة – AverageCost لحظة البيع |
| 14 | LineNote | Short Text | 100 |  |  |  |  | ملاحظة السطر – الحجم والخيارات (الكافيه) |
| 15 | UnitID | Number (Long) |  |  |  |  | `Units.UnitID` | وحدة السطر – فارغ = الوحدة الصغرى للصنف (Products.UnitID) |
| 16 | UnitFactor | Currency (كمية) |  | ✔ | `1` | `>0` |  | عدد الوحدات الصغرى في وحدة السطر |
| 17 | PromotionID | Number (Long) |  |  |  |  | `Promotions.PromotionID` | العرض – docs/114: العرض الذي خصم من السطر (خصم السطر يشمله) |

- المفتاح الأساسي: `SalesDetailID`
- فهرس فريد: `SalesInvoiceID, LineNumber`

## SalesReturns

**مرتجعات المبيعات** – إشعار دائن مرتبط بالفاتورة الأصلية؛ يعيد الكمية للمخزون ويعكس المبلغ.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SalesReturnID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ReturnNumber | Short Text | 20 | ✔ |  |  |  | رقم المرتجع |
| 3 | ReturnDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ المرتجع |
| 4 | SalesInvoiceID | Number (Long) |  | ✔ |  |  | `SalesInvoices.SalesInvoiceID` | الفاتورة الأصلية |
| 5 | CustomerID | Number (Long) |  | ✔ |  |  | `Customers.CustomerID` | العميل |
| 6 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 7 | Reason | Short Text | 255 | ✔ |  |  |  | سبب الإرجاع – إلزامي في الإشعار الدائن حسب متطلبات الهيئة |
| 8 | RefundType | Short Text | 10 | ✔ | `"CASH"` | `In ("CASH","CREDIT")` |  | طريقة رد المبلغ |
| 9 | PaymentMethodID | Number (Long) |  |  |  |  | `PaymentMethods.PaymentMethodID` | طريقة الرد |
| 10 | SubTotal | Currency |  | ✔ | `0` | `>=0` |  | المجموع قبل الخصم – مجموع (الكمية × سعر الوحدة) بدون ضريبة |
| 11 | Discount | Currency |  | ✔ | `0` | `>=0` |  | الخصم – مجموع خصومات الأسطر (خصم الفاتورة يوزَّع على الأسطر) |
| 12 | TaxableAmount | Currency |  | ✔ | `0` | `>=0` |  | الخاضع للضريبة – SubTotal − Discount |
| 13 | Tax | Currency |  | ✔ | `0` | `>=0` |  | ضريبة القيمة المضافة – مجموع ضريبة الأسطر |
| 14 | TotalAmount | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي شامل الضريبة – TaxableAmount + Tax |
| 15 | RefundedAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ المردود نقدًا |
| 16 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 17 | InvoiceSubType | Short Text | 10 | ✔ | `"SIMPLIFIED"` | `In ("SIMPLIFIED","STANDARD")` |  | نوع الفاتورة الضريبية – مبسطة للأفراد B2C، ضريبية للمنشآت B2B (للعميل رقم ضريبي) |
| 18 | InvoiceTypeCode | Short Text | 3 | ✔ | `"381"` | `In ("388","381","383")` |  | رمز نوع المستند |
| 19 | InvoiceUUID | Short Text | 36 |  |  |  |  | المعرّف الفريد UUID |
| 20 | ICV | Number (Long) |  |  |  |  |  | عدّاد الفواتير ICV – تسلسل مشترك لكل المستندات المرسلة للهيئة |
| 21 | InvoiceHash | Short Text | 255 |  |  |  |  | بصمة المستند |
| 22 | PreviousInvoiceHash | Short Text | 255 |  |  |  |  | بصمة المستند السابق |
| 23 | QRCodeData | Long Text |  |  |  |  |  | بيانات رمز QR |
| 24 | ZatcaStatus | Short Text | 20 | ✔ | `"NOT_SENT"` | `In ("NOT_SENT","PENDING","REPORTED","CLEARED","WARNING","REJECTED","SUBMITTED","VALID","INVALID","CANCELLED")` |  | حالة الفاتورة الإلكترونية – السعودية: REPORTED / CLEARED، مصر: SUBMITTED / VALID / INVALID (docs/45) |
| 25 | ZatcaSubmittedAt | Date/Time |  |  |  |  |  | تاريخ الإرسال للهيئة |
| 26 | ZatcaResponse | Long Text |  |  |  |  |  | رد الهيئة |
| 27 | SignedXmlPath | Short Text | 255 |  |  |  |  | مسار ملف XML الموقّع |
| 28 | EInvoiceAttempts | Number (Integer) |  |  | `0` |  |  | محاولات الإرسال |
| 29 | EInvoiceXml | Long Text |  |  |  |  |  | ملف الفاتورة الإلكترونية الموقّع |
| 30 | EInvoiceError | Short Text | 255 |  |  |  |  | آخر خطأ في الإرسال |
| 31 | EtaUUID | Short Text | 64 |  |  |  |  | معرّف الإيصال الإلكتروني المصري – SHA-256 للإيصال (docs/48) |
| 32 | EtaPreviousUUID | Short Text | 64 |  |  |  |  | معرّف الإيصال السابق للجهاز |
| 33 | EtaSubmissionId | Short Text | 50 |  |  |  |  | رقم الإرسال لدى المصلحة |
| 34 | EtaLongId | Short Text | 100 |  |  |  |  | الرقم الطويل للفاتورة الإلكترونية المصرية – لرابط المستند ورمز QR (docs/49) |
| 35 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 36 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | صندوق النقدية – الرد النقدي يخرج من هذا الصندوق |
| 37 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | البنك – المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك |
| 38 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة – مركز الفاتورة الأصلية |
| 39 | SalesRepID | Number (Long) |  |  |  |  | `SalesReps.SalesRepID` | المندوب – مندوب الفاتورة الأصلية |
| 40 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |
| 41 | ClientRef | Short Text | 40 |  |  |  |  | رقم المرتجع في جهاز نقطة البيع – من نقطة البيع على Windows (docs/86): يمنع تكرار المرتجع إذا أُعيد إرساله بعد انقطاع الاتصال |

- المفتاح الأساسي: `SalesReturnID`
- فهرس فريد: `ReturnNumber`
- فهرس عادي: `ReturnDate`
- فهرس فريد (يتجاهل الفارغ): `InvoiceUUID`
- فهرس فريد (يتجاهل الفارغ): `ClientRef`
- قاعدة تحقق على مستوى الجدول: `[RefundedAmount]<=[TotalAmount]` – المبلغ المردود لا يتجاوز قيمة المرتجع

## SalesReturnDetails

**تفاصيل مرتجعات المبيعات** – الأسطر المرتجعة، كل سطر يشير إلى سطر الفاتورة الأصلي لمنع إرجاع أكثر مما بيع.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ReturnDetailID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر الداخلي |
| 2 | SalesReturnID | Number (Long) |  | ✔ |  |  | `SalesReturns.SalesReturnID` | المرتجع |
| 3 | SalesDetailID | Number (Long) |  | ✔ |  |  | `SalesInvoiceDetails.SalesDetailID` | سطر الفاتورة الأصلي |
| 4 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | المنتج |
| 5 | Quantity | Currency (كمية) |  | ✔ |  | `>0` |  | الكمية المرتجعة |
| 6 | UnitPrice | Currency |  | ✔ | `0` | `>=0` |  | سعر الوحدة |
| 7 | Discount | Currency |  | ✔ | `0` | `>=0` |  | الخصم |
| 8 | NetAmount | Currency |  | ✔ | `0` | `>=0` |  | الصافي قبل الضريبة |
| 9 | VATCategory | Short Text | 1 | ✔ | `"S"` | `In ("S","Z","E")` |  | الفئة الضريبية |
| 10 | VATRate | Currency (نسبة) |  | ✔ | `0.15` | `>=0 And <1` |  | نسبة الضريبة |
| 11 | Tax | Currency |  | ✔ | `0` | `>=0` |  | الضريبة |
| 12 | LineTotal | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي شامل الضريبة |
| 13 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة الوحدة – نفس تكلفة سطر البيع الأصلي |
| 14 | ReturnToStock | Yes/No |  |  | `True` |  |  | يعاد للمخزون |
| 15 | UnitID | Number (Long) |  |  |  |  | `Units.UnitID` | وحدة السطر – فارغ = الوحدة الصغرى للصنف (Products.UnitID) |
| 16 | UnitFactor | Currency (كمية) |  | ✔ | `1` | `>0` |  | عدد الوحدات الصغرى في وحدة السطر |

- المفتاح الأساسي: `ReturnDetailID`

## PurchaseInvoices

**فواتير المشتريات** – رأس فاتورة الشراء من المورد.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PurchaseInvoiceID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | InvoiceNumber | Short Text | 20 | ✔ |  |  |  | رقم الفاتورة الداخلي |
| 3 | SupplierInvoiceNo | Short Text | 30 |  |  |  |  | رقم فاتورة المورد |
| 4 | InvoiceDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الفاتورة |
| 5 | SupplierID | Number (Long) |  | ✔ |  |  | `Suppliers.SupplierID` | المورد |
| 6 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 7 | PaymentType | Short Text | 10 | ✔ | `"CASH"` | `In ("CASH","CREDIT")` |  | نوع الشراء |
| 8 | PaymentMethodID | Number (Long) |  |  |  |  | `PaymentMethods.PaymentMethodID` | طريقة الدفع |
| 9 | SubTotal | Currency |  | ✔ | `0` | `>=0` |  | المجموع قبل الخصم – مجموع (الكمية × سعر الوحدة) بدون ضريبة |
| 10 | Discount | Currency |  | ✔ | `0` | `>=0` |  | الخصم – مجموع خصومات الأسطر (خصم الفاتورة يوزَّع على الأسطر) |
| 11 | TaxableAmount | Currency |  | ✔ | `0` | `>=0` |  | الخاضع للضريبة – SubTotal − Discount |
| 12 | Tax | Currency |  | ✔ | `0` | `>=0` |  | ضريبة القيمة المضافة – مجموع ضريبة الأسطر |
| 13 | TotalAmount | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي شامل الضريبة – TaxableAmount + Tax |
| 14 | PaidAmount | Currency |  | ✔ | `0` | `>=0` |  | المدفوع |
| 15 | RemainingAmount | Currency |  | ✔ | `0` | `>=0` |  | المتبقي – يُضاف إلى رصيد المورد |
| 16 | DueDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ الاستحقاق |
| 17 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 18 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 19 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | صندوق النقدية – المدفوع نقدًا يخرج من هذا الصندوق |
| 20 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | البنك – المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك |
| 21 | CurrencyCode | Short Text | 3 |  | `"SAR"` |  | `Currencies.CurrencyCode` | العملة – فارغ = عملة البرنامج (Settings.CurrencyCode) |
| 22 | ExchangeRate | Currency (نسبة) |  | ✔ | `1` | `>0` |  | معامل التحويل – قيمة وحدة واحدة من العملة بعملة البرنامج |
| 23 | ForeignAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ بالعملة – الإجمالي بعملة المستند (0 للمستندات القديمة) |
| 24 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |

- المفتاح الأساسي: `PurchaseInvoiceID`
- فهرس فريد: `InvoiceNumber`
- فهرس عادي: `InvoiceDate`
- فهرس عادي: `SupplierInvoiceNo`
- قاعدة تحقق على مستوى الجدول: `[PaidAmount]<=[TotalAmount] And [RemainingAmount]=[TotalAmount]-[PaidAmount]` – المدفوع لا يتجاوز الإجمالي، والمتبقي = الإجمالي − المدفوع

## PurchaseInvoiceDetails

**تفاصيل فواتير المشتريات** – أسطر فاتورة الشراء.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PurchaseDetailID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر الداخلي |
| 2 | PurchaseInvoiceID | Number (Long) |  | ✔ |  |  | `PurchaseInvoices.PurchaseInvoiceID` | الفاتورة |
| 3 | LineNumber | Number (Integer) |  | ✔ |  |  |  | رقم السطر |
| 4 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | المنتج |
| 5 | Quantity | Currency (كمية) |  | ✔ |  | `>0` |  | الكمية |
| 6 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة الوحدة – بدون ضريبة |
| 7 | Discount | Currency |  | ✔ | `0` | `>=0` |  | الخصم |
| 8 | NetAmount | Currency |  | ✔ | `0` | `>=0` |  | الصافي قبل الضريبة |
| 9 | VATRate | Currency (نسبة) |  | ✔ | `0.15` | `>=0 And <1` |  | نسبة الضريبة |
| 10 | Tax | Currency |  | ✔ | `0` | `>=0` |  | ضريبة المدخلات |
| 11 | LineTotal | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي شامل الضريبة |
| 12 | UnitID | Number (Long) |  |  |  |  | `Units.UnitID` | وحدة السطر – فارغ = الوحدة الصغرى للصنف (Products.UnitID) |
| 13 | UnitFactor | Currency (كمية) |  | ✔ | `1` | `>0` |  | عدد الوحدات الصغرى في وحدة السطر |

- المفتاح الأساسي: `PurchaseDetailID`
- فهرس فريد: `PurchaseInvoiceID, LineNumber`

## PurchaseReturns

**مرتجعات المشتريات** – إرجاع بضاعة للمورد مرتبط بفاتورة الشراء الأصلية.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PurchaseReturnID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ReturnNumber | Short Text | 20 | ✔ |  |  |  | رقم المرتجع |
| 3 | ReturnDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ المرتجع |
| 4 | PurchaseInvoiceID | Number (Long) |  | ✔ |  |  | `PurchaseInvoices.PurchaseInvoiceID` | فاتورة الشراء الأصلية |
| 5 | SupplierID | Number (Long) |  | ✔ |  |  | `Suppliers.SupplierID` | المورد |
| 6 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 7 | Reason | Short Text | 255 | ✔ |  |  |  | سبب الإرجاع |
| 8 | RefundType | Short Text | 10 | ✔ | `"CREDIT"` | `In ("CASH","CREDIT")` |  | طريقة الاسترداد |
| 9 | PaymentMethodID | Number (Long) |  |  |  |  | `PaymentMethods.PaymentMethodID` | طريقة الاسترداد |
| 10 | SubTotal | Currency |  | ✔ | `0` | `>=0` |  | المجموع قبل الخصم – مجموع (الكمية × سعر الوحدة) بدون ضريبة |
| 11 | Discount | Currency |  | ✔ | `0` | `>=0` |  | الخصم – مجموع خصومات الأسطر (خصم الفاتورة يوزَّع على الأسطر) |
| 12 | TaxableAmount | Currency |  | ✔ | `0` | `>=0` |  | الخاضع للضريبة – SubTotal − Discount |
| 13 | Tax | Currency |  | ✔ | `0` | `>=0` |  | ضريبة القيمة المضافة – مجموع ضريبة الأسطر |
| 14 | TotalAmount | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي شامل الضريبة – TaxableAmount + Tax |
| 15 | RefundedAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ المسترد نقدًا |
| 16 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 17 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 18 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | صندوق النقدية – الاسترداد النقدي يدخل هذا الصندوق |
| 19 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | البنك – المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك |
| 20 | CurrencyCode | Short Text | 3 |  | `"SAR"` |  | `Currencies.CurrencyCode` | العملة – فارغ = عملة البرنامج (Settings.CurrencyCode) |
| 21 | ExchangeRate | Currency (نسبة) |  | ✔ | `1` | `>0` |  | معامل التحويل – قيمة وحدة واحدة من العملة بعملة البرنامج |
| 22 | ForeignAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ بالعملة – الإجمالي بعملة المستند (0 للمستندات القديمة) |
| 23 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |

- المفتاح الأساسي: `PurchaseReturnID`
- فهرس فريد: `ReturnNumber`
- فهرس عادي: `ReturnDate`
- قاعدة تحقق على مستوى الجدول: `[RefundedAmount]<=[TotalAmount]` – المبلغ المسترد لا يتجاوز قيمة المرتجع

## PurchaseReturnDetails

**تفاصيل مرتجعات المشتريات** – الأسطر المرتجعة للمورد.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PurchaseReturnDetailID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر الداخلي |
| 2 | PurchaseReturnID | Number (Long) |  | ✔ |  |  | `PurchaseReturns.PurchaseReturnID` | المرتجع |
| 3 | PurchaseDetailID | Number (Long) |  | ✔ |  |  | `PurchaseInvoiceDetails.PurchaseDetailID` | سطر الفاتورة الأصلي |
| 4 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | المنتج |
| 5 | Quantity | Currency (كمية) |  | ✔ |  | `>0` |  | الكمية المرتجعة |
| 6 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة الوحدة |
| 7 | Discount | Currency |  | ✔ | `0` | `>=0` |  | الخصم |
| 8 | NetAmount | Currency |  | ✔ | `0` | `>=0` |  | الصافي قبل الضريبة |
| 9 | VATRate | Currency (نسبة) |  | ✔ | `0.15` | `>=0 And <1` |  | نسبة الضريبة |
| 10 | Tax | Currency |  | ✔ | `0` | `>=0` |  | الضريبة |
| 11 | LineTotal | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي شامل الضريبة |
| 12 | UnitID | Number (Long) |  |  |  |  | `Units.UnitID` | وحدة السطر – فارغ = الوحدة الصغرى للصنف (Products.UnitID) |
| 13 | UnitFactor | Currency (كمية) |  | ✔ | `1` | `>0` |  | عدد الوحدات الصغرى في وحدة السطر |

- المفتاح الأساسي: `PurchaseReturnDetailID`

## CustomerPayments

**دفعات العملاء (سندات القبض)** – المبالغ المستلمة من العملاء لسداد أرصدتهم الآجلة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PaymentID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | PaymentNumber | Short Text | 20 | ✔ |  |  |  | رقم السند |
| 3 | CustomerID | Number (Long) |  | ✔ |  |  | `Customers.CustomerID` | العميل |
| 4 | PaymentDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الدفعة |
| 5 | Amount | Currency |  | ✔ | `0` | `>0` |  | المبلغ |
| 6 | PaymentMethodID | Number (Long) |  | ✔ | `1` |  | `PaymentMethods.PaymentMethodID` | طريقة الدفع |
| 7 | SalesInvoiceID | Number (Long) |  |  |  |  | `SalesInvoices.SalesInvoiceID` | عن فاتورة (اختياري) |
| 8 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 9 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 10 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 11 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | صندوق النقدية – المبلغ النقدي يدخل هذا الصندوق |
| 12 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | البنك – المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك |
| 13 | CurrencyCode | Short Text | 3 |  | `"SAR"` |  | `Currencies.CurrencyCode` | العملة – فارغ = عملة البرنامج (Settings.CurrencyCode) |
| 14 | ExchangeRate | Currency (نسبة) |  | ✔ | `1` | `>0` |  | معامل التحويل – قيمة وحدة واحدة من العملة بعملة البرنامج |
| 15 | ForeignAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ بالعملة – الإجمالي بعملة المستند (0 للمستندات القديمة) |
| 16 | SalesRepID | Number (Long) |  |  |  |  | `SalesReps.SalesRepID` | المندوب – المحصِّل: مندوب العميل، وإلا مندوب المستخدم |
| 17 | ClientRef | Short Text | 40 |  |  |  |  | رقم السند في جهاز نقطة البيع – من نقطة البيع على Windows (docs/86): يمنع تكرار السند إذا أُعيد إرساله بعد انقطاع الاتصال |

- المفتاح الأساسي: `PaymentID`
- فهرس فريد: `PaymentNumber`
- فهرس عادي: `PaymentDate`
- فهرس فريد (يتجاهل الفارغ): `ClientRef`

## SupplierPayments

**دفعات الموردين (سندات الصرف)** – المبالغ المدفوعة للموردين لسداد أرصدتهم.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PaymentID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | PaymentNumber | Short Text | 20 | ✔ |  |  |  | رقم السند |
| 3 | SupplierID | Number (Long) |  | ✔ |  |  | `Suppliers.SupplierID` | المورد |
| 4 | PaymentDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الدفعة |
| 5 | Amount | Currency |  | ✔ | `0` | `>0` |  | المبلغ |
| 6 | PaymentMethodID | Number (Long) |  | ✔ | `1` |  | `PaymentMethods.PaymentMethodID` | طريقة الدفع |
| 7 | PurchaseInvoiceID | Number (Long) |  |  |  |  | `PurchaseInvoices.PurchaseInvoiceID` | عن فاتورة (اختياري) |
| 8 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 9 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 10 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 11 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | صندوق النقدية – المبلغ النقدي يخرج من هذا الصندوق |
| 12 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | البنك – المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك |
| 13 | CurrencyCode | Short Text | 3 |  | `"SAR"` |  | `Currencies.CurrencyCode` | العملة – فارغ = عملة البرنامج (Settings.CurrencyCode) |
| 14 | ExchangeRate | Currency (نسبة) |  | ✔ | `1` | `>0` |  | معامل التحويل – قيمة وحدة واحدة من العملة بعملة البرنامج |
| 15 | ForeignAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ بالعملة – الإجمالي بعملة المستند (0 للمستندات القديمة) |

- المفتاح الأساسي: `PaymentID`
- فهرس فريد: `PaymentNumber`
- فهرس عادي: `PaymentDate`

## Banks

**البنوك** – كل حساب بنكي للمحل. حسابه في الدليل 120000 + رقمه تحت «الحسابات البنكية» (1210).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **BankID** 🔑 | AutoNumber |  |  |  |  |  | رقم البنك |
| 2 | BankName | Short Text | 100 | ✔ |  |  |  | اسم البنك / الحساب |
| 3 | BankNameEn | Short Text | 100 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | AccountNo | Short Text | 30 |  |  |  |  | رقم الحساب |
| 5 | IBAN | Short Text | 34 |  |  |  |  | الآيبان |
| 6 | OpeningBalance | Currency |  | ✔ | `0` |  |  | الرصيد الافتتاحي – رصيد الحساب في البنك عند بدء استخدام البرنامج |
| 7 | OpeningDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ الرصيد الافتتاحي |
| 8 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 9 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 10 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `BankID`
- فهرس فريد: `BankName`

## BankTransactions

**الحركات البنكية** – إيداع نقدية من صندوق، سحب إلى صندوق، تسوية تحصيلات مدى (بعمولتها)، تحويل بين بنكين، وحركات أخرى (عمولات، فوائد، قروض...) بحساب مقابل.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **BankTxID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | TxNumber | Short Text | 20 | ✔ |  |  |  | رقم الحركة |
| 3 | TxDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | التاريخ |
| 4 | TxType | Short Text | 12 | ✔ |  | `In ("DEPOSIT","WITHDRAW","SETTLEMENT","TRANSFER","OTHER_IN","OTHER_OUT")` |  | النوع |
| 5 | BankID | Number (Long) |  | ✔ |  |  | `Banks.BankID` | البنك |
| 6 | ToBankID | Number (Long) |  |  |  |  | `Banks.BankID` | إلى بنك |
| 7 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | الصندوق |
| 8 | CounterAccount | Number (Long) |  |  |  |  | `Accounts.AccountCode` | الحساب المقابل |
| 9 | Amount | Currency |  | ✔ | `0` | `>0` |  | المبلغ – في تسوية مدى: إجمالي التحصيلات قبل العمولة |
| 10 | FeeAmount | Currency |  | ✔ | `0` | `>=0` |  | العمولة – تسوية مدى: عمولة البنك بدون ضريبة |
| 11 | FeeVAT | Currency |  | ✔ | `0` | `>=0` |  | ضريبة العمولة – ضريبة مدخلات على العمولة |
| 12 | Reference | Short Text | 40 |  |  |  |  | مرجع البنك |
| 13 | Description | Short Text | 255 |  |  |  |  | البيان |
| 14 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 15 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `BankTxID`
- فهرس فريد: `TxNumber`
- فهرس عادي: `TxDate`
- قاعدة تحقق على مستوى الجدول: `[FeeAmount]+[FeeVAT]<[Amount] Or [TxType]<>"SETTLEMENT"` – العمولة وضريبتها أقل من مبلغ التسوية

## Cheques

**الشيكات الواردة والصادرة** – شيك وارد من عميل (يسدد رصيده ويبقى في «شيكات تحت التحصيل» حتى يُحصَّل في البنك أو يرتد) أو صادر لمورد (يسدد رصيده ويبقى في «أوراق الدفع» حتى يصرفه البنك أو يرتد).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ChequeID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ChequeRef | Short Text | 20 | ✔ |  |  |  | رقم القيد الداخلي |
| 3 | Direction | Short Text | 3 | ✔ |  | `In ("IN","OUT")` |  | الاتجاه |
| 4 | CustomerID | Number (Long) |  |  |  |  | `Customers.CustomerID` | العميل (الوارد) |
| 5 | SupplierID | Number (Long) |  |  |  |  | `Suppliers.SupplierID` | المورد (الصادر) |
| 6 | ChequeNo | Short Text | 30 | ✔ |  |  |  | رقم الشيك |
| 7 | DrawerBank | Short Text | 100 |  |  |  |  | بنك الساحب (الوارد) |
| 8 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | بنكنا – الوارد: البنك الذي حُصِّل فيه؛ الصادر: البنك المسحوب عليه |
| 9 | IssueDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ الاستلام / الإصدار |
| 10 | DueDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ الاستحقاق |
| 11 | Amount | Currency |  | ✔ | `0` | `>0` |  | المبلغ |
| 12 | Status | Short Text | 10 | ✔ | `"PENDING"` | `In ("PENDING","COLLECTED","BOUNCED")` |  | الحالة |
| 13 | StatusDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ التحصيل / الارتداد |
| 14 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 15 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 16 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `ChequeID`
- فهرس فريد: `ChequeRef`
- فهرس عادي: `DueDate`
- فهرس عادي: `ChequeNo`
- قاعدة تحقق على مستوى الجدول: `([Direction]="IN" And [CustomerID] Is Not Null And [SupplierID] Is Null) Or ([Direction]="OUT" And [SupplierID] Is Not Null And [CustomerID] Is Null)` – الشيك الوارد لعميل، والصادر لمورد

## FixedAssets

**الأصول الثابتة** – سجل الأصول: التكلفة وحساب الأصل، والعمر الإنتاجي بالأشهر، والقيمة المتبقية، ومصدر الشراء. يُهلك شهريًا بالقسط الثابت أو المتناقص، ويُعاد تقييمه، ويُنقل بين مراكز التكلفة، ويُستبعد عند بيعه أو تلفه.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **AssetID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | AssetCode | Short Text | 20 | ✔ |  |  |  | رقم الأصل |
| 3 | AssetName | Short Text | 150 | ✔ |  |  |  | اسم الأصل |
| 4 | AssetAccount | Number (Long) |  | ✔ |  |  | `Accounts.AccountCode` | حساب الأصل – حساب فرعي من الأصول غير المتداولة (12)، مثل الأثاث أو الأجهزة |
| 5 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة – يذهب إليه إهلاك الأصل وربح أو خسارة بيعه |
| 6 | PurchaseDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ الشراء |
| 7 | Cost | Currency |  | ✔ | `0` | `>0` |  | التكلفة بدون الضريبة |
| 8 | InputVAT | Currency |  | ✔ | `0` | `>=0` |  | ضريبة المدخلات |
| 9 | SalvageValue | Currency |  | ✔ | `0` | `>=0` |  | القيمة المتبقية في آخر العمر |
| 10 | UsefulLifeMonths | Number (Integer) |  | ✔ |  | `>0` |  | العمر الإنتاجي (شهر) |
| 11 | DepStartDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | بداية الإهلاك (يُهلك من شهر هذا التاريخ) |
| 12 | DepMethod | Short Text | 2 | ✔ | `"SL"` | `In ("SL","DB")` |  | طريقة الإهلاك |
| 13 | DepRate | Currency (نسبة) |  | ✔ | `0` | `>=0 And <=1` |  | نسبة القسط المتناقص السنوية (0 = ضعف نسبة القسط الثابت) |
| 14 | SourceType | Short Text | 10 | ✔ | `"BANK"` | `In ("OPENING","BANK","CASHBOX","ACCOUNT")` |  | مصدر الشراء |
| 15 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | البنك |
| 16 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | الصندوق |
| 17 | CounterAccount | Number (Long) |  |  |  |  | `Accounts.AccountCode` | الحساب الدائن (حساب آخر) |
| 18 | OpeningAccumDep | Currency |  | ✔ | `0` | `>=0` |  | إهلاك سابق (للأصول الموجودة قبل البرنامج) |
| 19 | Status | Short Text | 10 | ✔ | `"ACTIVE"` | `In ("ACTIVE","DISPOSED")` |  | الحالة |
| 20 | DisposalDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ البيع / الاستبعاد |
| 21 | DisposalProceeds | Currency |  | ✔ | `0` | `>=0` |  | ثمن البيع |
| 22 | DisposalTo | Short Text | 10 |  |  | `Is Null Or In ("NONE","BANK","CASHBOX")` |  | استلام الثمن |
| 23 | DisposalBankID | Number (Long) |  |  |  |  | `Banks.BankID` | بنك استلام الثمن |
| 24 | DisposalCashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | صندوق استلام الثمن |
| 25 | DisposalAccumDep | Currency |  | ✔ | `0` | `>=0` |  | مجمع الإهلاك يوم الاستبعاد |
| 26 | DisposalVAT | Currency |  | ✔ | `0` | `>=0` |  | ضريبة المخرجات على ثمن البيع |
| 27 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 28 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 29 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `AssetID`
- فهرس فريد: `AssetCode`
- فهرس عادي: `AssetAccount`
- قاعدة تحقق على مستوى الجدول: `[SalvageValue]+[OpeningAccumDep]<=[Cost]` – القيمة المتبقية والإهلاك السابق لا يتجاوزان التكلفة

## DepreciationRuns

**قيود الإهلاك الشهرية** – قيد إهلاك كل شهر: مصروف الإهلاك (5600) مدين ومجمع الإهلاك (1790) دائن، بسطر لكل أصل.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RunID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | RunNumber | Short Text | 20 | ✔ |  |  |  | رقم القيد |
| 3 | RunMonth | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | الشهر (آخر يوم فيه) |
| 4 | TotalAmount | Currency |  | ✔ | `0` | `>=0` |  | إجمالي الإهلاك |
| 5 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `RunID`
- فهرس فريد: `RunNumber`
- فهرس فريد: `RunMonth`

## AssetDepreciations

**إهلاك كل أصل في كل شهر** – أسطر قيد الإهلاك الشهري.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **DepreciationID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | RunID | Number (Long) |  | ✔ |  |  | `DepreciationRuns.RunID` | قيد الإهلاك |
| 3 | LineNo | Number (Integer) |  | ✔ |  |  |  | رقم السطر في القيد |
| 4 | AssetID | Number (Long) |  | ✔ |  |  | `FixedAssets.AssetID` | الأصل |
| 5 | Amount | Currency |  | ✔ | `0` | `>0` |  | الإهلاك |
| 6 | DepCenter | Number (Long) |  |  |  |  |  | مركز التكلفة وقت الإهلاك – 0 = بلا مركز؛ فارغ (قيود قديمة) = مركز الأصل الحالي. يبقى الإهلاك على مركزه بعد نقل الأصل |

- المفتاح الأساسي: `DepreciationID`
- فهرس فريد: `RunID, AssetID`
- فهرس عادي: `AssetID`

## AssetRevaluations

**إعادة تقييم الأصول الثابتة** – القيمة الجديدة للأصل في تاريخ، وعمره الباقي. الزيادة تلغي خسائر انخفاض سابقة للأصل (5660) ثم تذهب لفائض إعادة التقييم (3500)، والنقص يخصم من فائض الأصل ثم يكون خسارة (5660). الإهلاك بعدها من القيمة الجديدة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RevaluationID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | RevalNumber | Short Text | 20 | ✔ |  |  |  | رقم إعادة التقييم |
| 3 | AssetID | Number (Long) |  | ✔ |  |  | `FixedAssets.AssetID` | الأصل |
| 4 | RevalDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ إعادة التقييم |
| 5 | BookValueBefore | Currency |  | ✔ | `0` | `>=0` |  | القيمة الدفترية قبلها |
| 6 | NewValue | Currency |  | ✔ | `0` | `>=0` |  | القيمة الجديدة |
| 7 | ValueChange | Currency |  | ✔ | `0` |  |  | الفرق (+ زيادة / - نقص) |
| 8 | SurplusPart | Currency |  | ✔ | `0` |  |  | التغير في فائض إعادة التقييم 3500 |
| 9 | LossPart | Currency |  | ✔ | `0` |  |  | خسارة الانخفاض 5660 (سالب = إلغاء خسارة سابقة) |
| 10 | MonthsLeft | Number (Integer) |  | ✔ |  | `>0` |  | العمر الباقي (شهر، من شهر إعادة التقييم) |
| 11 | RevalCenter | Number (Long) |  |  |  |  |  | مركز التكلفة وقتها – 0 = بلا مركز |
| 12 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 13 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 14 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `RevaluationID`
- فهرس فريد: `RevalNumber`
- فهرس عادي: `AssetID`

## AssetTransfers

**نقل الأصول الثابتة بين مراكز التكلفة** – نقل الأصل من فرع أو مركز تكلفة إلى آخر: قيمته ومجمع إهلاكه ينتقلان بقيد، وإهلاكه بعد النقل على المركز الجديد.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **TransferID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | TransferNumber | Short Text | 20 | ✔ |  |  |  | رقم النقل |
| 3 | AssetID | Number (Long) |  | ✔ |  |  | `FixedAssets.AssetID` | الأصل |
| 4 | TransferDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ النقل |
| 5 | FromCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | من مركز التكلفة |
| 6 | ToCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | إلى مركز التكلفة |
| 7 | AssetValue | Currency |  | ✔ | `0` | `>=0` |  | قيمة الأصل (التكلفة وإعادة التقييم) |
| 8 | AccumDep | Currency |  | ✔ | `0` | `>=0` |  | مجمع الإهلاك يوم النقل |
| 9 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 10 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 11 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `TransferID`
- فهرس فريد: `TransferNumber`
- فهرس عادي: `AssetID`

## CostCenters

**مراكز التكلفة والفروع** – الفروع أو الأقسام (التجزئة، المطعم، المقهى...). تُوزَّع عليها الإيرادات والمصروفات في القيود، ومنها قائمة دخل لكل مركز.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CostCenterID** 🔑 | AutoNumber |  |  |  |  |  | رقم المركز |
| 2 | CenterCode | Short Text | 10 | ✔ |  |  |  | رمز المركز |
| 3 | CenterName | Short Text | 100 | ✔ |  |  |  | اسم المركز |
| 4 | CenterNameEn | Short Text | 100 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 5 | IsDefault | Yes/No |  |  | `False` |  |  | المركز الافتراضي |
| 6 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 7 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 8 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `CostCenterID`
- فهرس فريد: `CenterCode`
- فهرس فريد: `CenterName`

## SalesReps

**المندوبين** – مندوبو المبيعات: العملاء المسندون لكل مندوب، ومبيعاته وتحصيلاته وهدفه الشهري وعمولته.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SalesRepID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | RepCode | Short Text | 20 | ✔ |  |  |  | كود المندوب |
| 3 | RepName | Short Text | 100 | ✔ |  |  |  | اسم المندوب |
| 4 | RepNameEn | Short Text | 100 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 5 | Mobile | Short Text | 20 |  |  |  |  | الجوال |
| 6 | EmployeeID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | مستخدم البرنامج – مبيعات هذا المستخدم لعميل بلا مندوب تُنسب لهذا المندوب |
| 7 | Region | Short Text | 50 |  |  |  |  | المنطقة / خط السير |
| 8 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة – مركز قيد عمولته |
| 9 | CommissionRate | Currency (نسبة) |  | ✔ | `0` | `>=0 And <1` |  | نسبة العمولة |
| 10 | CommissionBase | Short Text | 10 | ✔ | `"SALES"` | `In ("SALES","COLLECTION")` |  | أساس العمولة |
| 11 | CreditLimit | Currency |  | ✔ | `0` | `>=0` |  | حد ائتمان عملاء المندوب – مجموع أرصدة عملائه؛ 0 = بلا حد (docs/64) |
| 12 | MaxDiscountPercent | Currency (نسبة) |  | ✔ | `0` | `>=0 And <=1` |  | أقصى خصم للمندوب |
| 13 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 14 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 15 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `SalesRepID`
- فهرس فريد: `RepCode`
- فهرس فريد: `RepName`

## SalesRepTargets

**أهداف المندوبين** – الهدف الشهري لمبيعات كل مندوب (صافي المبيعات بدون الضريبة).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **TargetID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | SalesRepID | Number (Long) |  | ✔ |  |  | `SalesReps.SalesRepID` | المندوب |
| 3 | TargetYear | Number (Integer) |  | ✔ |  | `Between 2000 And 2100` |  | السنة |
| 4 | TargetMonth | Number (Byte) |  | ✔ | `1` | `Between 1 And 12` |  | الشهر |
| 5 | TargetAmount | Currency |  | ✔ | `0` | `>=0` |  | الهدف |

- المفتاح الأساسي: `TargetID`
- فهرس فريد: `SalesRepID, TargetYear, TargetMonth`

## CommissionRuns

**مسيرات العمولات** – عمولات المندوبين لشهر: مسودة تُعدَّل، ثم يُرحَّل قيدها (مصروف العمولات 5530 على عمولات مستحقة 2330)، وتُصرف بسند صرف نقدية من بند «صرف عمولة مندوب».

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CommissionRunID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | RunNumber | Short Text | 20 | ✔ |  |  |  | رقم المسير |
| 3 | RunMonth | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | الشهر (آخر يوم) |
| 4 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","POSTED")` |  | الحالة |
| 5 | TotalAmount | Currency |  | ✔ | `0` | `>=0` |  | إجمالي العمولات |
| 6 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 7 | PostedAt | Date/Time |  |  |  |  |  | تاريخ الترحيل |
| 8 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 9 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `CommissionRunID`
- فهرس فريد: `RunNumber`
- فهرس فريد: `RunMonth`

## CommissionLines

**أسطر مسير العمولات** – عمولة كل مندوب في الشهر: صافي مبيعاته وتحصيلاته، والأساس والنسبة، والتعديل اليدوي.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CommissionLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | CommissionRunID | Number (Long) |  | ✔ |  |  | `CommissionRuns.CommissionRunID` | المسير |
| 3 | SalesRepID | Number (Long) |  | ✔ |  |  | `SalesReps.SalesRepID` | المندوب |
| 4 | RepName | Short Text | 100 |  |  |  |  | اسم المندوب |
| 5 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة |
| 6 | NetSales | Currency |  | ✔ | `0` |  |  | صافي المبيعات |
| 7 | Collections | Currency |  | ✔ | `0` |  |  | التحصيل |
| 8 | CommissionBase | Short Text | 10 | ✔ | `"SALES"` |  |  | الأساس |
| 9 | BaseAmount | Currency |  | ✔ | `0` |  |  | مبلغ الأساس |
| 10 | CommissionRate | Currency (نسبة) |  | ✔ | `0` | `>=0 And <1` |  | النسبة |
| 11 | Adjustment | Currency |  | ✔ | `0` |  |  | تعديل (+/-) |
| 12 | Commission | Currency |  | ✔ | `0` | `>=0` |  | العمولة – الأساس × النسبة + التعديل، ولا تقل عن صفر |
| 13 | Notes | Short Text | 150 |  |  |  |  | ملاحظات |

- المفتاح الأساسي: `CommissionLineID`
- فهرس فريد: `CommissionRunID, SalesRepID`

## Budgets

**الموازنات التقديرية** – موازنة كل سنة: مبلغ شهري لكل حساب إيرادات أو مصروفات، ويمكن لكل مركز تكلفة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **BudgetID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | BudgetYear | Number (Integer) |  | ✔ |  |  |  | السنة |
| 3 | BudgetName | Short Text | 100 | ✔ |  |  |  | اسم الموازنة |
| 4 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 5 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | أعدّها |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `BudgetID`
- فهرس فريد: `BudgetYear`

## BudgetLines

**أسطر الموازنة** – حساب (ومركز تكلفة اختياري) ومبلغه في كل شهر. بلا مركز = الحساب في كل المراكز.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **BudgetLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | BudgetID | Number (Long) |  | ✔ |  |  | `Budgets.BudgetID` | الموازنة |
| 3 | AccountCode | Number (Long) |  | ✔ |  |  | `Accounts.AccountCode` | الحساب |
| 4 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة – فارغ = كل المراكز |
| 5 | M1 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 1 |
| 6 | M2 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 2 |
| 7 | M3 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 3 |
| 8 | M4 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 4 |
| 9 | M5 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 5 |
| 10 | M6 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 6 |
| 11 | M7 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 7 |
| 12 | M8 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 8 |
| 13 | M9 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 9 |
| 14 | M10 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 10 |
| 15 | M11 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 11 |
| 16 | M12 | Currency |  | ✔ | `0` | `>=0` |  | الشهر 12 |
| 17 | Notes | Short Text | 150 |  |  |  |  | ملاحظات |

- المفتاح الأساسي: `BudgetLineID`
- فهرس عادي: `BudgetID`
- فهرس عادي: `AccountCode`

## PayrollRuns

**مسيرات الرواتب** – مسير كل شهر: مسودة تُعدَّل، ثم يُرحَّل قيده في آخر يوم من الشهر، ثم يُسجَّل صرفه من بنك أو صندوق.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PayrollRunID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | RunNumber | Short Text | 20 | ✔ |  |  |  | رقم المسير |
| 3 | PayMonth | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | الشهر (آخر يوم فيه) |
| 4 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","POSTED")` |  | الحالة |
| 5 | PaidDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ الصرف |
| 6 | PaidFrom | Short Text | 10 |  |  | `Is Null Or In ("BANK","CASHBOX")` |  | الصرف من |
| 7 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | البنك |
| 8 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | الصندوق |
| 9 | PaidAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ المصروف |
| 10 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 11 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | أعدّه |
| 12 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `PayrollRunID`
- فهرس فريد: `RunNumber`
- فهرس فريد: `PayMonth`

## PayrollLines

**أسطر مسير الرواتب** – سطر كل موظف: الراتب والبدلات والإضافي والخصومات والتأمينات وصافي الراتب.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PayrollLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | PayrollRunID | Number (Long) |  | ✔ |  |  | `PayrollRuns.PayrollRunID` | المسير |
| 3 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 4 | EmployeeName | Short Text | 100 |  |  |  |  | اسم الموظف |
| 5 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة – مركز الموظف يوم إنشاء المسير |
| 6 | IsSaudi | Yes/No |  |  | `False` |  |  | مواطن |
| 7 | Basic | Currency |  | ✔ | `0` | `>=0` |  | الأساسي |
| 8 | Housing | Currency |  | ✔ | `0` | `>=0` |  | بدل السكن |
| 9 | OtherAllow | Currency |  | ✔ | `0` | `>=0` |  | بدلات أخرى (النقل وغيره) |
| 10 | Overtime | Currency |  | ✔ | `0` | `>=0` |  | العمل الإضافي |
| 11 | Additions | Currency |  | ✔ | `0` | `>=0` |  | مكافآت وإضافات |
| 12 | AbsenceDeduction | Currency |  | ✔ | `0` | `>=0` |  | خصم الغياب |
| 13 | AdvanceDeduction | Currency |  | ✔ | `0` | `>=0` |  | خصم السلفة |
| 14 | OtherDeduction | Currency |  | ✔ | `0` | `>=0` |  | خصومات أخرى (جزاءات) |
| 15 | InsuredWage | Currency |  | ✔ | `0` | `>=0` |  | أجر الاشتراك المسجَّل للموظف – 0 = من الراتب؛ docs/116 |
| 16 | GosiWage | Currency |  | ✔ | `0` | `>=0` |  | الأجر الخاضع للتأمينات |
| 17 | GosiEmployee | Currency |  | ✔ | `0` | `>=0` |  | التأمينات - حصة الموظف |
| 18 | GosiEmployer | Currency |  | ✔ | `0` | `>=0` |  | التأمينات - حصة المنشأة |
| 19 | SalaryTaxExempt | Yes/No |  |  | `False` |  |  | معفى من ضريبة كسب العمل |
| 20 | SalaryTax | Currency |  | ✔ | `0` | `>=0` |  | ضريبة كسب العمل – مصر فقط (docs/117) |
| 21 | NetPay | Currency |  | ✔ | `0` |  |  | صافي الراتب – قد يكون سالبًا في المسودة؛ الترحيل يرفضه (الخصومات أكبر من الراتب) |
| 22 | Notes | Short Text | 150 |  |  |  |  | ملاحظات |

- المفتاح الأساسي: `PayrollLineID`
- فهرس فريد: `PayrollRunID, EmployeeID`

## SalaryTaxBrackets

**شرائح ضريبة كسب العمل** – شرائح الضريبة على المرتبات في مصر (docs/117، القانون 7 لسنة 2024): الدخل السنوي بعد التأمينات والإعفاء الشخصي يُقسَّم على الشرائح بالترتيب. «يُلغى ما قبلها فوق» = إذا زاد الدخل على هذا المبلغ حُسبت الضريبة من أول جنيه بنسبة هذه الشريحة حتى حدها الأعلى، ثم ما فوقه بالشرائح التالية.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **BracketID** 🔑 | AutoNumber |  |  |  |  |  | رقم الشريحة |
| 2 | UpTo | Currency |  | ✔ | `0` | `>=0` |  | حتى دخل سنوي – 0 = بلا حد أعلى (الشريحة الأخيرة) |
| 3 | TaxRate | Currency (نسبة) |  | ✔ | `0` | `>=0 And <1` |  | نسبة الضريبة |
| 4 | FlatAbove | Currency |  | ✔ | `0` | `>=0` |  | يُلغى ما قبلها إذا زاد الدخل على – 0 = لا يُلغى |
| 5 | Notes | Short Text | 100 |  |  |  |  | ملاحظات |

- المفتاح الأساسي: `BracketID`
- فهرس فريد: `UpTo`
- بيانات أساسية: 7 سجل

## BankReconciliations

**التسويات البنكية** – مطابقة كشف البنك في تاريخ مع الدفاتر: رصيد الكشف، والرصيد في الدفاتر، والحركات غير الظاهرة في الكشف.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ReconciliationID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ReconNumber | Short Text | 20 | ✔ |  |  |  | رقم التسوية |
| 3 | BankID | Number (Long) |  | ✔ |  |  | `Banks.BankID` | البنك |
| 4 | StatementDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ كشف البنك |
| 5 | StatementBalance | Currency |  | ✔ | `0` |  |  | رصيد كشف البنك |
| 6 | BookBalance | Currency |  | ✔ | `0` |  |  | الرصيد في الدفاتر في التاريخ |
| 7 | Outstanding | Currency |  | ✔ | `0` |  |  | حركات لم تظهر في الكشف (صافي) |
| 8 | Difference | Currency |  | ✔ | `0` |  |  | الفرق |
| 9 | Status | Short Text | 10 | ✔ | `"OPEN"` | `In ("OPEN","DONE")` |  | الحالة |
| 10 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 11 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 12 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `ReconciliationID`
- فهرس فريد: `ReconNumber`
- فهرس عادي: `BankID`

## BankClearings

**حركات الدفاتر المطابقة لكشف البنك** – كل عملية قيدها على حساب البنك ظهرت في كشف البنك: نوع العملية ورقمها ومبلغها يوم المطابقة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ClearingID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ReconciliationID | Number (Long) |  | ✔ |  |  | `BankReconciliations.ReconciliationID` | التسوية |
| 3 | BankID | Number (Long) |  | ✔ |  |  | `Banks.BankID` | البنك |
| 4 | SourceType | Short Text | 20 | ✔ |  |  |  | نوع العملية |
| 5 | SourceID | Number (Long) |  | ✔ |  |  |  | رقم العملية |
| 6 | ClearedAmount | Currency |  | ✔ | `0` |  |  | المبلغ يوم المطابقة (مدين موجب) |
| 7 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `ClearingID`
- فهرس فريد: `BankID, SourceType, SourceID`

## CustomerAllocations

**ربط سندات القبض بالفواتير** – كم من سند القبض سدّد كل فاتورة آجلة. ما لا يُربط بفاتورة يسدد أقدم الفواتير استحقاقًا.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **AllocationID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | PaymentID | Number (Long) |  | ✔ |  |  | `CustomerPayments.PaymentID` | سند القبض |
| 3 | SalesInvoiceID | Number (Long) |  | ✔ |  |  | `SalesInvoices.SalesInvoiceID` | الفاتورة |
| 4 | Amount | Currency |  | ✔ | `0` | `>0` |  | المبلغ |
| 5 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `AllocationID`
- فهرس فريد: `PaymentID, SalesInvoiceID`
- فهرس عادي: `SalesInvoiceID`

## InstallmentPlans

**جداول أقساط فواتير البيع** – البيع بالتقسيط (docs/115): جدول أقساط لفاتورة بيع آجلة يقسم المتبقي منها (RemainingAmount) على أقساط شهرية. يُحصَّل القسط بسند قبض مربوط بالفاتورة (CustomerAllocations)، فالمسدَّد من الجدول = ما رُبط بالفاتورة ومرتجعاتها، يسدد الأقساط بترتيبها. لا قيد جديد: القيد قيد الفاتورة وسند القبض.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PlanID** 🔑 | AutoNumber |  |  |  |  |  | رقم الجدول |
| 2 | SalesInvoiceID | Number (Long) |  | ✔ |  |  | `SalesInvoices.SalesInvoiceID` | الفاتورة |
| 3 | CustomerID | Number (Long) |  | ✔ |  |  | `Customers.CustomerID` | العميل |
| 4 | PlanDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ الجدول |
| 5 | FinancedAmount | Currency |  | ✔ | `0` | `>0` |  | مبلغ التقسيط – المتبقي الآجل من الفاتورة عند إنشاء الجدول |
| 6 | InstallmentCount | Number (Integer) |  | ✔ | `1` | `Between 1 And 120` |  | عدد الأقساط |
| 7 | FirstDueDate | Date/Time (تاريخ) |  | ✔ |  |  |  | تاريخ أول قسط |
| 8 | IntervalMonths | Number (Byte) |  | ✔ | `1` | `Between 1 And 12` |  | الفترة بين الأقساط (شهور) |
| 9 | OldDueDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ الاستحقاق قبل الجدول |
| 10 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 11 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 12 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `PlanID`
- فهرس فريد: `SalesInvoiceID`
- فهرس عادي: `CustomerID`

## InstallmentLines

**أقساط الجداول** – قسط من جدول أقساط: رقمه وتاريخ استحقاقه ومبلغه. المسدَّد منه والمتأخر يُحسبان (qryInstallmentStatus).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **InstallmentLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | PlanID | Number (Long) |  | ✔ |  |  | `InstallmentPlans.PlanID` | الجدول |
| 3 | InstallmentNo | Number (Integer) |  | ✔ |  | `>=1` |  | رقم القسط |
| 4 | DueDate | Date/Time (تاريخ) |  | ✔ |  |  |  | تاريخ الاستحقاق |
| 5 | Amount | Currency |  | ✔ | `0` | `>0` |  | مبلغ القسط |

- المفتاح الأساسي: `InstallmentLineID`
- فهرس فريد: `PlanID, InstallmentNo`
- فهرس عادي: `DueDate`

## LoyaltyMoves

**حركات نقاط الولاء** – نقاط الولاء (docs/118): EARN = نقاط فاتورة بيع لعميل مسجَّل (سطر لكل فاتورة، يُحدَّث بمرتجعاتها: Int(صافي الفاتورة / مبلغ النقطة))، REDEEM = استبدال نقاط بكوبون خصم لمرة واحدة، ADJUST = تعديل يدوي. رصيد العميل = مجموع النقاط.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **MoveID** 🔑 | AutoNumber |  |  |  |  |  | رقم الحركة |
| 2 | CustomerID | Number (Long) |  | ✔ |  |  | `Customers.CustomerID` | العميل |
| 3 | MoveDate | Date/Time |  | ✔ | `Now()` |  |  | التاريخ |
| 4 | MoveType | Short Text | 10 | ✔ | `"EARN"` | `In ("EARN","REDEEM","ADJUST")` |  | نوع الحركة |
| 5 | SalesInvoiceID | Number (Long) |  |  |  |  | `SalesInvoices.SalesInvoiceID` | الفاتورة – الكسب فقط |
| 6 | Points | Number (Long) |  | ✔ | `0` |  |  | النقاط – موجبة للكسب، سالبة للاستبدال |
| 7 | EarnAmount | Currency |  | ✔ | `0` | `>=0` |  | مبلغ النقطة – الكسب: مبلغ النقطة يوم حُسبت الفاتورة |
| 8 | PointValue | Currency |  | ✔ | `0` | `>=0` |  | قيمة النقطة – عند الاستبدال |
| 9 | CouponID | Number (Long) |  |  |  |  | `Coupons.CouponID` | الكوبون – كوبون الاستبدال |
| 10 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 11 | EmployeeID | Number (Long) |  |  |  |  |  | الموظف – بدون علاقة |
| 12 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `MoveID`
- فهرس فريد (يتجاهل الفارغ): `SalesInvoiceID`
- فهرس عادي: `CustomerID`
- فهرس فريد (يتجاهل الفارغ): `CouponID`

## ProductSerials

**الأرقام التسلسلية** – رقم تسلسلي لكل قطعة من صنف يُتتبع بالرقم التسلسلي (docs/119): يُسجَّل عند الاستلام (مع فاتورة الشراء)، ويُربط بفاتورة البيع فيصير مباعًا للعميل ويبدأ ضمانه من تاريخ الفاتورة بمدة ضمان الصنف؛ المرتجع يعيده للمخزون.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SerialID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 3 | SerialNo | Short Text | 50 | ✔ |  |  |  | الرقم التسلسلي |
| 4 | Status | Short Text | 10 | ✔ | `"IN_STOCK"` | `In ("IN_STOCK","SOLD")` |  | الحالة |
| 5 | PurchaseInvoiceID | Number (Long) |  |  |  |  | `PurchaseInvoices.PurchaseInvoiceID` | فاتورة الشراء |
| 6 | ReceivedDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الاستلام |
| 7 | SalesInvoiceID | Number (Long) |  |  |  |  | `SalesInvoices.SalesInvoiceID` | فاتورة البيع |
| 8 | SoldDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ البيع |
| 9 | CustomerID | Number (Long) |  |  |  |  | `Customers.CustomerID` | العميل |
| 10 | WarrantyUntil | Date/Time (تاريخ) |  |  |  |  |  | الضمان حتى |
| 11 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 12 | EmployeeID | Number (Long) |  |  |  |  |  | الموظف – بدون علاقة |
| 13 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `SerialID`
- فهرس فريد: `ProductID, SerialNo`
- فهرس عادي: `SerialNo`
- فهرس عادي: `SalesInvoiceID`

## ProductBatches

**التشغيلات** – تشغيلة صنف يُتتبع بالتشغيلة وتاريخ الانتهاء في مخزن (docs/121): رقمها وتاريخ انتهائها وتاريخ استلامها (تاريخ فاتورة الشراء إن اختيرت). رصيدها مجموع حركاتها في BatchMoves؛ البيع يأخذ من الأقرب انتهاءً (FEFO).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **BatchID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 3 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |
| 4 | BatchNo | Short Text | 30 | ✔ |  |  |  | رقم التشغيلة |
| 5 | ExpiryDate | Date/Time (تاريخ) |  | ✔ |  |  |  | تاريخ الانتهاء |
| 6 | ProductionDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ الإنتاج |
| 7 | ReceivedDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ الاستلام |
| 8 | PurchaseInvoiceID | Number (Long) |  |  |  |  | `PurchaseInvoices.PurchaseInvoiceID` | فاتورة الشراء |
| 9 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 10 | EmployeeID | Number (Long) |  |  |  |  |  | الموظف – بدون علاقة |
| 11 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `BatchID`
- فهرس فريد: `ProductID, WarehouseID, BatchNo`
- فهرس عادي: `ExpiryDate`

## BatchMoves

**حركات التشغيلات** – حركة كمية على تشغيلة (docs/121): RECEIVE استلام (+)، SALE بيع بالأقرب انتهاءً (-، سطر فاتورة البيع)، RETURN مرتجع بيع (+، يعود لتشغيلة البيع)، WRITE_OFF إتلاف (-، سند الصرف لجهة الهالك)، ADJUST تسوية بسبب (±)، TRANSFER نقل لمخزن آخر (- ثم +). حركات البيع والمرتجع تكتبها SyncBatches بعد المستند، لا ترحيل البيع.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **MoveID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | BatchID | Number (Long) |  | ✔ |  |  | `ProductBatches.BatchID` | التشغيلة |
| 3 | MoveType | Short Text | 10 | ✔ |  | `In ("RECEIVE","SALE","RETURN","WRITE_OFF","ADJUST","TRANSFER")` |  | نوع الحركة |
| 4 | MoveDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الحركة |
| 5 | Quantity | Currency (كمية) |  | ✔ |  | `<>0` |  | الكمية (+ داخل، - خارج) |
| 6 | SalesDetailID | Number (Long) |  |  |  |  |  | سطر فاتورة البيع – بدون علاقة |
| 7 | ReturnDetailID | Number (Long) |  |  |  |  |  | سطر مرتجع البيع – بدون علاقة |
| 8 | StockDocumentID | Number (Long) |  |  |  |  |  | سند الإتلاف – بدون علاقة |
| 9 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 10 | EmployeeID | Number (Long) |  |  |  |  |  | الموظف – بدون علاقة |
| 11 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `MoveID`
- فهرس عادي: `SalesDetailID`
- فهرس عادي: `ReturnDetailID`

## LandedCosts

**تكاليف الاستيراد** – فاتورة مورد خدمة (الشحن أو الجمارك أو التخليص) على فاتورة شراء (docs/122): مسودة تُضاف إليها التكاليف، ثم «ترحيل» يوزّعها على أصناف الفاتورة بالقيمة أو بالكمية، فيرفع متوسط تكلفة ما بقي منها في المخزون ويحمّل نصيب ما بيع على تكلفة المبيعات، ويضيف الإجمالي لرصيد مورد الخدمة. القيد LANDED_COST.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **LandedCostID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | CostNumber | Short Text | 20 | ✔ |  |  |  | رقم المستند |
| 3 | CostDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ المستند (الترحيل) |
| 4 | PurchaseInvoiceID | Number (Long) |  | ✔ |  |  | `PurchaseInvoices.PurchaseInvoiceID` | فاتورة الشراء |
| 5 | SupplierID | Number (Long) |  | ✔ |  |  | `Suppliers.SupplierID` | مورد الخدمة – الشاحن أو المخلّص أو الجمارك: يُضاف الإجمالي لرصيده |
| 6 | SupplierInvoiceNo | Short Text | 30 |  |  |  |  | رقم فاتورة مورد الخدمة |
| 7 | Method | Short Text | 10 | ✔ | `"VALUE"` | `In ("VALUE","QTY")` |  | طريقة التوزيع |
| 8 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","POSTED")` |  | الحالة |
| 9 | ChargesAmount | Currency |  | ✔ | `0` | `>=0` |  | التكاليف الموزَّعة – مجموع التكاليف بعملة البرنامج |
| 10 | Tax | Currency |  | ✔ | `0` | `>=0` |  | ضريبة المدخلات – ضريبة القيمة المضافة على الخدمة أو الاستيراد؛ لا تدخل في التكلفة |
| 11 | TotalAmount | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي المستحق للمورد – التكاليف + الضريبة |
| 12 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 13 | EmployeeID | Number (Long) |  |  |  |  |  | الموظف – بدون علاقة |
| 14 | PostedAt | Date/Time |  |  |  |  |  | تاريخ الترحيل |
| 15 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 16 | CurrencyCode | Short Text | 3 |  | `"SAR"` |  | `Currencies.CurrencyCode` | العملة – فارغ = عملة البرنامج (Settings.CurrencyCode) |
| 17 | ExchangeRate | Currency (نسبة) |  | ✔ | `1` | `>0` |  | معامل التحويل – قيمة وحدة واحدة من العملة بعملة البرنامج |
| 18 | ForeignAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ بالعملة – الإجمالي بعملة المستند (0 للمستندات القديمة) |

- المفتاح الأساسي: `LandedCostID`
- فهرس فريد: `CostNumber`
- فهرس عادي: `PurchaseInvoiceID`
- فهرس عادي: `CostDate`
- قاعدة تحقق على مستوى الجدول: `[TotalAmount]=[ChargesAmount]+[Tax]` – الإجمالي = التكاليف + الضريبة

## LandedCostCharges

**بنود تكاليف الاستيراد** – بند تكلفة في مستند تكاليف الاستيراد (docs/122): شحن أو جمارك أو تخليص أو تأمين أو غيرها، بعملة المستند وبعملة البرنامج.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ChargeID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | LandedCostID | Number (Long) |  | ✔ |  |  | `LandedCosts.LandedCostID` | المستند |
| 3 | ChargeType | Short Text | 10 | ✔ |  | `In ("FREIGHT","CUSTOMS","CLEARANCE","INSURANCE","OTHER")` |  | نوع التكلفة |
| 4 | Description | Short Text | 100 |  |  |  |  | البيان |
| 5 | ForeignAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ بعملة المستند |
| 6 | Amount | Currency |  | ✔ | `0` | `>0` |  | المبلغ |

- المفتاح الأساسي: `ChargeID`
- فهرس عادي: `LandedCostID`

## LandedCostLines

**توزيع تكاليف الاستيراد** – نصيب كل سطر من أسطر فاتورة الشراء (أصناف تتابع المخزون) من التكاليف (docs/122): يُحسب في المسودة للعرض ويُثبت عند الترحيل مع الرصيد يومها ومتوسط التكلفة قبله وبعده؛ نصيب الرصيد يدخل المخزون ونصيب ما بيع يدخل تكلفة المبيعات.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **LineID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | LandedCostID | Number (Long) |  | ✔ |  |  | `LandedCosts.LandedCostID` | المستند |
| 3 | LineNumber | Number (Integer) |  | ✔ |  |  |  | رقم السطر |
| 4 | PurchaseDetailID | Number (Long) |  |  |  |  |  | سطر فاتورة الشراء – بدون علاقة |
| 5 | ProductID | Number (Long) |  | ✔ |  |  |  | الصنف – بدون علاقة: حد الفهارس في جدول الأصناف |
| 6 | Pieces | Currency (كمية) |  | ✔ | `0` |  |  | القطع المشتراة |
| 7 | LineValue | Currency |  | ✔ | `0` | `>=0` |  | قيمة السطر |
| 8 | Allocated | Currency |  | ✔ | `0` | `>=0` |  | نصيب السطر |
| 9 | OnHandQty | Currency (كمية) |  | ✔ | `0` |  |  | الرصيد يوم الترحيل |
| 10 | StockPart | Currency |  | ✔ | `0` | `>=0` |  | نصيب المخزون |
| 11 | CostPart | Currency |  | ✔ | `0` |  |  | نصيب تكلفة المبيعات |
| 12 | AvgBefore | Currency |  | ✔ | `0` | `>=0` |  | متوسط التكلفة قبل |
| 13 | AvgAfter | Currency |  | ✔ | `0` | `>=0` |  | متوسط التكلفة بعد |

- المفتاح الأساسي: `LineID`
- فهرس عادي: `LandedCostID`

## ProductComponents

**مكونات الأصناف** – قائمة مكونات الصنف المجمَّع أو المصنَّع (docs/123): كل مكوّن وكميته لقطعة واحدة من الصنف بالوحدة الصغرى. أمر التجميع يصرف المكونات بهذه الكميات ويستلم الصنف بمجموع تكلفتها.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ComponentLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ProductID | Number (Long) |  | ✔ |  |  |  | الصنف المجمَّع – بدون علاقة: حد الفهارس في جدول الأصناف |
| 3 | ComponentID | Number (Long) |  | ✔ |  |  |  | المكوّن – صنف يتابع المخزون؛ بدون علاقة: حد الفهارس في جدول الأصناف |
| 4 | Quantity | Currency (كمية) |  | ✔ | `0` | `>0` |  | الكمية لقطعة واحدة – بالوحدة الصغرى للمكوّن، وتقبل الكسور (كيلو، متر) |
| 5 | Notes | Short Text | 100 |  |  |  |  | ملاحظات |

- المفتاح الأساسي: `ComponentLineID`
- فهرس فريد: `ProductID, ComponentID`

## AssemblyOrders

**أوامر التجميع** – أمر تجميع أو تصنيع بسيط (docs/123): مسودة لصنف وكمية ومخزن، أسطرها من قائمة مكوناته؛ «الترحيل» يصرف المكونات من المخزن بمتوسط تكلفتها ويستلم الصنف فيه بمجموعها، فتبقى قيمة المخزن كما هي ولا قيد له.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **AssemblyID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | AssemblyNumber | Short Text | 20 | ✔ |  |  |  | رقم الأمر |
| 3 | AssemblyDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الأمر (الترحيل) |
| 4 | ProductID | Number (Long) |  | ✔ |  |  |  | الصنف المجمَّع – بدون علاقة: حد الفهارس في جدول الأصناف (حركاته تحميه من الحذف) |
| 5 | Quantity | Currency (كمية) |  | ✔ | `0` | `>0` |  | الكمية المجمَّعة |
| 6 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |
| 7 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","POSTED")` |  | الحالة |
| 8 | ComponentsCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة المكونات – مجموع تكلفة المكونات المصروفة يوم الترحيل |
| 9 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة القطعة – تكلفة المكونات / الكمية (4 منازل): تكلفة استلام الصنف |
| 10 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 11 | EmployeeID | Number (Long) |  |  |  |  |  | الموظف – بدون علاقة |
| 12 | PostedAt | Date/Time |  |  |  |  |  | تاريخ الترحيل |
| 13 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `AssemblyID`
- فهرس فريد: `AssemblyNumber`
- فهرس عادي: `ProductID`
- فهرس عادي: `AssemblyDate`

## AssemblyLines

**مكونات أمر التجميع** – المكونات التي يصرفها أمر التجميع (docs/123): تُبنى من قائمة مكونات الصنف ما دام الأمر مسودة، وتُثبت عند الترحيل بمتوسط تكلفة كل مكوّن يومها.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **LineID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | AssemblyID | Number (Long) |  | ✔ |  |  | `AssemblyOrders.AssemblyID` | الأمر |
| 3 | LineNumber | Number (Integer) |  | ✔ |  |  |  | رقم السطر |
| 4 | ComponentID | Number (Long) |  | ✔ |  |  |  | المكوّن – بدون علاقة: حد الفهارس في جدول الأصناف |
| 5 | QtyPer | Currency (كمية) |  | ✔ | `0` |  |  | الكمية لقطعة واحدة |
| 6 | Quantity | Currency (كمية) |  | ✔ | `0` |  |  | الكمية المصروفة |
| 7 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | متوسط التكلفة يوم الترحيل |
| 8 | LineCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة السطر |

- المفتاح الأساسي: `LineID`
- فهرس عادي: `AssemblyID`

## EmployeeDocuments

**وثائق الموظفين** – هوية الموظف أو إقامته أو جوازه أو رخصه (docs/124): الرقم وتاريخ الإصدار والانتهاء، وينبّه البرنامج قبل انتهائها بأيام التنبيه في الإعدادات.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **DocumentID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | EmployeeID | Number (Long) |  | ✔ |  |  |  | الموظف – بدون علاقة: يُبقي فهارس جدول الموظفين (28 من 32) للوحدات التالية |
| 3 | DocType | Short Text | 15 | ✔ |  | `In ("IQAMA","NATIONAL_ID","PASSPORT","WORK_PERMIT","HEALTH_CARD","DRIVING","OTHER")` |  | نوع الوثيقة |
| 4 | DocNumber | Short Text | 30 | ✔ |  |  |  | رقم الوثيقة |
| 5 | IssueDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ الإصدار |
| 6 | ExpiryDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ الانتهاء – فارغ = لا تنتهي |
| 7 | IssuePlace | Short Text | 50 |  |  |  |  | جهة الإصدار |
| 8 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 9 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `DocumentID`
- فهرس فريد: `EmployeeID, DocType, DocNumber`
- فهرس عادي: `ExpiryDate`

## EmployeeContracts

**عقود الموظفين** – عقد عمل الموظف (docs/124): محدد المدة أو غير محدد، بدايته ونهايته وفترة التجربة والمسمى والراتب والبدلات. المسودة تُفعَّل فيصبح العقد ساريًا، ويُنقل راتبه وبدلاته إلى بيانات الموظف (مسير الرواتب)، وينتهي العقد الساري قبله (تجديد)؛ ثم يُنهى العقد بتاريخ وسبب.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ContractID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ContractNumber | Short Text | 20 | ✔ |  |  |  | رقم العقد |
| 3 | EmployeeID | Number (Long) |  | ✔ |  |  |  | الموظف – بدون علاقة: يُبقي فهارس جدول الموظفين (28 من 32) للوحدات التالية |
| 4 | ContractType | Short Text | 10 | ✔ | `"FIXED"` | `In ("FIXED","OPEN")` |  | نوع العقد |
| 5 | StartDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | بداية العقد |
| 6 | EndDate | Date/Time (تاريخ) |  |  |  |  |  | نهاية العقد – لازمة للعقد محدد المدة |
| 7 | ProbationDays | Number (Integer) |  | ✔ | `90` | `>=0 And <=365` |  | فترة التجربة (أيام) |
| 8 | JobTitle | Short Text | 50 |  |  |  |  | المسمى الوظيفي |
| 9 | BasicSalary | Currency |  | ✔ | `0` | `>=0` |  | الراتب الأساسي |
| 10 | HousingAllowance | Currency |  | ✔ | `0` | `>=0` |  | بدل السكن |
| 11 | TransportAllowance | Currency |  | ✔ | `0` | `>=0` |  | بدل النقل |
| 12 | OtherAllowance | Currency |  | ✔ | `0` | `>=0` |  | بدلات أخرى |
| 13 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","ACTIVE","ENDED")` |  | الحالة |
| 14 | ActivatedAt | Date/Time |  |  |  |  |  | تاريخ التفعيل |
| 15 | EndedOn | Date/Time (تاريخ) |  |  |  |  |  | تاريخ إنهاء العقد |
| 16 | EndReason | Short Text | 100 |  |  |  |  | سبب الإنهاء |
| 17 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 18 | RecordedBy | Number (Long) |  |  |  |  |  | سجّله – بدون علاقة |
| 19 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `ContractID`
- فهرس فريد: `ContractNumber`
- فهرس عادي: `EmployeeID`

## Attendance

**الحضور والانصراف** – يوم عمل الموظف (docs/124): حاضر بوقتي الحضور والانصراف، أو غائب، أو إجازة. دقائق العمل والتأخير والانصراف المبكر والعمل الإضافي تُحسب عند الحفظ من الدوام وسماح التأخير في الإعدادات. سجل واحد للموظف في اليوم.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **AttendanceID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | EmployeeID | Number (Long) |  | ✔ |  |  |  | الموظف – بدون علاقة: يُبقي فهارس جدول الموظفين (28 من 32) للوحدات التالية |
| 3 | WorkDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | اليوم |
| 4 | Status | Short Text | 10 | ✔ | `"PRESENT"` | `In ("PRESENT","ABSENT","LEAVE")` |  | حالة اليوم |
| 5 | CheckIn | Date/Time |  |  |  |  |  | وقت الحضور |
| 6 | CheckOut | Date/Time |  |  |  |  |  | وقت الانصراف |
| 7 | WorkedMinutes | Number (Integer) |  | ✔ | `0` |  |  | دقائق العمل |
| 8 | LateMinutes | Number (Integer) |  | ✔ | `0` |  |  | دقائق التأخير |
| 9 | EarlyMinutes | Number (Integer) |  | ✔ | `0` |  |  | دقائق الانصراف المبكر |
| 10 | OvertimeMinutes | Number (Integer) |  | ✔ | `0` |  |  | دقائق العمل الإضافي |
| 11 | Source | Short Text | 10 | ✔ | `"MANUAL"` | `In ("SELF","MANUAL")` |  | طريقة التسجيل |
| 12 | Notes | Short Text | 100 |  |  |  |  | ملاحظات |
| 13 | RecordedBy | Number (Long) |  |  |  |  |  | سجّله – بدون علاقة |
| 14 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `AttendanceID`
- فهرس فريد: `EmployeeID, WorkDate`
- فهرس عادي: `WorkDate`

## ApprovalRules

**مستويات الاعتماد** – مستويات اعتماد كل نوع (docs/125): أمر الشراء، والخصم فوق حد المستخدم، والمصروف. يلزم المستوى طلبًا مبلغه لا يقل عن حده، ويعتمده مستخدم من دوره؛ وتُعتمد المستويات اللازمة بترتيب رقمها.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RuleID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | DocType | Short Text | 15 | ✔ |  | `In ("PURCHASE_ORDER","DISCOUNT","EXPENSE")` |  | نوع الطلب |
| 3 | LevelNo | Number (Integer) |  | ✔ | `1` | `>=1 And <=9` |  | المستوى |
| 4 | MinAmount | Currency |  | ✔ | `0` | `>=0` |  | يلزم من مبلغ – المستوى يلزم الطلب الذي مبلغه لا يقل عن هذا الحد (للخصم: قيمة الخصم) |
| 5 | RoleID | Number (Long) |  | ✔ |  |  | `Roles.RoleID` | دور المعتمِد |
| 6 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 7 | Notes | Short Text | 100 |  |  |  |  | ملاحظات |
| 8 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `RuleID`
- فهرس فريد: `DocType, LevelNo`

## ApprovalRequests

**طلبات الاعتماد** – طلب اعتماد (docs/125) ينشئه البرنامج حين يحتاج أمر الشراء أو الخصم أو المصروف اعتمادًا: معلّق حتى تعتمده المستويات اللازمة بالترتيب فيصبح معتمدًا، أو يرفضه أحدها، أو يلغيه صاحبه؛ والمعتمد يُستعمل مرة واحدة في المستند الذي طُلب له.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RequestID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | RequestNumber | Short Text | 20 | ✔ |  |  |  | رقم الطلب |
| 3 | DocType | Short Text | 15 | ✔ |  | `In ("PURCHASE_ORDER","DISCOUNT","EXPENSE")` |  | نوع الطلب |
| 4 | DocID | Number (Long) |  |  |  |  |  | المستند – أمر الشراء (PurchaseOrderID)؛ فارغ للخصم والمصروف، فالمستند لم يُحفظ بعد |
| 5 | DocNumber | Short Text | 20 |  |  |  |  | رقم المستند – رقم أمر الشراء |
| 6 | Amount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ – مبلغ أمر الشراء أو المصروف، أو قيمة الخصم |
| 7 | DiscountPercent | Currency (نسبة) |  | ✔ | `0` | `>=0 And <=1` |  | نسبة الخصم |
| 8 | CustomerID | Number (Long) |  |  |  |  |  | العميل – بدون علاقة؛ للخصم، فارغ = أي عميل |
| 9 | ExpenseTypeID | Number (Long) |  |  |  |  |  | نوع المصروف – بدون علاقة؛ للمصروف |
| 10 | Description | Short Text | 255 |  |  |  |  | البيان |
| 11 | Status | Short Text | 10 | ✔ | `"PENDING"` | `In ("PENDING","APPROVED","REJECTED","CANCELLED","USED")` |  | الحالة |
| 12 | CurrentLevel | Number (Integer) |  | ✔ | `1` |  |  | المستوى الحالي (0 = بلا انتظار) |
| 13 | LevelCount | Number (Integer) |  | ✔ | `1` |  |  | عدد المستويات |
| 14 | RequestedBy | Number (Long) |  | ✔ |  |  |  | صاحب الطلب – بدون علاقة: حد فهارس جدول الموظفين |
| 15 | RequestedAt | Date/Time |  | ✔ | `Now()` |  |  | وقت الطلب |
| 16 | DecidedAt | Date/Time |  |  |  |  |  | وقت القرار الأخير |
| 17 | UsedDocNumber | Short Text | 20 |  |  |  |  | استُعمل في – رقم الفاتورة أو السند أو أمر الشراء الذي استعمل الاعتماد |
| 18 | UsedAt | Date/Time |  |  |  |  |  | وقت الاستعمال |

- المفتاح الأساسي: `RequestID`
- فهرس فريد: `RequestNumber`
- فهرس عادي: `Status`
- فهرس عادي: `RequestedBy`

## ApprovalSteps

**مستويات طلب الاعتماد** – مستويات طلب الاعتماد اللازمة يوم الطلب (docs/125)، بدور كل مستوى وقراره: معلّق أو معتمد أو مرفوض، ومن قرره ومتى وتعليقه.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **StepID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | RequestID | Number (Long) |  | ✔ |  |  | `ApprovalRequests.RequestID` | الطلب |
| 3 | LevelNo | Number (Integer) |  | ✔ | `1` |  |  | المستوى |
| 4 | RoleID | Number (Long) |  | ✔ |  |  | `Roles.RoleID` | دور المعتمِد |
| 5 | Decision | Short Text | 10 | ✔ | `"PENDING"` | `In ("PENDING","APPROVED","REJECTED")` |  | القرار |
| 6 | DecidedBy | Number (Long) |  |  |  |  |  | قرره – بدون علاقة |
| 7 | DecidedAt | Date/Time |  |  |  |  |  | وقت القرار |
| 8 | Comment | Short Text | 255 |  |  |  |  | التعليق |

- المفتاح الأساسي: `StepID`
- فهرس فريد: `RequestID, LevelNo`

## Attachments

**المرفقات** – ملف مرفق بمستند أو سجل (docs/126): صورة فاتورة المورد، والعقد، والشيك... يُحفظ داخل قاعدة البيانات نصًّا بترميز Base64 فيراه Access والويب وSQL Server معًا؛ بنوع المستند ورقمه الداخلي، وتبقى بعد حذف المستند برقمه المحفوظ.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **AttachmentID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | DocType | Short Text | 15 | ✔ |  | `In ("PURCHASE","SALE","PURCHASE_ORDER","EXPENSE","CASH_VOUCHER","CHEQUE","MANUAL_ENTRY","ASSET","CONTRACT","EMPLOYEE","CUSTOMER","SUPPLIER")` |  | نوع المستند |
| 3 | DocID | Number (Long) |  | ✔ |  |  |  | المستند – الرقم الداخلي للمستند أو السجل في جدوله؛ بدون علاقة (أكثر من جدول) |
| 4 | DocNumber | Short Text | 30 |  |  |  |  | رقم المستند – رقم المستند يوم الإرفاق؛ فارغ للعميل والمورد والموظف (يظهر اسمه) |
| 5 | FileName | Short Text | 255 | ✔ |  |  |  | اسم الملف |
| 6 | FileExt | Short Text | 10 | ✔ |  |  |  | امتداد الملف |
| 7 | FileSize | Number (Long) |  | ✔ | `0` | `>0` |  | حجم الملف (بايت) |
| 8 | FileData | Long Text |  |  |  |  |  | محتوى الملف |
| 9 | Description | Short Text | 255 |  |  |  |  | الوصف |
| 10 | CreatedBy | Number (Long) |  | ✔ |  |  |  | أضافه – بدون علاقة: حد فهارس جدول الموظفين |
| 11 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | وقت الإرفاق |

- المفتاح الأساسي: `AttachmentID`
- فهرس عادي: `DocType, DocID`
- فهرس عادي: `CreatedAt`

## MessageTemplates

**قوالب الرسائل** – نص كل نوع من رسائل العملاء (docs/127) بالرموز {CUSTOMER} و{STORE} و{NUMBER} و{DATE} و{AMOUNT} و{BALANCE} و{CURRENCY}؛ يغيّره من يملك صلاحية الإعدادات.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **MessageKind** 🔑 | Short Text | 20 | ✔ |  | `In ("INVOICE","REMINDER","ORDER_READY")` |  | نوع الرسالة |
| 2 | TemplateText | Short Text | 255 | ✔ |  |  |  | نص القالب |

- المفتاح الأساسي: `MessageKind`
- بيانات أساسية: 3 سجل

## Messages

**الرسائل** – رسالة نصية أو واتساب لعميل (docs/127): فاتورة بيع، أو تذكير بالسداد، أو جاهزية طلبية، أو رسالة حرة؛ تُضاف بانتظار الإرسال بنصها النهائي ورقم الجوال الدولي، ثم تُرسل عبر البوابة أو برابط محادثة واتساب، أو تفشل فتُعاد، أو تُلغى.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **MessageID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | MessageKind | Short Text | 20 | ✔ |  | `In ("INVOICE","REMINDER","ORDER_READY","CUSTOM")` |  | نوع الرسالة |
| 3 | Channel | Short Text | 10 | ✔ |  | `In ("SMS","WHATSAPP")` |  | القناة |
| 4 | CustomerID | Number (Long) |  | ✔ |  |  | `Customers.CustomerID` | العميل |
| 5 | DocID | Number (Long) |  |  |  |  |  | المستند – الفاتورة أو الطلبية؛ بدون علاقة (جدولان)؛ فارغ للتذكير والرسالة الحرة |
| 6 | DocNumber | Short Text | 30 |  |  |  |  | رقم المستند |
| 7 | Phone | Short Text | 20 | ✔ |  |  |  | رقم الجوال – أرقام فقط بمفتاح الدولة، مثل 9665xxxxxxxx |
| 8 | MessageText | Long Text |  |  |  |  |  | نص الرسالة |
| 9 | Status | Short Text | 10 | ✔ | `"PENDING"` | `In ("PENDING","SENT","FAILED","CANCELLED")` |  | الحالة |
| 10 | Attempts | Number (Integer) |  | ✔ | `0` |  |  | محاولات الإرسال |
| 11 | LastError | Short Text | 255 |  |  |  |  | آخر خطأ |
| 12 | CreatedBy | Number (Long) |  | ✔ |  |  |  | أضافها – بدون علاقة: حد فهارس جدول الموظفين |
| 13 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | وقت الإضافة |
| 14 | SentBy | Number (Long) |  |  |  |  |  | أرسلها |
| 15 | SentAt | Date/Time |  |  |  |  |  | وقت الإرسال |

- المفتاح الأساسي: `MessageID`
- فهرس عادي: `Status`
- فهرس عادي: `MessageKind, DocID`
- فهرس عادي: `CreatedAt`

## SerialRepairs

**طلبات الصيانة** – قطعة برقمها التسلسلي جاءت للصيانة (docs/119): داخل الضمان أو خارجه يوم الاستلام، والعطل، ثم النتيجة والتكلفة عند الإنهاء، ثم التسليم للعميل. التكلفة خارج الضمان تُحصَّل بفاتورة بيع لصنف خدمة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RepairID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | RepairNumber | Short Text | 20 | ✔ |  |  |  | رقم الطلب |
| 3 | SerialID | Number (Long) |  | ✔ |  |  | `ProductSerials.SerialID` | الرقم التسلسلي |
| 4 | ReceivedDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الاستلام |
| 5 | Problem | Short Text | 255 | ✔ |  |  |  | العطل |
| 6 | InWarranty | Yes/No |  |  | `False` |  |  | داخل الضمان |
| 7 | Status | Short Text | 10 | ✔ | `"OPEN"` | `In ("OPEN","DONE","DELIVERED")` |  | الحالة |
| 8 | Result | Short Text | 255 |  |  |  |  | النتيجة |
| 9 | Cost | Currency |  | ✔ | `0` | `>=0` |  | التكلفة |
| 10 | DoneDate | Date/Time |  |  |  |  |  | تاريخ الإنهاء |
| 11 | DeliveredDate | Date/Time |  |  |  |  |  | تاريخ التسليم |
| 12 | EmployeeID | Number (Long) |  |  |  |  |  | الموظف – بدون علاقة |
| 13 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `RepairID`
- فهرس فريد: `RepairNumber`
- فهرس عادي: `SerialID`

## GiftCards

**بطاقات الهدايا** – بطاقة هدية مسبقة الدفع (docs/118): تُباع بسند قبض نقدي على عميل خاص بالبطاقة (اسمه كود البطاقة)، فرصيدها = الرصيد الدائن لذلك العميل؛ تُستعمل في نقطة البيع ببيع آجل على عميل البطاقة، حتى ينفد رصيدها.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **GiftCardID** 🔑 | AutoNumber |  |  |  |  |  | رقم البطاقة |
| 2 | CardCode | Short Text | 20 | ✔ |  |  |  | كود البطاقة |
| 3 | CustomerID | Number (Long) |  | ✔ |  |  | `Customers.CustomerID` | عميل البطاقة |
| 4 | Amount | Currency |  | ✔ | `0` | `>0` |  | قيمة البطاقة |
| 5 | HolderName | Short Text | 100 |  |  |  |  | اسم صاحب البطاقة |
| 6 | PaymentID | Number (Long) |  |  |  |  | `CustomerPayments.PaymentID` | سند القبض |
| 7 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 8 | EmployeeID | Number (Long) |  |  |  |  |  | الموظف – بدون علاقة |
| 9 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `GiftCardID`
- فهرس فريد: `CardCode`
- فهرس فريد: `CustomerID`

## SupplierAllocations

**ربط سندات الصرف بفواتير الشراء** – كم من سند الصرف سدّد كل فاتورة شراء آجلة. ما لا يُربط بفاتورة يسدد أقدم الفواتير استحقاقًا.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **AllocationID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | PaymentID | Number (Long) |  | ✔ |  |  | `SupplierPayments.PaymentID` | سند الصرف |
| 3 | PurchaseInvoiceID | Number (Long) |  | ✔ |  |  | `PurchaseInvoices.PurchaseInvoiceID` | الفاتورة |
| 4 | Amount | Currency |  | ✔ | `0` | `>0` |  | المبلغ |
| 5 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `AllocationID`
- فهرس فريد: `PaymentID, PurchaseInvoiceID`
- فهرس عادي: `PurchaseInvoiceID`

## ExpenseTypes

**أنواع المصروفات** – قائمة ثابتة لأنواع المصروفات لضمان دقة التقارير المجمّعة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ExpenseTypeID** 🔑 | AutoNumber |  |  |  |  |  | رقم النوع |
| 2 | ExpenseTypeName | Short Text | 50 | ✔ |  |  |  | نوع المصروف |
| 3 | ExpenseTypeNameEn | Short Text | 50 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 4 | IsActive | Yes/No |  |  | `True` |  |  | نشط |

- المفتاح الأساسي: `ExpenseTypeID`
- فهرس فريد: `ExpenseTypeName`
- بيانات أساسية: 9 سجل

## Expenses

**المصروفات** – مصروفات المحل التشغيلية؛ المبلغ بدون ضريبة والضريبة منفصلة (ضريبة مدخلات).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ExpenseID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ExpenseNumber | Short Text | 20 | ✔ |  |  |  | رقم المصروف |
| 3 | ExpenseDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ المصروف |
| 4 | ExpenseTypeID | Number (Long) |  | ✔ |  |  | `ExpenseTypes.ExpenseTypeID` | نوع المصروف |
| 5 | Amount | Currency |  | ✔ | `0` | `>0` |  | المبلغ قبل الضريبة |
| 6 | Tax | Currency |  | ✔ | `0` | `>=0` |  | ضريبة المدخلات – فقط إذا كانت لدى المحل فاتورة ضريبية بالمصروف |
| 7 | TotalAmount | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي |
| 8 | PaymentMethodID | Number (Long) |  |  |  |  | `PaymentMethods.PaymentMethodID` | طريقة الدفع |
| 9 | SupplierInvoiceRef | Short Text | 30 |  |  |  |  | رقم فاتورة المصروف |
| 10 | Description | Short Text | 255 |  |  |  |  | الوصف |
| 11 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 12 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 13 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | صُرف من صندوق – المصروف النقدي يخرج من هذا الصندوق؛ فارغ = لم يُدفع من صندوق |
| 14 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | البنك – المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك |
| 15 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة |
| 16 | RecurringID | Number (Long) |  |  |  |  | `RecurringExpenses.RecurringID` | من مصروف متكرر – أنشأه البرنامج من المصروف المتكرر بتاريخ استحقاقه |
| 17 | CurrencyCode | Short Text | 3 |  | `"SAR"` |  | `Currencies.CurrencyCode` | العملة – فارغ = عملة البرنامج (Settings.CurrencyCode) |
| 18 | ExchangeRate | Currency (نسبة) |  | ✔ | `1` | `>0` |  | معامل التحويل – قيمة وحدة واحدة من العملة بعملة البرنامج |
| 19 | ForeignAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ بالعملة (بدون الضريبة) – الإجمالي بعملة المستند (0 للمستندات القديمة) |
| 20 | ForeignTax | Currency |  | ✔ | `0` | `>=0` |  | الضريبة بالعملة |

- المفتاح الأساسي: `ExpenseID`
- فهرس فريد: `ExpenseNumber`
- فهرس عادي: `ExpenseDate`
- قاعدة تحقق على مستوى الجدول: `[TotalAmount]=[Amount]+[Tax]` – الإجمالي = المبلغ + الضريبة

## RecurringExpenses

**المصروفات المتكررة** – مصروف ثابت يتكرر (الإيجار، الكهرباء، الاشتراكات): يُنشئ البرنامج المصروف في تاريخ استحقاقه، مرة واحدة لكل تاريخ.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RecurringID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | RecurringName | Short Text | 100 | ✔ |  |  |  | اسم المصروف |
| 3 | ExpenseTypeID | Number (Long) |  | ✔ |  |  | `ExpenseTypes.ExpenseTypeID` | نوع المصروف |
| 4 | Amount | Currency |  | ✔ | `0` | `>0` |  | المبلغ قبل الضريبة |
| 5 | Tax | Currency |  | ✔ | `0` | `>=0` |  | ضريبة المدخلات |
| 6 | PaymentMethodID | Number (Long) |  | ✔ |  |  | `PaymentMethods.PaymentMethodID` | طريقة الدفع |
| 7 | CashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | من صندوق – للدفع النقدي؛ فارغ = صندوق من يُنشئ المصروف |
| 8 | BankID | Number (Long) |  |  |  |  | `Banks.BankID` | من بنك – للتحويل البنكي؛ فارغ = البنك الافتراضي |
| 9 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة |
| 10 | Frequency | Short Text | 10 | ✔ | `"MONTHLY"` | `In ("MONTHLY","QUARTERLY","YEARLY")` |  | التكرار |
| 11 | DueDay | Number (Integer) |  | ✔ | `1` | `Between 1 And 28` |  | يوم الاستحقاق |
| 12 | StartDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | يبدأ من |
| 13 | EndDate | Date/Time (تاريخ) |  |  |  |  |  | ينتهي في |
| 14 | NextDueDate | Date/Time (تاريخ) |  |  |  |  |  | الاستحقاق التالي |
| 15 | LastCreatedDate | Date/Time (تاريخ) |  |  |  |  |  | آخر مصروف أُنشئ |
| 16 | Description | Short Text | 255 |  |  |  |  | الوصف |
| 17 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 18 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `RecurringID`
- فهرس فريد: `RecurringName`
- فهرس عادي: `NextDueDate`

## CashVouchers

**سندات النقدية** – قبض نقدية لصندوق، أو صرف منه، أو تحويل بين صندوقين (ومنها ترحيل يومية الكاشير).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **CashVoucherID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | VoucherNumber | Short Text | 20 | ✔ |  |  |  | رقم السند |
| 3 | VoucherDate | Date/Time |  | ✔ | `Now()` |  |  | التاريخ |
| 4 | VoucherType | Short Text | 10 | ✔ |  | `In ("IN","OUT","TRANSFER")` |  | نوع السند |
| 5 | CashBoxID | Number (Long) |  | ✔ |  |  | `CashBoxes.CashBoxID` | الصندوق – القبض يدخله، والصرف والتحويل يخرجان منه |
| 6 | ToCashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | إلى صندوق – للتحويل فقط |
| 7 | Category | Short Text | 10 | ✔ | `"OTHER"` | `In ("OTHER","OWNER","EXPENSE","ADVANCE","SHORTAGE","OVERAGE","TRANSFER","COMMISSION")` |  | البند |
| 8 | Amount | Currency |  | ✔ | `0` | `>0` |  | المبلغ |
| 9 | PartyName | Short Text | 100 |  |  |  |  | المستلم / المسلِّم |
| 10 | Description | Short Text | 255 |  |  |  |  | البيان |
| 11 | ExpenseID | Number (Long) |  |  |  |  | `Expenses.ExpenseID` | المصروف المسجَّل – صرف بند مصروف يسجل مصروفًا بنفس المبلغ في المصروفات |
| 12 | ClosingID | Number (Long) |  |  |  |  | `CashClosings.ClosingID` | تصفية الكاشير |
| 13 | AdvanceEmployeeID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | الموظف صاحب السلفة – سلفة موظف (صرف) أو سدادها نقدًا (قبض) |
| 14 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة |
| 15 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | الموظف |
| 16 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 17 | SalesRepID | Number (Long) |  |  |  |  | `SalesReps.SalesRepID` | المندوب – صرف عمولة المندوب |
| 18 | InTransit | Yes/No |  |  | `False` |  |  | بانتظار الاستلام (يدخل الصندوق المستلم عند تأكيد استلامه) |
| 19 | ReceivedAt | Date/Time |  |  |  |  |  | تاريخ الاستلام |
| 20 | ReceivedByID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | استلمه |

- المفتاح الأساسي: `CashVoucherID`
- فهرس فريد: `VoucherNumber`
- فهرس عادي: `VoucherDate`
- فهرس عادي: `CashBoxID`
- قاعدة تحقق على مستوى الجدول: `[VoucherType]<>"TRANSFER" Or ([ToCashBoxID] Is Not Null And [ToCashBoxID]<>[CashBoxID])` – التحويل يحتاج صندوقًا آخر غير صندوق الصرف

## CashClosings

**تصفية يومية الكاشير** – جرد نقدية صندوق الكاشير في نهاية الوردية وترحيلها للخزينة الرئيسية أو تسويتها مع المالك.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ClosingID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ClosingNumber | Short Text | 20 | ✔ |  |  |  | رقم التصفية |
| 3 | ClosingDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ التصفية |
| 4 | CashBoxID | Number (Long) |  | ✔ |  |  | `CashBoxes.CashBoxID` | الصندوق |
| 5 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | أجراها |
| 6 | PeriodStart | Date/Time |  |  |  |  |  | من (آخر تصفية) |
| 7 | OpeningBalance | Currency |  | ✔ | `0` |  |  | رصيد البداية |
| 8 | CashIn | Currency |  | ✔ | `0` | `>=0` |  | المقبوضات |
| 9 | CashOut | Currency |  | ✔ | `0` | `>=0` |  | المدفوعات |
| 10 | ExpectedBalance | Currency |  | ✔ | `0` |  |  | الرصيد الدفتري |
| 11 | CountedAmount | Currency |  | ✔ | `0` | `>=0` |  | النقدية الفعلية |
| 12 | Difference | Currency |  | ✔ | `0` |  |  | الفرق – سالب = عجز، موجب = زيادة |
| 13 | Destination | Short Text | 10 | ✔ | `"MAIN"` | `In ("MAIN","OWNER","KEEP")` |  | الترحيل إلى |
| 14 | ToCashBoxID | Number (Long) |  |  |  |  | `CashBoxes.CashBoxID` | الخزينة المستلمة |
| 15 | TransferAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ المرحَّل |
| 16 | KeptAmount | Currency |  | ✔ | `0` | `>=0` |  | المتبقي في الصندوق (عهدة) |
| 17 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 18 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 19 | ClientRef | Short Text | 40 |  |  |  |  | رقم التصفية في جهاز نقطة البيع – من نقطة البيع على Windows (docs/86): يمنع تكرار التصفية إذا أُعيد إرسالها بعد انقطاع الاتصال |

- المفتاح الأساسي: `ClosingID`
- فهرس فريد: `ClosingNumber`
- فهرس عادي: `CashBoxID, ClosingDate`
- فهرس فريد (يتجاهل الفارغ): `ClientRef`
- قاعدة تحقق على مستوى الجدول: `[TransferAmount]+[KeptAmount]=[CountedAmount]` – المرحَّل + المتبقي = النقدية الفعلية

## Accounts

**دليل الحسابات (شجرة الحسابات)** – شجرة من خمسة مستويات على الأكثر: الحسابات الرئيسية (تجميعية) والحسابات الفرعية التي تُرحَّل إليها القيود. حسابات الصناديق (110000 + رقم الصندوق) وأنواع المصروفات (530000 + رقم النوع) تُنشأ تلقائيًا.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **AccountCode** 🔑 | Number (Long) |  | ✔ |  | `>0` |  | رقم الحساب |
| 2 | AccountName | Short Text | 100 | ✔ |  |  |  | اسم الحساب |
| 3 | AccountNameEn | Short Text | 100 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية والقوائم المالية بها |
| 4 | AccountType | Short Text | 10 | ✔ |  | `In ("ASSET","LIABILITY","EQUITY","REVENUE","EXPENSE")` |  | نوع الحساب |
| 5 | ParentCode | Number (Long) |  |  |  |  |  | الحساب الرئيسي – فارغ للحسابات الخمسة في المستوى الأول فقط |
| 6 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 7 | IsPosting | Yes/No |  |  | `True` |  |  | حساب فرعي (يقبل القيود) |
| 8 | IsSystem | Yes/No |  |  | `False` |  |  | حساب أساسي في النظام |
| 9 | AccountLevel | Number (Byte) |  | ✔ | `1` |  |  | المستوى |
| 10 | TreeKey | Short Text | 60 |  |  |  |  | مفتاح الترتيب في الشجرة – يحسبه البرنامج (modAccounts.RebuildAccountTree): رقم كل مستوى بعشر خانات |
| 11 | Level1Code | Number (Long) |  |  |  |  |  | حساب المستوى 1 |
| 12 | Level2Code | Number (Long) |  |  |  |  |  | حساب المستوى 2 |
| 13 | Level3Code | Number (Long) |  |  |  |  |  | حساب المستوى 3 |
| 14 | Level4Code | Number (Long) |  |  |  |  |  | حساب المستوى 4 |
| 15 | Level5Code | Number (Long) |  |  |  |  |  | حساب المستوى 5 |

- المفتاح الأساسي: `AccountCode`
- فهرس عادي: `ParentCode`
- فهرس عادي: `TreeKey`
- بيانات أساسية: 90 سجل

## JournalSourceTypes

**أنواع مصادر القيود** – أنواع العمليات التي يُنشأ عنها قيد آلي، ومنها يُعرف أصل القيد.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SourceType** 🔑 | Short Text | 20 | ✔ |  |  |  | نوع العملية |
| 2 | TypeName | Short Text | 50 | ✔ |  |  |  | الاسم |
| 3 | TypeNameEn | Short Text | 50 |  |  |  |  | الاسم بالإنجليزية |
| 4 | SortOrder | Number (Integer) |  | ✔ | `0` |  |  | الترتيب |

- المفتاح الأساسي: `SourceType`
- بيانات أساسية: 39 سجل

## JournalEntries

**قيود اليومية** – قيد آلي لكل عملية، مربوط بأصلها (SourceType + SourceID). يُحدَّث إذا تغيرت العملية.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **EntryID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | EntryNumber | Short Text | 20 | ✔ |  |  |  | رقم القيد |
| 3 | EntryDate | Date/Time |  | ✔ |  |  |  | تاريخ القيد |
| 4 | SourceType | Short Text | 20 | ✔ |  |  | `JournalSourceTypes.SourceType` | نوع العملية |
| 5 | SourceID | Number (Long) |  | ✔ |  |  |  | رقم العملية الداخلي |
| 6 | SourceNumber | Short Text | 20 |  |  |  |  | رقم مستند العملية |
| 7 | Description | Short Text | 255 |  |  |  |  | البيان |
| 8 | TotalDebit | Currency |  | ✔ | `0` | `>=0` |  | إجمالي المدين |
| 9 | TotalCredit | Currency |  | ✔ | `0` | `>=0` |  | إجمالي الدائن |
| 10 | LineCount | Number (Integer) |  | ✔ | `0` |  |  | عدد الأسطر |
| 11 | Signature | Currency |  | ✔ | `0` | `>=0` |  | بصمة القيد – تكشف تغيّر العملية بعد إنشاء القيد |
| 12 | UpdatedAt | Date/Time |  |  |  |  |  | آخر تحديث |
| 13 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 14 | CurrencyCode | Short Text | 3 |  | `"SAR"` |  | `Currencies.CurrencyCode` | العملة – فارغ = عملة البرنامج (Settings.CurrencyCode) |
| 15 | ExchangeRate | Currency (نسبة) |  | ✔ | `1` | `>0` |  | معامل التحويل – قيمة وحدة واحدة من العملة بعملة البرنامج |
| 16 | ForeignAmount | Currency |  | ✔ | `0` | `>=0` |  | مبلغ المستند بعملته – الإجمالي بعملة المستند (0 للمستندات القديمة) |

- المفتاح الأساسي: `EntryID`
- فهرس فريد: `EntryNumber`
- فهرس فريد: `SourceType, SourceID`
- فهرس عادي: `EntryDate`
- قاعدة تحقق على مستوى الجدول: `[TotalDebit]=[TotalCredit]` – القيد غير متوازن: المدين يجب أن يساوي الدائن

## JournalLines

**أسطر القيود** – الطرف المدين والطرف الدائن لكل قيد.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **JournalLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر الداخلي |
| 2 | EntryID | Number (Long) |  | ✔ |  |  | `JournalEntries.EntryID` | القيد |
| 3 | LineNumber | Number (Integer) |  | ✔ |  |  |  | رقم السطر |
| 4 | AccountCode | Number (Long) |  | ✔ |  |  | `Accounts.AccountCode` | الحساب |
| 5 | Debit | Currency |  | ✔ | `0` | `>=0` |  | مدين |
| 6 | Credit | Currency |  | ✔ | `0` | `>=0` |  | دائن |
| 7 | LineText | Short Text | 255 |  |  |  |  | البيان |
| 8 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة – من مستند العملية؛ فارغ = غير موزع |

- المفتاح الأساسي: `JournalLineID`
- فهرس فريد: `EntryID, LineNumber`
- فهرس عادي: `AccountCode`

## PeriodClosings

**سجل إقفال الفترات** – كل إقفال أو إعادة فتح لفترة أو سنة مالية: التاريخ الجديد للإقفال والسابق، ومن قام به والسبب.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PeriodClosingID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ActionType | Short Text | 12 | ✔ |  | `In ("CLOSE","REOPEN","YEAR_CLOSE","YEAR_OPEN")` |  | العملية |
| 3 | ClosedThrough | Date/Time |  |  |  |  |  | مقفلة حتى (بعد العملية) |
| 4 | PreviousThrough | Date/Time |  |  |  |  |  | مقفلة حتى (قبل العملية) |
| 5 | FiscalYear | Number (Integer) |  |  |  |  |  | السنة المالية |
| 6 | Notes | Short Text | 255 |  |  |  |  | السبب / ملاحظات |
| 7 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | قام به |
| 8 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `PeriodClosingID`

## FiscalPeriods

**الفترات المالية** – السنوات أو الفترات المالية كما يضيفها المحاسب، بالترتيب: كل فترة تبدأ في اليوم التالي لنهاية التي قبلها، فلا تداخل ولا فجوة. إقفال الفترة يكون بتاريخ نهايتها، ومفتاحه في FiscalYearClosings سنة نهايتها (فلا تنتهي فترتان في سنة ميلادية واحدة). قبل أول فترة تبقى السنوات الميلادية (docs/54).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **FiscalPeriodID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | PeriodName | Short Text | 50 | ✔ |  |  |  | اسم الفترة |
| 3 | StartDate | Date/Time (تاريخ) |  | ✔ |  |  |  | بداية الفترة |
| 4 | EndDate | Date/Time (تاريخ) |  | ✔ |  |  |  | نهاية الفترة |
| 5 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `FiscalPeriodID`
- فهرس فريد: `PeriodName`
- فهرس فريد: `StartDate`
- فهرس فريد: `EndDate`
- قاعدة تحقق على مستوى الجدول: `[EndDate]>=[StartDate]` – نهاية الفترة لا تكون قبل بدايتها

## FiscalYearClosings

**إقفال السنوات المالية** – قيد إقفال كل سنة: أرصدة الإيرادات والمصروفات في 31 ديسمبر تُقفل في الأرباح المحتجزة (3300). أسطره محفوظة كما كانت يوم الإقفال، ويُرحَّل لليومية كعملية «قيد إقفال السنة».

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **YearClosingID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | FiscalYear | Number (Integer) |  | ✔ |  |  |  | السنة المالية |
| 3 | ClosingNumber | Short Text | 20 | ✔ |  |  |  | رقم الإقفال |
| 4 | ClosingDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ الإقفال |
| 5 | NetProfit | Currency |  | ✔ | `0` |  |  | صافي ربح (خسارة) السنة |
| 6 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | أقفلها |
| 7 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 8 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `YearClosingID`
- فهرس فريد: `FiscalYear`
- فهرس فريد: `ClosingNumber`

## FiscalYearClosingLines

**أسطر قيود إقفال السنوات** – لكل حساب إيرادات أو مصروفات رصيده معكوسًا، ثم صافي الربح في الأرباح المحتجزة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **YearClosingLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر الداخلي |
| 2 | YearClosingID | Number (Long) |  | ✔ |  |  | `FiscalYearClosings.YearClosingID` | إقفال السنة |
| 3 | LineNumber | Number (Integer) |  | ✔ |  |  |  | رقم السطر |
| 4 | AccountCode | Number (Long) |  | ✔ |  |  | `Accounts.AccountCode` | الحساب |
| 5 | Debit | Currency |  | ✔ | `0` | `>=0` |  | مدين |
| 6 | Credit | Currency |  | ✔ | `0` | `>=0` |  | دائن |
| 7 | LineText | Short Text | 150 |  |  |  |  | البيان |

- المفتاح الأساسي: `YearClosingLineID`
- فهرس فريد: `YearClosingID, LineNumber`

## VatReturns

**إقرارات ضريبة القيمة المضافة** – إقرار كل فترة ضريبية (شهر أو ربع سنة) بخانات نموذج هيئة الزكاة والضريبة والجمارك. المسودة تُحسب من المستندات، وعند الاعتماد تُحفظ قيمها كما هي ويُنشأ قيد التسوية (ضريبة المخرجات والمدخلات إلى حساب التسوية 2250)، ثم قيد السداد عند تسجيله.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **VatReturnID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | ReturnNumber | Short Text | 20 | ✔ |  |  |  | رقم الإقرار – VAT-yyyymmdd (آخر يوم في الفترة) |
| 3 | PeriodFrom | Date/Time (تاريخ) |  | ✔ |  |  |  | بداية الفترة |
| 4 | PeriodTo | Date/Time (تاريخ) |  | ✔ |  |  |  | نهاية الفترة |
| 5 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","FILED")` |  | الحالة |
| 6 | SalesStdAmount | Currency |  | ✔ | `0` | `>=0` |  | 1- المبيعات الخاضعة للنسبة الأساسية |
| 7 | SalesStdAdjust | Currency |  | ✔ | `0` |  |  | 1- تعديلات (مرتجعات) المبيعات الخاضعة |
| 8 | SalesStdVAT | Currency |  | ✔ | `0` |  |  | 1- ضريبة المبيعات الخاضعة |
| 9 | SalesZeroAmount | Currency |  | ✔ | `0` | `>=0` |  | 3- المبيعات بنسبة صفرية |
| 10 | SalesZeroAdjust | Currency |  | ✔ | `0` |  |  | 3- تعديلات المبيعات بنسبة صفرية |
| 11 | SalesExemptAmount | Currency |  | ✔ | `0` | `>=0` |  | 5- المبيعات المعفاة |
| 12 | SalesExemptAdjust | Currency |  | ✔ | `0` |  |  | 5- تعديلات المبيعات المعفاة |
| 13 | PurchStdAmount | Currency |  | ✔ | `0` | `>=0` |  | 7- المشتريات والمصروفات الخاضعة للنسبة الأساسية |
| 14 | PurchStdAdjust | Currency |  | ✔ | `0` |  |  | 7- تعديلات (مرتجعات) المشتريات الخاضعة |
| 15 | PurchStdVAT | Currency |  | ✔ | `0` |  |  | 7- ضريبة المشتريات الخاضعة |
| 16 | PurchZeroAmount | Currency |  | ✔ | `0` | `>=0` |  | 10- المشتريات بنسبة صفرية |
| 17 | PurchZeroAdjust | Currency |  | ✔ | `0` |  |  | 10- تعديلات المشتريات بنسبة صفرية |
| 18 | Corrections | Currency |  | ✔ | `0` |  |  | 14- تصحيحات من الفترات السابقة – موجبة تزيد الضريبة المستحقة، سالبة تنقصها |
| 19 | CarriedCredit | Currency |  | ✔ | `0` | `>=0` |  | 15- الرصيد الدائن المرحَّل من الفترات السابقة |
| 20 | NetDue | Currency |  | ✔ | `0` |  |  | 16- صافي الضريبة المستحقة (سالب = مستردة) – SalesStdVAT − PurchStdVAT + Corrections − CarriedCredit |
| 21 | FiledDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ الاعتماد (تاريخ قيد التسوية) |
| 22 | FilingRef | Short Text | 30 |  |  |  |  | رقم الإقرار لدى الهيئة |
| 23 | PaidDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ السداد |
| 24 | PaidAmount | Currency |  | ✔ | `0` | `>=0` |  | المبلغ المسدد |
| 25 | PaidAccount | Number (Long) |  |  |  |  | `Accounts.AccountCode` | حساب السداد (البنك) |
| 26 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 27 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | أعدّه / اعتمده |
| 28 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `VatReturnID`
- فهرس فريد: `ReturnNumber`
- فهرس عادي: `PeriodFrom`
- قاعدة تحقق على مستوى الجدول: `[PeriodTo]>=[PeriodFrom] And ([PaidAmount]=0 Or [PaidAmount]<=[NetDue])` – نهاية الفترة قبل بدايتها، أو المسدد أكبر من الضريبة المستحقة

## ManualEntries

**القيود اليدوية** – قيد يكتبه المحاسب بنفسه (مستحقات، تسويات، رأس المال، أرصدة افتتاحية...). يُرحَّل لليومية كأي عملية أخرى (SourceType = MANUAL)، ويُعدَّل أو يُحذف فيتبعه قيده.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ManualEntryID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | EntryNumber | Short Text | 20 | ✔ |  |  |  | رقم القيد اليدوي |
| 3 | EntryDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ القيد |
| 4 | Description | Short Text | 255 | ✔ |  |  |  | البيان |
| 5 | Reference | Short Text | 50 |  |  |  |  | المرجع – رقم مستند خارجي: فاتورة، عقد، كشف بنك... |
| 6 | ReversalOfID | Number (Long) |  |  |  |  |  | عكس القيد – القيد اليدوي الذي يعكسه هذا القيد |
| 7 | TotalAmount | Currency |  | ✔ | `0` | `>=0` |  | إجمالي القيد |
| 8 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | أدخله |
| 9 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 10 | UpdatedAt | Date/Time |  |  |  |  |  | آخر تعديل |
| 11 | CurrencyCode | Short Text | 3 |  | `"SAR"` |  | `Currencies.CurrencyCode` | العملة – فارغ = عملة البرنامج (Settings.CurrencyCode) |
| 12 | ExchangeRate | Currency (نسبة) |  | ✔ | `1` | `>0` |  | معامل التحويل – قيمة وحدة واحدة من العملة بعملة البرنامج |
| 13 | ForeignAmount | Currency |  | ✔ | `0` | `>=0` |  | إجمالي القيد بالعملة – الإجمالي بعملة المستند (0 للمستندات القديمة) |

- المفتاح الأساسي: `ManualEntryID`
- فهرس فريد: `EntryNumber`
- فهرس عادي: `EntryDate`

## ManualEntryLines

**أسطر القيود اليدوية** – الطرف المدين والطرف الدائن للقيد اليدوي؛ كل سطر مدين أو دائن فقط.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ManualLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر الداخلي |
| 2 | ManualEntryID | Number (Long) |  | ✔ |  |  | `ManualEntries.ManualEntryID` | القيد اليدوي |
| 3 | LineNumber | Number (Integer) |  | ✔ |  |  |  | رقم السطر |
| 4 | AccountCode | Number (Long) |  | ✔ |  |  | `Accounts.AccountCode` | الحساب |
| 5 | Debit | Currency |  | ✔ | `0` | `>=0` |  | مدين |
| 6 | Credit | Currency |  | ✔ | `0` | `>=0` |  | دائن |
| 7 | LineText | Short Text | 150 |  |  |  |  | بيان السطر |
| 8 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة |
| 9 | ForeignDebit | Currency |  | ✔ | `0` | `>=0` |  | مدين بالعملة |
| 10 | ForeignCredit | Currency |  | ✔ | `0` | `>=0` |  | دائن بالعملة |

- المفتاح الأساسي: `ManualLineID`
- فهرس فريد: `ManualEntryID, LineNumber`
- فهرس عادي: `AccountCode`
- قاعدة تحقق على مستوى الجدول: `([Debit]=0 Or [Credit]=0) And [Debit]+[Credit]>0` – كل سطر مدين أو دائن فقط، وبمبلغ أكبر من صفر

## OpeningBalances

**الأرصدة الافتتاحية للحسابات** – رصيد كل حساب عام عند بدء التشغيل (رأس المال، والقروض، والمستحقات...). كل سطر قيد بتاريخ Settings.OpeningDate يقابله حساب إجمالي الأرصدة الافتتاحية 3900. العملاء والموردون والصناديق والبنوك والمخزون لها أرصدتها في جداولها (docs/52).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **OpeningLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر الداخلي |
| 2 | AccountCode | Number (Long) |  | ✔ |  |  | `Accounts.AccountCode` | الحساب |
| 3 | Debit | Currency |  | ✔ | `0` | `>=0` |  | مدين |
| 4 | Credit | Currency |  | ✔ | `0` | `>=0` |  | دائن |
| 5 | LineText | Short Text | 150 |  |  |  |  | البيان |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `OpeningLineID`
- فهرس عادي: `AccountCode`
- قاعدة تحقق على مستوى الجدول: `([Debit]=0 Or [Credit]=0) And [Debit]+[Credit]>0` – كل سطر مدين أو دائن فقط، وبمبلغ أكبر من صفر

## OpeningStock

**الرصيد الافتتاحي للمخزون** – كمية وتكلفة كل صنف يوم بدء التشغيل، تُدخل في جدول واحد أو تُستورد من Excel. «ترحيل الرصيد» يسجل لكل سطر حركة مخزون «رصيد افتتاحي» بتاريخ Settings.OpeningDate، وقيدها المخزون 1400 مقابل حساب إجمالي الأرصدة الافتتاحية 3900 (docs/53).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **OpeningStockID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر الداخلي |
| 2 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 3 | Quantity | Currency (كمية) |  | ✔ | `0` | `>=0` |  | الكمية |
| 4 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة الوحدة |
| 5 | TransactionID | Number (Long) |  |  |  |  |  | حركة المخزون المرحّلة – فارغ = لم يُرحَّل بعد |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 7 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |

- المفتاح الأساسي: `OpeningStockID`
- فهرس فريد: `ProductID, WarehouseID`

## TransactionTypes

**أنواع حركات المخزون** – أنواع الحركة وإشارتها: +1 تزيد المخزون، −1 تنقصه، 0 تسوية بالإشارة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **TransactionTypeID** 🔑 | Number (Long) |  | ✔ |  |  |  | رقم النوع |
| 2 | TypeCode | Short Text | 20 | ✔ |  |  |  | رمز النوع |
| 3 | TypeName | Short Text | 50 | ✔ |  |  |  | نوع الحركة |
| 4 | TypeNameEn | Short Text | 50 |  |  |  |  | الاسم بالإنجليزية |
| 5 | Direction | Number (Integer) |  | ✔ |  | `In (-1,0,1)` |  | الاتجاه |
| 6 | IsManual | Yes/No |  |  | `False` |  |  | متاح للإدخال اليدوي |

- المفتاح الأساسي: `TransactionTypeID`
- فهرس فريد: `TypeCode`
- بيانات أساسية: 17 سجل

## InventoryTransactions

**حركة المخزون** – دفتر أستاذ المخزون: الكمية مخزنة بإشارتها، ورصيد أي صنف = مجموع Quantity.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **TransactionID** 🔑 | AutoNumber |  |  |  |  |  | رقم الحركة |
| 2 | TransactionDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الحركة |
| 3 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | المنتج |
| 4 | TransactionTypeID | Number (Long) |  | ✔ |  |  | `TransactionTypes.TransactionTypeID` | نوع الحركة |
| 5 | Quantity | Currency (كمية) |  | ✔ |  | `<>0` |  | الكمية (+/−) |
| 6 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة الوحدة |
| 7 | QuantityAfter | Currency (كمية) |  | ✔ | `0` |  |  | الرصيد بعد الحركة |
| 8 | ReferenceType | Short Text | 20 |  |  |  |  | نوع المستند – SALE, SALES_RETURN, PURCHASE, PURCHASE_RETURN, STOCK_COUNT, MANUAL |
| 9 | ReferenceID | Number (Long) |  |  |  |  |  | رقم المستند الداخلي |
| 10 | ReferenceNumber | Short Text | 20 |  |  |  |  | رقم المستند |
| 11 | EmployeeID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | الموظف |
| 12 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 13 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |
| 14 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |

- المفتاح الأساسي: `TransactionID`
- فهرس عادي: `TransactionDate`
- فهرس عادي: `ReferenceType, ReferenceID`

## StockTransfers

**التحويل بين المخازن** – سند تحويل أصناف من مخزن لآخر: مسودة، ثم «ترحيل» يخصمها من المرسِل بمتوسط التكلفة ويضيفها للمستلم، أو تبقى بالطريق (الحساب 1410) حتى يؤكد المستلم استلامها إذا كان مخزنه يحتاج تأكيد الاستلام (docs/58).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **StockTransferID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | TransferNumber | Short Text | 20 | ✔ |  |  |  | رقم التحويل |
| 3 | TransferDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ التحويل (الترحيل) |
| 4 | FromWarehouseID | Number (Long) |  | ✔ |  |  | `Warehouses.WarehouseID` | من مخزن |
| 5 | ToWarehouseID | Number (Long) |  | ✔ |  |  | `Warehouses.WarehouseID` | إلى مخزن |
| 6 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","SENT","RECEIVED")` |  | الحالة |
| 7 | InTransit | Yes/No |  |  | `False` |  |  | مرّ بالطريق (يحتاج تأكيد الاستلام) |
| 8 | ReceivedAt | Date/Time |  |  |  |  |  | تاريخ الاستلام |
| 9 | ReceivedByID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | استلمه |
| 10 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | أنشأه |
| 11 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 12 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `StockTransferID`
- فهرس فريد: `TransferNumber`
- فهرس عادي: `TransferDate`
- قاعدة تحقق على مستوى الجدول: `[ToWarehouseID]<>[FromWarehouseID]` – المخزن المستلم غير المرسِل

## StockTransferLines

**أسطر التحويل بين المخازن** – الأصناف وكمياتها؛ تكلفة الوحدة متوسط تكلفة الصنف عند الترحيل.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **StockTransferLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر |
| 2 | StockTransferID | Number (Long) |  | ✔ |  |  | `StockTransfers.StockTransferID` | التحويل |
| 3 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 4 | Quantity | Currency (كمية) |  | ✔ |  | `>0` |  | الكمية |
| 5 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة الوحدة |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `StockTransferLineID`
- فهرس عادي: `StockTransferID`

## StockParties

**جهات الصرف والاستلام المخزني** – الجهات التي يُصرف لها من المخزون أو يُستلم منها غير العملاء والموردين: قسم، أو صالة إنتاج، أو الهالك، أو أخرى (docs/59). الحساب فارغ = حساب النوع: القسم 5640، وصالة الإنتاج 1420 تحت التشغيل، والهالك 5250، وأخرى 5900.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **StockPartyID** 🔑 | AutoNumber |  |  |  |  |  | رقم الجهة |
| 2 | PartyCode | Short Text | 20 |  |  |  |  | كود الجهة |
| 3 | PartyName | Short Text | 50 | ✔ |  |  |  | اسم الجهة |
| 4 | PartyNameEn | Short Text | 50 |  |  |  |  | الاسم بالإنجليزية – يظهر في الواجهة الإنجليزية |
| 5 | PartyType | Short Text | 12 | ✔ | `"DEPARTMENT"` | `In ("DEPARTMENT","PRODUCTION","WASTE","OTHER")` |  | النوع |
| 6 | AccountCode | Number (Long) |  |  |  |  | `Accounts.AccountCode` | الحساب (فارغ = حساب النوع) |
| 7 | CostCenterID | Number (Long) |  |  |  |  | `CostCenters.CostCenterID` | مركز التكلفة |
| 8 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 9 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 10 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `StockPartyID`
- فهرس فريد: `PartyName`
- بيانات أساسية: 1 سجل

## StockDocuments

**سندات الصرف والاستلام المخزني** – صرف أصناف من مخزن لجهة، أو استلامها من جهة: مسودة، ثم «ترحيل» يحرك المخزون وينشئ القيد (الصرف بمتوسط التكلفة؛ الاستلام بالتكلفة المدخلة ويعيد حساب المتوسط)، ثم «إلغاء الترحيل» (docs/59).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **StockDocumentID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | DocNumber | Short Text | 20 | ✔ |  |  |  | رقم السند |
| 3 | DocType | Short Text | 10 | ✔ |  | `In ("ISSUE","RECEIPT")` |  | نوع السند |
| 4 | DocDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ السند (الترحيل) |
| 5 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |
| 6 | StockPartyID | Number (Long) |  | ✔ |  |  | `StockParties.StockPartyID` | الجهة |
| 7 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","POSTED")` |  | الحالة |
| 8 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | أنشأه |
| 9 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 10 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `StockDocumentID`
- فهرس فريد: `DocNumber`
- فهرس عادي: `DocDate`

## StockDocumentLines

**أسطر سندات الصرف والاستلام المخزني** – الأصناف وكمياتها؛ تكلفة الصرف متوسط تكلفة الصنف عند الترحيل، وتكلفة الاستلام مدخلة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **StockDocumentLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر |
| 2 | StockDocumentID | Number (Long) |  | ✔ |  |  | `StockDocuments.StockDocumentID` | السند |
| 3 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 4 | Quantity | Currency (كمية) |  | ✔ |  | `>0` |  | الكمية |
| 5 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة الوحدة |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `StockDocumentLineID`
- فهرس عادي: `StockDocumentID`

## StockNotes

**أذونات التسليم والاستلام** – إذن تسليم أصناف لعميل، أو إذن استلامها من مورد (docs/61): مسودة، ثم «ترحيل» يحرك المخزون (التسليم بمتوسط التكلفة على 1430، والاستلام بتكلفته على 2150 ويعيد حساب المتوسط)، ثم «إنشاء الفاتورة» منه فلا يتحرك المخزون مرة ثانية.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **StockNoteID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | NoteNumber | Short Text | 20 | ✔ |  |  |  | رقم الإذن |
| 3 | NoteType | Short Text | 10 | ✔ |  | `In ("DELIVERY","RECEIPT")` |  | نوع الإذن |
| 4 | NoteDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإذن (الترحيل) |
| 5 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |
| 6 | CustomerID | Number (Long) |  |  |  |  | `Customers.CustomerID` | العميل (إذن التسليم) |
| 7 | SupplierID | Number (Long) |  |  |  |  | `Suppliers.SupplierID` | المورد (إذن الاستلام) |
| 8 | SalesOrderID | Number (Long) |  |  |  |  | `SalesOrders.SalesOrderID` | طلبية العميل (إذن تسليم منها) – docs/62: إذن التسليم المنشأ من طلبية |
| 9 | PurchaseOrderID | Number (Long) |  |  |  |  | `PurchaseOrders.PurchaseOrderID` | أمر الشراء (إذن استلام منه) – docs/74: إذن الاستلام المنشأ من أمر شراء |
| 10 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","POSTED","INVOICED")` |  | الحالة |
| 11 | SalesInvoiceID | Number (Long) |  |  |  |  | `SalesInvoices.SalesInvoiceID` | فاتورة البيع الصادرة منه |
| 12 | PurchaseInvoiceID | Number (Long) |  |  |  |  | `PurchaseInvoices.PurchaseInvoiceID` | فاتورة الشراء الصادرة منه |
| 13 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | أنشأه |
| 14 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 15 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `StockNoteID`
- فهرس فريد: `NoteNumber`
- فهرس عادي: `NoteDate`

## StockNoteLines

**أسطر أذونات التسليم والاستلام** – الأصناف وكمياتها وسعرها في الفاتورة؛ تكلفة التسليم متوسط تكلفة الصنف عند الترحيل، وتكلفة الاستلام = سعر الشراء.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **StockNoteLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر |
| 2 | StockNoteID | Number (Long) |  | ✔ |  |  | `StockNotes.StockNoteID` | الإذن |
| 3 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 4 | Quantity | Currency (كمية) |  | ✔ |  | `>0` |  | الكمية |
| 5 | UnitPrice | Currency |  | ✔ | `0` | `>=0` |  | السعر في الفاتورة (البيع، أو الشراء بدون الضريبة) |
| 6 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة الوحدة |
| 7 | SalesOrderLineID | Number (Long) |  |  |  |  | `SalesOrderLines.SalesOrderLineID` | سطر الطلبية الذي يسلّمه |
| 8 | PurchaseOrderLineID | Number (Long) |  |  |  |  | `PurchaseOrderLines.PurchaseOrderLineID` | سطر أمر الشراء الذي يستلمه |
| 9 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `StockNoteLineID`
- فهرس عادي: `StockNoteID`

## SalesOrders

**طلبيات العملاء** – طلبية عميل (docs/62): مسودة، ثم «اعتماد» يحجز الكمية في المخزن فلا تُباع لغيرها، ثم «قيد التجهيز»، ثم التسليم بأذونات التسليم (كليًا أو جزئيًا) ثم فوترتها، أو الإلغاء.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SalesOrderID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | OrderNumber | Short Text | 20 | ✔ |  |  |  | رقم الطلبية |
| 3 | OrderDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الطلبية |
| 4 | CustomerID | Number (Long) |  | ✔ |  |  | `Customers.CustomerID` | العميل |
| 5 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن الذي يسلّم |
| 6 | SalesRepID | Number (Long) |  |  |  |  | `SalesReps.SalesRepID` | المندوب – مندوب العميل، وإلا مندوب المستخدم |
| 7 | RequiredDate | Date/Time (تاريخ) |  |  |  |  |  | تاريخ التسليم المطلوب |
| 8 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","APPROVED","PREPARING","PARTIAL","DELIVERED","INVOICED","CANCELLED","CLOSED")` |  | الحالة |
| 9 | ApprovedAt | Date/Time |  |  |  |  |  | وقت الاعتماد |
| 10 | PreparedAt | Date/Time |  |  |  |  |  | وقت بدء التجهيز |
| 11 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | سجّلها |
| 12 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 13 | ClientRef | Short Text | 40 |  |  |  |  | رقم الطلبية في جهاز المندوب – من تطبيق المندوب (docs/78): يمنع تكرار الطلبية إذا أُعيد إرسالها بعد انقطاع الاتصال |
| 14 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `SalesOrderID`
- فهرس فريد: `OrderNumber`
- فهرس عادي: `OrderDate`
- فهرس عادي: `Status`
- فهرس فريد (يتجاهل الفارغ): `ClientRef`

## Quotations

**عروض الأسعار للعملاء** – عرض سعر لعميل (docs/75): مسودة، ثم «إصدار» بصلاحية حتى تاريخ (تُحسب قيمته وضريبته ويُطبع)، ثم يتحول بضغطة إلى طلبية أو فاتورة بيع، أو يرفضه العميل. العرض الصادر بعد تاريخ صلاحيته «منتهي» ولا يتحول.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **QuotationID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | QuotationNumber | Short Text | 20 | ✔ |  |  |  | رقم العرض |
| 3 | QuoteDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ العرض |
| 4 | CustomerID | Number (Long) |  | ✔ |  |  | `Customers.CustomerID` | العميل |
| 5 | ValidUntil | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | ساري حتى |
| 6 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","ISSUED","ORDERED","INVOICED","REJECTED")` |  | الحالة |
| 7 | IssuedAt | Date/Time |  |  |  |  |  | وقت الإصدار |
| 8 | SubTotal | Currency |  | ✔ | `0` | `>=0` |  | القيمة بدون الضريبة – تُحسب عند الإصدار |
| 9 | Tax | Currency |  | ✔ | `0` | `>=0` |  | ضريبة القيمة المضافة – تُحسب عند الإصدار |
| 10 | TotalAmount | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي شامل الضريبة – تُحسب عند الإصدار |
| 11 | SalesOrderID | Number (Long) |  |  |  |  | `SalesOrders.SalesOrderID` | الطلبية التي تحوّل إليها |
| 12 | SalesInvoiceID | Number (Long) |  |  |  |  | `SalesInvoices.SalesInvoiceID` | فاتورة البيع التي تحوّل إليها |
| 13 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | سجّله |
| 14 | Terms | Short Text | 255 |  |  |  |  | الشروط (الدفع والتسليم) – تُطبع في العرض |
| 15 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 16 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `QuotationID`
- فهرس فريد: `QuotationNumber`
- فهرس عادي: `QuoteDate`
- فهرس عادي: `Status`

## QuotationLines

**أسطر عروض الأسعار** – الأصناف وكمياتها وسعر البيع (بالوحدة الصغرى، والسعر كسعر الصنف: شامل الضريبة أو بدونها حسب الإعدادات). الصافي والضريبة والإجمالي تُحسب عند الإصدار بحساب الفاتورة نفسه.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **QuotationLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر |
| 2 | QuotationID | Number (Long) |  | ✔ |  |  | `Quotations.QuotationID` | عرض السعر |
| 3 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 4 | Quantity | Currency (كمية) |  | ✔ |  | `>0` |  | الكمية |
| 5 | UnitPrice | Currency |  | ✔ | `0` | `>=0` |  | سعر البيع |
| 6 | NetAmount | Currency |  | ✔ | `0` | `>=0` |  | الصافي بدون الضريبة |
| 7 | Tax | Currency |  | ✔ | `0` | `>=0` |  | الضريبة |
| 8 | LineTotal | Currency |  | ✔ | `0` | `>=0` |  | الإجمالي شامل الضريبة |
| 9 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `QuotationLineID`
- فهرس عادي: `QuotationID`

## PurchaseOrders

**أوامر الشراء** – أمر شراء لمورد (docs/74): مسودة (يدويًا أو من اقتراح الشراء)، ثم «اعتماد» فتُحسب كمياته «تحت الطلب»، ثم الاستلام بأذونات الاستلام منه (كليًا أو جزئيًا) ثم فوترتها، أو الإلغاء.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PurchaseOrderID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | OrderNumber | Short Text | 20 | ✔ |  |  |  | رقم أمر الشراء |
| 3 | OrderDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الأمر |
| 4 | SupplierID | Number (Long) |  | ✔ |  |  | `Suppliers.SupplierID` | المورد |
| 5 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن الذي يستلم |
| 6 | ExpectedDate | Date/Time (تاريخ) |  |  |  |  |  | موعد الاستلام المتوقع |
| 7 | Status | Short Text | 10 | ✔ | `"DRAFT"` | `In ("DRAFT","APPROVED","PARTIAL","RECEIVED","INVOICED","CANCELLED","CLOSED")` |  | الحالة |
| 8 | ApprovedAt | Date/Time |  |  |  |  |  | وقت الاعتماد |
| 9 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | سجّله |
| 10 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 11 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `PurchaseOrderID`
- فهرس فريد: `OrderNumber`
- فهرس عادي: `OrderDate`
- فهرس عادي: `Status`

## PurchaseOrderLines

**أسطر أوامر الشراء** – الأصناف وكمياتها وسعر الشراء (بدون الضريبة كفاتورة المشتريات). المستلم = أسطر أذونات الاستلام المرحّلة المرتبطة بالسطر، وتحت الطلب = الكمية ناقص المستلم ما دام الأمر مفتوحًا.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **PurchaseOrderLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر |
| 2 | PurchaseOrderID | Number (Long) |  | ✔ |  |  | `PurchaseOrders.PurchaseOrderID` | أمر الشراء |
| 3 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 4 | Quantity | Currency (كمية) |  | ✔ |  | `>0` |  | الكمية |
| 5 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | سعر الشراء بدون الضريبة |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `PurchaseOrderLineID`
- فهرس عادي: `PurchaseOrderID`

## RepDays

**أيام المندوبين** – يوم بيع المندوب من السيارة (docs/63): يُفتح لمندوب له مخزن سيارة وصندوق عهدة؛ التحميل والتفريغ تحويلات مخزنية، والبيع والمرتجع والتحصيل من مخزن السيارة وصندوق العهدة، ثم التسوية: جرد السيارة وتصفية الصندوق.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RepDayID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | DayNumber | Short Text | 20 | ✔ |  |  |  | رقم اليوم |
| 3 | DayDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | التاريخ |
| 4 | SalesRepID | Number (Long) |  | ✔ |  |  | `SalesReps.SalesRepID` | المندوب |
| 5 | WarehouseID | Number (Long) |  | ✔ |  |  | `Warehouses.WarehouseID` | مخزن السيارة |
| 6 | CashBoxID | Number (Long) |  | ✔ |  |  | `CashBoxes.CashBoxID` | صندوق العهدة |
| 7 | StoreID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن الذي يحمّل منه ويفرّغ فيه |
| 8 | Status | Short Text | 10 | ✔ | `"OPEN"` | `In ("OPEN","SETTLED")` |  | الحالة |
| 9 | OpenedAt | Date/Time |  | ✔ | `Now()` |  |  | وقت الفتح |
| 10 | SettledAt | Date/Time |  |  |  |  |  | وقت التسوية |
| 11 | StockCountID | Number (Long) |  |  |  |  | `StockCounts.StockCountID` | جرد السيارة في التسوية |
| 12 | ClosingID | Number (Long) |  |  |  |  | `CashClosings.ClosingID` | تصفية صندوق العهدة في التسوية |
| 13 | GoodsShortage | Currency |  | ✔ | `0` | `>=0` |  | عجز بضاعة السيارة المحمَّل على المندوب سلفة – صافي فرق جرد السيارة في اليوم إن كان عجزًا وللمندوب مستخدم (docs/66) |
| 14 | AdvanceEmployeeID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | الموظف المحمَّل عليه العجز – مستخدم المندوب (SalesReps.EmployeeID) |
| 15 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | فتحه |
| 16 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 17 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `RepDayID`
- فهرس فريد: `DayNumber`
- فهرس عادي: `DayDate`
- فهرس عادي: `Status`

## RouteStops

**خط سير المندوبين** – أيام زيارة كل عميل لكل مندوب (docs/64): منها تُنشأ خطة زيارات اليوم.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RouteStopID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | SalesRepID | Number (Long) |  | ✔ |  |  | `SalesReps.SalesRepID` | المندوب |
| 3 | CustomerID | Number (Long) |  | ✔ |  |  | `Customers.CustomerID` | العميل |
| 4 | VisitWeekday | Number (Byte) |  | ✔ | `1` | `Between 1 And 7` |  | يوم الزيارة |
| 5 | StopOrder | Number (Integer) |  | ✔ | `0` |  |  | الترتيب في خط السير |
| 6 | IsActive | Yes/No |  |  | `True` |  |  | نشط |
| 7 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 8 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `RouteStopID`
- فهرس فريد: `SalesRepID, CustomerID, VisitWeekday`

## RepVisits

**زيارات المندوبين** – زيارة مندوب لعميل في يوم (docs/64): من خطة اليوم (خط السير) أو خارجها، ونتيجتها: طلبية، أو بيع، أو تحصيل، أو لا شيء، أو المحل مغلق.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RepVisitID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | VisitDate | Date/Time (تاريخ) |  | ✔ | `Date()` |  |  | تاريخ الزيارة |
| 3 | SalesRepID | Number (Long) |  | ✔ |  |  | `SalesReps.SalesRepID` | المندوب |
| 4 | CustomerID | Number (Long) |  | ✔ |  |  | `Customers.CustomerID` | العميل |
| 5 | IsPlanned | Yes/No |  |  | `False` |  |  | من خط السير |
| 6 | StopOrder | Number (Integer) |  | ✔ | `0` |  |  | الترتيب |
| 7 | Result | Short Text | 10 | ✔ | `"PENDING"` | `In ("PENDING","ORDER","SALE","PAYMENT","NO_SALE","CLOSED")` |  | النتيجة |
| 8 | VisitedAt | Date/Time |  |  |  |  |  | وقت تسجيل الزيارة |
| 9 | EmployeeID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | سجّلها |
| 10 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 11 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `RepVisitID`
- فهرس فريد: `VisitDate, SalesRepID, CustomerID`
- فهرس عادي: `SalesRepID`

## RepPrices

**أسعار المندوبين** – قائمة أسعار المندوب (docs/64): سعر بيع خاص لصنف عندما يبيع المندوب (أو يبيع المكتب باسمه).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **RepPriceID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | SalesRepID | Number (Long) |  | ✔ |  |  | `SalesReps.SalesRepID` | المندوب |
| 3 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 4 | UnitPrice | Currency |  | ✔ | `0` | `>=0` |  | سعر البيع للمندوب |
| 5 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `RepPriceID`
- فهرس فريد: `SalesRepID, ProductID`

## SalesOrderLines

**أسطر طلبيات العملاء** – الأصناف وكمياتها وسعر البيع (شامل الضريبة كما في نقطة البيع). المُسلَّم = أسطر أذونات التسليم المرحّلة المرتبطة بالسطر، والمحجوز = الكمية ناقص المُسلَّم ما دامت الطلبية مفتوحة.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **SalesOrderLineID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر |
| 2 | SalesOrderID | Number (Long) |  | ✔ |  |  | `SalesOrders.SalesOrderID` | الطلبية |
| 3 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | الصنف |
| 4 | Quantity | Currency (كمية) |  | ✔ |  | `>0` |  | الكمية المطلوبة |
| 5 | UnitPrice | Currency |  | ✔ | `0` | `>=0` |  | سعر البيع |
| 6 | CreatedAt | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الإنشاء |

- المفتاح الأساسي: `SalesOrderLineID`
- فهرس عادي: `SalesOrderID`

## StockCounts

**جلسات الجرد** – رأس عملية الجرد؛ تبقى مفتوحة حتى الترحيل الذي ينشئ حركات التسوية.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **StockCountID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | CountNumber | Short Text | 20 | ✔ |  |  |  | رقم الجرد |
| 3 | CountDate | Date/Time |  | ✔ | `Now()` |  |  | تاريخ الجرد |
| 4 | CategoryID | Number (Long) |  |  |  |  | `Categories.CategoryID` | تصنيف محدد (اختياري) |
| 5 | Status | Short Text | 10 | ✔ | `"OPEN"` | `In ("OPEN","POSTED","CANCELLED")` |  | الحالة |
| 6 | EmployeeID | Number (Long) |  | ✔ |  |  | `Employees.EmployeeID` | أجراه |
| 7 | PostedAt | Date/Time |  |  |  |  |  | تاريخ الترحيل |
| 8 | PostedByID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | رحّله |
| 9 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |
| 10 | WarehouseID | Number (Long) |  | ✔ | `1` |  | `Warehouses.WarehouseID` | المخزن |

- المفتاح الأساسي: `StockCountID`
- فهرس فريد: `CountNumber`

## StockCountDetails

**تفاصيل الجرد** – الكمية المسجلة والفعلية والفرق لكل صنف في جلسة الجرد.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **StockCountDetailID** 🔑 | AutoNumber |  |  |  |  |  | رقم السطر الداخلي |
| 2 | StockCountID | Number (Long) |  | ✔ |  |  | `StockCounts.StockCountID` | الجرد |
| 3 | ProductID | Number (Long) |  | ✔ |  |  | `Products.ProductID` | المنتج |
| 4 | SystemQuantity | Currency (كمية) |  | ✔ | `0` |  |  | الكمية المسجلة |
| 5 | ActualQuantity | Currency (كمية) |  |  |  | `Is Null Or >=0` |  | الكمية الفعلية |
| 6 | Difference | Currency (كمية) |  | ✔ | `0` |  |  | الفرق – ActualQuantity − SystemQuantity |
| 7 | UnitCost | Currency |  | ✔ | `0` | `>=0` |  | تكلفة الوحدة |
| 8 | DifferenceValue | Currency |  | ✔ | `0` |  |  | قيمة الفرق – سالب = عجز، موجب = زيادة |
| 9 | Notes | Short Text | 255 |  |  |  |  | ملاحظات |

- المفتاح الأساسي: `StockCountDetailID`
- فهرس فريد: `StockCountID, ProductID`

## AuditLog

**سجل العمليات** – سجل التدقيق: الدخول والخروج، وإضافة أي سجل أو تعديله أو حذفه (والحقول في AuditChanges)، وعمليات المستندات والعمليات الحساسة (تجاوز المخزون، تعديل الأسعار، النسخ الاحتياطي).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **LogID** 🔑 | AutoNumber |  |  |  |  |  | رقم السجل |
| 2 | LogDate | Date/Time |  | ✔ | `Now()` |  |  | التاريخ |
| 3 | EmployeeID | Number (Long) |  |  |  |  | `Employees.EmployeeID` | الموظف |
| 4 | ActionType | Short Text | 30 | ✔ |  |  |  | نوع العملية |
| 5 | ObjectName | Short Text | 50 |  |  |  |  | الكائن |
| 6 | RecordID | Short Text | 30 |  |  |  |  | رقم السجل المتأثر |
| 7 | Details | Long Text |  |  |  |  |  | التفاصيل |
| 8 | ComputerName | Short Text | 50 |  |  |  |  | اسم الجهاز |
| 9 | RecordLabel | Short Text | 100 |  |  |  |  | السجل – اسم السجل أو رقمه المقروء (المنتج، رقم المصروف...) |

- المفتاح الأساسي: `LogID`
- فهرس عادي: `LogDate`
- فهرس عادي: `ActionType`

## AuditChanges

**تفاصيل سجل التدقيق** – حقول كل عملية في سجل التدقيق: القيمة قبل وبعد (الإضافة: بعد فقط، الحذف: قبل فقط).

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **ChangeID** 🔑 | AutoNumber |  |  |  |  |  | رقم داخلي |
| 2 | LogID | Number (Long) |  | ✔ |  |  | `AuditLog.LogID` | العملية |
| 3 | LineNo | Number (Integer) |  | ✔ | `0` |  |  | الترتيب |
| 4 | FieldName | Short Text | 64 | ✔ |  |  |  | الحقل |
| 5 | FieldCaption | Short Text | 100 |  |  |  |  | اسم الحقل |
| 6 | OldValue | Short Text | 255 |  |  |  |  | القيمة قبل |
| 7 | NewValue | Short Text | 255 |  |  |  |  | القيمة بعد |

- المفتاح الأساسي: `ChangeID`
- فهرس عادي: `LogID`

## LabelSettings

**إعدادات ملصقات الباركود** – سجل واحد: مقاس الملصق والورق والهوامش، وحجم الباركود، والنصوص أعلاه وأسفله.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **LabelSettingID** 🔑 | Number (Long) |  | ✔ | `1` | `=1` |  | رقم الإعداد |
| 2 | PrinterName | Short Text | 255 |  |  |  |  | طابعة الملصقات – فارغ = الطابعة الافتراضية |
| 3 | LabelWidth | Currency (كمية) |  | ✔ | `38` | `Between 15 And 210` |  | عرض الملصق (مم) |
| 4 | LabelHeight | Currency (كمية) |  | ✔ | `25` | `Between 10 And 297` |  | ارتفاع الملصق (مم) |
| 5 | LabelsAcross | Number (Byte) |  | ✔ | `1` | `Between 1 And 10` |  | عدد الملصقات في الصف |
| 6 | ColumnGap | Currency (كمية) |  | ✔ | `2` | `Between 0 And 50` |  | المسافة بين الأعمدة (مم) |
| 7 | RowGap | Currency (كمية) |  | ✔ | `0` | `Between 0 And 50` |  | المسافة بين الصفوف (مم) |
| 8 | MarginTop | Currency (كمية) |  | ✔ | `0` | `Between 0 And 50` |  | الهامش العلوي (مم) |
| 9 | MarginBottom | Currency (كمية) |  | ✔ | `0` | `Between 0 And 50` |  | الهامش السفلي (مم) |
| 10 | MarginLeft | Currency (كمية) |  | ✔ | `0` | `Between 0 And 50` |  | الهامش الأيسر (مم) |
| 11 | MarginRight | Currency (كمية) |  | ✔ | `0` | `Between 0 And 50` |  | الهامش الأيمن (مم) |
| 12 | BarHeight | Currency (كمية) |  | ✔ | `10` | `Between 3 And 100` |  | ارتفاع الباركود (مم) |
| 13 | BarWidth | Currency (كمية) |  | ✔ | `0.25` | `Between 0.1 And 1` |  | عرض أرفع خط (مم) |
| 14 | TopLine1 | Short Text | 10 | ✔ | `"STORE"` | `In ("NONE","STORE","NAME","PRICE","CODE","BARCODE")` |  | السطر الأول أعلى الباركود |
| 15 | TopLine2 | Short Text | 10 | ✔ | `"NAME"` | `In ("NONE","STORE","NAME","PRICE","CODE","BARCODE")` |  | السطر الثاني أعلى الباركود |
| 16 | BottomLine1 | Short Text | 10 | ✔ | `"BARCODE"` | `In ("NONE","STORE","NAME","PRICE","CODE","BARCODE")` |  | السطر الأول أسفل الباركود |
| 17 | BottomLine2 | Short Text | 10 | ✔ | `"PRICE"` | `In ("NONE","STORE","NAME","PRICE","CODE","BARCODE")` |  | السطر الثاني أسفل الباركود |
| 18 | ShortName | Short Text | 30 |  |  |  |  | الاسم المختصر للمحل – يُطبع إذا اخترت «الاسم المختصر» |
| 19 | FontSize | Number (Byte) |  | ✔ | `7` | `Between 5 And 16` |  | حجم الخط |
| 20 | ScalePrefixes | Short Text | 20 |  |  |  |  | بادئات باركود الميزان – مثل 20,21 (docs/86): باركود من 13 رقمًا يبدأ بإحداها = رمز الصنف ثم الوزن أو السعر؛ فارغ = لا ميزان |
| 21 | ScaleItemDigits | Number (Byte) |  | ✔ | `5` | `Between 4 And 6` |  | عدد أرقام رمز الصنف في باركود الميزان |
| 22 | ScaleValueKind | Short Text | 6 | ✔ | `"WEIGHT"` | `In ("WEIGHT","PRICE")` |  | باركود الميزان يحمل |

- المفتاح الأساسي: `LabelSettingID`
- بيانات أساسية: 1 سجل

## EInvoiceLog

**سجل الفاتورة الإلكترونية** – كل طلب للمنظومة الإلكترونية (هيئة الزكاة والضريبة والجمارك أو مصلحة الضرائب المصرية) ورده: الإرسال والاستعلام وتسجيل الجهاز.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **LogID** 🔑 | AutoNumber |  |  |  |  |  | رقم السجل |
| 2 | LoggedAt | Date/Time |  | ✔ | `Now()` |  |  | الوقت |
| 3 | Country | Short Text | 2 | ✔ |  |  |  | الدولة |
| 4 | DocKind | Short Text | 10 |  |  |  |  | نوع المستند – SALE أو RETURN، فارغ لطلبات الجهاز |
| 5 | DocID | Number (Long) |  |  |  |  |  | رقم المستند الداخلي |
| 6 | DocNumber | Short Text | 30 |  |  |  |  | رقم المستند |
| 7 | Action | Short Text | 20 | ✔ |  |  |  | العملية – SEND، STATUS، TOKEN، ONBOARD... |
| 8 | Endpoint | Short Text | 255 |  |  |  |  | العنوان |
| 9 | HttpStatus | Number (Integer) |  |  | `0` |  |  | رمز الرد |
| 10 | Result | Short Text | 12 | ✔ |  | `In ("OK","WARNING","REJECTED","ERROR","NETWORK")` |  | النتيجة |
| 11 | Message | Short Text | 255 |  |  |  |  | الرسالة |
| 12 | RequestBody | Long Text |  |  |  |  |  | الطلب |
| 13 | ResponseBody | Long Text |  |  |  |  |  | الرد |
| 14 | DurationMs | Number (Long) |  |  | `0` |  |  | المدة (مللي ثانية) |
| 15 | EmployeeID | Number (Long) |  |  |  |  |  | الموظف – بدون علاقة: Employees قريب من حد الفهارس |

- المفتاح الأساسي: `LogID`
- فهرس عادي: `LoggedAt`
- فهرس عادي: `DocKind, DocID`

## OfficeSyncLog

**سجل مهام المكتب** – كل تشغيل لمهام المكتب في Access: تحديث القيود من مستندات الويب ونقاط البيع وتطبيق المندوب، وإرسال الفواتير الإلكترونية المعلّقة ومتابعتها.

| # | الحقل | النوع | الحجم | إلزامي | افتراضي | قاعدة التحقق | يرتبط بـ | الوصف |
|---|---|---|---|---|---|---|---|---|
| 1 | **OfficeSyncLogID** 🔑 | AutoNumber |  |  |  |  |  | رقم السجل |
| 2 | RunAt | Date/Time |  | ✔ | `Now()` |  |  | الوقت |
| 3 | ComputerName | Short Text | 64 |  |  |  |  | الجهاز |
| 4 | RunKind | Short Text | 10 | ✔ | `"MANUAL"` | `In ("AUTO","MANUAL")` |  | طريقة التشغيل |
| 5 | JournalAdded | Number (Long) |  |  | `0` |  |  | قيود جديدة |
| 6 | JournalUpdated | Number (Long) |  |  | `0` |  |  | قيود معدّلة |
| 7 | JournalRemoved | Number (Long) |  |  | `0` |  |  | قيود محذوفة |
| 8 | EInvoicesSent | Number (Long) |  |  | `0` |  |  | فواتير أُرسلت |
| 9 | EInvoicesFailed | Number (Long) |  |  | `0` |  |  | فواتير لم تُرسل |
| 10 | EInvoicesChecked | Number (Long) |  |  | `0` |  |  | فواتير تمت متابعتها |
| 11 | Problem | Short Text | 255 |  |  |  |  | المشكلة – فارغ = تم بلا مشكلة |
| 12 | EmployeeID | Number (Long) |  |  |  |  |  | الموظف – بدون علاقة: Employees قريب من حد الفهارس |

- المفتاح الأساسي: `OfficeSyncLogID`
- فهرس عادي: `RunAt`
