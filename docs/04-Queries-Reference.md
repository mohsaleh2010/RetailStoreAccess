# مرجع الاستعلامات (Queries Reference)

> ملف مُولَّد تلقائيًا من `tools/queries.py` – لا تعدّله يدويًا.

عدد الاستعلامات: **316**. الاستعلامات التي تبدأ بـ `qry` مساعدة تستخدمها الاستعلامات الأخرى؛ البقية تُستخدم مباشرة في التقارير والنماذج. ⭐ = مطلوب بالاسم في البرومبت.

| # | الاستعلام | الوصف | المعاملات |
|---|---|---|---|
| 1 | [`qryLocAccounts1`](#qrylocaccounts1) | Accounts للواجهة الإنجليزية (خطوة 1) |  |
| 2 | [`qryLocAccounts`](#qrylocaccounts) | Accounts بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 3 | [`qryLocPaymentMethods1`](#qrylocpaymentmethods1) | PaymentMethods للواجهة الإنجليزية (خطوة 1) |  |
| 4 | [`qryLocPaymentMethods`](#qrylocpaymentmethods) | PaymentMethods بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 5 | [`qryLocJournalSourceTypes1`](#qrylocjournalsourcetypes1) | JournalSourceTypes للواجهة الإنجليزية (خطوة 1) |  |
| 6 | [`qryLocJournalSourceTypes`](#qrylocjournalsourcetypes) | JournalSourceTypes بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 7 | [`qryLocTransactionTypes1`](#qryloctransactiontypes1) | TransactionTypes للواجهة الإنجليزية (خطوة 1) |  |
| 8 | [`qryLocTransactionTypes`](#qryloctransactiontypes) | TransactionTypes بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 9 | [`qryLocRoles1`](#qrylocroles1) | Roles للواجهة الإنجليزية (خطوة 1) |  |
| 10 | [`qryLocRoles`](#qrylocroles) | Roles بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 11 | [`qryLocPermissions1`](#qrylocpermissions1) | Permissions للواجهة الإنجليزية (خطوة 1) |  |
| 12 | [`qryLocPermissions`](#qrylocpermissions) | Permissions بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 13 | [`qryLocScreens1`](#qrylocscreens1) | Screens للواجهة الإنجليزية (خطوة 1) |  |
| 14 | [`qryLocScreens`](#qrylocscreens) | Screens بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 15 | [`qryLocCategories1`](#qryloccategories1) | Categories للواجهة الإنجليزية (خطوة 1) |  |
| 16 | [`qryLocCategories`](#qryloccategories) | Categories بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 17 | [`qryLocUnits1`](#qrylocunits1) | Units للواجهة الإنجليزية (خطوة 1) |  |
| 18 | [`qryLocUnits`](#qrylocunits) | Units بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 19 | [`qryLocExpenseTypes1`](#qrylocexpensetypes1) | ExpenseTypes للواجهة الإنجليزية (خطوة 1) |  |
| 20 | [`qryLocExpenseTypes`](#qrylocexpensetypes) | ExpenseTypes بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 21 | [`qryLocCustomers1`](#qryloccustomers1) | Customers للواجهة الإنجليزية (خطوة 1) |  |
| 22 | [`qryLocCustomers`](#qryloccustomers) | Customers بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 23 | [`qryLocSuppliers1`](#qrylocsuppliers1) | Suppliers للواجهة الإنجليزية (خطوة 1) |  |
| 24 | [`qryLocSuppliers`](#qrylocsuppliers) | Suppliers بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 25 | [`qryLocCashBoxes1`](#qryloccashboxes1) | CashBoxes للواجهة الإنجليزية (خطوة 1) |  |
| 26 | [`qryLocCashBoxes`](#qryloccashboxes) | CashBoxes بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 27 | [`qryLocWarehouses1`](#qrylocwarehouses1) | Warehouses للواجهة الإنجليزية (خطوة 1) |  |
| 28 | [`qryLocWarehouses`](#qrylocwarehouses) | Warehouses بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 29 | [`qryLocStockParties1`](#qrylocstockparties1) | StockParties للواجهة الإنجليزية (خطوة 1) |  |
| 30 | [`qryLocStockParties`](#qrylocstockparties) | StockParties بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 31 | [`qryLocBanks1`](#qrylocbanks1) | Banks للواجهة الإنجليزية (خطوة 1) |  |
| 32 | [`qryLocBanks`](#qrylocbanks) | Banks بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 33 | [`qryLocCostCenters1`](#qryloccostcenters1) | CostCenters للواجهة الإنجليزية (خطوة 1) |  |
| 34 | [`qryLocCostCenters`](#qryloccostcenters) | CostCenters بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 35 | [`qryLocSalesReps1`](#qrylocsalesreps1) | SalesReps للواجهة الإنجليزية (خطوة 1) |  |
| 36 | [`qryLocSalesReps`](#qrylocsalesreps) | SalesReps بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 37 | [`qryLocPriceLists1`](#qrylocpricelists1) | PriceLists للواجهة الإنجليزية (خطوة 1) |  |
| 38 | [`qryLocPriceLists`](#qrylocpricelists) | PriceLists بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 39 | [`qryLocCurrencies1`](#qryloccurrencies1) | Currencies للواجهة الإنجليزية (خطوة 1) |  |
| 40 | [`qryLocCurrencies`](#qryloccurrencies) | Currencies بالأسماء الإنجليزية (الواجهة الإنجليزية) |  |
| 41 | [`qrySalesDocuments`](#qrysalesdocuments) | مستندات البيع: الفواتير (+) والمرتجعات (−) بقيم موقّعة |  |
| 42 | [`qrySalesLineItems`](#qrysaleslineitems) | أسطر البيع والمرتجعات مع التكلفة (أساس تحليل المنتجات والأرباح) |  |
| 43 | [`qrySalesLinesInPeriod`](#qrysaleslinesinperiod) | أسطر البيع والمرتجعات داخل الفترة | `PeriodStart`, `PeriodEnd` |
| 44 | [`DailySalesQuery`](#dailysalesquery) ⭐ | المبيعات اليومية: عدد الفواتير والمرتجعات والصافي والنقدي والآجل |  |
| 45 | [`qrySalesMonthlyDocs`](#qrysalesmonthlydocs) | تجميع شهري لمستندات البيع |  |
| 46 | [`qrySalesMonthlyCost`](#qrysalesmonthlycost) | تكلفة البضاعة المباعة شهريًا |  |
| 47 | [`MonthlySalesQuery`](#monthlysalesquery) ⭐ | المبيعات الشهرية مع التكلفة ومجمل الربح |  |
| 48 | [`SalesByPeriodQuery`](#salesbyperiodquery) | فواتير ومرتجعات البيع خلال فترة مع العميل والكاشير | `PeriodStart`, `PeriodEnd` |
| 49 | [`SalesByProductQuery`](#salesbyproductquery) | المبيعات حسب المنتج خلال فترة (كمية، صافي، تكلفة، ربح) | `PeriodStart`, `PeriodEnd` |
| 50 | [`BestSellingProductsQuery`](#bestsellingproductsquery) ⭐ | أفضل المنتجات مبيعًا خلال فترة (حسب صافي الكمية) | `PeriodStart`, `PeriodEnd` |
| 51 | [`SalesByCategoryQuery`](#salesbycategoryquery) | المبيعات حسب التصنيف خلال فترة (للرسم الدائري) | `PeriodStart`, `PeriodEnd` |
| 52 | [`LeastSellingProductsQuery`](#leastsellingproductsquery) | أقل المنتجات مبيعًا خلال فترة (تشمل المنتجات التي لم تُبع) | `PeriodStart`, `PeriodEnd` |
| 53 | [`qryPurchaseDocuments`](#qrypurchasedocuments) | مستندات الشراء: الفواتير (+) والمرتجعات (−) |  |
| 54 | [`PurchasesQuery`](#purchasesquery) | فواتير ومرتجعات الشراء خلال فترة مع المورد | `PeriodStart`, `PeriodEnd` |
| 55 | [`qryProductLedger`](#qryproductledger) | رصيد كل منتج من دفتر حركة المخزون |  |
| 56 | [`qryWarehouseStock`](#qrywarehousestock) | رصيد كل منتج في كل مخزن من دفتر حركة المخزون (docs/57) |  |
| 57 | [`StockByWarehouseQuery`](#stockbywarehousequery) | أرصدة الأصناف لكل مخزن: الكمية والقيمة بمتوسط التكلفة |  |
| 58 | [`qryProductLastSale`](#qryproductlastsale) | تاريخ آخر بيع لكل منتج |  |
| 59 | [`StockBalanceQuery`](#stockbalancequery) ⭐ | المخزون الحالي: الكمية والقيمة بالتكلفة وبسعر البيع ومطابقتها مع الحركات |  |
| 60 | [`LowStockQuery`](#lowstockquery) ⭐ | المنتجات منخفضة المخزون: CurrentQuantity <= MinimumQuantity |  |
| 61 | [`ProductMovementQuery`](#productmovementquery) | حركة منتج خلال فترة مع رصيد أول المدة (الرصيد التراكمي في التقرير) | `PeriodStart`, `PeriodEnd`, `ProductID` |
| 62 | [`qryStockMoveParty`](#qrystockmoveparty) | الجهة الأخرى لكل حركة مخزون: العميل، أو المورد، أو جهة السند، أو المخزن الآخر في التحويل |  |
| 63 | [`ItemCardQuery`](#itemcardquery) | كارت الصنف: رصيد أول المدة بالكمية والقيمة، ثم كل حركة في مخزن (أو كل المخازن) خلال فترة | `PeriodStart`, `PeriodEnd`, `ProductID`, `WarehouseID` |
| 64 | [`StockValueByWarehouseQuery`](#stockvaluebywarehousequery) | تقييم المخزون لكل مخزن: عدد الأصناف والكمية والقيمة بالتكلفة وبسعر البيع |  |
| 65 | [`StockCountDiffQuery`](#stockcountdiffquery) | فروقات الجرد المرحّلة لكل مخزن: العجز والزيادة وقيمتهما كما رُحّلت |  |
| 66 | [`SlowMovingProductsQuery`](#slowmovingproductsquery) ⭐ | المنتجات غير المتحركة: لها رصيد ولم تُبع منذ عدد الأيام المحدد في الإعدادات |  |
| 67 | [`StockByCategoryQuery`](#stockbycategoryquery) | المخزون حسب التصنيف: عدد المنتجات والكمية والقيمة |  |
| 68 | [`StockCountQuery`](#stockcountquery) | تفاصيل جلسات الجرد: الكمية المسجلة والفعلية والفرق وقيمته |  |
| 69 | [`qryCustomerOpening`](#qrycustomeropening) | الرصيد الافتتاحي لكل عميل بتاريخ بدء التشغيل |  |
| 70 | [`qrySupplierOpening`](#qrysupplieropening) | الرصيد الافتتاحي لكل مورد بتاريخ بدء التشغيل |  |
| 71 | [`qryOpeningAccountLines`](#qryopeningaccountlines) | الأرصدة الافتتاحية للحسابات العامة بتاريخ بدء التشغيل (لا شيء قبل حفظ التاريخ) |  |
| 72 | [`qryOpeningTotals`](#qryopeningtotals) | حساب إجمالي الأرصدة الافتتاحية (3900): مدينه ودائنه حسب مصدر الرصيد |  |
| 73 | [`qryCustomerLedger`](#qrycustomerledger) | دفتر حساب العملاء: مدين (عليه) / دائن (له) |  |
| 74 | [`qryCustomerLedgerTotals`](#qrycustomerledgertotals) | مجاميع حساب كل عميل |  |
| 75 | [`CustomerBalanceQuery`](#customerbalancequery) ⭐ | رصيد كل عميل محسوبًا من الحركات (موجب = عليه للمحل) |  |
| 76 | [`CustomersWithDebtQuery`](#customerswithdebtquery) | العملاء الذين عليهم مبالغ مستحقة |  |
| 77 | [`CustomerStatementQuery`](#customerstatementquery) | كشف حساب عميل لفترة: رصيد سابق ثم الحركات | `PeriodStart`, `PeriodEnd`, `CustomerID` |
| 78 | [`qrySupplierLedger`](#qrysupplierledger) | دفتر حساب الموردين: دائن (للمورد) / مدين (سُدِّد له) |  |
| 79 | [`qrySupplierLedgerTotals`](#qrysupplierledgertotals) | مجاميع حساب كل مورد |  |
| 80 | [`SupplierBalanceQuery`](#supplierbalancequery) ⭐ | رصيد كل مورد محسوبًا من الحركات (موجب = مستحق للمورد) |  |
| 81 | [`qrySupplierFxMoves`](#qrysupplierfxmoves) | حركات أرصدة الموردين بعملة كل مستند (الرصيد الافتتاحي والشيكات بعملة البرنامج) |  |
| 82 | [`qryLatestRateDates`](#qrylatestratedates) | تاريخ آخر سعر لكل عملة |  |
| 83 | [`qryLatestRates`](#qrylatestrates) | آخر معامل لكل عملة |  |
| 84 | [`qrySupplierFxTotals`](#qrysupplierfxtotals) | رصيد كل مورد بكل عملة |  |
| 85 | [`SupplierFxBalanceQuery`](#supplierfxbalancequery) | أرصدة الموردين بالعملات الأجنبية: بالدفاتر، وبآخر سعر، وفرق العملة غير المحقق |  |
| 86 | [`SupplierStatementQuery`](#supplierstatementquery) | كشف حساب مورد لفترة: رصيد سابق ثم الحركات | `PeriodStart`, `PeriodEnd`, `SupplierID` |
| 87 | [`qryCustomerAllocSums`](#qrycustomerallocsums) | مجموع ما رُبط من كل سند بالفواتير |  |
| 88 | [`qryCustomerPaymentFree`](#qrycustomerpaymentfree) | سندات القبض: المربوط بالفواتير والباقي غير المربوط |  |
| 89 | [`qryCustomerInvoiceAlloc`](#qrycustomerinvoicealloc) | مجموع ما رُبط بكل فاتورة من السندات |  |
| 90 | [`qryCustomerInvoiceReturns`](#qrycustomerinvoicereturns) | مرتجعات كل فاتورة المخصومة من رصيد الحساب |  |
| 91 | [`qryCustomerInvoiceFree`](#qrycustomerinvoicefree) | الفواتير الآجلة: المتبقي وما رُبط بها وما يمكن ربطه |  |
| 92 | [`qrySupplierAllocSums`](#qrysupplierallocsums) | مجموع ما رُبط من كل سند بالفواتير |  |
| 93 | [`qrySupplierPaymentFree`](#qrysupplierpaymentfree) | سندات الصرف: المربوط بالفواتير والباقي غير المربوط |  |
| 94 | [`qrySupplierInvoiceAlloc`](#qrysupplierinvoicealloc) | مجموع ما رُبط بكل فاتورة من السندات |  |
| 95 | [`qrySupplierInvoiceReturns`](#qrysupplierinvoicereturns) | مرتجعات كل فاتورة المخصومة من رصيد الحساب |  |
| 96 | [`qrySupplierInvoiceFree`](#qrysupplierinvoicefree) | الفواتير الآجلة: المتبقي وما رُبط بها وما يمكن ربطه |  |
| 97 | [`qryAgingDebits`](#qryagingdebits) | المستحق على كل عميل وللمورد بالمستند: الفواتير الآجلة والرصيد الافتتاحي |  |
| 98 | [`qryAgingCredits`](#qryagingcredits) | ما يسدد المستحق: المرتجعات (على فاتورتها أولًا) والسندات والرصيد الافتتاحي الدائن |  |
| 99 | [`qryAgingAllocations`](#qryagingallocations) | ربط السندات بالفواتير (ومنها السند المسجل عن فاتورة قبل الربط) |  |
| 100 | [`qryInstallmentUpTo`](#qryinstallmentupto) | كل قسط ومجموع الأقساط حتى هو في جدوله (docs/115) |  |
| 101 | [`qryInstallmentPlanPaid`](#qryinstallmentplanpaid) | المسدَّد من كل جدول أقساط: ما رُبط بفاتورته من سندات القبض ومرتجعاتها (docs/115) |  |
| 102 | [`qryInstallmentStatus`](#qryinstallmentstatus) | كل قسط: المسدَّد منه والباقي، والمسدَّد يسدد الأقساط بترتيبها (docs/115) |  |
| 103 | [`qryInstallmentPlanDue`](#qryinstallmentplandue) | لكل جدول أقساط: المتأخر وعدد أقساطه وأقرب استحقاق باقٍ (docs/115) |  |
| 104 | [`InstallmentPlanQuery`](#installmentplanquery) | جداول الأقساط: الفاتورة والعميل والمسدَّد والباقي والمتأخر وحالة كل جدول (docs/115) |  |
| 105 | [`InstallmentScheduleQuery`](#installmentschedulequery) | الأقساط الباقية: المتأخرة والمستحقة اليوم والقادمة، والمسدَّد من كل قسط (docs/115) |  |
| 106 | [`InstallmentLateQuery`](#installmentlatequery) | الأقساط المتأخرة: ما فات استحقاقه ولم يُسدَّد كله (docs/115) |  |
| 107 | [`qryLoyaltyReturns`](#qryloyaltyreturns) | مجموع مرتجعات كل فاتورة بيع (لنقاط الولاء، docs/118) |  |
| 108 | [`qryLoyaltyBalance`](#qryloyaltybalance) | رصيد نقاط كل عميل: المكتسب والمستبدل والتعديلات (docs/118) |  |
| 109 | [`LoyaltyBalanceQuery`](#loyaltybalancequery) | أرصدة نقاط الولاء للعملاء وقيمتها (docs/118) |  |
| 110 | [`GiftCardQuery`](#giftcardquery) | بطاقات الهدايا: القيمة والمستعمل والرصيد الباقي (docs/118) |  |
| 111 | [`qrySerialSaleLines`](#qryserialsalelines) | قطع كل صنف يُتتبع بالرقم التسلسلي في كل فاتورة بيع (docs/119) |  |
| 112 | [`qrySerialSoldCount`](#qryserialsoldcount) | عدد الأرقام التسلسلية المربوطة بكل صنف في كل فاتورة بيع (docs/119) |  |
| 113 | [`SerialsMissingQuery`](#serialsmissingquery) | فواتير بيع لأصناف تُتتبع بالرقم التسلسلي لم تُربط كل قطعها بأرقام (docs/119) |  |
| 114 | [`SerialListQuery`](#seriallistquery) | الأرقام التسلسلية: الحالة والفاتورة والعميل ونهاية الضمان (docs/119) |  |
| 115 | [`SerialRepairQuery`](#serialrepairquery) | طلبات الصيانة: القطعة والعميل والضمان والحالة والتكلفة (docs/119) |  |
| 116 | [`VariantStockQuery`](#variantstockquery) | أرصدة المقاسات والألوان لكل موديل وسعرها (docs/120) |  |
| 117 | [`qryBatchBalance`](#qrybatchbalance) | رصيد كل تشغيلة = مجموع حركاتها (docs/121) |  |
| 118 | [`qryBatchState`](#qrybatchstate) | التشغيلات برصيدها والأيام الباقية حتى الانتهاء وأيام تنبيه الصنف (docs/121) |  |
| 119 | [`BatchListQuery`](#batchlistquery) | التشغيلات: الصنف والمخزن والرصيد وتاريخ الانتهاء وحالته (docs/121) |  |
| 120 | [`BatchStockQuery`](#batchstockquery) | التشغيلات التي لها رصيد، الأقرب انتهاءً أولًا لكل صنف (docs/121) |  |
| 121 | [`NearExpiryQuery`](#nearexpiryquery) | تشغيلات برصيد انتهت أو تنتهي خلال أيام التنبيه، الأقرب انتهاءً أولًا (docs/121) |  |
| 122 | [`qryBatchFirstReceived`](#qrybatchfirstreceived) | أول استلام لتشغيلات كل صنف في كل مخزن: البيع قبله لا يؤخذ من تشغيلة (docs/121) |  |
| 123 | [`qryBatchSaleTaken`](#qrybatchsaletaken) | ما أخذه كل سطر بيع من التشغيلات (docs/121) |  |
| 124 | [`qryBatchSaleLines`](#qrybatchsalelines) | أسطر بيع الأصناف المتتبعة بالتشغيلة منذ أول استلام في مخزن الفاتورة: القطع وما أُخذ (docs/121) |  |
| 125 | [`qryBatchReturnBack`](#qrybatchreturnback) | ما عاد للتشغيلات من كل سطر مرتجع بيع (docs/121) |  |
| 126 | [`BatchMoveQuery`](#batchmovequery) | حركات التشغيلات بنوعها ومستندها: فاتورة البيع أو المرتجع أو سند الإتلاف (docs/121) |  |
| 127 | [`BatchesMissingQuery`](#batchesmissingquery) | مبيعات أصناف متتبعة بالتشغيلة لم تؤخذ كل قطعها من تشغيلة سارية (docs/121) |  |
| 128 | [`qryLandedCostStock`](#qrylandedcoststock) | ما أضافته تكاليف الاستيراد لقيمة المخزون في كل مخزن: حركتا تعديل التكلفة (docs/122) |  |
| 129 | [`qryLandedCostStockTotal`](#qrylandedcoststocktotal) | ما أضافه كل مستند تكاليف استيراد لقيمة المخزون (docs/122) |  |
| 130 | [`LandedCostListQuery`](#landedcostlistquery) | مستندات تكاليف الاستيراد: فاتورة الشراء ومورد الخدمة والطريقة والحالة والمبالغ (docs/122) |  |
| 131 | [`LandedCostChargeQuery`](#landedcostchargequery) | بنود تكاليف الاستيراد بنوعها (docs/122) |  |
| 132 | [`LandedCostLineQuery`](#landedcostlinequery) | توزيع تكاليف الاستيراد على أصناف فاتورة الشراء: النصيب ونصيب القطعة وأثره على متوسط التكلفة (docs/122) |  |
| 133 | [`LandedCostReportQuery`](#landedcostreportquery) | تكاليف الاستيراد المرحَّلة خلال فترة مع فاتورة الشراء ومورد الخدمة (docs/122) | `PeriodStart`, `PeriodEnd` |
| 134 | [`LandedCostItemsQuery`](#landedcostitemsquery) | أثر تكاليف الاستيراد المرحَّلة على تكلفة كل صنف خلال فترة (docs/122) | `PeriodStart`, `PeriodEnd` |
| 135 | [`ProductComponentQuery`](#productcomponentquery) | مكونات كل صنف مجمَّع: الكمية لقطعة ومتوسط تكلفة المكوّن وتكلفته التقديرية ورصيده (docs/123) |  |
| 136 | [`AssemblyListQuery`](#assemblylistquery) | أوامر التجميع: الصنف والكمية والمخزن والحالة وتكلفة المكونات وتكلفة القطعة (docs/123) |  |
| 137 | [`AssemblyLineQuery`](#assemblylinequery) | مكونات كل أمر تجميع: الكمية لقطعة والكمية المصروفة وتكلفتها (docs/123) |  |
| 138 | [`AssemblyReportQuery`](#assemblyreportquery) | أوامر التجميع المرحَّلة خلال فترة: الصنف والكمية وتكلفة المكونات وتكلفة القطعة (docs/123) | `PeriodStart`, `PeriodEnd` |
| 139 | [`qryEmployeeDocState`](#qryemployeedocstate) | وثائق الموظفين بنوعها والأيام الباقية حتى الانتهاء وحالتها بأيام التنبيه في الإعدادات (docs/124) |  |
| 140 | [`EmployeeDocQuery`](#employeedocquery) | وثائق الموظفين: الموظف والنوع والرقم والإصدار والانتهاء وحالتها (docs/124) |  |
| 141 | [`ContractListQuery`](#contractlistquery) | عقود الموظفين: النوع والمدة وفترة التجربة والراتب والحالة والأيام الباقية (docs/124) |  |
| 142 | [`HrExpiringQuery`](#hrexpiringquery) | الوثائق والعقود المنتهية أو التي تنتهي خلال أيام التنبيه، ونهاية فترة التجربة، للموظفين النشطين (docs/124) |  |
| 143 | [`AttendanceListQuery`](#attendancelistquery) | الحضور والانصراف: يوم كل موظف وحالته ووقتاه ودقائق العمل والتأخير والانصراف المبكر والإضافي (docs/124) |  |
| 144 | [`AttendanceSummaryQuery`](#attendancesummaryquery) | ملخص الحضور لكل موظف خلال فترة: أيام الحضور والغياب والإجازة ودقائق التأخير والإضافي وساعات العمل (docs/124) | `PeriodStart`, `PeriodEnd` |
| 145 | [`ApprovalRuleQuery`](#approvalrulequery) | مستويات الاعتماد: النوع والمستوى وحد المبلغ ودور المعتمِد (docs/125) |  |
| 146 | [`ApprovalListQuery`](#approvallistquery) | طلبات الاعتماد: النوع والمستند والمبلغ وصاحب الطلب والحالة والدور الذي ينتظر قراره (docs/125) |  |
| 147 | [`ApprovalStepQuery`](#approvalstepquery) | مستويات كل طلب اعتماد: الدور والقرار ومن قرره ومتى والتعليق (docs/125) |  |
| 148 | [`ApprovalReportQuery`](#approvalreportquery) | طلبات الاعتماد خلال فترة: النوع والمستند والمبلغ وصاحب الطلب والحالة وأين استُعمل (docs/125) | `PeriodStart`, `PeriodEnd` |
| 149 | [`AttachmentListQuery`](#attachmentlistquery) | المرفقات: نوع المستند ورقمه أو اسم صاحبه، واسم الملف وحجمه ووصفه ومن أضافه ومتى، بلا محتوى الملف (docs/126) |  |
| 150 | [`AttachmentReportQuery`](#attachmentreportquery) | المرفقات المضافة خلال فترة: نوع المستند ورقمه واسم الملف وحجمه ومن أضافه ومتى (docs/126) | `PeriodStart`, `PeriodEnd` |
| 151 | [`MessageListQuery`](#messagelistquery) | رسائل العملاء: النوع والقناة والعميل والجوال والمستند والنص والحالة ومن أضافها وأرسلها (docs/127) |  |
| 152 | [`MessageReportQuery`](#messagereportquery) | رسائل العملاء المضافة خلال فترة: النوع والقناة والعميل والجوال والمستند والحالة ووقت الإرسال (docs/127) | `PeriodStart`, `PeriodEnd` |
| 153 | [`ExpensesQuery`](#expensesquery) | المصروفات خلال فترة | `PeriodStart`, `PeriodEnd` |
| 154 | [`ExpensesByTypeQuery`](#expensesbytypequery) | المصروفات مجمّعة حسب النوع خلال فترة | `PeriodStart`, `PeriodEnd` |
| 155 | [`qryProfitSales`](#qryprofitsales) | صافي المبيعات وتكلفتها خلال الفترة | `PeriodStart`, `PeriodEnd` |
| 156 | [`qryProfitAdjustments`](#qryprofitadjustments) | قيمة فروقات المخزون (جرد، إضافة، خصم) خلال الفترة | `PeriodStart`, `PeriodEnd` |
| 157 | [`qryProfitExpenses`](#qryprofitexpenses) | المصروفات (بدون ضريبة) خلال الفترة | `PeriodStart`, `PeriodEnd` |
| 158 | [`ProfitQuery`](#profitquery) ⭐ | الأرباح: صافي المبيعات − التكلفة = مجمل الربح؛ ثم ± فروقات المخزون − المصروفات = صافي الربح | `PeriodStart`, `PeriodEnd` |
| 159 | [`qryVatOutput`](#qryvatoutput) | ضريبة المخرجات (المبيعات ناقص المرتجعات) | `PeriodStart`, `PeriodEnd` |
| 160 | [`qryVatInputPurchases`](#qryvatinputpurchases) | ضريبة المدخلات من المشتريات (ناقص المرتجعات) | `PeriodStart`, `PeriodEnd` |
| 161 | [`qryVatInputExpenses`](#qryvatinputexpenses) | ضريبة المدخلات من المصروفات | `PeriodStart`, `PeriodEnd` |
| 162 | [`VatSummaryQuery`](#vatsummaryquery) | ملخص ضريبة القيمة المضافة للفترة (للإقرار الضريبي) | `PeriodStart`, `PeriodEnd` |
| 163 | [`qryVatReturnLines`](#qryvatreturnlines) | أسطر الإقرار الضريبي: المبيعات والمشتريات والمصروفات بفئتها الضريبية |  |
| 164 | [`qryVatReturnTotals`](#qryvatreturntotals) | خانات الإقرار الضريبي للفترة محسوبة من المستندات (صف واحد) | `PeriodStart`, `PeriodEnd` |
| 165 | [`qryVatReturnHead`](#qryvatreturnhead) | الإقرار الضريبي المختار | `VatReturnID` |
| 166 | [`VatReturnQuery`](#vatreturnquery) | إقرار ضريبة القيمة المضافة بخانات نموذج الهيئة (1 إلى 16) | `VatReturnID` |
| 167 | [`VatReturnQueryEG`](#vatreturnqueryeg) | إقرار ضريبة القيمة المضافة المصري (نموذج 10) بنفس أرقام الإقرار | `VatReturnID` |
| 168 | [`DashboardQuery`](#dashboardquery) | مؤشرات لوحة التحكم في سجل واحد (اليوم، الشهر، الأرصدة، المخزون) | `DashDay`, `DashMonth`, `DashEnd` |
| 169 | [`qryRepDocs`](#qryrepdocs) | عمليات المندوبين: صافي المبيعات بدون الضريبة والتحصيل |  |
| 170 | [`qryRepPeriodTotals`](#qryrepperiodtotals) | مبيعات وتحصيل كل مندوب في الفترة | `PeriodStart`, `PeriodEnd` |
| 171 | [`qryRepTargetTotals`](#qryreptargettotals) | أهداف كل مندوب في أشهر الفترة | `PeriodStart`, `PeriodEnd` |
| 172 | [`qryRepCommissionPaid`](#qryrepcommissionpaid) | ما صُرف لكل مندوب من عمولاته (سندات صرف النقدية) |  |
| 173 | [`qryRepCommissionPosted`](#qryrepcommissionposted) | العمولات المرحَّلة لكل مندوب |  |
| 174 | [`RepPerformanceQuery`](#repperformancequery) | أداء المندوبين في الفترة: المبيعات والتحصيل والهدف والإنجاز والعمولة المتوقعة | `PeriodStart`, `PeriodEnd` |
| 175 | [`RepCustomersQuery`](#repcustomersquery) | عملاء كل مندوب وأرصدتهم |  |
| 176 | [`RepCommissionBalanceQuery`](#repcommissionbalancequery) | العمولات المستحقة لكل مندوب: المرحَّل والمصروف والباقي |  |
| 177 | [`CommissionSheetQuery`](#commissionsheetquery) | مسير العمولات المختار بأسطر المندوبين | `CommissionRunID` |
| 178 | [`qryIndicatorLines`](#qryindicatorlines) | أسطر القيود مع مجموعة الحساب (المستوى 2) لحساب المؤشرات المالية |  |
| 179 | [`FinancialIndicatorsQuery`](#financialindicatorsquery) | المؤشرات المالية (صف واحد): هامش الربح، دوران المخزون، فترة التحصيل، السيولة | `IndEnd`, `IndMonth`, `IndPrevMonth`, `IndYear`, `Ind90` |
| 180 | [`qryDashboardTopProducts`](#qrydashboardtopproducts) | صافي الكمية المباعة لكل منتج منذ بداية الشهر (لوحة التحكم) | `DashMonth`, `DashEnd` |
| 181 | [`qryEInvoiceDocs`](#qryeinvoicedocs) | مستندات البيع وحالة الفاتورة الإلكترونية (الفواتير والمرتجعات) |  |
| 182 | [`EInvoiceReportQuery`](#einvoicereportquery) | تقرير مستندات الفاتورة الإلكترونية: الحالة ومجموعتها والمبلغ بإشارته |  |
| 183 | [`qrySalesDocPrint`](#qrysalesdocprint) | بيانات طباعة فواتير البيع والإشعارات الدائنة (سطر لكل صنف) |  |
| 184 | [`qryPurchaseDocPrint`](#qrypurchasedocprint) | بيانات طباعة فواتير الشراء ومرتجعاتها (سطر لكل صنف) |  |
| 185 | [`qryVoucherPrint`](#qryvoucherprint) | بيانات طباعة سندات القبض (من العملاء) وسندات الصرف (للموردين) |  |
| 186 | [`qryCashMovements`](#qrycashmovements) | كل حركات النقدية في الخزينة والصناديق: داخل (+) وخارج (−) |  |
| 187 | [`qryCashBoxTotals`](#qrycashboxtotals) | إجمالي الداخل والخارج لكل صندوق |  |
| 188 | [`CashBoxBalanceQuery`](#cashboxbalancequery) | أرصدة الخزينة والصناديق الآن |  |
| 189 | [`CashStatementQuery`](#cashstatementquery) | حركة الخزينة / الصندوق لفترة: رصيد أول المدة ثم الحركات (0 = كل الصناديق) | `PeriodStart`, `PeriodEnd`, `CashBoxID` |
| 190 | [`qryCashDays`](#qrycashdays) | مقبوضات ومدفوعات كل يوم داخل الفترة | `PeriodStart`, `PeriodEnd`, `CashBoxID` |
| 191 | [`qryCashDayOpening`](#qrycashdayopening) | رصيد أول كل يوم من أيام الحركة (كل الحركات قبل ذلك اليوم) | `PeriodStart`, `PeriodEnd`, `CashBoxID` |
| 192 | [`CashDailyQuery`](#cashdailyquery) | حركة الخزينة اليومية: رصيد أول اليوم والمقبوضات والمدفوعات ورصيد آخر اليوم | `PeriodStart`, `PeriodEnd`, `CashBoxID` |
| 193 | [`qryCashBoxMoves`](#qrycashboxmoves) | حركات النقدية داخل الفترة لكل صندوق، بيومها | `PeriodStart`, `PeriodEnd`, `CashBoxID` |
| 194 | [`qryCashBoxDays`](#qrycashboxdays) | أيام الحركة لكل صندوق داخل الفترة | `PeriodStart`, `PeriodEnd`, `CashBoxID` |
| 195 | [`qryCashBoxDayOpening`](#qrycashboxdayopening) | رصيد أول كل يوم لكل صندوق (كل حركاته قبل ذلك اليوم) | `PeriodStart`, `PeriodEnd`, `CashBoxID` |
| 196 | [`qryCashBoxDayClosings`](#qrycashboxdayclosings) | تصفيات الكاشير لكل صندوق في كل يوم: عددها والنقدية بالعدّ والفرق |  |
| 197 | [`CashDayBookQuery`](#cashdaybookquery) | يومية الصندوق التفصيلية: لكل صندوق ويوم رصيد أول اليوم ثم المقبوضات ثم المصروفات | `PeriodStart`, `PeriodEnd`, `CashBoxID` |
| 198 | [`CashClosingsQuery`](#cashclosingsquery) | تصفيات يومية الكاشير خلال فترة (0 = كل الصناديق) | `PeriodStart`, `PeriodEnd`, `CashBoxID` |
| 199 | [`qryCashClosingPrint`](#qrycashclosingprint) | بيانات طباعة تصفية الكاشير |  |
| 200 | [`qryCashVoucherPrint`](#qrycashvoucherprint) | بيانات طباعة سندات قبض وصرف وتحويل النقدية |  |
| 201 | [`qrySaleCost`](#qrysalecost) | تكلفة كل فاتورة بيع |  |
| 202 | [`qryReturnCost`](#qryreturncost) | تكلفة ما عاد للمخزون من كل مرتجع بيع |  |
| 203 | [`qryStockCountValue`](#qrystockcountvalue) | قيمة فروقات كل جرد مُرحّل |  |
| 204 | [`qryStockTransferValue`](#qrystocktransfervalue) | قيمة كل تحويل بين المخازن بتكلفة الترحيل |  |
| 205 | [`qryStockNoteValue`](#qrystocknotevalue) | قيمة كل إذن تسليم أو استلام بتكلفته |  |
| 206 | [`qryInvoicedNotes`](#qryinvoicednotes) | الأذونات التي صدرت منها فواتير: فاتورة البيع أو الشراء وقيمة الإذن |  |
| 207 | [`NotesNotInvoicedQuery`](#notesnotinvoicedquery) | أذونات التسليم والاستلام المرحّلة التي لم تصدر فواتيرها بعد |  |
| 208 | [`qryOrderLineNotes`](#qryorderlinenotes) | ما سُلِّم وما فُوتر من كل سطر طلبية: أسطر أذونات التسليم المرحّلة المرتبطة به (docs/62) |  |
| 209 | [`qrySalesOrderLineStatus`](#qrysalesorderlinestatus) | كل سطر طلبية: المطلوب والمُسلَّم والمفوتر والباقي، ومخزن الطلبية وحالتها |  |
| 210 | [`qryReservedStock`](#qryreservedstock) | الكمية المحجوزة لكل صنف في كل مخزن: باقي الطلبيات المعتمدة التي لم تُسلَّم |  |
| 211 | [`ReservedStockQuery`](#reservedstockquery) | الأصناف المحجوزة لطلبيات العملاء: الرصيد والمحجوز والمتاح للبيع في كل مخزن |  |
| 212 | [`PendingOrdersQuery`](#pendingordersquery) | أسطر طلبيات العملاء المفتوحة التي لم تُسلَّم كلها: الباقي وقيمته والتأخير عن الموعد |  |
| 213 | [`qryPurchaseOrderLineNotes`](#qrypurchaseorderlinenotes) | ما استُلم وما فُوتر من كل سطر أمر شراء: أسطر أذونات الاستلام المرحّلة المرتبطة به (docs/74) |  |
| 214 | [`qryPurchaseOrderLineStatus`](#qrypurchaseorderlinestatus) | كل سطر أمر شراء: المطلوب والمستلم والمفوتر والباقي، ومخزن الأمر ومورده وحالته |  |
| 215 | [`qryOnOrderStock`](#qryonorderstock) | الكمية تحت الطلب لكل صنف: باقي أوامر الشراء المعتمدة التي لم تُستلم |  |
| 216 | [`PurchaseSuggestQuery`](#purchasesuggestquery) | اقتراح الشراء: الأصناف التي وصل رصيدها مع ما تحت الطلب إلى حد إعادة الطلب، والكمية المقترحة (docs/74) |  |
| 217 | [`PendingPurchaseOrdersQuery`](#pendingpurchaseordersquery) | أسطر أوامر الشراء المفتوحة التي لم تُستلم كلها: الباقي وقيمته والتأخير عن الموعد |  |
| 218 | [`QuotationListQuery`](#quotationlistquery) | عروض الأسعار للعملاء: قيمتها وصلاحيتها وحالتها وما تحوّلت إليه (docs/75) |  |
| 219 | [`qryQuotationPrint`](#qryquotationprint) | بيانات طباعة عرض السعر (سطر لكل صنف، docs/75) |  |
| 220 | [`qryRepDayStock`](#qryrepdaystock) | حركة مخزن سيارة المندوب في يومه بالتكلفة: المحمَّل والمفرَّغ والمباع والمرتجع وفرق الجرد (docs/63) |  |
| 221 | [`qryRepDaySales`](#qryrepdaysales) | فواتير البيع من سيارة المندوب في يومه: العدد والقيمة وما قُبض نقدًا في صندوق العهدة |  |
| 222 | [`qryRepDayReturns`](#qryrepdayreturns) | مرتجعات المبيعات إلى سيارة المندوب في يومه، وما رُدّ نقدًا من صندوق العهدة |  |
| 223 | [`qryRepDayCollections`](#qryrepdaycollections) | سندات القبض من العملاء في صندوق عهدة المندوب في يومه |  |
| 224 | [`RepDaySummaryQuery`](#repdaysummaryquery) | تسوية يوم المندوب: البضاعة (المحمَّل والمباع والمرتجع والمفرَّغ وفرق الجرد) والنقدية (المبيعات والتحصيل والمتوقع والفعلي والفرق) |  |
| 225 | [`RepVisitListQuery`](#repvisitlistquery) | زيارات المندوبين: المخططة من خط السير وخارجه ونتيجة كل زيارة (docs/64) |  |
| 226 | [`RouteExecutionQuery`](#routeexecutionquery) | تنفيذ خط السير لكل مندوب ويوم: المخطط والمنفذ والفائت ونتائج الزيارات (docs/64) |  |
| 227 | [`PriceListQuery`](#pricelistquery) | أسعار قوائم الأسعار: سعر كل صنف في كل قائمة لكل وحدة، وسعر البيع المعتاد، والسريان (docs/73) |  |
| 228 | [`RepVanStockQuery`](#repvanstockquery) | رصيد سيارة كل مندوب: الكمية والقيمة بمتوسط التكلفة (docs/64) |  |
| 229 | [`qryJournalStockTransfer`](#qryjournalstocktransfer) | أسطر قيود التحويل بين المخازن واستلامها |  |
| 230 | [`qryJournalStockNote`](#qryjournalstocknote) | أسطر قيود أذونات التسليم والاستلام (1430 و2150) |  |
| 231 | [`TransfersInTransitQuery`](#transfersintransitquery) | التحويلات بين المخازن المرسلة ولم تُستلم بعد، بقيمتها وعدد أيامها بالطريق |  |
| 232 | [`qryStockPartyAccounts`](#qrystockpartyaccounts) | حساب كل جهة صرف واستلام: حسابها، وإلا حساب نوعها |  |
| 233 | [`qryStockDocumentValue`](#qrystockdocumentvalue) | قيمة كل سند صرف أو استلام مخزني |  |
| 234 | [`qryJournalStockDocument`](#qryjournalstockdocument) | أسطر قيود سندات الصرف والاستلام المخزني |  |
| 235 | [`qryJournalSale`](#qryjournalsale) | أسطر قيود فواتير البيع |  |
| 236 | [`qryJournalSalesReturn`](#qryjournalsalesreturn) | أسطر قيود مرتجعات البيع |  |
| 237 | [`qryJournalPurchase`](#qryjournalpurchase) | أسطر قيود فواتير الشراء |  |
| 238 | [`qryJournalPurchaseReturn`](#qryjournalpurchasereturn) | أسطر قيود مرتجعات الشراء |  |
| 239 | [`qryJournalPayments`](#qryjournalpayments) | أسطر قيود سندات القبض من العملاء والصرف للموردين |  |
| 240 | [`qryJournalExpense`](#qryjournalexpense) | أسطر قيود المصروفات (عدا المسجلة بسند نقدية) |  |
| 241 | [`qryJournalCashVoucher`](#qryjournalcashvoucher) | أسطر قيود سندات النقدية (قبض وصرف وتحويل) |  |
| 242 | [`qryJournalStock`](#qryjournalstock) | أسطر قيود حركات المخزون اليدوية وتسويات الجرد |  |
| 243 | [`qryJournalOpening`](#qryjournalopening) | أسطر قيود الأرصدة الافتتاحية للصناديق والعملاء والموردين والبنوك والحسابات |  |
| 244 | [`qryManualEntryLines`](#qrymanualentrylines) | أسطر القيود اليدوية مع رأس كل قيد |  |
| 245 | [`qryJournalManual`](#qryjournalmanual) | أسطر القيود اليدوية |  |
| 246 | [`qryYearCloseLines`](#qryyearcloselines) | أسطر قيود إقفال السنوات مع رأس كل إقفال |  |
| 247 | [`qryJournalYearClose`](#qryjournalyearclose) | أسطر قيود إقفال السنوات: الإيرادات والمصروفات إلى الأرباح المحتجزة |  |
| 248 | [`qryJournalVatReturn`](#qryjournalvatreturn) | أسطر قيود الإقرار الضريبي المعتمد (التسوية) وسداده |  |
| 249 | [`qryJournalCheque`](#qryjournalcheque) | أسطر قيود الشيكات: الاستلام أو الإصدار، ثم التحصيل أو الارتداد |  |
| 250 | [`qryAssetRevalTotals`](#qryassetrevaltotals) | مجموع إعادة تقييم كل أصل: الفرق، والفائض، وخسائر الانخفاض |  |
| 251 | [`qryAssetLastReval`](#qryassetlastreval) | آخر إعادة تقييم لكل أصل: القيمة الجديدة والعمر الباقي |  |
| 252 | [`qryAssetFirstCenter`](#qryassetfirstcenter) | مركز تكلفة الأصل وقت شرائه: مصدر أول نقل له |  |
| 253 | [`qryJournalAsset`](#qryjournalasset) | أسطر قيود اقتناء الأصول الثابتة وبيعها أو استبعادها |  |
| 254 | [`qryJournalAssetReval`](#qryjournalassetreval) | أسطر قيود إعادة تقييم الأصول الثابتة |  |
| 255 | [`qryJournalAssetTransfer`](#qryjournalassettransfer) | أسطر قيود نقل الأصول الثابتة بين مراكز التكلفة |  |
| 256 | [`qryJournalRepShortage`](#qryjournalrepshortage) | أسطر قيود عجز بضاعة المندوب المحمَّل عليه سلفة |  |
| 257 | [`qryJournalLandedCost`](#qryjournallandedcost) | أسطر قيود تكاليف الاستيراد على فواتير الشراء (docs/122) |  |
| 258 | [`qryDepreciationLines`](#qrydepreciationlines) | أسطر قيود الإهلاك الشهرية مع اسم الأصل |  |
| 259 | [`qryJournalDepreciation`](#qryjournaldepreciation) | أسطر قيود الإهلاك الشهرية: مصروف الإهلاك ومجمع الإهلاك لكل أصل |  |
| 260 | [`qryPayrollTotals`](#qrypayrolltotals) | مجاميع كل مسير رواتب لقيده |  |
| 261 | [`qryPayrollCenterTotals`](#qrypayrollcentertotals) | مجاميع كل مسير رواتب لكل مركز تكلفة لقيده |  |
| 262 | [`qryJournalPayroll`](#qryjournalpayroll) | أسطر قيود مسيرات الرواتب المرحَّلة وصرفها |  |
| 263 | [`qryCommissionCenterTotals`](#qrycommissioncentertotals) | عمولات كل مسير لكل مركز تكلفة لقيده |  |
| 264 | [`qryJournalCommission`](#qryjournalcommission) | أسطر قيود مسيرات العمولات المرحَّلة |  |
| 265 | [`qryJournalBankTx`](#qryjournalbanktx) | أسطر قيود الحركات البنكية: الإيداع والسحب وتسوية مدى والتحويل والحركات الأخرى |  |
| 266 | [`qryBankItemSums`](#qrybankitemsums) | صافي كل عملية على حساب كل بنك في القيود |  |
| 267 | [`qryBankItems`](#qrybankitems) | عمليات البنوك: المبلغ، وهل طابقت كشف البنك ومبلغها يوم المطابقة |  |
| 268 | [`qryBankTotals`](#qrybanktotals) | رصيد كل بنك في الدفاتر |  |
| 269 | [`BankBalanceQuery`](#bankbalancequery) | أرصدة البنوك في الدفاتر |  |
| 270 | [`qryAssetDepTotals`](#qryassetdeptotals) | مجموع إهلاك كل أصل في القيود الشهرية |  |
| 271 | [`FixedAssetsQuery`](#fixedassetsquery) | سجل الأصول الثابتة: التكلفة ومجمع الإهلاك والقيمة الدفترية والقسط الشهري |  |
| 272 | [`AuditTrailQuery`](#audittrailquery) | سجل التدقيق: كل عملية بمن قام بها ووقتها، وحقولها بالقيمة قبل وبعد |  |
| 273 | [`qryAdvanceMoves`](#qryadvancemoves) | حركات سلف الموظفين: الصرف والسداد النقدي والخصم من الرواتب |  |
| 274 | [`qryAdvanceTotals`](#qryadvancetotals) | رصيد سلف كل موظف |  |
| 275 | [`AdvanceBalanceQuery`](#advancebalancequery) | أرصدة سلف الموظفين |  |
| 276 | [`PayrollSheetQuery`](#payrollsheetquery) | مسير الرواتب المختار بأسطر الموظفين | `PayrollRunID` |
| 277 | [`InsuranceContributionsQuery`](#insurancecontributionsquery) | اشتراكات التأمينات الاجتماعية من المسيرات المرحَّلة: لكل شهر وموظف (docs/116) | `PeriodStart`, `PeriodEnd` |
| 278 | [`SalaryTaxQuery`](#salarytaxquery) | ضريبة كسب العمل من المسيرات المرحَّلة: لكل شهر وموظف (docs/117) | `PeriodStart`, `PeriodEnd` |
| 279 | [`ChequesQuery`](#chequesquery) | الشيكات الواردة والصادرة مع العميل أو المورد وحالتها |  |
| 280 | [`JournalLinesQuery`](#journallinesquery) | قيود اليومية خلال فترة بأسطرها | `PeriodStart`, `PeriodEnd` |
| 281 | [`qryJournalEntryPrint`](#qryjournalentryprint) | بيانات طباعة قيد |  |
| 282 | [`qryTrialBefore`](#qrytrialbefore) | مجموع الحسابات قبل الفترة | `PeriodStart` |
| 283 | [`qryTrialPeriod`](#qrytrialperiod) | حركة الحسابات خلال الفترة | `PeriodStart`, `PeriodEnd` |
| 284 | [`TrialBalanceQuery`](#trialbalancequery) | ميزان المراجعة: رصيد أول المدة وحركة الفترة والرصيد الختامي (المدين موجب) | `PeriodStart`, `PeriodEnd` |
| 285 | [`qryStatementBefore`](#qrystatementbefore) | رصيد الحساب المختار (مع حساباته التابعة) قبل بداية الفترة | `PeriodStart`, `AccountCode` |
| 286 | [`AccountStatementQuery`](#accountstatementquery) | كشف حساب لفترة: رصيد أول المدة ثم كل سطر قيد (الحساب الرئيسي يشمل حساباته التابعة) | `PeriodStart`, `PeriodEnd`, `AccountCode` |
| 287 | [`GeneralLedgerQuery`](#generalledgerquery) | دفتر الأستاذ لفترة: لكل حساب فرعي رصيد أول المدة ثم أسطر قيوده (0 = كل الحسابات) | `PeriodStart`, `PeriodEnd`, `AccountCode` |
| 288 | [`qryTreeRollup`](#qrytreerollup) | أرصدة ميزان المراجعة مجمّعة على كل مستوى من شجرة الحسابات | `PeriodStart`, `PeriodEnd` |
| 289 | [`TrialBalanceTreeQuery`](#trialbalancetreequery) | ميزان المراجعة بالمستويات: كل حساب رئيسي بمجموع حساباته التابعة | `PeriodStart`, `PeriodEnd` |
| 290 | [`qryIncomeMoves`](#qryincomemoves) | حركة الحسابات في الفترة بدون قيود إقفال السنة | `PeriodStart`, `PeriodEnd` |
| 291 | [`qryCompareMoves`](#qrycomparemoves) | حركة الحسابات في فترة المقارنة بدون قيود إقفال السنة | `CompareStart`, `CompareEnd` |
| 292 | [`qryIncomeAccounts`](#qryincomeaccounts) | حسابات قائمة الدخل: صافي حركة كل حساب إيرادات أو مصروفات في الفترة وفترة المقارنة | `PeriodStart`, `PeriodEnd`, `CompareStart`, `CompareEnd` |
| 293 | [`IncomeStatementQuery`](#incomestatementquery) | قائمة الدخل: الإيرادات والتكاليف والمصروفات ومجمل وصافي الربح، مع فترة المقارنة | `PeriodStart`, `PeriodEnd`, `CompareStart`, `CompareEnd` |
| 294 | [`qryCenterMoves`](#qrycentermoves) | صافي حركة كل حساب إيرادات أو مصروفات لكل مركز تكلفة في الفترة | `PeriodStart`, `PeriodEnd` |
| 295 | [`qryCenterNames`](#qrycenternames) | مراكز التكلفة ومعها «غير موزع» |  |
| 296 | [`qryCenterSums`](#qrycentersums) | الإيرادات وتكلفة المبيعات والمصروفات لكل مركز تكلفة |  |
| 297 | [`CostCenterProfitQuery`](#costcenterprofitquery) | قائمة الدخل لكل مركز تكلفة: الإيرادات، تكلفة المبيعات، مجمل الربح، المصروفات، صافي الربح | `PeriodStart`, `PeriodEnd` |
| 298 | [`CostCenterAccountsQuery`](#costcenteraccountsquery) | إيرادات ومصروفات كل مركز تكلفة بالحسابات | `PeriodStart`, `PeriodEnd` |
| 299 | [`qryBudgetMonths`](#qrybudgetmonths) | أشهر الموازنة: سطر لكل شهر من كل سطر موازنة |  |
| 300 | [`qryBudgetPlanned`](#qrybudgetplanned) | مبلغ الموازنة لكل سطر في أشهر الفترة | `PeriodStart`, `PeriodEnd` |
| 301 | [`qryBudgetActual`](#qrybudgetactual) | الفعلي لكل سطر موازنة في الفترة من القيود | `PeriodStart`, `PeriodEnd` |
| 302 | [`BudgetVsActualQuery`](#budgetvsactualquery) | الموازنة مقابل الفعلي في الفترة: الانحراف ونسبته، وهل هو ملائم | `PeriodStart`, `PeriodEnd` |
| 303 | [`qryBalanceAt`](#qrybalanceat) | رصيد كل حساب في نهاية الفترة (مدين موجب) | `PeriodEnd` |
| 304 | [`qryBalanceCompare`](#qrybalancecompare) | رصيد كل حساب في نهاية فترة المقارنة (مدين موجب) | `CompareEnd` |
| 305 | [`qryBalanceAccounts`](#qrybalanceaccounts) | حسابات الميزانية: رصيد كل حساب أصول أو خصوم أو حقوق ملكية (بطبيعته موجب) | `PeriodEnd`, `CompareEnd` |
| 306 | [`qryProfitAt`](#qryprofitat) | صافي ربح الفترات غير المقفلة حتى نهاية الفترة (مدين موجب) | `PeriodEnd` |
| 307 | [`qryProfitCompare`](#qryprofitcompare) | صافي ربح الفترات غير المقفلة حتى نهاية فترة المقارنة (مدين موجب) | `CompareEnd` |
| 308 | [`qryBalanceItems`](#qrybalanceitems) | بنود الميزانية بمجموعاتها، ومعها صافي الربح غير المقفل في الأرباح المحتجزة (32) | `PeriodEnd`, `CompareEnd` |
| 309 | [`BalanceSheetQuery`](#balancesheetquery) | الميزانية العمومية في نهاية الفترة: الأصول = الخصوم + حقوق الملكية، مع فترة المقارنة | `PeriodStart`, `PeriodEnd`, `CompareStart`, `CompareEnd` |
| 310 | [`OpeningBalancesReportQuery`](#openingbalancesreportquery) | أرصدة أول المدة في بداية يوم PeriodStart: الحسابات، والعملاء، والموردون، والمخزون بالكمية والقيمة (docs/54) | `PeriodStart` |
| 311 | [`AccountTreeQuery`](#accounttreequery) | شجرة الحسابات: كل حساب بمستواه ونوعه وهل يقبل القيود |  |
| 312 | [`qrySalesInvoiceLineTotals`](#qrysalesinvoicelinetotals) | مجموع أسطر كل فاتورة بيع |  |
| 313 | [`qryPurchaseInvoiceLineTotals`](#qrypurchaseinvoicelinetotals) | مجموع أسطر كل فاتورة شراء |  |
| 314 | [`qrySalesReturnedQty`](#qrysalesreturnedqty) | الكمية المرتجعة من كل سطر فاتورة بيع |  |
| 315 | [`qryPurchaseReturnedQty`](#qrypurchasereturnedqty) | الكمية المرتجعة للمورد من كل سطر فاتورة شراء |  |
| 316 | [`IntegrityCheckQuery`](#integritycheckquery) | فحص سلامة البيانات: أي سطر هنا مشكلة يجب مراجعتها (النتيجة الفارغة = سليم) |  |

## بيانات الاختبار والنتائج المتوقعة

الفترة: آخر 30 يومًا حتى اليوم. التواريخ نسبية إلى يوم التشغيل.

| # | الاختبار | الاستعلام | المتوقع |
|---|---|---|---|
| 1 | رصيد المنتج 1 = 100 شراء − 10 − 2 بيع − 5 مرتجع شراء = 83 | `SELECT CurrentQuantity FROM StockBalanceQuery WHERE ProductID = {ref:P1}` | 83 |
| 2 | رصيد المنتج 1 من دفتر الحركات = 83 | `SELECT LedgerQuantity FROM StockBalanceQuery WHERE ProductID = {ref:P1}` | 83 |
| 3 | رصيد المنتج 2 = 200 − 5 − 10 + 2 − 1 = 186 | `SELECT LedgerQuantity FROM StockBalanceQuery WHERE ProductID = {ref:P2}` | 186 |
| 4 | لا توجد فروقات بين الكمية المسجلة والحركات | `SELECT COUNT(*) FROM StockBalanceQuery WHERE QuantityMismatch <> 0` | 0 |
| 5 | قيمة مخزون المنتج 1 بالتكلفة = 83 × 60 | `SELECT StockCostValue FROM StockBalanceQuery WHERE ProductID = {ref:P1}` | 4980 |
| 6 | منخفض المخزون: منتج واحد فقط | `SELECT COUNT(*) FROM LowStockQuery` | 1 |
| 7 | منخفض المخزون: المنتج 2 (186 ≤ 200) | `SELECT ShortageQty FROM LowStockQuery WHERE ProductID = {ref:P2}` | 14 |
| 8 | طباعة فاتورة الشراء: سطران | `SELECT COUNT(*) FROM qryPurchaseDocPrint WHERE DocKind = 'PURCHASE' AND DocID = {ref:PUR1}` | 2 |
| 9 | طباعة مرتجع الشراء: رقم السطر الأصلي ورقم الفاتورة الأصلية | `SELECT COUNT(*) FROM qryPurchaseDocPrint WHERE DocKind = 'RETURN' AND DocID = {ref:PRT1} AND LineNumber = 1 AND OriginalNumber = 'TEST-PUR-1' AND RemainingAmount = 345` | 1 |
| 10 | طباعة سند الصرف: المبلغ وطريقة الدفع | `SELECT Amount FROM qryVoucherPrint WHERE DocKind = 'PAYMENT' AND DocID = {ref:PAY1}` | 1000 |
| 11 | طباعة سند القبض | `SELECT COUNT(*) FROM qryVoucherPrint WHERE DocKind = 'RECEIPT' AND DocID = {ref:RCV1}` | 1 |
| 12 | الجرد المفتوح: عجز المنتج 1 = −3 × 60 | `SELECT DifferenceValue FROM StockCountQuery WHERE ProductID = {ref:P1}` | -180 |
| 13 | الجرد المفتوح: صنف واحد لم يُعدّ بعد | `SELECT COUNT(*) FROM StockCountQuery WHERE ActualQuantity Is Null` | 1 |
| 14 | غير المتحركة: منتج واحد | `SELECT COUNT(*) FROM SlowMovingProductsQuery` | 1 |
| 15 | غير المتحركة: المنتج 3 بقيمة 200 | `SELECT StockCostValue FROM SlowMovingProductsQuery WHERE ProductID = {ref:P3}` | 200 |
| 16 | المخزون حسب التصنيف: تصنيف عام = 83 + 20 | `SELECT TotalQuantity FROM StockByCategoryQuery WHERE CategoryID = 1` | 103 |
| 17 | المخزون حسب التصنيف: قيمة تصنيف عام = 4980 + 200 | `SELECT StockCostValue FROM StockByCategoryQuery WHERE CategoryID = 1` | 5180 |
| 18 | المخزون حسب التصنيف: قيمة التصنيف 2 = 186 × 10 | `SELECT StockCostValue FROM StockByCategoryQuery WHERE CategoryID = {ref:CAT2}` | 1860 |
| 19 | حركة المنتج 2: رصيد أول المدة = 195 | `SELECT NetQty FROM ProductMovementQuery WHERE SortKey = 0` | 195 |
| 20 | حركة المنتج 2: 3 حركات + سطر الرصيد السابق | `SELECT COUNT(*) FROM ProductMovementQuery` | 4 |
| 21 | حركة المنتج 2: الرصيد الختامي = 186 | `SELECT Sum(NetQty) FROM ProductMovementQuery` | 186 |
| 22 | المبيعات اليومية: يوم الفاتورة الآجلة = 460 | `SELECT NetSalesTotal FROM DailySalesQuery WHERE SaleDate = DateValue({day:5})` | 460 |
| 23 | المبيعات اليومية: الآجل في نفس اليوم = 460 | `SELECT CreditSales FROM DailySalesQuery WHERE SaleDate = DateValue({day:5})` | 460 |
| 24 | المبيعات اليومية: يوم الفاتورة النقدية = 1150 نقدًا | `SELECT CashSales FROM DailySalesQuery WHERE SaleDate = DateValue({day:10})` | 1150 |
| 25 | المبيعات اليومية: يوم المرتجع = −46 | `SELECT NetSalesTotal FROM DailySalesQuery WHERE SaleDate = DateValue({day:2})` | -46 |
| 26 | المبيعات الشهرية: صافي كل الأشهر = 100 + 1000 + 400 − 40 | `SELECT Sum(NetSalesExVAT) FROM MonthlySalesQuery` | 1460 |
| 27 | المبيعات الشهرية: مجمل ربح كل الأشهر = 1460 − 850 | `SELECT Sum(GrossProfit) FROM MonthlySalesQuery` | 610 |
| 28 | المبيعات خلال الفترة: فاتورتان ومرتجع | `SELECT COUNT(*) FROM SalesByPeriodQuery` | 3 |
| 29 | المبيعات خلال الفترة: الإجمالي = 1150 + 460 − 46 | `SELECT Sum(GrossAmount) FROM SalesByPeriodQuery` | 1564 |
| 30 | المبيعات حسب المنتج: المنتج 1 صافي كمية 12 | `SELECT NetQty FROM SalesByProductQuery WHERE ProductID = {ref:P1}` | 12 |
| 31 | المبيعات حسب المنتج: ربح المنتج 1 = 1200 − 720 | `SELECT GrossProfit FROM SalesByProductQuery WHERE ProductID = {ref:P1}` | 480 |
| 32 | المبيعات حسب المنتج: المنتج 2 مرتجع 2 | `SELECT QtyReturned FROM SalesByProductQuery WHERE ProductID = {ref:P2}` | 2 |
| 33 | المبيعات حسب المنتج: صافي مبيعات المنتج 2 = 200 − 40 | `SELECT NetSales FROM SalesByProductQuery WHERE ProductID = {ref:P2}` | 160 |
| 34 | المبيعات حسب التصنيف: المجموع = المبيعات حسب المنتج | `SELECT (SELECT Sum(CategoryTotal) FROM SalesByCategoryQuery) - (SELECT Sum(SalesTotal) FROM SalesByProductQuery) FROM Settings` | 0 |
| 35 | المبيعات حسب التصنيف: صافي الكمية = 12 + 8 | `SELECT Sum(CategoryQty) FROM SalesByCategoryQuery` | 20 |
| 36 | الأكثر مبيعًا: المنتج 1 | `SELECT TOP 1 ProductID FROM BestSellingProductsQuery ORDER BY NetQty DESC, NetSales DESC` | رقم P1 |
| 37 | الأقل مبيعًا: المنتج 3 (لم يُبع) | `SELECT TOP 1 ProductID FROM LeastSellingProductsQuery ORDER BY NetQtySold, ProductName` | رقم P3 |
| 38 | المشتريات خلال الفترة: مرتجع الشراء فقط | `SELECT COUNT(*) FROM PurchasesQuery` | 1 |
| 39 | المشتريات خلال الفترة: −345 | `SELECT Sum(GrossAmount) FROM PurchasesQuery` | -345 |
| 40 | رصيد العميل الآجل = 50 + 460 − 100 − 46 − 200 | `SELECT Balance FROM CustomerBalanceQuery WHERE CustomerID = {ref:C2}` | 164 |
| 41 | رصيد العميل النقدي = 0 | `SELECT Balance FROM CustomerBalanceQuery WHERE CustomerID = 1` | 0 |
| 42 | العملاء المدينون: عميل واحد | `SELECT COUNT(*) FROM CustomersWithDebtQuery` | 1 |
| 43 | كشف العميل: الرصيد السابق = 50 | `SELECT Debit FROM CustomerStatementQuery WHERE SortKey = 0` | 50 |
| 44 | كشف العميل: رصيد سابق + 3 حركات | `SELECT COUNT(*) FROM CustomerStatementQuery` | 4 |
| 45 | كشف العميل: الرصيد الختامي = 164 | `SELECT Sum(Debit) - Sum(Credit) FROM CustomerStatementQuery` | 164 |
| 46 | رصيد المورد = 9200 − 5000 − 1000 − 345 | `SELECT Balance FROM SupplierBalanceQuery WHERE SupplierID = {ref:S1}` | 2855 |
| 47 | كشف المورد: الرصيد السابق = 4200 | `SELECT Credit FROM SupplierStatementQuery WHERE SortKey = 0` | 4200 |
| 48 | كشف المورد: الرصيد الختامي = 2855 | `SELECT Sum(Credit) - Sum(Debit) FROM SupplierStatementQuery` | 2855 |
| 49 | المصروفات خلال الفترة: مصروف واحد | `SELECT COUNT(*) FROM ExpensesQuery` | 1 |
| 50 | المصروفات خلال الفترة: 230 شامل الضريبة | `SELECT Sum(TotalAmount) FROM ExpensesQuery` | 230 |
| 51 | المصروفات حسب النوع: الكهرباء 200 | `SELECT AmountExVAT FROM ExpensesByTypeQuery` | 200 |
| 52 | الأرباح: صافي المبيعات = 1000 + 400 − 40 | `SELECT NetSales FROM ProfitQuery` | 1360 |
| 53 | الأرباح: تكلفة المبيعات = 600 + 220 − 20 | `SELECT CostOfSales FROM ProfitQuery` | 800 |
| 54 | الأرباح: مجمل الربح = 1360 − 800 | `SELECT GrossProfit FROM ProfitQuery` | 560 |
| 55 | الأرباح: فروقات المخزون = −10 (منتج تالف) | `SELECT InventoryAdjustments FROM ProfitQuery` | -10 |
| 56 | الأرباح: المصروفات = 200 | `SELECT TotalExpenses FROM ProfitQuery` | 200 |
| 57 | الأرباح: صافي الربح = 560 − 10 − 200 | `SELECT NetProfit FROM ProfitQuery` | 350 |
| 58 | الضريبة: ضريبة المخرجات = 150 + 60 − 6 | `SELECT OutputVAT FROM VatSummaryQuery` | 204 |
| 59 | الضريبة: ضريبة المدخلات = −45 (مرتجع شراء) + 30 (مصروف) | `SELECT InputVAT FROM VatSummaryQuery` | -15 |
| 60 | الضريبة: الصافي المستحق = 204 + 15 | `SELECT NetVATDue FROM VatSummaryQuery` | 219 |
| 61 | الإقرار الضريبي: ضريبة المبيعات الخاضعة (الخانة 1) = ضريبة المخرجات | `SELECT SalesStdVAT FROM qryVatReturnTotals` | 204 |
| 62 | الإقرار الضريبي: ضريبة المشتريات والمصروفات (الخانة 7) = ضريبة المدخلات | `SELECT PurchStdVAT FROM qryVatReturnTotals` | -15 |
| 63 | الإقرار الضريبي: صافي المبيعات الخاضعة (الخانة 1 مع التعديلات) = صافي المبيعات | `SELECT SalesStdAmount + SalesStdAdjust + SalesZeroAmount + SalesZeroAdjust + SalesExemptAmount + SalesExemptAdjust FROM qryVatReturnTotals` | 1360 |
| 64 | طباعة الفاتورة الآجلة: سطران | `SELECT COUNT(*) FROM qrySalesDocPrint WHERE DocKind = 'SALE' AND DocID = {ref:INV2}` | 2 |
| 65 | طباعة الفاتورة الآجلة: مجموع الأسطر = 460 | `SELECT Sum(LineTotal) FROM qrySalesDocPrint WHERE DocKind = 'SALE' AND DocID = {ref:INV2}` | 460 |
| 66 | طباعة الإشعار الدائن: سطر واحد بقيمة 46 | `SELECT Sum(LineTotal) FROM qrySalesDocPrint WHERE DocKind = 'RETURN' AND DocID = {ref:CRN1}` | 46 |
| 67 | رصيد صندوق الكاشير = 500 + 115 + 1150 + 100 + 200 − 230 − 50 − 15 − 1000 | `SELECT Balance FROM CashBoxBalanceQuery WHERE CashBoxID = {ref:BOXC}` | 770 |
| 68 | رصيد الخزينة = 10000 − 5000 + 1000 + 2000 − 300 | `SELECT Balance FROM CashBoxBalanceQuery WHERE CashBoxID = {ref:BOXM}` | 7700 |
| 69 | الصناديق المسجلة بدون حركة رصيدها صفر | `SELECT Sum(Balance) FROM CashBoxBalanceQuery WHERE CashBoxID <= 2` | 0 |
| 70 | حركة صندوق الكاشير: رصيد أول المدة = 500 + 115 − 50 | `SELECT AmountIn FROM CashStatementQuery WHERE SortKey = 0` | 565 |
| 71 | حركة صندوق الكاشير: 6 حركات في الفترة | `SELECT COUNT(*) FROM CashStatementQuery WHERE SortKey = 1` | 6 |
| 72 | حركة صندوق الكاشير: رصيد آخر المدة = 770 | `SELECT Sum(AmountIn) - Sum(AmountOut) FROM CashStatementQuery` | 770 |
| 73 | حركة الخزينة: التحويل من الكاشير داخل = 1000 | `SELECT AmountIn FROM CashStatementQuery WHERE MoveType = 'TRANSFER_IN'` | 1000 |
| 74 | يومية صندوق الكاشير يوم التصفية: رصيد أول اليوم = 565 + 1150 + 100 − 230 | `SELECT OpeningBalance FROM CashDailyQuery WHERE CashDay = DateValue({day:4})` | 1585 |
| 75 | يومية صندوق الكاشير يوم التصفية: المدفوعات = 15 عجز + 1000 تحويل | `SELECT Payments FROM CashDailyQuery WHERE CashDay = DateValue({day:4})` | 1015 |
| 76 | يومية صندوق الكاشير يوم التصفية: رصيد آخر اليوم = 570 | `SELECT ClosingBalance FROM CashDailyQuery WHERE CashDay = DateValue({day:4})` | 570 |
| 77 | يومية صندوق الكاشير: آخر يوم = الرصيد الحالي | `SELECT ClosingBalance FROM CashDailyQuery WHERE CashDay = DateValue({day:3})` | 770 |
| 78 | تصفيات الكاشير خلال الفترة: تصفية واحدة بعجز 15 | `SELECT Difference FROM CashClosingsQuery` | -15 |
| 79 | طباعة سند صرف المصروف: نوع المصروف | `SELECT COUNT(*) FROM qryCashVoucherPrint WHERE DocID = {ref:V1} AND ExpenseTypeName = 'مصروفات أخرى'` | 1 |
| 80 | طباعة سند التحويل: الصندوق المستلم | `SELECT COUNT(*) FROM qryCashVoucherPrint WHERE DocID = {ref:V3} AND ToBoxName = 'TEST الخزينة'` | 1 |
| 81 | قيود Sale: كل قيد متوازن | `SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalSale GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x` | 0 |
| 82 | قيود SalesReturn: كل قيد متوازن | `SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalSalesReturn GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x` | 0 |
| 83 | قيود Purchase: كل قيد متوازن | `SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalPurchase GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x` | 0 |
| 84 | قيود PurchaseReturn: كل قيد متوازن | `SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalPurchaseReturn GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x` | 0 |
| 85 | قيود Payments: كل قيد متوازن | `SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalPayments GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x` | 0 |
| 86 | قيود Expense: كل قيد متوازن | `SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalExpense GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x` | 0 |
| 87 | قيود CashVoucher: كل قيد متوازن | `SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalCashVoucher GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x` | 0 |
| 88 | قيود Stock: كل قيد متوازن | `SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalStock GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x` | 0 |
| 89 | قيود Opening: كل قيد متوازن | `SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalOpening GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x` | 0 |
| 90 | قيد الفاتورة الآجلة: 6 أسطر (نقدي، عميل، مبيعات، ضريبة، تكلفة، مخزون) | `SELECT COUNT(*) FROM qryJournalSale WHERE SourceID = {ref:INV2}` | 6 |
| 91 | قيد الفاتورة الآجلة: المتبقي على العميل 360 في ذمم العملاء | `SELECT Debit FROM qryJournalSale WHERE SourceID = {ref:INV2} AND AccountCode = 1300` | 360 |
| 92 | قيد الفاتورة الآجلة: التكلفة = 2×60 + 10×10 | `SELECT Debit FROM qryJournalSale WHERE SourceID = {ref:INV2} AND AccountCode = 5100` | 220 |
| 93 | ذمم العملاء من القيود = أرصدة العملاء (164) | `SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 1300` | 164 |
| 94 | ذمم الموردين من القيود = رصيد المورد (2855 دائن) | `SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 2100` | -2855 |
| 95 | المخزون من القيود = قيمة المخزون بالتكلفة (7040) | `SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalStock) AS x WHERE AccountCode = 1400` | 7040 |
| 96 | صندوق الكاشير من القيود = رصيده (770) | `SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalExpense UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalCashVoucher UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalStock UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 110000 + {ref:BOXC}` | 770 |
| 97 | الخزينة من القيود = رصيدها (7700) | `SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchase UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPurchaseReturn UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalPayments UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalExpense UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalCashVoucher UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalStock UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalOpening) AS x WHERE AccountCode = 110000 + {ref:BOXM}` | 7700 |
| 98 | ضريبة المخرجات من القيود = 15 + 150 + 60 − 6 | `SELECT Sum(Debit) - Sum(Credit) FROM (SELECT AccountCode, Debit, Credit FROM qryJournalSale UNION ALL SELECT AccountCode, Debit, Credit FROM qryJournalSalesReturn) AS x WHERE AccountCode = 2200` | -219 |
| 99 | مصروف سند النقدية لا يُقيَّد مرتين | `SELECT COUNT(*) FROM qryJournalExpense WHERE SourceID = {ref:EXPV}` | 0 |
| 100 | القيد اليدوي: 3 أسطر متوازنة (3000) | `SELECT COUNT(*) FROM qryJournalManual WHERE SourceID = {ref:MJ1} AND SourceType = 'MANUAL'` | 3 |
| 101 | قيود Manual: كل قيد متوازن | `SELECT COUNT(*) FROM (SELECT SourceType, SourceID FROM qryJournalManual GROUP BY SourceType, SourceID HAVING Abs(Sum(Debit) - Sum(Credit)) > 0.001) AS x` | 0 |
| 102 | سند صرف المصروف يُقيَّد على حساب نوع المصروف | `SELECT Debit FROM qryJournalCashVoucher WHERE SourceID = {ref:V1} AND AccountCode = 530009` | 50 |
| 103 | فحص السلامة: لا توجد مشكلات | `SELECT COUNT(*) FROM IntegrityCheckQuery` | 0 |

## qryLocAccounts1

Accounts للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.AccountCode, t.AccountName AS LocArabicName, t.AccountNameEn, t.AccountType, t.ParentCode, t.IsActive, t.IsPosting, t.IsSystem, t.AccountLevel, t.TreeKey, t.Level1Code, t.Level2Code, t.Level3Code, t.Level4Code, t.Level5Code FROM Accounts AS t
```

## qryLocAccounts

Accounts بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT AccountCode, Nz(AccountNameEn, LocArabicName) AS AccountName, AccountNameEn, AccountType, ParentCode, IsActive, IsPosting, IsSystem, AccountLevel, TreeKey, Level1Code, Level2Code, Level3Code, Level4Code, Level5Code FROM qryLocAccounts1
```

## qryLocPaymentMethods1

PaymentMethods للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.PaymentMethodID, t.MethodName AS LocArabicName, t.MethodNameEn, t.ZatcaCode, t.SortOrder, t.IsActive FROM PaymentMethods AS t
```

## qryLocPaymentMethods

PaymentMethods بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT PaymentMethodID, Nz(MethodNameEn, LocArabicName) AS MethodName, MethodNameEn, ZatcaCode, SortOrder, IsActive FROM qryLocPaymentMethods1
```

## qryLocJournalSourceTypes1

JournalSourceTypes للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.SourceType, t.TypeName AS LocArabicName, t.TypeNameEn, t.SortOrder FROM JournalSourceTypes AS t
```

## qryLocJournalSourceTypes

JournalSourceTypes بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT SourceType, Nz(TypeNameEn, LocArabicName) AS TypeName, TypeNameEn, SortOrder FROM qryLocJournalSourceTypes1
```

## qryLocTransactionTypes1

TransactionTypes للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.TransactionTypeID, t.TypeCode, t.TypeName AS LocArabicName, t.TypeNameEn, t.Direction, t.IsManual FROM TransactionTypes AS t
```

## qryLocTransactionTypes

TransactionTypes بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT TransactionTypeID, TypeCode, Nz(TypeNameEn, LocArabicName) AS TypeName, TypeNameEn, Direction, IsManual FROM qryLocTransactionTypes1
```

## qryLocRoles1

Roles للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.RoleID, t.RoleCode, t.RoleName AS LocArabicName, t.RoleNameEn, t.Description FROM Roles AS t
```

## qryLocRoles

Roles بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT RoleID, RoleCode, Nz(RoleNameEn, LocArabicName) AS RoleName, RoleNameEn, Description FROM qryLocRoles1
```

## qryLocPermissions1

Permissions للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.PermissionKey, t.PermissionName AS LocArabicName, t.PermissionNameEn, t.ModuleName AS LocArabicModuleName, t.ModuleNameEn, t.SortOrder FROM Permissions AS t
```

## qryLocPermissions

Permissions بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT PermissionKey, Nz(PermissionNameEn, LocArabicName) AS PermissionName, PermissionNameEn, Nz(ModuleNameEn, LocArabicModuleName) AS ModuleName, ModuleNameEn, SortOrder FROM qryLocPermissions1
```

## qryLocScreens1

Screens للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.ScreenName, t.ScreenTitle AS LocArabicName, t.ScreenTitleEn, t.ModuleName AS LocArabicModuleName, t.ModuleNameEn, t.SortOrder, t.PermissionKey, t.HasAdd, t.HasEdit, t.HasDelete FROM Screens AS t
```

## qryLocScreens

Screens بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT ScreenName, Nz(ScreenTitleEn, LocArabicName) AS ScreenTitle, ScreenTitleEn, Nz(ModuleNameEn, LocArabicModuleName) AS ModuleName, ModuleNameEn, SortOrder, PermissionKey, HasAdd, HasEdit, HasDelete FROM qryLocScreens1
```

## qryLocCategories1

Categories للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.CategoryID, t.CategoryName AS LocArabicName, t.CategoryNameEn, t.Description, t.IsActive, t.ImagePath, t.TileColor, t.SortOrder, t.IsAddOn FROM Categories AS t
```

## qryLocCategories

Categories بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT CategoryID, Nz(CategoryNameEn, LocArabicName) AS CategoryName, CategoryNameEn, Description, IsActive, ImagePath, TileColor, SortOrder, IsAddOn FROM qryLocCategories1
```

## qryLocUnits1

Units للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.UnitID, t.UnitName AS LocArabicName, t.UnitNameEn, t.ZatcaUnitCode, t.EtaUnitCode, t.IsActive FROM Units AS t
```

## qryLocUnits

Units بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT UnitID, Nz(UnitNameEn, LocArabicName) AS UnitName, UnitNameEn, ZatcaUnitCode, EtaUnitCode, IsActive FROM qryLocUnits1
```

## qryLocExpenseTypes1

ExpenseTypes للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.ExpenseTypeID, t.ExpenseTypeName AS LocArabicName, t.ExpenseTypeNameEn, t.IsActive FROM ExpenseTypes AS t
```

## qryLocExpenseTypes

ExpenseTypes بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT ExpenseTypeID, Nz(ExpenseTypeNameEn, LocArabicName) AS ExpenseTypeName, ExpenseTypeNameEn, IsActive FROM qryLocExpenseTypes1
```

## qryLocCustomers1

Customers للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.CustomerID, t.CustomerName AS LocArabicName, t.CustomerNameEn, t.Mobile, t.Phone, t.Email, t.VATNumber, t.CRNumber, t.BuildingNo, t.StreetName, t.District, t.City, t.PostalCode, t.Address, t.NationalID, t.OpeningBalance, t.CurrentBalance, t.AllowCredit, t.CreditLimit, t.PaymentTermsDays, t.IsSystem, t.IsActive, t.Notes, t.CreatedAt, t.SalesRepID, t.PriceListID FROM Customers AS t
```

## qryLocCustomers

Customers بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT CustomerID, Nz(CustomerNameEn, LocArabicName) AS CustomerName, CustomerNameEn, Mobile, Phone, Email, VATNumber, CRNumber, BuildingNo, StreetName, District, City, PostalCode, Address, NationalID, OpeningBalance, CurrentBalance, AllowCredit, CreditLimit, PaymentTermsDays, IsSystem, IsActive, Notes, CreatedAt, SalesRepID, PriceListID FROM qryLocCustomers1
```

## qryLocSuppliers1

Suppliers للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.SupplierID, t.SupplierName AS LocArabicName, t.SupplierNameEn, t.ContactPerson, t.Mobile, t.Phone, t.Email, t.VATNumber, t.CRNumber, t.Address, t.City, t.OpeningBalance, t.CurrentBalance, t.PaymentTermsDays, t.IsActive, t.Notes, t.CreatedAt, t.CurrencyCode FROM Suppliers AS t
```

## qryLocSuppliers

Suppliers بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT SupplierID, Nz(SupplierNameEn, LocArabicName) AS SupplierName, SupplierNameEn, ContactPerson, Mobile, Phone, Email, VATNumber, CRNumber, Address, City, OpeningBalance, CurrentBalance, PaymentTermsDays, IsActive, Notes, CreatedAt, CurrencyCode FROM qryLocSuppliers1
```

## qryLocCashBoxes1

CashBoxes للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.CashBoxID, t.BoxName AS LocArabicName, t.BoxNameEn, t.BoxType, t.OpeningBalance, t.OpeningDate, t.IsActive, t.Notes, t.CreatedAt, t.SalesRepID, t.ConfirmReceipt FROM CashBoxes AS t
```

## qryLocCashBoxes

CashBoxes بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT CashBoxID, Nz(BoxNameEn, LocArabicName) AS BoxName, BoxNameEn, BoxType, OpeningBalance, OpeningDate, IsActive, Notes, CreatedAt, SalesRepID, ConfirmReceipt FROM qryLocCashBoxes1
```

## qryLocWarehouses1

Warehouses للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.WarehouseID, t.WarehouseCode, t.WarehouseName AS LocArabicName, t.WarehouseNameEn, t.WarehouseType, t.KeeperID, t.CostCenterID, t.SalesRepID, t.ConfirmReceipt, t.IsActive, t.Notes, t.CreatedAt FROM Warehouses AS t
```

## qryLocWarehouses

Warehouses بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT WarehouseID, WarehouseCode, Nz(WarehouseNameEn, LocArabicName) AS WarehouseName, WarehouseNameEn, WarehouseType, KeeperID, CostCenterID, SalesRepID, ConfirmReceipt, IsActive, Notes, CreatedAt FROM qryLocWarehouses1
```

## qryLocStockParties1

StockParties للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.StockPartyID, t.PartyCode, t.PartyName AS LocArabicName, t.PartyNameEn, t.PartyType, t.AccountCode, t.CostCenterID, t.IsActive, t.Notes, t.CreatedAt FROM StockParties AS t
```

## qryLocStockParties

StockParties بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT StockPartyID, PartyCode, Nz(PartyNameEn, LocArabicName) AS PartyName, PartyNameEn, PartyType, AccountCode, CostCenterID, IsActive, Notes, CreatedAt FROM qryLocStockParties1
```

## qryLocBanks1

Banks للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.BankID, t.BankName AS LocArabicName, t.BankNameEn, t.AccountNo, t.IBAN, t.OpeningBalance, t.OpeningDate, t.IsActive, t.Notes, t.CreatedAt FROM Banks AS t
```

## qryLocBanks

Banks بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT BankID, Nz(BankNameEn, LocArabicName) AS BankName, BankNameEn, AccountNo, IBAN, OpeningBalance, OpeningDate, IsActive, Notes, CreatedAt FROM qryLocBanks1
```

## qryLocCostCenters1

CostCenters للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.CostCenterID, t.CenterCode, t.CenterName AS LocArabicName, t.CenterNameEn, t.IsDefault, t.IsActive, t.Notes, t.CreatedAt FROM CostCenters AS t
```

## qryLocCostCenters

CostCenters بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT CostCenterID, CenterCode, Nz(CenterNameEn, LocArabicName) AS CenterName, CenterNameEn, IsDefault, IsActive, Notes, CreatedAt FROM qryLocCostCenters1
```

## qryLocSalesReps1

SalesReps للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.SalesRepID, t.RepCode, t.RepName AS LocArabicName, t.RepNameEn, t.Mobile, t.EmployeeID, t.Region, t.CostCenterID, t.CommissionRate, t.CommissionBase, t.CreditLimit, t.MaxDiscountPercent, t.IsActive, t.Notes, t.CreatedAt FROM SalesReps AS t
```

## qryLocSalesReps

SalesReps بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT SalesRepID, RepCode, Nz(RepNameEn, LocArabicName) AS RepName, RepNameEn, Mobile, EmployeeID, Region, CostCenterID, CommissionRate, CommissionBase, CreditLimit, MaxDiscountPercent, IsActive, Notes, CreatedAt FROM qryLocSalesReps1
```

## qryLocPriceLists1

PriceLists للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.PriceListID, t.ListName AS LocArabicName, t.ListNameEn, t.DiscountPercent, t.IsActive, t.Notes, t.CreatedAt FROM PriceLists AS t
```

## qryLocPriceLists

PriceLists بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT PriceListID, Nz(ListNameEn, LocArabicName) AS ListName, ListNameEn, DiscountPercent, IsActive, Notes, CreatedAt FROM qryLocPriceLists1
```

## qryLocCurrencies1

Currencies للواجهة الإنجليزية (خطوة 1)

```sql
SELECT t.CurrencyCode, t.CurrencyName AS LocArabicName, t.CurrencyNameEn, t.Symbol, t.DecimalPlaces, t.SortOrder, t.IsActive FROM Currencies AS t
```

## qryLocCurrencies

Currencies بالأسماء الإنجليزية (الواجهة الإنجليزية)

```sql
SELECT CurrencyCode, Nz(CurrencyNameEn, LocArabicName) AS CurrencyName, CurrencyNameEn, Symbol, DecimalPlaces, SortOrder, IsActive FROM qryLocCurrencies1
```

## qrySalesDocuments

مستندات البيع: الفواتير (+) والمرتجعات (−) بقيم موقّعة

```sql
SELECT 'SALE' AS DocType, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.InvoiceDate AS DocDate, h.CustomerID, h.EmployeeID, h.PaymentType,
       h.TaxableAmount AS NetAmount, h.Tax AS VATAmount, h.TotalAmount AS GrossAmount,
       h.PaidAmount AS SettledAmount, h.RemainingAmount AS OnAccount
FROM SalesInvoices AS h
UNION ALL
SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, r.CustomerID, r.EmployeeID,
       r.RefundType, -r.TaxableAmount, -r.Tax, -r.TotalAmount, -r.RefundedAmount,
       -(r.TotalAmount - r.RefundedAmount)
FROM SalesReturns AS r
```

## qrySalesLineItems

أسطر البيع والمرتجعات مع التكلفة (أساس تحليل المنتجات والأرباح)

```sql
SELECT 'SALE' AS DocType, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.InvoiceDate AS DocDate, h.CustomerID, d.ProductID, d.Quantity * d.UnitFactor AS SignedQty,
       d.Quantity * d.UnitFactor AS SoldQty, CCur(0) AS ReturnedQty, d.NetAmount AS LineNet,
       d.Tax AS LineVAT, d.LineTotal AS LineGross, d.Quantity * d.UnitCost AS LineCost
FROM SalesInvoices AS h INNER JOIN SalesInvoiceDetails AS d
     ON h.SalesInvoiceID = d.SalesInvoiceID
UNION ALL
SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, r.CustomerID, d.ProductID,
       -d.Quantity * d.UnitFactor, CCur(0), d.Quantity * d.UnitFactor, -d.NetAmount, -d.Tax, -d.LineTotal,
       IIf(d.ReturnToStock, -d.Quantity * d.UnitCost, 0)
FROM SalesReturns AS r INNER JOIN SalesReturnDetails AS d
     ON r.SalesReturnID = d.SalesReturnID
```

## qrySalesLinesInPeriod

أسطر البيع والمرتجعات داخل الفترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT * FROM qrySalesLineItems
WHERE DocDate >= QDate('PeriodStart') AND DocDate < QDate('PeriodEnd')
```

## DailySalesQuery

المبيعات اليومية: عدد الفواتير والمرتجعات والصافي والنقدي والآجل

```sql
SELECT DateValue(DocDate) AS SaleDate,
       Sum(IIf(DocType = 'SALE', 1, 0)) AS InvoiceCount,
       Sum(IIf(DocType = 'RETURN', 1, 0)) AS ReturnCount,
       Sum(IIf(DocType = 'SALE', NetAmount, 0)) AS SalesExVAT,
       -Sum(IIf(DocType = 'RETURN', NetAmount, 0)) AS ReturnsExVAT,
       Sum(NetAmount) AS NetSalesExVAT, Sum(VATAmount) AS NetVAT,
       Sum(GrossAmount) AS NetSalesTotal,
       Sum(IIf(DocType = 'SALE' AND PaymentType = 'CASH', GrossAmount, 0)) AS CashSales,
       Sum(IIf(DocType = 'SALE' AND PaymentType = 'CREDIT', GrossAmount, 0)) AS CreditSales,
       Sum(SettledAmount) AS CollectedAmount
FROM qrySalesDocuments
GROUP BY DateValue(DocDate)
ORDER BY DateValue(DocDate) DESC
```

## qrySalesMonthlyDocs

تجميع شهري لمستندات البيع

```sql
SELECT Year(DocDate) AS SalesYear, Month(DocDate) AS SalesMonth,
       Sum(IIf(DocType = 'SALE', 1, 0)) AS InvoiceCount,
       Sum(IIf(DocType = 'RETURN', 1, 0)) AS ReturnCount,
       Sum(NetAmount) AS NetSalesExVAT, Sum(VATAmount) AS NetVAT,
       Sum(GrossAmount) AS NetSalesTotal
FROM qrySalesDocuments
GROUP BY Year(DocDate), Month(DocDate)
```

## qrySalesMonthlyCost

تكلفة البضاعة المباعة شهريًا

```sql
SELECT Year(DocDate) AS SalesYear, Month(DocDate) AS SalesMonth, Sum(LineCost) AS MonthCost
FROM qrySalesLineItems
GROUP BY Year(DocDate), Month(DocDate)
```

## MonthlySalesQuery

المبيعات الشهرية مع التكلفة ومجمل الربح

```sql
SELECT d.SalesYear, d.SalesMonth, d.InvoiceCount, d.ReturnCount, d.NetSalesExVAT,
       d.NetVAT, d.NetSalesTotal, CCur(Nz(c.MonthCost, 0)) AS CostOfSales,
       d.NetSalesExVAT - CCur(Nz(c.MonthCost, 0)) AS GrossProfit
FROM qrySalesMonthlyDocs AS d LEFT JOIN qrySalesMonthlyCost AS c
     ON (d.SalesYear = c.SalesYear AND d.SalesMonth = c.SalesMonth)
ORDER BY d.SalesYear DESC, d.SalesMonth DESC
```

## SalesByPeriodQuery

فواتير ومرتجعات البيع خلال فترة مع العميل والكاشير

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT s.DocType, s.DocID, s.DocNumber, s.DocDate, s.CustomerID, c.CustomerName,
       e.EmployeeName, s.PaymentType, s.NetAmount, s.VATAmount, s.GrossAmount,
       s.SettledAmount, s.OnAccount
FROM (qrySalesDocuments AS s INNER JOIN [@Customers] AS c ON s.CustomerID = c.CustomerID)
     INNER JOIN Employees AS e ON s.EmployeeID = e.EmployeeID
WHERE s.DocDate >= QDate('PeriodStart') AND s.DocDate < QDate('PeriodEnd')
ORDER BY s.DocDate
```

## SalesByProductQuery

المبيعات حسب المنتج خلال فترة (كمية، صافي، تكلفة، ربح)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT p.ProductID, p.ProductCode, p.ProductName, c.CategoryName,
       Sum(l.SoldQty) AS QtySold, Sum(l.ReturnedQty) AS QtyReturned, Sum(l.SignedQty) AS NetQty,
       Sum(l.LineNet) AS NetSales, Sum(l.LineVAT) AS SalesVAT, Sum(l.LineGross) AS SalesTotal,
       Sum(l.LineCost) AS CostOfSales, Sum(l.LineNet) - Sum(l.LineCost) AS GrossProfit
FROM (qrySalesLinesInPeriod AS l INNER JOIN Products AS p ON l.ProductID = p.ProductID)
     INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID
GROUP BY p.ProductID, p.ProductCode, p.ProductName, c.CategoryName
ORDER BY p.ProductName
```

## BestSellingProductsQuery

أفضل المنتجات مبيعًا خلال فترة (حسب صافي الكمية)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT * FROM SalesByProductQuery
ORDER BY NetQty DESC, NetSales DESC
```

## SalesByCategoryQuery

المبيعات حسب التصنيف خلال فترة (للرسم الدائري)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT CategoryName, Count(*) AS ProductCount, Sum(NetQty) AS CategoryQty,
       Sum(NetSales) AS CategoryNet, Sum(SalesTotal) AS CategoryTotal, Sum(GrossProfit) AS CategoryProfit
FROM SalesByProductQuery
GROUP BY CategoryName
ORDER BY Sum(SalesTotal) DESC
```

## LeastSellingProductsQuery

أقل المنتجات مبيعًا خلال فترة (تشمل المنتجات التي لم تُبع)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT p.ProductID, p.ProductCode, p.ProductName, c.CategoryName, p.CurrentQuantity,
       CCur(Nz(s.NetQty, 0)) AS NetQtySold, CCur(Nz(s.NetSales, 0)) AS NetSalesAmount
FROM (Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)
     LEFT JOIN SalesByProductQuery AS s ON p.ProductID = s.ProductID
WHERE p.IsActive <> 0
ORDER BY CCur(Nz(s.NetQty, 0)), p.ProductName
```

## qryPurchaseDocuments

مستندات الشراء: الفواتير (+) والمرتجعات (−)

```sql
SELECT 'PURCHASE' AS DocType, h.PurchaseInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.SupplierInvoiceNo AS SupplierRef, h.InvoiceDate AS DocDate, h.SupplierID,
       h.PaymentType, h.TaxableAmount AS NetAmount, h.Tax AS VATAmount,
       h.TotalAmount AS GrossAmount, h.PaidAmount AS SettledAmount,
       h.RemainingAmount AS OnAccount
FROM PurchaseInvoices AS h
UNION ALL
SELECT 'RETURN', r.PurchaseReturnID, r.ReturnNumber, Null, r.ReturnDate, r.SupplierID,
       r.RefundType, -r.TaxableAmount, -r.Tax, -r.TotalAmount, -r.RefundedAmount,
       -(r.TotalAmount - r.RefundedAmount)
FROM PurchaseReturns AS r
```

## PurchasesQuery

فواتير ومرتجعات الشراء خلال فترة مع المورد

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT d.DocType, d.DocID, d.DocNumber, d.SupplierRef, d.DocDate, d.SupplierID,
       s.SupplierName, d.PaymentType, d.NetAmount, d.VATAmount, d.GrossAmount,
       d.SettledAmount, d.OnAccount
FROM qryPurchaseDocuments AS d INNER JOIN [@Suppliers] AS s ON d.SupplierID = s.SupplierID
WHERE d.DocDate >= QDate('PeriodStart') AND d.DocDate < QDate('PeriodEnd')
ORDER BY d.DocDate
```

## qryProductLedger

رصيد كل منتج من دفتر حركة المخزون

```sql
SELECT ProductID, Sum(Quantity) AS LedgerQty, Max(TransactionDate) AS LastMovementDate
FROM InventoryTransactions
GROUP BY ProductID
```

## qryWarehouseStock

رصيد كل منتج في كل مخزن من دفتر حركة المخزون (docs/57)

```sql
SELECT ProductID, WarehouseID, Sum(Quantity) AS StockQty, Max(TransactionDate) AS LastMovementDate
FROM InventoryTransactions
GROUP BY ProductID, WarehouseID
```

## StockByWarehouseQuery

أرصدة الأصناف لكل مخزن: الكمية والقيمة بمتوسط التكلفة

```sql
SELECT q.WarehouseID, w.WarehouseName, p.ProductID, p.ProductCode, p.ProductName, c.CategoryName,
       q.StockQty, p.AverageCost, q.StockQty * p.AverageCost AS StockCostValue, q.LastMovementDate
FROM ((qryWarehouseStock AS q INNER JOIN [@Warehouses] AS w ON q.WarehouseID = w.WarehouseID)
      INNER JOIN Products AS p ON q.ProductID = p.ProductID)
     INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID
WHERE q.StockQty <> 0
ORDER BY w.WarehouseName, p.ProductName
```

## qryProductLastSale

تاريخ آخر بيع لكل منتج

```sql
SELECT d.ProductID, Max(h.InvoiceDate) AS LastSaleDate
FROM SalesInvoiceDetails AS d INNER JOIN SalesInvoices AS h
     ON d.SalesInvoiceID = h.SalesInvoiceID
GROUP BY d.ProductID
```

## StockBalanceQuery

المخزون الحالي: الكمية والقيمة بالتكلفة وبسعر البيع ومطابقتها مع الحركات

```sql
SELECT p.ProductID, p.ProductCode, p.Barcode, p.ProductName, c.CategoryName, u.UnitName,
       p.ProductLocation, p.CurrentQuantity, p.MinimumQuantity, p.AverageCost, p.SellingPrice,
       p.CurrentQuantity * p.AverageCost AS StockCostValue,
       p.CurrentQuantity * p.SellingPrice AS StockSalesValue,
       CCur(Nz(l.LedgerQty, 0)) AS LedgerQuantity,
       p.CurrentQuantity - CCur(Nz(l.LedgerQty, 0)) AS QuantityMismatch,
       IIf(p.CurrentQuantity <= p.MinimumQuantity, True, False) AS IsLowStock, p.IsActive
FROM ((Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)
      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)
     LEFT JOIN qryProductLedger AS l ON p.ProductID = l.ProductID
ORDER BY p.ProductName
```

## LowStockQuery

المنتجات منخفضة المخزون: CurrentQuantity <= MinimumQuantity

```sql
SELECT p.ProductID, p.ProductCode, p.Barcode, p.ProductName, c.CategoryName,
       p.CurrentQuantity, p.MinimumQuantity, p.MinimumQuantity - p.CurrentQuantity AS ShortageQty,
       s.SupplierName, s.Mobile AS SupplierMobile
FROM (Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)
     LEFT JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID
WHERE p.IsActive <> 0 AND p.TrackStock <> 0 AND p.CurrentQuantity <= p.MinimumQuantity
ORDER BY p.MinimumQuantity - p.CurrentQuantity DESC, p.ProductName
```

## ProductMovementQuery

حركة منتج خلال فترة مع رصيد أول المدة (الرصيد التراكمي في التقرير)

المعاملات: `PeriodStart`, `PeriodEnd`, `ProductID`

```sql
SELECT 1 AS SortKey, t.TransactionID, t.TransactionDate AS MovementDate,
       tt.TypeName AS MovementType, t.ReferenceNumber,
       IIf(t.Quantity > 0, t.Quantity, 0) AS QtyIn, IIf(t.Quantity < 0, -t.Quantity, 0) AS QtyOut,
       t.Quantity AS NetQty, t.UnitCost, t.Notes
FROM InventoryTransactions AS t INNER JOIN [@TransactionTypes] AS tt
     ON t.TransactionTypeID = tt.TransactionTypeID
WHERE t.ProductID = QLong('ProductID') AND t.TransactionDate >= QDate('PeriodStart') AND t.TransactionDate < QDate('PeriodEnd')
UNION ALL
SELECT 0, 0, QDate('PeriodStart'), 'رصيد أول المدة', Null,
       IIf(CCur(Nz(Sum(o.Quantity), 0)) > 0, CCur(Nz(Sum(o.Quantity), 0)), 0),
       IIf(CCur(Nz(Sum(o.Quantity), 0)) < 0, -CCur(Nz(Sum(o.Quantity), 0)), 0),
       CCur(Nz(Sum(o.Quantity), 0)), Null, Null
FROM InventoryTransactions AS o
WHERE o.ProductID = QLong('ProductID') AND o.TransactionDate < QDate('PeriodStart')
ORDER BY SortKey, MovementDate, TransactionID
```

## qryStockMoveParty

الجهة الأخرى لكل حركة مخزون: العميل، أو المورد، أو جهة السند، أو المخزن الآخر في التحويل

```sql
SELECT t.TransactionID, c.CustomerName AS PartyName
FROM (InventoryTransactions AS t INNER JOIN SalesInvoices AS h ON t.ReferenceID = h.SalesInvoiceID)
     INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
WHERE t.ReferenceType = 'SALE'
UNION ALL
SELECT t.TransactionID, c.CustomerName
FROM (InventoryTransactions AS t INNER JOIN SalesReturns AS r ON t.ReferenceID = r.SalesReturnID)
     INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID
WHERE t.ReferenceType = 'SALES_RETURN'
UNION ALL
SELECT t.TransactionID, s.SupplierName
FROM (InventoryTransactions AS t INNER JOIN PurchaseInvoices AS h ON t.ReferenceID = h.PurchaseInvoiceID)
     INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE t.ReferenceType = 'PURCHASE'
UNION ALL
SELECT t.TransactionID, s.SupplierName
FROM (InventoryTransactions AS t INNER JOIN PurchaseReturns AS r ON t.ReferenceID = r.PurchaseReturnID)
     INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID
WHERE t.ReferenceType = 'PURCHASE_RETURN'
UNION ALL
SELECT t.TransactionID, p.PartyName
FROM (InventoryTransactions AS t INNER JOIN StockDocuments AS d ON t.ReferenceID = d.StockDocumentID)
     INNER JOIN [@StockParties] AS p ON d.StockPartyID = p.StockPartyID
WHERE t.ReferenceType = 'STOCK_DOC'
UNION ALL
SELECT t.TransactionID, c.CustomerName
FROM (InventoryTransactions AS t INNER JOIN StockNotes AS n ON t.ReferenceID = n.StockNoteID)
     INNER JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID
WHERE t.ReferenceType = 'STOCK_NOTE' AND n.NoteType = 'DELIVERY'
UNION ALL
SELECT t.TransactionID, s.SupplierName
FROM (InventoryTransactions AS t INNER JOIN StockNotes AS n ON t.ReferenceID = n.StockNoteID)
     INNER JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID
WHERE t.ReferenceType = 'STOCK_NOTE' AND n.NoteType = 'RECEIPT'
UNION ALL
SELECT t.TransactionID, w.WarehouseName
FROM (InventoryTransactions AS t INNER JOIN StockTransfers AS x ON t.ReferenceID = x.StockTransferID)
     INNER JOIN [@Warehouses] AS w ON x.ToWarehouseID = w.WarehouseID
WHERE t.ReferenceType = 'TRANSFER' AND t.Quantity < 0
UNION ALL
SELECT t.TransactionID, w.WarehouseName
FROM (InventoryTransactions AS t INNER JOIN StockTransfers AS x ON t.ReferenceID = x.StockTransferID)
     INNER JOIN [@Warehouses] AS w ON x.FromWarehouseID = w.WarehouseID
WHERE t.ReferenceType = 'TRANSFER' AND t.Quantity > 0
UNION ALL
SELECT t.TransactionID, s.SupplierName
FROM (InventoryTransactions AS t INNER JOIN LandedCosts AS l ON t.ReferenceID = l.LandedCostID)
     INNER JOIN [@Suppliers] AS s ON l.SupplierID = s.SupplierID
WHERE t.ReferenceType = 'LANDED_COST'
UNION ALL
SELECT t.TransactionID, p.ProductName
FROM (InventoryTransactions AS t INNER JOIN AssemblyOrders AS o ON t.ReferenceID = o.AssemblyID)
     INNER JOIN Products AS p ON o.ProductID = p.ProductID
WHERE t.ReferenceType = 'ASSEMBLY' AND t.Quantity < 0
```

## ItemCardQuery

كارت الصنف: رصيد أول المدة بالكمية والقيمة، ثم كل حركة في مخزن (أو كل المخازن) خلال فترة

المعاملات: `PeriodStart`, `PeriodEnd`, `ProductID`, `WarehouseID`

```sql
SELECT 1 AS SortKey, t.TransactionID AS MoveID, t.TransactionDate AS MovementDate, tt.TypeName AS MovementType,
       t.ReferenceNumber, w.WarehouseName, m.PartyName,
       IIf(t.Quantity > 0, t.Quantity, 0) AS QtyIn, IIf(t.Quantity < 0, -t.Quantity, 0) AS QtyOut,
       t.Quantity AS NetQty, CCur(Nz(t.UnitCost, 0)) AS MoveCost,
       IIf(t.Quantity > 0, CCur(t.Quantity * CCur(Nz(t.UnitCost, 0))), 0) AS ValueIn,
       IIf(t.Quantity < 0, CCur(-t.Quantity * CCur(Nz(t.UnitCost, 0))), 0) AS ValueOut,
       CCur(t.Quantity * CCur(Nz(t.UnitCost, 0))) AS NetValue, t.Notes
FROM ((InventoryTransactions AS t INNER JOIN [@TransactionTypes] AS tt ON t.TransactionTypeID = tt.TransactionTypeID)
      INNER JOIN [@Warehouses] AS w ON t.WarehouseID = w.WarehouseID)
     LEFT JOIN qryStockMoveParty AS m ON t.TransactionID = m.TransactionID
WHERE t.ProductID = QLong('ProductID') AND t.TransactionDate >= QDate('PeriodStart') AND t.TransactionDate < QDate('PeriodEnd')
  AND (QLong('WarehouseID') = 0 OR t.WarehouseID = QLong('WarehouseID'))
UNION ALL
SELECT 0, 0, QDate('PeriodStart'), 'رصيد أول المدة', Null, Null, Null,
       IIf(CCur(Nz(Sum(o.Quantity), 0)) > 0, CCur(Nz(Sum(o.Quantity), 0)), 0),
       IIf(CCur(Nz(Sum(o.Quantity), 0)) < 0, -CCur(Nz(Sum(o.Quantity), 0)), 0),
       CCur(Nz(Sum(o.Quantity), 0)), Null,
       IIf(CCur(Nz(Sum(CCur(o.Quantity * o.UnitCost)), 0)) > 0, CCur(Nz(Sum(CCur(o.Quantity * o.UnitCost)), 0)), 0),
       IIf(CCur(Nz(Sum(CCur(o.Quantity * o.UnitCost)), 0)) < 0, -CCur(Nz(Sum(CCur(o.Quantity * o.UnitCost)), 0)), 0),
       CCur(Nz(Sum(CCur(o.Quantity * o.UnitCost)), 0)), Null
FROM InventoryTransactions AS o
WHERE o.ProductID = QLong('ProductID') AND o.TransactionDate < QDate('PeriodStart')
  AND (QLong('WarehouseID') = 0 OR o.WarehouseID = QLong('WarehouseID'))
ORDER BY SortKey, MovementDate, MoveID
```

## StockValueByWarehouseQuery

تقييم المخزون لكل مخزن: عدد الأصناف والكمية والقيمة بالتكلفة وبسعر البيع

```sql
SELECT q.WarehouseID, w.WarehouseName, Min(IIf(q.WarehouseID = 1, 1400, 140000 + q.WarehouseID)) AS StockAccount,
       Count(*) AS ProductCount, Sum(q.StockQty) AS TotalQuantity,
       Sum(q.StockQty * p.AverageCost) AS StockCostValue, Sum(q.StockQty * p.SellingPrice) AS StockSalesValue
FROM (qryWarehouseStock AS q INNER JOIN [@Warehouses] AS w ON q.WarehouseID = w.WarehouseID)
     INNER JOIN Products AS p ON q.ProductID = p.ProductID
WHERE q.StockQty <> 0
GROUP BY q.WarehouseID, w.WarehouseName
ORDER BY q.WarehouseID
```

## StockCountDiffQuery

فروقات الجرد المرحّلة لكل مخزن: العجز والزيادة وقيمتهما كما رُحّلت

```sql
SELECT c.StockCountID, c.CountNumber, c.CountDate, c.WarehouseID, w.WarehouseName, p.ProductID, p.ProductCode,
       p.ProductName, IIf(t.Quantity < 0, -t.Quantity, 0) AS ShortQty, IIf(t.Quantity > 0, t.Quantity, 0) AS ExtraQty,
       t.UnitCost, CCur(t.Quantity * t.UnitCost) AS DiffValue
FROM ((InventoryTransactions AS t INNER JOIN StockCounts AS c ON t.ReferenceID = c.StockCountID)
      INNER JOIN [@Warehouses] AS w ON c.WarehouseID = w.WarehouseID)
     INNER JOIN Products AS p ON t.ProductID = p.ProductID
WHERE t.ReferenceType = 'STOCK_COUNT'
ORDER BY c.CountDate, p.ProductName
```

## SlowMovingProductsQuery

المنتجات غير المتحركة: لها رصيد ولم تُبع منذ عدد الأيام المحدد في الإعدادات

```sql
SELECT p.ProductID, p.ProductCode, p.ProductName, c.CategoryName, p.CurrentQuantity,
       p.AverageCost, p.CurrentQuantity * p.AverageCost AS StockCostValue, ls.LastSaleDate,
       DateDiff('d', Nz(ls.LastSaleDate, p.CreatedAt), Date()) AS DaysWithoutSale
FROM (Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID)
     LEFT JOIN qryProductLastSale AS ls ON p.ProductID = ls.ProductID
WHERE p.IsActive <> 0 AND p.CurrentQuantity > 0
  AND DateDiff('d', Nz(ls.LastSaleDate, p.CreatedAt), Date()) >=
      (SELECT SlowMovingDays FROM Settings)
ORDER BY DateDiff('d', Nz(ls.LastSaleDate, p.CreatedAt), Date()) DESC
```

## StockByCategoryQuery

المخزون حسب التصنيف: عدد المنتجات والكمية والقيمة

```sql
SELECT c.CategoryID, c.CategoryName, Count(*) AS ProductCount,
       Sum(p.CurrentQuantity) AS TotalQuantity,
       Sum(p.CurrentQuantity * p.AverageCost) AS StockCostValue,
       Sum(p.CurrentQuantity * p.SellingPrice) AS StockSalesValue
FROM Products AS p INNER JOIN [@Categories] AS c ON p.CategoryID = c.CategoryID
WHERE p.IsActive <> 0
GROUP BY c.CategoryID, c.CategoryName
ORDER BY c.CategoryName
```

## StockCountQuery

تفاصيل جلسات الجرد: الكمية المسجلة والفعلية والفرق وقيمته

```sql
SELECT c.StockCountID, c.CountNumber, c.CountDate, c.Status, c.CategoryID, g.CategoryName,
       c.WarehouseID, w.WarehouseName,
       d.ProductID, p.ProductCode, p.ProductName, d.SystemQuantity, d.ActualQuantity, d.Difference,
       d.UnitCost, d.DifferenceValue, d.Notes
FROM (((StockCountDetails AS d INNER JOIN StockCounts AS c ON d.StockCountID = c.StockCountID)
       INNER JOIN Products AS p ON d.ProductID = p.ProductID)
      LEFT JOIN [@Categories] AS g ON c.CategoryID = g.CategoryID)
     LEFT JOIN [@Warehouses] AS w ON c.WarehouseID = w.WarehouseID
ORDER BY c.StockCountID, p.ProductName
```

## qryCustomerOpening

الرصيد الافتتاحي لكل عميل بتاريخ بدء التشغيل

```sql
SELECT c.CustomerID, c.CustomerName, c.OpeningBalance,
       IIf(st.OpeningDate Is Null, c.CreatedAt, st.OpeningDate) AS OpeningOn
FROM [@Customers] AS c, Settings AS st
WHERE st.SettingID = 1 AND c.OpeningBalance <> 0
```

## qrySupplierOpening

الرصيد الافتتاحي لكل مورد بتاريخ بدء التشغيل

```sql
SELECT s.SupplierID, s.SupplierName, s.OpeningBalance,
       IIf(st.OpeningDate Is Null, s.CreatedAt, st.OpeningDate) AS OpeningOn
FROM [@Suppliers] AS s, Settings AS st
WHERE st.SettingID = 1 AND s.OpeningBalance <> 0
```

## qryOpeningAccountLines

الأرصدة الافتتاحية للحسابات العامة بتاريخ بدء التشغيل (لا شيء قبل حفظ التاريخ)

```sql
SELECT o.OpeningLineID, o.AccountCode AS LineAccount, o.Debit AS LineDebit, o.Credit AS LineCredit, a.AccountName,
       st.OpeningDate AS OpeningOn
FROM (OpeningBalances AS o INNER JOIN [@Accounts] AS a ON o.AccountCode = a.AccountCode), Settings AS st
WHERE st.SettingID = 1 AND st.OpeningDate Is Not Null
```

## qryOpeningTotals

حساب إجمالي الأرصدة الافتتاحية (3900): مدينه ودائنه حسب مصدر الرصيد

```sql
SELECT e.SourceType, t.TypeName, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit
FROM (JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)
     INNER JOIN [@JournalSourceTypes] AS t ON e.SourceType = t.SourceType
WHERE l.AccountCode = 3900
GROUP BY e.SourceType, t.TypeName
```

## qryCustomerLedger

دفتر حساب العملاء: مدين (عليه) / دائن (له)

```sql
SELECT h.CustomerID, h.InvoiceDate AS EntryDate, 'SALE' AS EntryType,
       'فاتورة بيع' AS EntryTypeName, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.TotalAmount AS Debit, h.PaidAmount AS Credit
FROM SalesInvoices AS h
UNION ALL
SELECT r.CustomerID, r.ReturnDate, 'SALES_RETURN', 'مرتجع بيع', r.SalesReturnID, r.ReturnNumber,
       r.RefundedAmount, r.TotalAmount
FROM SalesReturns AS r
UNION ALL
SELECT p.CustomerID, p.PaymentDate, 'PAYMENT', 'سند قبض', p.PaymentID, p.PaymentNumber,
       CCur(0), p.Amount
FROM CustomerPayments AS p
UNION ALL
SELECT c.CustomerID, c.OpeningOn, 'OPENING', 'رصيد افتتاحي', 0, '-',
       IIf(c.OpeningBalance > 0, c.OpeningBalance, 0),
       IIf(c.OpeningBalance < 0, -c.OpeningBalance, 0)
FROM qryCustomerOpening AS c
UNION ALL
SELECT q.CustomerID, q.IssueDate, 'CHEQUE', 'شيك وارد', q.ChequeID, q.ChequeNo, CCur(0), q.Amount
FROM Cheques AS q
WHERE q.Direction = 'IN'
UNION ALL
SELECT q.CustomerID, q.StatusDate, 'CHEQUE_BOUNCE', 'شيك مرتد', q.ChequeID, q.ChequeNo, q.Amount, CCur(0)
FROM Cheques AS q
WHERE q.Direction = 'IN' AND q.Status = 'BOUNCED'
```

## qryCustomerLedgerTotals

مجاميع حساب كل عميل

```sql
SELECT CustomerID, Sum(Debit) AS TotalDebit, Sum(Credit) AS TotalCredit,
       Max(EntryDate) AS LastEntryDate
FROM qryCustomerLedger
GROUP BY CustomerID
```

## CustomerBalanceQuery

رصيد كل عميل محسوبًا من الحركات (موجب = عليه للمحل)

```sql
SELECT c.CustomerID, c.CustomerName, c.Mobile, c.CreditLimit, c.AllowCredit, c.IsActive,
       CCur(Nz(l.TotalDebit, 0)) AS DebitTotal, CCur(Nz(l.TotalCredit, 0)) AS CreditTotal,
       CCur(Nz(l.TotalDebit, 0)) - CCur(Nz(l.TotalCredit, 0)) AS Balance,
       c.CurrentBalance AS CachedBalance, l.LastEntryDate
FROM [@Customers] AS c LEFT JOIN qryCustomerLedgerTotals AS l ON c.CustomerID = l.CustomerID
ORDER BY c.CustomerName
```

## CustomersWithDebtQuery

العملاء الذين عليهم مبالغ مستحقة

```sql
SELECT * FROM CustomerBalanceQuery
WHERE Balance > 0
ORDER BY Balance DESC
```

## CustomerStatementQuery

كشف حساب عميل لفترة: رصيد سابق ثم الحركات

المعاملات: `PeriodStart`, `PeriodEnd`, `CustomerID`

```sql
SELECT 1 AS SortKey, l.EntryDate, l.EntryType, l.EntryTypeName, l.DocNumber, l.Debit, l.Credit
FROM qryCustomerLedger AS l
WHERE l.CustomerID = QLong('CustomerID') AND l.EntryDate >= QDate('PeriodStart') AND l.EntryDate < QDate('PeriodEnd')
UNION ALL
SELECT 0, QDate('PeriodStart'), 'BALANCE_FWD', 'رصيد سابق', '-',
       IIf(CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)) > 0, CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)), 0),
       IIf(CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)) < 0, CCur(Nz(Sum(o.Credit), 0)) - CCur(Nz(Sum(o.Debit), 0)), 0)
FROM qryCustomerLedger AS o
WHERE o.CustomerID = QLong('CustomerID') AND o.EntryDate < QDate('PeriodStart')
ORDER BY SortKey, EntryDate
```

## qrySupplierLedger

دفتر حساب الموردين: دائن (للمورد) / مدين (سُدِّد له)

```sql
SELECT h.SupplierID, h.InvoiceDate AS EntryDate, 'PURCHASE' AS EntryType,
       'فاتورة شراء' AS EntryTypeName, h.PurchaseInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.PaidAmount AS Debit, h.TotalAmount AS Credit
FROM PurchaseInvoices AS h
UNION ALL
SELECT r.SupplierID, r.ReturnDate, 'PURCHASE_RETURN', 'مرتجع شراء', r.PurchaseReturnID,
       r.ReturnNumber, r.TotalAmount, r.RefundedAmount
FROM PurchaseReturns AS r
UNION ALL
SELECT p.SupplierID, p.PaymentDate, 'PAYMENT', 'سند صرف', p.PaymentID, p.PaymentNumber,
       p.Amount, CCur(0)
FROM SupplierPayments AS p
UNION ALL
SELECT s.SupplierID, s.OpeningOn, 'OPENING', 'رصيد افتتاحي', 0, '-',
       IIf(s.OpeningBalance < 0, -s.OpeningBalance, 0),
       IIf(s.OpeningBalance > 0, s.OpeningBalance, 0)
FROM qrySupplierOpening AS s
UNION ALL
SELECT q.SupplierID, q.IssueDate, 'CHEQUE', 'شيك صادر', q.ChequeID, q.ChequeNo, q.Amount, CCur(0)
FROM Cheques AS q
WHERE q.Direction = 'OUT'
UNION ALL
SELECT q.SupplierID, q.StatusDate, 'CHEQUE_BOUNCE', 'شيك مرتد', q.ChequeID, q.ChequeNo, CCur(0), q.Amount
FROM Cheques AS q
WHERE q.Direction = 'OUT' AND q.Status = 'BOUNCED'
UNION ALL
SELECT l.SupplierID, l.CostDate, 'LANDED_COST', 'تكاليف استيراد', l.LandedCostID, l.CostNumber, CCur(0), l.TotalAmount
FROM LandedCosts AS l
WHERE l.Status = 'POSTED'
```

## qrySupplierLedgerTotals

مجاميع حساب كل مورد

```sql
SELECT SupplierID, Sum(Debit) AS TotalDebit, Sum(Credit) AS TotalCredit,
       Max(EntryDate) AS LastEntryDate
FROM qrySupplierLedger
GROUP BY SupplierID
```

## SupplierBalanceQuery

رصيد كل مورد محسوبًا من الحركات (موجب = مستحق للمورد)

```sql
SELECT s.SupplierID, s.SupplierName, s.ContactPerson, s.Mobile, s.IsActive,
       CCur(Nz(l.TotalDebit, 0)) AS DebitTotal, CCur(Nz(l.TotalCredit, 0)) AS CreditTotal,
       CCur(Nz(l.TotalCredit, 0)) - CCur(Nz(l.TotalDebit, 0)) AS Balance,
       s.CurrentBalance AS CachedBalance, l.LastEntryDate
FROM [@Suppliers] AS s LEFT JOIN qrySupplierLedgerTotals AS l ON s.SupplierID = l.SupplierID
ORDER BY s.SupplierName
```

## qrySupplierFxMoves

حركات أرصدة الموردين بعملة كل مستند (الرصيد الافتتاحي والشيكات بعملة البرنامج)

```sql
SELECT h.SupplierID, h.CurrencyCode, h.TotalAmount - h.PaidAmount AS BaseAmount,
       Round((h.TotalAmount - h.PaidAmount) / h.ExchangeRate, 2) AS FxAmount
FROM PurchaseInvoices AS h
UNION ALL
SELECT r.SupplierID, r.CurrencyCode, r.RefundedAmount - r.TotalAmount, Round((r.RefundedAmount - r.TotalAmount) / r.ExchangeRate, 2)
FROM PurchaseReturns AS r
UNION ALL
SELECT p.SupplierID, p.CurrencyCode, -p.Amount, Round(-p.Amount / p.ExchangeRate, 2)
FROM SupplierPayments AS p
UNION ALL
SELECT s.SupplierID, z.CurrencyCode, s.OpeningBalance, s.OpeningBalance
FROM Suppliers AS s, Settings AS z
WHERE z.SettingID = 1 AND s.OpeningBalance <> 0
UNION ALL
SELECT q.SupplierID, z.CurrencyCode, IIf(q.Status = 'BOUNCED', 0, -q.Amount), IIf(q.Status = 'BOUNCED', 0, -q.Amount)
FROM Cheques AS q, Settings AS z
WHERE z.SettingID = 1 AND q.Direction = 'OUT'
UNION ALL
SELECT l.SupplierID, l.CurrencyCode, l.TotalAmount, Round(l.TotalAmount / l.ExchangeRate, 2)
FROM LandedCosts AS l
WHERE l.Status = 'POSTED'
```

## qryLatestRateDates

تاريخ آخر سعر لكل عملة

```sql
SELECT CurrencyCode, Max(RateDate) AS LastRateDate
FROM CurrencyRates
GROUP BY CurrencyCode
```

## qryLatestRates

آخر معامل لكل عملة

```sql
SELECT r.CurrencyCode, r.RateDate, r.Rate
FROM CurrencyRates AS r INNER JOIN qryLatestRateDates AS d
     ON (r.CurrencyCode = d.CurrencyCode AND r.RateDate = d.LastRateDate)
```

## qrySupplierFxTotals

رصيد كل مورد بكل عملة

```sql
SELECT SupplierID, CurrencyCode, Sum(BaseAmount) AS BookBalance, Sum(FxAmount) AS FxBalance
FROM qrySupplierFxMoves
GROUP BY SupplierID, CurrencyCode
```

## SupplierFxBalanceQuery

أرصدة الموردين بالعملات الأجنبية: بالدفاتر، وبآخر سعر، وفرق العملة غير المحقق

```sql
SELECT s.SupplierName, t.SupplierID, t.CurrencyCode, t.FxBalance, t.BookBalance, l.Rate AS LastRate, l.RateDate AS LastRateDate,
       Round(t.FxBalance * CCur(Nz(l.Rate, 0)), 2) AS RevaluedBalance,
       Round(t.FxBalance * CCur(Nz(l.Rate, 0)), 2) - t.BookBalance AS FxDifference
FROM (qrySupplierFxTotals AS t INNER JOIN [@Suppliers] AS s ON t.SupplierID = s.SupplierID)
      LEFT JOIN qryLatestRates AS l ON t.CurrencyCode = l.CurrencyCode
WHERE t.CurrencyCode <> (SELECT st.CurrencyCode FROM Settings AS st WHERE st.SettingID = 1) AND (t.FxBalance <> 0 OR t.BookBalance <> 0)
```

## SupplierStatementQuery

كشف حساب مورد لفترة: رصيد سابق ثم الحركات

المعاملات: `PeriodStart`, `PeriodEnd`, `SupplierID`

```sql
SELECT 1 AS SortKey, l.EntryDate, l.EntryType, l.EntryTypeName, l.DocNumber, l.Debit, l.Credit
FROM qrySupplierLedger AS l
WHERE l.SupplierID = QLong('SupplierID') AND l.EntryDate >= QDate('PeriodStart') AND l.EntryDate < QDate('PeriodEnd')
UNION ALL
SELECT 0, QDate('PeriodStart'), 'BALANCE_FWD', 'رصيد سابق', '-',
       IIf(CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)) > 0, CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)), 0),
       IIf(CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)) < 0, CCur(Nz(Sum(o.Credit), 0)) - CCur(Nz(Sum(o.Debit), 0)), 0)
FROM qrySupplierLedger AS o
WHERE o.SupplierID = QLong('SupplierID') AND o.EntryDate < QDate('PeriodStart')
ORDER BY SortKey, EntryDate
```

## qryCustomerAllocSums

مجموع ما رُبط من كل سند بالفواتير

```sql
SELECT PaymentID, Sum(Amount) AS SumAllocated
FROM CustomerAllocations
GROUP BY PaymentID
```

## qryCustomerPaymentFree

سندات القبض: المربوط بالفواتير والباقي غير المربوط

```sql
SELECT p.PaymentID, p.CustomerID AS PartyID, p.PaymentNumber, p.PaymentDate, p.Amount,
       CCur(Nz(s.SumAllocated, 0)) AS Allocated, p.Amount - CCur(Nz(s.SumAllocated, 0)) AS Free
FROM CustomerPayments AS p LEFT JOIN qryCustomerAllocSums AS s ON p.PaymentID = s.PaymentID
```

## qryCustomerInvoiceAlloc

مجموع ما رُبط بكل فاتورة من السندات

```sql
SELECT SalesInvoiceID, Sum(Amount) AS SumAllocated
FROM CustomerAllocations
GROUP BY SalesInvoiceID
```

## qryCustomerInvoiceReturns

مرتجعات كل فاتورة المخصومة من رصيد الحساب

```sql
SELECT SalesInvoiceID, Sum(TotalAmount - RefundedAmount) AS SumReturned
FROM SalesReturns
GROUP BY SalesInvoiceID
```

## qryCustomerInvoiceFree

الفواتير الآجلة: المتبقي وما رُبط بها وما يمكن ربطه

```sql
SELECT h.SalesInvoiceID AS InvoiceID, h.CustomerID AS PartyID, h.InvoiceNumber, h.InvoiceDate, h.DueDate,
       h.RemainingAmount, CCur(Nz(a.SumAllocated, 0)) AS Allocated, CCur(Nz(r.SumReturned, 0)) AS Returned,
       h.RemainingAmount - CCur(Nz(a.SumAllocated, 0)) - CCur(Nz(r.SumReturned, 0)) AS Free
FROM (SalesInvoices AS h LEFT JOIN qryCustomerInvoiceAlloc AS a ON h.SalesInvoiceID = a.SalesInvoiceID)
     LEFT JOIN qryCustomerInvoiceReturns AS r ON h.SalesInvoiceID = r.SalesInvoiceID
WHERE h.RemainingAmount > 0
```

## qrySupplierAllocSums

مجموع ما رُبط من كل سند بالفواتير

```sql
SELECT PaymentID, Sum(Amount) AS SumAllocated
FROM SupplierAllocations
GROUP BY PaymentID
```

## qrySupplierPaymentFree

سندات الصرف: المربوط بالفواتير والباقي غير المربوط

```sql
SELECT p.PaymentID, p.SupplierID AS PartyID, p.PaymentNumber, p.PaymentDate, p.Amount,
       CCur(Nz(s.SumAllocated, 0)) AS Allocated, p.Amount - CCur(Nz(s.SumAllocated, 0)) AS Free
FROM SupplierPayments AS p LEFT JOIN qrySupplierAllocSums AS s ON p.PaymentID = s.PaymentID
```

## qrySupplierInvoiceAlloc

مجموع ما رُبط بكل فاتورة من السندات

```sql
SELECT PurchaseInvoiceID, Sum(Amount) AS SumAllocated
FROM SupplierAllocations
GROUP BY PurchaseInvoiceID
```

## qrySupplierInvoiceReturns

مرتجعات كل فاتورة المخصومة من رصيد الحساب

```sql
SELECT PurchaseInvoiceID, Sum(TotalAmount - RefundedAmount) AS SumReturned
FROM PurchaseReturns
GROUP BY PurchaseInvoiceID
```

## qrySupplierInvoiceFree

الفواتير الآجلة: المتبقي وما رُبط بها وما يمكن ربطه

```sql
SELECT h.PurchaseInvoiceID AS InvoiceID, h.SupplierID AS PartyID, h.InvoiceNumber, h.InvoiceDate, h.DueDate,
       h.RemainingAmount, CCur(Nz(a.SumAllocated, 0)) AS Allocated, CCur(Nz(r.SumReturned, 0)) AS Returned,
       h.RemainingAmount - CCur(Nz(a.SumAllocated, 0)) - CCur(Nz(r.SumReturned, 0)) AS Free
FROM (PurchaseInvoices AS h LEFT JOIN qrySupplierInvoiceAlloc AS a ON h.PurchaseInvoiceID = a.PurchaseInvoiceID)
     LEFT JOIN qrySupplierInvoiceReturns AS r ON h.PurchaseInvoiceID = r.PurchaseInvoiceID
WHERE h.RemainingAmount > 0
```

## qryAgingDebits

المستحق على كل عميل وللمورد بالمستند: الفواتير الآجلة والرصيد الافتتاحي

```sql
SELECT 'C' AS PartyKind, h.CustomerID AS PartyID, 'INVOICE' AS DocType, h.SalesInvoiceID AS DocID,
       h.InvoiceNumber AS DocNo, h.InvoiceDate AS DocDate, h.DueDate, c.PaymentTermsDays AS TermsDays,
       h.RemainingAmount AS Amount
FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
WHERE h.RemainingAmount > 0
UNION ALL
SELECT 'C', c.CustomerID, 'OPENING', c.CustomerID, 'رصيد افتتاحي', c.OpeningOn, c.OpeningOn, 0, c.OpeningBalance
FROM qryCustomerOpening AS c
WHERE c.OpeningBalance > 0
UNION ALL
SELECT 'S', h.SupplierID, 'INVOICE', h.PurchaseInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.DueDate,
       s.PaymentTermsDays, h.RemainingAmount
FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE h.RemainingAmount > 0
UNION ALL
SELECT 'S', s.SupplierID, 'OPENING', s.SupplierID, 'رصيد افتتاحي', s.OpeningOn, s.OpeningOn, 0, s.OpeningBalance
FROM qrySupplierOpening AS s
WHERE s.OpeningBalance > 0
```

## qryAgingCredits

ما يسدد المستحق: المرتجعات (على فاتورتها أولًا) والسندات والرصيد الافتتاحي الدائن

```sql
SELECT 'C' AS PartyKind, r.CustomerID AS PartyID, 'RETURN' AS CreditType, r.SalesReturnID AS CreditID,
       r.ReturnNumber AS CreditNo, r.ReturnDate AS CreditDate, r.TotalAmount - r.RefundedAmount AS Amount,
       r.SalesInvoiceID AS TargetID
FROM SalesReturns AS r
WHERE r.TotalAmount - r.RefundedAmount > 0
UNION ALL
SELECT 'C', p.CustomerID, 'PAYMENT', p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount, 0
FROM CustomerPayments AS p
UNION ALL
SELECT 'C', c.CustomerID, 'OPENING', c.CustomerID, 'رصيد افتتاحي', c.OpeningOn, -c.OpeningBalance, 0
FROM qryCustomerOpening AS c
WHERE c.OpeningBalance < 0
UNION ALL
SELECT 'S', r.SupplierID, 'RETURN', r.PurchaseReturnID, r.ReturnNumber, r.ReturnDate, r.TotalAmount - r.RefundedAmount,
       r.PurchaseInvoiceID
FROM PurchaseReturns AS r
WHERE r.TotalAmount - r.RefundedAmount > 0
UNION ALL
SELECT 'S', p.SupplierID, 'PAYMENT', p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount, 0
FROM SupplierPayments AS p
UNION ALL
SELECT 'S', s.SupplierID, 'OPENING', s.SupplierID, 'رصيد افتتاحي', s.OpeningOn, -s.OpeningBalance, 0
FROM qrySupplierOpening AS s
WHERE s.OpeningBalance < 0
UNION ALL
SELECT 'C', q.CustomerID, 'CHEQUE', q.ChequeID, q.ChequeNo, q.IssueDate, q.Amount, 0
FROM Cheques AS q
WHERE q.Direction = 'IN' AND q.Status <> 'BOUNCED'
UNION ALL
SELECT 'S', q.SupplierID, 'CHEQUE', q.ChequeID, q.ChequeNo, q.IssueDate, q.Amount, 0
FROM Cheques AS q
WHERE q.Direction = 'OUT' AND q.Status <> 'BOUNCED'
```

## qryAgingAllocations

ربط السندات بالفواتير (ومنها السند المسجل عن فاتورة قبل الربط)

```sql
SELECT 'C' AS PartyKind, p.CustomerID AS PartyID, a.PaymentID, a.SalesInvoiceID AS InvoiceID, a.Amount
FROM CustomerAllocations AS a INNER JOIN CustomerPayments AS p ON a.PaymentID = p.PaymentID
UNION ALL
SELECT 'C', p.CustomerID, p.PaymentID, p.SalesInvoiceID, p.Amount
FROM CustomerPayments AS p LEFT JOIN qryCustomerAllocSums AS s ON p.PaymentID = s.PaymentID
WHERE p.SalesInvoiceID Is Not Null AND s.PaymentID Is Null
UNION ALL
SELECT 'S', p.SupplierID, a.PaymentID, a.PurchaseInvoiceID, a.Amount
FROM SupplierAllocations AS a INNER JOIN SupplierPayments AS p ON a.PaymentID = p.PaymentID
UNION ALL
SELECT 'S', p.SupplierID, p.PaymentID, p.PurchaseInvoiceID, p.Amount
FROM SupplierPayments AS p LEFT JOIN qrySupplierAllocSums AS s ON p.PaymentID = s.PaymentID
WHERE p.PurchaseInvoiceID Is Not Null AND s.PaymentID Is Null
```

## qryInstallmentUpTo

كل قسط ومجموع الأقساط حتى هو في جدوله (docs/115)

```sql
SELECT l.InstallmentLineID, l.PlanID, l.InstallmentNo, l.DueDate, l.Amount, Sum(e.Amount) AS UpTo
FROM InstallmentLines AS l INNER JOIN InstallmentLines AS e ON l.PlanID = e.PlanID
WHERE e.InstallmentNo <= l.InstallmentNo
GROUP BY l.InstallmentLineID, l.PlanID, l.InstallmentNo, l.DueDate, l.Amount
```

## qryInstallmentPlanPaid

المسدَّد من كل جدول أقساط: ما رُبط بفاتورته من سندات القبض ومرتجعاتها (docs/115)

```sql
SELECT p.PlanID, p.SalesInvoiceID, p.CustomerID, p.FinancedAmount,
       IIf(CCur(Nz(f.Allocated, 0)) + CCur(Nz(f.Returned, 0)) > p.FinancedAmount, p.FinancedAmount,
           CCur(Nz(f.Allocated, 0)) + CCur(Nz(f.Returned, 0))) AS PaidAmount
FROM InstallmentPlans AS p LEFT JOIN qryCustomerInvoiceFree AS f ON p.SalesInvoiceID = f.InvoiceID
```

## qryInstallmentStatus

كل قسط: المسدَّد منه والباقي، والمسدَّد يسدد الأقساط بترتيبها (docs/115)

```sql
SELECT u.InstallmentLineID, u.PlanID, u.InstallmentNo, u.DueDate, u.Amount,
       IIf(pp.PaidAmount >= u.UpTo, u.Amount,
           IIf(pp.PaidAmount <= u.UpTo - u.Amount, 0, pp.PaidAmount - u.UpTo + u.Amount)) AS PaidPart,
       IIf(pp.PaidAmount >= u.UpTo, 0,
           IIf(pp.PaidAmount <= u.UpTo - u.Amount, u.Amount, u.UpTo - pp.PaidAmount)) AS LeftPart
FROM qryInstallmentUpTo AS u INNER JOIN qryInstallmentPlanPaid AS pp ON u.PlanID = pp.PlanID
```

## qryInstallmentPlanDue

لكل جدول أقساط: المتأخر وعدد أقساطه وأقرب استحقاق باقٍ (docs/115)

```sql
SELECT s.PlanID, Sum(IIf(s.DueDate < Date(), s.LeftPart, 0)) AS LateLeft,
       Sum(IIf(s.DueDate < Date(), 1, 0)) AS LateParts, Min(s.DueDate) AS NextDue
FROM qryInstallmentStatus AS s
WHERE s.LeftPart > 0
GROUP BY s.PlanID
```

## InstallmentPlanQuery

جداول الأقساط: الفاتورة والعميل والمسدَّد والباقي والمتأخر وحالة كل جدول (docs/115)

```sql
SELECT p.PlanID, h.InvoiceNumber, h.InvoiceDate, p.CustomerID, c.CustomerName, p.PlanDate, p.FinancedAmount,
       p.InstallmentCount, pp.PaidAmount, p.FinancedAmount - pp.PaidAmount AS LeftAmount,
       CCur(Nz(d.LateLeft, 0)) AS LateAmount, CCur(Nz(d.LateParts, 0)) AS LateCount, d.NextDue,
       IIf(pp.PaidAmount >= p.FinancedAmount, 'مكتمل', IIf(CCur(Nz(d.LateParts, 0)) > 0, 'متأخر', 'جارٍ')) AS StatusName
FROM (((InstallmentPlans AS p INNER JOIN qryInstallmentPlanPaid AS pp ON p.PlanID = pp.PlanID)
       INNER JOIN SalesInvoices AS h ON p.SalesInvoiceID = h.SalesInvoiceID)
      INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID)
     LEFT JOIN qryInstallmentPlanDue AS d ON p.PlanID = d.PlanID
ORDER BY p.PlanDate DESC, p.PlanID DESC
```

## InstallmentScheduleQuery

الأقساط الباقية: المتأخرة والمستحقة اليوم والقادمة، والمسدَّد من كل قسط (docs/115)

```sql
SELECT s.InstallmentLineID, s.PlanID, h.InvoiceNumber, h.InvoiceDate, p.CustomerID, c.CustomerName, c.Mobile,
       s.InstallmentNo, p.InstallmentCount, s.DueDate, s.Amount, s.PaidPart, s.LeftPart,
       IIf(s.DueDate < Date(), DateDiff('d', s.DueDate, Date()), 0) AS DaysLate,
       IIf(s.DueDate < Date(), 'متأخر', IIf(s.DueDate = Date(), 'مستحق اليوم', 'قادم')) AS StateName
FROM ((qryInstallmentStatus AS s INNER JOIN InstallmentPlans AS p ON s.PlanID = p.PlanID)
      INNER JOIN SalesInvoices AS h ON p.SalesInvoiceID = h.SalesInvoiceID)
     INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID
WHERE s.LeftPart > 0
ORDER BY s.DueDate, h.InvoiceNumber, s.InstallmentNo
```

## InstallmentLateQuery

الأقساط المتأخرة: ما فات استحقاقه ولم يُسدَّد كله (docs/115)

```sql
SELECT s.InstallmentLineID, s.PlanID, h.InvoiceNumber, h.InvoiceDate, p.CustomerID, c.CustomerName, c.Mobile,
       s.InstallmentNo, p.InstallmentCount, s.DueDate, s.Amount, s.PaidPart, s.LeftPart,
       IIf(s.DueDate < Date(), DateDiff('d', s.DueDate, Date()), 0) AS DaysLate,
       IIf(s.DueDate < Date(), 'متأخر', IIf(s.DueDate = Date(), 'مستحق اليوم', 'قادم')) AS StateName
FROM ((qryInstallmentStatus AS s INNER JOIN InstallmentPlans AS p ON s.PlanID = p.PlanID)
      INNER JOIN SalesInvoices AS h ON p.SalesInvoiceID = h.SalesInvoiceID)
     INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID
WHERE s.LeftPart > 0 AND s.DueDate < Date()
ORDER BY s.DueDate, h.InvoiceNumber, s.InstallmentNo
```

## qryLoyaltyReturns

مجموع مرتجعات كل فاتورة بيع (لنقاط الولاء، docs/118)

```sql
SELECT SalesInvoiceID, Sum(TotalAmount) AS SumReturned
FROM SalesReturns
GROUP BY SalesInvoiceID
```

## qryLoyaltyBalance

رصيد نقاط كل عميل: المكتسب والمستبدل والتعديلات (docs/118)

```sql
SELECT CustomerID, Sum(Points) AS Balance, Sum(IIf(MoveType = 'EARN', Points, 0)) AS Earned,
       Sum(IIf(MoveType = 'REDEEM', -Points, 0)) AS Redeemed, Sum(IIf(MoveType = 'ADJUST', Points, 0)) AS Adjusted
FROM LoyaltyMoves
GROUP BY CustomerID
```

## LoyaltyBalanceQuery

أرصدة نقاط الولاء للعملاء وقيمتها (docs/118)

```sql
SELECT b.CustomerID, c.CustomerName, c.Mobile, b.Earned, b.Redeemed, b.Adjusted, b.Balance AS Points,
       b.Balance * CCur(Nz(st.LoyaltyPointValue, 0)) AS PointsValue
FROM qryLoyaltyBalance AS b INNER JOIN [@Customers] AS c ON b.CustomerID = c.CustomerID, Settings AS st
WHERE st.SettingID = 1
ORDER BY b.Balance DESC
```

## GiftCardQuery

بطاقات الهدايا: القيمة والمستعمل والرصيد الباقي (docs/118)

```sql
SELECT g.GiftCardID, g.CardCode, g.HolderName, g.CreatedAt, g.Amount, g.CustomerID,
       IIf(c.CurrentBalance < 0, -c.CurrentBalance, 0) AS CardBalance,
       g.Amount + IIf(c.CurrentBalance < 0, c.CurrentBalance, 0) AS SpentAmount
FROM GiftCards AS g INNER JOIN Customers AS c ON g.CustomerID = c.CustomerID
ORDER BY g.GiftCardID DESC
```

## qrySerialSaleLines

قطع كل صنف يُتتبع بالرقم التسلسلي في كل فاتورة بيع (docs/119)

```sql
SELECT d.SalesInvoiceID, d.ProductID, Sum(d.Quantity * d.UnitFactor) AS Pieces
FROM SalesInvoiceDetails AS d INNER JOIN Products AS p ON d.ProductID = p.ProductID
WHERE p.HasSerial <> 0
GROUP BY d.SalesInvoiceID, d.ProductID
```

## qrySerialSoldCount

عدد الأرقام التسلسلية المربوطة بكل صنف في كل فاتورة بيع (docs/119)

```sql
SELECT SalesInvoiceID, ProductID, Count(*) AS SerialCount
FROM ProductSerials
WHERE SalesInvoiceID Is Not Null
GROUP BY SalesInvoiceID, ProductID
```

## SerialsMissingQuery

فواتير بيع لأصناف تُتتبع بالرقم التسلسلي لم تُربط كل قطعها بأرقام (docs/119)

```sql
SELECT h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, c.CustomerName, p.ProductCode, p.ProductName,
       l.Pieces, Nz(n.SerialCount, 0) AS LinkedCount, l.Pieces - Nz(n.SerialCount, 0) AS MissingCount
FROM (((qrySerialSaleLines AS l INNER JOIN SalesInvoices AS h ON l.SalesInvoiceID = h.SalesInvoiceID)
      INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID)
     INNER JOIN Products AS p ON l.ProductID = p.ProductID)
     LEFT JOIN qrySerialSoldCount AS n ON (l.SalesInvoiceID = n.SalesInvoiceID AND l.ProductID = n.ProductID)
WHERE l.Pieces > Nz(n.SerialCount, 0)
ORDER BY h.InvoiceDate DESC, h.InvoiceNumber
```

## SerialListQuery

الأرقام التسلسلية: الحالة والفاتورة والعميل ونهاية الضمان (docs/119)

```sql
SELECT s.SerialID, s.SerialNo, s.ProductID, p.ProductCode, p.ProductName, s.Status,
       IIf(s.Status = 'SOLD', 'مباع', 'في المخزون') AS StatusName, s.ReceivedDate, pi.InvoiceNumber AS PurchaseNumber,
       h.InvoiceNumber AS SaleNumber, s.SoldDate, c.CustomerName, s.WarrantyUntil,
       IIf(s.Status <> 'SOLD', '', IIf(s.WarrantyUntil Is Null, 'بدون ضمان',
           IIf(s.WarrantyUntil >= Date(), 'داخل الضمان', 'انتهى الضمان'))) AS WarrantyState, s.Notes
FROM (((ProductSerials AS s INNER JOIN Products AS p ON s.ProductID = p.ProductID)
       LEFT JOIN PurchaseInvoices AS pi ON s.PurchaseInvoiceID = pi.PurchaseInvoiceID)
      LEFT JOIN SalesInvoices AS h ON s.SalesInvoiceID = h.SalesInvoiceID)
     LEFT JOIN [@Customers] AS c ON s.CustomerID = c.CustomerID
ORDER BY p.ProductName, s.SerialNo
```

## SerialRepairQuery

طلبات الصيانة: القطعة والعميل والضمان والحالة والتكلفة (docs/119)

```sql
SELECT r.RepairID, r.RepairNumber, r.ReceivedDate, s.SerialNo, p.ProductName, c.CustomerName, r.Problem,
       IIf(r.InWarranty <> 0, 'داخل الضمان', 'خارج الضمان') AS WarrantyText, r.Status,
       IIf(r.Status = 'OPEN', 'مفتوح', IIf(r.Status = 'DONE', 'تم الإصلاح', 'سُلِّم للعميل')) AS StatusName,
       r.Result, r.Cost, r.DoneDate, r.DeliveredDate, r.SerialID
FROM ((SerialRepairs AS r INNER JOIN ProductSerials AS s ON r.SerialID = s.SerialID)
      INNER JOIN Products AS p ON s.ProductID = p.ProductID)
     LEFT JOIN [@Customers] AS c ON s.CustomerID = c.CustomerID
ORDER BY r.ReceivedDate DESC, r.RepairID DESC
```

## VariantStockQuery

أرصدة المقاسات والألوان لكل موديل وسعرها (docs/120)

```sql
SELECT m.ProductID AS ModelID, m.ProductCode AS ModelCode, m.ProductName AS ModelName, p.ProductID, p.ProductCode,
       p.ProductName, p.VariantSize, p.VariantColor, p.CurrentQuantity, p.SellingPrice, p.IsActive
FROM Products AS p INNER JOIN Products AS m ON p.ParentProductID = m.ProductID
ORDER BY m.ProductName, p.VariantSize, p.VariantColor
```

## qryBatchBalance

رصيد كل تشغيلة = مجموع حركاتها (docs/121)

```sql
SELECT BatchID, Sum(Quantity) AS BatchQty
FROM BatchMoves
GROUP BY BatchID
```

## qryBatchState

التشغيلات برصيدها والأيام الباقية حتى الانتهاء وأيام تنبيه الصنف (docs/121)

```sql
SELECT b.BatchID, b.ProductID, b.WarehouseID, b.BatchNo, b.ExpiryDate, b.ProductionDate, b.ReceivedDate,
       b.PurchaseInvoiceID, b.Notes, Nz(bb.BatchQty, 0) AS Remaining, DateDiff('d', Date(), b.ExpiryDate) AS DaysLeft,
       p.ExpiryAlertDays AS AlertDays
FROM (ProductBatches AS b INNER JOIN Products AS p ON b.ProductID = p.ProductID)
     LEFT JOIN qryBatchBalance AS bb ON b.BatchID = bb.BatchID
```

## BatchListQuery

التشغيلات: الصنف والمخزن والرصيد وتاريخ الانتهاء وحالته (docs/121)

```sql
SELECT s.BatchID, s.ProductID, p.ProductCode, p.ProductName, s.WarehouseID, w.WarehouseName, s.BatchNo, s.ExpiryDate,
       s.ProductionDate, s.ReceivedDate, pi.InvoiceNumber AS PurchaseNumber, s.Remaining, s.DaysLeft, s.AlertDays,
       IIf(s.Remaining <= 0, 'EMPTY', IIf(s.DaysLeft < 0, 'EXPIRED', IIf(s.DaysLeft <= s.AlertDays, 'NEAR', 'OK')))
           AS ExpiryState,
       IIf(s.Remaining <= 0, 'نفدت', IIf(s.DaysLeft < 0, 'منتهية', IIf(s.DaysLeft <= s.AlertDays, 'قرب الانتهاء', 'سارية')))
           AS StateName, s.Notes
FROM ((qryBatchState AS s INNER JOIN Products AS p ON s.ProductID = p.ProductID)
      INNER JOIN [@Warehouses] AS w ON s.WarehouseID = w.WarehouseID)
     LEFT JOIN PurchaseInvoices AS pi ON s.PurchaseInvoiceID = pi.PurchaseInvoiceID
ORDER BY p.ProductName, s.ExpiryDate, s.BatchID
```

## BatchStockQuery

التشغيلات التي لها رصيد، الأقرب انتهاءً أولًا لكل صنف (docs/121)

```sql
SELECT q.BatchID, q.ProductID, q.ProductCode, q.ProductName, q.WarehouseID, q.WarehouseName, q.BatchNo, q.ExpiryDate,
       q.ReceivedDate, q.PurchaseNumber, q.Remaining, q.DaysLeft, q.ExpiryState, q.StateName
FROM BatchListQuery AS q
WHERE q.Remaining > 0
ORDER BY q.ProductName, q.ExpiryDate, q.BatchID
```

## NearExpiryQuery

تشغيلات برصيد انتهت أو تنتهي خلال أيام التنبيه، الأقرب انتهاءً أولًا (docs/121)

```sql
SELECT s.BatchID, s.ProductID, p.ProductCode, p.ProductName, s.WarehouseID, w.WarehouseName, s.BatchNo, s.ExpiryDate,
       s.Remaining, s.DaysLeft, IIf(s.DaysLeft < 0, 'منتهية', 'قرب الانتهاء') AS StateName,
       s.Remaining * p.AverageCost AS StockValue
FROM (qryBatchState AS s INNER JOIN Products AS p ON s.ProductID = p.ProductID)
     INNER JOIN [@Warehouses] AS w ON s.WarehouseID = w.WarehouseID
WHERE s.Remaining > 0 AND s.DaysLeft <= s.AlertDays
ORDER BY s.ExpiryDate, p.ProductName, s.BatchNo
```

## qryBatchFirstReceived

أول استلام لتشغيلات كل صنف في كل مخزن: البيع قبله لا يؤخذ من تشغيلة (docs/121)

```sql
SELECT ProductID, WarehouseID, Min(ReceivedDate) AS FirstReceived
FROM ProductBatches
GROUP BY ProductID, WarehouseID
```

## qryBatchSaleTaken

ما أخذه كل سطر بيع من التشغيلات (docs/121)

```sql
SELECT SalesDetailID, 0 - Sum(Quantity) AS Taken
FROM BatchMoves
WHERE MoveType = 'SALE'
GROUP BY SalesDetailID
```

## qryBatchSaleLines

أسطر بيع الأصناف المتتبعة بالتشغيلة منذ أول استلام في مخزن الفاتورة: القطع وما أُخذ (docs/121)

```sql
SELECT d.SalesDetailID, d.SalesInvoiceID, d.ProductID, h.WarehouseID, h.InvoiceDate, d.Quantity * d.UnitFactor AS Pieces,
       Nz(t.Taken, 0) AS TakenQty
FROM (((SalesInvoiceDetails AS d INNER JOIN SalesInvoices AS h ON d.SalesInvoiceID = h.SalesInvoiceID)
       INNER JOIN Products AS p ON d.ProductID = p.ProductID)
      INNER JOIN qryBatchFirstReceived AS f ON (d.ProductID = f.ProductID AND h.WarehouseID = f.WarehouseID))
     LEFT JOIN qryBatchSaleTaken AS t ON d.SalesDetailID = t.SalesDetailID
WHERE p.HasExpiry <> 0 AND h.InvoiceDate >= f.FirstReceived
```

## qryBatchReturnBack

ما عاد للتشغيلات من كل سطر مرتجع بيع (docs/121)

```sql
SELECT ReturnDetailID, Sum(Quantity) AS BackQty
FROM BatchMoves
WHERE MoveType = 'RETURN'
GROUP BY ReturnDetailID
```

## BatchMoveQuery

حركات التشغيلات بنوعها ومستندها: فاتورة البيع أو المرتجع أو سند الإتلاف (docs/121)

```sql
SELECT m.MoveID, m.BatchID, m.MoveDate, m.MoveType,
       IIf(m.MoveType = 'RECEIVE', 'استلام', IIf(m.MoveType = 'SALE', 'بيع', IIf(m.MoveType = 'RETURN', 'مرتجع بيع',
       IIf(m.MoveType = 'WRITE_OFF', 'إتلاف', IIf(m.MoveType = 'ADJUST', 'تسوية', 'نقل'))))) AS MoveName,
       m.Quantity, Nz(h.InvoiceNumber, Nz(sr.ReturnNumber, sd.DocNumber)) AS DocRef, m.Notes
FROM ((((BatchMoves AS m LEFT JOIN SalesInvoiceDetails AS d ON m.SalesDetailID = d.SalesDetailID)
        LEFT JOIN SalesInvoices AS h ON d.SalesInvoiceID = h.SalesInvoiceID)
       LEFT JOIN SalesReturnDetails AS r ON m.ReturnDetailID = r.ReturnDetailID)
      LEFT JOIN SalesReturns AS sr ON r.SalesReturnID = sr.SalesReturnID)
     LEFT JOIN StockDocuments AS sd ON m.StockDocumentID = sd.StockDocumentID
ORDER BY m.MoveDate DESC, m.MoveID DESC
```

## BatchesMissingQuery

مبيعات أصناف متتبعة بالتشغيلة لم تؤخذ كل قطعها من تشغيلة سارية (docs/121)

```sql
SELECT l.SalesDetailID, h.InvoiceNumber, h.InvoiceDate, p.ProductCode, p.ProductName, w.WarehouseName, l.Pieces,
       l.TakenQty, l.Pieces - l.TakenQty AS MissingQty
FROM ((qryBatchSaleLines AS l INNER JOIN SalesInvoices AS h ON l.SalesInvoiceID = h.SalesInvoiceID)
      INNER JOIN Products AS p ON l.ProductID = p.ProductID)
     INNER JOIN [@Warehouses] AS w ON l.WarehouseID = w.WarehouseID
WHERE l.Pieces > l.TakenQty
ORDER BY h.InvoiceDate DESC, h.InvoiceNumber
```

## qryLandedCostStock

ما أضافته تكاليف الاستيراد لقيمة المخزون في كل مخزن: حركتا تعديل التكلفة (docs/122)

```sql
SELECT t.ReferenceID AS LandedCostID, t.WarehouseID, Round(Sum(t.Quantity * t.UnitCost), 2) AS StockValue
FROM InventoryTransactions AS t
WHERE t.ReferenceType = 'LANDED_COST'
GROUP BY t.ReferenceID, t.WarehouseID
```

## qryLandedCostStockTotal

ما أضافه كل مستند تكاليف استيراد لقيمة المخزون (docs/122)

```sql
SELECT LandedCostID, Sum(StockValue) AS StockTotal
FROM qryLandedCostStock
GROUP BY LandedCostID
```

## LandedCostListQuery

مستندات تكاليف الاستيراد: فاتورة الشراء ومورد الخدمة والطريقة والحالة والمبالغ (docs/122)

```sql
SELECT l.LandedCostID, l.CostNumber, l.CostDate, l.PurchaseInvoiceID, h.InvoiceNumber AS PurchaseNumber, l.SupplierID,
       s.SupplierName, l.SupplierInvoiceNo, l.Method, IIf(l.Method = 'QTY', 'بالكمية', 'بالقيمة') AS MethodName, l.Status,
       IIf(l.Status = 'POSTED', 'مُرحَّل', 'مسودة') AS StatusName, l.ChargesAmount, l.Tax, l.TotalAmount, l.CurrencyCode,
       l.ExchangeRate, l.ForeignAmount, l.PostedAt, l.Notes
FROM (LandedCosts AS l INNER JOIN PurchaseInvoices AS h ON l.PurchaseInvoiceID = h.PurchaseInvoiceID)
     INNER JOIN [@Suppliers] AS s ON l.SupplierID = s.SupplierID
ORDER BY l.LandedCostID DESC
```

## LandedCostChargeQuery

بنود تكاليف الاستيراد بنوعها (docs/122)

```sql
SELECT c.ChargeID, c.LandedCostID, c.ChargeType,
       IIf(c.ChargeType = 'FREIGHT', 'شحن', IIf(c.ChargeType = 'CUSTOMS', 'جمارك', IIf(c.ChargeType = 'CLEARANCE', 'تخليص',
       IIf(c.ChargeType = 'INSURANCE', 'تأمين', 'أخرى')))) AS ChargeTypeName, c.Description, c.ForeignAmount, c.Amount
FROM LandedCostCharges AS c
ORDER BY c.ChargeID
```

## LandedCostLineQuery

توزيع تكاليف الاستيراد على أصناف فاتورة الشراء: النصيب ونصيب القطعة وأثره على متوسط التكلفة (docs/122)

```sql
SELECT x.LineID, x.LandedCostID, x.LineNumber, p.ProductCode, p.ProductName, x.Pieces, x.LineValue, x.Allocated,
       IIf(x.Pieces > 0, Round(x.Allocated / x.Pieces, 4), 0) AS PerPiece, x.OnHandQty, x.StockPart, x.CostPart,
       x.AvgBefore, x.AvgAfter
FROM LandedCostLines AS x INNER JOIN Products AS p ON x.ProductID = p.ProductID
ORDER BY x.LandedCostID, x.LineNumber
```

## LandedCostReportQuery

تكاليف الاستيراد المرحَّلة خلال فترة مع فاتورة الشراء ومورد الخدمة (docs/122)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT q.LandedCostID, q.CostNumber, q.CostDate, q.PurchaseNumber, q.SupplierID, q.SupplierName, q.SupplierInvoiceNo,
       q.MethodName, q.ChargesAmount, q.Tax, q.TotalAmount, q.CurrencyCode
FROM LandedCostListQuery AS q
WHERE q.Status = 'POSTED' AND q.CostDate >= QDate('PeriodStart') AND q.CostDate < QDate('PeriodEnd')
ORDER BY q.CostDate, q.CostNumber
```

## LandedCostItemsQuery

أثر تكاليف الاستيراد المرحَّلة على تكلفة كل صنف خلال فترة (docs/122)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT l.LandedCostID, l.CostNumber, l.CostDate, l.SupplierID, h.InvoiceNumber AS PurchaseNumber, x.LineNumber, x.ProductCode,
       x.ProductName, x.Pieces, x.Allocated, x.PerPiece, x.StockPart, x.CostPart, x.AvgBefore, x.AvgAfter
FROM (LandedCosts AS l INNER JOIN PurchaseInvoices AS h ON l.PurchaseInvoiceID = h.PurchaseInvoiceID)
     INNER JOIN LandedCostLineQuery AS x ON l.LandedCostID = x.LandedCostID
WHERE l.Status = 'POSTED' AND l.CostDate >= QDate('PeriodStart') AND l.CostDate < QDate('PeriodEnd')
ORDER BY l.CostDate, l.CostNumber, x.LineNumber
```

## ProductComponentQuery

مكونات كل صنف مجمَّع: الكمية لقطعة ومتوسط تكلفة المكوّن وتكلفته التقديرية ورصيده (docs/123)

```sql
SELECT c.ComponentLineID, c.ProductID, p.ProductCode, p.ProductName, c.ComponentID, k.ProductCode AS ComponentCode,
       k.ProductName AS ComponentName, u.UnitName, c.Quantity, k.AverageCost, Round(c.Quantity * k.AverageCost, 2) AS EstCost,
       k.CurrentQuantity AS ComponentStock, c.Notes
FROM ((ProductComponents AS c INNER JOIN Products AS p ON c.ProductID = p.ProductID)
     INNER JOIN Products AS k ON c.ComponentID = k.ProductID)
     LEFT JOIN [@Units] AS u ON k.UnitID = u.UnitID
ORDER BY p.ProductName, c.ComponentLineID
```

## AssemblyListQuery

أوامر التجميع: الصنف والكمية والمخزن والحالة وتكلفة المكونات وتكلفة القطعة (docs/123)

```sql
SELECT o.AssemblyID, o.AssemblyNumber, o.AssemblyDate, o.ProductID, p.ProductCode, p.ProductName, o.Quantity, o.WarehouseID,
       w.WarehouseName, o.Status, IIf(o.Status = 'POSTED', 'مُرحَّل', 'مسودة') AS StatusName, o.ComponentsCost, o.UnitCost,
       o.PostedAt, o.Notes
FROM (AssemblyOrders AS o INNER JOIN Products AS p ON o.ProductID = p.ProductID)
     INNER JOIN [@Warehouses] AS w ON o.WarehouseID = w.WarehouseID
ORDER BY o.AssemblyID DESC
```

## AssemblyLineQuery

مكونات كل أمر تجميع: الكمية لقطعة والكمية المصروفة وتكلفتها (docs/123)

```sql
SELECT x.LineID, x.AssemblyID, x.LineNumber, x.ComponentID, k.ProductCode AS ComponentCode, k.ProductName AS ComponentName,
       x.QtyPer, x.Quantity, x.UnitCost, x.LineCost
FROM AssemblyLines AS x INNER JOIN Products AS k ON x.ComponentID = k.ProductID
ORDER BY x.AssemblyID, x.LineNumber
```

## AssemblyReportQuery

أوامر التجميع المرحَّلة خلال فترة: الصنف والكمية وتكلفة المكونات وتكلفة القطعة (docs/123)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT q.AssemblyID, q.AssemblyNumber, q.AssemblyDate, q.ProductID, q.ProductCode, q.ProductName, q.Quantity, q.WarehouseID,
       q.WarehouseName, q.ComponentsCost, q.UnitCost
FROM AssemblyListQuery AS q
WHERE q.Status = 'POSTED' AND q.AssemblyDate >= QDate('PeriodStart') AND q.AssemblyDate < QDate('PeriodEnd')
ORDER BY q.AssemblyDate, q.AssemblyNumber
```

## qryEmployeeDocState

وثائق الموظفين بنوعها والأيام الباقية حتى الانتهاء وحالتها بأيام التنبيه في الإعدادات (docs/124)

```sql
SELECT d.DocumentID, d.EmployeeID, d.DocType,
       IIf(d.DocType = 'IQAMA', 'إقامة', IIf(d.DocType = 'NATIONAL_ID', 'هوية وطنية', IIf(d.DocType = 'PASSPORT', 'جواز سفر',
       IIf(d.DocType = 'WORK_PERMIT', 'رخصة عمل', IIf(d.DocType = 'HEALTH_CARD', 'شهادة صحية',
       IIf(d.DocType = 'DRIVING', 'رخصة قيادة', 'وثيقة أخرى')))))) AS DocTypeName,
       d.DocNumber, d.IssueDate, d.ExpiryDate, d.IssuePlace, d.Notes, DateDiff('d', Date(), d.ExpiryDate) AS DaysLeft,
       IIf(d.ExpiryDate Is Null, 'NONE', IIf(DateDiff('d', Date(), d.ExpiryDate) < 0, 'EXPIRED',
           IIf(DateDiff('d', Date(), d.ExpiryDate) <= st.HrAlertDays, 'NEAR', 'OK'))) AS ExpiryState,
       IIf(d.ExpiryDate Is Null, 'بلا انتهاء', IIf(DateDiff('d', Date(), d.ExpiryDate) < 0, 'منتهية',
           IIf(DateDiff('d', Date(), d.ExpiryDate) <= st.HrAlertDays, 'قرب الانتهاء', 'سارية'))) AS StateName
FROM EmployeeDocuments AS d, Settings AS st
WHERE st.SettingID = 1
```

## EmployeeDocQuery

وثائق الموظفين: الموظف والنوع والرقم والإصدار والانتهاء وحالتها (docs/124)

```sql
SELECT s.DocumentID, s.EmployeeID, e.EmployeeName, e.IsActive, s.DocType, s.DocTypeName, s.DocNumber, s.IssueDate,
       s.ExpiryDate, s.IssuePlace, s.DaysLeft, s.ExpiryState, s.StateName, s.Notes
FROM qryEmployeeDocState AS s INNER JOIN Employees AS e ON s.EmployeeID = e.EmployeeID
ORDER BY e.EmployeeName, s.ExpiryDate
```

## ContractListQuery

عقود الموظفين: النوع والمدة وفترة التجربة والراتب والحالة والأيام الباقية (docs/124)

```sql
SELECT c.ContractID, c.ContractNumber, c.EmployeeID, e.EmployeeName, e.IsActive, c.ContractType,
       IIf(c.ContractType = 'FIXED', 'محدد المدة', 'غير محدد المدة') AS ContractTypeName, c.StartDate, c.EndDate,
       c.ProbationDays, DateAdd('d', c.ProbationDays, c.StartDate) AS ProbationEnd, c.JobTitle, c.BasicSalary,
       c.HousingAllowance, c.TransportAllowance, c.OtherAllowance,
       c.BasicSalary + c.HousingAllowance + c.TransportAllowance + c.OtherAllowance AS TotalSalary, c.Status,
       IIf(c.Status = 'ACTIVE', 'ساري', IIf(c.Status = 'ENDED', 'منتهٍ', 'مسودة')) AS StatusName,
       DateDiff('d', Date(), c.EndDate) AS DaysLeft, c.ActivatedAt, c.EndedOn, c.EndReason, c.Notes
FROM EmployeeContracts AS c INNER JOIN Employees AS e ON c.EmployeeID = e.EmployeeID
ORDER BY c.ContractID DESC
```

## HrExpiringQuery

الوثائق والعقود المنتهية أو التي تنتهي خلال أيام التنبيه، ونهاية فترة التجربة، للموظفين النشطين (docs/124)

```sql
SELECT d.EmployeeID, e.EmployeeName, 'DOC' AS ItemKind, 'وثيقة' AS KindName, d.DocTypeName AS ItemName,
       d.DocNumber AS ItemNumber, d.ExpiryDate AS DueDate, d.DaysLeft,
       IIf(d.DaysLeft < 0, 'منتهية', 'قرب الانتهاء') AS DueState
FROM qryEmployeeDocState AS d INNER JOIN Employees AS e ON d.EmployeeID = e.EmployeeID
WHERE e.IsActive <> 0 AND d.ExpiryState In ('EXPIRED', 'NEAR')
UNION ALL
SELECT c.EmployeeID, c.EmployeeName, 'CONTRACT', 'عقد', c.ContractTypeName, c.ContractNumber, c.EndDate, c.DaysLeft,
       IIf(c.DaysLeft < 0, 'منتهية', 'قرب الانتهاء')
FROM ContractListQuery AS c, Settings AS st
WHERE st.SettingID = 1 AND c.IsActive <> 0 AND c.Status = 'ACTIVE' AND c.EndDate Is Not Null AND c.DaysLeft <= st.HrAlertDays
UNION ALL
SELECT c.EmployeeID, c.EmployeeName, 'PROBATION', 'نهاية فترة التجربة', c.ContractTypeName, c.ContractNumber, c.ProbationEnd,
       DateDiff('d', Date(), c.ProbationEnd), 'قرب الانتهاء'
FROM ContractListQuery AS c, Settings AS st
WHERE st.SettingID = 1 AND c.IsActive <> 0 AND c.Status = 'ACTIVE' AND c.ProbationDays > 0
  AND DateDiff('d', Date(), c.ProbationEnd) >= 0 AND DateDiff('d', Date(), c.ProbationEnd) <= st.HrAlertDays
ORDER BY DueDate, EmployeeName
```

## AttendanceListQuery

الحضور والانصراف: يوم كل موظف وحالته ووقتاه ودقائق العمل والتأخير والانصراف المبكر والإضافي (docs/124)

```sql
SELECT a.AttendanceID, a.EmployeeID, e.EmployeeName, a.WorkDate, a.Status,
       IIf(a.Status = 'PRESENT', 'حاضر', IIf(a.Status = 'ABSENT', 'غائب', 'إجازة')) AS StatusName, a.CheckIn, a.CheckOut,
       a.WorkedMinutes, a.LateMinutes, a.EarlyMinutes, a.OvertimeMinutes, a.Source,
       IIf(a.Source = 'SELF', 'الموظف', 'الموارد البشرية') AS SourceName, a.Notes
FROM Attendance AS a INNER JOIN Employees AS e ON a.EmployeeID = e.EmployeeID
ORDER BY a.WorkDate DESC, e.EmployeeName
```

## AttendanceSummaryQuery

ملخص الحضور لكل موظف خلال فترة: أيام الحضور والغياب والإجازة ودقائق التأخير والإضافي وساعات العمل (docs/124)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT a.EmployeeID, e.EmployeeName, Sum(IIf(a.Status = 'PRESENT', 1, 0)) AS DaysPresent,
       Sum(IIf(a.Status = 'ABSENT', 1, 0)) AS DaysAbsent, Sum(IIf(a.Status = 'LEAVE', 1, 0)) AS DaysLeave,
       Sum(a.LateMinutes) AS TotalLate, Sum(a.EarlyMinutes) AS TotalEarly, Sum(a.OvertimeMinutes) AS TotalOvertime,
       Round(Sum(a.WorkedMinutes) / 60, 2) AS WorkedHours
FROM Attendance AS a INNER JOIN Employees AS e ON a.EmployeeID = e.EmployeeID
WHERE a.WorkDate >= QDate('PeriodStart') AND a.WorkDate < QDate('PeriodEnd')
GROUP BY a.EmployeeID, e.EmployeeName
ORDER BY e.EmployeeName
```

## ApprovalRuleQuery

مستويات الاعتماد: النوع والمستوى وحد المبلغ ودور المعتمِد (docs/125)

```sql
SELECT a.RuleID, a.DocType,
       IIf(a.DocType = 'PURCHASE_ORDER', 'أمر شراء', IIf(a.DocType = 'DISCOUNT', 'خصم', 'مصروف')) AS DocTypeName,
       a.LevelNo, a.MinAmount, a.RoleID, ro.RoleName, a.IsActive, a.Notes
FROM ApprovalRules AS a INNER JOIN [@Roles] AS ro ON a.RoleID = ro.RoleID
ORDER BY a.DocType, a.LevelNo
```

## ApprovalListQuery

طلبات الاعتماد: النوع والمستند والمبلغ وصاحب الطلب والحالة والدور الذي ينتظر قراره (docs/125)

```sql
SELECT r.RequestID, r.RequestNumber, r.DocType,
       IIf(r.DocType = 'PURCHASE_ORDER', 'أمر شراء', IIf(r.DocType = 'DISCOUNT', 'خصم', 'مصروف')) AS DocTypeName,
       r.DocID, r.DocNumber, r.Amount, r.DiscountPercent, r.CustomerID, r.ExpenseTypeID, r.Description, r.Status,
       IIf(r.Status = 'PENDING', 'معلّق', IIf(r.Status = 'APPROVED', 'معتمد', IIf(r.Status = 'REJECTED', 'مرفوض',
           IIf(r.Status = 'CANCELLED', 'ملغى', 'مستعمل')))) AS StatusName,
       r.CurrentLevel, r.LevelCount, r.RequestedBy, e.EmployeeName AS RequesterName, r.RequestedAt, r.DecidedAt,
       r.UsedDocNumber, r.UsedAt, s.RoleID AS WaitingRoleID, ro.RoleName AS WaitingRoleName
FROM ((ApprovalRequests AS r INNER JOIN Employees AS e ON r.RequestedBy = e.EmployeeID)
     LEFT JOIN ApprovalSteps AS s ON (r.RequestID = s.RequestID AND r.CurrentLevel = s.LevelNo))
     LEFT JOIN [@Roles] AS ro ON s.RoleID = ro.RoleID
ORDER BY r.RequestID DESC
```

## ApprovalStepQuery

مستويات كل طلب اعتماد: الدور والقرار ومن قرره ومتى والتعليق (docs/125)

```sql
SELECT s.StepID, s.RequestID, s.LevelNo, s.RoleID, ro.RoleName, s.Decision,
       IIf(s.Decision = 'APPROVED', 'معتمد', IIf(s.Decision = 'REJECTED', 'مرفوض', 'معلّق')) AS DecisionName,
       s.DecidedBy, e.EmployeeName AS DeciderName, s.DecidedAt, s.Comment
FROM (ApprovalSteps AS s INNER JOIN [@Roles] AS ro ON s.RoleID = ro.RoleID)
     LEFT JOIN Employees AS e ON s.DecidedBy = e.EmployeeID
ORDER BY s.RequestID, s.LevelNo
```

## ApprovalReportQuery

طلبات الاعتماد خلال فترة: النوع والمستند والمبلغ وصاحب الطلب والحالة وأين استُعمل (docs/125)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT q.RequestID, q.RequestNumber, q.DocType, q.DocTypeName, q.DocNumber, q.Amount, q.DiscountPercent, q.Description,
       q.Status, q.StatusName, q.RequesterName, q.RequestedAt, q.DecidedAt, q.WaitingRoleName, q.UsedDocNumber
FROM ApprovalListQuery AS q
WHERE q.RequestedAt >= QDate('PeriodStart') AND q.RequestedAt < QDate('PeriodEnd')
ORDER BY q.RequestedAt, q.RequestNumber
```

## AttachmentListQuery

المرفقات: نوع المستند ورقمه أو اسم صاحبه، واسم الملف وحجمه ووصفه ومن أضافه ومتى، بلا محتوى الملف (docs/126)

```sql
SELECT a.AttachmentID, a.DocType, IIf(a.DocType = 'PURCHASE', 'فاتورة شراء', IIf(a.DocType = 'SALE', 'فاتورة بيع', IIf(a.DocType = 'PURCHASE_ORDER', 'أمر شراء', IIf(a.DocType = 'EXPENSE', 'مصروف', IIf(a.DocType = 'CASH_VOUCHER', 'سند نقدية', IIf(a.DocType = 'CHEQUE', 'شيك', IIf(a.DocType = 'MANUAL_ENTRY', 'قيد يدوي', IIf(a.DocType = 'ASSET', 'أصل ثابت', IIf(a.DocType = 'CONTRACT', 'عقد موظف', IIf(a.DocType = 'EMPLOYEE', 'موظف', IIf(a.DocType = 'CUSTOMER', 'عميل', 'مورد'))))))))))) AS DocTypeName, a.DocID,
       IIf(a.DocType = 'CUSTOMER', c.CustomerName, IIf(a.DocType = 'SUPPLIER', s.SupplierName,
           IIf(a.DocType = 'EMPLOYEE', w.EmployeeName, a.DocNumber))) AS DocLabel,
       a.FileName, a.FileExt, a.FileSize, CCur(a.FileSize) / 1024 AS SizeKB, a.Description, a.CreatedBy, e.EmployeeName AS CreatorName,
       a.CreatedAt
FROM (((Attachments AS a INNER JOIN Employees AS e ON a.CreatedBy = e.EmployeeID)
     LEFT JOIN [@Customers] AS c ON a.DocID = c.CustomerID)
     LEFT JOIN [@Suppliers] AS s ON a.DocID = s.SupplierID)
     LEFT JOIN Employees AS w ON a.DocID = w.EmployeeID
ORDER BY a.AttachmentID DESC
```

## AttachmentReportQuery

المرفقات المضافة خلال فترة: نوع المستند ورقمه واسم الملف وحجمه ومن أضافه ومتى (docs/126)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT q.AttachmentID, q.DocType, q.DocTypeName, q.DocLabel, q.FileName, q.FileExt, q.SizeKB, q.Description, q.CreatorName,
       q.CreatedAt
FROM AttachmentListQuery AS q
WHERE q.CreatedAt >= QDate('PeriodStart') AND q.CreatedAt < QDate('PeriodEnd')
ORDER BY q.CreatedAt, q.AttachmentID
```

## MessageListQuery

رسائل العملاء: النوع والقناة والعميل والجوال والمستند والنص والحالة ومن أضافها وأرسلها (docs/127)

```sql
SELECT m.MessageID, m.MessageKind, IIf(m.MessageKind = 'INVOICE', 'فاتورة بيع', IIf(m.MessageKind = 'REMINDER', 'تذكير بالسداد', IIf(m.MessageKind = 'ORDER_READY', 'جاهزية الطلبية', 'رسالة حرة'))) AS KindName, m.Channel,
       IIf(m.Channel = 'SMS', 'رسالة نصية', 'واتساب') AS ChannelName, m.CustomerID, c.CustomerName, m.DocID, m.DocNumber, m.Phone,
       m.MessageText, m.Status, IIf(m.Status = 'PENDING', 'بانتظار الإرسال', IIf(m.Status = 'SENT', 'أُرسلت', IIf(m.Status = 'FAILED', 'فشل الإرسال', 'ملغاة'))) AS StatusName, m.Attempts, m.LastError,
       m.CreatedBy, e.EmployeeName AS CreatorName, m.CreatedAt, m.SentAt
FROM (Messages AS m INNER JOIN [@Customers] AS c ON m.CustomerID = c.CustomerID)
     INNER JOIN Employees AS e ON m.CreatedBy = e.EmployeeID
ORDER BY m.MessageID DESC
```

## MessageReportQuery

رسائل العملاء المضافة خلال فترة: النوع والقناة والعميل والجوال والمستند والحالة ووقت الإرسال (docs/127)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT q.MessageID, q.KindName, q.ChannelName, q.CustomerName, q.Phone, q.DocNumber, q.StatusName, q.Attempts, q.CreatorName,
       q.CreatedAt, q.SentAt
FROM MessageListQuery AS q
WHERE q.CreatedAt >= QDate('PeriodStart') AND q.CreatedAt < QDate('PeriodEnd')
ORDER BY q.CreatedAt, q.MessageID
```

## ExpensesQuery

المصروفات خلال فترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT e.ExpenseID, e.ExpenseNumber, e.ExpenseDate, t.ExpenseTypeName, e.Amount, e.Tax,
       e.TotalAmount, pm.MethodName, e.Description, em.EmployeeName, e.ExpenseTypeID
FROM ((Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID)
      INNER JOIN Employees AS em ON e.EmployeeID = em.EmployeeID)
     LEFT JOIN [@PaymentMethods] AS pm ON e.PaymentMethodID = pm.PaymentMethodID
WHERE e.ExpenseDate >= QDate('PeriodStart') AND e.ExpenseDate < QDate('PeriodEnd')
ORDER BY e.ExpenseDate
```

## ExpensesByTypeQuery

المصروفات مجمّعة حسب النوع خلال فترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT t.ExpenseTypeName, Count(*) AS ExpenseCount, Sum(e.Amount) AS AmountExVAT,
       Sum(e.Tax) AS InputVAT, Sum(e.TotalAmount) AS AmountTotal
FROM Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID
WHERE e.ExpenseDate >= QDate('PeriodStart') AND e.ExpenseDate < QDate('PeriodEnd')
GROUP BY t.ExpenseTypeName
ORDER BY Sum(e.TotalAmount) DESC
```

## qryProfitSales

صافي المبيعات وتكلفتها خلال الفترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT CCur(Nz(Sum(LineNet), 0)) AS PeriodNetSales, CCur(Nz(Sum(LineCost), 0)) AS PeriodCost
FROM qrySalesLinesInPeriod
```

## qryProfitAdjustments

قيمة فروقات المخزون (جرد، إضافة، خصم) خلال الفترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT CCur(Nz(Sum(t.Quantity * t.UnitCost), 0)) AS PeriodAdjustments
FROM InventoryTransactions AS t INNER JOIN TransactionTypes AS tt
     ON t.TransactionTypeID = tt.TransactionTypeID
WHERE tt.TypeCode IN ('STOCK_IN', 'STOCK_OUT', 'ADJUSTMENT') AND t.TransactionDate >= QDate('PeriodStart') AND t.TransactionDate < QDate('PeriodEnd')
```

## qryProfitExpenses

المصروفات (بدون ضريبة) خلال الفترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT CCur(Nz(Sum(Amount), 0)) AS PeriodExpenses
FROM Expenses
WHERE ExpenseDate >= QDate('PeriodStart') AND ExpenseDate < QDate('PeriodEnd')
```

## ProfitQuery

الأرباح: صافي المبيعات − التكلفة = مجمل الربح؛ ثم ± فروقات المخزون − المصروفات = صافي الربح

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT QDate('PeriodStart') AS PeriodFrom, DateAdd('d', -1, QDate('PeriodEnd')) AS PeriodTo,
       s.PeriodNetSales AS NetSales, s.PeriodCost AS CostOfSales,
       s.PeriodNetSales - s.PeriodCost AS GrossProfit,
       a.PeriodAdjustments AS InventoryAdjustments, x.PeriodExpenses AS TotalExpenses,
       s.PeriodNetSales - s.PeriodCost + a.PeriodAdjustments - x.PeriodExpenses AS NetProfit
FROM qryProfitSales AS s, qryProfitAdjustments AS a, qryProfitExpenses AS x
```

## qryVatOutput

ضريبة المخرجات (المبيعات ناقص المرتجعات)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT CCur(Nz(Sum(LineNet), 0)) AS TaxableSales, CCur(Nz(Sum(LineVAT), 0)) AS OutputVAT
FROM qrySalesLinesInPeriod
```

## qryVatInputPurchases

ضريبة المدخلات من المشتريات (ناقص المرتجعات)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT CCur(Nz(Sum(NetAmount), 0)) AS TaxablePurchases, CCur(Nz(Sum(VATAmount), 0)) AS PurchaseVAT
FROM qryPurchaseDocuments
WHERE DocDate >= QDate('PeriodStart') AND DocDate < QDate('PeriodEnd')
```

## qryVatInputExpenses

ضريبة المدخلات من المصروفات

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT CCur(Nz(Sum(Tax), 0)) AS ExpenseVAT
FROM Expenses
WHERE ExpenseDate >= QDate('PeriodStart') AND ExpenseDate < QDate('PeriodEnd')
```

## VatSummaryQuery

ملخص ضريبة القيمة المضافة للفترة (للإقرار الضريبي)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT QDate('PeriodStart') AS PeriodFrom, DateAdd('d', -1, QDate('PeriodEnd')) AS PeriodTo,
       o.TaxableSales, o.OutputVAT, p.TaxablePurchases, p.PurchaseVAT, e.ExpenseVAT,
       p.PurchaseVAT + e.ExpenseVAT AS InputVAT,
       o.OutputVAT - p.PurchaseVAT - e.ExpenseVAT AS NetVATDue
FROM qryVatOutput AS o, qryVatInputPurchases AS p, qryVatInputExpenses AS e
```

## qryVatReturnLines

أسطر الإقرار الضريبي: المبيعات والمشتريات والمصروفات بفئتها الضريبية

```sql
SELECT 'S' AS Side, d.VATCategory AS Category, h.InvoiceDate AS DocDate, d.NetAmount AS Amount,
       CCur(0) AS Adjust, d.Tax AS VAT
FROM SalesInvoices AS h INNER JOIN SalesInvoiceDetails AS d ON h.SalesInvoiceID = d.SalesInvoiceID
UNION ALL
SELECT 'S', d.VATCategory, r.ReturnDate, CCur(0), -d.NetAmount, -d.Tax
FROM SalesReturns AS r INNER JOIN SalesReturnDetails AS d ON r.SalesReturnID = d.SalesReturnID
UNION ALL
SELECT 'P', IIf(d.VATRate > 0, 'S', 'Z'), h.InvoiceDate, d.NetAmount, CCur(0), d.Tax
FROM PurchaseInvoices AS h INNER JOIN PurchaseInvoiceDetails AS d ON h.PurchaseInvoiceID = d.PurchaseInvoiceID
UNION ALL
SELECT 'P', IIf(d.VATRate > 0, 'S', 'Z'), r.ReturnDate, CCur(0), -d.NetAmount, -d.Tax
FROM PurchaseReturns AS r INNER JOIN PurchaseReturnDetails AS d ON r.PurchaseReturnID = d.PurchaseReturnID
UNION ALL
SELECT 'P', 'S', e.ExpenseDate, e.Amount, CCur(0), e.Tax
FROM Expenses AS e
WHERE e.Tax <> 0
UNION ALL
SELECT 'P', 'S', a.PurchaseDate, a.Cost, CCur(0), a.InputVAT
FROM FixedAssets AS a
WHERE a.InputVAT <> 0 AND a.SourceType <> 'OPENING'
UNION ALL
SELECT 'S', 'S', a.DisposalDate, a.DisposalProceeds, CCur(0), a.DisposalVAT
FROM FixedAssets AS a
WHERE a.Status = 'DISPOSED' AND a.DisposalVAT <> 0
UNION ALL
SELECT 'P', 'S', l.CostDate, l.ChargesAmount, CCur(0), l.Tax
FROM LandedCosts AS l
WHERE l.Status = 'POSTED' AND l.Tax <> 0
```

## qryVatReturnTotals

خانات الإقرار الضريبي للفترة محسوبة من المستندات (صف واحد)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'S', Amount, 0)), 0)) AS SalesStdAmount,
       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'S', Adjust, 0)), 0)) AS SalesStdAdjust,
       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'S', VAT, 0)), 0)) AS SalesStdVAT,
       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'Z', Amount, 0)), 0)) AS SalesZeroAmount,
       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'Z', Adjust, 0)), 0)) AS SalesZeroAdjust,
       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'E', Amount, 0)), 0)) AS SalesExemptAmount,
       CCur(Nz(Sum(IIf(Side = 'S' AND Category = 'E', Adjust, 0)), 0)) AS SalesExemptAdjust,
       CCur(Nz(Sum(IIf(Side = 'P' AND Category = 'S', Amount, 0)), 0)) AS PurchStdAmount,
       CCur(Nz(Sum(IIf(Side = 'P' AND Category = 'S', Adjust, 0)), 0)) AS PurchStdAdjust,
       CCur(Nz(Sum(IIf(Side = 'P' AND Category = 'S', VAT, 0)), 0)) AS PurchStdVAT,
       CCur(Nz(Sum(IIf(Side = 'P' AND Category = 'Z', Amount, 0)), 0)) AS PurchZeroAmount,
       CCur(Nz(Sum(IIf(Side = 'P' AND Category = 'Z', Adjust, 0)), 0)) AS PurchZeroAdjust
FROM qryVatReturnLines
WHERE DocDate >= QDate('PeriodStart') AND DocDate < QDate('PeriodEnd')
```

## qryVatReturnHead

الإقرار الضريبي المختار

المعاملات: `VatReturnID`

```sql
SELECT * FROM VatReturns
WHERE VatReturnID = QLong('VatReturnID')
```

## VatReturnQuery

إقرار ضريبة القيمة المضافة بخانات نموذج الهيئة (1 إلى 16)

المعاملات: `VatReturnID`

```sql
SELECT 1 AS BoxNo, 'المبيعات الخاضعة للنسبة الأساسية (15%)' AS BoxText, v.SalesStdAmount AS Amount, v.SalesStdAdjust AS Adjust, v.SalesStdVAT AS VAT, 'L' AS RowKind, v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 2, 'المبيعات للمواطنين (الخدمات الصحية الخاصة والتعليم الأهلي والمسكن الأول)', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 3, 'المبيعات المحلية الخاضعة للنسبة الصفرية', v.SalesZeroAmount, v.SalesZeroAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 4, 'الصادرات', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 5, 'المبيعات المعفاة', v.SalesExemptAmount, v.SalesExemptAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 6, 'إجمالي المبيعات', v.SalesStdAmount + v.SalesZeroAmount + v.SalesExemptAmount, v.SalesStdAdjust + v.SalesZeroAdjust + v.SalesExemptAdjust, v.SalesStdVAT, 'T', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 7, 'المشتريات الخاضعة للنسبة الأساسية (مع المصروفات بفاتورة ضريبية)', v.PurchStdAmount, v.PurchStdAdjust, v.PurchStdVAT, 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 8, 'الاستيرادات الخاضعة للنسبة الأساسية والمدفوعة ضريبتها في الجمارك', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 9, 'الاستيرادات الخاضعة للضريبة بآلية الاحتساب العكسي', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 10, 'المشتريات الخاضعة للنسبة الصفرية', v.PurchZeroAmount, v.PurchZeroAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 11, 'المشتريات المعفاة', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 12, 'إجمالي المشتريات', v.PurchStdAmount + v.PurchZeroAmount, v.PurchStdAdjust + v.PurchZeroAdjust, v.PurchStdVAT, 'T', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 13, 'إجمالي ضريبة القيمة المضافة المستحقة عن الفترة الحالية', Null, Null, v.SalesStdVAT - v.PurchStdVAT, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 14, 'تصحيحات من الفترات السابقة', Null, Null, v.Corrections, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 15, 'ضريبة القيمة المضافة المرحَّلة من الفترات السابقة (رصيد دائن)', Null, Null, v.CarriedCredit, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 16, 'صافي الضريبة المستحقة (سالب = مستردة)', Null, Null, v.NetDue, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
```

## VatReturnQueryEG

إقرار ضريبة القيمة المضافة المصري (نموذج 10) بنفس أرقام الإقرار

المعاملات: `VatReturnID`

```sql
SELECT 1 AS BoxNo, 'المبيعات المحلية الخاضعة للضريبة بالسعر العام' AS BoxText, v.SalesStdAmount AS Amount, v.SalesStdAdjust AS Adjust, v.SalesStdVAT AS VAT, 'L' AS RowKind, v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 2, 'مبيعات سلع وخدمات الجدول', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 3, 'الصادرات (بسعر صفر)', v.SalesZeroAmount, v.SalesZeroAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 4, 'المبيعات المعفاة', v.SalesExemptAmount, v.SalesExemptAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 5, 'إجمالي المبيعات', v.SalesStdAmount + v.SalesZeroAmount + v.SalesExemptAmount, v.SalesStdAdjust + v.SalesZeroAdjust + v.SalesExemptAdjust, v.SalesStdVAT, 'T', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 6, 'المشتريات المحلية الخاضعة للضريبة بالسعر العام (مع المصروفات بفاتورة ضريبية)', v.PurchStdAmount, v.PurchStdAdjust, v.PurchStdVAT, 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 7, 'الواردات من السلع (المسددة ضريبتها في الجمارك)', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 8, 'الخدمات المستوردة من الخارج', CCur(0), CCur(0), CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 9, 'المشتريات المعفاة وغير الخاضعة', v.PurchZeroAmount, v.PurchZeroAdjust, CCur(0), 'L', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 10, 'إجمالي المشتريات', v.PurchStdAmount + v.PurchZeroAmount, v.PurchStdAdjust + v.PurchZeroAdjust, v.PurchStdVAT, 'T', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 11, 'ضريبة المبيعات ناقص الضريبة القابلة للخصم عن الشهر', Null, Null, v.SalesStdVAT - v.PurchStdVAT, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 12, 'تسويات وتصحيحات من الفترات السابقة', Null, Null, v.Corrections, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 13, 'الرصيد الدائن المرحَّل من الشهر السابق', Null, Null, v.CarriedCredit, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
UNION ALL
SELECT 14, 'صافي الضريبة المستحقة (سالب = رصيد دائن يُرحَّل للشهر التالي)', Null, Null, v.NetDue, 'N', v.VatReturnID, v.ReturnNumber, v.PeriodFrom, v.PeriodTo, v.Status, v.FiledDate, v.FilingRef, v.PaidDate, v.PaidAmount
FROM qryVatReturnHead AS v
```

## DashboardQuery

مؤشرات لوحة التحكم في سجل واحد (اليوم، الشهر، الأرصدة، المخزون)

المعاملات: `DashDay`, `DashMonth`, `DashEnd`

```sql
SELECT (SELECT CCur(Nz(Sum(d.GrossAmount), 0)) FROM qrySalesDocuments AS d
        WHERE d.DocDate >= QDate('DashDay') AND d.DocDate < QDate('DashEnd')) AS TodaySales,
       (SELECT Count(*) FROM SalesInvoices AS h
        WHERE h.InvoiceDate >= QDate('DashDay') AND h.InvoiceDate < QDate('DashEnd')) AS TodayInvoices,
       (SELECT CCur(Nz(Sum(d.GrossAmount), 0)) FROM qrySalesDocuments AS d
        WHERE d.DocDate >= QDate('DashMonth') AND d.DocDate < QDate('DashEnd')) AS MonthSales,
       (SELECT CCur(Nz(Sum(d.VATAmount), 0)) FROM qrySalesDocuments AS d
        WHERE d.DocDate >= QDate('DashMonth') AND d.DocDate < QDate('DashEnd')) AS MonthVAT,
       (SELECT Count(*) FROM SalesInvoices AS h
        WHERE h.InvoiceDate >= QDate('DashMonth') AND h.InvoiceDate < QDate('DashEnd')) AS MonthInvoices,
       (SELECT CCur(Nz(Sum(e.Amount), 0)) FROM Expenses AS e
        WHERE e.ExpenseDate >= QDate('DashMonth') AND e.ExpenseDate < QDate('DashEnd')) AS MonthExpenses,
       (SELECT CCur(Nz(Sum(c.CurrentBalance), 0)) FROM Customers AS c WHERE c.CurrentBalance > 0) AS CustomerDebt,
       (SELECT Count(*) FROM Customers AS c WHERE c.CurrentBalance > 0) AS DebtorCount,
       (SELECT CCur(Nz(Sum(s.CurrentBalance), 0)) FROM Suppliers AS s WHERE s.CurrentBalance > 0) AS SupplierDue,
       (SELECT CCur(Nz(Sum(p.CurrentQuantity * p.AverageCost), 0)) FROM Products AS p
        WHERE p.IsActive <> 0 AND p.CurrentQuantity > 0) AS StockValue,
       (SELECT Count(*) FROM LowStockQuery) AS LowStockCount
FROM Settings AS st
WHERE st.SettingID = 1
```

## qryRepDocs

عمليات المندوبين: صافي المبيعات بدون الضريبة والتحصيل

```sql
SELECT h.SalesRepID, h.InvoiceDate AS DocDate, h.TaxableAmount AS NetSales, h.PaidAmount AS Collected
FROM SalesInvoices AS h
WHERE h.SalesRepID Is Not Null
UNION ALL
SELECT r.SalesRepID, r.ReturnDate, -r.TaxableAmount, -r.RefundedAmount
FROM SalesReturns AS r
WHERE r.SalesRepID Is Not Null
UNION ALL
SELECT p.SalesRepID, p.PaymentDate, CCur(0), p.Amount
FROM CustomerPayments AS p
WHERE p.SalesRepID Is Not Null
```

## qryRepPeriodTotals

مبيعات وتحصيل كل مندوب في الفترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT SalesRepID, Sum(NetSales) AS SumSales, Sum(Collected) AS SumCollected
FROM qryRepDocs
WHERE DocDate >= QDate('PeriodStart') AND DocDate < QDate('PeriodEnd')
GROUP BY SalesRepID
```

## qryRepTargetTotals

أهداف كل مندوب في أشهر الفترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT SalesRepID, Sum(TargetAmount) AS SumTarget
FROM SalesRepTargets
WHERE TargetYear * 100 + TargetMonth >= Year(QDate('PeriodStart')) * 100 + Month(QDate('PeriodStart'))
  AND TargetYear * 100 + TargetMonth <= Year(DateAdd('d', -1, QDate('PeriodEnd'))) * 100
                                        + Month(DateAdd('d', -1, QDate('PeriodEnd')))
GROUP BY SalesRepID
```

## qryRepCommissionPaid

ما صُرف لكل مندوب من عمولاته (سندات صرف النقدية)

```sql
SELECT SalesRepID, Sum(Amount) AS SumPaid
FROM CashVouchers
WHERE Category = 'COMMISSION' AND SalesRepID Is Not Null
GROUP BY SalesRepID
```

## qryRepCommissionPosted

العمولات المرحَّلة لكل مندوب

```sql
SELECT l.SalesRepID, Sum(l.Commission) AS SumPosted
FROM CommissionLines AS l INNER JOIN CommissionRuns AS r ON l.CommissionRunID = r.CommissionRunID
WHERE r.Status = 'POSTED'
GROUP BY l.SalesRepID
```

## RepPerformanceQuery

أداء المندوبين في الفترة: المبيعات والتحصيل والهدف والإنجاز والعمولة المتوقعة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT s.SalesRepID, s.RepCode, s.RepName, s.Region, s.IsActive, s.CommissionRate, s.CommissionBase,
       CCur(Nz(t.SumSales, 0)) AS NetSales, CCur(Nz(t.SumCollected, 0)) AS Collections, CCur(Nz(g.SumTarget, 0)) AS Target,
       IIf(CCur(Nz(g.SumTarget, 0)) = 0, Null, CCur(Nz(t.SumSales, 0)) / CCur(Nz(g.SumTarget, 0))) AS Achievement,
       IIf(s.CommissionBase = 'COLLECTION', CCur(Nz(t.SumCollected, 0)), CCur(Nz(t.SumSales, 0))) AS BaseAmount,
       IIf(IIf(s.CommissionBase = 'COLLECTION', CCur(Nz(t.SumCollected, 0)), CCur(Nz(t.SumSales, 0))) > 0,
           Round(IIf(s.CommissionBase = 'COLLECTION', CCur(Nz(t.SumCollected, 0)), CCur(Nz(t.SumSales, 0))) * s.CommissionRate, 2),
           0) AS Commission
FROM ([@SalesReps] AS s LEFT JOIN qryRepPeriodTotals AS t ON s.SalesRepID = t.SalesRepID)
     LEFT JOIN qryRepTargetTotals AS g ON s.SalesRepID = g.SalesRepID
WHERE s.IsActive <> 0 OR CCur(Nz(t.SumSales, 0)) <> 0 OR CCur(Nz(t.SumCollected, 0)) <> 0
```

## RepCustomersQuery

عملاء كل مندوب وأرصدتهم

```sql
SELECT s.SalesRepID, s.RepName, c.CustomerID, c.CustomerName, c.Mobile, b.Balance
FROM ([@Customers] AS c INNER JOIN [@SalesReps] AS s ON c.SalesRepID = s.SalesRepID)
     INNER JOIN CustomerBalanceQuery AS b ON c.CustomerID = b.CustomerID
```

## RepCommissionBalanceQuery

العمولات المستحقة لكل مندوب: المرحَّل والمصروف والباقي

```sql
SELECT s.SalesRepID, s.RepCode, s.RepName, CCur(Nz(p.SumPosted, 0)) AS Posted, CCur(Nz(d.SumPaid, 0)) AS Paid,
       CCur(Nz(p.SumPosted, 0)) - CCur(Nz(d.SumPaid, 0)) AS Payable
FROM ([@SalesReps] AS s LEFT JOIN qryRepCommissionPosted AS p ON s.SalesRepID = p.SalesRepID)
     LEFT JOIN qryRepCommissionPaid AS d ON s.SalesRepID = d.SalesRepID
```

## CommissionSheetQuery

مسير العمولات المختار بأسطر المندوبين

المعاملات: `CommissionRunID`

```sql
SELECT r.CommissionRunID, r.RunNumber, r.RunMonth, r.Status, l.SalesRepID, l.RepName, l.NetSales, l.Collections,
       IIf(l.CommissionBase = 'COLLECTION', 'التحصيل', 'المبيعات') AS BaseName, l.BaseAmount, l.CommissionRate,
       l.Adjustment, l.Commission, l.Notes
FROM CommissionRuns AS r INNER JOIN CommissionLines AS l ON r.CommissionRunID = l.CommissionRunID
WHERE r.CommissionRunID = QLong('CommissionRunID')
```

## qryIndicatorLines

أسطر القيود مع مجموعة الحساب (المستوى 2) لحساب المؤشرات المالية

```sql
SELECT l.AccountCode, a.Level2Code, e.EntryDate, e.SourceType, l.Debit, l.Credit
FROM (JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)
     INNER JOIN Accounts AS a ON l.AccountCode = a.AccountCode
```

## FinancialIndicatorsQuery

المؤشرات المالية (صف واحد): هامش الربح، دوران المخزون، فترة التحصيل، السيولة

المعاملات: `IndEnd`, `IndMonth`, `IndPrevMonth`, `IndYear`, `Ind90`

```sql
SELECT CCur(Nz(Sum(IIf(i.Level2Code = 41 AND i.EntryDate >= QDate('IndMonth') AND i.EntryDate < QDate('IndEnd') AND i.SourceType <> 'YEAR_CLOSE', i.Credit - i.Debit, 0)), 0)) AS MonthSales,
       CCur(Nz(Sum(IIf(i.Level2Code = 51 AND i.EntryDate >= QDate('IndMonth') AND i.EntryDate < QDate('IndEnd') AND i.SourceType <> 'YEAR_CLOSE', i.Debit - i.Credit, 0)), 0)) AS MonthCost,
       CCur(Nz(Sum(IIf(i.Level2Code = 41 AND i.EntryDate >= QDate('IndPrevMonth') AND i.EntryDate < QDate('IndMonth') AND i.SourceType <> 'YEAR_CLOSE', i.Credit - i.Debit, 0)), 0)) AS PrevSales,
       CCur(Nz(Sum(IIf(i.Level2Code = 51 AND i.EntryDate >= QDate('IndPrevMonth') AND i.EntryDate < QDate('IndMonth') AND i.SourceType <> 'YEAR_CLOSE', i.Debit - i.Credit, 0)), 0)) AS PrevCost,
       CCur(Nz(Sum(IIf(i.Level2Code = 51 AND i.EntryDate >= QDate('IndYear') AND i.EntryDate < QDate('IndEnd') AND i.SourceType <> 'YEAR_CLOSE', i.Debit - i.Credit, 0)), 0)) AS YearCost,
       CCur(Nz(Sum(IIf((i.AccountCode = 1400 OR i.AccountCode BETWEEN 140001 AND 149999) AND i.EntryDate < QDate('IndYear'), i.Debit - i.Credit, 0)), 0)) AS StockStart,
       CCur(Nz(Sum(IIf((i.AccountCode = 1400 OR i.AccountCode BETWEEN 140001 AND 149999) AND i.EntryDate < QDate('IndEnd'), i.Debit - i.Credit, 0)), 0)) AS StockEnd,
       CCur(Nz(Sum(IIf(i.AccountCode = 1300 AND i.EntryDate < QDate('IndEnd'), i.Debit - i.Credit, 0)), 0)) AS Receivables,
       CCur(Nz(Sum(IIf(i.AccountCode = 1300 AND i.SourceType = 'SALE' AND i.EntryDate >= QDate('Ind90') AND i.EntryDate < QDate('IndEnd'), i.Debit, 0)), 0)) AS CreditSales,
       CCur(Nz(Sum(IIf(i.Level2Code = 11 AND i.EntryDate < QDate('IndEnd'), i.Debit - i.Credit, 0)), 0)) AS CurrentAssets,
       CCur(Nz(Sum(IIf(i.Level2Code = 21 AND i.EntryDate < QDate('IndEnd'), i.Credit - i.Debit, 0)), 0)) AS CurrentLiabilities
FROM qryIndicatorLines AS i
```

## qryDashboardTopProducts

صافي الكمية المباعة لكل منتج منذ بداية الشهر (لوحة التحكم)

المعاملات: `DashMonth`, `DashEnd`

```sql
SELECT l.ProductID, p.ProductName, Sum(l.SignedQty) AS NetQty, Sum(l.LineGross) AS NetSales
FROM qrySalesLineItems AS l INNER JOIN Products AS p ON l.ProductID = p.ProductID
WHERE l.DocDate >= QDate('DashMonth') AND l.DocDate < QDate('DashEnd')
GROUP BY l.ProductID, p.ProductName
HAVING Sum(l.SignedQty) > 0
```

## qryEInvoiceDocs

مستندات البيع وحالة الفاتورة الإلكترونية (الفواتير والمرتجعات)

```sql
SELECT 'SALE' AS DocKind, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber, h.InvoiceDate AS DocDate,
       'فاتورة بيع' AS DocKindName, c.CustomerName, h.TotalAmount, h.ZatcaStatus AS EStatus,
       IIf(h.ZatcaStatus = 'PENDING', 'بانتظار الإرسال', IIf(h.ZatcaStatus = 'REPORTED', 'مُبلَّغ', IIf(h.ZatcaStatus = 'CLEARED', 'معتمد', IIf(h.ZatcaStatus = 'WARNING', 'مقبول مع تحذير', IIf(h.ZatcaStatus = 'REJECTED', 'مرفوض', IIf(h.ZatcaStatus = 'SUBMITTED', 'مُرسل', IIf(h.ZatcaStatus = 'VALID', 'صالح', IIf(h.ZatcaStatus = 'INVALID', 'غير صالح', IIf(h.ZatcaStatus = 'CANCELLED', 'ملغى', 'لا يُرسل'))))))))) AS StatusName,
       Nz(h.EInvoiceAttempts, 0) AS Attempts, h.EInvoiceError AS LastError, h.ICV, h.InvoiceSubType
FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
UNION ALL
SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, 'مرتجع بيع', c.CustomerName, r.TotalAmount,
       r.ZatcaStatus, IIf(r.ZatcaStatus = 'PENDING', 'بانتظار الإرسال', IIf(r.ZatcaStatus = 'REPORTED', 'مُبلَّغ', IIf(r.ZatcaStatus = 'CLEARED', 'معتمد', IIf(r.ZatcaStatus = 'WARNING', 'مقبول مع تحذير', IIf(r.ZatcaStatus = 'REJECTED', 'مرفوض', IIf(r.ZatcaStatus = 'SUBMITTED', 'مُرسل', IIf(r.ZatcaStatus = 'VALID', 'صالح', IIf(r.ZatcaStatus = 'INVALID', 'غير صالح', IIf(r.ZatcaStatus = 'CANCELLED', 'ملغى', 'لا يُرسل'))))))))),
       Nz(r.EInvoiceAttempts, 0), r.EInvoiceError, r.ICV, r.InvoiceSubType
FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID
```

## EInvoiceReportQuery

تقرير مستندات الفاتورة الإلكترونية: الحالة ومجموعتها والمبلغ بإشارته

```sql
SELECT d.DocKind, d.DocID, d.DocNumber, d.DocDate, d.DocKindName, d.CustomerName, d.TotalAmount,
       IIf(d.DocKind = 'RETURN', -d.TotalAmount, d.TotalAmount) AS SignedTotal, d.EStatus, d.StatusName,
       d.Attempts, d.LastError,
       IIf(d.EStatus IN ('REJECTED', 'INVALID'), 1, IIf(d.EStatus IN ('PENDING', 'SUBMITTED'), 2,
       IIf(d.EStatus IN ('REPORTED', 'CLEARED', 'WARNING', 'VALID'), 3, IIf(d.EStatus = 'CANCELLED', 4, 5)))) AS GroupNo
FROM qryEInvoiceDocs AS d
```

## qrySalesDocPrint

بيانات طباعة فواتير البيع والإشعارات الدائنة (سطر لكل صنف)

```sql
SELECT 'SALE' AS DocKind, h.SalesInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.InvoiceDate AS DocDate, '' AS OriginalNumber, h.InvoiceSubType, h.PaymentType,
       h.CustomerID, c.CustomerName, c.VATNumber AS CustomerVAT, c.City AS CustomerCity,
       c.District AS CustomerDistrict, c.StreetName AS CustomerStreet,
       c.BuildingNo AS CustomerBuilding, c.PostalCode AS CustomerPostal, e.EmployeeName,
       h.SubTotal AS DocSubTotal, h.Discount AS DocDiscount, h.TaxableAmount, h.Tax AS DocTax,
       h.TotalAmount, h.PaidAmount, h.RemainingAmount, h.AmountTendered, h.ChangeDue,
       d.LineNumber, p.ProductName, p.ProductCode, u.UnitName, v.UnitName AS LineUnit,
       d.Quantity, d.UnitPrice,
       d.Discount AS LineDiscount, d.NetAmount, d.VATRate, d.Tax AS LineTax, d.LineTotal,
       h.OrderType, h.TableNo, h.OrderName, d.LineNote
FROM (((((SalesInvoices AS h INNER JOIN SalesInvoiceDetails AS d ON h.SalesInvoiceID = d.SalesInvoiceID)
       INNER JOIN Products AS p ON d.ProductID = p.ProductID)
      INNER JOIN Units AS u ON p.UnitID = u.UnitID)
     INNER JOIN Customers AS c ON h.CustomerID = c.CustomerID)
    INNER JOIN Employees AS e ON h.EmployeeID = e.EmployeeID)
    LEFT JOIN Units AS v ON d.UnitID = v.UnitID
UNION ALL
SELECT 'RETURN', r.SalesReturnID, r.ReturnNumber, r.ReturnDate, o.InvoiceNumber, r.InvoiceSubType,
       r.RefundType, r.CustomerID, c.CustomerName, c.VATNumber, c.City, c.District, c.StreetName,
       c.BuildingNo, c.PostalCode, e.EmployeeName, r.SubTotal, r.Discount, r.TaxableAmount, r.Tax,
       r.TotalAmount, r.RefundedAmount, r.TotalAmount - r.RefundedAmount, CCur(0), CCur(0),
       rd.ReturnDetailID, p.ProductName, p.ProductCode, u.UnitName, v.UnitName,
       rd.Quantity, rd.UnitPrice,
       rd.Discount, rd.NetAmount, rd.VATRate, rd.Tax, rd.LineTotal, o.OrderType, o.TableNo, o.OrderName,
       od.LineNote
FROM (((((((SalesReturns AS r INNER JOIN SalesReturnDetails AS rd ON r.SalesReturnID = rd.SalesReturnID)
        INNER JOIN SalesInvoices AS o ON r.SalesInvoiceID = o.SalesInvoiceID)
        INNER JOIN SalesInvoiceDetails AS od ON rd.SalesDetailID = od.SalesDetailID)
       INNER JOIN Products AS p ON rd.ProductID = p.ProductID)
      INNER JOIN Units AS u ON p.UnitID = u.UnitID)
     INNER JOIN Customers AS c ON r.CustomerID = c.CustomerID)
    INNER JOIN Employees AS e ON r.EmployeeID = e.EmployeeID)
    LEFT JOIN Units AS v ON rd.UnitID = v.UnitID
```

## qryPurchaseDocPrint

بيانات طباعة فواتير الشراء ومرتجعاتها (سطر لكل صنف)

```sql
SELECT 'PURCHASE' AS DocKind, h.PurchaseInvoiceID AS DocID, h.InvoiceNumber AS DocNumber,
       h.InvoiceDate AS DocDate, h.SupplierInvoiceNo, '' AS OriginalNumber, h.PaymentType,
       '' AS Reason, h.SupplierID, s.SupplierName, s.VATNumber AS SupplierVAT,
       s.Mobile AS SupplierMobile, e.EmployeeName, h.SubTotal AS DocSubTotal,
       h.Discount AS DocDiscount, h.TaxableAmount, h.Tax AS DocTax, h.TotalAmount,
       h.PaidAmount, h.RemainingAmount, d.LineNumber, p.ProductCode, p.ProductName,
       u.UnitName, v.UnitName AS LineUnit,
       d.Quantity, d.UnitCost, d.Discount AS LineDiscount, d.NetAmount, d.VATRate,
       d.Tax AS LineTax, d.LineTotal
FROM (((((PurchaseInvoices AS h INNER JOIN PurchaseInvoiceDetails AS d
         ON h.PurchaseInvoiceID = d.PurchaseInvoiceID)
       INNER JOIN Products AS p ON d.ProductID = p.ProductID)
      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)
     INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID)
    INNER JOIN Employees AS e ON h.EmployeeID = e.EmployeeID)
    LEFT JOIN [@Units] AS v ON d.UnitID = v.UnitID
UNION ALL
SELECT 'RETURN', r.PurchaseReturnID, r.ReturnNumber, r.ReturnDate, o.SupplierInvoiceNo,
       o.InvoiceNumber, r.RefundType, r.Reason, r.SupplierID, s.SupplierName, s.VATNumber,
       s.Mobile, e.EmployeeName, r.SubTotal, r.Discount, r.TaxableAmount, r.Tax, r.TotalAmount,
       r.RefundedAmount, r.TotalAmount - r.RefundedAmount, od.LineNumber, p.ProductCode,
       p.ProductName, u.UnitName, v.UnitName, rd.Quantity, rd.UnitCost, rd.Discount, rd.NetAmount,
       rd.VATRate, rd.Tax, rd.LineTotal
FROM (((((((PurchaseReturns AS r INNER JOIN PurchaseReturnDetails AS rd
           ON r.PurchaseReturnID = rd.PurchaseReturnID)
         INNER JOIN PurchaseInvoiceDetails AS od ON rd.PurchaseDetailID = od.PurchaseDetailID)
        INNER JOIN PurchaseInvoices AS o ON r.PurchaseInvoiceID = o.PurchaseInvoiceID)
       INNER JOIN Products AS p ON rd.ProductID = p.ProductID)
      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)
     INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID)
    INNER JOIN Employees AS e ON r.EmployeeID = e.EmployeeID)
    LEFT JOIN [@Units] AS v ON rd.UnitID = v.UnitID
```

## qryVoucherPrint

بيانات طباعة سندات القبض (من العملاء) وسندات الصرف (للموردين)

```sql
SELECT 'RECEIPT' AS DocKind, p.PaymentID AS DocID, p.PaymentNumber AS DocNumber,
       p.PaymentDate AS DocDate, 1 AS LineNumber, c.CustomerName AS PartyName,
       c.Mobile AS PartyMobile, p.Amount, m.MethodName, p.Notes, e.EmployeeName,
       c.CurrentBalance AS PartyBalance
FROM ((CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID)
      INNER JOIN [@PaymentMethods] AS m ON p.PaymentMethodID = m.PaymentMethodID)
     INNER JOIN Employees AS e ON p.EmployeeID = e.EmployeeID
UNION ALL
SELECT 'PAYMENT', p.PaymentID, p.PaymentNumber, p.PaymentDate, 1, s.SupplierName, s.Mobile,
       p.Amount, m.MethodName, p.Notes, e.EmployeeName, s.CurrentBalance
FROM ((SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID)
      INNER JOIN [@PaymentMethods] AS m ON p.PaymentMethodID = m.PaymentMethodID)
     INNER JOIN Employees AS e ON p.EmployeeID = e.EmployeeID
```

## qryCashMovements

كل حركات النقدية في الخزينة والصناديق: داخل (+) وخارج (−)

```sql
SELECT h.CashBoxID, h.InvoiceDate AS MoveDate, 'SALE' AS MoveType, 'فاتورة بيع' AS MoveTypeName,
       h.InvoiceNumber AS DocNumber, c.CustomerName AS PartyName, h.Notes AS Details,
       h.PaidAmount AS AmountIn, CCur(0) AS AmountOut, h.EmployeeID
FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
WHERE h.CashBoxID Is Not Null AND h.PaidAmount <> 0
UNION ALL
SELECT r.CashBoxID, r.ReturnDate, 'SALES_RETURN', 'مرتجع بيع (رد نقدي)', r.ReturnNumber,
       c.CustomerName, r.Reason, CCur(0), r.RefundedAmount, r.EmployeeID
FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID
WHERE r.CashBoxID Is Not Null AND r.RefundedAmount <> 0
UNION ALL
SELECT p.CashBoxID, p.PaymentDate, 'CUSTOMER_PAYMENT', 'سند قبض من عميل', p.PaymentNumber,
       c.CustomerName, p.Notes, p.Amount, CCur(0), p.EmployeeID
FROM CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID
WHERE p.CashBoxID Is Not Null
UNION ALL
SELECT h.CashBoxID, h.InvoiceDate, 'PURCHASE', 'فاتورة شراء', h.InvoiceNumber,
       s.SupplierName, h.Notes, CCur(0), h.PaidAmount, h.EmployeeID
FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE h.CashBoxID Is Not Null AND h.PaidAmount <> 0
UNION ALL
SELECT r.CashBoxID, r.ReturnDate, 'PURCHASE_RETURN', 'مرتجع شراء (استرداد نقدي)', r.ReturnNumber,
       s.SupplierName, r.Reason, r.RefundedAmount, CCur(0), r.EmployeeID
FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID
WHERE r.CashBoxID Is Not Null AND r.RefundedAmount <> 0
UNION ALL
SELECT p.CashBoxID, p.PaymentDate, 'SUPPLIER_PAYMENT', 'سند صرف لمورد', p.PaymentNumber,
       s.SupplierName, p.Notes, CCur(0), p.Amount, p.EmployeeID
FROM SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID
WHERE p.CashBoxID Is Not Null
UNION ALL
SELECT e.CashBoxID, e.ExpenseDate, 'EXPENSE', 'مصروف', e.ExpenseNumber,
       t.ExpenseTypeName, e.Description, CCur(0), e.TotalAmount, e.EmployeeID
FROM Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID
WHERE e.CashBoxID Is Not Null
UNION ALL
SELECT v.CashBoxID, v.VoucherDate, 'CASH_IN',
       IIf(v.Category = 'OWNER', 'إيداع من المالك', IIf(v.Category = 'OVERAGE', 'زيادة في الصندوق',
           'سند قبض نقدية')),
       v.VoucherNumber, v.PartyName, v.Description, v.Amount, CCur(0), v.EmployeeID
FROM CashVouchers AS v
WHERE v.VoucherType = 'IN'
UNION ALL
SELECT v.CashBoxID, v.VoucherDate, 'CASH_OUT',
       IIf(v.Category = 'OWNER', 'تسوية مع المالك', IIf(v.Category = 'EXPENSE', 'مصروف (سند صرف)',
           IIf(v.Category = 'ADVANCE', 'سلفة موظف', IIf(v.Category = 'SHORTAGE', 'عجز في الصندوق',
           'سند صرف نقدية')))),
       v.VoucherNumber, v.PartyName, v.Description, CCur(0), v.Amount, v.EmployeeID
FROM CashVouchers AS v
WHERE v.VoucherType = 'OUT'
UNION ALL
SELECT v.CashBoxID, v.VoucherDate, 'TRANSFER_OUT', 'تحويل إلى صندوق آخر', v.VoucherNumber,
       b.BoxName, v.Description, CCur(0), v.Amount, v.EmployeeID
FROM CashVouchers AS v INNER JOIN [@CashBoxes] AS b ON v.ToCashBoxID = b.CashBoxID
WHERE v.VoucherType = 'TRANSFER'
UNION ALL
SELECT v.ToCashBoxID, IIf(v.InTransit, v.ReceivedAt, v.VoucherDate), 'TRANSFER_IN', 'تحويل من صندوق آخر',
       v.VoucherNumber, b.BoxName, v.Description, v.Amount, CCur(0), v.EmployeeID
FROM CashVouchers AS v INNER JOIN [@CashBoxes] AS b ON v.CashBoxID = b.CashBoxID
WHERE v.VoucherType = 'TRANSFER' AND (v.InTransit = 0 OR v.ReceivedAt Is Not Null)
UNION ALL
SELECT t.CashBoxID, t.TxDate, 'BANK_DEPOSIT', 'إيداع في البنك', t.TxNumber, k.BankName, t.Description,
       CCur(0), t.Amount, t.EmployeeID
FROM BankTransactions AS t INNER JOIN [@Banks] AS k ON t.BankID = k.BankID
WHERE t.TxType = 'DEPOSIT'
UNION ALL
SELECT t.CashBoxID, t.TxDate, 'BANK_WITHDRAW', 'سحب من البنك', t.TxNumber, k.BankName, t.Description,
       t.Amount, CCur(0), t.EmployeeID
FROM BankTransactions AS t INNER JOIN [@Banks] AS k ON t.BankID = k.BankID
WHERE t.TxType = 'WITHDRAW'
UNION ALL
SELECT r.CashBoxID, r.PaidDate, 'PAYROLL', 'صرف الرواتب', r.RunNumber, '-', r.Notes, CCur(0), r.PaidAmount,
       r.EmployeeID
FROM PayrollRuns AS r
WHERE r.Status = 'POSTED' AND r.PaidFrom = 'CASHBOX' AND r.PaidAmount <> 0
UNION ALL
SELECT a.CashBoxID, a.PurchaseDate, 'ASSET', 'شراء أصل ثابت', a.AssetCode, a.AssetName, a.Notes,
       CCur(0), a.Cost + a.InputVAT, a.EmployeeID
FROM FixedAssets AS a
WHERE a.SourceType = 'CASHBOX'
UNION ALL
SELECT a.DisposalCashBoxID, a.DisposalDate, 'ASSET_SALE', 'بيع أصل ثابت', a.AssetCode, a.AssetName, a.Notes,
       a.DisposalProceeds + a.DisposalVAT, CCur(0), a.EmployeeID
FROM FixedAssets AS a
WHERE a.Status = 'DISPOSED' AND a.DisposalTo = 'CASHBOX' AND a.DisposalProceeds <> 0
UNION ALL
SELECT b.CashBoxID, b.OpeningDate, 'OPENING', 'رصيد افتتاحي', '-', b.BoxName, b.Notes,
       b.OpeningBalance, CCur(0), Null
FROM [@CashBoxes] AS b
WHERE b.OpeningBalance <> 0
```

## qryCashBoxTotals

إجمالي الداخل والخارج لكل صندوق

```sql
SELECT CashBoxID, Sum(AmountIn) AS BoxIn, Sum(AmountOut) AS BoxOut, Max(MoveDate) AS LastMoveDate
FROM qryCashMovements
GROUP BY CashBoxID
```

## CashBoxBalanceQuery

أرصدة الخزينة والصناديق الآن

```sql
SELECT b.CashBoxID, b.BoxName, b.BoxType,
       IIf(b.BoxType = 'MAIN', 'خزينة رئيسية', IIf(b.BoxType = 'CUSTODY', 'عهدة مندوب', 'صندوق كاشير')) AS BoxTypeName,
       b.IsActive,
       CCur(Nz(t.BoxIn, 0)) AS TotalIn, CCur(Nz(t.BoxOut, 0)) AS TotalOut,
       CCur(Nz(t.BoxIn, 0)) - CCur(Nz(t.BoxOut, 0)) AS Balance, t.LastMoveDate
FROM [@CashBoxes] AS b LEFT JOIN qryCashBoxTotals AS t ON b.CashBoxID = t.CashBoxID
ORDER BY b.BoxType DESC, b.BoxName
```

## CashStatementQuery

حركة الخزينة / الصندوق لفترة: رصيد أول المدة ثم الحركات (0 = كل الصناديق)

المعاملات: `PeriodStart`, `PeriodEnd`, `CashBoxID`

```sql
SELECT 1 AS SortKey, m.MoveDate, m.MoveType, m.MoveTypeName, m.DocNumber, m.PartyName, m.Details,
       b.BoxName, m.AmountIn, m.AmountOut, m.CashBoxID
FROM qryCashMovements AS m INNER JOIN [@CashBoxes] AS b ON m.CashBoxID = b.CashBoxID
WHERE (QLong('CashBoxID') = 0 OR m.CashBoxID = QLong('CashBoxID')) AND m.MoveDate >= QDate('PeriodStart') AND m.MoveDate < QDate('PeriodEnd')
UNION ALL
SELECT 0, QDate('PeriodStart'), 'BALANCE_FWD', 'رصيد أول المدة', '-', Null, Null, Null,
       IIf(CCur(Nz(Sum(o.AmountIn), 0)) - CCur(Nz(Sum(o.AmountOut), 0)) > 0, CCur(Nz(Sum(o.AmountIn), 0)) - CCur(Nz(Sum(o.AmountOut), 0)), 0),
       IIf(CCur(Nz(Sum(o.AmountIn), 0)) - CCur(Nz(Sum(o.AmountOut), 0)) < 0, CCur(Nz(Sum(o.AmountOut), 0)) - CCur(Nz(Sum(o.AmountIn), 0)), 0),
       QLong('CashBoxID')
FROM qryCashMovements AS o
WHERE (QLong('CashBoxID') = 0 OR o.CashBoxID = QLong('CashBoxID')) AND o.MoveDate < QDate('PeriodStart')
ORDER BY SortKey, MoveDate
```

## qryCashDays

مقبوضات ومدفوعات كل يوم داخل الفترة

المعاملات: `PeriodStart`, `PeriodEnd`, `CashBoxID`

```sql
SELECT DateValue(m.MoveDate) AS CashDay, Sum(m.AmountIn) AS Receipts, Sum(m.AmountOut) AS Payments,
       Count(*) AS MoveCount
FROM qryCashMovements AS m
WHERE (QLong('CashBoxID') = 0 OR m.CashBoxID = QLong('CashBoxID')) AND m.MoveDate >= QDate('PeriodStart') AND m.MoveDate < QDate('PeriodEnd')
GROUP BY DateValue(m.MoveDate)
```

## qryCashDayOpening

رصيد أول كل يوم من أيام الحركة (كل الحركات قبل ذلك اليوم)

المعاملات: `PeriodStart`, `PeriodEnd`, `CashBoxID`

```sql
SELECT d.CashDay, Sum(x.AmountIn - x.AmountOut) AS DayOpening
FROM qryCashDays AS d, qryCashMovements AS x
WHERE (QLong('CashBoxID') = 0 OR x.CashBoxID = QLong('CashBoxID')) AND x.MoveDate < d.CashDay
GROUP BY d.CashDay
```

## CashDailyQuery

حركة الخزينة اليومية: رصيد أول اليوم والمقبوضات والمدفوعات ورصيد آخر اليوم

المعاملات: `PeriodStart`, `PeriodEnd`, `CashBoxID`

```sql
SELECT d.CashDay, CCur(Nz(o.DayOpening, 0)) AS OpeningBalance, d.Receipts, d.Payments,
       CCur(Nz(o.DayOpening, 0)) + d.Receipts - d.Payments AS ClosingBalance, d.MoveCount
FROM qryCashDays AS d LEFT JOIN qryCashDayOpening AS o ON d.CashDay = o.CashDay
ORDER BY d.CashDay
```

## qryCashBoxMoves

حركات النقدية داخل الفترة لكل صندوق، بيومها

المعاملات: `PeriodStart`, `PeriodEnd`, `CashBoxID`

```sql
SELECT m.CashBoxID, DateValue(m.MoveDate) AS CashDay, m.MoveDate, m.MoveType, m.MoveTypeName, m.DocNumber,
       m.PartyName, m.Details, m.AmountIn, m.AmountOut
FROM qryCashMovements AS m
WHERE (QLong('CashBoxID') = 0 OR m.CashBoxID = QLong('CashBoxID')) AND m.MoveDate >= QDate('PeriodStart') AND m.MoveDate < QDate('PeriodEnd')
```

## qryCashBoxDays

أيام الحركة لكل صندوق داخل الفترة

المعاملات: `PeriodStart`, `PeriodEnd`, `CashBoxID`

```sql
SELECT d.CashBoxID, d.CashDay
FROM qryCashBoxMoves AS d
GROUP BY d.CashBoxID, d.CashDay
```

## qryCashBoxDayOpening

رصيد أول كل يوم لكل صندوق (كل حركاته قبل ذلك اليوم)

المعاملات: `PeriodStart`, `PeriodEnd`, `CashBoxID`

```sql
SELECT d.CashBoxID, d.CashDay, Sum(x.AmountIn - x.AmountOut) AS BoxOpening
FROM qryCashBoxDays AS d, qryCashMovements AS x
WHERE x.CashBoxID = d.CashBoxID AND x.MoveDate < d.CashDay
GROUP BY d.CashBoxID, d.CashDay
```

## qryCashBoxDayClosings

تصفيات الكاشير لكل صندوق في كل يوم: عددها والنقدية بالعدّ والفرق

```sql
SELECT c.CashBoxID, DateValue(c.ClosingDate) AS CashDay, Count(*) AS DayClosings,
       Sum(c.CountedAmount) AS DayCounted, Sum(c.Difference) AS DayDifference
FROM CashClosings AS c
GROUP BY c.CashBoxID, DateValue(c.ClosingDate)
```

## CashDayBookQuery

يومية الصندوق التفصيلية: لكل صندوق ويوم رصيد أول اليوم ثم المقبوضات ثم المصروفات

المعاملات: `PeriodStart`, `PeriodEnd`, `CashBoxID`

```sql
SELECT m.CashBoxID * 100000 + DateDiff('d', QDate('PeriodStart'), m.CashDay) AS DayKey, m.CashBoxID, b.BoxName, m.CashDay,
       IIf(m.AmountIn > 0, 1, 2) AS SideNo, m.MoveDate, m.MoveType, m.MoveTypeName, m.DocNumber, m.PartyName,
       m.Details, m.AmountIn, m.AmountOut, CCur(Nz(o.BoxOpening, 0)) AS DayOpening,
       Nz(k.DayClosings, 0) AS ClosingCount, CCur(Nz(k.DayCounted, 0)) AS CountedTotal,
       CCur(Nz(k.DayDifference, 0)) AS DifferenceTotal
FROM ((qryCashBoxMoves AS m INNER JOIN [@CashBoxes] AS b ON m.CashBoxID = b.CashBoxID)
      LEFT JOIN qryCashBoxDayOpening AS o ON (m.CashBoxID = o.CashBoxID AND m.CashDay = o.CashDay))
     LEFT JOIN qryCashBoxDayClosings AS k ON (m.CashBoxID = k.CashBoxID AND m.CashDay = k.CashDay)
ORDER BY m.CashBoxID, m.CashDay, IIf(m.AmountIn > 0, 1, 2), m.MoveDate
```

## CashClosingsQuery

تصفيات يومية الكاشير خلال فترة (0 = كل الصناديق)

المعاملات: `PeriodStart`, `PeriodEnd`, `CashBoxID`

```sql
SELECT c.ClosingID, c.ClosingNumber, c.ClosingDate, b.BoxName, e.EmployeeName, c.PeriodStart,
       c.OpeningBalance, c.CashIn, c.CashOut, c.ExpectedBalance, c.CountedAmount, c.Difference,
       IIf(c.Destination = 'MAIN', 'الخزينة الرئيسية', IIf(c.Destination = 'OWNER', 'تسوية مع المالك',
           'يبقى في الصندوق')) AS DestinationName,
       t.BoxName AS ToBoxName, c.TransferAmount, c.KeptAmount, c.Notes, c.CashBoxID
FROM ((CashClosings AS c INNER JOIN [@CashBoxes] AS b ON c.CashBoxID = b.CashBoxID)
      INNER JOIN Employees AS e ON c.EmployeeID = e.EmployeeID)
     LEFT JOIN [@CashBoxes] AS t ON c.ToCashBoxID = t.CashBoxID
WHERE (QLong('CashBoxID') = 0 OR c.CashBoxID = QLong('CashBoxID')) AND c.ClosingDate >= QDate('PeriodStart') AND c.ClosingDate < QDate('PeriodEnd')
ORDER BY c.ClosingDate
```

## qryCashClosingPrint

بيانات طباعة تصفية الكاشير

```sql
SELECT c.ClosingID, c.ClosingNumber, c.ClosingDate, b.BoxName, e.EmployeeName, c.PeriodStart,
       c.OpeningBalance, c.CashIn, c.CashOut, c.ExpectedBalance, c.CountedAmount, c.Difference,
       IIf(c.Destination = 'MAIN', 'الخزينة الرئيسية', IIf(c.Destination = 'OWNER', 'تسوية مع المالك',
           'يبقى في الصندوق')) AS DestinationName,
       t.BoxName AS ToBoxName, c.TransferAmount, c.KeptAmount, c.Notes
FROM ((CashClosings AS c INNER JOIN [@CashBoxes] AS b ON c.CashBoxID = b.CashBoxID)
      INNER JOIN Employees AS e ON c.EmployeeID = e.EmployeeID)
     LEFT JOIN [@CashBoxes] AS t ON c.ToCashBoxID = t.CashBoxID
```

## qryCashVoucherPrint

بيانات طباعة سندات قبض وصرف وتحويل النقدية

```sql
SELECT v.CashVoucherID AS DocID, v.VoucherNumber, v.VoucherDate, v.VoucherType,
       IIf(v.VoucherType = 'IN', 'سند قبض نقدية', IIf(v.VoucherType = 'OUT', 'سند صرف نقدية',
           'سند تحويل نقدية')) AS VoucherTitle,
       IIf(v.Category = 'OWNER', IIf(v.VoucherType = 'IN', 'إيداع من المالك', 'تسوية مع المالك'),
           IIf(v.Category = 'EXPENSE', 'مصروف', IIf(v.Category = 'ADVANCE', 'سلفة موظف',
           IIf(v.Category = 'SHORTAGE', 'عجز في الصندوق', IIf(v.Category = 'OVERAGE', 'زيادة في الصندوق',
           IIf(v.Category = 'TRANSFER', 'تحويل بين الصناديق', 'أخرى')))))) AS CategoryName,
       b.BoxName, t.BoxName AS ToBoxName, v.Amount, v.PartyName, v.Description,
       x.ExpenseTypeName, e.EmployeeName
FROM ((((CashVouchers AS v INNER JOIN [@CashBoxes] AS b ON v.CashBoxID = b.CashBoxID)
        INNER JOIN Employees AS e ON v.EmployeeID = e.EmployeeID)
       LEFT JOIN [@CashBoxes] AS t ON v.ToCashBoxID = t.CashBoxID)
      LEFT JOIN Expenses AS ex ON v.ExpenseID = ex.ExpenseID)
     LEFT JOIN [@ExpenseTypes] AS x ON ex.ExpenseTypeID = x.ExpenseTypeID
```

## qrySaleCost

تكلفة كل فاتورة بيع

```sql
SELECT SalesInvoiceID, Sum(Quantity * UnitCost) AS SaleCost
FROM SalesInvoiceDetails
GROUP BY SalesInvoiceID
```

## qryReturnCost

تكلفة ما عاد للمخزون من كل مرتجع بيع

```sql
SELECT SalesReturnID, Sum(IIf(ReturnToStock, Quantity * UnitCost, 0)) AS ReturnCost
FROM SalesReturnDetails
GROUP BY SalesReturnID
```

## qryStockCountValue

قيمة فروقات كل جرد مُرحّل

```sql
SELECT ReferenceID AS StockCountID, Max(ReferenceNumber) AS CountNumber, Max(TransactionDate) AS CountDate,
       Max(WarehouseID) AS CountWarehouse, Sum(Quantity * UnitCost) AS CountValue
FROM InventoryTransactions
WHERE ReferenceType = 'STOCK_COUNT'
GROUP BY ReferenceID
```

## qryStockTransferValue

قيمة كل تحويل بين المخازن بتكلفة الترحيل

```sql
SELECT StockTransferID, Sum(CCur(Quantity * UnitCost)) AS TransferValue
FROM StockTransferLines
GROUP BY StockTransferID
```

## qryStockNoteValue

قيمة كل إذن تسليم أو استلام بتكلفته

```sql
SELECT StockNoteID, Sum(Quantity * UnitCost) AS NoteValue
FROM StockNoteLines
GROUP BY StockNoteID
```

## qryInvoicedNotes

الأذونات التي صدرت منها فواتير: فاتورة البيع أو الشراء وقيمة الإذن

```sql
SELECT n.StockNoteID, n.SalesInvoiceID, n.PurchaseInvoiceID, v.NoteValue
FROM StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID
WHERE n.Status = 'INVOICED'
```

## NotesNotInvoicedQuery

أذونات التسليم والاستلام المرحّلة التي لم تصدر فواتيرها بعد

```sql
SELECT n.StockNoteID, n.NoteNumber, n.NoteType, n.NoteDate, n.WarehouseID, w.WarehouseName,
       IIf(n.NoteType = 'DELIVERY', c.CustomerName, s.SupplierName) AS PartyName, v.NoteValue,
       DateDiff('d', n.NoteDate, Date()) AS DaysOpen, n.Notes
FROM (((StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID)
       INNER JOIN [@Warehouses] AS w ON n.WarehouseID = w.WarehouseID)
      LEFT JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID)
     LEFT JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID
WHERE n.Status = 'POSTED'
ORDER BY n.NoteDate
```

## qryOrderLineNotes

ما سُلِّم وما فُوتر من كل سطر طلبية: أسطر أذونات التسليم المرحّلة المرتبطة به (docs/62)

```sql
SELECT nl.SalesOrderLineID, Sum(nl.Quantity) AS NoteQty,
       Sum(IIf(n.Status = 'INVOICED', nl.Quantity, 0)) AS InvQty
FROM StockNoteLines AS nl INNER JOIN StockNotes AS n ON nl.StockNoteID = n.StockNoteID
WHERE n.Status <> 'DRAFT' AND nl.SalesOrderLineID Is Not Null
GROUP BY nl.SalesOrderLineID
```

## qrySalesOrderLineStatus

كل سطر طلبية: المطلوب والمُسلَّم والمفوتر والباقي، ومخزن الطلبية وحالتها

```sql
SELECT l.SalesOrderLineID, l.SalesOrderID, l.ProductID, o.WarehouseID, o.CustomerID, o.Status AS OrderStatus,
       l.Quantity, l.UnitPrice, Nz(d.NoteQty, 0) AS DeliveredQty, Nz(d.InvQty, 0) AS InvoicedQty,
       IIf(l.Quantity > Nz(d.NoteQty, 0), l.Quantity - Nz(d.NoteQty, 0), 0) AS RemainingQty
FROM (SalesOrderLines AS l INNER JOIN SalesOrders AS o ON l.SalesOrderID = o.SalesOrderID)
     LEFT JOIN qryOrderLineNotes AS d ON l.SalesOrderLineID = d.SalesOrderLineID
```

## qryReservedStock

الكمية المحجوزة لكل صنف في كل مخزن: باقي الطلبيات المعتمدة التي لم تُسلَّم

```sql
SELECT ProductID, WarehouseID, Sum(RemainingQty) AS ReservedQty
FROM qrySalesOrderLineStatus
WHERE OrderStatus In ('APPROVED', 'PREPARING', 'PARTIAL') AND RemainingQty > 0
GROUP BY ProductID, WarehouseID
```

## ReservedStockQuery

الأصناف المحجوزة لطلبيات العملاء: الرصيد والمحجوز والمتاح للبيع في كل مخزن

```sql
SELECT r.WarehouseID, w.WarehouseName, p.ProductID, p.ProductCode, p.ProductName,
       Nz(q.StockQty, 0) AS OnHandQty, r.ReservedQty, Nz(q.StockQty, 0) - r.ReservedQty AS FreeQty
FROM ((qryReservedStock AS r INNER JOIN [@Warehouses] AS w ON r.WarehouseID = w.WarehouseID)
      INNER JOIN Products AS p ON r.ProductID = p.ProductID)
     LEFT JOIN qryWarehouseStock AS q ON (r.ProductID = q.ProductID AND r.WarehouseID = q.WarehouseID)
ORDER BY w.WarehouseName, p.ProductName
```

## PendingOrdersQuery

أسطر طلبيات العملاء المفتوحة التي لم تُسلَّم كلها: الباقي وقيمته والتأخير عن الموعد

```sql
SELECT o.SalesOrderID, o.OrderNumber, o.OrderDate, o.RequiredDate, o.CustomerID, c.CustomerName, r.RepName,
       o.WarehouseID, w.WarehouseName, p.ProductCode, p.ProductName, s.Quantity, s.DeliveredQty, s.RemainingQty,
       s.RemainingQty * s.UnitPrice AS RemainingValue,
       IIf(o.Status = 'PARTIAL', 'مُسلَّمة جزئيًا', IIf(o.Status = 'PREPARING', 'قيد التجهيز', 'معتمدة')) AS StatusName,
       IIf(o.RequiredDate Is Null, 0, IIf(Date() > o.RequiredDate, DateDiff('d', o.RequiredDate, Date()), 0)) AS DaysLate
FROM ((((qrySalesOrderLineStatus AS s INNER JOIN SalesOrders AS o ON s.SalesOrderID = o.SalesOrderID)
        INNER JOIN [@Customers] AS c ON o.CustomerID = c.CustomerID)
       INNER JOIN [@Warehouses] AS w ON o.WarehouseID = w.WarehouseID)
      INNER JOIN Products AS p ON s.ProductID = p.ProductID)
     LEFT JOIN [@SalesReps] AS r ON o.SalesRepID = r.SalesRepID
WHERE o.Status In ('APPROVED', 'PREPARING', 'PARTIAL') AND s.RemainingQty > 0
ORDER BY o.OrderDate, o.OrderNumber
```

## qryPurchaseOrderLineNotes

ما استُلم وما فُوتر من كل سطر أمر شراء: أسطر أذونات الاستلام المرحّلة المرتبطة به (docs/74)

```sql
SELECT nl.PurchaseOrderLineID, Sum(nl.Quantity) AS NoteQty,
       Sum(IIf(n.Status = 'INVOICED', nl.Quantity, 0)) AS InvQty
FROM StockNoteLines AS nl INNER JOIN StockNotes AS n ON nl.StockNoteID = n.StockNoteID
WHERE n.Status <> 'DRAFT' AND nl.PurchaseOrderLineID Is Not Null
GROUP BY nl.PurchaseOrderLineID
```

## qryPurchaseOrderLineStatus

كل سطر أمر شراء: المطلوب والمستلم والمفوتر والباقي، ومخزن الأمر ومورده وحالته

```sql
SELECT l.PurchaseOrderLineID, l.PurchaseOrderID, l.ProductID, o.WarehouseID, o.SupplierID, o.Status AS OrderStatus,
       l.Quantity, l.UnitCost, Nz(d.NoteQty, 0) AS ReceivedQty, Nz(d.InvQty, 0) AS InvoicedQty,
       IIf(l.Quantity > Nz(d.NoteQty, 0), l.Quantity - Nz(d.NoteQty, 0), 0) AS RemainingQty
FROM (PurchaseOrderLines AS l INNER JOIN PurchaseOrders AS o ON l.PurchaseOrderID = o.PurchaseOrderID)
     LEFT JOIN qryPurchaseOrderLineNotes AS d ON l.PurchaseOrderLineID = d.PurchaseOrderLineID
```

## qryOnOrderStock

الكمية تحت الطلب لكل صنف: باقي أوامر الشراء المعتمدة التي لم تُستلم

```sql
SELECT ProductID, Sum(RemainingQty) AS OpenQty
FROM qryPurchaseOrderLineStatus
WHERE OrderStatus In ('APPROVED', 'PARTIAL') AND RemainingQty > 0
GROUP BY ProductID
```

## PurchaseSuggestQuery

اقتراح الشراء: الأصناف التي وصل رصيدها مع ما تحت الطلب إلى حد إعادة الطلب، والكمية المقترحة (docs/74)

```sql
SELECT p.ProductID, p.ProductCode, p.ProductName, p.SupplierID, s.SupplierName, p.CurrentQuantity,
       Nz(o.OpenQty, 0) AS OnOrderQty, p.MinimumQuantity, p.ReorderQuantity,
       IIf(p.ReorderQuantity > 0, p.ReorderQuantity,
           2 * p.MinimumQuantity - p.CurrentQuantity - Nz(o.OpenQty, 0)) AS SuggestQty,
       p.PurchasePrice,
       IIf(p.ReorderQuantity > 0, p.ReorderQuantity,
           2 * p.MinimumQuantity - p.CurrentQuantity - Nz(o.OpenQty, 0)) * p.PurchasePrice AS SuggestValue
FROM (Products AS p LEFT JOIN qryOnOrderStock AS o ON p.ProductID = o.ProductID)
     LEFT JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID
WHERE p.IsActive <> 0 AND p.TrackStock <> 0 AND p.MinimumQuantity > 0
  AND p.CurrentQuantity + Nz(o.OpenQty, 0) <= p.MinimumQuantity
ORDER BY s.SupplierName, p.ProductName
```

## PendingPurchaseOrdersQuery

أسطر أوامر الشراء المفتوحة التي لم تُستلم كلها: الباقي وقيمته والتأخير عن الموعد

```sql
SELECT o.PurchaseOrderID, o.OrderNumber, o.OrderDate, o.ExpectedDate, o.SupplierID, s.SupplierName,
       o.WarehouseID, w.WarehouseName, p.ProductCode, p.ProductName, l.Quantity, l.ReceivedQty, l.RemainingQty,
       l.RemainingQty * l.UnitCost AS RemainingValue,
       IIf(o.Status = 'PARTIAL', 'مستلم جزئيًا', 'معتمد') AS StatusName,
       IIf(o.ExpectedDate Is Null, 0, IIf(Date() > o.ExpectedDate, DateDiff('d', o.ExpectedDate, Date()), 0)) AS DaysLate
FROM (((qryPurchaseOrderLineStatus AS l INNER JOIN PurchaseOrders AS o ON l.PurchaseOrderID = o.PurchaseOrderID)
       INNER JOIN [@Suppliers] AS s ON o.SupplierID = s.SupplierID)
      INNER JOIN [@Warehouses] AS w ON o.WarehouseID = w.WarehouseID)
     INNER JOIN Products AS p ON l.ProductID = p.ProductID
WHERE o.Status In ('APPROVED', 'PARTIAL') AND l.RemainingQty > 0
ORDER BY o.OrderDate, o.OrderNumber
```

## QuotationListQuery

عروض الأسعار للعملاء: قيمتها وصلاحيتها وحالتها وما تحوّلت إليه (docs/75)

```sql
SELECT q.QuotationID, q.QuotationNumber, q.QuoteDate, q.ValidUntil, q.CustomerID, c.CustomerName, q.Status,
       q.TotalAmount,
       IIf(q.Status = 'DRAFT', 'مسودة', IIf(q.Status = 'ISSUED', IIf(q.ValidUntil < Date(), 'منتهي', 'صادر'),
           IIf(q.Status = 'ORDERED', 'تحوّل إلى طلبية', IIf(q.Status = 'INVOICED', 'تحوّل إلى فاتورة',
           'رفضه العميل')))) AS StatusName,
       IIf(q.Status = 'ORDERED', o.OrderNumber, IIf(q.Status = 'INVOICED', i.InvoiceNumber, '')) AS ConvertedNumber,
       IIf(q.Status = 'ORDERED' Or q.Status = 'INVOICED', 1, 0) AS IsConverted
FROM ((Quotations AS q INNER JOIN [@Customers] AS c ON q.CustomerID = c.CustomerID)
      LEFT JOIN SalesOrders AS o ON q.SalesOrderID = o.SalesOrderID)
     LEFT JOIN SalesInvoices AS i ON q.SalesInvoiceID = i.SalesInvoiceID
ORDER BY q.QuoteDate, q.QuotationNumber
```

## qryQuotationPrint

بيانات طباعة عرض السعر (سطر لكل صنف، docs/75)

```sql
SELECT q.QuotationID, q.QuotationNumber, q.QuoteDate, q.ValidUntil, q.Status, q.SubTotal, q.Tax AS DocTax,
       q.TotalAmount, q.Terms, q.Notes, c.CustomerName, c.VATNumber AS CustomerVAT, c.Mobile AS CustomerMobile,
       e.EmployeeName, l.QuotationLineID, p.ProductCode, p.ProductName, u.UnitName, l.Quantity, l.UnitPrice,
       l.NetAmount, l.Tax AS LineTax, l.LineTotal
FROM ((((Quotations AS q INNER JOIN QuotationLines AS l ON q.QuotationID = l.QuotationID)
        INNER JOIN Products AS p ON l.ProductID = p.ProductID)
       INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)
      INNER JOIN [@Customers] AS c ON q.CustomerID = c.CustomerID)
     INNER JOIN Employees AS e ON q.EmployeeID = e.EmployeeID
```

## qryRepDayStock

حركة مخزن سيارة المندوب في يومه بالتكلفة: المحمَّل والمفرَّغ والمباع والمرتجع وفرق الجرد (docs/63)

```sql
SELECT d.RepDayID,
       Sum(IIf(t.ReferenceType = 'TRANSFER' AND t.Quantity > 0, t.Quantity * t.UnitCost, 0)) AS LoadedVal,
       Sum(IIf(t.ReferenceType = 'TRANSFER' AND t.Quantity < 0, -t.Quantity * t.UnitCost, 0)) AS UnloadedVal,
       Sum(IIf(t.ReferenceType = 'SALE', -t.Quantity * t.UnitCost, 0)) AS SoldVal,
       Sum(IIf(t.ReferenceType = 'SALES_RETURN', t.Quantity * t.UnitCost, 0)) AS ReturnedVal,
       Sum(IIf(t.ReferenceType = 'STOCK_COUNT', t.Quantity * t.UnitCost, 0)) AS CountDiffVal
FROM RepDays AS d, InventoryTransactions AS t
WHERE t.WarehouseID = d.WarehouseID AND t.TransactionDate >= d.OpenedAt AND (d.SettledAt Is Null OR t.TransactionDate <= d.SettledAt)
GROUP BY d.RepDayID
```

## qryRepDaySales

فواتير البيع من سيارة المندوب في يومه: العدد والقيمة وما قُبض نقدًا في صندوق العهدة

```sql
SELECT d.RepDayID, Count(s.SalesInvoiceID) AS InvCount, Sum(s.TotalAmount) AS SalesAmt,
       Sum(IIf(s.CashBoxID = d.CashBoxID, s.PaidAmount, 0)) AS CashSalesAmt
FROM RepDays AS d, SalesInvoices AS s
WHERE s.WarehouseID = d.WarehouseID AND s.InvoiceDate >= d.OpenedAt AND (d.SettledAt Is Null OR s.InvoiceDate <= d.SettledAt)
GROUP BY d.RepDayID
```

## qryRepDayReturns

مرتجعات المبيعات إلى سيارة المندوب في يومه، وما رُدّ نقدًا من صندوق العهدة

```sql
SELECT d.RepDayID, Sum(r.TotalAmount) AS ReturnsAmt,
       Sum(IIf(r.CashBoxID = d.CashBoxID, r.RefundedAmount, 0)) AS RefundsAmt
FROM RepDays AS d, SalesReturns AS r
WHERE r.WarehouseID = d.WarehouseID AND r.ReturnDate >= d.OpenedAt AND (d.SettledAt Is Null OR r.ReturnDate <= d.SettledAt)
GROUP BY d.RepDayID
```

## qryRepDayCollections

سندات القبض من العملاء في صندوق عهدة المندوب في يومه

```sql
SELECT d.RepDayID, Count(p.PaymentID) AS PayCount, Sum(p.Amount) AS CollectedAmt
FROM RepDays AS d, CustomerPayments AS p
WHERE p.CashBoxID = d.CashBoxID AND p.PaymentDate >= d.OpenedAt AND (d.SettledAt Is Null OR p.PaymentDate <= d.SettledAt)
GROUP BY d.RepDayID
```

## RepDaySummaryQuery

تسوية يوم المندوب: البضاعة (المحمَّل والمباع والمرتجع والمفرَّغ وفرق الجرد) والنقدية (المبيعات والتحصيل والمتوقع والفعلي والفرق)

```sql
SELECT d.RepDayID, d.DayNumber, d.DayDate, d.SalesRepID, r.RepName, d.WarehouseID, w.WarehouseName, d.CashBoxID,
       b.BoxName, d.Status, IIf(d.Status = 'OPEN', 'مفتوح', 'تمت تسويته') AS StatusName,
       Nz(k.LoadedVal, 0) AS LoadedValue, Nz(k.SoldVal, 0) AS SoldCost, Nz(k.ReturnedVal, 0) AS ReturnedCost,
       Nz(k.UnloadedVal, 0) AS UnloadedValue, Nz(k.CountDiffVal, 0) AS CountDiffValue,
       Nz(s.InvCount, 0) AS InvoiceCount, Nz(s.SalesAmt, 0) AS SalesTotal, Nz(s.CashSalesAmt, 0) AS CashSales,
       Nz(t.ReturnsAmt, 0) AS ReturnsTotal, Nz(t.RefundsAmt, 0) AS CashRefunds,
       Nz(p.CollectedAmt, 0) AS Collections, c.ExpectedBalance AS CashExpected, c.CountedAmount AS CashCounted,
       c.Difference AS CashDifference, c.TransferAmount AS CashHandedOver, d.ClosingID, d.GoodsShortage
FROM (((((((RepDays AS d INNER JOIN [@SalesReps] AS r ON d.SalesRepID = r.SalesRepID)
            INNER JOIN [@Warehouses] AS w ON d.WarehouseID = w.WarehouseID)
           INNER JOIN [@CashBoxes] AS b ON d.CashBoxID = b.CashBoxID)
          LEFT JOIN qryRepDayStock AS k ON d.RepDayID = k.RepDayID)
         LEFT JOIN qryRepDaySales AS s ON d.RepDayID = s.RepDayID)
        LEFT JOIN qryRepDayReturns AS t ON d.RepDayID = t.RepDayID)
       LEFT JOIN qryRepDayCollections AS p ON d.RepDayID = p.RepDayID)
      LEFT JOIN CashClosings AS c ON d.ClosingID = c.ClosingID
ORDER BY d.DayDate, d.DayNumber
```

## RepVisitListQuery

زيارات المندوبين: المخططة من خط السير وخارجه ونتيجة كل زيارة (docs/64)

```sql
SELECT v.RepVisitID, v.VisitDate, v.SalesRepID, r.RepName, v.CustomerID, c.CustomerName, v.StopOrder, v.IsPlanned,
       IIf(v.IsPlanned, 'من خط السير', 'خارج الخط') AS PlanName, v.Result,
       IIf(v.Result = 'PENDING', 'لم تتم', IIf(v.Result = 'ORDER', 'طلبية', IIf(v.Result = 'SALE', 'بيع',
       IIf(v.Result = 'PAYMENT', 'تحصيل', IIf(v.Result = 'NO_SALE', 'بلا نتيجة', 'المحل مغلق'))))) AS ResultName,
       v.VisitedAt, v.Notes
FROM (RepVisits AS v INNER JOIN [@SalesReps] AS r ON v.SalesRepID = r.SalesRepID)
     INNER JOIN [@Customers] AS c ON v.CustomerID = c.CustomerID
```

## RouteExecutionQuery

تنفيذ خط السير لكل مندوب ويوم: المخطط والمنفذ والفائت ونتائج الزيارات (docs/64)

```sql
SELECT v.VisitDate, v.SalesRepID, r.RepName, Count(*) AS VisitCount,
       Sum(IIf(v.IsPlanned, 1, 0)) AS PlannedCount,
       Sum(IIf(v.Result <> 'PENDING', 1, 0)) AS DoneCount,
       Sum(IIf(v.Result = 'PENDING', 1, 0)) AS MissedCount,
       Sum(IIf(v.Result = 'ORDER', 1, 0)) AS OrderCount,
       Sum(IIf(v.Result = 'SALE', 1, 0)) AS SaleCount,
       Sum(IIf(v.Result = 'PAYMENT', 1, 0)) AS PaymentCount,
       Sum(IIf(v.Result = 'NO_SALE', 1, 0)) AS NoSaleCount,
       Sum(IIf(v.Result = 'CLOSED', 1, 0)) AS ClosedCount,
       Sum(IIf(v.Result <> 'PENDING', 1.0, 0)) / Count(*) AS DoneRate
FROM RepVisits AS v INNER JOIN [@SalesReps] AS r ON v.SalesRepID = r.SalesRepID
GROUP BY v.VisitDate, v.SalesRepID, r.RepName
```

## PriceListQuery

أسعار قوائم الأسعار: سعر كل صنف في كل قائمة لكل وحدة، وسعر البيع المعتاد، والسريان (docs/73)

```sql
SELECT i.PriceListItemID, l.PriceListID, l.ListName, p.ProductCode, p.ProductName,
       IIf(i.UnitID Is Null, u.UnitName, v.UnitName) AS PriceUnit, i.UnitPrice,
       IIf(i.UnitID Is Null, p.SellingPrice,
           IIf(CCur(Nz(pu.SellingPrice, 0)) > 0, pu.SellingPrice, p.SellingPrice * CCur(Nz(pu.UnitFactor, 1)))) AS UsualPrice,
       i.ValidFrom, i.ValidTo,
       IIf(i.ValidTo < Date(), 'انتهى سريانه', IIf(i.ValidFrom > Date(), 'لم يبدأ بعد', 'ساري')) AS StatusName
FROM ((((PriceListItems AS i INNER JOIN [@PriceLists] AS l ON i.PriceListID = l.PriceListID)
      INNER JOIN Products AS p ON i.ProductID = p.ProductID)
      INNER JOIN [@Units] AS u ON p.UnitID = u.UnitID)
      LEFT JOIN [@Units] AS v ON i.UnitID = v.UnitID)
     LEFT JOIN ProductUnits AS pu ON (i.ProductID = pu.ProductID AND i.UnitID = pu.UnitID)
WHERE l.IsActive <> 0
```

## RepVanStockQuery

رصيد سيارة كل مندوب: الكمية والقيمة بمتوسط التكلفة (docs/64)

```sql
SELECT q.WarehouseID, w.SalesRepID, r.RepName, w.WarehouseName, p.ProductID, p.ProductCode, p.ProductName,
       q.StockQty, p.AverageCost, q.StockQty * p.AverageCost AS StockCostValue
FROM ((qryWarehouseStock AS q INNER JOIN [@Warehouses] AS w ON q.WarehouseID = w.WarehouseID)
      INNER JOIN [@SalesReps] AS r ON w.SalesRepID = r.SalesRepID)
     INNER JOIN Products AS p ON q.ProductID = p.ProductID
WHERE w.WarehouseType = 'VAN' AND q.StockQty <> 0
```

## qryJournalStockTransfer

أسطر قيود التحويل بين المخازن واستلامها

```sql
SELECT 'STOCK_TRANSFER' AS SourceType, t.StockTransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, 'تحويل بين المخازن' AS Party, 1 AS LineOrder, IIf(t.InTransit, 1410, IIf(t.ToWarehouseID = 1, 1400, 140000 + t.ToWarehouseID)) AS AccountCode, v.TransferValue AS Debit, CCur(0) AS Credit, t.Notes AS LineText, 0 AS CostCenter
FROM StockTransfers AS t INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID
WHERE t.Status <> 'DRAFT' AND v.TransferValue <> 0
UNION ALL
SELECT 'STOCK_TRANSFER' AS SourceType, t.StockTransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, 'تحويل بين المخازن' AS Party, 2 AS LineOrder, IIf(t.FromWarehouseID = 1, 1400, 140000 + t.FromWarehouseID) AS AccountCode, CCur(0) AS Debit, v.TransferValue AS Credit, t.Notes AS LineText, 0 AS CostCenter
FROM StockTransfers AS t INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID
WHERE t.Status <> 'DRAFT' AND v.TransferValue <> 0
UNION ALL
SELECT 'STOCK_RECEIVE' AS SourceType, t.StockTransferID AS SourceID, t.TransferNumber AS SourceNumber, t.ReceivedAt AS SourceDate, 'استلام تحويل مخزني' AS Party, 1 AS LineOrder, IIf(t.ToWarehouseID = 1, 1400, 140000 + t.ToWarehouseID) AS AccountCode, v.TransferValue AS Debit, CCur(0) AS Credit, t.Notes AS LineText, 0 AS CostCenter
FROM StockTransfers AS t INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID
WHERE t.Status = 'RECEIVED' AND t.InTransit <> 0 AND v.TransferValue <> 0
UNION ALL
SELECT 'STOCK_RECEIVE' AS SourceType, t.StockTransferID AS SourceID, t.TransferNumber AS SourceNumber, t.ReceivedAt AS SourceDate, 'استلام تحويل مخزني' AS Party, 2 AS LineOrder, 1410 AS AccountCode, CCur(0) AS Debit, v.TransferValue AS Credit, 'بضاعة بالطريق' AS LineText, 0 AS CostCenter
FROM StockTransfers AS t INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID
WHERE t.Status = 'RECEIVED' AND t.InTransit <> 0 AND v.TransferValue <> 0
```

## qryJournalStockNote

أسطر قيود أذونات التسليم والاستلام (1430 و2150)

```sql
SELECT 'DELIVERY_NOTE' AS SourceType, n.StockNoteID AS SourceID, n.NoteNumber AS SourceNumber, n.NoteDate AS SourceDate, c.CustomerName AS Party, 1 AS LineOrder, 1430 AS AccountCode, v.NoteValue AS Debit, CCur(0) AS Credit, c.CustomerName AS LineText, 0 AS CostCenter
FROM (StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID) INNER JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID
WHERE n.Status <> 'DRAFT' AND n.NoteType = 'DELIVERY' AND v.NoteValue <> 0
UNION ALL
SELECT 'DELIVERY_NOTE' AS SourceType, n.StockNoteID AS SourceID, n.NoteNumber AS SourceNumber, n.NoteDate AS SourceDate, c.CustomerName AS Party, 2 AS LineOrder, IIf(n.WarehouseID = 1, 1400, 140000 + n.WarehouseID) AS AccountCode, CCur(0) AS Debit, v.NoteValue AS Credit, 'المخزون' AS LineText, 0 AS CostCenter
FROM (StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID) INNER JOIN [@Customers] AS c ON n.CustomerID = c.CustomerID
WHERE n.Status <> 'DRAFT' AND n.NoteType = 'DELIVERY' AND v.NoteValue <> 0
UNION ALL
SELECT 'RECEIPT_NOTE' AS SourceType, n.StockNoteID AS SourceID, n.NoteNumber AS SourceNumber, n.NoteDate AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, IIf(n.WarehouseID = 1, 1400, 140000 + n.WarehouseID) AS AccountCode, v.NoteValue AS Debit, CCur(0) AS Credit, 'المخزون' AS LineText, 0 AS CostCenter
FROM (StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID) INNER JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID
WHERE n.Status <> 'DRAFT' AND n.NoteType = 'RECEIPT' AND v.NoteValue <> 0
UNION ALL
SELECT 'RECEIPT_NOTE' AS SourceType, n.StockNoteID AS SourceID, n.NoteNumber AS SourceNumber, n.NoteDate AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, 2150 AS AccountCode, CCur(0) AS Debit, v.NoteValue AS Credit, s.SupplierName AS LineText, 0 AS CostCenter
FROM (StockNotes AS n INNER JOIN qryStockNoteValue AS v ON n.StockNoteID = v.StockNoteID) INNER JOIN [@Suppliers] AS s ON n.SupplierID = s.SupplierID
WHERE n.Status <> 'DRAFT' AND n.NoteType = 'RECEIPT' AND v.NoteValue <> 0
```

## TransfersInTransitQuery

التحويلات بين المخازن المرسلة ولم تُستلم بعد، بقيمتها وعدد أيامها بالطريق

```sql
SELECT t.StockTransferID, t.TransferNumber, t.TransferDate, t.FromWarehouseID, f.WarehouseName AS FromName,
       t.ToWarehouseID, d.WarehouseName AS ToName, v.TransferValue,
       DateDiff('d', t.TransferDate, Date()) AS DaysInTransit, t.Notes
FROM ((StockTransfers AS t INNER JOIN [@Warehouses] AS f ON t.FromWarehouseID = f.WarehouseID)
      INNER JOIN [@Warehouses] AS d ON t.ToWarehouseID = d.WarehouseID)
     INNER JOIN qryStockTransferValue AS v ON t.StockTransferID = v.StockTransferID
WHERE t.Status = 'SENT'
ORDER BY t.TransferDate
```

## qryStockPartyAccounts

حساب كل جهة صرف واستلام: حسابها، وإلا حساب نوعها

```sql
SELECT p.StockPartyID, p.PartyName, p.CostCenterID,
       IIf(p.AccountCode Is Null, IIf(p.PartyType = 'PRODUCTION', 1420, IIf(p.PartyType = 'WASTE', 5250,
       IIf(p.PartyType = 'DEPARTMENT', 5640, 5900))), p.AccountCode) AS PartyAccount
FROM [@StockParties] AS p
```

## qryStockDocumentValue

قيمة كل سند صرف أو استلام مخزني

```sql
SELECT StockDocumentID, Sum(CCur(Quantity * UnitCost)) AS DocValue
FROM StockDocumentLines
GROUP BY StockDocumentID
```

## qryJournalStockDocument

أسطر قيود سندات الصرف والاستلام المخزني

```sql
SELECT 'STOCK_ISSUE' AS SourceType, d.StockDocumentID AS SourceID, d.DocNumber AS SourceNumber, d.DocDate AS SourceDate, p.PartyName AS Party, 1 AS LineOrder, p.PartyAccount AS AccountCode, v.DocValue AS Debit, CCur(0) AS Credit, d.Notes AS LineText, IIf(p.CostCenterID Is Null, 0, p.CostCenterID) AS CostCenter
FROM (StockDocuments AS d INNER JOIN qryStockDocumentValue AS v ON d.StockDocumentID = v.StockDocumentID) INNER JOIN qryStockPartyAccounts AS p ON d.StockPartyID = p.StockPartyID
WHERE d.Status = 'POSTED' AND d.DocType = 'ISSUE' AND v.DocValue <> 0
UNION ALL
SELECT 'STOCK_ISSUE' AS SourceType, d.StockDocumentID AS SourceID, d.DocNumber AS SourceNumber, d.DocDate AS SourceDate, p.PartyName AS Party, 2 AS LineOrder, IIf(d.WarehouseID = 1, 1400, 140000 + d.WarehouseID) AS AccountCode, CCur(0) AS Debit, v.DocValue AS Credit, 'المخزون' AS LineText, IIf(p.CostCenterID Is Null, 0, p.CostCenterID) AS CostCenter
FROM (StockDocuments AS d INNER JOIN qryStockDocumentValue AS v ON d.StockDocumentID = v.StockDocumentID) INNER JOIN qryStockPartyAccounts AS p ON d.StockPartyID = p.StockPartyID
WHERE d.Status = 'POSTED' AND d.DocType = 'ISSUE' AND v.DocValue <> 0
UNION ALL
SELECT 'STOCK_RECEIPT' AS SourceType, d.StockDocumentID AS SourceID, d.DocNumber AS SourceNumber, d.DocDate AS SourceDate, p.PartyName AS Party, 1 AS LineOrder, IIf(d.WarehouseID = 1, 1400, 140000 + d.WarehouseID) AS AccountCode, v.DocValue AS Debit, CCur(0) AS Credit, 'المخزون' AS LineText, IIf(p.CostCenterID Is Null, 0, p.CostCenterID) AS CostCenter
FROM (StockDocuments AS d INNER JOIN qryStockDocumentValue AS v ON d.StockDocumentID = v.StockDocumentID) INNER JOIN qryStockPartyAccounts AS p ON d.StockPartyID = p.StockPartyID
WHERE d.Status = 'POSTED' AND d.DocType = 'RECEIPT' AND v.DocValue <> 0
UNION ALL
SELECT 'STOCK_RECEIPT' AS SourceType, d.StockDocumentID AS SourceID, d.DocNumber AS SourceNumber, d.DocDate AS SourceDate, p.PartyName AS Party, 2 AS LineOrder, p.PartyAccount AS AccountCode, CCur(0) AS Debit, v.DocValue AS Credit, d.Notes AS LineText, IIf(p.CostCenterID Is Null, 0, p.CostCenterID) AS CostCenter
FROM (StockDocuments AS d INNER JOIN qryStockDocumentValue AS v ON d.StockDocumentID = v.StockDocumentID) INNER JOIN qryStockPartyAccounts AS p ON d.StockPartyID = p.StockPartyID
WHERE d.Status = 'POSTED' AND d.DocType = 'RECEIPT' AND v.DocValue <> 0
```

## qryJournalSale

أسطر قيود فواتير البيع

```sql
SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 1 AS LineOrder, IIf(h.CashBoxID Is Null, IIf(h.PaymentMethodID Is Null Or h.PaymentMethodID = 1, 1190, IIf(h.BankID Is Null, 1200, 120000 + h.BankID)), 110000 + h.CashBoxID) AS AccountCode, h.PaidAmount AS Debit, CCur(0) AS Credit, c.CustomerName AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter
FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
WHERE h.PaidAmount <> 0
UNION ALL
SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 2 AS LineOrder, 1300 AS AccountCode, h.RemainingAmount AS Debit, CCur(0) AS Credit, c.CustomerName AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter
FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
WHERE h.RemainingAmount <> 0
UNION ALL
SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 3 AS LineOrder, 4100 AS AccountCode, CCur(0) AS Debit, h.TaxableAmount AS Credit, 'المبيعات' AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter
FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
WHERE h.TaxableAmount <> 0
UNION ALL
SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 4 AS LineOrder, 2200 AS AccountCode, CCur(0) AS Debit, h.Tax AS Credit, 'ضريبة المخرجات' AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter
FROM SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID
WHERE h.Tax <> 0
UNION ALL
SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 5 AS LineOrder, 5100 AS AccountCode, k.SaleCost AS Debit, CCur(0) AS Credit, 'تكلفة البضاعة المباعة' AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter
FROM ((SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID) INNER JOIN qrySaleCost AS k ON h.SalesInvoiceID = k.SalesInvoiceID) LEFT JOIN qryInvoicedNotes AS nv ON h.SalesInvoiceID = nv.SalesInvoiceID
WHERE k.SaleCost <> 0
UNION ALL
SELECT 'SALE' AS SourceType, h.SalesInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, c.CustomerName AS Party, 6 AS LineOrder, IIf(nv.StockNoteID Is Null, IIf(h.WarehouseID = 1, 1400, 140000 + h.WarehouseID), 1430) AS AccountCode, CCur(0) AS Debit, k.SaleCost AS Credit, 'المخزون' AS LineText, IIf(h.CostCenterID Is Null, 0, h.CostCenterID) AS CostCenter
FROM ((SalesInvoices AS h INNER JOIN [@Customers] AS c ON h.CustomerID = c.CustomerID) INNER JOIN qrySaleCost AS k ON h.SalesInvoiceID = k.SalesInvoiceID) LEFT JOIN qryInvoicedNotes AS nv ON h.SalesInvoiceID = nv.SalesInvoiceID
WHERE k.SaleCost <> 0
```

## qryJournalSalesReturn

أسطر قيود مرتجعات البيع

```sql
SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 1 AS LineOrder, 4110 AS AccountCode, r.TaxableAmount AS Debit, CCur(0) AS Credit, 'مردودات المبيعات' AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter
FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID
WHERE r.TaxableAmount <> 0
UNION ALL
SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 2 AS LineOrder, 2200 AS AccountCode, r.Tax AS Debit, CCur(0) AS Credit, 'ضريبة المخرجات' AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter
FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID
WHERE r.Tax <> 0
UNION ALL
SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 3 AS LineOrder, IIf(r.CashBoxID Is Null, IIf(r.PaymentMethodID Is Null Or r.PaymentMethodID = 1, 1190, IIf(r.BankID Is Null, 1200, 120000 + r.BankID)), 110000 + r.CashBoxID) AS AccountCode, CCur(0) AS Debit, r.RefundedAmount AS Credit, c.CustomerName AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter
FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID
WHERE r.RefundedAmount <> 0
UNION ALL
SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 4 AS LineOrder, 1300 AS AccountCode, CCur(0) AS Debit, r.TotalAmount - r.RefundedAmount AS Credit, c.CustomerName AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter
FROM SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID
WHERE r.TotalAmount - r.RefundedAmount <> 0
UNION ALL
SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 5 AS LineOrder, IIf(r.WarehouseID = 1, 1400, 140000 + r.WarehouseID) AS AccountCode, k.ReturnCost AS Debit, CCur(0) AS Credit, 'المخزون' AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter
FROM (SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID) INNER JOIN qryReturnCost AS k ON r.SalesReturnID = k.SalesReturnID
WHERE k.ReturnCost <> 0
UNION ALL
SELECT 'SALES_RETURN' AS SourceType, r.SalesReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, c.CustomerName AS Party, 6 AS LineOrder, 5100 AS AccountCode, CCur(0) AS Debit, k.ReturnCost AS Credit, 'تكلفة البضاعة المباعة' AS LineText, IIf(r.CostCenterID Is Null, 0, r.CostCenterID) AS CostCenter
FROM (SalesReturns AS r INNER JOIN [@Customers] AS c ON r.CustomerID = c.CustomerID) INNER JOIN qryReturnCost AS k ON r.SalesReturnID = k.SalesReturnID
WHERE k.ReturnCost <> 0
```

## qryJournalPurchase

أسطر قيود فواتير الشراء

```sql
SELECT 'PURCHASE' AS SourceType, h.PurchaseInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, IIf(h.WarehouseID = 1, 1400, 140000 + h.WarehouseID) AS AccountCode, h.TaxableAmount - CCur(Nz(nv.NoteValue, 0)) AS Debit, CCur(0) AS Credit, 'المخزون' AS LineText, 0 AS CostCenter
FROM (PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID) LEFT JOIN qryInvoicedNotes AS nv ON h.PurchaseInvoiceID = nv.PurchaseInvoiceID
WHERE h.TaxableAmount - CCur(Nz(nv.NoteValue, 0)) <> 0
UNION ALL
SELECT 'PURCHASE' AS SourceType, h.PurchaseInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, s.SupplierName AS Party, 5 AS LineOrder, 2150 AS AccountCode, nv.NoteValue AS Debit, CCur(0) AS Credit, 'بضاعة مستلمة لم تُفوتر' AS LineText, 0 AS CostCenter
FROM (PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID) LEFT JOIN qryInvoicedNotes AS nv ON h.PurchaseInvoiceID = nv.PurchaseInvoiceID
WHERE nv.NoteValue Is Not Null AND nv.NoteValue <> 0
UNION ALL
SELECT 'PURCHASE' AS SourceType, h.PurchaseInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, 1500 AS AccountCode, h.Tax AS Debit, CCur(0) AS Credit, 'ضريبة المدخلات' AS LineText, 0 AS CostCenter
FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE h.Tax <> 0
UNION ALL
SELECT 'PURCHASE' AS SourceType, h.PurchaseInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, s.SupplierName AS Party, 3 AS LineOrder, IIf(h.CashBoxID Is Null, IIf(h.PaymentMethodID Is Null Or h.PaymentMethodID = 1, 1190, IIf(h.BankID Is Null, 1200, 120000 + h.BankID)), 110000 + h.CashBoxID) AS AccountCode, CCur(0) AS Debit, h.PaidAmount AS Credit, s.SupplierName AS LineText, 0 AS CostCenter
FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE h.PaidAmount <> 0
UNION ALL
SELECT 'PURCHASE' AS SourceType, h.PurchaseInvoiceID AS SourceID, h.InvoiceNumber AS SourceNumber, h.InvoiceDate AS SourceDate, s.SupplierName AS Party, 4 AS LineOrder, 2100 AS AccountCode, CCur(0) AS Debit, h.RemainingAmount AS Credit, s.SupplierName AS LineText, 0 AS CostCenter
FROM PurchaseInvoices AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE h.RemainingAmount <> 0
```

## qryJournalPurchaseReturn

أسطر قيود مرتجعات الشراء

```sql
SELECT 'PURCHASE_RETURN' AS SourceType, r.PurchaseReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, IIf(r.CashBoxID Is Null, IIf(r.PaymentMethodID Is Null Or r.PaymentMethodID = 1, 1190, IIf(r.BankID Is Null, 1200, 120000 + r.BankID)), 110000 + r.CashBoxID) AS AccountCode, r.RefundedAmount AS Debit, CCur(0) AS Credit, s.SupplierName AS LineText, 0 AS CostCenter
FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID
WHERE r.RefundedAmount <> 0
UNION ALL
SELECT 'PURCHASE_RETURN' AS SourceType, r.PurchaseReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, 2100 AS AccountCode, r.TotalAmount - r.RefundedAmount AS Debit, CCur(0) AS Credit, s.SupplierName AS LineText, 0 AS CostCenter
FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID
WHERE r.TotalAmount - r.RefundedAmount <> 0
UNION ALL
SELECT 'PURCHASE_RETURN' AS SourceType, r.PurchaseReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, s.SupplierName AS Party, 3 AS LineOrder, IIf(r.WarehouseID = 1, 1400, 140000 + r.WarehouseID) AS AccountCode, CCur(0) AS Debit, r.TaxableAmount AS Credit, 'المخزون' AS LineText, 0 AS CostCenter
FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID
WHERE r.TaxableAmount <> 0
UNION ALL
SELECT 'PURCHASE_RETURN' AS SourceType, r.PurchaseReturnID AS SourceID, r.ReturnNumber AS SourceNumber, r.ReturnDate AS SourceDate, s.SupplierName AS Party, 4 AS LineOrder, 1500 AS AccountCode, CCur(0) AS Debit, r.Tax AS Credit, 'ضريبة المدخلات' AS LineText, 0 AS CostCenter
FROM PurchaseReturns AS r INNER JOIN [@Suppliers] AS s ON r.SupplierID = s.SupplierID
WHERE r.Tax <> 0
```

## qryJournalPayments

أسطر قيود سندات القبض من العملاء والصرف للموردين

```sql
SELECT 'CUSTOMER_PAYMENT' AS SourceType, p.PaymentID AS SourceID, p.PaymentNumber AS SourceNumber, p.PaymentDate AS SourceDate, c.CustomerName AS Party, 1 AS LineOrder, IIf(p.CashBoxID Is Null, IIf(p.PaymentMethodID Is Null Or p.PaymentMethodID = 1, 1190, IIf(p.BankID Is Null, 1200, 120000 + p.BankID)), 110000 + p.CashBoxID) AS AccountCode, p.Amount AS Debit, CCur(0) AS Credit, c.CustomerName AS LineText, 0 AS CostCenter
FROM CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID
WHERE p.Amount <> 0
UNION ALL
SELECT 'CUSTOMER_PAYMENT' AS SourceType, p.PaymentID AS SourceID, p.PaymentNumber AS SourceNumber, p.PaymentDate AS SourceDate, c.CustomerName AS Party, 2 AS LineOrder, 1300 AS AccountCode, CCur(0) AS Debit, p.Amount AS Credit, c.CustomerName AS LineText, 0 AS CostCenter
FROM CustomerPayments AS p INNER JOIN [@Customers] AS c ON p.CustomerID = c.CustomerID
WHERE p.Amount <> 0
UNION ALL
SELECT 'SUPPLIER_PAYMENT' AS SourceType, p.PaymentID AS SourceID, p.PaymentNumber AS SourceNumber, p.PaymentDate AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, 2100 AS AccountCode, p.Amount AS Debit, CCur(0) AS Credit, s.SupplierName AS LineText, 0 AS CostCenter
FROM SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID
WHERE p.Amount <> 0
UNION ALL
SELECT 'SUPPLIER_PAYMENT' AS SourceType, p.PaymentID AS SourceID, p.PaymentNumber AS SourceNumber, p.PaymentDate AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, IIf(p.CashBoxID Is Null, IIf(p.PaymentMethodID Is Null Or p.PaymentMethodID = 1, 1190, IIf(p.BankID Is Null, 1200, 120000 + p.BankID)), 110000 + p.CashBoxID) AS AccountCode, CCur(0) AS Debit, p.Amount AS Credit, s.SupplierName AS LineText, 0 AS CostCenter
FROM SupplierPayments AS p INNER JOIN [@Suppliers] AS s ON p.SupplierID = s.SupplierID
WHERE p.Amount <> 0
```

## qryJournalExpense

أسطر قيود المصروفات (عدا المسجلة بسند نقدية)

```sql
SELECT 'EXPENSE' AS SourceType, e.ExpenseID AS SourceID, e.ExpenseNumber AS SourceNumber, e.ExpenseDate AS SourceDate, t.ExpenseTypeName AS Party, 1 AS LineOrder, 530000 + e.ExpenseTypeID AS AccountCode, e.Amount AS Debit, CCur(0) AS Credit, t.ExpenseTypeName AS LineText, IIf(e.CostCenterID Is Null, 0, e.CostCenterID) AS CostCenter
FROM (Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID) LEFT JOIN CashVouchers AS v ON e.ExpenseID = v.ExpenseID
WHERE v.CashVoucherID Is Null AND e.Amount <> 0
UNION ALL
SELECT 'EXPENSE' AS SourceType, e.ExpenseID AS SourceID, e.ExpenseNumber AS SourceNumber, e.ExpenseDate AS SourceDate, t.ExpenseTypeName AS Party, 2 AS LineOrder, 1500 AS AccountCode, e.Tax AS Debit, CCur(0) AS Credit, 'ضريبة المدخلات' AS LineText, IIf(e.CostCenterID Is Null, 0, e.CostCenterID) AS CostCenter
FROM (Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID) LEFT JOIN CashVouchers AS v ON e.ExpenseID = v.ExpenseID
WHERE v.CashVoucherID Is Null AND e.Tax <> 0
UNION ALL
SELECT 'EXPENSE' AS SourceType, e.ExpenseID AS SourceID, e.ExpenseNumber AS SourceNumber, e.ExpenseDate AS SourceDate, t.ExpenseTypeName AS Party, 3 AS LineOrder, IIf(e.CashBoxID Is Null, IIf(e.PaymentMethodID Is Null Or e.PaymentMethodID = 1, 1190, IIf(e.BankID Is Null, 1200, 120000 + e.BankID)), 110000 + e.CashBoxID) AS AccountCode, CCur(0) AS Debit, e.TotalAmount AS Credit, e.Description AS LineText, IIf(e.CostCenterID Is Null, 0, e.CostCenterID) AS CostCenter
FROM (Expenses AS e INNER JOIN [@ExpenseTypes] AS t ON e.ExpenseTypeID = t.ExpenseTypeID) LEFT JOIN CashVouchers AS v ON e.ExpenseID = v.ExpenseID
WHERE v.CashVoucherID Is Null AND e.TotalAmount <> 0
```

## qryJournalCashVoucher

أسطر قيود سندات النقدية (قبض وصرف وتحويل)

```sql
SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 1 AS LineOrder, 110000 + v.CashBoxID AS AccountCode, v.Amount AS Debit, CCur(0) AS Credit, v.PartyName AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter
FROM CashVouchers AS v
WHERE v.VoucherType = 'IN'
UNION ALL
SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 2 AS LineOrder, IIf(v.Category = 'OWNER', 3100, IIf(v.Category = 'OVERAGE', 4300, IIf(v.Category = 'ADVANCE', 1600, 4200))) AS AccountCode, CCur(0) AS Debit, v.Amount AS Credit, v.Description AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter
FROM CashVouchers AS v
WHERE v.VoucherType = 'IN'
UNION ALL
SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 1 AS LineOrder, IIf(v.Category = 'OWNER', 3100, IIf(v.Category = 'ADVANCE', 1600, IIf(v.Category = 'SHORTAGE', 5400, IIf(v.Category = 'COMMISSION', 2330, IIf(v.Category = 'EXPENSE' AND x.ExpenseTypeID Is Not Null, 530000 + x.ExpenseTypeID, 5900))))) AS AccountCode, v.Amount - CCur(Nz(x.Tax, 0)) AS Debit, CCur(0) AS Credit, v.Description AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter
FROM CashVouchers AS v LEFT JOIN Expenses AS x ON v.ExpenseID = x.ExpenseID
WHERE v.VoucherType = 'OUT'
UNION ALL
SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 2 AS LineOrder, 110000 + v.CashBoxID AS AccountCode, CCur(0) AS Debit, v.Amount AS Credit, v.PartyName AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter
FROM CashVouchers AS v LEFT JOIN Expenses AS x ON v.ExpenseID = x.ExpenseID
WHERE v.VoucherType = 'OUT'
UNION ALL
SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 3 AS LineOrder, 1500 AS AccountCode, x.Tax AS Debit, CCur(0) AS Credit, 'ضريبة المدخلات' AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter
FROM CashVouchers AS v LEFT JOIN Expenses AS x ON v.ExpenseID = x.ExpenseID
WHERE v.VoucherType = 'OUT' AND x.Tax <> 0
UNION ALL
SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 1 AS LineOrder, IIf(v.InTransit, 1195, 110000 + v.ToCashBoxID) AS AccountCode, v.Amount AS Debit, CCur(0) AS Credit, v.Description AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter
FROM CashVouchers AS v
WHERE v.VoucherType = 'TRANSFER'
UNION ALL
SELECT 'CASH_VOUCHER' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.VoucherDate AS SourceDate, IIf(v.PartyName Is Null, v.Description, v.PartyName) AS Party, 2 AS LineOrder, 110000 + v.CashBoxID AS AccountCode, CCur(0) AS Debit, v.Amount AS Credit, v.Description AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter
FROM CashVouchers AS v
WHERE v.VoucherType = 'TRANSFER'
UNION ALL
SELECT 'CASH_RECEIVE' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.ReceivedAt AS SourceDate, v.Description AS Party, 1 AS LineOrder, 110000 + v.ToCashBoxID AS AccountCode, v.Amount AS Debit, CCur(0) AS Credit, v.Description AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter
FROM CashVouchers AS v
WHERE v.VoucherType = 'TRANSFER' AND v.InTransit <> 0 AND v.ReceivedAt Is Not Null
UNION ALL
SELECT 'CASH_RECEIVE' AS SourceType, v.CashVoucherID AS SourceID, v.VoucherNumber AS SourceNumber, v.ReceivedAt AS SourceDate, v.Description AS Party, 2 AS LineOrder, 1195 AS AccountCode, CCur(0) AS Debit, v.Amount AS Credit, 'نقدية بالطريق' AS LineText, IIf(v.CostCenterID Is Null, 0, v.CostCenterID) AS CostCenter
FROM CashVouchers AS v
WHERE v.VoucherType = 'TRANSFER' AND v.InTransit <> 0 AND v.ReceivedAt Is Not Null
```

## qryJournalStock

أسطر قيود حركات المخزون اليدوية وتسويات الجرد

```sql
SELECT 'STOCK_MOVE' AS SourceType, i.TransactionID AS SourceID, i.ReferenceNumber AS SourceNumber, i.TransactionDate AS SourceDate, p.ProductName AS Party, 1 AS LineOrder, IIf(i.WarehouseID = 1, 1400, 140000 + i.WarehouseID) AS AccountCode, IIf(i.Quantity * i.UnitCost > 0, i.Quantity * i.UnitCost, 0) AS Debit, IIf(i.Quantity * i.UnitCost < 0, -i.Quantity * i.UnitCost, 0) AS Credit, i.Notes AS LineText, 0 AS CostCenter
FROM InventoryTransactions AS i INNER JOIN Products AS p ON i.ProductID = p.ProductID
WHERE i.ReferenceType = 'MANUAL' AND i.Quantity * i.UnitCost <> 0
UNION ALL
SELECT 'STOCK_MOVE' AS SourceType, i.TransactionID AS SourceID, i.ReferenceNumber AS SourceNumber, i.TransactionDate AS SourceDate, p.ProductName AS Party, 2 AS LineOrder, IIf(i.TransactionTypeID = 8, 3900, 5200) AS AccountCode, IIf(i.Quantity * i.UnitCost < 0, -i.Quantity * i.UnitCost, 0) AS Debit, IIf(i.Quantity * i.UnitCost > 0, i.Quantity * i.UnitCost, 0) AS Credit, i.Notes AS LineText, 0 AS CostCenter
FROM InventoryTransactions AS i INNER JOIN Products AS p ON i.ProductID = p.ProductID
WHERE i.ReferenceType = 'MANUAL' AND i.Quantity * i.UnitCost <> 0
UNION ALL
SELECT 'STOCK_COUNT' AS SourceType, k.StockCountID AS SourceID, k.CountNumber AS SourceNumber, k.CountDate AS SourceDate, 'تسوية الجرد' AS Party, 1 AS LineOrder, IIf(k.CountWarehouse = 1, 1400, 140000 + k.CountWarehouse) AS AccountCode, IIf(k.CountValue > 0, k.CountValue, 0) AS Debit, IIf(k.CountValue < 0, -k.CountValue, 0) AS Credit, 'المخزون' AS LineText, 0 AS CostCenter
FROM qryStockCountValue AS k
WHERE k.CountValue <> 0
UNION ALL
SELECT 'STOCK_COUNT' AS SourceType, k.StockCountID AS SourceID, k.CountNumber AS SourceNumber, k.CountDate AS SourceDate, 'تسوية الجرد' AS Party, 2 AS LineOrder, 5200 AS AccountCode, IIf(k.CountValue < 0, -k.CountValue, 0) AS Debit, IIf(k.CountValue > 0, k.CountValue, 0) AS Credit, 'فروقات الجرد' AS LineText, 0 AS CostCenter
FROM qryStockCountValue AS k
WHERE k.CountValue <> 0
```

## qryJournalOpening

أسطر قيود الأرصدة الافتتاحية للصناديق والعملاء والموردين والبنوك والحسابات

```sql
SELECT 'BOX_OPENING' AS SourceType, b.CashBoxID AS SourceID, b.BoxName AS SourceNumber, b.OpeningDate AS SourceDate, b.BoxName AS Party, 1 AS LineOrder, 110000 + b.CashBoxID AS AccountCode, b.OpeningBalance AS Debit, CCur(0) AS Credit, b.BoxName AS LineText, 0 AS CostCenter
FROM [@CashBoxes] AS b
WHERE b.OpeningBalance <> 0
UNION ALL
SELECT 'BOX_OPENING' AS SourceType, b.CashBoxID AS SourceID, b.BoxName AS SourceNumber, b.OpeningDate AS SourceDate, b.BoxName AS Party, 2 AS LineOrder, 3900 AS AccountCode, CCur(0) AS Debit, b.OpeningBalance AS Credit, 'رصيد افتتاحي' AS LineText, 0 AS CostCenter
FROM [@CashBoxes] AS b
WHERE b.OpeningBalance <> 0
UNION ALL
SELECT 'CUSTOMER_OPENING' AS SourceType, c.CustomerID AS SourceID, c.CustomerName AS SourceNumber, c.OpeningOn AS SourceDate, c.CustomerName AS Party, 1 AS LineOrder, 1300 AS AccountCode, IIf(c.OpeningBalance > 0, c.OpeningBalance, 0) AS Debit, IIf(c.OpeningBalance < 0, -c.OpeningBalance, 0) AS Credit, c.CustomerName AS LineText, 0 AS CostCenter
FROM qryCustomerOpening AS c
WHERE c.OpeningBalance <> 0
UNION ALL
SELECT 'CUSTOMER_OPENING' AS SourceType, c.CustomerID AS SourceID, c.CustomerName AS SourceNumber, c.OpeningOn AS SourceDate, c.CustomerName AS Party, 2 AS LineOrder, 3900 AS AccountCode, IIf(c.OpeningBalance < 0, -c.OpeningBalance, 0) AS Debit, IIf(c.OpeningBalance > 0, c.OpeningBalance, 0) AS Credit, 'رصيد افتتاحي' AS LineText, 0 AS CostCenter
FROM qryCustomerOpening AS c
WHERE c.OpeningBalance <> 0
UNION ALL
SELECT 'SUPPLIER_OPENING' AS SourceType, s.SupplierID AS SourceID, s.SupplierName AS SourceNumber, s.OpeningOn AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, 2100 AS AccountCode, IIf(s.OpeningBalance < 0, -s.OpeningBalance, 0) AS Debit, IIf(s.OpeningBalance > 0, s.OpeningBalance, 0) AS Credit, s.SupplierName AS LineText, 0 AS CostCenter
FROM qrySupplierOpening AS s
WHERE s.OpeningBalance <> 0
UNION ALL
SELECT 'SUPPLIER_OPENING' AS SourceType, s.SupplierID AS SourceID, s.SupplierName AS SourceNumber, s.OpeningOn AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, 3900 AS AccountCode, IIf(s.OpeningBalance > 0, s.OpeningBalance, 0) AS Debit, IIf(s.OpeningBalance < 0, -s.OpeningBalance, 0) AS Credit, 'رصيد افتتاحي' AS LineText, 0 AS CostCenter
FROM qrySupplierOpening AS s
WHERE s.OpeningBalance <> 0
UNION ALL
SELECT 'ACCOUNT_OPENING' AS SourceType, o.OpeningLineID AS SourceID, o.AccountName AS SourceNumber, o.OpeningOn AS SourceDate, o.AccountName AS Party, 1 AS LineOrder, o.LineAccount AS AccountCode, o.LineDebit AS Debit, o.LineCredit AS Credit, o.AccountName AS LineText, 0 AS CostCenter
FROM qryOpeningAccountLines AS o
WHERE o.LineDebit + o.LineCredit <> 0
UNION ALL
SELECT 'ACCOUNT_OPENING' AS SourceType, o.OpeningLineID AS SourceID, o.AccountName AS SourceNumber, o.OpeningOn AS SourceDate, o.AccountName AS Party, 2 AS LineOrder, 3900 AS AccountCode, o.LineCredit AS Debit, o.LineDebit AS Credit, 'رصيد افتتاحي' AS LineText, 0 AS CostCenter
FROM qryOpeningAccountLines AS o
WHERE o.LineDebit + o.LineCredit <> 0
UNION ALL
SELECT 'BANK_OPENING' AS SourceType, k.BankID AS SourceID, k.BankName AS SourceNumber, k.OpeningDate AS SourceDate, k.BankName AS Party, 1 AS LineOrder, 120000 + k.BankID AS AccountCode, IIf(k.OpeningBalance > 0, k.OpeningBalance, 0) AS Debit, IIf(k.OpeningBalance < 0, -k.OpeningBalance, 0) AS Credit, k.BankName AS LineText, 0 AS CostCenter
FROM [@Banks] AS k
WHERE k.OpeningBalance <> 0
UNION ALL
SELECT 'BANK_OPENING' AS SourceType, k.BankID AS SourceID, k.BankName AS SourceNumber, k.OpeningDate AS SourceDate, k.BankName AS Party, 2 AS LineOrder, 3900 AS AccountCode, IIf(k.OpeningBalance < 0, -k.OpeningBalance, 0) AS Debit, IIf(k.OpeningBalance > 0, k.OpeningBalance, 0) AS Credit, 'رصيد افتتاحي' AS LineText, 0 AS CostCenter
FROM [@Banks] AS k
WHERE k.OpeningBalance <> 0
```

## qryManualEntryLines

أسطر القيود اليدوية مع رأس كل قيد

```sql
SELECT h.ManualEntryID, h.EntryNumber, h.EntryDate, h.Description, l.LineNumber AS LineNo,
       l.AccountCode AS LineAccount, l.Debit AS LineDebit, l.Credit AS LineCredit, l.LineText AS LineNote,
       IIf(l.CostCenterID Is Null, 0, l.CostCenterID) AS LineCenter
FROM ManualEntries AS h INNER JOIN ManualEntryLines AS l ON h.ManualEntryID = l.ManualEntryID
```

## qryJournalManual

أسطر القيود اليدوية

```sql
SELECT 'MANUAL' AS SourceType, m.ManualEntryID AS SourceID, m.EntryNumber AS SourceNumber, m.EntryDate AS SourceDate, m.Description AS Party, m.LineNo AS LineOrder, m.LineAccount AS AccountCode, m.LineDebit AS Debit, m.LineCredit AS Credit, m.LineNote AS LineText, m.LineCenter AS CostCenter
FROM qryManualEntryLines AS m
WHERE m.LineDebit + m.LineCredit <> 0
```

## qryYearCloseLines

أسطر قيود إقفال السنوات مع رأس كل إقفال

```sql
SELECT h.YearClosingID, h.ClosingNumber, h.ClosingDate, h.Notes, l.LineNumber AS LineNo,
       l.AccountCode AS LineAccount, l.Debit AS LineDebit, l.Credit AS LineCredit, l.LineText AS LineNote
FROM FiscalYearClosings AS h INNER JOIN FiscalYearClosingLines AS l ON h.YearClosingID = l.YearClosingID
```

## qryJournalYearClose

أسطر قيود إقفال السنوات: الإيرادات والمصروفات إلى الأرباح المحتجزة

```sql
SELECT 'YEAR_CLOSE' AS SourceType, y.YearClosingID AS SourceID, y.ClosingNumber AS SourceNumber, y.ClosingDate AS SourceDate, y.Notes AS Party, y.LineNo AS LineOrder, y.LineAccount AS AccountCode, y.LineDebit AS Debit, y.LineCredit AS Credit, y.LineNote AS LineText, 0 AS CostCenter
FROM qryYearCloseLines AS y
WHERE y.LineDebit + y.LineCredit <> 0
```

## qryJournalVatReturn

أسطر قيود الإقرار الضريبي المعتمد (التسوية) وسداده

```sql
SELECT 'VAT_RETURN' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.FiledDate AS SourceDate, v.ReturnNumber AS Party, 1 AS LineOrder, 2200 AS AccountCode, IIf(v.SalesStdVAT > 0, v.SalesStdVAT, 0) AS Debit, IIf(v.SalesStdVAT < 0, -v.SalesStdVAT, 0) AS Credit, 'ضريبة المخرجات للفترة' AS LineText, 0 AS CostCenter
FROM VatReturns AS v
WHERE v.Status = 'FILED' AND v.SalesStdVAT <> 0
UNION ALL
SELECT 'VAT_RETURN' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.FiledDate AS SourceDate, v.ReturnNumber AS Party, 2 AS LineOrder, 1500 AS AccountCode, IIf(v.PurchStdVAT < 0, -v.PurchStdVAT, 0) AS Debit, IIf(v.PurchStdVAT > 0, v.PurchStdVAT, 0) AS Credit, 'ضريبة المدخلات للفترة' AS LineText, 0 AS CostCenter
FROM VatReturns AS v
WHERE v.Status = 'FILED' AND v.PurchStdVAT <> 0
UNION ALL
SELECT 'VAT_RETURN' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.FiledDate AS SourceDate, v.ReturnNumber AS Party, 3 AS LineOrder, 2200 AS AccountCode, IIf(v.Corrections > 0, v.Corrections, 0) AS Debit, IIf(v.Corrections < 0, -v.Corrections, 0) AS Credit, 'تصحيحات من الفترات السابقة' AS LineText, 0 AS CostCenter
FROM VatReturns AS v
WHERE v.Status = 'FILED' AND v.Corrections <> 0
UNION ALL
SELECT 'VAT_RETURN' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.FiledDate AS SourceDate, v.ReturnNumber AS Party, 4 AS LineOrder, 2250 AS AccountCode, IIf((v.SalesStdVAT - v.PurchStdVAT + v.Corrections) < 0, -(v.SalesStdVAT - v.PurchStdVAT + v.Corrections), 0) AS Debit, IIf((v.SalesStdVAT - v.PurchStdVAT + v.Corrections) > 0, (v.SalesStdVAT - v.PurchStdVAT + v.Corrections), 0) AS Credit, 'صافي ضريبة الفترة' AS LineText, 0 AS CostCenter
FROM VatReturns AS v
WHERE v.Status = 'FILED' AND (v.SalesStdVAT - v.PurchStdVAT + v.Corrections) <> 0
UNION ALL
SELECT 'VAT_PAYMENT' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.PaidDate AS SourceDate, v.ReturnNumber AS Party, 1 AS LineOrder, 2250 AS AccountCode, v.PaidAmount AS Debit, CCur(0) AS Credit, 'سداد ضريبة القيمة المضافة' AS LineText, 0 AS CostCenter
FROM VatReturns AS v
WHERE v.Status = 'FILED' AND v.PaidAmount <> 0
UNION ALL
SELECT 'VAT_PAYMENT' AS SourceType, v.VatReturnID AS SourceID, v.ReturnNumber AS SourceNumber, v.PaidDate AS SourceDate, v.ReturnNumber AS Party, 2 AS LineOrder, v.PaidAccount AS AccountCode, CCur(0) AS Debit, v.PaidAmount AS Credit, v.FilingRef AS LineText, 0 AS CostCenter
FROM VatReturns AS v
WHERE v.Status = 'FILED' AND v.PaidAmount <> 0
```

## qryJournalCheque

أسطر قيود الشيكات: الاستلام أو الإصدار، ثم التحصيل أو الارتداد

```sql
SELECT 'CHEQUE' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.IssueDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 1250 AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, 'شيك وارد تحت التحصيل' AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'IN'
UNION ALL
SELECT 'CHEQUE' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.IssueDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 1300 AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'IN'
UNION ALL
SELECT 'CHEQUE' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.IssueDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 2100 AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'OUT'
UNION ALL
SELECT 'CHEQUE' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.IssueDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 2110 AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, 'شيك صادر' AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'OUT'
UNION ALL
SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 120000 + q.BankID AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, 'تحصيل شيك' AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'IN' AND q.Status = 'COLLECTED'
UNION ALL
SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 1250 AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'IN' AND q.Status = 'COLLECTED'
UNION ALL
SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 1300 AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, 'شيك مرتد' AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'IN' AND q.Status = 'BOUNCED'
UNION ALL
SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 1250 AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'IN' AND q.Status = 'BOUNCED'
UNION ALL
SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 2110 AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'OUT' AND q.Status = 'COLLECTED'
UNION ALL
SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 120000 + q.BankID AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, 'صرف شيك' AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'OUT' AND q.Status = 'COLLECTED'
UNION ALL
SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 1 AS LineOrder, 2110 AS AccountCode, q.Amount AS Debit, CCur(0) AS Credit, q.ChequeNo AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'OUT' AND q.Status = 'BOUNCED'
UNION ALL
SELECT 'CHEQUE_STATUS' AS SourceType, q.ChequeID AS SourceID, q.ChequeRef AS SourceNumber, q.StatusDate AS SourceDate, q.ChequeNo AS Party, 2 AS LineOrder, 2100 AS AccountCode, CCur(0) AS Debit, q.Amount AS Credit, 'شيك مرتد' AS LineText, 0 AS CostCenter
FROM Cheques AS q
WHERE q.Direction = 'OUT' AND q.Status = 'BOUNCED'
```

## qryAssetRevalTotals

مجموع إعادة تقييم كل أصل: الفرق، والفائض، وخسائر الانخفاض

```sql
SELECT AssetID, Sum(ValueChange) AS SumReval, Sum(SurplusPart) AS SumSurplus, Sum(LossPart) AS SumLoss, Count(*) AS RevalCount
FROM AssetRevaluations
GROUP BY AssetID
```

## qryAssetLastReval

آخر إعادة تقييم لكل أصل: القيمة الجديدة والعمر الباقي

```sql
SELECT r.AssetID, r.RevalDate, r.NewValue, r.MonthsLeft
FROM AssetRevaluations AS r
WHERE r.RevaluationID IN (SELECT Max(x.RevaluationID) FROM AssetRevaluations AS x GROUP BY x.AssetID)
```

## qryAssetFirstCenter

مركز تكلفة الأصل وقت شرائه: مصدر أول نقل له

```sql
SELECT t.AssetID, t.FromCenterID
FROM AssetTransfers AS t
WHERE t.TransferID IN (SELECT Min(x.TransferID) FROM AssetTransfers AS x GROUP BY x.AssetID)
```

## qryJournalAsset

أسطر قيود اقتناء الأصول الثابتة وبيعها أو استبعادها

```sql
SELECT 'ASSET' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.PurchaseDate AS SourceDate, a.AssetName AS Party, 1 AS LineOrder, a.AssetAccount AS AccountCode, a.Cost AS Debit, CCur(0) AS Credit, a.AssetName AS LineText, IIf(pc.AssetID Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), IIf(pc.FromCenterID Is Null, 0, pc.FromCenterID)) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetFirstCenter AS pc ON a.AssetID = pc.AssetID
WHERE a.Cost <> 0
UNION ALL
SELECT 'ASSET' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.PurchaseDate AS SourceDate, a.AssetName AS Party, 2 AS LineOrder, 1500 AS AccountCode, a.InputVAT AS Debit, CCur(0) AS Credit, 'ضريبة المدخلات' AS LineText, IIf(pc.AssetID Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), IIf(pc.FromCenterID Is Null, 0, pc.FromCenterID)) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetFirstCenter AS pc ON a.AssetID = pc.AssetID
WHERE a.InputVAT <> 0 AND a.SourceType <> 'OPENING'
UNION ALL
SELECT 'ASSET' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.PurchaseDate AS SourceDate, a.AssetName AS Party, 3 AS LineOrder, IIf(a.SourceType = 'BANK', 120000 + a.BankID, IIf(a.SourceType = 'CASHBOX', 110000 + a.CashBoxID, IIf(a.SourceType = 'ACCOUNT', a.CounterAccount, 3900))) AS AccountCode, CCur(0) AS Debit, IIf(a.SourceType = 'OPENING', a.Cost - a.OpeningAccumDep, a.Cost + a.InputVAT) AS Credit, a.Notes AS LineText, IIf(pc.AssetID Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), IIf(pc.FromCenterID Is Null, 0, pc.FromCenterID)) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetFirstCenter AS pc ON a.AssetID = pc.AssetID
WHERE IIf(a.SourceType = 'OPENING', a.Cost - a.OpeningAccumDep, a.Cost + a.InputVAT) <> 0
UNION ALL
SELECT 'ASSET' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.PurchaseDate AS SourceDate, a.AssetName AS Party, 4 AS LineOrder, 1790 AS AccountCode, CCur(0) AS Debit, a.OpeningAccumDep AS Credit, 'إهلاك سابق' AS LineText, IIf(pc.AssetID Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), IIf(pc.FromCenterID Is Null, 0, pc.FromCenterID)) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetFirstCenter AS pc ON a.AssetID = pc.AssetID
WHERE a.SourceType = 'OPENING' AND a.OpeningAccumDep <> 0
UNION ALL
SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 1 AS LineOrder, 1790 AS AccountCode, a.DisposalAccumDep AS Debit, CCur(0) AS Credit, 'مجمع إهلاك الأصل' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID
WHERE a.Status = 'DISPOSED' AND a.DisposalAccumDep <> 0
UNION ALL
SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 2 AS LineOrder, IIf(a.DisposalTo = 'BANK', 120000 + a.DisposalBankID, 110000 + a.DisposalCashBoxID) AS AccountCode, a.DisposalProceeds + a.DisposalVAT AS Debit, CCur(0) AS Credit, 'ثمن بيع الأصل' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID
WHERE a.Status = 'DISPOSED' AND a.DisposalProceeds <> 0
UNION ALL
SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 3 AS LineOrder, a.AssetAccount AS AccountCode, CCur(0) AS Debit, (a.Cost + CCur(Nz(rv.SumReval, 0))) AS Credit, a.AssetName AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID
WHERE a.Status = 'DISPOSED'
UNION ALL
SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 4 AS LineOrder, 4500 AS AccountCode, CCur(0) AS Debit, (a.DisposalProceeds + a.DisposalAccumDep - (a.Cost + CCur(Nz(rv.SumReval, 0)))) AS Credit, 'ربح بيع الأصل' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID
WHERE a.Status = 'DISPOSED' AND (a.DisposalProceeds + a.DisposalAccumDep - (a.Cost + CCur(Nz(rv.SumReval, 0)))) > 0
UNION ALL
SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 5 AS LineOrder, 5650 AS AccountCode, -(a.DisposalProceeds + a.DisposalAccumDep - (a.Cost + CCur(Nz(rv.SumReval, 0)))) AS Debit, CCur(0) AS Credit, 'خسارة بيع / استبعاد الأصل' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID
WHERE a.Status = 'DISPOSED' AND (a.DisposalProceeds + a.DisposalAccumDep - (a.Cost + CCur(Nz(rv.SumReval, 0)))) < 0
UNION ALL
SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 6 AS LineOrder, 2200 AS AccountCode, CCur(0) AS Debit, a.DisposalVAT AS Credit, 'ضريبة المخرجات على بيع الأصل' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID
WHERE a.Status = 'DISPOSED' AND a.DisposalVAT <> 0
UNION ALL
SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 7 AS LineOrder, 3500 AS AccountCode, CCur(Nz(rv.SumSurplus, 0)) AS Debit, CCur(0) AS Credit, 'فائض إعادة تقييم الأصل المستبعد' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID
WHERE a.Status = 'DISPOSED' AND CCur(Nz(rv.SumSurplus, 0)) > 0
UNION ALL
SELECT 'ASSET_DISPOSAL' AS SourceType, a.AssetID AS SourceID, a.AssetCode AS SourceNumber, a.DisposalDate AS SourceDate, a.AssetName AS Party, 8 AS LineOrder, 3300 AS AccountCode, CCur(0) AS Debit, CCur(Nz(rv.SumSurplus, 0)) AS Credit, 'فائض إعادة تقييم الأصل المستبعد' AS LineText, IIf(a.CostCenterID Is Null, 0, a.CostCenterID) AS CostCenter
FROM FixedAssets AS a LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID
WHERE a.Status = 'DISPOSED' AND CCur(Nz(rv.SumSurplus, 0)) > 0
```

## qryJournalAssetReval

أسطر قيود إعادة تقييم الأصول الثابتة

```sql
SELECT 'ASSET_REVAL' AS SourceType, r.RevaluationID AS SourceID, r.RevalNumber AS SourceNumber, r.RevalDate AS SourceDate, a.AssetName AS Party, 1 AS LineOrder, a.AssetAccount AS AccountCode, IIf(r.ValueChange > 0, r.ValueChange, 0) AS Debit, IIf(r.ValueChange < 0, -r.ValueChange, 0) AS Credit, a.AssetName AS LineText, IIf(r.RevalCenter Is Null, 0, r.RevalCenter) AS CostCenter
FROM AssetRevaluations AS r INNER JOIN FixedAssets AS a ON r.AssetID = a.AssetID
WHERE r.ValueChange <> 0
UNION ALL
SELECT 'ASSET_REVAL' AS SourceType, r.RevaluationID AS SourceID, r.RevalNumber AS SourceNumber, r.RevalDate AS SourceDate, a.AssetName AS Party, 2 AS LineOrder, 3500 AS AccountCode, IIf(r.SurplusPart < 0, -r.SurplusPart, 0) AS Debit, IIf(r.SurplusPart > 0, r.SurplusPart, 0) AS Credit, 'فائض إعادة تقييم الأصول' AS LineText, IIf(r.RevalCenter Is Null, 0, r.RevalCenter) AS CostCenter
FROM AssetRevaluations AS r INNER JOIN FixedAssets AS a ON r.AssetID = a.AssetID
WHERE r.SurplusPart <> 0
UNION ALL
SELECT 'ASSET_REVAL' AS SourceType, r.RevaluationID AS SourceID, r.RevalNumber AS SourceNumber, r.RevalDate AS SourceDate, a.AssetName AS Party, 3 AS LineOrder, 5660 AS AccountCode, IIf(r.LossPart > 0, r.LossPart, 0) AS Debit, IIf(r.LossPart < 0, -r.LossPart, 0) AS Credit, 'انخفاض قيمة أصل ثابت' AS LineText, IIf(r.RevalCenter Is Null, 0, r.RevalCenter) AS CostCenter
FROM AssetRevaluations AS r INNER JOIN FixedAssets AS a ON r.AssetID = a.AssetID
WHERE r.LossPart <> 0
```

## qryJournalAssetTransfer

أسطر قيود نقل الأصول الثابتة بين مراكز التكلفة

```sql
SELECT 'ASSET_TRANSFER' AS SourceType, t.TransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, a.AssetName AS Party, 1 AS LineOrder, a.AssetAccount AS AccountCode, t.AssetValue AS Debit, CCur(0) AS Credit, a.AssetName AS LineText, IIf(t.ToCenterID Is Null, 0, t.ToCenterID) AS CostCenter
FROM AssetTransfers AS t INNER JOIN FixedAssets AS a ON t.AssetID = a.AssetID
WHERE t.AssetValue <> 0
UNION ALL
SELECT 'ASSET_TRANSFER' AS SourceType, t.TransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, a.AssetName AS Party, 2 AS LineOrder, a.AssetAccount AS AccountCode, CCur(0) AS Debit, t.AssetValue AS Credit, a.AssetName AS LineText, IIf(t.FromCenterID Is Null, 0, t.FromCenterID) AS CostCenter
FROM AssetTransfers AS t INNER JOIN FixedAssets AS a ON t.AssetID = a.AssetID
WHERE t.AssetValue <> 0
UNION ALL
SELECT 'ASSET_TRANSFER' AS SourceType, t.TransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, a.AssetName AS Party, 3 AS LineOrder, 1790 AS AccountCode, t.AccumDep AS Debit, CCur(0) AS Credit, 'مجمع إهلاك الأصل' AS LineText, IIf(t.FromCenterID Is Null, 0, t.FromCenterID) AS CostCenter
FROM AssetTransfers AS t INNER JOIN FixedAssets AS a ON t.AssetID = a.AssetID
WHERE t.AccumDep <> 0
UNION ALL
SELECT 'ASSET_TRANSFER' AS SourceType, t.TransferID AS SourceID, t.TransferNumber AS SourceNumber, t.TransferDate AS SourceDate, a.AssetName AS Party, 4 AS LineOrder, 1790 AS AccountCode, CCur(0) AS Debit, t.AccumDep AS Credit, 'مجمع إهلاك الأصل' AS LineText, IIf(t.ToCenterID Is Null, 0, t.ToCenterID) AS CostCenter
FROM AssetTransfers AS t INNER JOIN FixedAssets AS a ON t.AssetID = a.AssetID
WHERE t.AccumDep <> 0
```

## qryJournalRepShortage

أسطر قيود عجز بضاعة المندوب المحمَّل عليه سلفة

```sql
SELECT 'REP_SHORTAGE' AS SourceType, d.RepDayID AS SourceID, d.DayNumber AS SourceNumber, d.SettledAt AS SourceDate, r.RepName AS Party, 1 AS LineOrder, 1600 AS AccountCode, d.GoodsShortage AS Debit, CCur(0) AS Credit, 'عجز بضاعة السيارة سلفة على المندوب' AS LineText, 0 AS CostCenter
FROM RepDays AS d INNER JOIN [@SalesReps] AS r ON d.SalesRepID = r.SalesRepID
WHERE d.Status = 'SETTLED' AND d.GoodsShortage <> 0 AND d.AdvanceEmployeeID Is Not Null
UNION ALL
SELECT 'REP_SHORTAGE' AS SourceType, d.RepDayID AS SourceID, d.DayNumber AS SourceNumber, d.SettledAt AS SourceDate, r.RepName AS Party, 2 AS LineOrder, 5200 AS AccountCode, CCur(0) AS Debit, d.GoodsShortage AS Credit, 'عجز بضاعة السيارة سلفة على المندوب' AS LineText, 0 AS CostCenter
FROM RepDays AS d INNER JOIN [@SalesReps] AS r ON d.SalesRepID = r.SalesRepID
WHERE d.Status = 'SETTLED' AND d.GoodsShortage <> 0 AND d.AdvanceEmployeeID Is Not Null
```

## qryJournalLandedCost

أسطر قيود تكاليف الاستيراد على فواتير الشراء (docs/122)

```sql
SELECT 'LANDED_COST' AS SourceType, h.LandedCostID AS SourceID, h.CostNumber AS SourceNumber, h.CostDate AS SourceDate, s.SupplierName AS Party, 1 AS LineOrder, IIf(k.WarehouseID = 1, 1400, 140000 + k.WarehouseID) AS AccountCode, IIf(k.StockValue > 0, k.StockValue, 0) AS Debit, IIf(k.StockValue < 0, -k.StockValue, 0) AS Credit, 'المخزون' AS LineText, 0 AS CostCenter
FROM (LandedCosts AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID) INNER JOIN qryLandedCostStock AS k ON h.LandedCostID = k.LandedCostID
WHERE h.Status = 'POSTED' AND k.StockValue <> 0
UNION ALL
SELECT 'LANDED_COST' AS SourceType, h.LandedCostID AS SourceID, h.CostNumber AS SourceNumber, h.CostDate AS SourceDate, s.SupplierName AS Party, 2 AS LineOrder, 5100 AS AccountCode, IIf(h.ChargesAmount - CCur(Nz(t.StockTotal, 0)) > 0, h.ChargesAmount - CCur(Nz(t.StockTotal, 0)), 0) AS Debit, IIf(h.ChargesAmount - CCur(Nz(t.StockTotal, 0)) < 0, -(h.ChargesAmount - CCur(Nz(t.StockTotal, 0))), 0) AS Credit, 'تكلفة البضاعة المباعة' AS LineText, 0 AS CostCenter
FROM (LandedCosts AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID) LEFT JOIN qryLandedCostStockTotal AS t ON h.LandedCostID = t.LandedCostID
WHERE h.Status = 'POSTED' AND h.ChargesAmount - CCur(Nz(t.StockTotal, 0)) <> 0
UNION ALL
SELECT 'LANDED_COST' AS SourceType, h.LandedCostID AS SourceID, h.CostNumber AS SourceNumber, h.CostDate AS SourceDate, s.SupplierName AS Party, 3 AS LineOrder, 1500 AS AccountCode, h.Tax AS Debit, CCur(0) AS Credit, 'ضريبة المدخلات' AS LineText, 0 AS CostCenter
FROM LandedCosts AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE h.Status = 'POSTED' AND h.Tax <> 0
UNION ALL
SELECT 'LANDED_COST' AS SourceType, h.LandedCostID AS SourceID, h.CostNumber AS SourceNumber, h.CostDate AS SourceDate, s.SupplierName AS Party, 4 AS LineOrder, 2100 AS AccountCode, CCur(0) AS Debit, h.TotalAmount AS Credit, s.SupplierName AS LineText, 0 AS CostCenter
FROM LandedCosts AS h INNER JOIN [@Suppliers] AS s ON h.SupplierID = s.SupplierID
WHERE h.Status = 'POSTED' AND h.TotalAmount <> 0
```

## qryDepreciationLines

أسطر قيود الإهلاك الشهرية مع اسم الأصل

```sql
SELECT r.RunID, r.RunNumber, r.RunMonth, d.LineNo, d.AssetID, d.Amount, a.AssetName,
       IIf(d.DepCenter Is Null, IIf(a.CostCenterID Is Null, 0, a.CostCenterID), d.DepCenter) AS LineCenter
FROM (DepreciationRuns AS r INNER JOIN AssetDepreciations AS d ON r.RunID = d.RunID)
     INNER JOIN FixedAssets AS a ON d.AssetID = a.AssetID
```

## qryJournalDepreciation

أسطر قيود الإهلاك الشهرية: مصروف الإهلاك ومجمع الإهلاك لكل أصل

```sql
SELECT 'DEPRECIATION' AS SourceType, d.RunID AS SourceID, d.RunNumber AS SourceNumber, d.RunMonth AS SourceDate, 'الإهلاك الشهري' AS Party, 2 * d.LineNo - 1 AS LineOrder, 5600 AS AccountCode, d.Amount AS Debit, CCur(0) AS Credit, d.AssetName AS LineText, d.LineCenter AS CostCenter
FROM qryDepreciationLines AS d
WHERE d.Amount <> 0
UNION ALL
SELECT 'DEPRECIATION' AS SourceType, d.RunID AS SourceID, d.RunNumber AS SourceNumber, d.RunMonth AS SourceDate, 'الإهلاك الشهري' AS Party, 2 * d.LineNo AS LineOrder, 1790 AS AccountCode, CCur(0) AS Debit, d.Amount AS Credit, d.AssetName AS LineText, d.LineCenter AS CostCenter
FROM qryDepreciationLines AS d
WHERE d.Amount <> 0
```

## qryPayrollTotals

مجاميع كل مسير رواتب لقيده

```sql
SELECT PayrollRunID, Sum(Basic + Housing - AbsenceDeduction) AS SumSalaries,
       Sum(OtherAllow + Overtime + Additions) AS SumAllowances, Sum(GosiEmployer) AS SumGosiER,
       Sum(GosiEmployee + GosiEmployer) AS SumGosi, Sum(AdvanceDeduction) AS SumAdvance,
       Sum(OtherDeduction) AS SumOtherDed, Sum(NetPay) AS SumNet, Sum(SalaryTax) AS SumTax, Count(*) AS LineCount
FROM PayrollLines
GROUP BY PayrollRunID
```

## qryPayrollCenterTotals

مجاميع كل مسير رواتب لكل مركز تكلفة لقيده

```sql
SELECT PayrollRunID, IIf(CostCenterID Is Null, 0, CostCenterID) AS CenterKey,
       Sum(Basic + Housing - AbsenceDeduction) AS SumSalaries, Sum(OtherAllow + Overtime + Additions) AS SumAllowances,
       Sum(GosiEmployer) AS SumGosiER, Sum(GosiEmployee + GosiEmployer) AS SumGosi, Sum(AdvanceDeduction) AS SumAdvance,
       Sum(OtherDeduction) AS SumOtherDed, Sum(NetPay) AS SumNet, Sum(SalaryTax) AS SumTax
FROM PayrollLines
GROUP BY PayrollRunID, IIf(CostCenterID Is Null, 0, CostCenterID)
```

## qryJournalPayroll

أسطر قيود مسيرات الرواتب المرحَّلة وصرفها

```sql
SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, 'مسير الرواتب' AS Party, 1 + 10 * t.CenterKey AS LineOrder, 5500 AS AccountCode, t.SumSalaries AS Debit, CCur(0) AS Credit, 'الرواتب' AS LineText, t.CenterKey AS CostCenter
FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID
WHERE r.Status = 'POSTED' AND t.SumSalaries <> 0
UNION ALL
SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, 'مسير الرواتب' AS Party, 2 + 10 * t.CenterKey AS LineOrder, 5510 AS AccountCode, t.SumAllowances AS Debit, CCur(0) AS Credit, 'البدلات والإضافي' AS LineText, t.CenterKey AS CostCenter
FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID
WHERE r.Status = 'POSTED' AND t.SumAllowances <> 0
UNION ALL
SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, 'مسير الرواتب' AS Party, 3 + 10 * t.CenterKey AS LineOrder, 5520 AS AccountCode, t.SumGosiER AS Debit, CCur(0) AS Credit, 'التأمينات - حصة المنشأة' AS LineText, t.CenterKey AS CostCenter
FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID
WHERE r.Status = 'POSTED' AND t.SumGosiER <> 0
UNION ALL
SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, 'مسير الرواتب' AS Party, 4 + 10 * t.CenterKey AS LineOrder, 2320 AS AccountCode, CCur(0) AS Debit, t.SumGosi AS Credit, 'التأمينات المستحقة' AS LineText, t.CenterKey AS CostCenter
FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID
WHERE r.Status = 'POSTED' AND t.SumGosi <> 0
UNION ALL
SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, 'مسير الرواتب' AS Party, 5 + 10 * t.CenterKey AS LineOrder, 1600 AS AccountCode, CCur(0) AS Debit, t.SumAdvance AS Credit, 'خصم السلف' AS LineText, t.CenterKey AS CostCenter
FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID
WHERE r.Status = 'POSTED' AND t.SumAdvance <> 0
UNION ALL
SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, 'مسير الرواتب' AS Party, 6 + 10 * t.CenterKey AS LineOrder, 4200 AS AccountCode, CCur(0) AS Debit, t.SumOtherDed AS Credit, 'جزاءات وخصومات' AS LineText, t.CenterKey AS CostCenter
FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID
WHERE r.Status = 'POSTED' AND t.SumOtherDed <> 0
UNION ALL
SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, 'مسير الرواتب' AS Party, 7 + 10 * t.CenterKey AS LineOrder, 2310 AS AccountCode, CCur(0) AS Debit, t.SumNet AS Credit, 'صافي الرواتب' AS LineText, t.CenterKey AS CostCenter
FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID
WHERE r.Status = 'POSTED' AND t.SumNet <> 0
UNION ALL
SELECT 'PAYROLL' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PayMonth AS SourceDate, 'مسير الرواتب' AS Party, 8 + 10 * t.CenterKey AS LineOrder, 2340 AS AccountCode, CCur(0) AS Debit, t.SumTax AS Credit, 'ضريبة كسب العمل' AS LineText, t.CenterKey AS CostCenter
FROM PayrollRuns AS r INNER JOIN qryPayrollCenterTotals AS t ON r.PayrollRunID = t.PayrollRunID
WHERE r.Status = 'POSTED' AND t.SumTax <> 0
UNION ALL
SELECT 'PAYROLL_PAYMENT' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PaidDate AS SourceDate, 'صرف الرواتب' AS Party, 1 AS LineOrder, 2310 AS AccountCode, r.PaidAmount AS Debit, CCur(0) AS Credit, 'صافي الرواتب' AS LineText, 0 AS CostCenter
FROM PayrollRuns AS r
WHERE r.Status = 'POSTED' AND r.PaidAmount <> 0
UNION ALL
SELECT 'PAYROLL_PAYMENT' AS SourceType, r.PayrollRunID AS SourceID, r.RunNumber AS SourceNumber, r.PaidDate AS SourceDate, 'صرف الرواتب' AS Party, 2 AS LineOrder, IIf(r.PaidFrom = 'BANK', 120000 + r.BankID, 110000 + r.CashBoxID) AS AccountCode, CCur(0) AS Debit, r.PaidAmount AS Credit, 'صرف الرواتب' AS LineText, 0 AS CostCenter
FROM PayrollRuns AS r
WHERE r.Status = 'POSTED' AND r.PaidAmount <> 0
```

## qryCommissionCenterTotals

عمولات كل مسير لكل مركز تكلفة لقيده

```sql
SELECT CommissionRunID, IIf(CostCenterID Is Null, 0, CostCenterID) AS CenterKey, Sum(Commission) AS SumCommission
FROM CommissionLines
GROUP BY CommissionRunID, IIf(CostCenterID Is Null, 0, CostCenterID)
```

## qryJournalCommission

أسطر قيود مسيرات العمولات المرحَّلة

```sql
SELECT 'COMMISSION' AS SourceType, r.CommissionRunID AS SourceID, r.RunNumber AS SourceNumber, r.RunMonth AS SourceDate, 'عمولات المندوبين' AS Party, 1 + 10 * t.CenterKey AS LineOrder, 5530 AS AccountCode, t.SumCommission AS Debit, CCur(0) AS Credit, 'عمولات المندوبين' AS LineText, t.CenterKey AS CostCenter
FROM CommissionRuns AS r INNER JOIN qryCommissionCenterTotals AS t ON r.CommissionRunID = t.CommissionRunID
WHERE r.Status = 'POSTED' AND t.SumCommission <> 0
UNION ALL
SELECT 'COMMISSION' AS SourceType, r.CommissionRunID AS SourceID, r.RunNumber AS SourceNumber, r.RunMonth AS SourceDate, 'عمولات المندوبين' AS Party, 2 + 10 * t.CenterKey AS LineOrder, 2330 AS AccountCode, CCur(0) AS Debit, t.SumCommission AS Credit, 'عمولات مستحقة' AS LineText, t.CenterKey AS CostCenter
FROM CommissionRuns AS r INNER JOIN qryCommissionCenterTotals AS t ON r.CommissionRunID = t.CommissionRunID
WHERE r.Status = 'POSTED' AND t.SumCommission <> 0
```

## qryJournalBankTx

أسطر قيود الحركات البنكية: الإيداع والسحب وتسوية مدى والتحويل والحركات الأخرى

```sql
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, 120000 + t.BankID AS AccountCode, t.Amount AS Debit, CCur(0) AS Credit, 'إيداع نقدية' AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'DEPOSIT'
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, 110000 + t.CashBoxID AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, 'إيداع في البنك' AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'DEPOSIT'
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, 110000 + t.CashBoxID AS AccountCode, t.Amount AS Debit, CCur(0) AS Credit, 'سحب من البنك' AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'WITHDRAW'
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, 120000 + t.BankID AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, 'سحب نقدية' AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'WITHDRAW'
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, 120000 + t.BankID AS AccountCode, t.Amount - t.FeeAmount - t.FeeVAT AS Debit, CCur(0) AS Credit, 'صافي تسوية مدى' AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'SETTLEMENT' AND t.Amount - t.FeeAmount - t.FeeVAT <> 0
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, 5610 AS AccountCode, t.FeeAmount AS Debit, CCur(0) AS Credit, 'عمولة مدى' AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'SETTLEMENT' AND t.FeeAmount <> 0
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 3 AS LineOrder, 1500 AS AccountCode, t.FeeVAT AS Debit, CCur(0) AS Credit, 'ضريبة العمولة' AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.FeeVAT <> 0 AND (t.TxType = 'SETTLEMENT' OR t.TxType = 'OTHER_OUT')
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 4 AS LineOrder, 1200 AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, 'تحصيلات مدى' AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'SETTLEMENT'
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, 120000 + t.ToBankID AS AccountCode, t.Amount AS Debit, CCur(0) AS Credit, 'تحويل وارد' AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'TRANSFER'
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, 120000 + t.BankID AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, 'تحويل صادر' AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'TRANSFER'
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, 120000 + t.BankID AS AccountCode, t.Amount AS Debit, CCur(0) AS Credit, t.Reference AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'OTHER_IN'
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, t.CounterAccount AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, t.Description AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'OTHER_IN'
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 1 AS LineOrder, t.CounterAccount AS AccountCode, t.Amount - t.FeeVAT AS Debit, CCur(0) AS Credit, t.Description AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'OTHER_OUT'
UNION ALL
SELECT 'BANK_TX' AS SourceType, t.BankTxID AS SourceID, t.TxNumber AS SourceNumber, t.TxDate AS SourceDate, t.Description AS Party, 2 AS LineOrder, 120000 + t.BankID AS AccountCode, CCur(0) AS Debit, t.Amount AS Credit, t.Reference AS LineText, 0 AS CostCenter
FROM BankTransactions AS t
WHERE t.TxType = 'OTHER_OUT'
```

## qryBankItemSums

صافي كل عملية على حساب كل بنك في القيود

```sql
SELECT l.AccountCode - 120000 AS BankID, e.SourceType, e.SourceID, Max(e.EntryDate) AS ItemDate,
       Max(e.SourceNumber) AS ItemNumber, Max(e.Description) AS ItemText, Sum(l.Debit) - Sum(l.Credit) AS ItemAmount
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE l.AccountCode > 120000 AND l.AccountCode < 130000
GROUP BY l.AccountCode, e.SourceType, e.SourceID
```

## qryBankItems

عمليات البنوك: المبلغ، وهل طابقت كشف البنك ومبلغها يوم المطابقة

```sql
SELECT i.BankID, i.SourceType, i.SourceID, i.ItemDate, i.ItemNumber, i.ItemText, i.ItemAmount,
       t.TypeName, c.ReconciliationID, c.ClearedAmount, IIf(c.ClearingID Is Null, 0, 1) AS IsCleared
FROM (qryBankItemSums AS i INNER JOIN [@JournalSourceTypes] AS t ON i.SourceType = t.SourceType)
     LEFT JOIN BankClearings AS c ON (i.BankID = c.BankID AND i.SourceType = c.SourceType AND i.SourceID = c.SourceID)
WHERE i.ItemAmount <> 0
```

## qryBankTotals

رصيد كل بنك في الدفاتر

```sql
SELECT BankID, Sum(ItemAmount) AS BookBalance, Max(ItemDate) AS LastItemDate
FROM qryBankItemSums
GROUP BY BankID
```

## BankBalanceQuery

أرصدة البنوك في الدفاتر

```sql
SELECT k.BankID, k.BankName, k.AccountNo, k.IBAN, k.IsActive, CCur(Nz(t.BookBalance, 0)) AS Balance, t.LastItemDate
FROM [@Banks] AS k LEFT JOIN qryBankTotals AS t ON k.BankID = t.BankID
ORDER BY k.BankName
```

## qryAssetDepTotals

مجموع إهلاك كل أصل في القيود الشهرية

```sql
SELECT AssetID, Sum(Amount) AS SumDep, Count(*) AS DepCount
FROM AssetDepreciations
GROUP BY AssetID
```

## FixedAssetsQuery

سجل الأصول الثابتة: التكلفة ومجمع الإهلاك والقيمة الدفترية والقسط الشهري

```sql
SELECT a.AssetID, a.AssetCode, a.AssetName, a.AssetAccount, c.AccountName AS AssetGroup, a.PurchaseDate, a.Cost,
       a.SalvageValue, a.UsefulLifeMonths, a.DepStartDate, a.Status, IIf(a.Status = 'ACTIVE', 'قائم', 'مستبعد') AS StatusName,
       a.DepMethod, IIf(a.DepMethod = 'DB', 'متناقص', 'ثابت') AS MethodName, CCur(Nz(rv.SumReval, 0)) AS RevalTotal,
       a.OpeningAccumDep + CCur(Nz(t.SumDep, 0)) AS AccumDep, a.Cost + CCur(Nz(rv.SumReval, 0)) - a.OpeningAccumDep - CCur(Nz(t.SumDep, 0)) AS BookValue,
       IIf(a.DepMethod = 'DB', Round((a.Cost + CCur(Nz(rv.SumReval, 0)) - a.OpeningAccumDep - CCur(Nz(t.SumDep, 0))) * IIf(a.DepRate > 0, a.DepRate, 24 / a.UsefulLifeMonths) / 12, 2),
           IIf(lr.AssetID Is Null, Round((a.Cost - a.SalvageValue) / a.UsefulLifeMonths, 2),
               Round((lr.NewValue - a.SalvageValue) / lr.MonthsLeft, 2))) AS MonthlyDep,
       CCur(Nz(t.DepCount, 0)) AS DepMonths, a.DisposalDate, a.DisposalProceeds
FROM (((FixedAssets AS a INNER JOIN [@Accounts] AS c ON a.AssetAccount = c.AccountCode)
     LEFT JOIN qryAssetDepTotals AS t ON a.AssetID = t.AssetID)
     LEFT JOIN qryAssetRevalTotals AS rv ON a.AssetID = rv.AssetID)
     LEFT JOIN qryAssetLastReval AS lr ON a.AssetID = lr.AssetID
```

## AuditTrailQuery

سجل التدقيق: كل عملية بمن قام بها ووقتها، وحقولها بالقيمة قبل وبعد

```sql
SELECT a.LogID, a.LogDate, a.EmployeeID, IIf(e.EmployeeName Is Null, '-', e.EmployeeName) AS UserName, a.ActionType,
       IIf(a.ActionType = 'ADD', 'إضافة', IIf(a.ActionType = 'EDIT', 'تعديل', IIf(a.ActionType = 'DELETE', 'حذف',
       IIf(a.ActionType = 'LOGIN', 'دخول', IIf(a.ActionType = 'LOGOUT', 'خروج', a.ActionType))))) AS ActionLabel,
       a.ObjectName, a.RecordID, a.RecordLabel, a.ComputerName, a.Details,
       c.LineNo, c.FieldCaption, c.OldValue, c.NewValue
FROM (AuditLog AS a LEFT JOIN Employees AS e ON a.EmployeeID = e.EmployeeID)
     LEFT JOIN AuditChanges AS c ON a.LogID = c.LogID
```

## qryAdvanceMoves

حركات سلف الموظفين: الصرف والسداد النقدي والخصم من الرواتب

```sql
SELECT v.AdvanceEmployeeID AS EmployeeID, v.VoucherDate AS MoveDate, IIf(v.VoucherType = 'OUT', v.Amount, -v.Amount) AS MoveAmount
FROM CashVouchers AS v
WHERE v.Category = 'ADVANCE' AND v.AdvanceEmployeeID Is Not Null
UNION ALL
SELECT l.EmployeeID, r.PayMonth, -l.AdvanceDeduction
FROM PayrollLines AS l INNER JOIN PayrollRuns AS r ON l.PayrollRunID = r.PayrollRunID
WHERE r.Status = 'POSTED' AND l.AdvanceDeduction <> 0
UNION ALL
SELECT d.AdvanceEmployeeID, d.SettledAt, d.GoodsShortage
FROM RepDays AS d
WHERE d.Status = 'SETTLED' AND d.GoodsShortage <> 0 AND d.AdvanceEmployeeID Is Not Null
```

## qryAdvanceTotals

رصيد سلف كل موظف

```sql
SELECT EmployeeID, Sum(MoveAmount) AS AdvanceBalance
FROM qryAdvanceMoves
GROUP BY EmployeeID
```

## AdvanceBalanceQuery

أرصدة سلف الموظفين

```sql
SELECT e.EmployeeID, e.EmployeeName, e.AdvanceInstallment, CCur(Nz(t.AdvanceBalance, 0)) AS Balance
FROM Employees AS e LEFT JOIN qryAdvanceTotals AS t ON e.EmployeeID = t.EmployeeID
WHERE t.AdvanceBalance <> 0
```

## PayrollSheetQuery

مسير الرواتب المختار بأسطر الموظفين

المعاملات: `PayrollRunID`

```sql
SELECT r.PayrollRunID, r.RunNumber, r.PayMonth, r.Status, l.EmployeeName, l.Basic, l.Housing, l.OtherAllow, l.Overtime,
       l.Additions, l.Basic + l.Housing + l.OtherAllow + l.Overtime + l.Additions AS Gross, l.AbsenceDeduction,
       l.AdvanceDeduction, l.OtherDeduction, l.GosiEmployee, l.GosiEmployer, l.SalaryTax, l.NetPay
FROM PayrollRuns AS r INNER JOIN PayrollLines AS l ON r.PayrollRunID = l.PayrollRunID
WHERE r.PayrollRunID = QLong('PayrollRunID')
```

## InsuranceContributionsQuery

اشتراكات التأمينات الاجتماعية من المسيرات المرحَّلة: لكل شهر وموظف (docs/116)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT r.PayMonth, l.EmployeeName, e.NationalID, l.GosiWage, l.GosiEmployee, l.GosiEmployer,
       l.GosiEmployee + l.GosiEmployer AS GosiTotal
FROM (PayrollRuns AS r INNER JOIN PayrollLines AS l ON r.PayrollRunID = l.PayrollRunID)
     INNER JOIN Employees AS e ON l.EmployeeID = e.EmployeeID
WHERE r.Status = 'POSTED' AND l.GosiEmployee + l.GosiEmployer <> 0 AND r.PayMonth >= QDate('PeriodStart') AND r.PayMonth < QDate('PeriodEnd')
```

## SalaryTaxQuery

ضريبة كسب العمل من المسيرات المرحَّلة: لكل شهر وموظف (docs/117)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT r.PayMonth, l.EmployeeName, e.NationalID,
       l.Basic + l.Housing + l.OtherAllow + l.Overtime + l.Additions - l.AbsenceDeduction AS TaxGross,
       l.GosiEmployee, l.Basic + l.Housing + l.OtherAllow + l.Overtime + l.Additions - l.AbsenceDeduction - l.GosiEmployee AS TaxBase,
       l.SalaryTax
FROM (PayrollRuns AS r INNER JOIN PayrollLines AS l ON r.PayrollRunID = l.PayrollRunID)
     INNER JOIN Employees AS e ON l.EmployeeID = e.EmployeeID
WHERE r.Status = 'POSTED' AND l.SalaryTax <> 0 AND r.PayMonth >= QDate('PeriodStart') AND r.PayMonth < QDate('PeriodEnd')
```

## ChequesQuery

الشيكات الواردة والصادرة مع العميل أو المورد وحالتها

```sql
SELECT q.ChequeID, q.ChequeRef, q.Direction, IIf(q.Direction = 'IN', 'وارد', 'صادر') AS DirectionName,
       IIf(q.Direction = 'IN', c.CustomerName, s.SupplierName) AS PartyName, q.ChequeNo, q.DrawerBank,
       k.BankName, q.IssueDate, q.DueDate, q.Amount, q.Status,
       IIf(q.Status = 'PENDING', 'تحت التحصيل', IIf(q.Status = 'COLLECTED', IIf(q.Direction = 'IN', 'محصَّل', 'مصروف'),
           'مرتد')) AS StatusName, q.StatusDate, q.Notes
FROM ((Cheques AS q LEFT JOIN [@Customers] AS c ON q.CustomerID = c.CustomerID)
      LEFT JOIN [@Suppliers] AS s ON q.SupplierID = s.SupplierID)
     LEFT JOIN [@Banks] AS k ON q.BankID = k.BankID
```

## JournalLinesQuery

قيود اليومية خلال فترة بأسطرها

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT e.EntryID, e.EntryNumber, e.EntryDate, e.SourceType, t.TypeName, e.SourceID, e.SourceNumber,
       e.Description, l.LineNumber, l.AccountCode, a.AccountName, l.LineText, l.Debit, l.Credit
FROM ((JournalEntries AS e INNER JOIN [@JournalSourceTypes] AS t ON e.SourceType = t.SourceType)
      INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID)
     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode
WHERE e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd')
ORDER BY e.EntryDate, e.EntryNumber, l.LineNumber
```

## qryJournalEntryPrint

بيانات طباعة قيد

```sql
SELECT e.EntryID, e.EntryNumber, e.EntryDate, t.TypeName, e.SourceNumber, e.Description, e.TotalDebit,
       l.LineNumber, l.AccountCode, a.AccountName, l.LineText, l.Debit, l.Credit
FROM ((JournalEntries AS e INNER JOIN [@JournalSourceTypes] AS t ON e.SourceType = t.SourceType)
      INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID)
     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode
```

## qryTrialBefore

مجموع الحسابات قبل الفترة

المعاملات: `PeriodStart`

```sql
SELECT l.AccountCode, Sum(l.Debit) AS DebitBefore, Sum(l.Credit) AS CreditBefore
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE e.EntryDate < QDate('PeriodStart')
GROUP BY l.AccountCode
```

## qryTrialPeriod

حركة الحسابات خلال الفترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT l.AccountCode, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd')
GROUP BY l.AccountCode
```

## TrialBalanceQuery

ميزان المراجعة: رصيد أول المدة وحركة الفترة والرصيد الختامي (المدين موجب)

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT a.AccountCode, a.AccountName, a.AccountType,
       CCur(Nz(b.DebitBefore, 0)) - CCur(Nz(b.CreditBefore, 0)) AS OpeningBalance,
       CCur(Nz(p.SumDebit, 0)) AS PeriodDebit, CCur(Nz(p.SumCredit, 0)) AS PeriodCredit,
       CCur(Nz(b.DebitBefore, 0)) - CCur(Nz(b.CreditBefore, 0)) + CCur(Nz(p.SumDebit, 0)) - CCur(Nz(p.SumCredit, 0)) AS ClosingBalance
FROM ([@Accounts] AS a LEFT JOIN qryTrialBefore AS b ON a.AccountCode = b.AccountCode)
     LEFT JOIN qryTrialPeriod AS p ON a.AccountCode = p.AccountCode
WHERE b.AccountCode Is Not Null OR p.AccountCode Is Not Null
ORDER BY a.AccountCode
```

## qryStatementBefore

رصيد الحساب المختار (مع حساباته التابعة) قبل بداية الفترة

المعاملات: `PeriodStart`, `AccountCode`

```sql
SELECT CCur(Nz(Sum(o.Debit), 0)) - CCur(Nz(Sum(o.Credit), 0)) AS SumBefore
FROM (JournalLines AS o INNER JOIN JournalEntries AS f ON o.EntryID = f.EntryID)
     INNER JOIN Accounts AS b ON o.AccountCode = b.AccountCode
WHERE (b.Level1Code = QLong('AccountCode') OR b.Level2Code = QLong('AccountCode') OR b.Level3Code = QLong('AccountCode') OR b.Level4Code = QLong('AccountCode') OR b.Level5Code = QLong('AccountCode')) AND f.EntryDate < QDate('PeriodStart')
```

## AccountStatementQuery

كشف حساب لفترة: رصيد أول المدة ثم كل سطر قيد (الحساب الرئيسي يشمل حساباته التابعة)

المعاملات: `PeriodStart`, `PeriodEnd`, `AccountCode`

```sql
SELECT 1 AS SortKey, s.AccountCode AS StatementAccount, s.AccountName AS StatementName, e.EntryDate AS LineDate,
       e.EntryNumber AS EntryNo, e.EntryID AS EntryRef, k.TypeName AS KindName, e.SourceNumber AS DocNo,
       e.Description AS Details, a.AccountCode AS SubCode, a.AccountName AS SubName, l.Debit AS LineDebit,
       l.Credit AS LineCredit
FROM (((JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)
      INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode)
     INNER JOIN [@JournalSourceTypes] AS k ON e.SourceType = k.SourceType), [@Accounts] AS s
WHERE s.AccountCode = QLong('AccountCode') AND (a.Level1Code = QLong('AccountCode') OR a.Level2Code = QLong('AccountCode') OR a.Level3Code = QLong('AccountCode') OR a.Level4Code = QLong('AccountCode') OR a.Level5Code = QLong('AccountCode')) AND e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd')
UNION ALL
SELECT 0, s.AccountCode, s.AccountName, QDate('PeriodStart'), '-', 0, 'رصيد أول المدة', Null, Null, Null, Null,
       IIf(x.SumBefore > 0, x.SumBefore, 0), IIf(x.SumBefore < 0, -x.SumBefore, 0)
FROM [@Accounts] AS s, qryStatementBefore AS x
WHERE s.AccountCode = QLong('AccountCode')
ORDER BY SortKey, LineDate, EntryNo
```

## GeneralLedgerQuery

دفتر الأستاذ لفترة: لكل حساب فرعي رصيد أول المدة ثم أسطر قيوده (0 = كل الحسابات)

المعاملات: `PeriodStart`, `PeriodEnd`, `AccountCode`

```sql
SELECT 1 AS SortKey, a.TreeKey AS AccountKey, a.AccountCode AS LedgerCode, a.AccountName AS LedgerName,
       e.EntryDate AS LineDate, e.EntryNumber AS EntryNo, e.EntryID AS EntryRef, k.TypeName AS KindName,
       e.SourceNumber AS DocNo, e.Description AS Details, l.Debit AS LineDebit, l.Credit AS LineCredit
FROM ((JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)
      INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode)
     INNER JOIN [@JournalSourceTypes] AS k ON e.SourceType = k.SourceType
WHERE (QLong('AccountCode') = 0 OR (a.Level1Code = QLong('AccountCode') OR a.Level2Code = QLong('AccountCode') OR a.Level3Code = QLong('AccountCode') OR a.Level4Code = QLong('AccountCode') OR a.Level5Code = QLong('AccountCode'))) AND e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd')
UNION ALL
SELECT 0, b.TreeKey, b.AccountCode, b.AccountName, QDate('PeriodStart'), '-', 0, 'رصيد أول المدة', Null, Null,
       IIf(t.OpeningBalance > 0, t.OpeningBalance, 0), IIf(t.OpeningBalance < 0, -t.OpeningBalance, 0)
FROM TrialBalanceQuery AS t INNER JOIN [@Accounts] AS b ON t.AccountCode = b.AccountCode
WHERE QLong('AccountCode') = 0 OR (b.Level1Code = QLong('AccountCode') OR b.Level2Code = QLong('AccountCode') OR b.Level3Code = QLong('AccountCode') OR b.Level4Code = QLong('AccountCode') OR b.Level5Code = QLong('AccountCode'))
ORDER BY AccountKey, SortKey, LineDate, EntryNo
```

## qryTreeRollup

أرصدة ميزان المراجعة مجمّعة على كل مستوى من شجرة الحسابات

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT d.Level1Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit,
       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing
FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode
WHERE d.Level1Code Is Not Null
GROUP BY d.Level1Code
UNION ALL
SELECT d.Level2Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit,
       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing
FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode
WHERE d.Level2Code Is Not Null
GROUP BY d.Level2Code
UNION ALL
SELECT d.Level3Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit,
       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing
FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode
WHERE d.Level3Code Is Not Null
GROUP BY d.Level3Code
UNION ALL
SELECT d.Level4Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit,
       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing
FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode
WHERE d.Level4Code Is Not Null
GROUP BY d.Level4Code
UNION ALL
SELECT d.Level5Code AS TreeCode, Sum(t.OpeningBalance) AS SumOpening, Sum(t.PeriodDebit) AS SumDebit,
       Sum(t.PeriodCredit) AS SumCredit, Sum(t.ClosingBalance) AS SumClosing
FROM TrialBalanceQuery AS t INNER JOIN Accounts AS d ON t.AccountCode = d.AccountCode
WHERE d.Level5Code Is Not Null
GROUP BY d.Level5Code
```

## TrialBalanceTreeQuery

ميزان المراجعة بالمستويات: كل حساب رئيسي بمجموع حساباته التابعة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT a.AccountCode, a.AccountName, IIf(a.AccountType = 'ASSET', 'أصول', IIf(a.AccountType = 'LIABILITY', 'خصوم', IIf(a.AccountType = 'EQUITY', 'حقوق ملكية', IIf(a.AccountType = 'REVENUE', 'إيرادات', 'مصروفات')))) AS TypeName, a.AccountLevel, a.TreeKey, a.IsPosting,
       r.SumOpening AS OpeningBalance, r.SumDebit AS PeriodDebit, r.SumCredit AS PeriodCredit,
       r.SumClosing AS ClosingBalance
FROM [@Accounts] AS a INNER JOIN qryTreeRollup AS r ON a.AccountCode = r.TreeCode
ORDER BY a.TreeKey
```

## qryIncomeMoves

حركة الحسابات في الفترة بدون قيود إقفال السنة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT l.AccountCode, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd') AND e.SourceType <> 'YEAR_CLOSE'
GROUP BY l.AccountCode
```

## qryCompareMoves

حركة الحسابات في فترة المقارنة بدون قيود إقفال السنة

المعاملات: `CompareStart`, `CompareEnd`

```sql
SELECT l.AccountCode, Sum(l.Debit) AS SumDebit, Sum(l.Credit) AS SumCredit
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE e.EntryDate >= QDate('CompareStart') AND e.EntryDate < QDate('CompareEnd') AND e.SourceType <> 'YEAR_CLOSE'
GROUP BY l.AccountCode
```

## qryIncomeAccounts

حسابات قائمة الدخل: صافي حركة كل حساب إيرادات أو مصروفات في الفترة وفترة المقارنة

المعاملات: `PeriodStart`, `PeriodEnd`, `CompareStart`, `CompareEnd`

```sql
SELECT a.AccountCode, a.AccountName, a.TreeKey,
       IIf(a.Level2Code = 41, 1, IIf(a.Level2Code = 51, 2, IIf(a.Level2Code = 52, 3,
           IIf(a.AccountType = 'REVENUE', 4, 5)))) AS SectionNo,
       IIf(a.AccountType = 'REVENUE', 1, -1) * (CCur(Nz(c.SumCredit, 0)) - CCur(Nz(c.SumDebit, 0))) AS CurrentAmount,
       IIf(a.AccountType = 'REVENUE', 1, -1) * (CCur(Nz(p.SumCredit, 0)) - CCur(Nz(p.SumDebit, 0))) AS PriorAmount
FROM ([@Accounts] AS a LEFT JOIN qryIncomeMoves AS c ON a.AccountCode = c.AccountCode)
     LEFT JOIN qryCompareMoves AS p ON a.AccountCode = p.AccountCode
WHERE a.AccountType IN ('REVENUE', 'EXPENSE') AND (c.AccountCode Is Not Null OR p.AccountCode Is Not Null)
```

## IncomeStatementQuery

قائمة الدخل: الإيرادات والتكاليف والمصروفات ومجمل وصافي الربح، مع فترة المقارنة

المعاملات: `PeriodStart`, `PeriodEnd`, `CompareStart`, `CompareEnd`

```sql
SELECT q.SectionNo * 10 + 1 AS Block, q.TreeKey AS AccountKey, 'A' AS RowKind, q.AccountName AS Caption,
       q.AccountCode AS LineAccount, q.CurrentAmount AS CurrentValue, q.PriorAmount AS PriorValue
FROM qryIncomeAccounts AS q
UNION ALL
SELECT 10, '', 'H', 'إيرادات النشاط', Null, Null, Null
FROM Settings AS z WHERE z.SettingID = 1
UNION ALL
SELECT 12, '', 'T', 'صافي إيرادات النشاط', Null, CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.PriorAmount, 0)), 0))
FROM qryIncomeAccounts AS q
UNION ALL
SELECT 20, '', 'H', 'تكلفة المبيعات', Null, Null, Null
FROM Settings AS z WHERE z.SettingID = 1
UNION ALL
SELECT 22, '', 'T', 'إجمالي تكلفة المبيعات', Null, CCur(Nz(Sum(IIf(q.SectionNo = 2, 1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 2, 1 * q.PriorAmount, 0)), 0))
FROM qryIncomeAccounts AS q
UNION ALL
SELECT 30, '', 'H', 'المصروفات التشغيلية والإدارية', Null, Null, Null
FROM Settings AS z WHERE z.SettingID = 1
UNION ALL
SELECT 32, '', 'T', 'إجمالي المصروفات التشغيلية والإدارية', Null, CCur(Nz(Sum(IIf(q.SectionNo = 3, 1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 3, 1 * q.PriorAmount, 0)), 0))
FROM qryIncomeAccounts AS q
UNION ALL
SELECT 40, '', 'H', 'إيرادات أخرى', Null, Null, Null
FROM Settings AS z WHERE z.SettingID = 1
UNION ALL
SELECT 42, '', 'T', 'إجمالي الإيرادات الأخرى', Null, CCur(Nz(Sum(IIf(q.SectionNo = 4, 1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 4, 1 * q.PriorAmount, 0)), 0))
FROM qryIncomeAccounts AS q
UNION ALL
SELECT 50, '', 'H', 'مصروفات أخرى', Null, Null, Null
FROM Settings AS z WHERE z.SettingID = 1
UNION ALL
SELECT 52, '', 'T', 'إجمالي المصروفات الأخرى', Null, CCur(Nz(Sum(IIf(q.SectionNo = 5, 1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 5, 1 * q.PriorAmount, 0)), 0))
FROM qryIncomeAccounts AS q
UNION ALL
SELECT 25, '', 'R', 'مجمل الربح', Null, CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 2, -1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.PriorAmount, 0) + IIf(q.SectionNo = 2, -1 * q.PriorAmount, 0)), 0))
FROM qryIncomeAccounts AS q
UNION ALL
SELECT 35, '', 'R', 'الربح التشغيلي', Null, CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 2, -1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 3, -1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.PriorAmount, 0) + IIf(q.SectionNo = 2, -1 * q.PriorAmount, 0) + IIf(q.SectionNo = 3, -1 * q.PriorAmount, 0)), 0))
FROM qryIncomeAccounts AS q
UNION ALL
SELECT 60, '', 'R', 'صافي الربح (الخسارة)', Null, CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 2, -1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 3, -1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 4, 1 * q.CurrentAmount, 0) + IIf(q.SectionNo = 5, -1 * q.CurrentAmount, 0)), 0)), CCur(Nz(Sum(IIf(q.SectionNo = 1, 1 * q.PriorAmount, 0) + IIf(q.SectionNo = 2, -1 * q.PriorAmount, 0) + IIf(q.SectionNo = 3, -1 * q.PriorAmount, 0) + IIf(q.SectionNo = 4, 1 * q.PriorAmount, 0) + IIf(q.SectionNo = 5, -1 * q.PriorAmount, 0)), 0))
FROM qryIncomeAccounts AS q
ORDER BY Block, AccountKey
```

## qryCenterMoves

صافي حركة كل حساب إيرادات أو مصروفات لكل مركز تكلفة في الفترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT IIf(l.CostCenterID Is Null, 0, l.CostCenterID) AS CenterKey, l.AccountCode, a.AccountName, a.TreeKey,
       a.Level2Code, IIf(a.AccountType = 'REVENUE', 1, -1) * (Sum(l.Credit) - Sum(l.Debit)) AS CenterAmount
FROM (JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID)
     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode
WHERE e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd') AND e.SourceType <> 'YEAR_CLOSE' AND a.AccountType IN ('REVENUE', 'EXPENSE')
GROUP BY IIf(l.CostCenterID Is Null, 0, l.CostCenterID), l.AccountCode, a.AccountName, a.TreeKey, a.Level2Code,
         a.AccountType
```

## qryCenterNames

مراكز التكلفة ومعها «غير موزع»

```sql
SELECT CostCenterID AS CenterKey, CenterCode, CenterName
FROM [@CostCenters]
UNION ALL
SELECT 0, '-', 'غير موزع'
FROM Settings AS z
WHERE z.SettingID = 1
```

## qryCenterSums

الإيرادات وتكلفة المبيعات والمصروفات لكل مركز تكلفة

```sql
SELECT CenterKey, Sum(IIf(Level2Code = 41 Or Level2Code = 42, CenterAmount, 0)) AS SumRevenue,
       Sum(IIf(Level2Code = 51, CenterAmount, 0)) AS SumCostOfSales,
       Sum(IIf(Level2Code = 52 Or Level2Code = 53, CenterAmount, 0)) AS SumExpenses
FROM qryCenterMoves
GROUP BY CenterKey
```

## CostCenterProfitQuery

قائمة الدخل لكل مركز تكلفة: الإيرادات، تكلفة المبيعات، مجمل الربح، المصروفات، صافي الربح

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT n.CenterKey, n.CenterCode, n.CenterName, s.SumRevenue AS Revenue, s.SumCostOfSales AS CostOfSales,
       s.SumRevenue - s.SumCostOfSales AS GrossProfit, s.SumExpenses AS Expenses,
       s.SumRevenue - s.SumCostOfSales - s.SumExpenses AS NetProfit
FROM qryCenterNames AS n INNER JOIN qryCenterSums AS s ON n.CenterKey = s.CenterKey
```

## CostCenterAccountsQuery

إيرادات ومصروفات كل مركز تكلفة بالحسابات

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT n.CenterKey, n.CenterName, m.AccountCode, m.AccountName, m.TreeKey,
       IIf(m.Level2Code = 41 Or m.Level2Code = 42, 'إيرادات', IIf(m.Level2Code = 51, 'تكلفة المبيعات', 'مصروفات'))
           AS SectionName, m.CenterAmount
FROM qryCenterNames AS n INNER JOIN qryCenterMoves AS m ON n.CenterKey = m.CenterKey
```

## qryBudgetMonths

أشهر الموازنة: سطر لكل شهر من كل سطر موازنة

```sql
SELECT l.BudgetLineID, h.BudgetYear, 1 AS MonthNo, h.BudgetYear * 100 + 1 AS MonthKey, l.M1 AS PlanAmount
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 2, h.BudgetYear * 100 + 2, l.M2
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 3, h.BudgetYear * 100 + 3, l.M3
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 4, h.BudgetYear * 100 + 4, l.M4
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 5, h.BudgetYear * 100 + 5, l.M5
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 6, h.BudgetYear * 100 + 6, l.M6
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 7, h.BudgetYear * 100 + 7, l.M7
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 8, h.BudgetYear * 100 + 8, l.M8
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 9, h.BudgetYear * 100 + 9, l.M9
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 10, h.BudgetYear * 100 + 10, l.M10
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 11, h.BudgetYear * 100 + 11, l.M11
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
UNION ALL
SELECT l.BudgetLineID, h.BudgetYear, 12, h.BudgetYear * 100 + 12, l.M12
FROM BudgetLines AS l INNER JOIN Budgets AS h ON l.BudgetID = h.BudgetID
```

## qryBudgetPlanned

مبلغ الموازنة لكل سطر في أشهر الفترة

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT BudgetLineID, Sum(PlanAmount) AS SumPlan
FROM qryBudgetMonths
WHERE BudgetYear = Year(QDate('PeriodStart')) AND MonthKey >= Year(QDate('PeriodStart')) * 100 + Month(QDate('PeriodStart'))
      AND MonthKey <= Year(DateAdd('d', -1, QDate('PeriodEnd'))) * 100 + Month(DateAdd('d', -1, QDate('PeriodEnd')))
GROUP BY BudgetLineID
```

## qryBudgetActual

الفعلي لكل سطر موازنة في الفترة من القيود

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT b.BudgetLineID, Sum(IIf(a.AccountType = 'REVENUE', l.Credit - l.Debit, l.Debit - l.Credit)) AS SumActual
FROM Budgets AS h, BudgetLines AS b, Accounts AS a, JournalEntries AS e, JournalLines AS l, Accounts AS d
WHERE h.BudgetYear = Year(QDate('PeriodStart')) AND b.BudgetID = h.BudgetID AND a.AccountCode = b.AccountCode
      AND l.EntryID = e.EntryID AND d.AccountCode = l.AccountCode AND (d.Level1Code = b.AccountCode OR d.Level2Code = b.AccountCode OR d.Level3Code = b.AccountCode OR d.Level4Code = b.AccountCode OR d.Level5Code = b.AccountCode)
      AND (b.CostCenterID Is Null OR l.CostCenterID = b.CostCenterID)
      AND e.EntryDate >= QDate('PeriodStart') AND e.EntryDate < QDate('PeriodEnd') AND e.SourceType <> 'YEAR_CLOSE'
GROUP BY b.BudgetLineID
```

## BudgetVsActualQuery

الموازنة مقابل الفعلي في الفترة: الانحراف ونسبته، وهل هو ملائم

المعاملات: `PeriodStart`, `PeriodEnd`

```sql
SELECT b.BudgetLineID, b.AccountCode, a.AccountName, a.TreeKey, a.AccountType,
       IIf(a.AccountType = 'REVENUE', 'الإيرادات', 'المصروفات') AS SectionName,
       IIf(c.CenterName Is Null, 'كل المراكز', c.CenterName) AS BudgetCenter,
       CCur(Nz(p.SumPlan, 0)) AS BudgetAmount, CCur(Nz(x.SumActual, 0)) AS ActualAmount,
       CCur(Nz(x.SumActual, 0)) - CCur(Nz(p.SumPlan, 0)) AS Variance,
       IIf(CCur(Nz(p.SumPlan, 0)) = 0, Null, (CCur(Nz(x.SumActual, 0)) - CCur(Nz(p.SumPlan, 0))) / CCur(Nz(p.SumPlan, 0))) AS VariancePct,
       IIf(CCur(Nz(x.SumActual, 0)) = CCur(Nz(p.SumPlan, 0)), 'مطابق', IIf(IIf(a.AccountType = 'REVENUE', 1, 0) =
           IIf(CCur(Nz(x.SumActual, 0)) > CCur(Nz(p.SumPlan, 0)), 1, 0), 'ملائم', 'غير ملائم')) AS VarianceNote
FROM ((((Budgets AS h INNER JOIN BudgetLines AS b ON h.BudgetID = b.BudgetID)
       INNER JOIN [@Accounts] AS a ON b.AccountCode = a.AccountCode)
      LEFT JOIN [@CostCenters] AS c ON b.CostCenterID = c.CostCenterID)
     LEFT JOIN qryBudgetPlanned AS p ON b.BudgetLineID = p.BudgetLineID)
     LEFT JOIN qryBudgetActual AS x ON b.BudgetLineID = x.BudgetLineID
WHERE h.BudgetYear = Year(QDate('PeriodStart'))
```

## qryBalanceAt

رصيد كل حساب في نهاية الفترة (مدين موجب)

المعاملات: `PeriodEnd`

```sql
SELECT l.AccountCode, Sum(l.Debit) - Sum(l.Credit) AS NetAt
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE e.EntryDate < QDate('PeriodEnd')
GROUP BY l.AccountCode
```

## qryBalanceCompare

رصيد كل حساب في نهاية فترة المقارنة (مدين موجب)

المعاملات: `CompareEnd`

```sql
SELECT l.AccountCode, Sum(l.Debit) - Sum(l.Credit) AS NetCompare
FROM JournalEntries AS e INNER JOIN JournalLines AS l ON e.EntryID = l.EntryID
WHERE e.EntryDate < QDate('CompareEnd')
GROUP BY l.AccountCode
```

## qryBalanceAccounts

حسابات الميزانية: رصيد كل حساب أصول أو خصوم أو حقوق ملكية (بطبيعته موجب)

المعاملات: `PeriodEnd`, `CompareEnd`

```sql
SELECT a.AccountCode, a.AccountName, a.TreeKey, a.Level1Code, a.Level2Code,
       IIf(a.AccountType = 'ASSET', 1, -1) * CCur(Nz(b.NetAt, 0)) AS CurrentAmount,
       IIf(a.AccountType = 'ASSET', 1, -1) * CCur(Nz(c.NetCompare, 0)) AS PriorAmount
FROM ([@Accounts] AS a LEFT JOIN qryBalanceAt AS b ON a.AccountCode = b.AccountCode)
     LEFT JOIN qryBalanceCompare AS c ON a.AccountCode = c.AccountCode
WHERE a.AccountType IN ('ASSET', 'LIABILITY', 'EQUITY') AND (CCur(Nz(b.NetAt, 0)) <> 0 OR CCur(Nz(c.NetCompare, 0)) <> 0)
```

## qryProfitAt

صافي ربح الفترات غير المقفلة حتى نهاية الفترة (مدين موجب)

المعاملات: `PeriodEnd`

```sql
SELECT CCur(Nz(Sum(b.NetAt), 0)) AS NetProfitSum
FROM qryBalanceAt AS b INNER JOIN Accounts AS a ON b.AccountCode = a.AccountCode
WHERE a.AccountType IN ('REVENUE', 'EXPENSE')
```

## qryProfitCompare

صافي ربح الفترات غير المقفلة حتى نهاية فترة المقارنة (مدين موجب)

المعاملات: `CompareEnd`

```sql
SELECT CCur(Nz(Sum(c.NetCompare), 0)) AS NetCompareSum
FROM qryBalanceCompare AS c INNER JOIN Accounts AS a ON c.AccountCode = a.AccountCode
WHERE a.AccountType IN ('REVENUE', 'EXPENSE')
```

## qryBalanceItems

بنود الميزانية بمجموعاتها، ومعها صافي الربح غير المقفل في الأرباح المحتجزة (32)

المعاملات: `PeriodEnd`, `CompareEnd`

```sql
SELECT q.Level1Code AS ClassNo, q.Level2Code AS GroupCode, q.CurrentAmount AS CurrentValue, q.PriorAmount AS PriorValue
FROM qryBalanceAccounts AS q
UNION ALL
SELECT 3, 32, -x.NetProfitSum, -y.NetCompareSum
FROM qryProfitAt AS x, qryProfitCompare AS y
```

## BalanceSheetQuery

الميزانية العمومية في نهاية الفترة: الأصول = الخصوم + حقوق الملكية، مع فترة المقارنة

المعاملات: `PeriodStart`, `PeriodEnd`, `CompareStart`, `CompareEnd`

```sql
SELECT q.Level1Code AS ClassNo, g.TreeKey AS GroupKey, 1 AS Pos, q.TreeKey AS AccountKey, 'A' AS RowKind,
       q.AccountName AS Caption, q.AccountCode AS LineAccount, q.CurrentAmount AS CurrentValue,
       q.PriorAmount AS PriorValue
FROM qryBalanceAccounts AS q INNER JOIN [@Accounts] AS g ON q.Level2Code = g.AccountCode
UNION ALL
SELECT 3, g.TreeKey, 1, 'Z', 'A', 'صافي ربح (خسارة) الفترات غير المقفلة', Null, -x.NetProfitSum, -y.NetCompareSum
FROM [@Accounts] AS g, qryProfitAt AS x, qryProfitCompare AS y
WHERE g.AccountCode = 32
UNION ALL
SELECT c.AccountCode, '', 0, '', 'C', c.AccountName, Null, Null, Null
FROM [@Accounts] AS c
WHERE c.AccountCode IN (1, 2, 3)
UNION ALL
SELECT g.Level1Code, g.TreeKey, 0, '', 'G', g.AccountName, Null, Null, Null
FROM [@Accounts] AS g
WHERE g.AccountCode IN (SELECT GroupCode FROM qryBalanceItems)
UNION ALL
SELECT g.Level1Code, g.TreeKey, 2, '', 'S', g.AccountName, Null, Sum(i.CurrentValue), Sum(i.PriorValue)
FROM [@Accounts] AS g INNER JOIN qryBalanceItems AS i ON g.AccountCode = i.GroupCode
GROUP BY g.Level1Code, g.TreeKey, g.AccountName
UNION ALL
SELECT i.ClassNo, '~', 9, '', 'T', IIf(i.ClassNo = 1, 'إجمالي الأصول', IIf(i.ClassNo = 2, 'إجمالي الخصوم', 'إجمالي حقوق الملكية')), Null, Sum(i.CurrentValue), Sum(i.PriorValue)
FROM qryBalanceItems AS i
GROUP BY i.ClassNo
UNION ALL
SELECT 4, '', 9, '', 'T', 'إجمالي الخصوم وحقوق الملكية', Null, CCur(Nz(Sum(i.CurrentValue), 0)), CCur(Nz(Sum(i.PriorValue), 0))
FROM qryBalanceItems AS i
WHERE i.ClassNo IN (2, 3)
ORDER BY ClassNo, GroupKey, Pos, AccountKey
```

## OpeningBalancesReportQuery

أرصدة أول المدة في بداية يوم PeriodStart: الحسابات، والعملاء، والموردون، والمخزون بالكمية والقيمة (docs/54)

المعاملات: `PeriodStart`

```sql
SELECT 1 AS SectionNo, 'الحسابات' AS SectionName, CStr(a.AccountCode) AS ItemCode, a.AccountName AS ItemName,
       IIf(Sum(l.Debit) - Sum(l.Credit) > 0, Sum(l.Debit) - Sum(l.Credit), 0) AS DebitBalance,
       IIf(Sum(l.Debit) - Sum(l.Credit) < 0, Sum(l.Credit) - Sum(l.Debit), 0) AS CreditBalance, 0 AS ItemQty
FROM (JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID)
     INNER JOIN [@Accounts] AS a ON l.AccountCode = a.AccountCode
WHERE e.EntryDate < QDate('PeriodStart')
GROUP BY a.AccountCode, a.AccountName
HAVING Round(Sum(l.Debit) - Sum(l.Credit), 2) <> 0
UNION ALL
SELECT 2, 'العملاء', CStr(c.CustomerID), c.CustomerName,
       IIf(Sum(g.Debit) - Sum(g.Credit) > 0, Sum(g.Debit) - Sum(g.Credit), 0),
       IIf(Sum(g.Debit) - Sum(g.Credit) < 0, Sum(g.Credit) - Sum(g.Debit), 0), 0
FROM qryCustomerLedger AS g INNER JOIN [@Customers] AS c ON g.CustomerID = c.CustomerID
WHERE g.EntryDate < QDate('PeriodStart')
GROUP BY c.CustomerID, c.CustomerName
HAVING Round(Sum(g.Debit) - Sum(g.Credit), 2) <> 0
UNION ALL
SELECT 3, 'الموردون', CStr(s.SupplierID), s.SupplierName,
       IIf(Sum(g.Debit) - Sum(g.Credit) > 0, Sum(g.Debit) - Sum(g.Credit), 0),
       IIf(Sum(g.Debit) - Sum(g.Credit) < 0, Sum(g.Credit) - Sum(g.Debit), 0), 0
FROM qrySupplierLedger AS g INNER JOIN [@Suppliers] AS s ON g.SupplierID = s.SupplierID
WHERE g.EntryDate < QDate('PeriodStart')
GROUP BY s.SupplierID, s.SupplierName
HAVING Round(Sum(g.Debit) - Sum(g.Credit), 2) <> 0
UNION ALL
SELECT 4, 'المخزون', p.ProductCode, p.ProductName, Round(Sum(t.Quantity * t.UnitCost), 2), 0, Sum(t.Quantity)
FROM InventoryTransactions AS t INNER JOIN Products AS p ON t.ProductID = p.ProductID
WHERE t.TransactionDate < QDate('PeriodStart')
GROUP BY p.ProductID, p.ProductCode, p.ProductName
HAVING Round(Sum(t.Quantity), 3) <> 0
```

## AccountTreeQuery

شجرة الحسابات: كل حساب بمستواه ونوعه وهل يقبل القيود

```sql
SELECT a.AccountCode, a.AccountName, IIf(a.AccountType = 'ASSET', 'أصول', IIf(a.AccountType = 'LIABILITY', 'خصوم', IIf(a.AccountType = 'EQUITY', 'حقوق ملكية', IIf(a.AccountType = 'REVENUE', 'إيرادات', 'مصروفات')))) AS TypeName, a.AccountLevel, a.TreeKey,
       a.ParentCode, IIf(a.IsPosting, 'فرعي', 'رئيسي') AS KindName, a.IsPosting, a.IsActive
FROM [@Accounts] AS a
ORDER BY a.TreeKey
```

## qrySalesInvoiceLineTotals

مجموع أسطر كل فاتورة بيع

```sql
SELECT SalesInvoiceID, Sum(LineTotal) AS LinesTotal
FROM SalesInvoiceDetails
GROUP BY SalesInvoiceID
```

## qryPurchaseInvoiceLineTotals

مجموع أسطر كل فاتورة شراء

```sql
SELECT PurchaseInvoiceID, Sum(LineTotal) AS LinesTotal
FROM PurchaseInvoiceDetails
GROUP BY PurchaseInvoiceID
```

## qrySalesReturnedQty

الكمية المرتجعة من كل سطر فاتورة بيع

```sql
SELECT SalesDetailID, Sum(Quantity) AS QtyReturned
FROM SalesReturnDetails
GROUP BY SalesDetailID
```

## qryPurchaseReturnedQty

الكمية المرتجعة للمورد من كل سطر فاتورة شراء

```sql
SELECT PurchaseDetailID, Sum(Quantity) AS QtyReturned
FROM PurchaseReturnDetails
GROUP BY PurchaseDetailID
```

## IntegrityCheckQuery

فحص سلامة البيانات: أي سطر هنا مشكلة يجب مراجعتها (النتيجة الفارغة = سليم)

```sql
SELECT 'STOCK_MISMATCH' AS IssueCode, 'الكمية المسجلة لا تطابق حركات المخزون' AS IssueText,
       'Products' AS SourceTable, p.ProductID AS RecordID,
       CCur(Nz(l.LedgerQty, 0)) AS ExpectedValue, CCur(p.CurrentQuantity) AS ActualValue
FROM Products AS p LEFT JOIN qryProductLedger AS l ON p.ProductID = l.ProductID
WHERE p.CurrentQuantity <> CCur(Nz(l.LedgerQty, 0))
UNION ALL
SELECT 'NEGATIVE_STOCK', 'رصيد المنتج سالب', 'Products', p.ProductID, CCur(0),
       CCur(p.CurrentQuantity)
FROM Products AS p
WHERE p.CurrentQuantity < 0
UNION ALL
SELECT 'CUSTOMER_BALANCE', 'رصيد العميل المسجل لا يطابق الحركات', 'Customers', b.CustomerID,
       CCur(b.Balance), CCur(b.CachedBalance)
FROM CustomerBalanceQuery AS b
WHERE b.Balance <> b.CachedBalance
UNION ALL
SELECT 'SUPPLIER_BALANCE', 'رصيد المورد المسجل لا يطابق الحركات', 'Suppliers', b.SupplierID,
       CCur(b.Balance), CCur(b.CachedBalance)
FROM SupplierBalanceQuery AS b
WHERE b.Balance <> b.CachedBalance
UNION ALL
SELECT 'SALE_TOTAL', 'إجمالي فاتورة البيع لا يساوي مجموع أسطرها', 'SalesInvoices',
       h.SalesInvoiceID, CCur(Nz(t.LinesTotal, 0)), CCur(h.TotalAmount)
FROM SalesInvoices AS h LEFT JOIN qrySalesInvoiceLineTotals AS t
     ON h.SalesInvoiceID = t.SalesInvoiceID
WHERE h.TotalAmount <> CCur(Nz(t.LinesTotal, 0)) OR t.SalesInvoiceID Is Null
UNION ALL
SELECT 'PURCHASE_TOTAL', 'إجمالي فاتورة الشراء لا يساوي مجموع أسطرها', 'PurchaseInvoices',
       h.PurchaseInvoiceID, CCur(Nz(t.LinesTotal, 0)), CCur(h.TotalAmount)
FROM PurchaseInvoices AS h LEFT JOIN qryPurchaseInvoiceLineTotals AS t
     ON h.PurchaseInvoiceID = t.PurchaseInvoiceID
WHERE h.TotalAmount <> CCur(Nz(t.LinesTotal, 0)) OR t.PurchaseInvoiceID Is Null
UNION ALL
SELECT 'CREDIT_NOT_ALLOWED', 'بيع آجل لعميل غير مسموح له بالآجل', 'SalesInvoices',
       h.SalesInvoiceID, CCur(0), CCur(h.RemainingAmount)
FROM SalesInvoices AS h INNER JOIN Customers AS c ON h.CustomerID = c.CustomerID
WHERE h.RemainingAmount > 0 AND c.AllowCredit = 0
UNION ALL
SELECT 'RETURN_CUSTOMER', 'عميل المرتجع يختلف عن عميل الفاتورة الأصلية', 'SalesReturns',
       r.SalesReturnID, CCur(h.CustomerID), CCur(r.CustomerID)
FROM SalesReturns AS r INNER JOIN SalesInvoices AS h ON r.SalesInvoiceID = h.SalesInvoiceID
WHERE r.CustomerID <> h.CustomerID
UNION ALL
SELECT 'RETURN_LINE_INVOICE', 'سطر المرتجع من فاتورة غير فاتورة المرتجع', 'SalesReturnDetails',
       d.ReturnDetailID, CCur(r.SalesInvoiceID), CCur(o.SalesInvoiceID)
FROM (SalesReturnDetails AS d INNER JOIN SalesReturns AS r ON d.SalesReturnID = r.SalesReturnID)
     INNER JOIN SalesInvoiceDetails AS o ON d.SalesDetailID = o.SalesDetailID
WHERE o.SalesInvoiceID <> r.SalesInvoiceID
UNION ALL
SELECT 'RETURN_LINE_PRODUCT', 'منتج سطر المرتجع يختلف عن منتج السطر الأصلي', 'SalesReturnDetails',
       d.ReturnDetailID, CCur(o.ProductID), CCur(d.ProductID)
FROM SalesReturnDetails AS d INNER JOIN SalesInvoiceDetails AS o
     ON d.SalesDetailID = o.SalesDetailID
WHERE d.ProductID <> o.ProductID
UNION ALL
SELECT 'SALE_RETURN_QTY', 'الكمية المرتجعة أكبر من الكمية المباعة', 'SalesInvoiceDetails',
       o.SalesDetailID, CCur(o.Quantity), CCur(q.QtyReturned)
FROM SalesInvoiceDetails AS o INNER JOIN qrySalesReturnedQty AS q
     ON o.SalesDetailID = q.SalesDetailID
WHERE q.QtyReturned > o.Quantity
UNION ALL
SELECT 'PURCHASE_RETURN_QTY', 'الكمية المرتجعة للمورد أكبر من الكمية المشتراة', 'PurchaseInvoiceDetails',
       o.PurchaseDetailID, CCur(o.Quantity), CCur(q.QtyReturned)
FROM PurchaseInvoiceDetails AS o INNER JOIN qryPurchaseReturnedQty AS q
     ON o.PurchaseDetailID = q.PurchaseDetailID
WHERE q.QtyReturned > o.Quantity
ORDER BY IssueCode, RecordID
```
