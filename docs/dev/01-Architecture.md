# بنية المشروع: كيف يُبنى البرنامج

هذا الملف يشرح المشروع لأي مطوّر، أو لأي أداة ذكاء اصطناعي (Claude أو غيره). اقرأه أولًا، ثم:
- [02-Database.md](02-Database.md): قاعدة البيانات.
- [03-Forms.md](03-Forms.md): الشاشات.
- [04-Workflow.md](04-Workflow.md): طريقة العمل والتفكير.

## 1) الفكرة الأساسية
البرنامج **Microsoft Access**، لكن **لا شيء يُرسم يدويًا داخل Access**. كل شيء مكتوب كودًا في هذا المستودع:

```
tools/*.py  (التعريفات: الجداول، الاستعلامات، الشاشات، التقارير)
     │  python3 tools/generate.py
     ▼
src/vba/*.bas  (UTF-8، نسخة للقراءة)   +   dist/vba/*.bas  (Windows-1256 + CRLF، للاستيراد)
     │  dist/tools/BuildFrontEnd.vbs  (على Windows مع Access)
     ▼
RetailStore_FE.accdb  (البرنامج: الكود، الشاشات، التقارير، الاستعلامات، روابط الجداول)
RetailStore_BE.accdb  (البيانات فقط: الجداول والعلاقات)
```

- **الواجهة (FE):** تُبنى من جديد في كل تحديث، ويمكن استبدالها بأمان.
- **البيانات (BE):** تُنشأ مرة واحدة. بعد ذلك يحدّثها `BuildSchema`: يضيف الجداول والحقول الجديدة دون أن يمس البيانات الموجودة.
- **التسليم للعميل:** يُسلَّم ملف **ACCDE**، وهي واجهة مترجمة لا يمكن قراءة كودها.

## 2) خطوات البناء داخل Access (بالترتيب)
| الخطوة | ماذا تفعل | من أين تأتي |
|---|---|---|
| استيراد الوحدات | كل ملفات `dist/vba/*.bas` | المولّد، والوحدات المكتوبة يدويًا |
| Debug > Compile | ترجمة VBA. أي خطأ هنا يوقف كل شيء | — |
| `BuildSchema` | ينشئ ملف البيانات أو يحدّثه، ويضيف البيانات الأساسية، ويطلب كلمة مرور حساب المبرمج أول مرة | `tools/schema.py` |
| `BuildRelationships` | العلاقات مع فرض التكامل المرجعي | `fk=` في schema + `tools/relations.py` |
| `BuildQueries` | الاستعلامات المحفوظة | `tools/queries.py` |
| `BuildForms` | كل الشاشات مع كودها | `tools/forms*.py` |
| `BuildReports` | كل التقارير | `tools/reports*.py` |
| ترجمة ثانية | لكود الشاشات والتقارير | — |
| `LoadDemoData` / `RunAllTests` | بيانات تجريبية واختبارات داخل Access (اختياري) | `tools/demo_data.py` والوحدات |

`BuildFrontEnd.vbs` يشغّل كل هذه الخطوات، ويكتب نتيجة كل خطوة في `BuildFrontEnd.log`.

## 3) نوعان من وحدات VBA
| النوع | أمثلة | أين تعدّله |
|---|---|---|
| **مولَّدة** (أول سطر في التعليق: `GENERATED FILE`) | `modBuildSchema`، `modBuildRelations`، `modBuildQueries`، `modBuildForms`، `modBuildReports`، `modAppData`، `modDemoData`، `modQRCode`، `modTestSales`، `modTestPurchases`، `modTestSecurity` | في `tools/*.py` ثم `python3 tools/generate.py`. **لا تعدّلها يدويًا** |
| **مكتوبة يدويًا** (القائمة في `STATIC_MODULES` في `tools/generate.py`) | باقي الوحدات | في `src/vba/modX.bas`. المولّد ينسخها إلى `dist/vba` بالترميز الصحيح |

## 4) دور كل وحدة مكتوبة يدويًا
| الوحدة | الدور |
|---|---|
| `modCommon` | الأدوات المشتركة: الألوان، والرسائل، والترقيم `NextNumber`، والتقريب، و`SqlDate`/`SqlText`، والإعدادات، و`LogAction` |
| `modQueryParams` | معاملات الاستعلامات `QDate`/`QLong` و`SetPeriod` |
| `modStartup` | بدء التشغيل، ووضع المستخدم ووضع المطوّر |
| `modForms` | سلوك كل شاشات البيانات العامة: التحميل، والحفظ، والتحقق، والحذف، والقوائم، والبحث |
| `modScreens` | الشاشة الرئيسية، والبحث، ومركز التقارير |
| `modDashboard`، `modCharts`، `modIndicators` | بطاقات لوحة التحكم، والرسوم البيانية، والمؤشرات المالية (من القيود) |
| `modSales`، `modPOS`، `modTouchPOS`، `modZatca` | محرك حساب الفاتورة، ونقاط البيع (محلات، ومطاعم، وكافيهات)، ورمز QR للفاتورة الإلكترونية |
| `modPurchases`، `modPurchaseScreens` | المشتريات والمرتجعات والمخزون والجرد |
| `modReports`، `modLabels` | دوال التقارير وملصقات الباركود |
| `modSecurity`، `modSecurityScreens`، `modActivation`، `modBackup` | المستخدمون، وكلمات المرور (SHA-256)، والصلاحيات، وتفعيل الجهاز، والنسخ الاحتياطي |
| `modCash`، `modBank`، `modCheque` | الصناديق ويومية الصندوق (`docs/55`)، والبنوك، والتسوية البنكية، والشيكات |
| `modJournal`، `modAccounts`، `modManualEntry`، `modLedger`، `modFinancials`، `modClosing`، `modVat` | المحاسبة: القيود الآلية، وشجرة الحسابات، والقيود اليدوية، وكشف الحساب، والقوائم المالية، والإقفال، والإقرار الضريبي (خانات السعودية أو نموذج 10 المصري حسب الدولة، `docs/50`) |
| `tools/gen_sql.py` ← `dist/sql/RetailStore_Schema.sql` | سكربت SQL Server للإنشاء والترقية من `tools/schema.py` (الخطة 5أ، `docs/67`) |
| `modSqlServer` | الاتصال بالخادم، وتشغيل السكربت، ونقل البيانات ومطابقتها، وربط الجداول بالخادم أو بملف Access، وفحص الخادم عند الدخول (الخطة 5ب، `docs/68`، شاشة `frmSqlServer`)؛ وأوامر النسخ والاستعادة على الخادم، وعلامة البيانات الفعلية `ServerLiveSince` وتحذير ملف Access القديم (5ج، `docs/70`) |
| `src/vba/modProductUnits.bas` | الوحدات المتعددة للصنف (`docs/72`): معامل الوحدة وسعرها، ومسح باركودها، والتحقق، و`TestProductUnits` |
| `src/vba/modPurchaseOrders.bas` | أوامر الشراء واقتراح الشراء (`docs/74`): دورة الأمر، وإذن الاستلام منه وحالته، والاقتراح من حد إعادة الطلب، والشاشة، و`TestPurchaseOrders` |
| `src/vba/modQuotations.bas` | عروض الأسعار للعملاء (`docs/75`): المسودة والإصدار بحساب الفاتورة (`CalcRun`)، و«منتهي» بعد الصلاحية، والتحويل إلى طلبية أو فاتورة (`PostSaleFromCart` بالوسيط `QuotationID`)، والشاشة، و`TestQuotations` |
| `src/vba/modPriceLists.bas` | قوائم الأسعار (`docs/73`): قائمة العميل، وسعر الصنف بوحدته وتاريخ سريانه، وخصم القائمة، والتحقق، و`TestPriceLists` |
| `src/vba/modPromotions.bas` | العروض والخصومات والكوبونات (`docs/114`): عرض كل سطر (الأكبر خصمًا)، اشترِ واحصل، الكوبون بعد العروض وفحوصه، فحوص الشاشتين، و`TestPromotions`؛ المرآة `tools/promotion_reference.py` و`PromotionEngine` في C# |
| `src/vba/modInstallments.bas` | البيع بالتقسيط (`docs/115`): الأقساط (الأخير يأخذ الباقي، `DateAdd "m"` من أول قسط)، إنشاء الجدول وحذفه (استحقاق الفاتورة = آخر قسط ويعود)، التحصيل = `PostCustomerPayment` + `AllocatePayment`، تنبيه المتأخر بعد الدخول، شاشة `frmInstallments`، و`TestInstallments`؛ المرآة `tools/installment_reference.py` و`InstallmentSchedule` / `InstallmentService` في C# |
| `src/vba/modLoyalty.bas` | نقاط الولاء وبطاقات الهدايا (`docs/118`): `SyncLoyalty` (حركة EARN لكل فاتورة عميل مسجَّل = الصحيح من (الإجمالي − المرتجعات) ÷ `EarnAmount` المحفوظ، بلا العميل النقدي وعملاء البطاقات)، `RedeemPoints` (كوبون `LP-` لمرة واحدة بقيمة النقاط × قيمة النقطة وحركة REDEEM في معاملة واحدة)، `AdjustPoints` (بسبب، لا ينزل الرصيد تحت الصفر)، `CancelRedemption` (ما دام الكوبون لم يُستعمل)، `CreateGiftCard` (عميل البطاقة بحد ائتمان 0.01 + سند قبض بلا سؤال)، الشاشة `frmLoyalty`، `TestLoyalty`؛ المرآة `tools/loyalty_reference.py`، والويب `LoyaltyService` |
| `src/vba/modSerials.bas` | الأرقام التسلسلية والضمان والصيانة (`docs/119`): `SerialList` (رقم في كل سطر)، `ReceiveSerials` (دفعة كاملة أو لا شيء، المكرر والمسجل بلا فرق الحروف، فاتورة الشراء اختيارية)، `SellSerials` (فاتورة فيها الصنف، لا أكثر من `SerialPiecesLeft` = الكمية × المعامل − المربوط، مباع لعميلها، `WarrantyEnd` = تاريخها + `WarrantyMonths` شهرًا)، `ReturnSerial` / `DeleteSerial`، `OpenRepair` (`RPR-`، `InWarrantyOn` يوم الاستلام) / `FinishRepair` / `DeliverRepair` / `DeleteRepair`، `SaveSerialSettings`؛ شاشة `frmSerials`، `TestSerials`؛ المرآة `tools/serial_reference.py` و`SerialService` في C# |
| `src/vba/modVariants.bas` | المقاسات والألوان (`docs/120`): `VariantValues` (فاصلة أو فاصلة عربية أو سطر، المكرر بلا فرق الحروف يُترك)، `VariantName` / `VariantCode` (كود الموديل -01 ...)، `GenerateVariantsProblem` / `GenerateVariants` (صنف مستقل لكل مقاس × لون جديد بإعداد الموديل في معاملة واحدة، ثم الموديل `HasVariants` وغير نشط)، `VariantPriceProblem` / `ApplyVariantPrice`؛ شاشة `frmProductVariants`، `TestVariants`؛ المرآة `tools/variant_reference.py` و`VariantService` في C# |
| `src/vba/modBatches.bas` | التشغيلات وتواريخ الانتهاء (`docs/121`): `BatchExpiryState` (EMPTY / EXPIRED / NEAR / OK)، `ReceiveBatchProblem` / `ReceiveBatch` (تاريخ الاستلام = تاريخ فاتورة الشراء وإلا اليوم)، `SyncBatches` بعد البيع لا داخله (كل سطر بيع لصنف متتبع يأخذ قطعه من تشغيلات مخزن الفاتورة المستلمة يومه أو قبله وغير المنتهية يومه، الأقرب انتهاءً أولًا؛ المرتجع المعاد للمخزون يعود لتشغيلات سطره الأبعد انتهاءً أولًا؛ يعمل قبل تقارير التشغيلات `BatchReportSyncs` في `PrepareReport`)، `AdjustBatch`، `TransferBatch`، `DeleteBatch`، `WriteOffBatch` / `WriteOffExpired` = سند صرف لجهة الهالك `WastePartyID` يُرحَّل في الحال ثم حركات `WRITE_OFF`؛ شاشة `frmBatches`، `TestBatches`؛ المرآة `tools/batch_reference.py` و`BatchService` في C# |
| `src/vba/modLandedCost.bas` | تكاليف الاستيراد (`docs/122`): `LandedHeaderProblem` / `SaveLandedCost` / `LandedChargeProblem` / `AddLandedCharge` / `RemoveLandedCharge`، `AllocateLandedCost` (بالقيمة أو بالكمية على أسطر فاتورة الشراء لأصناف تتابع المخزون، الباقي لآخر سطر)، `LandedPostProblem` / `PostLandedCost` (`LandedStockPart` و`LandedNewAverage`: نصيب الرصيد يرفع المتوسط بحركتين نوع 15 في كل مخزن، والباقي تكلفة مبيعات؛ الإجمالي لرصيد مورد الخدمة)، `LandedUnpostProblem` / `UnpostLandedCost` (قبل أي حركة للأصناف)، `DeleteLandedCost`؛ الشاشة `frmLandedCosts`؛ القيد `qryJournalLandedCost`؛ `TestLandedCost`؛ مرآة `tools/landed_cost_reference.py`، C# `LandedCostService` |
| `src/vba/modHR.bas` | الموارد البشرية (`docs/124`): الوثائق `DocumentProblem` / `SaveEmployeeDocument` / `DeleteEmployeeDocument`، العقود `ContractProblem` / `SaveContract` / `ActivateProblem` / `ActivateContract` (معاملة: ينتهي الساري قبله بـ `HrRenewalEnd` ويُنقل الراتب إلى `Employees`) / `EndContract` / `DeleteContract`، الحضور `AttendanceProblem` / `SaveAttendance` (سجل لكل موظف ويوم، `HrDayFigures` على الثواني الكاملة) / `DeleteAttendance` و`CheckInNow` / `CheckOutNow` (الحضور الذاتي)، `SaveHrSettings`، `HrExpiryAlert` بعد الدخول؛ شاشات `frmHR` و`frmAttendance` و`frmMyAttendance`؛ `TestHR`. على الويب `HrService` |
| `src/vba/modApprovals.bas` | سير الاعتماد بمستويات (`docs/125`): المستويات `ApprovalRuleProblem` / `SaveApprovalRule` / `DeleteApprovalRule` و`ApprovalLevelCount`، البوابة `ApprovalGate` (طلب معتمد يغطي المستند، أو معلّق، أو يُرسل طلب جديد بمستوياته) و`MarkApprovalUsed` داخل معاملة المستند (من `ApprovePurchaseOrder` و`CheckDiscountAllowed` / `PostSaleFromCart` و`PostCashVoucher`)، القرارات `DecideProblem` / `DecideApproval` و`CancelProblem` / `CancelApproval`، `ApprovalAlert` بعد الدخول؛ شاشة `frmApprovals`؛ `TestApprovals`. على الويب `ApprovalService` |
| `src/vba/modAttachments.bas` | المرفقات (`docs/126`): الأنواع الاثنا عشر `AttachKindOk` / `AttachKindTable` / `AttachKindKey` / `AttachKindNumber`، `AttachRecordExists`، الامتدادات `AttachExtensionOk`، الحد `AttachMaxKB` (`Settings.AttachMaxKB`)، الفحوص بترتيبها `AttachmentProblem` / `AttachDeleteProblem` / `AttachLimitProblem`، الملف بـ Base64 `AttachFileToBase64` / `AttachBase64ToFile` (`ADODB.Stream` + `MSXML`)، `SaveAttachmentData` / `SaveAttachment` / `DeleteAttachment` (تدقيق `ATTACHMENT_DELETE` بلا `FileData`) / `SaveAttachLimit`، `OpenAttachments` من أزرار المستندات؛ شاشة `frmAttachments`؛ `TestAttachments`. على الويب `AttachmentService`؛ والنقل إلى الخادم يرسل النص الطويل بأجزاء (`modSqlServer.AppendLongTexts`) |
| `src/vba/modMessages.bas` | الرسائل SMS / WhatsApp (`docs/127`): الأنواع `MsgKindOk` والقنوات `MsgChannelOk`، الجوال الدولي `MsgPhone` / `MsgCustomerPhone` (رمز الدولة من `AppCountry`)، القالب `MsgRender` و`MessageTextFor` (اسم العميل من `[@Customers]` عبر `Tr`)، الفحوص بترتيبها `MessageQueueProblem` / `MessageSendProblem` / `MessageCancelProblem` / `MessageSettingsProblem` / `MessageTemplateProblem`، `QueueMessage` / `QueueReminders`، طلب البوابة `MsgGatewayRequest` (GET / JSON / نموذج، المفتاح في `Authorization`) عبر `modHttp.HttpSend`، رابط واتساب `MsgWhatsAppLink`، `SendMessage` / `SendPendingMessages` / `CancelMessage`، `SaveMessageSettings` (تدقيق `MESSAGE_SETTINGS`، المفاتيح سرية في `modAudit.IsSecretField`) / `SaveMessageTemplate`، `OpenMessages` من أزرار فاتورة البيع وطلبية العميل؛ الشاشتان `frmMessages` و`frmMessageSettings`؛ `TestMessages`. على الويب `MessageService` |
| `src/vba/modAssembly.bas` | التجميع والتصنيع البسيط (`docs/123`): مكونات الصنف `ComponentProblem` / `SetProductComponent` / `RemoveProductComponent` (لا الصنف نفسه ولا حلقة: `BomContains`)، `BomCost` و`BuildableQty` (الرصيد الحر ÷ الكمية للقطعة)؛ أمر التجميع `AssemblyHeaderProblem` / `SaveAssemblyOrder` (الأسطر من المكونات `BuildAssemblyLines`)، `AssemblyPostProblem` / `PostAssembly` (حركات 16 بالمتوسط ثم 17 بتكلفة المكونات ÷ الكمية، مرجع `ASSEMBLY`، بلا قيد)، `AssemblyUnpostProblem` / `UnpostAssembly` (المتوسط المرجّح العكسي)، `DeleteAssembly`؛ الشاشة `frmAssembly`؛ `TestAssembly`؛ مرآة `tools/assembly_reference.py`، C# `AssemblyService` |
| `tools/gen_sql_views.py` ← `dist/sql/RetailStore_Queries.sql`، `modServerQueryData` | الاستعلامات المحفوظة عروضًا على SQL Server (5د، `docs/71`): التحويل من لغة Access، ومجموعتا `dbo` (عربي) و`en` (إنجليزي)، وجدول المعاملات `QueryParams`. `modServerQueries` ينقل الاستعلامات إلى العروض المربوطة `sv_*` عند الربط بالخادم ويعيدها |
| `tools/server_code.py` | قواعد الكود على SQL Server (5ج، `docs/70`): `see_changes` يضيف `dbSeeChanges` للوحدات المكتوبة يدويًا والمولَّدة؛ وفحص رقم السجل قبل الحفظ ومقارنات نعم/لا |
| `modAging`، `modAssets`، `modPayroll`، `modCostCenters`، `modBudget`، `modRecurring` | أعمار الديون، والأصول والإهلاك (القسط الثابت والمتناقص، وإعادة التقييم، والنقل بين مراكز التكلفة، وضريبة بيع الأصل: `docs/65`، شاشة `frmAssetChanges`)، والرواتب (والتأمينات المصرية `docs/116`: `InsuranceWage` = أجر الاشتراك المسجَّل وإلا الراتب، بين الحدين؛ النسب مع الدولة `modCountry.CountryInsuranceSql`؛ ضريبة كسب العمل المصرية `docs/117`: `AnnualSalaryTax` على `SalaryTaxBrackets` و`MonthlySalaryTax`)، ومراكز التكلفة، والموازنة، والمصروفات المتكررة |
| `modAudit` | سجل التدقيق: من أضاف أو عدّل أو حذف، والقيم قبل وبعد |
| `modCurrency` | العملات: عملة البرنامج، وأسعار العملات، والتحويل `ToBase`/`FromBase`، وحقلا العملة والمعامل في الشاشات، وختم القيود بعملة المستند |
| `modSalesReps` | المندوبين: مندوب المستند `SalesRepFor`، ومسير العمولات الشهري (إنشاء، ترحيل، إلغاء، حذف)، وصرف العمولة بسند نقدية |
| `modZatcaXml` / `modZatcaData` | ملف الفاتورة السعودية (UBL 2.1) بالصيغة القياسية، والبصمة، والتوقيع بـ OpenSSL، وقراءة الشهادة، ورمز QR بتسعة حقول، وشاشة `frmZatcaSetup` (`docs/46`) |
| `modZatcaApi` | منصة فاتورة: تسجيل الجهاز (CSR بـ OpenSSL، ورمز OTP، وفحوص الامتثال، والشهادة الفعلية)، وإرسال المستندات للتبليغ أو الاعتماد، وقراءة ردود الهيئة (`docs/47`) |
| `modEtaReceipt` | الإيصال الإلكتروني المصري: بناء الإيصال (JSON) ومعرّفه (SHA-256 لتسلسل المصلحة) وسلسلته، والدخول بحساب جهاز نقطة البيع، والإرسال ومتابعة الحالة، وشاشة `frmEtaSetup` (`docs/48`) |
| `modEtaInvoice` | الفاتورة الإلكترونية المصرية للمنشآت: المستند (1.0 موقّع أو 0.9 للتجربة)، والتوقيع عبر برنامج التوقيع الخارجي، والإرسال، والإشعار الدائن، والحالة، والإلغاء. يحوّل إليها `modEtaReceipt` كل فاتورة ضريبية (`docs/49`) |
| `modEInvoice` / `modHttp` | أساس الفاتورة الإلكترونية: حالة المستند، وسجل `EInvoiceLog`، وشاشة `frmEInvoices`، والإرسال عبر منظومة الدولة بالاسم (`Application.Run`)، وHTTPS وقراءة JSON (`docs/45`)، وتقرير المستندات `rptEInvoiceDocs` وتنبيه الإقرار `EInvoiceOpenCount` (`docs/50`) |
| `modFiscal` | الفترات المالية (`docs/54`): شاشة `frmFiscalPeriods`، وأيام كل سنة أو فترة لإقفالها (`FiscalYearStart` / `FiscalYearEnd`)، والفترات السريعة «هذه السنة / السنة الماضية»، وتقرير أرصدة أول المدة، والميزانية الافتتاحية |
| `modWarehouses` | المخازن (`docs/57`): مخزن المستخدم `CurrentWarehouseID`، ورصيد الصنف في المخزن `WarehouseStock` / `AvailableQty`، وشاشة `frmWarehouses`؛ والتحويل بين المخازن (`docs/58`): الإرسال والاستلام وإلغاء الترحيل وشاشة `frmStockTransfer`؛ وكارت الصنف وتقارير المخازن وجرد مفتوح لكل مخزن (`docs/60`)؛ والاختباران `TestWarehouses` و`TestStockReports` |
| `modStockNotes` | أذونات التسليم والاستلام (`docs/61`): المسودة، والترحيل (التسليم بمتوسط التكلفة على 1430، والاستلام بسعر الشراء على 2150)، وإلغاء الترحيل قبل الفاتورة، و`InvoiceStockNote` (يملأ سلة البيع أو الشراء ويستدعي `PostSaleFromCart` / `PostPurchaseFromCart` مع `StockNoteID`: لا حركة مخزون ثانية)، وشاشة `frmStockNote`؛ والاختبار `TestStockNotes` |
| `modSalesOrders` | طلبيات العملاء (`docs/62`): المسودة، والاعتماد الذي يحجز (`ReservedQty` يطرحه `CheckStockAvailable`)، والتجهيز، و`CreateOrderDeliveryNote` (إذن تسليم بالباقي من كل سطر)، و`OrderNoteProblem` عند ترحيل الإذن، و`SyncSalesOrder` (الحالة تتبع الأذونات داخل معاملتها)، والإلغاء والإغلاق، وشاشة `frmSalesOrder`؛ والاختبار `TestSalesOrders` |
| `modVanSales` | يوم المندوب والبيع من السيارة (`docs/63`): فتح اليوم، والتحميل والتفريغ (تحويلات)، و«العمل باسم المندوب» (متغير جلسة يجعل `CurrentWarehouseID` و`CurrentCashBoxID` و`SalesRepFor` تعطي السيارة والعهدة والمندوب)، وجرد السيارة، والإغلاق بشروطه، و`RepDaySummaryQuery`؛ وشاشة `frmRepDay`؛ والاختبار `TestRepDays` |
| `modRepRoutes` | خط السير والزيارات وحدود المندوب (`docs/64`): خطة اليوم من خط السير، وتسجيل الزيارة بنتيجة مقترحة من مستندات اليوم، و«المندوب الذي يبيع» (`SessionRepID`) وقائمة أسعاره وحد خصمه وحد ائتمان عملائه، المستعملة في `modSales` و`modPOS` و`modSalesOrders`؛ وشاشة `frmRepVisits`؛ والاختبار `TestRepRoutes` |
| `modStockDocs` | سندات الصرف والاستلام المخزني (`docs/59`): جهات `StockParties` (حسابها أو حساب نوعها)، والمسودة، والترحيل (الصرف بمتوسط التكلفة، والاستلام بتكلفته ويعيد حساب المتوسط)، وإلغاء الترحيل، والحذف، وشاشة `frmStockDocument`؛ والاختبار `TestStockDocs` |
| `modOpening` | أرصدة بداية التشغيل: تاريخ بدء التشغيل، وشاشة `frmOpeningBalances` بأقسامها، ورصيد حساب إجمالي الأرصدة الافتتاحية 3900 حسب المصدر (`docs/52`)، والرصيد الافتتاحي للمخزون: الإدخال الجماعي والاستيراد من Excel والترحيل (`docs/53`) |
| `modCountry` | دولة التشغيل (السعودية أو مصر): العملة والضريبة والرقم الضريبي وعنوان المستند، وتغيير الدولة قبل أول عملية فقط (`docs/44`) |
| `modEnglishNames` | شاشة الأسماء الإنجليزية `frmEnglishNames`: الأسماء الناقصة من كل الجداول، واقتراح `Transliterate` (نسخته بـ Python `tools/translit.py`)، وحفظ مع سجل التدقيق (`docs/42`) |
| `modLang`، `modLangData1..n` (مولَّدة) | لغة الواجهة: `Tr` يترجم النص بالقاموس، و`UiAlign` و`MSG_RTL` للاتجاه، و`SetInterfaceLanguage` يختار لغة ملف الواجهة |
| `modTestAll` | `RunAllTests`: كل اختبارات Access بملخص واحد |

## 5) لماذا Python؟
- **التعريف في مكان واحد:** الجدول يُكتب مرة في `schema.py`، ومنه يُولَّد كود الإنشاء، والوثائق، وقاعدة SQLite للاختبار.
- **الاختبار بدون Access:** المنطق المحاسبي والمخزني مكرر في Python (`tools/sim.py` وملفات `*_reference.py`) ويُختبر على SQLite. استعلامات Access تُشغَّل على SQLite بعد ترجمتها (`tests/access_sqlite.py`).
- **تنفيذ VBA فعليًا:** بعض الوحدات الحسابية تُشغَّل في LibreOffice Basic عبر `tests/vba_harness.py`، مثل SHA-256 وQR وأعمار الديون وجدول المصروفات المتكررة.
- **حد هذه الاختبارات:** لا شيء يُترجم داخل Access هنا. أخطاء Access الحقيقية تُكتشف عند البناء على Windows، وتتحول كل واحدة منها إلى قاعدة في [04-Workflow.md](04-Workflow.md) وإلى اختبار يمنع تكرارها.

## 6) نسخة الويب (الخطة 6، `docs/76`)
- **حل .NET 10 في `web/`**، بجانب Access لا بدلًا منه حتى الآن. الاثنان يعملان على **نفس قاعدة SQL Server** (الخطة 5).
- **المصدر الواحد نفسه:** `tools/gen_web.py` يكتب كيانات C# ونموذج EF Core والبيانات الأساسية وشاشات البيانات وأسماء الحقول من `schema.py` و`forms.py` و`relations.py`، في مجلدات `Generated`. لا تُعدَّل باليد.
- **المشاريع:**
  - `RetailStore.Domain`: القواعد بلا قاعدة بيانات (كلمة المرور، والبلد، والترجمة، وتخطيط القيود).
  - `RetailStore.Data`: الخدمات على الجداول نفسها (الدخول، والصلاحيات، وشاشات البيانات، والقيود، وسجل التدقيق).
  - `RetailStore.UI`: الشاشات، ويستعملها برنامج MAUI لاحقًا.
  - `RetailStore.UI.Kit`: نظام التصميم المشترك بين الويب ونقطة البيع على Windows وتطبيق المندوب (الثيم، والمكونات المشتركة، وخدمات اللغة والعملة والاختصارات، و`erp.css` / `erp.js`، وخط Cairo)، يعتمد على `RetailStore.Domain` وMudBlazor فقط، لا على قاعدة البيانات (`docs/ui-inventory.md` القسمان 17 و18).
  - `RetailStore.AppPreview`: مضيف للتطوير فقط يعرض شاشات نقطة البيع أو تطبيق المندوب في المتصفح (لا يُسلَّم).
  - `RetailStore.PosApp` و`RetailStore.Pos` (`docs/83`): نقطة البيع على Windows. مكتبة شاشات Razor ومنطق البيع بلا اتصال (ملف SQLite على الجهاز فيه صورة البيانات والمستخدمون للدخول بلا اتصال وفواتير الجهاز، وإرسال كل فاتورة مرة واحدة بـ `ClientRef` ورقم الجهاز `POS1-000001`)، وطريقان إلى البيانات: قاعدة محلية مباشرة (`DirectBackend` بخدمات `RetailStore.Data`) أو خادم بعيد بالـ API (`ApiBackend`، `/api/v1/pos`)، يختارهما مدير النظام في «إعدادات قاعدة البيانات»؛ والمرتجع وسند القبض وتصفية الكاشير (`docs/86`) تُحفظ في البرنامج فورًا بـ `ClientRef` لا يتكرر، وباركود الميزان (`modScale` في Access و`ScaleBarcode` في C#)؛ وبرنامج Windows بـ MAUI Blazor Hybrid (`WindowsPlatform`: DPAPI والطابعة RAW) في `RetailStore.Windows.slnx` وحده.
  - `RetailStore.RepApp` و`RetailStore.App` (`docs/78`): تطبيق المندوب. مكتبة شاشات Razor ومنطق العمل بلا إنترنت (ملف SQLite على الجوال، وصندوق إرسال، ومزامنة بالـ API فقط، لا اتصال بالقاعدة)، وتطبيق Android بـ MAUI Blazor Hybrid في `RetailStore.Mobile.slnx` وحده.
  - `RetailStore.Web`: الموقع.
- **Access يبقى للمكتب (`docs/84`):** الموقع والأجهزة يتركون القيود والفاتورة الإلكترونية لـ Access. جهاز Access واحد (`Settings.OfficeSyncComputer`) يشغّل «مهام المكتب» (`modOfficeSync.RunOfficeSync`) من مؤقت لوحة التحكم كل `OfficeSyncMinutes` دقيقة: `SyncJournal` ثم إرسال الفواتير المعلّقة ومتابعتها، بسجل `OfficeSyncLog`. والموقع ينبّه المدير إن توقفت (`OfficeSyncRules`).
  - `RetailStore.Tests`: xUnit.
- **الفاتورة الإلكترونية بـ C# وخدمة مهام المكتب (`docs/85`):** `RetailStore.Domain/EInvoicing` (`ZatcaDocument`، `EtaDocument`، `ZatcaReplies`) = `modZatcaXml` و`modZatcaApi` و`modEtaReceipt` و`modEtaInvoice` بلا قاعدة بيانات، والتوقيع بمفتاح الجهاز بـ .NET؛ و`EInvoiceService` (`RetailStore.Data`) = `modEInvoice` بحقوله وسلسلته (`Settings.LastInvoiceHash` / `EtaLastUUID` بقفل داخل معاملة) وسجله `EInvoiceLog`؛ و`OfficeSyncService` = `RunOfficeSync`؛ و`RetailStore.OfficeService` خدمة Windows (Worker) تعمل حين يكون اسمها (`SERVICE-` + اسم الجهاز) في `Settings.OfficeSyncComputer`. تُقارن مخرجاتها بمراجع Python (`tools/gen_web_einvoice.py` → `EInvoiceVectors.g.cs`).
- **كل قاعدة في الويب لها أصل في VBA** وتتبعه: نفس الفحوص بالترتيب نفسه، ونفس الرسائل العربية، ونفس صفوف سجل التدقيق.
- **منطق القيود:** `JournalPlanner` (C#) يطابق `SyncJournal`، والأسطر من عروض `qryJournal*` على الخادم (`docs/71`). يُتحقق منه بمقارنته بمرجع Python على عمليات الاختبار.
- **الـ API (`docs/77`):** REST تحت `/api/v1` في `RetailStore.Web/Api`، بدخول JWT (`ApiTokens`) بجانب كوكي الشاشات. كل طلب يمر بـ `ApiUserFilter` (المستخدم نشط، وبصمة كلمة مروره في الرمز) و`PermissionFilter` (صلاحية `ApiPermission` لكل عملية: `.Needs(...)`)، وعمليات المندوب بـ `RepFilter` (المندوب المرتبط بالمستخدم). العمليات تستعمل خدمات `RetailStore.Data` نفسها (`DataScreenService`، و`RepService` = نسخة `modRepRoutes` و`modSalesOrders` و`modPriceLists`). الأخطاء Problem Details، والتوثيق OpenAPI في `/api/openapi/v1.json` وصفحة `/api/docs`.
- **المبيعات (`docs/79`):** `SalesService` (`RetailStore.Data`) = `PostSaleFromCart` و`PostCustomerPayment` بالفحوص والرسائل نفسها، ومعه في `RetailStore.Domain/Sales` محرك الفاتورة (`InvoiceCalculator` = `CalcRun`)، ورمز QR (`ZatcaQr`)، وأعمار الديون (`CustomerAging`). يكتب الفاتورة والسند كما يكتبهما Access، ويترك القيد لـ `SyncJournal` والإرسال للهيئة لـ `modEInvoice`. الشاشات في `RetailStore.UI/Pages/Sales` (`WorkPages` = الشاشات غير شاشات البيانات، بصلاحية شاشة Access)، والـ API في `SalesApi.cs`.
- **المشتريات والمخزون (`docs/80`):** `PurchaseService` = `PostPurchaseFromCart` (بلا إذن استلام) و`PostSupplierPayment`، و`StockService` = رصيد المخازن (`AvailableQty` و`ReservedQty`) وكارت الصنف (`ItemCardQuery`) والتحويل بين المخازن (`modWarehouses`) بالفحوص والرسائل والتدقيق نفسها. يستعملان دوال `SalesService` المشتركة (`ApplyStockMovementAsync`، و`CheckStockAsync`، و`CashBoxForAsync`). الشاشات في `RetailStore.UI/Pages/Purchases` و`Pages/Stock`، والـ API في `PurchaseApi.cs` و`StockApi.cs`.
- **الخزينة والبنوك والمحاسبة (`docs/81`):** `TreasuryService` = حركات `qryCashMovements` كلها وأرصدة الصناديق وحركتها، وأمناء الصناديق (`CanUseBox`)، وسندات النقدية (`PostCashVoucher`) واستلام التحويل وإلغاؤه، وأرصدة البنوك من القيود والحركات البنكية (`modBank`) ثم تحديث القيود؛ `AccountingService` = القيود، وكشف الحساب (`AccountStatementQuery`)، وميزان المراجعة، وقائمة الدخل والميزانية بصفوف استعلاماتها وفترة المقارنة (`SetComparePeriod`)؛ `DashboardService` = `DashboardQuery` و`ProfitQuery`. الشاشات في `RetailStore.UI/Pages/Treasury` و`Pages/Accounting` ولوحة التحكم في `Home.razor`، والـ API في `TreasuryApi.cs`. قاعدة SQLite للتجربة تُبنى بمستويات شجرة الحسابات.
- **المؤشرات المالية ومركز التقارير (`docs/82`):** `IndicatorsService` = `modIndicators` (`FinancialIndicatorsQuery` من سطور القيود، بعد `SyncJournal`، تُحفظ 10 دقائق)؛ `ReportService` = `modScreens.PrepareReport` فوق الاستعلامات المحفوظة (`Reports/SavedQueryRunner`: عروض SQL Server من `docs/71` بمعاملات `dbo.QueryParams` في معاملة تُلغى، أو عروض SQLite بنص Access ودواله)، وأعمدة كل تقرير من `reports_catalog` مولَّدة في `Generated/Reports.g.cs` (`tools/gen_web_reports.py`). قاعدة SQLite للتجربة تحمل الاستعلامات المحفوظة عروضًا والمبالغ `NUMERIC`، فتحديث القيود يعمل عليها. الصفحة `Pages/Reports/ReportsPage.razor`، والـ API في `ReportsApi.cs`.

- **التسليم والاستضافة (`docs/88`):** استضافة Windows مشتركة فيها SQL Server، والرفع بـ FTP بـ `tools/deploy_web.py` (`appsettings.Production.json` يُكتب عند النشر فقط، و`app_offline.htm` أثناء الرفع، و`App_Data` على الخادم لا يُمس)؛ الموقع يحفظ مفاتيح حماية الدخول في `App_Data/keys`، و`GET /health` لفحص التثبيت. سر التفعيل الحقيقي في `release/license-secret.txt` وحزمة التسليم `release/RetailStore/` (`tools/release.py`)، خارج المستودع، و`MakeAccde.vbs` يصنع ACCDE.

## 7) المراجع المولَّدة (تتحدث تلقائيًا)
| الملف | المحتوى |
|---|---|
| `docs/02-Tables-Reference.md` | كل جدول وحقل وقاعدة وفهرس |
| `docs/03-Relationships-Reference.md` | كل العلاقات ومخطط ER |
| `docs/04-Queries-Reference.md` | كل الاستعلامات |
| `docs/dev/Screens-Index.md` | كل الشاشات، ومن أين تُفتح، وجدولها، وصلاحيتها |
