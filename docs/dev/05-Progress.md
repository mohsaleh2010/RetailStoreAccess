# حالة العمل والتسليم (اقرأه أولًا في كل جلسة جديدة)

هذا الملف **يُحدَّث بعد كل عملية**: ميزة، أو إصلاح، أو موافقة. منه تعرف أي جلسة جديدة، على أي جهاز وبأي أداة، أين توقّف العمل وما الخطوة التالية، دون الرجوع إلى المحادثات السابقة.

- الإعداد على جهازك مع Claude Code CLI: [../00-Claude-CLI.md](../00-Claude-CLI.md).
- القواعد الكاملة: [../../AGENTS.md](../../AGENTS.md)، ثم `docs/dev/01..04`.
- حالة كل ميزة: جدول «مراحل التنفيذ» في [../../README.md](../../README.md).
- الخطة الجارية بتفاصيلها: [../51-Plan-Opening-Warehouses-Treasury-Reps-SQL-Web.md](../51-Plan-Opening-Warehouses-Treasury-Reps-SQL-Web.md)، وفي آخره «سجل التنفيذ».

## 1) أين نحن الآن
| البند | القيمة |
|---|---|
| فرع العمل | `claude/cool-meitner-ty86lo` (فرع هذه الجلسة، بدأ من `claude/gifted-cray-56ahux` وفيه كل الشغل) |
| مكان العمل | **السحابة (claude.ai/code)** بطلب صاحب المشروع، حتى يبلغ بالنقل إلى جهازه. ملفات Markdown تُحدَّث بعد كل عملية في الحالتين |
| آخر عملية | **الوحدة 16 من `docs/69`: الرسائل SMS / WhatsApp** (`docs/127`، 2026-12-17): رسالة للعميل بفاتورة البيع، أو تذكير بالسداد (وتذكير كل المدينين)، أو جاهزية الطلبية، أو نص حر، بقوالب برموز ورقم الجوال الدولي؛ تُرسل برسالة نصية عبر بوابة HTTPS أو بواتساب (رابط المحادثة أو بوابة) بحالات الانتظار والإرسال والفشل والإلغاء، ومفاتيح البوابات سرية؛ شاشة «الرسائل» وإعداداتها وأزرارها على فاتورة البيع وطلبية العميل، وتقرير؛ في Access والويب والـ API. وقبلها الموافقة على الوحدة 17 (المرفقات) |
| بانتظار موافقة صاحب المشروع | **الرسائل SMS / WhatsApp** (`docs/127`)؛ وكل ما قبلها تمت الموافقة عليه |
| الخطوة التالية | بعد الموافقة على الرسائل: **الوحدة 21 من `docs/69`: بوابة العميل والمورد** (`docs/128`)، ثم 20، 19 (`docs/69` القسم 4)؛ والتسليم `docs/88` يبقى على جهاز صاحب المشروع |
| الاختبارات | بعد الرسائل (2026-12-17): 2186 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 288 ناجحة. بعد المرفقات (2026-12-12): 2161 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 286 ناجحة. بعد سير الاعتماد (2026-12-12): 2136 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 284 ناجحة. بعد الموارد البشرية (2026-12-12): 2115 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 281 ناجحة. بعد التجميع والتصنيع (2026-12-12): 2089 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 278 ناجحة. بعد تكاليف الاستيراد (2026-12-12): 2068 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 275 ناجحة. بعد التشغيلات (2026-12-12): 2046 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 273 ناجحة. بعد المقاسات والألوان (2026-12-12): 2022 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 270 ناجحة. بعد الأرقام التسلسلية (2026-12-11): 2000 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 268 ناجحة. بعد نقاط الولاء (2026-12-11): 1972 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 265 ناجحة. بعد ضريبة كسب العمل (2026-12-11): 1950 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 261 ناجحة. بعد التأمينات المصرية (2026-12-11): 1939 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 260 ناجحة. بعد إصلاح حزم NuGet (2026-12-11): 1907 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet build` بلا أعلام إضافية نظيف، و`dotnet test` في `web`: xUnit 255 ناجحة. بعد العروض والخصومات (2026-12-11): 1904 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 255 ناجحة (البناء بـ `-p:NuGetAudit=false`: تنبيهان أمنيان جديدان NU1903 على حزمتين غير مباشرتين `Microsoft.Extensions.Validation` 10.0.13 و`Microsoft.Bcl.Cryptography` 10.0.2 يوقفان البناء العادي، مهمة منفصلة). بعد رسم المبيعات (2026-12-10): 1880 اختبار Python: كلها ناجحة و14 متخطّاة (بـ `RETAIL_SKIP_DOTNET=1`)، و`dotnet test` في `web`: xUnit 249 ناجحة. بعد 8ل-ب (2026-12-10): 1867 اختبار Python: كلها ناجحة و13 متخطّاة (و`dotnet test` شُغّل داخل `test_web`)، و`dotnet test` في `web`: xUnit 248 ناجحة. بعد 8م (2026-12-10): 1857 اختبار Python: كلها ناجحة و13 متخطّاة (و`dotnet test` شُغّل داخل `test_web`)، و`dotnet test` في `web`: xUnit 244 ناجحة. قبلها بعد 8ل: 1855 Python و243 xUnit. بعد 8ل (2026-12-10): 1855 اختبار Python: كلها ناجحة و13 متخطّاة (و`dotnet test` شُغّل داخل `test_web`)، و`dotnet test` في `web`: xUnit 243 ناجحة |
| آخر وثيقة | `docs/127-Messages.md` (الرسائل)، فالتالية `docs/128-...md` |
| آخر صف في جدول التثبيت في `README.md` | 119 |

## 2) ترتيب الخطة 51
| الخطة | المراحل | الحالة |
|---|---|---|
| 1: أرصدة أول المدة والسنة المالية | 1أ، 1ب، 1ج | ✅ تمت الموافقة |
| 3: الخزائن ويومية الصندوق | 3أ، 3ب | ✅ تمت الموافقة |
| 2: المخازن المتعددة | 2أ، 2ب، 2ج، 2د، 2هـ | ✅ تمت الموافقة |
| 4: المندوبون والتوزيع | 4أ، 4ب | ✅ تمت الموافقة |
| | **4ج** خط السير والزيارات، وحدود المندوب، والتقارير | ✅ تمت الموافقة |
| | **4د** تطبيق المندوب على Android (`docs/78`) | ✅ تمت الموافقة |
| 5: SQL Server | **5أ** سكربت القاعدة | ✅ تمت الموافقة |
| | **5ب** نقل البيانات والمطابقة والاتصال | ✅ تمت الموافقة |
| | **5ج** الكود كاملًا على الخادم | ✅ تمت الموافقة |
| | **5د** الاستعلامات والتقارير على الخادم | ✅ تمت الموافقة |
| 6: Blazor للويب وMAUI Blazor Hybrid لـ Windows وAndroid وiOS، والـ APIs | **6أ** الأساس (`docs/76`) | ✅ تمت الموافقة |
| | **6ب** الـ APIs (`docs/77`) | ✅ تمت الموافقة |
| | **6ج** المبيعات ونقطة البيع على الويب (`docs/79`) | ✅ تمت الموافقة |
| | **6د** المشتريات والمخزون والمخازن على الويب (`docs/80`) | ✅ تمت الموافقة |
| | **6هـ** الخزينة والبنوك والمحاسبة والتقارير ولوحة التحكم على الويب (`docs/81`) | ✅ تمت الموافقة |
| | **6و** المؤشرات المالية ومركز التقارير على الويب (`docs/82`) | ✅ تمت الموافقة |
| | **6ز** نقطة البيع على Windows بلا إنترنت، بشاشة إعدادات القاعدة للمدير (`docs/83`) | ✅ تمت الموافقة |
| | **6ح** إبقاء Access للمكتب (مهام المكتب)، وiOS عند الطلب (`docs/84`) | ✅ تمت الموافقة |
| 7: ما بعد الخطة 6 | **7أ** الفاتورة الإلكترونية بـ C# وخدمة مهام المكتب (`docs/85`) | ✅ تمت الموافقة |
| | **7ب** إكمال برنامج Windows (`docs/86`) | ✅ تمت الموافقة |
| | **7ج** إكمال الويب وتطبيق المندوب (`docs/87`) | ✅ تمت الموافقة |
| | **7د** التجهيز للتسليم (`docs/88`) | ✅ تمت الموافقة |

### ما نُفّذ في 4ج (التفاصيل في `docs/64`)
- **خط السير والزيارات:** أيام زيارة كل عميل، وخطة زيارات يومية للمندوب، وتسجيل الزيارة ونتيجتها: طلبية، أو بيع، أو تحصيل، أو لا شيء.
- **حدود المندوب:** حد ائتمان وخصم مسموح لكل مندوب، وأسعار خاصة بقائمة أسعار المندوب.
- **التقارير:** رصيد سيارة كل مندوب، والتسوية اليومية، والطلبيات المعلّقة، وتنفيذ خط السير، والمبيعات والتحصيل لكل مندوب.
- **التقارير الجديدة:** `ROUTE_EXECUTION` و`REP_VISITS` و`REP_VAN_STOCK`. ويُعاد استعمال `REP_DAYS` (التسوية اليومية) و`PENDING_ORDERS` (الطلبيات المعلّقة) و`REP_PERFORMANCE` (المبيعات والتحصيل لكل مندوب).
- **أكّده صاحب المشروع:** حد ائتمان المندوب = مجموع الأرصدة الموجبة لعملائه المسندين له (`Customers.SalesRepID`) + المتبقي من الفاتورة الجديدة.

## 3) دورة كل عملية (قواعد صاحب المشروع)
0. **الرد على صاحب المشروع بالعامية المصرية**، مكتوب من اليمين للشمال: كل سطر يبدأ بكلام عربي، والكود والمسارات جوه الجملة أو في كتلة كود. الوثائق `docs/NN-*.md` تفضل بالفصحى.
1. **ميزة واحدة في كل مرة**، باتباع «Adding a feature» في `AGENTS.md`.
2. `python3 tools/generate.py` ثم `python3 -m unittest discover -s tests` حتى تنجح كلها.
3. **التوثيق مع كل عملية:**
   - وثيقة الميزة `docs/NN-Name.md`؛
   - صف الميزة في `README.md` بحالة «✅ بانتظار الموافقة»، وصف في جدول التثبيت؛
   - صف في «سجل التنفيذ» في آخر `docs/51-...md`؛
   - `AGENTS.md` (خريطة المستودع وسطر الحالة) و`docs/dev/01` و`docs/dev/02` عند جدول أو وحدة أو قاعدة جديدة؛
   - **هذا الملف:** القسم 1، وسطر في القسم 5.
4. commit برسالة إنجليزية واضحة، ثم `git push -u origin <الفرع>`. لا Pull Request إلا بطلب.
5. **تقرير بالعربية من ثلاثة أجزاء:**
   1. ما الذي عُمل، والمشكلات وحلّها؛
   2. الوحدات التي تُستورد أو تُستبدل، وأوامر `Build*` بالترتيب؛
   3. طريقة الاختبار: إجراء `Test*` داخل Access وخطوات يدوية.

   ثم **التوقف حتى الموافقة.**

   **في آخر كل مهمة:** تذكير صاحب المشروع بتنفيذ `/clear`، ثم إعطاؤه البرومبت الصحيح للمهمة التالية في كتلة كود، مكتوبًا بحيث تبدأ منه جلسة جديدة وحدها. **يبدأ البرومبت بكلمات عادية («تابع الخطة …»)، لا بـ `/continue`:** تطبيق Claude على السحابة يفهم `/continue` استئنافًا لجلسة طرفية ويرفضه («Terminal sessions can only be resumed in a Local environment»).
6. **عند الموافقة («موافق»):**
   - تغيير الحالة إلى «✅ تمت الموافقة» في `README.md` وفي سجل التنفيذ في `docs/51`؛
   - تحديث هذا الملف؛
   - commit بعنوان `Mark phase X approved` ثم push؛
   - ثم بدء المرحلة التالية.

## 4) ملاحظات فنية تهم المرحلة التالية
- **الويب (`docs/76`):**
  - الكود في `web/`، والمولَّد منه في مجلدات `Generated` يكتبه `tools/gen_web.py`. شاشة بيانات جديدة = سطر في `gen_web.WEB_SCREENS` وصفحة في `RetailStore.UI/Pages`.
  - نصوص الويب وحده في `tools/i18n_web.py`.
  - **الدفعة 8.0:** أقسام شاشة البيانات وتبويباتها ووضعها (نافذة / صفحة) واسم سجلها سطر في `gen_web.WEB_FORM_LAYOUT` (كل حقل في قسم واحد، والمولّد يرفض غير ذلك، وفحص الترجمة يقرأ نصوصه). شاشة `SINGLE` (سجل واحد) تُعرض بالقالب E. لا `AutoFocus` في نافذة: أول حقل يأخذ التركيز بـ `erp.focusFirstField`. صفحة جديدة = سطر في `WorkPages` بوصفها (`Subtitle`، تظهر في صفحة القسم). في السحابة يُثبَّت .NET بـ `apt-get install -y dotnet-sdk-10.0` إن لم يوجد (سكربت dot.net محجوب).
  - `tests/test_web.py` يبني الحل ويشغّل xUnit إذا وُجد `dotnet`. في السحابة: `.NET SDK 10` مثبت في `/usr/lib/dotnet`، وNuGet متاح.
  - التشغيل: `cd web/src/RetailStore.Web && dotnet run`، بقاعدة SQLite للتجربة في `App_Data`. اختبار الواجهة يدويًا بـ Playwright (Chromium مثبت).
  - **الـ API (`docs/77`)** داخل `RetailStore.Web/Api`: كل عملية بـ `.Needs("صلاحية")` و`.WithSummary`، ومنطقها خدمة في `RetailStore.Data` (عمل المندوب في `RepService`). اختباراتها على الموقع الحقيقي في `ApiTests.cs` (`WebApplicationFactory`). الصفحة `/api/docs`.
  - **تطبيق المندوب (`docs/78`):** `RetailStore.RepApp` (الشاشات والمنطق بلا إنترنت، لا يصل إلى القاعدة) و`RetailStore.App` (Android، في `RetailStore.Mobile.slnx` وحده). عملية جديدة يسجلها الجوال بلا إنترنت = نوع في صندوق الإرسال (`OutboxKinds`) يُرسله `SyncService`، ويجب أن يكون إرسالها مرتين آمنًا. المزامنة صورة كاملة (`GET /rep/sync`) لا «ما تغيّر»: بيانات المندوب صغيرة. عمليات الفاتورة والتحصيل صارت في الـ API (6ج، `docs/79`)، ويبقى ربطها بالتطبيق وصندوق الإرسال.
  - **المشتريات والمخزون على الويب (`docs/80`):** `PurchaseService` (`PostPurchaseFromCart` / `PostSupplierPayment`) و`StockService` (رصيد المخازن، وكارت الصنف، والتحويلات) بفحوص VBA ورسائلها وترتيبها (`test_web` يقارنها). الدوال المشتركة في `SalesService` صارت `internal` (`CheckStockAsync`، و`CurrencyProblemAsync`، و`Clip`، و`Name`، و`IsBaseUnit`). أي ملف `*Api.cs` جديد يدخل تلقائيًا في فحص الصلاحيات في `test_web`، ويتغير عدد العمليات في `ApiTests.The_OpenAPI_document_lists_every_operation_with_its_permission`.
  - **المؤشرات ومركز التقارير على الويب (`docs/82`):** التقرير لا يُكتب من جديد: `ReportService` يشغّل استعلام Access المحفوظ (`SavedQueryRunner`) بتصميم `reports_catalog` المولَّد (`tools/gen_web_reports.py` يترجم تعبيرات الأعمدة ويرفض غير المعروف). على SQLite الاستعلامات عروض (`SavedQueries.g.cs`) بدوال `tests/access_sqlite.py`، والمبالغ `NUMERIC`، فـ `SyncJournal` يعمل على قاعدة التجربة. معامل جديد يضبطه المركز يدخل `WebParams`. قاعدة تجربة قديمة في `App_Data` تُحذف لتُبنى بالمبالغ الرقمية. **في سكربت Playwright** زر «تسجيل الخروج» في الشريط العلوي زر submit أيضًا: حدّد زر النموذج بعينه.
  - **الخزينة والمحاسبة على الويب (`docs/81`):** `TreasuryService` (`qryCashMovements` بفروعها كلها في `CashMovesAsync`؛ فرع جديد في الاستعلام يُضاف هنا، و`test_web` يتحقق أن كل `MoveType` مقروء)، و`AccountingService` (الكشف والميزان والقوائم من `JournalLines`)، و`DashboardService`. الحركة البنكية تحدّث القيود بعدها (`JournalService`، يحتاج عروض SQL Server؛ على SQLite رسالة فقط). `/dashboard` في الـ API لكل مستخدم (مثل `/me`)، والمبالغ بصلاحية `DASHBOARD_FINANCIAL`. `DbSetup` يبني مستويات شجرة الحسابات لقاعدة التجربة. في اختبار رسائل C# احذف التعليقات قبل البحث عن النصوص العربية (التعليقات تقتبس نصوصًا بعلامات تنصيص).
  - **المبيعات على الويب (`docs/79`):** `SalesService` نسخة `PostSaleFromCart` و`PostCustomerPayment` بالفحوص والرسائل وترتيبها (`test_web` يقارنها بـ VBA). السؤال = `SaveStatus.NeedsConfirmation` (وفي الـ API `409 confirm`). شاشة ويب ليست شاشة بيانات = سطر في `WorkPages` بنموذج Access الذي يفتحها. الويب لا يبني القيود ولا يرسل للهيئة: Access يفعل ذلك. حالات `tools/pricing.py` ورموز QR تصل إلى xUnit عبر `Vectors.g.cs`.
  - **بناء Android في السحابة:** `dotnet workload install maui-android` ثم `dotnet workload update` (بدونه يقول البناء إن الأداة غير مثبتة)، ثم ترجمة C# لـ Android بمجلد SDK وهمي فيه ملفات فارغة (`-t:Compile -p:AndroidSdkDirectory=...`). أما ملف APK فيحتاج Android SDK من Google (محجوب هنا): على جهاز صاحب المشروع.
  - **معاينة شاشات التطبيق في المتصفح:** مضيف Blazor Server صغير مؤقت يعرض `RetailStore.RepApp.Routes` (مع `AddAdditionalAssemblies`، وبيئة Development لملفات CSS) والموقع على منفذ آخر بقاعدة SQLite مهيأة، ثم Playwright بعرض جوال.
  - **احفظ العمل مبكرًا:** حاوية السحابة قد تُستبدل أثناء العمل فيضيع ما لم يُدفع. ادفع (commit + push) بعد أول نسخة ناجحة من كل ميزة.
  - **حاوية جديدة:** إن فشل استيراد `cryptography` (خطأ `PanicException` في اختبارات ZATCA) فثبّته: `python3 -m pip install --break-system-packages --ignore-installed cryptography`.
- **إكمال الويب (`docs/87`):** مستند يعمله المستخدم مندوبًا في يومه يحمل `ActingUser.RepDay` (السيارة والصندوق والمندوب)، وكل كود يختار مخزن البيع أو صندوقه أو مندوبه يقرؤه أولًا. فاتورة المندوب وتحصيله يُحفظان في البرنامج فورًا بـ `ClientRef`، ولا يدخلان صندوق الإرسال. التسوية البنكية تقرأ سطور حساب البنك في القيود (حدّث القيود أولًا). **في اختبارات xUnit** قاعدة SQLite في الذاكرة اتصال واحد: لا تُرسل طلبين للخادم في وقت واحد (لا `_ = SyncAsync()` في مسار يُختبر).
- **برنامج Windows (`docs/86`):** مستند يُحفظ في البرنامج من الجهاز يحمل `ClientRef` (فهرس لا يتكرر) ويُفحص في `PosService.PostDevice*Async` قبل خدمته؛ `PosUser.ReturnProblem` / `PaymentProblem` / `ClosingProblem` تقرر ظهور الشاشات؛ التصفية ترسل فواتير الكاشير أولًا. **شاشة الإعدادات `frmSettings` لا تتسع لحقل جديد** (اختبار ملاءمة الشاشة)؛ إعدادات الميزان في `frmLabelSettings`.
- **الشاشة الرئيسية `frmMain` لا تتسع لعنصر جديد في القائمة الجانبية** (اختبار ملاءمة شاشة اللابتوب). الشاشات الجديدة تُفتح من بطاقات «المحاسبة والمالية» (`HUB_TILES` في `tools/forms_accounting.py`) أو من أزرار شاشة المندوبين.
- **صفوف الأزرار ممتلئة** في شاشات: العملاء (الأزرار الإضافية)، ونقطة البيع، والمخزون.
- **اختبارات بنص محدد تتغير عمدًا مع كل جدول أو شاشة:** عدد العلاقات في `tests/test_relations.py` (الآن 231)، وقائمة شاشات المستندات في `tests/test_permissions.py`، والتقارير المستثناة من البيانات التجريبية في `tests/test_demo.py`.
- **مفاتيح الترجمة الناقصة:**
  ```
  python3 -c "import sys; sys.path.insert(0,'tools'); import i18n,i18n_en; print(sorted(i18n.keys()-set(i18n_en.EN)))"
  ```
  النص الإنجليزي ASCII فقط، وبلا `« » " ' [ ] ; | & = < >`.
- **مندوب الجلسة:** `SalesRepFor` تعيد مندوب اليوم أثناء «العمل باسم المندوب» (`modVanSales`)، و`SessionRepID` (`modRepRoutes`) هو «المندوب الذي يبيع» لحدوده.
- **بطاقات «المحاسبة والمالية» صارت 26** (7 صفوف). بطاقة جديدة أخرى تحتاج التأكد من ملاءمة الشاشة.
- **الأصول الثابتة (`docs/65`):** قيمة الأصل = التكلفة + `AssetRevaluations.ValueChange`؛ إعادة التقييم والنقل يُحذفان من الأخير؛ سطر الإهلاك يحفظ مركزه (`AssetDepreciations.DepCenter`).
- **SQL Server على الخادم (`docs/70`):** كل `Execute` وكل Recordset قابل للتعديل بالخيار `dbSeeChanges` (`tools/server_code.see_changes`، وتطبّقه المولّدات على الوحدات المولَّدة)؛ رقم السجل بعد `Update`؛ نعم/لا بـ `<> 0`. `test_server_code` يفحصها في كل الوحدات.
- **الوحدات المتعددة (`docs/72`):** سطر البيع / الشراء / المرتجع بوحدته (`UnitID` فارغ = الوحدة الصغرى، `UnitFactor`)؛ المخزون = الكمية × العدد، و`UnitCost` لسطر البيع = تكلفة الحبة × العدد. أي كود جديد يقرأ كمية سطر كرصيد يضربها في `UnitFactor`. الطلبيات والأذونات والتحويل والجرد ما زالت بالحبة.
- **أوامر الشراء (`docs/74`):** إذن الاستلام من أمر شراء يحمل `PurchaseOrderID` و`PurchaseOrderLineID`، وكل ترحيل أو إلغاء ترحيل أو فوترة له يستدعي `SyncPurchaseOrder`. «تحت الطلب» = باقي الأوامر المعتمدة (`qryOnOrderStock.OpenQty`). جدول `Employees` قريب من حد الفهارس: حقل «سجّله» الجديد يدخل `relations.UNENFORCED`. **بطاقات «المحاسبة والمالية» لا تتسع لبطاقة 27** (اختبار ملاءمة الشاشة)، فالشاشة تُفتح من شاشة المخزون.
- **عروض الأسعار (`docs/75`):** فاتورة من مستند سابق تمر بـ `PostSaleFromCart` بوسيطه (`StockNoteID` / `QuotationID`)، وحالة المستند تُكتب داخل معاملة الفاتورة. «منتهي» تُحسب ولا تُخزَّن (`QuotationStateFor`). الشاشة تُفتح من زر في شاشة الطلبيات. قائمة طويلة يولّدها Python في VBA تُقسَّم بـ `gen_relations.chunks` (حد 24 سطر متابعة).
- **قوائم الأسعار (`docs/73`):** سعر سطر بيع جديد لعميل يأتي من `UnitSalePrice(..., CustomerID)` أو `CustomerPrice` (`modPriceLists`)، ويُقبل سعر القائمة بـ `IsCustomerListPrice` دون صلاحية تعديل السعر. سلة نقطة البيع تحفظ سعر البرنامج في `ListPrice` لإعادة التسعير عند تغيير العميل.
- **الاستعلامات على الخادم (`docs/71`):** كل استعلام جديد في `tools/queries.py` يصير عرضًا على الخادم تلقائيًا. دالة Access جديدة فيه تحتاج تحويلها في `gen_sql_views._call` (المولّد يرفض غيرها). معاملات الاستعلامات تُضبط بـ `SetPeriod` / `SetQueryParam(s)` / `RemoveQueryParams` فقط، لا بـ `TempVars.Add`.
- **SQL Server حقيقي للاختبار في السحابة:** `dockerd` ثم `docker run ... mcr.microsoft.com/mssql/server:2022-latest` و`pip install pymssql`، ثم `export RETAIL_SQLSERVER="127.0.0.1;sa;كلمة المرور"` (التفاصيل في `tests/sql_server_live.py`). بدونه تُتخطى اختبارات الخادم الحقيقي فقط.
- **SQL Server (`docs/67`):** السكربت `dist/sql/RetailStore_Schema.sql` مولَّد؛ أي جدول أو حقل جديد يصل إليه بـ `generate.py`. الحذف المتتالي الجديد يجب ألا يصنع طريقين لجدول واحد (`gen_sql.cascade_conflicts`).
- **نسبة في استعلام:** اقسم على `1.0 * ...` أو اجعل أحد الطرفين عشريًا (`IIf(..., 1.0, 0)`)، فمحاكي SQLite يقسم الأعداد الصحيحة قسمة صحيحة.

## 5) سجل العمليات (الأحدث أولًا)
| العملية | النتيجة |
|---|---|
| الوحدة 16 من `docs/69`: «الرسائل SMS / WhatsApp» (`docs/127`، 2026-12-17): `Messages` (النوع والقناة والعميل والمستند والجوال الدولي والنص والحالة والمحاولات) و`MessageTemplates` و`Settings.MsgSms*` / `MsgWa*` والصلاحية `MESSAGES`؛ `modMessages` (الجوال، القالب، الفحوص بترتيبها، الإضافة والتذكير الجماعي، طلب البوابة GET / JSON / نموذج، رابط واتساب، الإرسال والإلغاء والإعدادات والقوالب، `TestMessages`)، `frmMessages` (مربع مركز المحاسبة) و`frmMessageSettings`، وزرا «إرسال للعميل» على فاتورة البيع و«إشعار الجاهزية» على طلبية العميل، التقرير `MESSAGES`؛ المفتاحان سريان في التدقيق؛ الويب `MessageService` و`/messages`، والـ API `/messages` (10 عمليات)؛ `test_messages.py` و`MessageTests` | ✅ بانتظار الموافقة |
| الموافقة على المرفقات (`docs/126`)، 2026-12-17 | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي الوحدة 16 الرسائل SMS / WhatsApp (`docs/127`) |
| الوحدة 17 من `docs/69`: «المرفقات» (`docs/126`، 2026-12-12): `Attachments` (`DocType` 12 نوعًا + `DocID` بلا علاقة، `FileData` = الملف بـ Base64) و`Settings.AttachMaxKB` والصلاحية `ATTACHMENTS`؛ `modAttachments` (الفحوص بترتيبها، Base64 بـ `ADODB.Stream` + `MSXML`، الحفظ والحذف والحد، `OpenAttachments`، `TestAttachments`)، `frmAttachments` (مربع مركز المحاسبة) وأزرارها على `frmPurchaseView` و`frmCheques` و`frmHR`، التقرير `ATTACHMENTS`؛ التدقيق يتخطى `FileData`، و`CopyTable` يرسل النص فوق 30000 حرف بأجزاء (`AppendLongTexts`)؛ الويب `AttachmentService` و`/attachments` و`/attachment-files/{id}`، والـ API `/attachments` (7 عمليات)؛ `test_attachments.py` و`AttachmentTests` | ✅ بانتظار الموافقة |
| الوحدة 18 من `docs/69`: «سير الاعتماد بمستويات» (`docs/125`، 2026-12-12): `ApprovalRules` و`ApprovalRequests` و`ApprovalSteps` (حقول الموظف بلا علاقة)، التسلسل `APR-`، الصلاحية `APPROVALS`؛ `modApprovals` (البوابة `ApprovalGate` و`MarkApprovalUsed` في `ApprovePurchaseOrder` و`CheckDiscountAllowed` / `PostSaleFromCart` و`PostCashVoucher`) و`frmApprovals` (زر «الاعتمادات» في رأس لوحة التحكم) و`ApprovalAlert` بعد الدخول و`TestApprovals`؛ التقرير `APPROVAL_REQUESTS`؛ الويب `/approvals` و`ApprovalService` والـ API (9 عمليات)؛ `test_approvals.py` و`ApprovalTests` | ✅ بانتظار الموافقة؛ 2136 Python ناجحة و284 xUnit |
| الموافقة على سير الاعتماد بمستويات (`docs/125`)، 2026-12-12 | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي الوحدة 17 المرفقات (`docs/126`) |
| الوحدة 14 من `docs/69`: «الموارد البشرية» (`docs/124`، 2026-12-12): `EmployeeDocuments` و`EmployeeContracts` و`Attendance` (بلا علاقة بـ `Employees`: حد الفهارس)، حقول الدوام والتنبيه في `Settings`، التسلسل `HRC-`، الصلاحية `HR`؛ `modHR` و`frmHR` (بلاطة مركز الحسابات) و`frmAttendance` و`frmMyAttendance` (زر «حضوري» في رأس لوحة التحكم) و`HrExpiryAlert` بعد الدخول و`TestHR`؛ التقريران `HR_EXPIRING` و`HR_ATTENDANCE`؛ الويب `/hr` و`/attendance` و`/my-attendance` و`HrService` والـ API (19 عملية)؛ `test_hr.py` و`HrTests` | ✅ بانتظار الموافقة؛ 2115 Python ناجحة و281 xUnit |
| الموافقة على الموارد البشرية (`docs/124`)، 2026-12-12 | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي الوحدة 18 سير الاعتماد بمستويات (`docs/125`) |
| الوحدة 13 من `docs/69`: «التجميع والتصنيع البسيط» (`docs/123`، 2026-12-12): `ProductComponents` و`AssemblyOrders` و`AssemblyLines`، التسلسل `ASM-`، الصلاحية `ASSEMBLY`، نوعا الحركة 16 و17؛ `modAssembly` و`frmAssembly` (زر في شاشة المخزون) وتقريران؛ الويب `/assembly` والـ API (11 عملية) | ✅ بانتظار الموافقة؛ 2089 Python ناجحة و14 متخطّاة، xUnit 278 ناجحة |
| الموافقة على التجميع والتصنيع البسيط (`docs/123`)، 2026-12-12 | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي الوحدة 14 الموارد البشرية (`docs/124`) |
| الموافقة على تكاليف الاستيراد (`docs/122`)، 2026-12-12 | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي الوحدة 13 التجميع والتصنيع البسيط (`docs/123`) |
| الوحدة 6 من `docs/69`: «تكاليف الاستيراد» (`docs/122`، 2026-12-12): `LandedCosts` و`LandedCostCharges` و`LandedCostLines`، التسلسل `LC-`، الصلاحية `LANDED_COSTS`، نوع الحركة 15 ومصدر القيود `LANDED_COST`؛ `modLandedCost` و`frmLandedCosts` (زر في عرض فاتورة الشراء) وتقريران؛ الويب `/landed-costs` والـ API (9 عمليات) | ✅ بانتظار الموافقة؛ 2068 Python ناجحة و14 متخطّاة، xUnit 275 ناجحة |
| الموافقة على الصلاحية والتشغيلات (`docs/121`)، 2026-12-12 | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي الوحدة 6 تكاليف الاستيراد (`docs/122`) |
| الوحدة 5 من `docs/69`: «الصلاحية والتشغيلات» (`docs/121`، 2026-12-12): `Products.HasExpiry` / `ExpiryAlertDays`، `ProductBatches` و`BatchMoves`، الصلاحية `BATCHES`؛ `modBatches` (`SyncBatches` بعد البيع: FEFO من تشغيلات مخزن الفاتورة غير المنتهية يوم البيع، والمرتجع لتشغيلات سطره الأبعد انتهاءً؛ تسوية، نقل، حذف، إتلاف بسند صرف لجهة الهالك)، شاشة `frmBatches` (زر في شاشة المخزون)، التقارير `BATCH_STOCK` و`NEAR_EXPIRY` و`BATCHES_MISSING` (مزامنة قبلها)؛ الويب `/batches` و`BatchService` والـ API `/batches` (11 عملية)؛ `test_batches.py` و`BatchTests` | ✅ تمت الموافقة |
| اختيار الوحدات التالية من `docs/69` (2026-12-12) | صاحب المشروع اختار عشر وحدات بالترتيب: 5 الصلاحية والتشغيلات، 6 تكاليف الاستيراد، 13 التجميع والتصنيع، 14 الموارد البشرية، 18 الاعتماد بمستويات، 17 المرفقات، 16 الرسائل، 21 بوابة العميل والمورد، 20 CRM، 19 ربط المتاجر؛ تبدأ بالوحدة 5 (`docs/121`) |
| الموافقة على ضريبة كسب العمل (`docs/117`) ونقاط الولاء وبطاقات الهدايا (`docs/118`) والأرقام التسلسلية والضمان (`docs/119`) والمقاسات والألوان (`docs/120`)، 2026-12-12 | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي يختاره صاحب المشروع من الوحدات الباقية في `docs/69` |
| المقاسات والألوان (`docs/120`، الوحدة 11 من `docs/69`، الرابعة من أربع بالتوالي، 2026-12-12): `Products.HasVariants` / `ParentProductID` / `VariantSize` / `VariantColor`، `modVariants` (صنف مستقل لكل مقاس × لون بكود الموديل -01 ...، الموديل غير نشط، لا تكرار، سعر واحد)، شاشة `frmProductVariants` من شاشة المخزون (`PRODUCTS`)، التقرير `VARIANT_STOCK`، `/product-variants` و`VariantService` والـ API (4 عمليات)؛ البيع والشراء بلا تغيير؛ `tests/test_variants.py`، وصُحّح نص إنجليزي فيه `;` (`test_i18n`) وصف التثبيت 111 (`modLangData7`). 2022 Python و270 xUnit | ✅ تمت الموافقة |
| الأرقام التسلسلية والضمان والصيانة (`docs/119`، الوحدة 10 من `docs/69`، الثالثة من أربع بالتوالي، 2026-12-11): `Products.HasSerial` / `WarrantyMonths`، `ProductSerials` و`SerialRepairs`، `modSerials` (استلام كامل أو لا شيء، ربط بفاتورة البيع لا يزيد على قطعها، الضمان = `DateAdd("m")`، إرجاع وحذف، صيانة مفتوح ← تم ← سُلِّم)، شاشة `frmSerials` من شاشة المخزون، ثلاثة تقارير، `/serials` و`SerialService` والـ API (13 عملية)؛ ترحيل البيع بلا تغيير. 2000 Python و268 xUnit | ✅ تمت الموافقة |
| نقاط الولاء وبطاقات الهدايا (`docs/118`، الوحدة 9 من `docs/69`، الثانية من أربع بالتوالي، 2026-12-11): `LoyaltyMoves` (EARN لكل فاتورة بـ `EarnAmount`، REDEEM بكوبونه، ADJUST بسببه) و`GiftCards` (عميل خاص + سند قبض)، إعدادات `Settings.Loyalty*`، التسلسلان `LP-` / `GC-`، الصلاحية `LOYALTY`؛ `modLoyalty` (`SyncLoyalty` بعد البيع لا أثناءه، `RedeemPoints` = كوبون لمرة واحدة، `AdjustPoints`، `CancelRedemption`، `CreateGiftCard`)، الشاشة `frmLoyalty` (بلاطة في مركز المحاسبة)، التقريران `LOYALTY_POINTS` و`GIFT_CARDS`؛ `LoyaltyService` و`/loyalty` (B) والـ API `/loyalty` (9)؛ `test_loyalty.py` (22) وxUnit (4) | ✅ تمت الموافقة |
| ضريبة كسب العمل المصرية (`docs/117`، باختيار المالك، الأولى من أربع بالتوالي، 2026-12-11): الجدول `SalaryTaxBrackets` (شرائح القانون 7 لسنة 2024، و`FlatAbove` لإلغاء الشرائح الأدنى)، `Settings.SalaryTaxExemption`، `Employees` / `PayrollLines.SalaryTaxExempt`، `PayrollLines.SalaryTax`، الحساب 2340؛ `modPayroll.AnnualSalaryTax` / `MonthlySalaryTax` و`CalcPayLine` (مصر فقط)، السطر 8 في قيد المسير، الشاشة `frmSalaryTaxBrackets`، التقرير `SALARY_TAX`؛ الويب `/salary-tax-brackets` وعمود الضريبة في `/payroll` والـ API `taxExemption`؛ مرآة `tools/salary_tax_reference.py` | ✅ تمت الموافقة: 1950 Python و261 xUnit ناجحة |
| الموافقة على التأمينات المصرية (`docs/116`، 2026-12-11) | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي يختاره صاحب المشروع من القسم 6د |
| التأمينات الاجتماعية المصرية (`docs/116`، الوحدة 15 من `docs/69` باختيار المالك): `Settings.GosiMinWage` و`Employees.InsuredWage` و`PayrollLines.InsuredWage`؛ `modPayroll.InsuranceWage` (أجر الاشتراك المسجَّل وإلا الراتب: مصر بالبدلات الثابتة، بين الحدين) في `CalcPayLine`، والنسب والحدود مع الدولة (`modCountry.CountryInsuranceSql`)، «مواطن» بدل «سعودي»، خانة الحد الأدنى في `frmPayroll` و`/payroll`، وحقل أجر الاشتراك في `frmEmployeePay` و`/employee-pay`، والتقرير `INSURANCE`؛ C# `PayrollService.InsuranceWage` والـ API `minWage`؛ `TestPayroll` صار لا يفترض النسب السعودية؛ `test_insurance_eg.py` (8) وxUnit (1) | ✅ تمت الموافقة |
| الموافقة على البيع بالتقسيط (`docs/115`، 2026-12-11) | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي يختاره صاحب المشروع من القسم 6د |
| البيع بالتقسيط (`docs/115`، الوحدة 12 من `docs/69` باختيار المالك، 2026-12-11): الجدولان `InstallmentPlans` و`InstallmentLines` والصلاحية `INSTALLMENTS`؛ `modInstallments` (الأقساط: الأخير يأخذ الباقي، `DateAdd "m"` من أول قسط؛ الاستحقاق = آخر قسط ويعود عند الحذف؛ التحصيل = `PostCustomerPayment` + `AllocatePayment`؛ تنبيه المتأخر بعد الدخول؛ `TestInstallments`)، شاشة `frmInstallments` من لوحة المحاسبة (خمس بلاطات في الصف)، والتقريران `INSTALLMENTS` و`INSTALLMENTS_LATE`؛ الويب `/installments` و`InstallmentService` و`/api/v1/installments`؛ مشكلات: عمودان باسم تعبيرهما في `InstallmentPlanQuery` (مرجع دائري) فسُمّيا `LateLeft` / `LateParts` في الاستعلام الداخلي، و«الجداول» مستعملة على الويب بمعنى جداول قاعدة البيانات فصار عنوان الفلتر «عرض الجداول»، و`Employees` تجاوز حد فهارس Access فصار «المستخدم» غير مفروض، و`Audit.SameValue` على الويب كان يرمي استثناء عند تغيّر تاريخ (أُصلح باختبار) | ✅ بانتظار الموافقة |
| إصلاح حزم NuGet (2026-12-11، اختيار صاحب المشروع): `dotnet build` توقف بتنبيهين أمنيين جديدين NU1903 على حزمتين غير مباشرتين، `Microsoft.Extensions.Validation` 10.0.13 (من `Microsoft.AspNetCore.Components.Web`) و`Microsoft.Bcl.Cryptography` 10.0.2 (من JwtBearer عبر `Microsoft.IdentityModel.Tokens`)؛ جُرّب 10.0.14 و10.0.15 والفحص رفضهما، فرُفعت حزم ASP.NET Core وHosting إلى 10.0.16 وثُبّتت `Microsoft.Bcl.Cryptography` 10.0.16 في `RetailStore.Web`؛ الفحص باقٍ، واختبار `tests/test_web_packages.py` (يفشل على الإصدارات القديمة) | ✅ تمت الموافقة |
| الموافقة على العروض والخصومات (`docs/114`، 2026-12-11) | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي يختاره صاحب المشروع من القسم 6د |
| العروض والخصومات وكوبونات الخصم (`docs/114`، الوحدة 8 من `docs/69` باختيار المالك: Access والويب وWindows، والعرض الأكبر خصمًا لكل سطر): الجدولان `Promotions` و`Coupons` و`SalesInvoices.CouponID` و`SalesInvoiceDetails.PromotionID`؛ `modPromotions` (المحرك والسلة والكوبون والفحوص و`TestPromotions`)، `frmPOS` بعمود «خصم العرض» وخانة «كوبون الخصم»، `PostSaleFromCart(..., CouponCode)`؛ `PromotionEngine` في C#، `/promotions` و`/coupons` و`/pos`، والصورة بلا اتصال لبرنامج Windows؛ مشكلتان: اسم الوسيط `Base` لا يُترجَم في LibreOffice (كلمة محجوزة) فصار `BaseAmount`، و«العروض» مستعملة على الويب لعروض الأسعار فصار الزر «عروض الخصم» | ✅ بانتظار الموافقة |
| الموافقة على رسم المبيعات (`docs/113`، 2026-12-10) | ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي يختاره صاحب المشروع من القسم 6د |
| رسم المبيعات في لوحة التحكم (`docs/113`): الويب = بطاقة «المبيعات» في `/` تبدّل (`MudToggleGroup`) بين آخر 30 يومًا (`DAILY_SALES`، `ChartType.Line` بمساحة) وآخر 12 شهرًا (`MONTHLY_SALES`، أعمدة) بإجمالي الفترة ورابط التقرير، `HomeReports.DailySeries`؛ Access = لوحتان من الأعمدة (مستطيلات) في `frmMain` مكان مربعات الشاشات لأن الشاشة يجب أن تبقى 17 سم، الزر `btnSalesChart` (`DashboardToggleView`، خاصية الواجهة `DashboardView`، الافتراضي الرسم)، `SalesChartLayout` بعد `FitControls` في `Form_Resize` (`FormModel.after_fit`)، الضغط يفتح التقرير؛ المرآة `tools/sales_chart_reference.py`؛ `test_sales_chart.py` (13) وxUnit (1)؛ 1880 Python (14 متخطّاة) و249 xUnit ناجحة | ✅ بانتظار الموافقة |
| الموافقة على الدفعة 8ل-ب (`docs/112`، 2026-12-10) | صاحب المشروع ترك القرار لنا («قراراتى تختارها انت»): ✅ تمت الموافقة في `README.md` وسجل `docs/51` و`AGENTS.md`؛ التالي رسم المبيعات في لوحة التحكم (`docs/113`) |
| الدفعة 8ل-ب «نقاط البيع باللمس على برنامج Windows» (`docs/112`، القرار 6 في `docs/89`): `touch` و`cafe` في `RetailStore.PosApp` (`Pages/TouchPage.razor`) بلا اتصال؛ صورة الجهاز بالفئات (`PosCategory`) وفئة الصنف وجوال التوصيل وعنوانه و`TouchProblem` / `CafeProblem`؛ `PosCart.Order` يُفحص أولًا (شاشة الطلب بدل `frmPOS`، النوع، `TouchOrderProblem`) كـ `PostSaleAsync`، و`DeviceSaleRequest.Order` وملاحظات الأسطر تُرسل مرة واحدة؛ الإيصال يطبع سطر الطلب؛ `TouchPayDialog` و`CafeItemDialog` و`TouchTexts` نُقلت إلى `RetailStore.UI.Kit` نسخة واحدة؛ البرنامج نفسه يبقى لمن يفتح `frmPOS` (الـ API يطلبها). اختبارات: xUnit `PosTouchTests` (4)، Python `test_pos_touch.py` (10) | ✅ بانتظار الموافقة |
| موافقة صاحب المشروع على الدفعة 8م (`docs/111`): «✅ تمت الموافقة» في `README.md` و`docs/51` و`docs/89`؛ وسؤاله عن الخطوة بعد الخطة 8: اختار شاشتي اللمس على برنامج Windows (القرار 6 في `docs/89`) | ✅ تمت الموافقة |
| الدفعة 8م «إغلاق الخطة 8 ودليل استعمال الويب» (`docs/111`): كل شاشات `SCREEN_LIST` على الويب و118 نموذجًا لكل منها مكانه (`gen_web.WEB_PARTS` و`web_place_of_forms`، عمود «على الويب» في `Screens-Index`)، `test_web_coverage` بلا صف باقٍ في الملحق أ؛ الأداء: `PermissionService.OpenableFormsAsync` للقائمة (أربعة استعلامات بدل نحو خمسة لكل شاشة) واختبار xUnit يقارنها بـ `CanOpenScreenAsync`، وتصدير مركز التقارير عند الضغط؛ دليل استعمال الويب؛ تغيّر عمدًا `test_forms.ScreensIndexTests` (العمود الجديد)؛ 1857 Python (13 متخطّاة) و244 xUnit ناجحة | ✅ بانتظار الموافقة |
| موافقة صاحب المشروع على الدفعة 8ل «نقاط البيع باللمس»، وبدء 8م | ✅ |
| الدفعة 8ل «نقاط البيع باللمس» (`docs/110`): `/touch` (المطعم: داخلي بطاولته، سفري، توصيل بجوال العميل وعنوانه وأسعاره) و`/cafe` (الكافيه: الحجم والإضافات والملاحظات واسم الكوب) في صفحة واحدة بالقالب T؛ `TouchOrder` (قواعد `modTouchPOS`)، `TouchService`، `SaleRequest.Order` (`TouchOrderProblem` أولًا، وحقول الطلب في الفاتورة وطباعتها)، `TouchPayDialog` (`NumPad` برقمين عشريين وتسعة أحرف = `PayAppend`) و`CafeItemDialog`، `TouchTile.Tone` بلون الفئة؛ API 6 عمليات؛ تغيّر عمدًا `test_web_design` (تجربة القالب T) وعدد عمليات الـ API في `ApiTests` (+6)؛ 1855 Python (13 متخطّاة) و243 xUnit ناجحة | ✅ تمت الموافقة |
| الدفعة 8ك «النسخ الاحتياطي وقاعدة البيانات والتفعيل» (`docs/109`): `BackupService` (`modBackup` على الخادم: `BACKUP DATABASE ... COPY_ONLY` ثم `RESTORE VERIFYONLY`، وإلا نسخة بيانات SQLite مضغوطة بصفوف كل جدول مفحوصة في `App_Data/Backups` للتنزيل، القائمة من `msdb`، مجلد الخادم، الاستعادة للمدير بـ `Backup:AllowRestore`)، `DatabaseStatusService` (`QueriesVersion` و`ServerLiveSince` والجداول الناقصة وصفوف كل جدول، والسكربتان محمولان في البرنامج ويُشغَّلان جزءًا جزءًا)، `ActivationService` (`RemoveActivation`؛ لا كود ولا سر على الخادم)؛ `/backup` و`/database` (D) و`/activation` (C)؛ API 8 عمليات بلا الاستعادة والسكربتات؛ عدد عمليات الـ API في `ApiTests` زاد 8 (تغيير مقصود)؛ الاختبارات: 1845 Python كلها ناجحة (14 متخطّاة) و239 xUnit ناجحة | ✅ بانتظار الموافقة |
| الدفعة 8ي-2 «إعداد ربط الفاتورة الإلكترونية» (`docs/108`): `ZatcaOnboarding` (المفتاح secp256k1 وطلب الشهادة بـ `CertificateRequest` بدل OpenSSL، والقالب و`dirName`، والعينات الست، والشهادة التجريبية)، `EInvoiceService.Onboarding` (`modZatcaApi`: الخطوات الثلاث بترتيبها ورسائلها، السجل بلا أسرار)، `EInvoiceSetupService` (`frmZatcaSetup` / `frmEtaSetup`: الحفظ، والشهادة التجريبية، وXML موقّع، وأسرار مصر لا تُرد، وتجربة الدخول)؛ `/zatca-setup` و`/eta-setup` (E)؛ API 8 عمليات؛ ملف المفتاح في `App_Data/ZATCA`؛ عدد عمليات الـ API في `ApiTests` زاد 8 (تغيير مقصود)؛ 1839 Python و234 xUnit ناجحة | ✅ بانتظار الموافقة |
| الدفعة 8ي-1 «الفاتورة الإلكترونية ومهام المكتب والأسماء الإنجليزية» (`docs/107`): `EInvoiceScreenService` (`modEInvoice`: الإعدادات بصلاحية إعدادات المحل و`EInvoiceReadyProblem`، الاختيارات وأسماء الحالات، المتأخر، الإرسال والمعلّق والتحديث والإلغاء برسائل VBA)، `OfficeSyncScreenService` (`modOfficeSync`: الحالة بـ `IsStale`، الإعداد 0..1440، «تشغيل الآن» على خادم الويب باسم `WEB-`)، `EnglishNamesService` و`Transliteration` في C# من `tools/translit.py` (جداول مولّدة و`Vectors.Transliterations`)؛ `/einvoices` (C + عمليات) و`/office-sync` (D) و`/english-names` (B)؛ API 15 عملية؛ قُسمت 8ي فصار إعداد الربط 8ي-2؛ 1832 Python و228 xUnit ناجحة | ✅ بانتظار الموافقة |
| الدفعة 8ط «المستخدمون والصلاحيات والإعدادات» (`docs/106`): `UserAdminService` بقواعد `modSecurityScreens` / `modSecurity` ورسائلها (صلاحيات الدور، شاشات المستخدم، كلمة مرور مستخدم آخر مؤقتة، فك القفل)، `AuditLogService` (`modAudit`)، `SearchService` (`RunSearch`)، و`ValidateEmployee` / `ValidateSettings` في `DataScreenRules` (آخر مدير نشط، اسم المحل للمبرمج، الرقم الضريبي، السؤالان)؛ `/users` (A بلا حذف، المبرمج مخفي بـ `SCREEN_FILTERS`) و`/roles` و`/user-screens` (B) و`/audit-log` و`/search` (C) و`/settings` (E)؛ API 20 عملية (`AdminApi` + شاشتا البيانات، وشاشة `Single` بلا `POST` / `DELETE`)؛ الحقول المقفلة تُحسب للمستخدم عند الحفظ؛ دولة التشغيل تبقى في Access؛ 1826 Python و224 xUnit ناجحة | ✅ بانتظار الموافقة |
| الدفعة 8ح-2 «الرواتب» (`docs/105`): `PayrollService` بقواعد `modPayroll` ورسائله (المبالغ بالتقريب إلى الزوجي، الإنشاء بخصم السلف، إعادة الإنشاء، تعديل الأسطر بالتدقيق، الترحيل بفحوصه، إلغاؤه، الحذف، الصرف من بنك أو صندوق وإلغاؤه، نسب التأمينات)؛ `/employee-pay` (A بلا إضافة ولا حذف: `ScreenSpec.AllowAdd` / `AllowDelete`) و`/payroll` (G) وطباعته (P)؛ API `/employee-pay` (4) و`/payroll-runs` (12)؛ `PayrollTests` (4) و`test_web_payroll.py` (6)؛ صُلح خروج جدول الطباعة عن A4 | ✅ بانتظار الموافقة |
| الدفعة 8ح-1 «الأصول الثابتة والإهلاك وإعادة التقييم والنقل» (`docs/104`): `AssetService` بقواعد `modAssets` ورسائله (الأصل ومصدر شرائه وقفله، الاستبعاد بالضريبة وإلغاؤه، الإهلاك الشهري بالقسط الثابت والمتناقص بالترتيب وحذف آخر شهر، إعادة التقييم والنقل وحذفهما من الأخير)؛ `/fixed-assets` و`/depreciation` و`/asset-changes`؛ API `/fixed-assets` (16 عملية)؛ اسم الخدمة المحقونة `AssetSvc` (`CS0108`)؛ `AssetTests` (3) و`test_web_assets.py` (5) | ✅ بانتظار الموافقة |
| الدفعة 8ز-4 «الموازنة التقديرية» (`docs/103`): `BudgetService` بقواعد `modBudget` ورسائله (موازنة لكل سنة، كل الحسابات، السطر لمرة لكل مركز، التوزيع السنوي، الملء من فعلي سنة، المقارنة بالفعلي عبر `BudgetVsActualQuery`)؛ `/budget` بالقالب D؛ API `/budgets` (11 عملية)؛ صُلح خطأ البناء `CS1525` (متغير اسمه `from` داخل استعلام LINQ)؛ `BudgetTests` (2) و`test_web_budget.py` (4) | ✅ بانتظار الموافقة |
| الدفعة 8ز-3 «أرصدة بداية التشغيل والمخزون الافتتاحي» (`docs/102`): `OpeningService` بقواعد `modOpening` ورسائلها (تاريخ بدء التشغيل قبل أول مستند، الحسابات العامة مقابل 3900، العملاء والموردون والصناديق والبنوك، المخزون الافتتاحي بالترحيل وإلغائه والاستيراد من Excel وقالبه عبر `XlsxSheet` بلا مكتبة)؛ `/opening-balances` بالقالب D وست تبويبات؛ API `/opening-balances` (17 عملية)؛ `OpeningTests` (4) و`test_web_opening.py` (5)؛ الموازنة صارت 8ز-4 | ✅ بانتظار الموافقة |
| الدفعة 8ز-2 «إقرار ضريبة القيمة المضافة» (`docs/101`): `VatService` بقواعد `modVat` ورسائلها (أرقام `qryVatReturnTotals`، الخانات السعودية ونموذج 10 المصري، المسودة، الاعتماد بالترتيب بقيد التسوية، إلغاؤه، السداد وإلغاؤه)، والصفحة `/vat-return` بالقالب D وطباعتها بالقالب P، وAPI `/vat-returns` (11 عملية)؛ `VatTests` (3) و`test_web_vat.py` (5) | ✅ بانتظار الموافقة |
| الدفعة 8و-1 «الشيكات والتحويلات بالطريق وسندات السلفة والعمولة» (`docs/98`): `ChequeService` بقواعد `modCheque` ورسائله (التسجيل يسدد الرصيد، التحصيل، الارتداد، إلغاء الحالة، الحذف، المجاميع)، و`PostCashVoucherAsync` بترتيب `SaveCashVoucher` (السلفة برصيد `qryAdvanceMoves`، والعمولة)، وصفحات `/cheques` (B) و`/cash-transfers` (C) وبندا السلفة والعمولة في `/cash-vouchers`، وAPI `/cheques`؛ قُسمت 8و إلى 8و-1 / 8و-2 | ✅ بانتظار الموافقة |
| الدفعة 8و-2 «ربط السداد بالفواتير وأعمار الديون» (`docs/99`): `AgingService` بقواعد `modAging` ورسائله (`ComputeAging` بفروع استعلامات الأعمار، `AllocatePayment` بترتيبه، `RemoveAllocation`، `AutoAllocate`)، وصفحتا `/aging` (C) و`/allocation` (B)، وAPI `/aging` و`/allocations` | ✅ بانتظار الموافقة |
| الدفعة 8ز-1 «الفترات المالية وإقفال الفترات والسنة المالية» (`docs/100`): `FiscalService` بقواعد `modFiscal` و`modClosing` ورسائلهما (الفترات ومفاتيحها، إقفال الفترة وإعادة فتحها، إقفال السنة على 3300 وإعادة فتحها)، وصفحتا `/fiscal-periods` (C) و`/period-closing` (D)، وAPI؛ قُسمت 8ز ثلاثة أجزاء | ✅ بانتظار الموافقة |
| الدفعة 8هـ-2 «عمولات المندوبين» (`docs/97`): `CommissionService` بقواعد `modSalesReps` ورسائله (الإنشاء، الأسطر، إعادة الإنشاء، الترحيل وإلغاؤه، الحذف)، الطباعة بالقالب P، وصرف العمولة بسند صرف نقدية `COMMISSION` (`PostCommissionVoucherAsync`)، والـ API `/commission-runs` | ✅ بانتظار الموافقة |
| الدفعة 8هـ-1 «يوم المندوب والزيارات وخطوط السير وأسعار المندوبين» (`docs/96`): `RepDayService` بقواعد `modVanSales` ورسائله، العمل باسم المندوب `RepDaySession` في البيع والمرتجع والتحصيل والتصفية، الزيارات لكل مندوب، `/route-stops` و`/rep-prices` شاشتا بيانات، والـ API؛ وإصلاح اختبارين يفشلان يوم الأحد؛ قُسمت 8هـ (8هـ-2 = العمولات) | ✅ بانتظار الموافقة |
| موافقة صاحب المشروع على الدفعة 8د-2 «عروض الأسعار للعملاء وطباعتها»، وبدء 8هـ | ✅ |
| الدفعة 8د-2 «عروض الأسعار للعملاء وطباعتها» (`docs/95`): `QuotationService` بقواعد `modQuotations` ورسائله (الإصدار بمحرك الفاتورة، التحويل لطلبية، الفوترة عبر `PostSaleAsync` بـ `quotationId` مع قبول أسعار العرض وتعليمه داخل معاملة البيع، الرفض، النسخ، المنتهي المحسوب)، الصفحة بالقالب G والطباعة بالقالب P والـ API (11 عملية)؛ xUnit `QuotationTests` (6) و`test_web_quotations.py` (10) | ✅ تمت الموافقة |
| موافقة صاحب المشروع على الدفعة 8د-1 «طلبيات العملاء وأوامر الشراء مع اقتراح الشراء»، وبدء 8د-2 | ✅ |
| الدفعة 8د-1 «طلبيات العملاء وأوامر الشراء مع اقتراح الشراء» (`docs/94`): `SalesOrderService` و`PurchaseOrderService` بقواعد `modSalesOrders` و`modPurchaseOrders` ورسائلهما، الصفحتان بالقالب G والـ API (21 عملية)، `OrderTests` و`test_web_orders`؛ قُسمت 8د وكُتب التقسيم في `docs/89` | ✅ تمت الموافقة |
| موافقة صاحب المشروع على الدفعة 8ج-2 «أذون التسليم والاستلام وملصقات الباركود»، وبدء 8د | ✅ |
| الدفعة 8ج-2 «أذون التسليم والاستلام وملصقات الباركود» (`docs/93`): `StockNoteService` بقواعد `modStockNotes` ورسائله، الفاتورة من الإذن بـ `stockNoteId` بلا حركة ثانية، `LabelService` و`Barcode` / `LabelLayout` مطابقة لـ `modLabels`، الصفحتان والـ API (9 عمليات)، وإصلاح علامة العملة («ر.س» الثابتة) في ملصقات Access والبيع باللمس بـ `CurrencySymbol` | ✅ بانتظار الموافقة |
| موافقة صاحب المشروع على الدفعة 8ج-1 «سندات الصرف والاستلام والجرد»، وبدء 8ج-2 | ✅ |
| الدفعة 8ج-1 «سندات الصرف والاستلام والجرد» (`docs/92`): الصفحتان بالقالب G، `StockDocService` بقواعد `modStockDocs` و`modPurchases` ورسائلهما، الـ API (15 عملية)، إصلاح نوع حركة التسوية (7) قبل التسليم، وإصلاح «تحديث الكميات المسجلة» في Access؛ قُسمت 8ج: 8ج-2 = الأذون والملصقات | ✅ تمت الموافقة |
| موافقة صاحب المشروع على الدفعة 8ب «البيانات ذات القواعد»، وإصلاح اسم العملة الإنجليزي في قائمة العملات وقوائم اختيارها (Access والويب، `tests/test_currency.EnglishNameTests`) | ✅ تمت الموافقة (2026-12-05) |
| الدفعة 8ب «البيانات ذات القواعد» (`docs/91`): شجرة الحسابات تعديلًا وتسع شاشات بيانات بقواعد VBA على الويب والـ API، إنشاء المصروفات المتكررة المستحقة، أعمدة القوائم من جداول أخرى، خطافات الحقول وسطور المعلومات، رسالة Access لرقم غير موجود | ✅ بانتظار الموافقة |
| الدفعة 8أ «الأساس والبيانات البسيطة» (`docs/90`): لوحة المحاسبة وثماني شاشات بيانات على الويب والـ API، الأزرار الإضافية روابط، المفتاح النصي للعملات، الفترات المقفلة في حفظ البيانات، شاشة بلا صلاحية يفتحها الكل، اختبار التغطية | ✅ تمت الموافقة (2026-12-05) |
| موافقة صاحب المشروع على الدفعة 8.0 «توسيع نظام التصميم» | ✅ تمت الموافقة (2026-12-05) |
| الدفعة 8.0 «توسيع نظام التصميم» (موافقة صاحب المشروع على إضافتها قبل 8أ): القائمة الجانبية (طي، مفضلة، آخر المفتوح، صفحات الأقسام)، نافذة البيانات بأقسام وتبويبات وصفحة السجل الكبير، إصلاح «مطلوب» عند الفتح وعنوان النافذة، القوالب E / F / G / P / T بتجربة لكل قالب، `SalesService.CategoryProductsAsync` (قراءة فقط) لشاشة اللمس | ✅ تمت الموافقة |
| الخطة 8 (`docs/89`): مراجعة كل شاشات Access الباقية (69 شاشة، 84 مع الأسطر الفرعية) وخطة نقلها كلها إلى الويب Blazor في 13 دفعة 8أ-8م، مع قرارات صاحب المشروع | بانتظار المراجعة |
| `RunAllTests` بعد الدمج (واجهة إنجليزية على الاستضافة): `frmVatReturn` خطأ 3103 (`AS [حالة الإقرار]`، وإصلاح تقسيم الأعمدة في `test_i18n`)، و`TestQuotations` بـ `SavedText` (لغة الملف)؛ `TestOfficeSync` و`TestProductUnits` أصلحهما الدمج: يلزم عمل الحزمة من جديد | ✅ |
| دمج فرع التسليم `claude/retail-store-management-access-enwx66` (6 كوميتات) في `claude/gifted-cray-56ahux`: الإصلاحات التي صُنعت مرتين صارت واحدة: `WholeMinutes` / `MinuteIndex` و`IsNumeric` في `OfficeSyncDue` بدل `WholeSecond`، و`ActivationCodeWith("TEST-SECRET")` في `TestSecurity` بدل تعديل `modTestSecurity` في الحزمة (حُذف `release.with_test_code`)، واستدعاء `ByRef` في سطر ونتيجته في متغير (`TestEInvoice` / `TestZatcaApi`)، وقيم «ملخص اليوم» بتواريخ اليوم والحركات؛ ودخل مع الدمج `SqlNow` و`DbValue` داخل المعاملات و`FitControls` و`ServerDataCopy`؛ وتوحدت القواعد في `AGENTS.md` و`04-Workflow.md` | ✅ |
| التسليم الخطوة 5 (1): إصلاح أخطاء `RunAllTests` على جهاز صاحب المشروع (`AS Currency` 3141، `SET ... <> 0` 3144، كود التفعيل في الحزمة، استدعاءان `ByRef` في عبارة، `Tr("منتهي")`، `WholeSecond`)، واختبار لكل منها، وطباعة القيم في فحصين لم يُعرف سببهما | ✅ |
| الموافقة على الدفعة 7و (المندوب: العملاء والعميل والطلبيات والطلبية الجديدة والفاتورة والتحصيل) من المرحلة 7؛ وبها اكتملت المرحلة 7 لإعادة التصميم (نقطة البيع وتطبيق المندوب)؛ بانتظار اختيار الخطوة التالية | ✅ |
| إعادة تصميم الواجهة، المرحلة 7، الدفعة 7و: تطبيق المندوب، `/customers` والعميل و`/orders` والطلبية الجديدة والفاتورة والتحصيل على MudBlazor، وحذف `.rep-legacy` (`docs/ui-inventory.md` القسم 23) | ✅ تمت الموافقة |
| الموافقة على الدفعة 7هـ (المندوب: الإطار والدخول ولوحة اليوم والإعدادات وكلمة المرور) من المرحلة 7؛ بدء الدفعة 7و (المندوب: العملاء والعميل والطلبيات والطلبية الجديدة والفاتورة والتحصيل) | ✅ |
| إعادة تصميم الواجهة، المرحلة 7، الدفعة 7هـ: تطبيق المندوب، `RepLayout` و`/login` ولوحة اليوم `/` و`/settings` و`/password` على MudBlazor (`docs/ui-inventory.md` القسم 22) | ✅ تمت الموافقة |
| الموافقة على الدفعة 7د (نقطة البيع: المرتجع وسند القبض وتصفية الصندوق) من المرحلة 7؛ بدء الدفعة 7هـ (المندوب: الإطار والدخول ولوحة اليوم والإعدادات وكلمة المرور) | ✅ |
| دليل `docs/00-Run-Locally.md`: تنزيل المشروع وتشغيل كل تطبيق فيه على Windows (Access، الموقع، نقطة البيع، تطبيق المندوب، خدمة مهام المكتب، المعاينة)، ورابط له في `README.md` | ✅ |
| إصلاح بناء `RetailStore.Pos` على جهاز صاحب المشروع: `CS0104` (`Font` و`Color` بين `System.Drawing` و`Microsoft.Maui.Graphics`) في `WindowsPlatform.cs`، باسمين مستعارين، واختبار `test_drawing_types_are_not_ambiguous_with_maui` يفشل بدون الإصلاح | ✅ |
| إعادة تصميم الواجهة، المرحلة 7، الدفعة 7د: نقطة البيع، المرتجع `/return` وسند القبض `/payment` وتصفية الصندوق `/closing` على القالب B، وحذف `.pos-legacy` (`docs/ui-inventory.md` القسم 21) | ✅ تمت الموافقة |
| الموافقة على الدفعة 7ج (نقطة البيع: البيع وفواتير الجهاز) من المرحلة 7؛ بدء الدفعة 7د (نقطة البيع: المرتجع وسند القبض وتصفية الصندوق) | ✅ |
| إعادة تصميم الواجهة، المرحلة 7، الدفعة 7ج: نقطة البيع، البيع `/` (B) وفواتير الجهاز `/sales` (C) على MudBlazor (`docs/ui-inventory.md` القسم 20) | ✅ تمت الموافقة |
| الموافقة على الدفعة 7ب (نقطة البيع: الإطار والدخول والإعدادات) من المرحلة 7؛ بدء الدفعة 7ج (نقطة البيع: البيع وفواتير الجهاز) | ✅ |
| إعادة تصميم الواجهة، المرحلة 7، الدفعة 7ب: نقطة البيع، `PosLayout` و`/login` و`/settings` و`/database` (`docs/ui-inventory.md` القسم 19) | ✅ تمت الموافقة |
| الموافقة على الدفعة 7أ (الأساس) من المرحلة 7؛ بدء الدفعة 7ب (نقطة البيع: الإطار والدخول والإعدادات) | ✅ |
| الموافقة على خطة المرحلة 7 من إعادة التصميم (القسم 17)؛ الدفعة 7أ الأساس: `RetailStore.UI.Kit` و`RetailStore.AppPreview` وربط MudBlazor في نقطة البيع وتطبيق المندوب (`docs/ui-inventory.md` القسم 18) | ✅ تمت الموافقة |
| قرار صاحب المشروع: نقل نقطة البيع على Windows وتطبيق المندوب إلى MudBlazor (المرحلة 7)؛ عرض خطة الدفعات 7أ-7و (`docs/ui-inventory.md` القسم 17) | ✅ تمت الموافقة على الخطة |
| الموافقة على المرحلة 6، الدفعة 6 من إعادة تصميم الويب (الدخول والإعدادات)، آخر دفعاتها؛ عرض ملخص إعادة التصميم كلها وخيارَي الخطوة التالية (نقطة البيع على Windows وتطبيق المندوب إلى MudBlazor، أو التسليم الخطوة 5) | ✅ |
| الموافقة على خطة الدفعة 6؛ إعادة تصميم الويب بـ MudBlazor، المرحلة 6، الدفعة 6 (الدخول والإعدادات): `AccountLayout` بـ `MudRTLProvider` و`MudThemeProvider` (الوضع الليلي من الكوكي)، `/account/login` و`/account/change-password` (D: `EditForm` ثابت بنفس `FormName` وأسماء الحقول `Input.*`، `MudTextField` بـ `ShrinkLabel`، التركيز بـ `data-erp-autofocus` في `erp.js`)، `/Error`، `/not-found` (`EmptyState`)؛ حذف `retailstore.css` ونقل `.qr` و`#blazor-error-ui` إلى `erp.css`؛ إصلاح: العنوان غير الموجود كان يعيد 404 فارغًا (`app.UseRouting()` بعد صفحات الأخطاء، واختبار يفشل بدونه)؛ `AccountPagesTests`؛ لا نصوص جديدة | ✅ تمت الموافقة |
| الموافقة على المرحلة 6، الدفعة 5 من إعادة تصميم الويب (التقارير)؛ عرض خطة الدفعة 6 (الدخول والإعدادات) | ✅ |
| الموافقة على خطة الدفعة 5 مع تقسيم التقارير مجموعات؛ إعادة تصميم الويب بـ MudBlazor، المرحلة 6، الدفعة 5 (التقارير): `/trial-balance` (C: أربع بطاقات، الحسابات وكشف كل حساب، مجاميع الذيل)، `/financials` (C: القائمة تعرض فورًا، بطاقات الأرقام، فترة المقارنة، الأسطر عريضة حسب نوعها)، `/reports` (C: رقائق المجموعات والتقرير بالبحث، الفترة وأزرارها السريعة والخيارات حسب التقرير، الجدول من أعمدة التقرير بمجاميعه أو البطاقة أو الرابط)؛ `forms.REPORT_GROUPS` → `ReportCatalog.Groups` واختباره؛ الجداول بلا تقسيم صفحات لتطبع كاملة؛ إصلاحات من اللقطات: أيقونة بطاقات القوائم، قائمة التقارير المنفتحة وحدها، عدد المجموعة، عناوين الأعمدة المقصوصة؛ 6 نصوص جديدة | ✅ تمت الموافقة |
| الموافقة على المرحلة 6، الدفعة 4ب من إعادة تصميم الويب (البنوك والقيود)؛ عرض خطة الدفعة 5 (التقارير: `/trial-balance` و`/financials` و`/reports`) | ✅ |
| إعادة تصميم الويب بـ MudBlazor، المرحلة 6، الدفعة 4ب (البنوك والقيود): `/bank-transactions` (B مثل `/cash-vouchers`: فورمة الحركة وكارت الملخص، أرصدة البنوك، الحركات بحذف يسأل أولًا)، `/bank-reconciliation` (B: العمليات بخانات اختيار ومطابقة / إلغاء مطابقة، كارت الفرق، الحذف وإعادة الفتح بـ `ConfirmDialog`)، `/journal` (C: ثلاث بطاقات، القيود وسطور المختار تحتها بمجاميع الذيل)، `/manual-entries` (B: أسطر قابلة للتعديل بـ `LookupField`، كارت التوازن)؛ إصلاحات من اللقطات: زر حذف السطر المقصوص، بطاقة الدائن على 768px؛ 7 نصوص جديدة | ✅ تمت الموافقة |
| الموافقة على المرحلة 6، الدفعة 4أ من إعادة تصميم الويب (الخزينة)؛ بدء الجزء 4ب (البنوك والقيود) | ✅ |
| الموافقة على خطة الدفعة 4 مقسومة جزئين؛ إعادة تصميم الويب بـ MudBlazor، المرحلة 6، الدفعة 4أ (الخزينة): `/treasury` (C: أربع بطاقات، الصناديق، التحويلات بانتظار الاستلام بزرّي الاستلام والإلغاء والإلغاء يسأل أولًا، حركة الصندوق المختار تحته)، `/cash-vouchers` (B مثل `/payments`: فورمة السند وكارت الملخص فوق القائمة)، `/cash-closing` (B: الحقول والحركة من آخر تصفية وكارت الملخص، السؤال بـ `ConfirmDialog`)؛ `WorkPages.ClosingDestinations`؛ إصلاحات من اللقطات: انكسار خانة الصندوق ← المستلم، التباس زر الرفض؛ 6 نصوص جديدة | ✅ تمت الموافقة |
| الموافقة على المرحلة 6، الدفعة 3 من إعادة تصميم الويب (المخازن)؛ عرض خطة الدفعة 4 (الحسابات والخزينة: `/treasury` و`/cash-vouchers` و`/cash-closing` و`/bank-transactions` و`/bank-reconciliation` و`/journal` و`/manual-entries`) | ✅ |
| الموافقة على خطة الدفعة 3؛ إعادة تصميم الويب بـ MudBlazor، المرحلة 6، الدفعة 3 (المخازن): `/stock` (C: الفلتر بلا فترة، أربع بطاقات، الرصيد بتمييز ما تحت حد الطلب، كارت الصنف تحته بفترته)، `/transfers` (B: الرأس والأسطر وكارت الملخص، زر كل حالة، السؤال والحذف بـ `ConfirmDialog`)؛ الحالة `SENT` في `StatusStyles`؛ إصلاحات من اللقطات: لون صف التحذير، اسم المخزن في كارت الصنف؛ 5 نصوص جديدة | ✅ تمت الموافقة |
| الموافقة على المرحلة 6، الدفعة 2 من إعادة تصميم الويب (المشتريات)؛ عرض خطة الدفعة 3 (المخازن: `/stock` و`/transfers`) | ✅ |
| الموافقة على خطة الدفعة 2؛ إعادة تصميم الويب بـ MudBlazor، المرحلة 6، الدفعة 2 (المشتريات): `/purchase` (B مثل `/pos`، بعمود «سعر البيع الجديد» عبر `InvoiceLinesEditor.ExtraColumn` الجديد)، `/purchases` (C)، `/purchases/{Id}` (عرض وطباعة)، `/supplier-payments` (فورمة السند فوق القائمة، السؤال بـ `ConfirmDialog`)، `/purchase-returns` (B مثل `/sales-returns`)؛ إصلاحات من اللقطات: عرض جدول الأسطر على 1440px، انقلاب رقم فاتورة المورد في RTL؛ 3 نصوص جديدة | ✅ تمت الموافقة |
| الموافقة على المرحلة 6، الدفعة 1 من إعادة تصميم الويب (المبيعات)؛ عرض خطة الدفعة 2 (المشتريات: `/purchase` و`/purchases` و`/purchases/{Id}` و`/supplier-payments` و`/purchase-returns`) | ✅ |
| إعادة تصميم الويب بـ MudBlazor، المرحلة 6، الدفعة 1 (المبيعات): `/sales` (C: الفترة والبحث، أربع بطاقات، الجدول بحالتي الدفع والفاتورة الإلكترونية)، `/sales/{Id}` (عرض وطباعة بالملخص وQR)، `/payments` (فورمة السند فوق القائمة، السؤال بـ `ConfirmDialog`)، `/sales-returns` (الأسطر بحقل الكمية، كارت الإشعار الدائن)؛ إضافات: `StatusStyles.PaymentState` / `EInvoiceColor`، `LookupField.FocusAsync`؛ إصلاحات من اللقطات: انقلاب التاريخ في RTL، محاذاة أرقام المستندات، قائمة مقطوعة؛ 14 نصًا جديدًا | ✅ تمت الموافقة |
| الموافقة على المرحلة 5 من إعادة تصميم الويب (تثبيت القواعد)؛ عرض خطة المرحلة 6، الدفعة الأولى (المبيعات: `/sales` و`/sales/{Id}` و`/payments` و`/sales-returns`) | ✅ |
| إعادة تصميم الويب بـ MudBlazor، المرحلة 5: تثبيت القواعد في `AGENTS.md` ومهارة `.claude/skills/mudblazor-erp-ui` (القوالب المعتمدة A / B / C / D، المكونات، قواعد التصميم، قائمة المراجعة) واختبار `tests/test_web_rules.py` لكل صفحة معتمدة؛ الشاشات التجريبية صارت «✅ معتمدة» في الجرد | ✅ تمت الموافقة |
| الموافقة على المرحلة 4 من إعادة تصميم الويب (الشاشات التجريبية)؛ عرض خطة المرحلة 5 (تثبيت القواعد في `AGENTS.md` ومهارة `mudblazor-erp-ui`) | ✅ |
| إعادة تصميم الويب بـ MudBlazor، المرحلة 4: الشاشات التجريبية A (`DataScreen` + `DataScreenDialog` لكل شاشات البيانات) وB (`/pos`) وC (`/ledger`) وD (الرئيسية برسمي `MONTHLY_SALES` و`BEST_SELLING` وجدولي آخر الفواتير و`LOW_STOCK`)؛ إصلاحات من اللقطات: السالب في RTL، وعرض أسطر نقطة البيع بجانب الملخص، وفيض أعمدة كشف الحساب؛ 15 نصًا جديدًا في `i18n_web.py` | ✅ بانتظار الموافقة |
| الموافقة على المرحلة 3 من إعادة تصميم الويب؛ عرض خطة المرحلة 4 (ثلاث شاشات تجريبية بالقوالب A / B / C / D) | ✅ |
| إعادة تصميم الويب بـ MudBlazor، المرحلة 3: المكونات المشتركة واختصارات الكيبورد وصفحة `/dev/components`؛ الأسطر تحسبها `InvoiceCalculator` (محرك الفواتير)، والتصدير CSV بـ BOM، والتواريخ ميلادية؛ إصلاح: جدول الأسطر في RTL كان يوسّع الصفحة على 768px (`contain: paint`)؛ 73 نصًا جديدًا في `i18n_web.py` | ✅ تمت الموافقة |
| الموافقة على خطة المرحلة 3 (الترقيم من الخادم مؤجّل للمرحلة 7) | ✅ |
| الموافقة على المرحلة 2 من إعادة تصميم الويب؛ عرض خطة المرحلة 3 (المكونات المشتركة واختصارات الكيبورد) | ✅ |
| إعادة تصميم الويب بـ MudBlazor، المرحلة 2: الحزمة والثيم (`ErpTheme`) وخط Cairo والتخطيط (`MudRTLProvider` حسب اللغة، الوضع الليلي في كوكي `theme`، بحث عن شاشة) والقائمة المجمّعة (`NavGroups.cs`) و`erp.css`؛ صفحات الويب القديمة تأخذ ألوان الثيم عبر متغيرات `retailstore.css`؛ 4 نصوص جديدة في `i18n_web.py` | ✅ تمت الموافقة |
| التسليم: حذف البيانات التجريبية من قاعدة الاستضافة بلا `BACKUP DATABASE`: `ServerDataCopy` (نسخة كل الجداول في ملف Access وعدّ الصفوف) بديلًا بعد سؤال، ورفض الحذف مرة ثانية | ✅ |
| التسليم، الخطوة 5: الواجهة الجديدة من الحزمة مربوطة بقاعدة الاستضافة: القائمة الجانبية ظهرت و`RunAllTests` نجح كله (عدا `TestQueries` المتخطّى لأن القاعدة فيها بيانات). التالي: `MakeAccde.vbs`، ثم تنظيف قاعدة الاستضافة من البيانات التجريبية قبل التسليم | ✅ |
| التسليم، الخطوة 5: القائمة الجانبية فارغة في واجهة جديدة على شاشة عريضة: عناصرها وأزرار الرأس انزاحت بمقدار العرض الزائد (شاشة من اليمين لليسار) فاختفت خلف المربعات. `FitControls` يعيد مكان العناصر التي لا تحرّكها المواصفة ثم يحرّك الممددة | ✅ |
| التسليم، الخطوة 5: `RunAllTests` الثالث (بناء جديد من الحزمة): كله نجح عدا `TestOfficeSync`. السبب الحقيقي: في VBA `Date - Date` رقم `Double` و`IsDate` عليه False، فعدّ `OfficeSyncDue` الوقت «لم يعمل قط». الدالة تقبل `IsNumeric` والاختبار يستخدم `DateAdd`؛ `TestRepDays` نجح | ✅ |
| التسليم، الخطوة 5: `RunAllTests` الثاني على الخادم: نجح 7 من الإصلاحات وبقي اختباران. `TestOfficeSync`: التقريب إلى الثانية لم يكفِ (التاريخ رقم عشري)، فصارت الدقائق تُعدّ من الثواني الصحيحة (`WholeMinutes`، مثل `OfficeSyncRules`). `TestRepDays` «ملخص اليوم»: السبب غير معروف بعد، فصار الفحص يكتب القيم الأربع والأوقات عند الفشل | ✅ |
| التسليم، الخطوة 5: أول `RunAllTests` على جهاز صاحب المشروع (مربوط بالخادم): فشلت 9 اختبارات من 52. الأسباب: `AS Currency` كلمة محجوزة (3141، سبع شاشات)؛ `SET ... InTransit <> 0` من محوّل 5C (3144، ثلاثة اختبارات)؛ متغير `ByRef` في استدعاءين بتعبير واحد (اختباران)؛ `DLookup` لا يرى المعاملة على الخادم (`FindProductCode`)؛ `Now()` في SQL بساعة الخادم (`SqlNow`، 27 موضعًا)؛ كسور الثانية في `DateDiff` (`WholeSecond`)؛ اختبار التفعيل بسر التطوير (`ActivationCodeWith`). اختبارات جديدة لكل نمط | ✅ |
| التسليم، الخطوة 4 تمت: الموقع المرفوع يدويًا يعمل ويقرأ قاعدة الاستضافة، والدخول الأول بـ `admin` تم؛ التالي الخطوة 5 (Access وACCDE) | ✅ |
| التسليم، الخطوة 4: صاحب المشروع رفع ملفات الموقع يدويًا (FTP) بدل `deploy_web.py upload`؛ أُضيفت خطوات الرفع اليدوي إلى `docs/88` (المحتوى لا المجلد، بلا `App_Data` وملفات التطوير، حذف `app_offline.htm`، صلاحية الكتابة، حجم الملفات)؛ التالي `deploy_web.py check` والدخول الأول | ✅ |
| التسليم، الخطوة 4: النشر نجح ثم توقف الرفع بـ FTPS في أول ملف (`TimeoutError` في `ssl unwrap`: خادم الاستضافة لا يرسل إغلاق TLS لاتصال البيانات). الإصلاح `SafeFtpTls`: جلسة TLS نفسها لاتصال البيانات، وانتظار إغلاق TLS 5 ثوانٍ بحد أقصى، ثم FIN ورد 226 قبل إغلاق الاتصال، وفحص `SIZE` بعد كل ملف؛ وأخطاء FTP رسائل لا تتبّع. جُرّب على خادم FTPS حقيقي (pyftpdlib) ومنه خادم لا يرسل إغلاق TLS: `ftplib.FTP_TLS` يفشل والجديد يرفع 20 ميجابايت كاملة؛ وكشفت التجربة أن الإغلاق الفوري يقطع الملف (98304 من 300000 بايت) مع رد 226، فمُنع (`FtpsServerTests`) | ✅ |
| التسليم، الخطوة 3 تمت على قاعدة الاستضافة (SQL Server 16): `RetailStore_Schema.sql` 10 أجزاء و`RetailStore_Queries.sql` 521 جزءًا بلا خطأ. وإصلاح صغير: جواب `غ` (زر y في لوحة المفاتيح العربية) أنهى `deploy_web.py sql` بصمت؛ صار `غ` = نعم و`ى` = لا، وأي جواب آخر يُسأل عنه مرة أخرى (`confirm`)، و«لا» تطبع Nothing was run | ✅ |
| التسليم، الخطوة 3: `sql-check` نجح بكل الصلاحيات، و`deploy_web.py sql` حفظ الأجزاء 1-8 من `RetailStore_Schema.sql` (الجداول والفهارس والعلاقات) ثم توقف في الجزء 9 (`READ_COMMITTED_SNAPSHOT`) بالخطأ 3998: الأداة اتصلت داخل معاملة (`autocommit=False`) و`ALTER DATABASE` مرفوض فيها، و`XACT_ABORT ON` جعل المعاملة غير قابلة للحفظ. الإصلاح: الاتصال `autocommit`، والسكربت لا يجرّب `ALTER DATABASE` داخل معاملة (`@@TRANCOUNT`) ويتراجع في `CATCH` (`XACT_STATE()`)، ورسالة الجزء تذكر أول أمر لا التعليق. `RunSchemaScript` في Access بلا معاملة فلا يتأثر | ✅ |
| التسليم، الخطوة 3: `sql-check` نجح الاتصال على قاعدة الاستضافة (SQL Server 16) لكنه نبّه لأن المستخدم ليس `db_owner` (له قراءة / كتابة وإنشاء الجداول). صار يفحص كل صلاحية لازمة وحدها (`PERMISSION_CHECKS`: CREATE TABLE، ALTER / REFERENCES على dbo، CREATE VIEW، المخطط [en]، SELECT / INSERT / UPDATE / DELETE) ويذكر الناقص فقط | ✅ |
| التسليم على جهاز صاحب المشروع، الخطوة 3: `deploy_web.py init` كان يضيع كل الإجابات عند عنوان بلا `https://` أو إجابة غير نعم / لا، وCtrl+C وخطأ SQL Server 18456 (رُفض الدخول) ظهرا تتبّعًا (traceback). الإصلاح: كل إجابة خاطئة يُسأل عنها مرة أخرى، و`https://` يُكمَّل، والأمر الجديد `sql-check`، ورسائل واضحة لـ 18456 / 4060 / عدم الرد ولجزء السكربت الذي فشل (`InitAnswersTests`، `SqlErrorTests` تفشل بدونه). الـ 18456 نفسه: بيانات الدخول عند صاحب المشروع (كلمة المرور / المستخدم / إعطاؤه القاعدة) | ✅ |
| إصلاح من جهاز صاحب المشروع (Windows، المستودع على `E:`): 9 اختبارات فشلت: `test_queries.StaticModuleTests` كان يقرأ `gen_queries.py` (مسار مبني باستبدال `/`)، و`release.py` / `deploy_web.py` توقفا بـ `ValueError` في `os.path.relpath` بين قرصين؛ الإصلاح `os.path.join` و`shown(...)`، واختبارات `WindowsPathTests` تفشل بدونه. `release.py secret` و`package` و`check` نجحت على جهازه | ✅ |
| الموافقة على 7د (اكتملت الخطة 7)؛ اختيار صاحب المشروع للخطوة التالية: مساعدة التسليم الفعلي (`docs/88` القسم 3) قبل أي ميزة جديدة | ✅ |
| 7د: التجهيز للتسليم: استضافة Windows مشتركة بـ SQL Server والرفع بـ FTP (`deploy_web.py`، `/health`)، وسر التفعيل وحزمة التسليم (`release.py`)، وملف ACCDE (`MakeAccde.vbs`)، ودليل التثبيت (`docs/88`) | ✅ تمت الموافقة |
| تشغيل كل الاختبارات لـ 7د: 1607 Python (14 متخطّاة) و109 xUnit، كلها ناجحة | ✅ |
| الموافقة على 7ج؛ بدء 7د (التجهيز للتسليم): سؤال صاحب المشروع عن قرار الاستضافة قبل الكود | ✅ |
| 7ج: إكمال الويب (المرتجعات، وتصفية الكاشير، والتسوية البنكية، والقيد اليدوي) والفاتورة والتحصيل من تطبيق المندوب (`docs/87`) | ✅ تمت الموافقة |
| تشغيل كل الاختبارات لـ 7ج: 1574 Python (13 متخطّاة) و106 xUnit، كلها ناجحة | ✅ |
| الموافقة على 7ب؛ بدء 7ج | ✅ |
| 7ب: إكمال برنامج Windows: المرتجع وسند القبض وتصفية الكاشير وباركود الميزان (`docs/86`) | ✅ تمت الموافقة |
| تشغيل كل الاختبارات لـ 7ب: 1564 Python (13 متخطّاة) و101 xUnit، كلها ناجحة | ✅ |
| الموافقة على 7أ؛ بدء 7ب | ✅ |
| 7أ: الفاتورة الإلكترونية بـ C# وخدمة Windows لمهام المكتب (`docs/85`) | ✅ تمت الموافقة |
| تشغيل كل الاختبارات لـ 7أ: 1541 Python (13 متخطّاة) و97 xUnit، كلها ناجحة | ✅ |
| الموافقة على 6ح؛ اختيار الخطة 7: 7أ الفاتورة الإلكترونية بـ C# وخدمة مهام المكتب، ثم 7ب برنامج Windows، ثم 7ج الويب، ثم 7د التسليم | ✅ |
| 6ح: إبقاء Access للمكتب ومهام المكتب (`docs/84`) | ✅ تمت الموافقة |
| تشغيل كل الاختبارات لـ 6ح: 1531 Python (13 متخطّاة) و84 xUnit، كلها ناجحة | ✅ |
| الموافقة على 6ز؛ قرار 6ح: Access يبقى للمكتب ولا يُستغنى عنه، وiOS عند الطلب؛ بدء 6ح | ✅ |
| 6ز: نقطة البيع على Windows بلا إنترنت، وإعدادات قاعدة البيانات (`docs/83`) | ✅ تمت الموافقة |
| تشغيل كل الاختبارات لـ 6ز: 1512 Python (13 متخطّاة) و81 xUnit، كلها ناجحة | ✅ |
| الموافقة على 6و؛ بدء 6ز (نقطة البيع على Windows بلا إنترنت، وشاشة إعدادات قاعدة البيانات) | ✅ |
| 6و: المؤشرات المالية ومركز التقارير على الويب (`docs/82`) | ✅ تمت الموافقة |
| تشغيل كل الاختبارات قبل تقرير 6و: 1506 Python (13 متخطّاة) و73 xUnit، كلها ناجحة | ✅ |
| الموافقة على 6هـ؛ ترتيب صاحب المشروع: 6و المؤشرات المالية ومركز التقارير على الويب، ثم 6ز نقطة البيع على Windows بلا إنترنت بشاشة إعدادات القاعدة (محلية / بعيدة) للمدير؛ بدء 6و | ✅ |
| قاعدة جديدة: الرد بالعامية المصرية من اليمين للشمال | ✅ |
| 6هـ: الخزينة والبنوك والمحاسبة والتقارير ولوحة التحكم على الويب (`docs/81`) | ✅ تمت الموافقة |
| تشغيل كل الاختبارات قبل تقرير 6هـ: 1498 Python (13 متخطّاة) و67 xUnit، كلها ناجحة | ✅ |
| الموافقة على 6د؛ بدء 6هـ | ✅ |
| 6د: المشتريات والمخزون والمخازن على الويب (`docs/80`) | ✅ تمت الموافقة |
| تشغيل كل الاختبارات قبل تقرير 6د: 1496 Python (13 متخطّاة) و61 xUnit، كلها ناجحة | ✅ |
| الموافقة على 6ج؛ بدء 6د | ✅ |
| 6ج: المبيعات ونقطة البيع على الويب (`docs/79`) | ✅ تمت الموافقة |
| تشغيل كل الاختبارات قبل تقرير 6ج: 1494 Python (13 متخطّاة) و52 xUnit، كلها ناجحة | ✅ |
| الموافقة على 4د؛ بدء 6ج | ✅ |
| 4د: تطبيق المندوب على Android (`docs/78`) | ✅ تمت الموافقة |
| الموافقة على 6ب؛ بدء 4د | ✅ |
| 6ب: الـ APIs وتوثيقها (`docs/77`) | ✅ تمت الموافقة |
| الموافقة على 6أ؛ بدء 6ب | ✅ |
| قاعدة جديدة: في آخر كل مهمة تذكير بـ `/clear` وإعطاء برومبت المهمة التالية | ✅ |
| 6أ: أساس نسخة الويب (`docs/76`) | ✅ تمت الموافقة |
| قرار الاستضافة: يُؤجَّل إلى التسليم؛ تبدأ 6أ | ✅ |
| الموافقة على عروض الأسعار؛ برومبت المهمة التالية بلا `/continue` في أوله (التطبيق السحابي يفهمه استئنافًا لجلسة طرفية) | ✅ |
| عروض الأسعار للعملاء (`docs/75`) | ✅ تمت الموافقة |
| الموافقة على أوامر الشراء؛ بدء عروض الأسعار | ✅ |
| أوامر الشراء واقتراح الشراء (`docs/74`) | ✅ تمت الموافقة |
| الموافقة على قوائم الأسعار؛ بدء أوامر الشراء | ✅ |
| قوائم الأسعار (`docs/73`) | ✅ تمت الموافقة |
| الموافقة على الوحدات المتعددة للصنف؛ بدء قوائم الأسعار | ✅ |
| الوحدات المتعددة للصنف (`docs/72`) | ✅ تمت الموافقة |
| الموافقة على 5د؛ بدء الوحدات المتعددة للصنف | ✅ |
| 5د: الاستعلامات والتقارير على الخادم (`docs/71`) | ✅ تمت الموافقة |
| الموافقة على 5ج؛ بدء 5د | ✅ |
| 5ج: البرنامج كاملًا على SQL Server (`docs/70`) | ✅ تمت الموافقة |
| اختيار الوحدات من `docs/69`: 1 ثم 2 ثم 4 ثم 3؛ والبدء بـ 5ج | ✅ |
| الموافقة على 5ب؛ قرار الخطة 6 (Blazor، و.NET 10، وMAUI Blazor Hybrid، وكل التوصيات)؛ تثبيت .NET SDK 10 في بيئة التطوير وبناء Blazor وxUnit بنجاح؛ دراسة الوحدات المتبقية (`docs/69`) | ✅ |
| 5ب: نقل البيانات إلى SQL Server (`docs/68`) | ✅ تمت الموافقة |
| الموافقة على 5أ | ✅ |
| 5أ: سكربت SQL Server (`docs/67`) | ✅ تمت الموافقة |
| الموافقة على عجز المندوب سلفة عليه | ✅ |
| عجز المندوب سلفة عليه (`docs/66`) | ✅ تمت الموافقة |
| الموافقة على تحسينات الأصول الثابتة | ✅ |
| تحسينات الأصول الثابتة (`docs/65`) | ✅ تمت الموافقة |
| الموافقة على 4ج وكل الميزات القديمة المنتظرة؛ قرارات: حد ائتمان المندوب كما هو، وعجز المندوب سلفة عليه، والتالي تحسينات الأصول الثابتة | ✅ |
| قائمة «كل المتبقي» (القسم 6) بطلب صاحب المشروع | ✅ |
| 4ج: خط السير والزيارات وحدود المندوب (`docs/64`) | ✅ تمت الموافقة |
| الاستمرار على السحابة بطلب صاحب المشروع، مع تحديث ملفات Markdown بعد كل عملية | ✅ |
| الموافقة على 4ب، وإضافة دليل Claude Code CLI وهذا الملف | ✅ |
| 4ب: يوم المندوب والبيع من السيارة (`docs/63`) | ✅ تمت الموافقة |
| 4أ: طلبيات العملاء وحجز الكمية (`docs/62`) | ✅ تمت الموافقة |
| 2هـ: أذونات التسليم والاستلام (`docs/61`) | ✅ تمت الموافقة |
| ما قبل ذلك | في `README.md` وسجل التنفيذ في `docs/51` |

## 6) كل المتبقي (يُحدَّث مع كل عملية)
**أ) ميزات تنتظر موافقة صاحب المشروع:** الرسائل SMS / WhatsApp (`docs/127`)؛ والدفعات 8هـ-1 إلى 8ك (`docs/96`-`109`). تمت الموافقة على المرفقات (`docs/126`) في 2026-12-17. تمت الموافقة على الصلاحية والتشغيلات وتكاليف الاستيراد والتجميع والموارد البشرية وسير الاعتماد (`docs/121`-`125`) في 2026-12-12. تمت الموافقة على ضريبة كسب العمل ونقاط الولاء والأرقام التسلسلية والمقاسات والألوان (`docs/117`-`120`) في 2026-12-12. تمت الموافقة على التأمينات المصرية (`docs/116`) والبيع بالتقسيط (`docs/115`) في 2026-12-11. تمت الموافقة على 8ل-ب (`docs/112`) ورسم المبيعات (`docs/113`) في 2026-12-10. إعادة تصميم الواجهة بـ MudBlazor (`docs/ui-inventory.md`) اكتملت بمراحلها 1-7 (الويب، ونقطة البيع على Windows، وتطبيق المندوب) وتمت الموافقة على آخر دفعة (7و) في 2026-12-04. (وافق على 7د `docs/88`، و7ج `docs/87`، و7ب `docs/86`، و 7أ `docs/85`، و 6ح `docs/84`، و على 6ز `docs/83`، و6و `docs/82`، و 6هـ `docs/81`، و6د `docs/80`، و6ج `docs/79`، و 4د `docs/78`، و6ب `docs/77`، و6أ `docs/76`، وعروض الأسعار `docs/75`، و 4ج، والميزات القديمة `docs/13`-`34`، و`docs/65`، و`docs/66`، و5أ-5د `docs/67`-`71`، والوحدات المتعددة `docs/72`، وقوائم الأسعار `docs/73`، وأوامر الشراء `docs/74`.)

**أ1) تم الاختيار:** من `docs/69` القسم 2أ، بالترتيب: 1 الوحدات المتعددة للصنف، 2 قوائم الأسعار، 4 أوامر الشراء واقتراح الشراء، 3 عروض الأسعار. **بُنيت كلها** (`docs/72`-`75`).

**أ2) مطلوب تنفيذه بقرار صاحب المشروع (بالترتيب):**
1. ~~تحسينات الأصول الثابتة~~: نُفّذت (`docs/65`) وتمت الموافقة. لم يُضف: الفاتورة الإلكترونية لبيع الأصل (اختيارية لاحقًا).
2. ~~عجز المندوب سلفة عليه~~: نُفّذ (`docs/66`) وتمت الموافقة.

**ب) مراحل مخططة لم تبدأ** (الخطة `docs/51`):
| المرحلة | المحتوى |
|---|---|
| 6أ | ✅ تمت الموافقة (`docs/76`): الأساس والدخول والصلاحيات والقالب العربي وشاشات البيانات الأساسية ومنطق القيود بـ C# |
| 6ب | ✅ تمت الموافقة (`docs/77`): REST `/api/v1` بـ JWT، وصلاحية لكل عملية، وسجل التدقيق، وشاشات البيانات، وعمل المندوب، وOpenAPI |
| 4د | ✅ تمت الموافقة (`docs/78`): تطبيق Android بلا إنترنت ثم مزامنة، وطلبية العميل، والزيارات، وطابعة بلوتوث. لم يُبنَ: الفاتورة والتحصيل من التطبيق (مع 6ج) |
| 6ج | ✅ تمت الموافقة (`docs/79`): نقطة البيع، والفواتير بطباعتها ورمز QR، وسندات القبض، وAPI البيع والتحصيل؛ الترحيل بـ C#. لم يُبنَ: مرتجع المبيعات على الويب، والتوقيع والإرسال للهيئة من C#، والفاتورة والتحصيل من تطبيق المندوب |
| 6د | ✅ تمت الموافقة (`docs/80`): فاتورة شراء، وفواتير المشتريات، وسندات الصرف، والمخزون وكارت الصنف، والتحويل بين المخازن، وAPI؛ الترحيل بـ C#. لم يُبنَ: المرتجعات، والجرد، والإضافة والخصم اليدوي، والفاتورة من إذن أو أمر شراء |
| 6هـ | ✅ تمت الموافقة (`docs/81`): الخزينة وحركة الصناديق، وسندات النقدية والتحويل، والحركات البنكية، وقيود اليومية وتحديثها، وكشف الحساب، وميزان المراجعة، والقوائم المالية، ولوحة التحكم، وAPI. لم يُبنَ: تصفية الكاشير، والسلفة والعمولة، والتسوية البنكية، والقيد اليدوي، والشيكات، والمؤشرات المالية، ومركز التقارير التشغيلية |
| 6و | ✅ تمت الموافقة (`docs/82`): المؤشرات المالية الأربعة في لوحة التحكم، ومركز التقارير بتقاريره الـ 61 (طباعة وتصدير)، وAPI. لم يُبنَ: الرسوم البيانية، وصفحة لكل صندوق ويوم، وملف PDF، وأعمار الديون والإقرار الضريبي |
| 6ز | ✅ تمت الموافقة (`docs/83`): برنامج Windows يبيع بلا اتصال ويرسل الفواتير بأرقام الجهاز مرة واحدة، وإيصال برمز QR ودرج النقود، وشاشة إعدادات قاعدة البيانات (محلية أو بعيدة) لمدير النظام. لم يُبنَ: المرتجع وسند القبض وتصفية الكاشير من البرنامج، والميزان، وتغيير كلمة المرور منه |
| 6ح | ✅ تمت الموافقة (`docs/84`): Access يبقى للمكتب؛ «مهام المكتب» تحدّث القيود وترسل الفواتير الإلكترونية لمستندات الويب والأجهزة من جهاز Access واحد، وتنبيه المدير في الموقع. لم يُبنَ: تطبيق iOS (عند الطلب) |
| 7ب | ✅ تمت الموافقة (`docs/86`): المرتجع وسند القبض وتصفية الكاشير في برنامج Windows (بالاتصال فقط، لا تتكرر)، وباركود الميزان في Access وبرنامج Windows. لم يُبنَ: هذه المستندات بلا اتصال، والميزان المتصل بالجهاز مباشرة، وتغيير كلمة المرور من البرنامج |
| 7ج | ✅ تمت الموافقة (`docs/87`): مرتجعات المبيعات والمشتريات، وتصفية الكاشير، والتسوية البنكية، والقيد اليدوي على الموقع والـ API، والفاتورة والتحصيل من تطبيق المندوب باسم يومه المفتوح. لم يُبنَ: المرتجع من تطبيق المندوب وفاتورته بلا اتصال، والشيكات والأصول والرواتب والموازنة على الموقع |
| 7د | ✅ تمت الموافقة (`docs/88`): استضافة Windows مشتركة بـ SQL Server والرفع بـ FTP (`deploy_web.py`)، وسر التفعيل وحزمة التسليم (`release.py`)، وACCDE (`MakeAccde.vbs`)، ودليل التثبيت. لم يُعمل هنا: الرفع الفعلي وبناء ACCDE (يتمان على جهاز صاحب المشروع)؛ والنسخ الاحتياطي من البرنامج على الاستضافة المشتركة (يُستعمل نسخ لوحة التحكم) |
| 7أ | ✅ تمت الموافقة (`docs/85`): الفاتورة الإلكترونية بـ C# (السعودية ومصر) وخدمة Windows لمهام المكتب بلا Access مفتوح. لم يُبنَ: تسجيل الجهاز لدى الهيئة من C# (يبقى في Access)، وزر إرسال في الموقع |

**ج) قرارات مطلوبة من صاحب المشروع:**
- **مطلوب:** مراجعة الخطة 8 (`docs/89`) وقراراتها الثمانية في القسم 4 (التفعيل والنسخ الاحتياطي وشاشة SQL Server على الويب، واستيراد Excel، والطباعة، ونقاط اللمس، والـ API، والترتيب).
- **تم (7د):** الاستضافة = استضافة Windows مشتركة فيها SQL Server والرفع بـ FTP (`docs/88`)؛ وسر التفعيل يصنعه `tools/release.py` على جهاز صاحب المشروع.
- **تم:** حد ائتمان المندوب يبقى كما نُفّذ (`docs/64`)؛ عجز المندوب سلفة عليه (البند أ2).

**د) تحسينات اختيارية ذُكرت ولم تُطلب:**
- **نقل باقي شاشات Access إلى الويب** (نحو 60 شاشة من 84: الطلبيات وعروض الأسعار وأوامر الشراء وقوائم الأسعار والجرد والأذونات والمندوبين من المكتب والإقفال والأصول والرواتب والموازنة والإعدادات والمستخدمين والصلاحيات …): **مؤجَّل بطلب صاحب المشروع (2026-12-04)**، لا تُكتب خطته حتى يطلبها. القرار الحالي `docs/84`: Access يبقى برنامج المكتب.
- ~~التأمينات المصرية~~: بُنيت (`docs/116`). ~~ضريبة كسب العمل المصرية~~: بُنيت (`docs/117`). لم يُبنَ: التأمين الصحي الشامل وصندوق الشهداء.
- وحدات (ب) و(ج) في `docs/69`: تُبنى في نسخة الويب ما لم يُطلب غير ذلك. الوحدة 8 (العروض والخصومات) بُنيت في الثلاثة (`docs/114`)، والوحدة 12 (البيع بالتقسيط) في Access والويب (`docs/115`)، والوحدة 9 (نقاط الولاء وبطاقات الهدايا) في Access والويب (`docs/118`)، والوحدة 10 (الأرقام التسلسلية والضمان) في Access والويب (`docs/119`)، والوحدة 11 (المقاسات والألوان) في Access والويب (`docs/120`).

**و) أدوات الخطة 6:** .NET SDK 10 يُثبَّت في بيئة السحابة بـ `apt-get install -y dotnet-sdk-10.0` (البيئة مؤقتة، فيُثبَّت في كل جلسة). يُبنى هنا Blazor واختبارات xUnit فقط؛ MAUI لـ Windows وAndroid وiOS يُبنى على جهازك.

**هـ) تجارب لا تتم إلا على جهازك** (لا يوجد Access ولا Windows في بيئة التطوير):
- التشغيل الفعلي داخل Access لكل الميزات: `BuildFrontEnd.vbs` ثم `RunAllTests`.
- الطباعة على الطابعات وطابعة الملصقات، وشاشات اللمس، وقراءة رقم الجهاز للتفعيل.
- الربط الفعلي مع منصة فاتورة (ZATCA) ومنظومة مصر، ببيانات حساب حقيقية.
- التسليم (`docs/88` القسم 3): `release.py secret` و`package`، ثم `BuildFrontEnd.vbs` من الحزمة و`MakeAccde.vbs`، و`deploy_web.py all` للموقع (FTP لا يصل من السحابة).
