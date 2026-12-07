# RetailStoreAccess – نظام إدارة محل تجاري (Microsoft Access)

نظام متكامل لإدارة محل تجاري: المنتجات، المخزون، المبيعات (POS)، المشتريات، العملاء، الموردون، المصروفات، الأرباح، التقارير، الصلاحيات، والنسخ الاحتياطي، مع دعم متطلبات ضريبة القيمة المضافة والفوترة الإلكترونية (فاتورة) في السعودية.

## العمل على المشروع من Claude Desktop

افتح المجلد في تبويب **Code** في Claude Desktop. التجهيز والأوامر وطريقة العمل في [docs/00-Claude-Desktop.md](docs/00-Claude-Desktop.md).

**تنزيل المشروع وتشغيل كل تطبيق فيه على Windows خطوة بخطوة:** [docs/00-Run-Locally.md](docs/00-Run-Locally.md).

**من الطرفية على جهازك (Claude Code CLI):** [docs/00-Claude-CLI.md](docs/00-Claude-CLI.md). حالة العمل والخطوة التالية في [docs/dev/05-Progress.md](docs/dev/05-Progress.md)، ويُحدَّث بعد كل عملية. اكتب `/continue` لتكمل من حيث توقّف العمل. **في تطبيق Claude على السحابة** لا تبدأ الرسالة بـ `/continue` (يفهمها التطبيق استئنافًا لجلسة طرفية فيرفضها)، بل اكتب «تابع الخطة …» بكلمات عادية.

## للمطوّرين ولأي ذكاء اصطناعي آخر

| الملف | المحتوى |
|---|---|
| [AGENTS.md](AGENTS.md) | تعليمات أي أداة ذكاء اصطناعي، مثل Claude وChatGPT/Codex وGemini وCursor وCopilot: القواعد والأوامر وخطوات إضافة ميزة. Claude يقرؤها عبر [CLAUDE.md](CLAUDE.md) |
| [docs/dev/01-Architecture.md](docs/dev/01-Architecture.md) | بنية المشروع: كيف يولّد Python كود Access، وخطوات البناء، ودور كل وحدة |
| [docs/dev/02-Database.md](docs/dev/02-Database.md) | قاعدة البيانات: المبادئ، والجداول حسب المجال، والنموذج المحاسبي، والصلاحيات، وحدود Access |
| [docs/dev/03-Forms.md](docs/dev/03-Forms.md) | الشاشات: أنواعها، وخاصية Tag، والأحداث العامة، والتسمية، وقواعد الشكل |
| [docs/dev/04-Workflow.md](docs/dev/04-Workflow.md) | طريقة العمل والتفكير، وكل قواعد Access مع سبب كل قاعدة، وتشخيص الأخطاء |
| [docs/dev/05-Progress.md](docs/dev/05-Progress.md) | حالة العمل: آخر عملية، وما ينتظر الموافقة، والخطوة التالية (يُحدَّث بعد كل عملية) |
| [docs/dev/Screens-Index.md](docs/dev/Screens-Index.md) | فهرس كل الشاشات (مولَّد) |

## مراحل التنفيذ

| المرحلة | الموضوع | الحالة | الملف |
|---|---|---|---|
| 1 | تحليل النظام | ✅ تمت الموافقة | [docs/01-System-Analysis.md](docs/01-System-Analysis.md) |
| 2 | تصميم الجداول | ✅ تمت الموافقة | [docs/02-Table-Design.md](docs/02-Table-Design.md) · [مرجع الجداول](docs/02-Tables-Reference.md) |
| 3 | العلاقات | ✅ تمت الموافقة | [docs/03-Relationships.md](docs/03-Relationships.md) · [مرجع العلاقات](docs/03-Relationships-Reference.md) |
| 4 | الاستعلامات | ✅ تمت الموافقة | [docs/04-Queries.md](docs/04-Queries.md) · [مرجع الاستعلامات](docs/04-Queries-Reference.md) |
| 5 | النماذج | ✅ تمت الموافقة | [docs/05-Forms.md](docs/05-Forms.md) |
| 6 | نظام المبيعات | ✅ تمت الموافقة | [docs/06-Sales.md](docs/06-Sales.md) |
| 7 | المشتريات والمخزون | ✅ تمت الموافقة | [docs/07-Purchases-Inventory.md](docs/07-Purchases-Inventory.md) |
| 8 | التقارير | ✅ تمت الموافقة | [docs/08-Reports.md](docs/08-Reports.md) |
| 9 | لوحة التحكم | ✅ تمت الموافقة | [docs/09-Dashboard.md](docs/09-Dashboard.md) |
| 10 | المستخدمون والصلاحيات والنسخ الاحتياطي | ✅ تمت الموافقة | [docs/10-Security.md](docs/10-Security.md) |
| 11 | الاختبار الشامل والبيانات التجريبية | ✅ تمت الموافقة | [docs/11-Testing-Demo.md](docs/11-Testing-Demo.md) |
| 12 | دليل الاستخدام | ✅ تمت الموافقة | [docs/12-User-Guide.md](docs/12-User-Guide.md) |
| + | طباعة ملصقات الباركود | ✅ تمت الموافقة | [docs/13-Barcode-Labels.md](docs/13-Barcode-Labels.md) |
| + | لوحة التحكم الجديدة والإحصائيات بالرسوم البيانية | ✅ تمت الموافقة | [docs/14-Dashboard-Charts.md](docs/14-Dashboard-Charts.md) |
| + | نقطة بيع المطاعم (شاشة لمس) | ✅ تمت الموافقة | [docs/15-Restaurant-POS.md](docs/15-Restaurant-POS.md) |
| + | نقطة بيع الكافيهات (شاشة لمس) | ✅ تمت الموافقة | [docs/16-Cafe-POS.md](docs/16-Cafe-POS.md) |
| + | الخزينة والصناديق وتصفية الكاشير وتقارير المصروفات | ✅ تمت الموافقة | [docs/17-Treasury.md](docs/17-Treasury.md) |
| + | قيود اليومية ودليل الحسابات وميزان المراجعة | ✅ تمت الموافقة | [docs/18-Journal.md](docs/18-Journal.md) |
| + | صلاحيات الشاشات لكل مستخدم، وحساب المبرمج، وتفعيل البرنامج على جهاز محدد | ✅ تمت الموافقة | [docs/19-Permissions-Activation.md](docs/19-Permissions-Activation.md) |
| + | شجرة الحسابات (5 مستويات) والقيود اليدوية وميزان المراجعة بالمستويات | ✅ تمت الموافقة | [docs/20-Accounts-Manual-Entries.md](docs/20-Accounts-Manual-Entries.md) |
| + | كشف الحساب ودفتر الأستاذ | ✅ تمت الموافقة | [docs/21-Ledger.md](docs/21-Ledger.md) |
| + | القوائم المالية: قائمة الدخل والميزانية العمومية مع المقارنة | ✅ تمت الموافقة | [docs/22-Financial-Statements.md](docs/22-Financial-Statements.md) |
| + | إقفال الفترات وإقفال السنة المالية | ✅ تمت الموافقة | [docs/23-Period-Closing.md](docs/23-Period-Closing.md) |
| + | إقرار ضريبة القيمة المضافة: خانات نموذج الهيئة، الاعتماد وقيد التسوية، السداد | ✅ تمت الموافقة | [docs/24-VAT-Return.md](docs/24-VAT-Return.md) |
| + | أعمار الديون، تاريخ الاستحقاق، ربط السداد بالفواتير، إيقاف الآجل للمتأخرين | ✅ تمت الموافقة | [docs/25-Aging.md](docs/25-Aging.md) |
| + | البنوك، تسوية مدى بعمولتها، الإيداع والسحب، التسوية البنكية | ✅ تمت الموافقة | [docs/26-Banks.md](docs/26-Banks.md) |
| + | الشيكات الواردة والصادرة: تحت التحصيل، محصَّل، مرتد | ✅ تمت الموافقة | [docs/27-Cheques.md](docs/27-Cheques.md) |
| + | الأصول الثابتة والإهلاك الشهري والبيع أو الاستبعاد | ✅ تمت الموافقة | [docs/28-Fixed-Assets.md](docs/28-Fixed-Assets.md) |
| + | الرواتب: مسير شهري، التأمينات، خصم السلف، القيد والصرف | ✅ تمت الموافقة | [docs/29-Payroll.md](docs/29-Payroll.md) |
| + | مراكز التكلفة والفروع: توزيع القيود وقائمة دخل لكل مركز | ✅ تمت الموافقة | [docs/30-Cost-Centers.md](docs/30-Cost-Centers.md) |
| + | الموازنة التقديرية: شهرية لكل حساب ومركز، والمقارنة بالفعلي والانحراف | ✅ تمت الموافقة | [docs/31-Budget.md](docs/31-Budget.md) |
| + | المصروفات المتكررة، وشاشة «المحاسبة والمالية» لكل شاشات الحسابات | ✅ تمت الموافقة | [docs/32-Recurring-Expenses.md](docs/32-Recurring-Expenses.md) |
| + | سجل التدقيق: من أضاف أو عدّل أو حذف، والقيم قبل وبعد | ✅ تمت الموافقة | [docs/33-Audit-Trail.md](docs/33-Audit-Trail.md) |
| + | المؤشرات المالية في لوحة التحكم: هامش الربح، دوران المخزون، فترة التحصيل، السيولة | ✅ تمت الموافقة | [docs/34-Financial-Indicators.md](docs/34-Financial-Indicators.md) |
| + | خطة العملات المتعددة والمندوبين والواجهة الإنجليزية | 📋 خطة | [docs/35-Plan-Currency-Reps-Language.md](docs/35-Plan-Currency-Reps-Language.md) |
| + | العملات المتعددة: عملة ومعامل لكل مستند، والترحيل بالمكافئ بالريال | ✅ تمت الموافقة | [docs/36-Currencies.md](docs/36-Currencies.md) |
| + | المندوبين: عملاء المندوب، والأهداف الشهرية، ومسير العمولات وقيده وصرفه، وتقارير الأداء | ✅ تمت الموافقة | [docs/37-Sales-Reps.md](docs/37-Sales-Reps.md) |
| + | الواجهة الإنجليزية: ملف واجهة بالإنجليزية من اليسار لليمين على نفس البيانات، والرسائل والتقارير مترجمة | ✅ تمت الموافقة | [docs/38-English-Interface.md](docs/38-English-Interface.md) |
| + | الأسماء الإنجليزية للحسابات وطرق الدفع وأنواع القيود وحركات المخزون: القوائم المالية والقيود بالإنجليزية | ✅ تمت الموافقة | [docs/39-English-Master-Data.md](docs/39-English-Master-Data.md) |
| + | الأسماء الإنجليزية للأدوار والصلاحيات والشاشات والتصنيفات والوحدات وأنواع المصروفات | ✅ تمت الموافقة | [docs/39-English-Master-Data.md](docs/39-English-Master-Data.md) |
| + | الأسماء الإنجليزية للعملاء والموردين والصناديق والبنوك ومراكز التكلفة والمندوبين | ✅ تمت الموافقة | [docs/40-English-Party-Names.md](docs/40-English-Party-Names.md) |
| + | أسماء المجموعات بالإنجليزية في شاشتي الصلاحيات (المبيعات، الحسابات…) | ✅ تمت الموافقة | [docs/41-English-Permission-Groups.md](docs/41-English-Permission-Groups.md) |
| + | شاشة الأسماء الإنجليزية: كل الأسماء الناقصة في قائمة واحدة، واقتراح بحروف لاتينية، وحفظ دفعة واحدة | ✅ تمت الموافقة | [docs/42-English-Names-Screen.md](docs/42-English-Names-Screen.md) |
| + | خطة الفوترة الإلكترونية السعودية والمصرية حسب دولة التشغيل | 📋 خطة | [docs/43-Plan-EInvoicing-SA-EG.md](docs/43-Plan-EInvoicing-SA-EG.md) |
| + | دولة التشغيل (السعودية أو مصر) من الإعدادات: العملة والضريبة والرقم الضريبي والمبلغ بالحروف وعنوان الفاتورة | ✅ تمت الموافقة | [docs/44-Operating-Country.md](docs/44-Operating-Country.md) |
| + | أساس الفاتورة الإلكترونية: حالة كل مستند، وسجل الإرسال، وشاشة المتابعة وإعادة الإرسال، والتفعيل والبيئة | ✅ تمت الموافقة | [docs/45-EInvoice-Foundation.md](docs/45-EInvoice-Foundation.md) |
| + | ملف الفاتورة السعودية الموقّع (UBL 2.1): البصمة والتوقيع بـ OpenSSL ورمز QR بتسعة حقول، وشاشة إعداد الربط | ✅ تمت الموافقة | [docs/46-ZATCA-Invoice-XML.md](docs/46-ZATCA-Invoice-XML.md) |
| + | تسجيل الجهاز لدى هيئة الزكاة (CSR ورمز OTP وفحوص الامتثال والشهادة الفعلية) وإرسال الفواتير: تبليغ المبسطة واعتماد الضريبية | ✅ تمت الموافقة | [docs/47-ZATCA-Onboarding-Sending.md](docs/47-ZATCA-Onboarding-Sending.md) |
| + | الإيصال الإلكتروني المصري: كود المصلحة للأصناف والوحدات، وبيانات الجهاز، وبناء الإيصال ومعرّفه وسلسلته، والإرسال ومتابعة الحالة، والمرتجع، ورمز QR | ✅ تمت الموافقة | [docs/48-ETA-EReceipt.md](docs/48-ETA-EReceipt.md) |
| + | الفاتورة الإلكترونية المصرية للمنشآت (B2B): بناء المستند وتوقيعه عبر برنامج التوقيع، والإرسال، والإشعار الدائن، ومتابعة الحالة، والإلغاء | ✅ تمت الموافقة | [docs/49-ETA-EInvoice.md](docs/49-ETA-EInvoice.md) |
| + | تقرير مستندات الفاتورة الإلكترونية (المقبولة والمعلّقة والمرفوضة)، والإقرار الضريبي المصري (نموذج 10)، وتنبيه الإقرار بالمستندات غير المقبولة | ✅ تمت الموافقة | [docs/50-EInvoice-Reports-VAT-EG.md](docs/50-EInvoice-Reports-VAT-EG.md) |
| + | خطة: أرصدة أول المدة والسنة المالية، والمخازن وكارت الصنف، والخزائن ويومية الصندوق، والمندوبين والبيع من السيارة، وSQL Server، والويب والتطبيقات | 📋 خطة | [docs/51-Plan-Opening-Warehouses-Treasury-Reps-SQL-Web.md](docs/51-Plan-Opening-Warehouses-Treasury-Reps-SQL-Web.md) |
| + | أرصدة بداية التشغيل: تاريخ بدء التشغيل، وشاشة واحدة لأرصدة الحسابات العامة والعملاء والموردين والصناديق والبنوك، وحساب إجمالي الأرصدة الافتتاحية وتفصيله | ✅ تمت الموافقة | [docs/52-Opening-Balances.md](docs/52-Opening-Balances.md) |
| + | الرصيد الافتتاحي للمخزون: كل الأصناف في جدول واحد، واستيراده من Excel وقالبه، وترحيله بتاريخ بدء التشغيل وإلغاء ترحيله | ✅ تمت الموافقة | [docs/53-Opening-Stock.md](docs/53-Opening-Stock.md) |
| + | الفترات المالية بالترتيب (بلا تداخل ولا فجوة)، وإقفال كل فترة بتاريخ نهايتها، وتقرير أرصدة أول المدة لأي تاريخ، والميزانية الافتتاحية | ✅ تمت الموافقة | [docs/54-Fiscal-Periods.md](docs/54-Fiscal-Periods.md) |
| + | يومية الصندوق التفصيلية: صفحة لكل صندوق ويوم، برصيد أول اليوم ثم المقبوضات ثم المصروفات، والإجماليات ورصيد آخر اليوم وتصفيات الكاشير؛ من مركز التقارير ومن شاشة الخزينة | ✅ تمت الموافقة | [docs/55-Cash-Day-Book.md](docs/55-Cash-Day-Book.md) |
| + | أمناء الصناديق (لا يصرف المستخدم من صندوق غيره)، والتحويل بين الصناديق بانتظار الاستلام (نقدية بالطريق)، وصندوق عهدة المندوب | ✅ تمت الموافقة | [docs/56-Cash-Custodians.md](docs/56-Cash-Custodians.md) |
| + | المخازن المتعددة: جدول المخازن، والمخزن على كل حركة ومستند وجرد ورصيد افتتاحي، ورصيد كل صنف في كل مخزن وتقريره | ✅ تمت الموافقة | [docs/57-Warehouses.md](docs/57-Warehouses.md) |
| + | التحويل بين المخازن (مسودة، ثم ترحيل، ثم بالطريق حتى الاستلام إن لزم)، وحساب مخزون لكل مخزن، وحساب البضاعة بالطريق | ✅ تمت الموافقة | [docs/58-Stock-Transfers.md](docs/58-Stock-Transfers.md) |
| + | جهات الصرف والاستلام المخزني (قسم، صالة إنتاج، هالك، أخرى) وسندات الصرف والاستلام وقيودها | ✅ تمت الموافقة | [docs/59-Stock-Issue-Receipt.md](docs/59-Stock-Issue-Receipt.md) |
| + | كارت الصنف بالكمية والقيمة لكل مخزن، وتقييم المخزون لكل مخزن، والتحويلات بالطريق، وفروقات الجرد، وجرد مفتوح لكل مخزن | ✅ تمت الموافقة | [docs/60-Item-Card-Warehouse-Reports.md](docs/60-Item-Card-Warehouse-Reports.md) |
| + | إذن التسليم للعملاء وإذن الاستلام من الموردين مربوطان بالفواتير (المخزون يتحرك مرة واحدة، والحسابان 1430 و2150) | ✅ تمت الموافقة | [docs/61-Delivery-Receipt-Notes.md](docs/61-Delivery-Receipt-Notes.md) |
| + | طلبيات العملاء: الاعتماد يحجز الكمية في المخزن، والتجهيز، والتسليم بأذونات من الطلبية كليًا أو جزئيًا ثم الفوترة، والإلغاء، وتقريرا الطلبيات المفتوحة والمحجوز | ✅ تمت الموافقة | [docs/62-Sales-Orders.md](docs/62-Sales-Orders.md) |
| + | يوم المندوب والبيع من السيارة: تحميل السيارة، والبيع والمرتجع والتحصيل باسم المندوب من مخزن السيارة وصندوق العهدة، وجرد السيارة وتصفية الصندوق، وإغلاق اليوم وتقريره | ✅ تمت الموافقة | [docs/63-Van-Sales.md](docs/63-Van-Sales.md) |
| + | خط السير والزيارات وخطة اليوم ونتيجة كل زيارة، وحدود المندوب (حد ائتمان عملائه، وأقصى خصم، وقائمة أسعاره)، وتقارير تنفيذ خط السير والزيارات ورصيد السيارات | ✅ تمت الموافقة | [docs/64-Rep-Routes-Limits.md](docs/64-Rep-Routes-Limits.md) |
| + | تحسينات الأصول الثابتة: الإهلاك بالقسط المتناقص، وإعادة التقييم (الفائض وخسارة الانخفاض)، وضريبة المخرجات على بيع الأصل في القيد والإقرار، ونقل الأصل بين الفروع ومراكز التكلفة | ✅ تمت الموافقة | [docs/65-Fixed-Assets-Improvements.md](docs/65-Fixed-Assets-Improvements.md) |
| + | عجز المندوب سلفة عليه: عجز صندوق العهدة عند التصفية، وصافي عجز بضاعة السيارة عند إغلاق اليوم، على سلف مستخدم المندوب فيُخصم من راتبه | ✅ تمت الموافقة | [docs/66-Rep-Shortage-Advance.md](docs/66-Rep-Shortage-Advance.md) |
| + | **5أ:** سكربت قاعدة البيانات على SQL Server (`dist/sql/RetailStore_Schema.sql`) من نفس تعريف الجداول: الجداول والأنواع والشروط والفهارس والعلاقات والبيانات الأولية، للإنشاء والترقية | ✅ تمت الموافقة | [docs/67-SQL-Server-Script.md](docs/67-SQL-Server-Script.md) |
| + | **5ب:** شاشة «SQL Server»: الاتصال بالخادم، وتجهيز القاعدة بالسكربت، ونقل البيانات بأرقامها ومطابقتها (السجلات والمبالغ والنصوص)، وتشغيل البرنامج على الخادم والرجوع إلى ملف Access، وفحص الخادم عند فتح البرنامج | ✅ تمت الموافقة | [docs/68-SQL-Server-Transfer.md](docs/68-SQL-Server-Transfer.md) |
| + | دراسة الوحدات المتبقية لنظام ERP (الوحدات المتعددة، وقوائم الأسعار، وعروض وأوامر الشراء، والصلاحية، وتكاليف الاستيراد، ونهاية الخدمة...)، وقرار الخطة 6: Blazor (Razor) للويب وMAUI Blazor Hybrid لـ Windows وAndroid وiOS؛ اختيار صاحب المشروع: 1 ثم 2 ثم 4 ثم 3 | 📋 خطة | [docs/69-Remaining-Modules.md](docs/69-Remaining-Modules.md) · [docs/51 الخطة 6](docs/51-Plan-Opening-Warehouses-Treasury-Reps-SQL-Web.md) |
| + | **5ج:** البرنامج كاملًا على SQL Server: `dbSeeChanges` في كل الكود، ورقم السجل بعد الحفظ، ومقارنة نعم/لا بـ `<> 0`، والنسخ الاحتياطي والاستعادة على الخادم، وعلامة «البيانات الفعلية على الخادم» (لا نقل فوقها، وتحذير ملف Access القديم)، و`READ_COMMITTED_SNAPSHOT` | ✅ تمت الموافقة | [docs/70-SQL-Server-Code.md](docs/70-SQL-Server-Code.md) |
| + | **5د:** الاستعلامات والتقارير على الخادم: كل استعلام محفوظ (248، منها مصادر القيود وميزان المراجعة والقوائم المالية) عرض (View) على SQL Server بالاسم نفسه، عربي وإنجليزي، وفترة التقرير تُرسل إلى الخادم لكل جهاز؛ وتحقّق على SQL Server 2022 حقيقي: كل عرض يعطي صفوف Access نفسها | ✅ تمت الموافقة | [docs/71-SQL-Server-Views.md](docs/71-SQL-Server-Views.md) |
| + | **الوحدات المتعددة للصنف** (`docs/69` رقم 1): كرتونة / علبة لها عدد وباركود وسعر؛ البيع والشراء ومرتجعاتهما بأي وحدة (مسح باركود الوحدة أو عمود الوحدة في السطر)، والمخزون والتكلفة بالوحدة الصغرى، والوحدة على المطبوعات والفاتورة الإلكترونية | ✅ تمت الموافقة | [docs/72-Product-Units.md](docs/72-Product-Units.md) |
| + | **قوائم الأسعار** (`docs/69` رقم 2): تجزئة / جملة / موزع تُسند للعميل؛ سعر لكل صنف ووحدة بتاريخ سريان (العرض المؤقت يغلب السعر الدائم)، وخصم للأصناف غير المسعّرة؛ في نقطة البيع (وإعادة التسعير عند تغيير العميل) والطلبيات وأذونات التسليم، وتقرير القوائم | ✅ تمت الموافقة | [docs/73-Price-Lists.md](docs/73-Price-Lists.md) |
| + | **أوامر الشراء واقتراح الشراء** (`docs/69` رقم 4): اقتراح الشراء من حد إعادة الطلب (وكمية إعادة الطلب)، ومسودة أمر لكل مورد منه، والاعتماد (تحت الطلب)، والاستلام بأذونات من الأمر كليًا أو جزئيًا ثم الفاتورة، وحالة الأمر تتبع أذوناته، وتقريرا الاقتراح والأوامر المفتوحة | ✅ تمت الموافقة | [docs/74-Purchase-Orders.md](docs/74-Purchase-Orders.md) |
| + | **عروض الأسعار للعملاء** (`docs/69` رقم 3): عرض سعر بصلاحية حتى تاريخ، يبدأ بسعر العميل (قائمته)، ويُحسب ويُطبع كالفاتورة عند إصداره، ثم يتحول بضغطة إلى طلبية أو فاتورة بيع بأسعاره، أو يرفضه العميل؛ والمنتهي لا يتحول ويُجدَّد بـ «عرض جديد منه»؛ وتقرير العروض ونسبة التحويل | ✅ تمت الموافقة | [docs/75-Customer-Quotations.md](docs/75-Customer-Quotations.md) |
| 6أ | **أساس نسخة الويب** (الخطة 6، Blazor على .NET 10): الدخول بنفس المستخدمين وكلمات المرور، والصلاحيات نفسها، والعربية والإنجليزية، ويعمل على الجوال؛ وشاشات المنتجات والعملاء والموردين والمخازن بنفس فحوص Access وسجل تدقيقه، على نفس قاعدة SQL Server؛ ومنطق القيود بـ C# مطابق لـ Access | ✅ تمت الموافقة | [docs/76-Web-Foundation.md](docs/76-Web-Foundation.md) |
| 6ب | **الـ APIs وتوثيقها** (الخطة 6): REST تحت `/api/v1` بدخول JWT بنفس المستخدمين وكلمات المرور، وصلاحية Access لكل عملية، وسجل التدقيق نفسه؛ شاشات البيانات الأساسية بفحوصها، وعمل المندوب لتطبيقه (عملاؤه، والأصناف بسعر العميل، ورصيد السيارة، والزيارات وخطة اليوم، وطلبية العميل)؛ وتوثيق OpenAPI بصفحة تفاعلية تعمل بلا إنترنت | ✅ تمت الموافقة | [docs/77-Web-API.md](docs/77-Web-API.md) |
| 4د | **تطبيق المندوب على Android** (MAUI Blazor Hybrid): عملاؤه وأرصدتهم، وخطة اليوم وتسجيل الزيارات، وطلبية العميل بسعره في Access، **بلا إنترنت** ثم مزامنة تلقائية بعمليات `/api/v1/rep` (الطلبية لا تتكرر إن أُعيد إرسالها)، والطباعة على طابعة بلوتوث بالعربية | ✅ تمت الموافقة | [docs/78-Rep-App-Android.md](docs/78-Rep-App-Android.md) |
| 6ج | **المبيعات ونقطة البيع على الويب** (الخطة 6): نقطة بيع بالباركود والوحدات وسعر العميل، نقدًا أو آجلًا، وفواتير المبيعات وطباعتها مع رمز QR، وسندات القبض، وعمليات API للبيع والتحصيل؛ ترحيل الفاتورة وسند القبض **نُقلا إلى C#** بفحوص Access ورسائلها، والفاتورة الإلكترونية تُرسل من Access | ✅ تمت الموافقة | [docs/79-Web-Sales-POS.md](docs/79-Web-Sales-POS.md) |
| 6د | **المشتريات والمخزون والمخازن على الويب** (الخطة 6): فاتورة شراء بالباركود والوحدات وسعر بيع جديد، وفواتير المشتريات، وسندات الصرف، ورصيد كل مخزن مع المحجوز وكارت الصنف، والتحويل بين المخازن (مسودة، وإرسال، واستلام، وإلغاء ترحيل)، وعمليات API لكل ذلك؛ الترحيل **نُقل إلى C#** بفحوص Access ورسائلها، والقيود يبنيها Access | ✅ تمت الموافقة | [docs/80-Web-Purchases-Stock.md](docs/80-Web-Purchases-Stock.md) |
| 6هـ | **الخزينة والبنوك والمحاسبة والتقارير ولوحة التحكم على الويب** (الخطة 6): رصيد كل صندوق وحركته، وسندات القبض والصرف النقدية والتحويل بين الصناديق واستلامه، وأرصدة البنوك والحركات البنكية، وقيود اليومية وتحديثها، وكشف الحساب، وميزان المراجعة، وقائمة الدخل والميزانية مع المقارنة، ولوحة التحكم، وعمليات API لكل ذلك؛ الترحيل **نُقل إلى C#** بفحوص Access ورسائلها | ✅ تمت الموافقة | [docs/81-Web-Treasury-Accounting.md](docs/81-Web-Treasury-Accounting.md) |
| 6و | **المؤشرات المالية ومركز التقارير على الويب** (الخطة 6): هامش الربح ودوران المخزون وفترة التحصيل ونسبة السيولة في لوحة التحكم من القيود، ومركز التقارير بتقاريره الـ 61 كلها من استعلامات Access المحفوظة نفسها وبتصميم تقاريرها (الأعمدة والترتيب والمجاميع والرصيد المتراكم)، بالطباعة والتصدير إلى Excel، وعمليات API لذلك | ✅ تمت الموافقة | [docs/82-Web-Indicators-Reports.md](docs/82-Web-Indicators-Reports.md) |
| 6ز | **نقطة البيع على Windows بلا إنترنت** (الخطة 6، MAUI Blazor Hybrid): البيع بالباركود والوحدات وسعر العميل نقدًا أو آجلًا بفحوص Access ورسائلها، وإيصال ضريبي مبسط برمز QR على طابعة الإيصالات مع درج النقود؛ **يبيع إن انقطع الاتصال** ويرسل الفواتير عند عودته بأرقام الجهاز (`POS1-000001`) دون تكرار؛ و**شاشة إعدادات قاعدة البيانات** (محلية: SQL Server المحل، أو بعيدة: الخادم بالـ API) **لمدير النظام فقط** | ✅ تمت الموافقة | [docs/83-Windows-POS.md](docs/83-Windows-POS.md) |
| 6ح | **إبقاء Access للمكتب مع الويب ونقاط البيع وتطبيق المندوب** (الخطة 6): «مهام المكتب» = جهاز Access واحد يحدّث القيود ويرسل الفواتير الإلكترونية لمستندات الويب والأجهزة تلقائيًا كل بضع دقائق، بسجل لكل تشغيل، وتنبيه للمدير في لوحة الموقع إن توقفت؛ وتوزيع العمل بين Access والموقع والأجهزة؛ وما يلزم لتطبيق iOS عند طلبه | ✅ تمت الموافقة | [docs/84-Access-Office.md](docs/84-Access-Office.md) |
| 7أ | **الفاتورة الإلكترونية بـ C# وخدمة Windows لمهام المكتب** (الخطة 7): توقيع فاتورة هيئة الزكاة (المرحلة الثانية) وإبلاغها واعتمادها، والإيصال والفاتورة المصريين وإرسالهما ومتابعتهما وإلغاء الفاتورة، من C# بفحوص Access ورسائله وحقوله نفسها؛ و**خدمة Windows** تحدّث القيود وترسل الفواتير المعلّقة **بلا Access مفتوح**، وAccess باقٍ كما هو | ✅ تمت الموافقة | [docs/85-EInvoice-CSharp.md](docs/85-EInvoice-CSharp.md) |
| 7ب | **إكمال برنامج Windows** (الخطة 7): **مرتجع المبيعات** من رقم الفاتورة، و**سند القبض** من عميل، و**تصفية يومية الكاشير** (العجز والزيادة والترحيل للخزينة)، بفحوص Access ورسائله، تُحفظ في البرنامج فورًا وتُطبع على طابعة الإيصالات ولا تتكرر إن أُعيد إرسالها؛ و**باركود الميزان** (ملصق الوزن أو السعر) يقرؤه البيع في Access وبرنامج Windows | ✅ تمت الموافقة | [docs/86-Windows-POS-Documents.md](docs/86-Windows-POS-Documents.md) |
| 7ج | **إكمال الويب وتطبيق المندوب** (الخطة 7): على الموقع **مرتجعات المبيعات والمشتريات**، و**تصفية يومية الكاشير**، و**التسوية البنكية** (مطابقة كشف البنك واعتمادها)، و**القيود اليدوية** (تعديل وحذف وقيد عكسي)، بفحوص Access ورسائله، وعملياتها في الـ API؛ وفي **تطبيق المندوب** **فاتورة البيع من السيارة** و**التحصيل** في صندوق عهدته من يومه المفتوح، تُحفظ في البرنامج فورًا ولا تتكرر، وتُطبع برمز QR | ✅ تمت الموافقة | [docs/87-Web-Completion.md](docs/87-Web-Completion.md) |
| 7د | **التجهيز للتسليم** (الخطة 7): قرار الاستضافة = **استضافة Windows مشتركة فيها SQL Server والرفع بـ FTP**؛ **نشر الموقع ورفعه بأمر واحد** (`tools/deploy_web.py`: صفحة «جاري التحديث» أثناء الرفع، ولا يمس `App_Data`، وفحص `/health`)، و**سر تفعيل خاص** لا يدخل المستودع ولا يُطبع (`tools/release.py`: حزمة التسليم وأكواد التفعيل)، و**ملف ACCDE** (`MakeAccde.vbs`)، ومفاتيح الدخول تبقى بعد إعادة تشغيل الموقع، و**دليل التثبيت النهائي** | ✅ تمت الموافقة | [docs/88-Delivery-Installation.md](docs/88-Delivery-Installation.md) |
| + | **الخطة 8: نقل كل شاشات Access الباقية إلى الويب Blazor** (69 شاشة في 13 دفعة 8أ-8م، ومنها النسخ الاحتياطي وSQL Server ومهام المكتب والفاتورة الإلكترونية ونقاط اللمس؛ Access يبقى يعمل) | 📋 خطة بانتظار المراجعة | [docs/89-Plan-Web-All-Screens.md](docs/89-Plan-Web-All-Screens.md) |
| + | **الخطة 8، الدفعة 8.0: توسيع نظام التصميم** (القائمة الجانبية القابلة للطي بالمفضلة وآخر المفتوح وصفحات الأقسام، نافذة البيانات بأقسام وتبويبات وصفحة كاملة للسجل الكبير، القوالب E إعدادات / F شجرة / G دورة حالات / P طباعة / T لمس) | ✅ تمت الموافقة | [docs/ui-inventory.md](docs/ui-inventory.md) (القسم 25) |
| 8أ | **الأساس والبيانات البسيطة على الويب** (الخطة 8): **لوحة المحاسبة والمالية** بكل بطاقات Access، و**التصنيفات** و**وحدات القياس** و**أنواع المصروفات** و**مراكز التكلفة** و**البنوك** و**جهات الصرف والاستلام المخزني** و**العملات** و**أسعار العملات** بقواعد Access ورسائله وفي الـ API؛ أزرار Access الإضافية روابط، ورصيد البنك الافتتاحي يحترم الفترات المقفلة | ✅ تمت الموافقة | [docs/90-Web-Master-Data.md](docs/90-Web-Master-Data.md) |
| 8ب | **البيانات ذات القواعد على الويب** (الخطة 8): **شجرة الحسابات** إضافةً وتعديلًا وحذفًا بقواعد `modAccounts`، و**الصناديق** و**أمناء الصناديق** و**المندوبون** (بسطر أداء الشهر) و**أهدافهم** و**وحدات الأصناف** و**قوائم الأسعار** و**أسعارها** و**المصروفات** (بعملتها و«احسب الضريبة» وقيدها) و**المصروفات المتكررة** بزر «إنشاء المستحق الآن»، بقواعد Access ورسائله وفي الـ API | ✅ تمت الموافقة | [docs/91-Web-Rules-Master-Data.md](docs/91-Web-Rules-Master-Data.md) |
| 8ج-1 | **سندات الصرف والاستلام المخزني والجرد على الويب** (الخطة 8، الجزء الأول من 8ج): سند صرف لجهة أو استلام منها مسودةً ثم ترحيلًا وإلغاء ترحيل بمتوسط التكلفة وقيده، و**الجرد** لمخزن أو تصنيف بالمسح (`3*رمز`) والكميات الفعلية و«الفروقات فقط» والترحيل بتسويات، بقواعد Access ورسائله وفي الـ API؛ وإصلاح «تحديث الكميات المسجلة» في جرد مخزن فرعي في Access | ✅ تمت الموافقة | [docs/92-Web-Stock-Documents.md](docs/92-Web-Stock-Documents.md) |
| 8ج-2 | **أذون التسليم والاستلام وملصقات الباركود على الويب** (الخطة 8، الجزء الثاني من 8ج): إذن تسليم لعميل أو استلام من مورد مسودةً ثم ترحيلًا وإلغاء ترحيل، و**الفاتورة من الإذن** بأسعاره بلا حركة مخزون ثانية، و**طباعة ملصقات الباركود** بقائمة ونسخ ومعاينة بمقاسات إعدادات الملصقات، بقواعد Access ورسائله وفي الـ API؛ وإصلاح علامة العملة («ر.س» الثابتة) في ملصقات Access والبيع باللمس | ✅ تمت الموافقة | [docs/93-Web-Stock-Notes-Labels.md](docs/93-Web-Stock-Notes-Labels.md) |
| 8د-1 | **طلبيات العملاء وأوامر الشراء مع اقتراح الشراء على الويب** (الخطة 8، الجزء الأول من 8د): طلبية العميل مسودةً ثم اعتمادًا يحجز كمياتها من الرصيد الحر، فتجهيزًا، فتسليمًا بأذونات بالباقي، ففوترة، أو إلغاءً وإغلاقًا؛ وأمر الشراء تحت الطلب ثم الاستلام بأذونات بالباقي، و**اقتراح الشراء** بمسودة لكل مورد، بقواعد Access ورسائله وفي الـ API | ✅ تمت الموافقة | [docs/94-Web-Orders.md](docs/94-Web-Orders.md) |
| 8د-2 | **عروض الأسعار للعملاء وطباعتها على الويب** (الخطة 8، الجزء الثاني من 8د): عرض السعر مسودةً بأسعار العميل، ثم إصدارًا يسعّره محرك الفاتورة، ثم تحويلًا لطلبية مسودة أو لفاتورة بيع (نقدي / آجل) بأسعاره، أو رفضًا، و«عرض جديد منه»، والانتهاء محسوب؛ وطباعته A4 / A5 / 80 مم بتخطيط `rptQuotation`، بقواعد Access ورسائله وفي الـ API | ✅ تمت الموافقة | [docs/95-Web-Quotations.md](docs/95-Web-Quotations.md) |
| 8هـ-1 | **يوم المندوب والزيارات وخطوط السير وأسعار المندوبين على الويب** (الخطة 8، الجزء الأول من 8هـ): فتح يوم المندوب من المكتب وتحميل السيارة وتفريغها بتحويلات، وجرد السيارة، والعمل باسم المندوب في البيع والمرتجع والتحصيل وتصفية صندوق العهدة، وإغلاق اليوم بعجز البضاعة سلفة؛ وزيارات كل مندوب بخطة اليوم من خط السير؛ وخط السير وأسعار المندوبين شاشتا بيانات؛ بقواعد Access ورسائله وفي الـ API | ✅ بانتظار الموافقة | [docs/96-Web-Rep-Days.md](docs/96-Web-Rep-Days.md) |
| 8هـ-2 | **عمولات المندوبين على الويب** (الخطة 8، الجزء الثاني من 8هـ): مسير العمولات لكل شهر من مبيعات المندوبين وتحصيلهم، تُعدَّل نسبته وتعديله وهو مسودة، ثم يُرحَّل قيده أو يُلغى ترحيله أو تُحذف مسودته؛ وطباعته A4 / A5 / 80 مم بتخطيط `rptCommissionRun`؛ والعمولات المستحقة لكل مندوب وصرفها بسند صرف نقدية؛ بقواعد Access ورسائله وفي الـ API | ✅ بانتظار الموافقة | [docs/97-Web-Commissions.md](docs/97-Web-Commissions.md) |
| 8و-1 | **الشيكات والتحويلات بالطريق وسندات السلفة والعمولة على الويب** (الخطة 8، الجزء الأول من 8و): الشيكات الواردة من العملاء والصادرة للموردين، تسجيلها يسدد الرصيد ثم تحصيلها في البنك أو ارتدادها أو إلغاء حالتها أو حذفها، بمجاميع تحت التحصيل والمستحق وما فات استحقاقه؛ واستلام التحويلات بين الصناديق أو إلغاؤها؛ وبندا «سلفة موظف» و«صرف عمولة مندوب» في سندات النقدية برصيد سلف الموظف وعمولات المندوب المستحقة؛ بقواعد Access ورسائله وفي الـ API | ✅ بانتظار الموافقة | [docs/98-Web-Cheques.md](docs/98-Web-Cheques.md) |
| 8و-2 | **ربط السداد بالفواتير وأعمار الديون على الويب** (الخطة 8، الجزء الثاني من 8و): أعمار ما على العملاء وما للموردين في يوم مختار بأعمدة التأخير ومجاميعها والمستندات المفتوحة لكل طرف؛ وربط سند القبض أو الصرف بفاتورة آجلة بالمبلغ المقترح، وإلغاء الربط، والربط التلقائي بأقدم الفواتير استحقاقًا؛ بقواعد `modAging` ورسائله وفي الـ API | ✅ بانتظار الموافقة | [docs/99-Web-Aging.md](docs/99-Web-Aging.md) |
| 8ز-1 | **الفترات المالية وإقفال الفترات والسنة المالية على الويب** (الخطة 8، الجزء الأول من 8ز): الفترات المالية بالترتيب بلا تداخل ولا فجوة، وإضافة الفترة التالية وحذف آخر فترة؛ وإقفال المستندات حتى يوم وإعادة فتحها بسبب، وإقفال السنة المالية بالترتيب بقيد يرحّل صافي الربح للأرباح المحتجزة وإعادة فتحها، وسجل الإقفال؛ بقواعد `modFiscal` و`modClosing` ورسائلهما وفي الـ API | ✅ بانتظار الموافقة | [docs/100-Web-Fiscal-Closing.md](docs/100-Web-Fiscal-Closing.md) |
| 8ز-2 | **إقرار ضريبة القيمة المضافة على الويب** (الخطة 8، الجزء الثاني من 8ز): خانات الإقرار من المستندات (16 خانة سعودية أو 14 لنموذج 10 المصري)، والمسودة بتصحيحاتها ورصيدها المرحَّل، والاعتماد بالترتيب بقيد التسوية وعرض إقفال الفترة بعده، والسداد من البنك وإلغاؤه، والطباعة، والإقرارات المحفوظة؛ بقواعد `modVat` ورسائلها وفي الـ API | ✅ بانتظار الموافقة | [docs/101-Web-VAT-Return.md](docs/101-Web-VAT-Return.md) |
| 8ز-3 | **أرصدة بداية التشغيل والمخزون الافتتاحي على الويب** (الخطة 8، الجزء الثالث من 8ز): تاريخ بدء التشغيل قبل أول مستند، وأرصدة الحسابات العامة والعملاء والموردين والصناديق والبنوك مقابل حساب الأرصدة الافتتاحية 3900 ومصادره، والمخزون الافتتاحي (كل الأصناف، الترحيل بتاريخ بدء التشغيل وإلغاؤه، الاستيراد من Excel وقالبه)؛ بقواعد `modOpening` ورسائلها وفي الـ API | ✅ بانتظار الموافقة | [docs/102-Web-Opening-Balances.md](docs/102-Web-Opening-Balances.md) |
| 8ز-4 | **الموازنة التقديرية على الويب** (الخطة 8، الجزء الرابع من 8ز): موازنة لكل سنة بسطر لكل حساب إيرادات ومصروفات (ولكل مركز تكلفة إن شئت) باثني عشر شهرًا، وإضافة كل الحسابات، وتوزيع مبلغ سنوي على الأشهر، والملء من فعلي سنة سابقة بنسبة زيادة، والمقارنة بالفعلي لفترة بالانحراف ونسبته وتقييمه، وطباعة المقارنة؛ بقواعد `modBudget` ورسائله وفي الـ API | ✅ بانتظار الموافقة |
| 8ح-1 | **الأصول الثابتة والإهلاك وإعادة التقييم والنقل على الويب** (الخطة 8، الجزء الأول من 8ح): سجل الأصول وقيد شرائها من بنك أو صندوق أو حساب آخر أو رصيد افتتاحي، والإهلاك الشهري بالقسط الثابت أو المتناقص بالترتيب وحذف آخر شهر، والبيع أو الاستبعاد بضريبة المخرجات وإلغاؤه، وإعادة التقييم بالفائض أو الخسارة، والنقل بين مراكز التكلفة؛ بقواعد `modAssets` ورسائله وفي الـ API | ✅ بانتظار الموافقة |
| 8ح-2 | **الرواتب على الويب** (الخطة 8، الجزء الثاني من 8ح، `docs/105`): رواتب الموظفين وبدلاتهم وقسط السلفة (بلا إضافة ولا حذف كما في Access)، ومسير كل شهر بخصم السلف والتأمينات، وتعديل الإضافي والخصومات، والترحيل وإلغاؤه، والصرف من بنك أو صندوق وإلغاؤه، ونسب التأمينات، وطباعة المسير؛ بقواعد `modPayroll` ورسائله وفي الـ API | ✅ بانتظار الموافقة |
| 8ط | **المستخدمون والصلاحيات والإعدادات على الويب** (الخطة 8، `docs/106`): المستخدمون بكلمة المرور المؤقتة وفك القفل (بلا حذف، والمبرمج مخفي)، وصلاحيات الأدوار، وصلاحيات الشاشات لكل مستخدم، وسجل التدقيق بالحقول قبل وبعد، والبحث المتقدم، وإعدادات المحل بأقسامها (اسم المحل للمبرمج، ودولة التشغيل من Access)؛ بقواعد `modSecurity` / `modSecurityScreens` / `modAudit` / `ValidateSettings` ورسائلها وفي الـ API | ✅ بانتظار الموافقة |
| 8ي-1 | **الفاتورة الإلكترونية ومهام المكتب والأسماء الإنجليزية على الويب** (الخطة 8، الجزء الأول من 8ي، `docs/107`): متابعة إرسال فواتير البيع والمرتجعات للمنظومة بفلاتر الحالة وطلبات كل مستند وردودها، والإرسال وإرسال كل المعلّق وتحديث الحالة والإلغاء في مصر، وبيئة الربط وتفعيله؛ ومهام المكتب بإعدادها وسجلها و«تشغيل الآن»؛ والأسماء الإنجليزية لجداول البيانات الأساسية باقتراح حروف لاتينية؛ بقواعد `modEInvoice` / `modOfficeSync` / `modEnglishNames` ورسائلها وفي الـ API | ✅ بانتظار الموافقة | [docs/107-Web-EInvoicing-Office-Names.md](docs/107-Web-EInvoicing-Office-Names.md) |
| 8ي-2 | **إعداد ربط الفاتورة الإلكترونية على الويب** (الخطة 8، الجزء الثاني من 8ي، `docs/108`): تسجيل جهاز منصة فاتورة بثلاث خطوات بـ C# (المفتاح وطلب الشهادة بـ .NET بدل OpenSSL، ورمز OTP، وشهادة الامتثال، والعينات الست، والشهادة الفعلية)، والشهادة التجريبية وملف XML موقّع للفحص؛ وإعداد منظومة مصر (الجهاز والبرنامج وبرنامج التوقيع، والأسرار لا تصل إلى المتصفح) وتجربة الدخول؛ بقواعد `modZatcaApi` / `modEtaReceipt` ورسائلها وفي الـ API | ✅ بانتظار الموافقة | [docs/108-Web-EInvoice-Setup.md](docs/108-Web-EInvoice-Setup.md) |

## هيكل المستودع

| المسار | المحتوى |
|---|---|
| `dist/vba/` | ملفات VBA الجاهزة للاستيراد في Access (Windows-1256) |
| `src/vba/` | نفس الملفات بترميز UTF-8 للقراءة |
| `docs/` | توثيق كل مرحلة |
| `tools/schema.py` | تعريف الجداول (المصدر الوحيد) |
| `tools/relations.py` | العلاقات المشتقة من الجداول وسيناريو اختبارها |
| `tools/queries.py` | الاستعلامات وبيانات الاختبار والنتائج المتوقعة |
| `tools/forms.py` | تعريف الشاشات وتخطيطها، قوالب البحث، قائمة التقارير |
| `tools/forms_sales.py`, `tools/reports.py` | شاشات المبيعات، وتقارير الفاتورة |
| `tools/reports_catalog.py`, `tools/reports_docs.py`, `tools/tafqeet.py` | التقارير المنسقة لمركز التقارير، والمستندات، ومرجع المبلغ بالحروف |
| `tools/forms_labels.py`, `tools/barcode_reference.py` | شاشة ملصقات الباركود، ومرجع ترميز EAN-13 و Code 128 |
| `tools/demo_data.py`, `tools/sim.py` | البيانات التجريبية وخطتها، وإعادة تنفيذ دوال الحفظ بـ Python للتحقق |
| `tools/forms_security.py`, `tools/security_reference.py` | شاشات الدخول والمستخدمين والصلاحيات والنسخ، ومرجع SHA-256 والنسخ |
| `dist/tools/BuildFrontEnd.vbs` | **بناء ملف الواجهة `RetailStore_FE.accdb` جاهزًا بنقرة مزدوجة**: يستورد كل الوحدات ويترجمها ويشغّل أوامر البناء |
| `dist/tools/EnableShiftKey.vbs` | إعادة تفعيل مفتاح Shift إذا تعذر دخول المدير |
| `tools/forms_purchases.py`, `tools/purchases_reference.py` | شاشات المشتريات والمخزون والجرد، وسيناريو المرحلة 7 بنتائجه المتوقعة |
| `tools/pricing.py`, `tools/zatca_reference.py`, `tools/qr_reference.py` | المراجع الحسابية: الفاتورة، حمولة QR للهيئة، مولّد QR |
| `tests/vba_harness.py` | تشغيل كود VBA الحسابي فعليًا عبر LibreOffice للتحقق منه |
| `tools/generate.py` | يولّد الكود والمرجع: `python3 tools/generate.py` |
| `tests/` | الاختبارات الآلية: `python3 -m unittest discover -s tests -v` |
| `web/` | نسخة الويب (الخطة 6، `docs/76`): حل .NET 10 (`RetailStore.slnx`)؛ الكود المولَّد في مجلدات `Generated` يكتبه `tools/gen_web.py` |

## الطريقة الأسرع: بناء ملف الواجهة تلقائيًا
على جهاز Windows عليه Microsoft Access 2010 أو أحدث:
1. حمّل المستودع كاملًا (Code ← Download ZIP) وفك الضغط.
2. انقر نقرًا مزدوجًا على `dist\tools\BuildFrontEnd.vbs` واختر مكان الملف، والافتراضي `dist\RetailStore_FE.accdb`.
3. السكربت يقوم بما يلي:
   - ينشئ ملفًا جديدًا ويستورد **كل** الوحدات من `dist\vba`.
   - يترجمها بأمر Debug ← Compile.
   - يشغّل `BuildSchema` ← `BuildRelationships` ← `BuildQueries` ← `BuildForms` ← `BuildReports`، ثم يترجم مرة ثانية.
   - ينشئ ملف البيانات `RetailStore_BE.accdb` بجانب الواجهة، أو يحدّثه إن كان موجودًا مع الحفاظ على بياناته.
   - بعد كل خطوة يعرض Access رسالة: اضغط **موافق**.
4. في النهاية يسألك:
   - هل تريد تحميل البيانات التجريبية (للتدريب فقط)؟
   - هل تريد تشغيل كل الاختبارات؟
   - هل تريد التحويل إلى وضع المستخدم النهائي؟
5. كل خطوة تُكتب في `BuildFrontEnd.log` بجانب الملف. إذا فشلت خطوة، أرسل لي هذا الملف ونص الرسالة.

> **شرط اللغة العربية:** في إعدادات Windows يجب أن تكون «لغة البرامج غير الداعمة لـ Unicode» العربية.
>
> **عند التحديث لاحقًا:** شغّل السكربت مرة أخرى ووافق على استبدال الواجهة. ملف البيانات لا يُحذف.
>
> **أول دخول:** `admin` بدون كلمة مرور.

## ترتيب التثبيت في Access (يدويًا)

| # | الملف المستورد | الأمر في نافذة Immediate | الفحص |
|---|---|---|---|
| 1 | `dist/vba/modBuildSchema.bas` | `BuildSchema` | `VerifySchema` |
| 2 | `dist/vba/modBuildRelations.bas` | `BuildRelationships` | `TestRelationships` |
| 3 | `dist/vba/modQueryParams.bas` (دائمة) ثم `dist/vba/modBuildQueries.bas` | `BuildQueries` | `TestQueries` |
| 4 | `modCommon`, `modStartup`, `modForms`, `modScreens`, `modAppData` (دائمة) ثم `modBuildForms` | `BuildForms` | `TestForms` |
| 5 | `modZatca`, `modQRCode`, `modSales`, `modPOS` (دائمة) ثم `modBuildReports`, `modTestSales` | `BuildQueries`, `BuildForms`, `BuildReports` | `TestSales` |
| 6 | `modPurchases`, `modPurchaseScreens` (دائمة) ثم `modTestPurchases` | `BuildQueries`, `BuildForms` | `TestPurchases` |
| 7 | `modReports` (دائمة) ثم `modBuildReports` | `BuildQueries`, `BuildForms`, `BuildReports` | `TestReports` |
| 8 | `modDashboard` (دائمة) | `BuildQueries`, `BuildForms` | `TestDashboard` |
| 9 | `modSecurity`, `modSecurityScreens`, `modBackup` (دائمة) ثم `modTestSecurity` | `BuildForms`, `BuildReports` | `TestSecurity` |
| 10 | `modTestAll`, `modDemoData` | `LoadDemoData` (اختياري، للتدريب) | **`RunAllTests`** (كل الاختبارات) |
| 11 | `modLabels` (دائمة) | `BuildSchema`, `BuildForms`, `BuildReports` | `TestLabels` |
| 12 | `modCharts` (دائمة) | `BuildQueries`, `BuildForms`, `BuildReports` | `TestDashboard`, `TestReports` |
| 13 | `modTouchPOS` (دائمة) | `BuildSchema` (يضيف الحقول الناقصة), `BuildQueries`, `BuildForms`, `BuildReports` | `TestTouchPOS` |
| 14 | `modCash` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestCash` |
| 15 | `modJournal` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestJournal` |
| 16 | `modActivation` (دائمة) | `BuildSchema` (يطلب كلمة مرور المبرمج), `BuildRelations`, `BuildForms` | `TestSecurity` |
| 17 | `modAccounts`, `modManualEntry` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestJournal` |
| 18 | `modLedger` (دائمة) | `BuildSchema`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestJournal` |
| 19 | `modFinancials` (دائمة) | `BuildSchema`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestJournal` |
| 20 | `modClosing` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms` | `TestJournal` |
| 21 | `modVat` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestJournal`, `TestQueries` |
| 22 | `modAging` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestAging` |
| 23 | `modBank` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms` | `TestBank` |
| 24 | `modCheque` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms` | `TestCheques` |
| 25 | `modAssets` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestAssets` |
| 26 | `modPayroll` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestPayroll` |
| 27 | `modCostCenters` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestCostCenters` |
| 28 | `modBudget` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestBudget` |
| 29 | `modRecurring` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildForms` | `TestRecurring` |
| 30 | `modAudit` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestAudit` |
| 31 | `modIndicators` (دائمة) | `BuildQueries`, `BuildForms` | `TestIndicators` |
| 32 | `modCurrency` (دائمة) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestCurrency` |
| 33 | `modSalesReps` (دائمة)، واستبدال `modSales` و`modCash` و`modJournal` و`modForms` و`modScreens` | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestSalesReps` |
| 34 | `modLang` و`modLangData1..4` (مولَّدة، جديدة)، واستبدال كل الوحدات (الأسهل: `BuildFrontEnd.vbs`) | `BuildQueries`, `BuildForms`, `BuildReports` (وللإنجليزية قبلها `SetInterfaceLanguage "EN"`) | `TestLang` |
| 35 | `modJournal`، `modVat`، `modPurchaseScreens`، `modAging`، `modCash`، `modCheque`، `modBank`، `modBudget`، `modPOS`، `modLang` والوحدات المولَّدة (الأسهل: `BuildFrontEnd.vbs`) | `BuildSchema` (يملأ الأسماء الإنجليزية)، `BuildQueries`, `BuildForms`, `BuildReports` | `TestLang` |
| 36 | `modPurchaseScreens`، `modScreens`، `modSecurity`، `modSecurityScreens`، `modTouchPOS` والوحدات المولَّدة (الأسهل: `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestLang` |
| 37 | `modAging`، `modCash`، `modCheque`، `modCostCenters`، `modForms`، `modJournal`، `modPOS`، `modPurchaseScreens`، `modPurchases`، `modReports`، `modSales`، `modScreens`، `modSecurity` والوحدات المولَّدة (الأسهل: `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestJournal`, `TestLang` |
| 38 | `modBuildSchema` و`modBuildQueries` (مولَّدتان؛ أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildQueries` | `TestLang` |
| 39 | `modEnglishNames` (دائمة، جديدة)، واستبدال `modPOS` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildForms` | `TestEnglishNames` |
| 40 | `modCountry` (دائمة، جديدة)، واستبدال `modForms` و`modSales` و`modReports` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestCountry` |
| 41 | `modHttp` و`modEInvoice` (دائمتان، جديدتان)، واستبدال `modSales` و`modZatca` و`modForms` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms` | `TestEInvoice` |
| 42 | `modZatcaXml` (دائمة، جديدة) و`modZatcaData` (مولَّدة، جديدة)، واستبدال `modEInvoice` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`)؛ وتثبيت OpenSSL | `BuildSchema`, `BuildForms` | `TestZatcaXml` |
| 43 | `modZatcaApi` (دائمة، جديدة)، واستبدال `modZatcaXml` و`modQRCode` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildForms` | `TestZatcaApi` |
| 44 | `modEtaReceipt` (دائمة، جديدة)، واستبدال `modEInvoice` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildForms` | `TestEtaReceipt` |
| 45 | `modEtaInvoice` (دائمة، جديدة)، واستبدال `modEtaReceipt` و`modEInvoice` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildForms` | `TestEtaInvoice` |
| 46 | استبدال `modVat` و`modEInvoice` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildQueries`, `BuildForms`, `BuildReports` | `TestEInvoiceReports` |
| 47 | `modOpening` (دائمة، جديدة)، واستبدال `modClosing` و`modJournal` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms` | `TestOpeningBalances` |
| 48 | `modLangData5` (مولَّدة، جديدة)، واستبدال `modOpening` و`modScreens` و`modLang` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildForms` | `TestOpeningBalances` |
| 49 | `modFiscal` (دائمة، جديدة)، واستبدال `modClosing` و`modScreens` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestFiscalPeriods`, `TestJournal` |
| 50 | استبدال `modCash` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildQueries`, `BuildForms`, `BuildReports` | `TestCash` |
| 51 | استبدال `modCash` و`modBank` و`modPayroll` و`modJournal` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms` | `TestCash`, `TestJournal` |
| 52 | `modWarehouses` (دائمة، جديدة)، واستبدال `modSales` و`modPurchases` و`modPurchaseScreens` و`modPOS` و`modTouchPOS` و`modOpening` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestWarehouses`, `TestOpeningBalances`, `TestPurchases`, `TestSales` |
| 53 | استبدال `modWarehouses` و`modJournal` و`modVat` و`modOpening` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms` | `TestWarehouses`, `TestJournal` |
| 54 | `modStockDocs` (دائمة، جديدة)، واستبدال `modJournal` و`modVat` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms` | `TestStockDocs`, `TestJournal` |
| 55 | استبدال `modScreens` و`modPurchases` و`modPurchaseScreens` و`modWarehouses` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildQueries`, `BuildForms`, `BuildReports` | `TestStockReports`, `TestWarehouses` |
| 56 | `modStockNotes` (دائمة، جديدة)، واستبدال `modSales` و`modPurchases` و`modJournal` و`modVat` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestStockNotes`, `TestSales`, `TestPurchases`, `TestJournal` |
| 57 | `modSalesOrders` (دائمة، جديدة)، واستبدال `modSales` و`modStockNotes` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestSalesOrders`, `TestStockNotes`, `TestSales` |
| 58 | `modVanSales` (دائمة، جديدة)، واستبدال `modWarehouses` و`modCash` و`modSalesReps` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestRepDays`, `TestWarehouses`, `TestCash`, `TestSalesReps` |
| 59 | `modRepRoutes` (دائمة، جديدة)، واستبدال `modSales` و`modPOS` و`modSalesOrders` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestRepRoutes`, `TestSales`, `TestSalesOrders`, `TestRepDays` |
| 60 | استبدال `modAssets` و`modJournal` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries`, `BuildForms`, `BuildReports` | `TestAssets`, `TestJournal` |
| 61 | استبدال `modCash` و`modVanSales` و`modJournal` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`) | `BuildSchema`, `BuildRelations`, `BuildQueries` | `TestRepDays`, `TestCash`, `TestPayroll` |
| 62 | لا شيء في Access: الملف الجديد `dist\sql\RetailStore_Schema.sql` يُشغَّل على SQL Server (`docs/67` القسم 3) | — | تشغيل السكربت مرتين بلا أخطاء |
| 63 | `modSqlServer` (دائمة، جديدة)، واستبدال `modSecurityScreens` و`modTestAll` والوحدات المولَّدة (أو `BuildFrontEnd.vbs`)، ومجلد `dist\sql` بجانب ملف البرنامج | `BuildSchema`, `BuildForms` | `TestSqlServer`، ثم التجربة على الخادم (`docs/68` القسم 4) |
| 64 | كل الوحدات تقريبًا (`dbSeeChanges`): **`BuildFrontEnd.vbs`**، ومجلد `dist\sql` الجديد بجانب ملف البرنامج | `BuildSchema`؛ وعلى الخادم «تجهيز القاعدة» | `TestSqlServer`، ثم `RunAllTests` على قاعدة تجربة على الخادم (`docs/70` القسم 6) |
| 66 | `modProductUnits` (جديدة)، واستبدال `modSales` و`modPurchases` و`modPOS` و`modPurchaseScreens` و`modForms` و`modZatcaXml` و`modEtaInvoice` و`modEtaReceipt` و`modTestAll` والوحدات المولَّدة (أو **`BuildFrontEnd.vbs`**) | `BuildSchema`, `BuildRelationships`؛ وعلى الخادم «تجهيز القاعدة» | `TestProductUnits`، ثم البيع والشراء بالكرتونة (`docs/72` القسم 6) |
| 67 | `modPriceLists` (جديدة)، واستبدال `modProductUnits` و`modSales` و`modPOS` و`modSalesOrders` و`modStockNotes` و`modForms` و`modTestAll` والوحدات المولَّدة (أو **`BuildFrontEnd.vbs`**) | `BuildSchema`, `BuildRelationships`؛ وعلى الخادم «تجهيز القاعدة» | `TestPriceLists`، ثم عميل جملة في نقطة البيع (`docs/73` القسم 7) |
| 68 | `modPurchaseOrders` (جديدة)، واستبدال `modStockNotes` و`modSalesOrders` و`modTestAll` والوحدات المولَّدة (أو **`BuildFrontEnd.vbs`**) | `BuildSchema`, `BuildRelationships`؛ وعلى الخادم «تجهيز القاعدة» | `TestPurchaseOrders`، ثم «المخزون» ← «أوامر الشراء» (`docs/74` القسم 5) |
| 69 | `modQuotations` (جديدة)، واستبدال `modSales` و`modSalesOrders` و`modReports` و`modTestAll` والوحدات المولَّدة (أو **`BuildFrontEnd.vbs`**) | `BuildSchema`, `BuildRelationships`؛ وعلى الخادم «تجهيز القاعدة» | `TestQuotations`، ثم «طلبيات العملاء» ← «عروض الأسعار» (`docs/75` القسم 5) |
| 65 | `modServerQueries` و`modServerQueryData` (جديدتان)، واستبدال `modSqlServer` و`modQueryParams` و`modDashboard` و`modIndicators` و`modSecurityScreens` و`modBuildQueries` و`modTestAll` و`modLang` و`modLangData*` (أو **`BuildFrontEnd.vbs`**)، ومجلد `dist\sql` (فيه `RetailStore_Queries.sql`) | على الخادم: «تجهيز القاعدة» ثم «التشغيل على الخادم» | `TestServerQueries`، ثم التقارير على قاعدة تجربة على الخادم (`docs/71` القسم 4) |
| 70 | لا شيء في Access. الموقع: ثبّت .NET 10 SDK ثم `dotnet run` في `web\src\RetailStore.Web` (قاعدة تجربة)، أو اربطه بقاعدة SQL Server في `appsettings.json` (`docs/76` القسم 4) | — | `python3 -m unittest discover -s tests -p "test_web.py"` أو `dotnet test` في `web`، ثم الخطوات اليدوية (`docs/76` القسم 5) |
| 71 | لا شيء في Access. الموقع نفسه (`dotnet run` في `web\src\RetailStore.Web`)؛ الإعدادات الجديدة في قسم `Api` من `appsettings.json`، وانسخ `App_Data\api-jwt.key` مع نسخة الموقع الاحتياطية (`docs/77` القسمان 1 و5) | — | `test_web.py` أو `dotnet test` في `web`، ثم صفحة `/api/docs` والخطوات اليدوية (`docs/77` القسم 7) |
| 72 | `modBuildSchema` ثم `BuildSchema` (الحقل `SalesOrders.ClientRef`)؛ والموقع نفسه. التطبيق: `dotnet publish src\RetailStore.App -f net10.0-android -c Release` في `web` بعد تثبيت أداة MAUI لـ Android (`docs/78` القسم 5) | — | `test_web.py` أو `dotnet test` في `web`، ثم الخطوات اليدوية على الجوال (`docs/78` القسم 7) |
| 73 | لا شيء في Access. الموقع نفسه بالإصدار الجديد (`dotnet run` في `web\src\RetailStore.Web`) | — | `test_web.py` أو `dotnet test` في `web`، ثم الخطوات اليدوية (`docs/79` القسم 7) |
| 74 | لا شيء في Access. الموقع نفسه بالإصدار الجديد (`dotnet run` في `web\src\RetailStore.Web`) | — | `test_web.py` أو `dotnet test` في `web`، ثم الخطوات اليدوية (`docs/80` القسم 7) |
| 75 | لا شيء في Access. الموقع نفسه بالإصدار الجديد (`dotnet run` في `web\src\RetailStore.Web`) | — | `test_web.py` أو `dotnet test` في `web`، ثم الخطوات اليدوية (`docs/81` القسم 8) |
| 76 | لا شيء في Access. الموقع نفسه بالإصدار الجديد (`dotnet run` في `web\src\RetailStore.Web`). على SQL Server: عروض `dist\sql\RetailStore_Queries.sql` (`docs/71`) لازمة لمركز التقارير. قاعدة تجربة SQLite قديمة: احذفها من `App_Data` ليُعاد بناؤها بالمبالغ الرقمية | — | `test_web.py` و`test_web_reports.py` أو `dotnet test` في `web`، ثم الخطوات اليدوية (`docs/82` القسم 5) |
| 77 | `modBuildSchema` ثم `BuildSchema` (الحقل `SalesInvoices.ClientRef`)، أو **`BuildFrontEnd.vbs`**؛ وعلى SQL Server `dist\sql\RetailStore_Schema.sql` من جديد. برنامج Windows: `dotnet publish src\RetailStore.Pos -f net10.0-windows10.0.19041.0 -c Release` في `web` (بعد `dotnet workload install maui-windows`)، والموقع بالإصدار الجديد للخادم البعيد | `BuildSchema` | `test_web.py` أو `dotnet test` في `web`، ثم الخطوات اليدوية (`docs/83` القسم 8) |
| 78 | `modOfficeSync` (دائمة، جديدة)، واستبدال `modDashboard` و`modTestAll` والوحدات المولَّدة، أو **`BuildFrontEnd.vbs`**؛ وعلى SQL Server `dist\sql\RetailStore_Schema.sql` من جديد؛ والموقع بالإصدار الجديد | `BuildSchema` (حقول `Settings.OfficeSync*`، وجدول `OfficeSyncLog`، والصلاحية `OFFICE_SYNC`) | `TestOfficeSync` (أو `RunAllTests`)، ثم `docs/84` القسم 8 |
| 79 | لا شيء في Access. الخدمة: `dotnet publish src\RetailStore.OfficeService -c Release -r win-x64 --self-contained` في `web`، وسلسلة الاتصال في `appsettings.json`، ثم `sc.exe create` (`docs/85` القسم 2)، واسم الخدمة في شاشة «مهام المكتب» | — | `dotnet test` في `web` (أو `test_web.py` و`test_einvoice_csharp.py`)، ثم `RetailStore.OfficeService.exe --check` و`--run-now` (`docs/85` القسم 4) |
| 80 | `modScale` (جديدة)، واستبدال `modPOS` و`modTestAll` والوحدات المولَّدة (`modBuildSchema`، `modBuildForms`، `modLangData*`)، أو **`BuildFrontEnd.vbs`**؛ وعلى SQL Server `dist\sql\RetailStore_Schema.sql` من جديد؛ والموقع وبرنامج Windows بالإصدار الجديد | `BuildSchema`, `BuildForms` | `TestScale` (أو `RunAllTests`)، و`test_scale.py` و`dotnet test` في `web`، ثم الخطوات اليدوية (`docs/86` القسم 8) |
| 81 | لا شيء في Access ولا في SQL Server. الموقع بالإصدار الجديد، وتطبيق Android يُبنى من جديد (`docs/78`) | — | `test_web_completion.py` و`dotnet test` في `web`، ثم الخطوات اليدوية (`docs/87` القسم 7) |
| 82 | لا شيء جديد في Access: الوحدات نفسها، لكن **من حزمة التسليم** (`python tools\release.py secret` ثم `package`) بـ `release\RetailStore\tools\BuildFrontEnd.vbs`، ثم `MakeAccde.vbs`؛ وعلى SQL Server `dist\sql\RetailStore_Schema.sql` من جديد (أو `python tools\deploy_web.py sql`)؛ والموقع بـ `python tools\deploy_web.py all` | — | `test_delivery.py` و`dotnet test` في `web` (`HostingTests`)، ثم `release.py check` و`deploy_web.py check` والخطوات اليدوية (`docs/88` القسم 5) |
| 83 | لا شيء في Access ولا في SQL Server. الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | — | `test_web_coverage.py` و`dotnet test` في `web` (`MasterDataTests`)، ثم الخطوات اليدوية (`docs/90` القسم 4) |
| 84 | استبدال `modPurchaseScreens` (إصلاح «تحديث الكميات المسجلة» في الجرد)، أو **`BuildFrontEnd.vbs`**؛ ولا شيء في SQL Server. الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` | `test_web_stock_docs.py` و`dotnet test` في `web` (`StockDocTests`)، ثم الخطوات اليدوية (`docs/92` القسم 6) |
| 85 | استبدال `modCountry` و`modLabels` و`modTouchPOS` و`modLang` و`modLangData6` (علامة عملة البرنامج بعد السعر في الملصقات والبيع باللمس)، أو **`BuildFrontEnd.vbs`**؛ ولا شيء في SQL Server. الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` | `test_web_stock_notes.py` و`dotnet test` في `web` (`StockNoteTests`)، ثم الخطوات اليدوية (`docs/93` القسم 6) |
| 86 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_orders.py` و`dotnet test` في `web` (`OrderTests`)، ثم الخطوات اليدوية (`docs/94` القسم 5) |
| 87 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_quotations.py` و`dotnet test` في `web` (`QuotationTests`)، ثم الخطوات اليدوية (`docs/95` القسم 5) |
| 88 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_rep_days.py` و`dotnet test` في `web` (`RepDayTests`)، ثم الخطوات اليدوية (`docs/96` القسم 5) |
| 89 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_commissions.py` و`dotnet test` في `web` (`CommissionTests`)، ثم الخطوات اليدوية (`docs/97` القسم 5) |
| 90 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_cheques.py` و`dotnet test` في `web` (`ChequeTests`)، ثم الخطوات اليدوية (`docs/98` القسم 5) |
| 91 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_aging.py` و`dotnet test` في `web` (`AgingTests`)، ثم الخطوات اليدوية (`docs/99` القسم 5) |
| 92 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_fiscal.py` و`dotnet test` في `web` (`FiscalTests`)، ثم الخطوات اليدوية (`docs/100` القسم 5) |
| 93 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_vat.py` و`dotnet test` في `web` (`VatTests`)، ثم الخطوات اليدوية (`docs/101` القسم 5) |
| 94 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_opening.py` و`dotnet test` في `web` (`OpeningTests`)، ثم الخطوات اليدوية (`docs/102` القسم 5) |
| 95 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_budget.py` و`dotnet test` في `web` (`BudgetTests`)، ثم الخطوات اليدوية (`docs/103` القسم 5) |
| 96 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_assets.py` و`dotnet test` في `web` (`AssetTests`)، ثم الخطوات اليدوية (`docs/104` القسم 5) |
| 97 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_payroll.py` و`dotnet test` في `web` (`PayrollTests`)، ثم الخطوات اليدوية (`docs/105` القسم 5) |
| 98 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_users.py` و`dotnet test` في `web` (`UserAdminTests`)، ثم الخطوات اليدوية (`docs/106` القسم 5) |
| 99 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`) | `RunAllTests` كما هو | `test_web_einvoicing.py` و`dotnet test` في `web` (`EInvoicingScreenTests`)، ثم الخطوات اليدوية (`docs/107` القسم 5) |
| 100 | لا شيء في Access ولا في SQL Server (لا وحدة VBA جديدة أو معدّلة). الموقع بالإصدار الجديد (`python tools\deploy_web.py all`)؛ ملف مفتاح فاتورة يُكتب في `App_Data/ZATCA` على الخادم | `RunAllTests` كما هو | `test_web_einvoice_setup.py` و`dotnet test` في `web` (`EInvoiceSetupTests`)، ثم الخطوات اليدوية (`docs/108` القسم 5) |

> عند تحديث وحدة موجودة: احذفها أولًا من محرر VBA ثم استورد النسخة الجديدة.
>
> **من المرحلة 10:** البرنامج يتطلب تسجيل الدخول. أول دخول `admin` بدون كلمة مرور، ثم يُطلب تعيينها.

### الاختبارات الآلية
```
python3 tools/generate.py
python3 -m unittest discover -s tests -v
```
اختبارات `test_vba_runtime` و `test_purchases` و `test_reports` و `test_security` تشغّل كود VBA الحسابي فعليًا وتحتاج LibreOffice (`soffice` و `python3-uno`)، وتُتخطى تلقائيًا إن لم يكن مثبتًا.
