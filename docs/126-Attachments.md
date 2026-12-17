# المرفقات: ملفات المستندات والعقود والشيكات في Access والويب

> الوحدة 17 من `docs/69-Remaining-Modules.md`، وهي السادسة من الوحدات العشر التي اختارها صاحب المشروع بالترتيب
> (`docs/69` القسم 4). مبنية في Access والويب والـ API بنفس القواعد والرسائل وترتيبها.
> الحالة: ✅ بانتظار الموافقة.

## 1. ما الذي أُضيف

### 1.1 الفكرة
- **مرفق** = ملف (صورة فاتورة المورد، العقد، صورة الشيك، إيصال المصروف، مستند الموظف …) مربوط بمستند أو سجل في البرنامج:
  النوع (`DocType`) + رقم السجل (`DocID`)، ورقم المستند المقروء (`DocNumber`) يُحفظ معه للعرض والتقرير.
- **الأنواع (12):** فاتورة شراء `PURCHASE`، فاتورة بيع `SALE`، أمر شراء `PURCHASE_ORDER`، مصروف `EXPENSE`، سند نقدية
  `CASH_VOUCHER`، شيك `CHEQUE`، قيد يدوي `MANUAL_ENTRY`، أصل ثابت `ASSET`، عقد موظف `CONTRACT`، موظف `EMPLOYEE`، عميل
  `CUSTOMER`، مورد `SUPPLIER`.
- **الملف نفسه داخل قاعدة البيانات** نصًّا بترميز Base64 في الحقل `Attachments.FileData` (مذكرة): فيراه Access والويب وSQL Server
  معًا، ويدخل في النسخة الاحتياطية ونقل البيانات إلى الخادم، بلا مجلد مشترك ولا مسارات تختلف من جهاز لجهاز. لهذا يوجد **حد أقصى
  لحجم المرفق** `Settings.AttachMaxKB` (افتراضيًا 2048 كيلوبايت، من 10 إلى 10240) يغيّره من يملك صلاحية الإعدادات.
- **الأنواع المسموحة من الملفات:** الصور (`jpg` `jpeg` `png` `gif` `bmp` `tif` `tiff` `webp` `heic`)، `pdf`، Word (`doc` `docx`
  `odt` `rtf`)، Excel (`xls` `xlsx` `ods` `csv`) و`txt`. غيرها يُرفض (لا ملفات تنفيذية).
- لا قيد محاسبي، ولا يغيّر المرفق شيئًا في المستند.

### 1.2 القواعد (بترتيبها ورسائلها)
إضافة مرفق (`AttachmentProblem` = `AttachmentService.AttachProblemAsync` = `attachment_reference.attach_problem`):
1. صلاحية `ATTACHMENTS`: «ليست لديك صلاحية المرفقات.»
2. النوع من الأنواع الاثني عشر: «اختر نوع المستند.»
3. رقم السجل أكبر من صفر: «اختر المستند أو السجل.»
4. السجل موجود في جدوله: «المستند أو السجل غير موجود.»
5. اسم الملف: «اختر الملف.»
6. الامتداد مسموح: «نوع الملف غير مسموح: صور وPDF ومستندات Word وExcel والنصوص فقط.»
7. الملف غير فارغ: «الملف فارغ.»
8. الحجم لا يزيد على الحد: «حجم الملف أكبر من الحد المسموح: 2048 كيلوبايت.»

الحذف (`AttachDeleteProblem`): الصلاحية، ثم «المرفق غير موجود.»، ثم «يحذف المرفق من أضافه أو من يملك صلاحية الإعدادات.»؛
والحذف يُسجَّل في سجل التدقيق (`ATTACHMENT_DELETE`) **بلا محتوى الملف** (`FileData` من الحقول التي يتخطاها التدقيق).
الحد الأقصى (`AttachLimitProblem`): «ليست لديك صلاحية الإعدادات.» ثم «الحد الأقصى للمرفق من 10 إلى 10240 كيلوبايت.»؛
والتغيير يُسجَّل `ATTACH_SETTINGS`. الإضافة تُسجَّل `ATTACHMENT_ADD`.

### 1.3 الجدول الجديد (يضيفه `BuildSchema`)
- **`Attachments`**: `AttachmentID`، `DocType` (قاعدة بالأنواع)، `DocID`، `DocNumber`، `FileName`، `FileExt`، `FileSize` (> 0)،
  `FileData` (مذكرة Base64)، `Description`، `CreatedBy`، `CreatedAt`؛ فهرسا (`DocType`, `DocID`) و`CreatedAt`. بلا علاقات مفروضة
  (`DocID` يشير إلى جداول مختلفة بحسب النوع).
- **`Settings.AttachMaxKB`** (افتراضي 2048).
- **الصلاحية** `ATTACHMENTS` «المرفقات» (للمدير؛ لا للكاشير)، والشاشة `frmAttachments` في قائمة الشاشات.

### 1.4 Access
- **`frmAttachments`** «المرفقات» (مربع في مركز المحاسبة): النوع، المستند أو السجل، قائمة ملفاته (الوقت، الاسم، الحجم، الوصف، من
  أضافه)، الوصف ثم «إضافة ملف» (نافذة اختيار الملف)، «فتح» (نقر مزدوج أيضًا: يُكتب الملف في `%TEMP%\RetailStoreFiles` ويُفتح
  بالبرنامج المرتبط به)، «حفظ باسم»، «حذف»، والحد الأقصى للحجم وزر «حفظ الحد»، وزر التقرير.
- **أزرار «المرفقات» على المستندات** تفتح الشاشة على المستند نفسه (`OpenAttachments "PURCHASE", id`): عرض فاتورة الشراء،
  الشيكات، وشاشة الموارد البشرية («مرفقات العقد» و«مرفقات الموظف»). وبقية الأنواع تُختار من الشاشة نفسها.
- **التقرير** «المرفقات المضافة على المستندات» (`ATTACHMENTS`، مركز التقارير ← الرقابة، بفترة على وقت الإضافة، الحجم بالكيلوبايت
  مجموعًا).
- **الوحدة `modAttachments`** (يدوية): القواعد، قراءة الملف وكتابته بـ Base64 (`ADODB.Stream` + `MSXML`)، الحفظ والحذف والحد،
  الشاشة، والاختبار `TestAttachments`.
- **النقل إلى SQL Server** (`modSqlServer.CopyTable`): نص أطول من 30000 حرف يُرسل في أجزاء (`AppendLongTexts`: `UPDATE ... SET F =
  F + N'...'`) لأن أمر ODBC الواحد لا يحمل ملفًا كبيرًا؛ ومقارنة البيانات بعد النقل كما كانت.

### 1.5 الويب والـ API
- `/attachments` (`?kind=&id=` يفتحها على مستند): النوع، السجل، بطاقات العدد والحجم والحد، الوصف ورفع الملف (الفحوص قبل قراءة
  الملف)، جدول الملفات بأزرار فتح وتنزيل وحذف، وقسم الحد الأقصى لمن يملك صلاحية الإعدادات.
- الملف يُعرض من `/attachment-files/{id}` (الصور وPDF داخل المتصفح، وغيرها تنزيل؛ `?download=true` للتنزيل دائمًا) بعد فحص
  الصلاحية.
- `AttachmentService` = `modAttachments` بنفس الفحوص وترتيبها ورسائلها.
- الـ API `/api/v1/attachments` (7 عمليات): القائمة، سجلات النوع `records`، الملف `{id}/file`، الإضافة (المحتوى Base64 في
  `content`)، الحذف، والحد `settings` (قراءة، وتغيير بصلاحية `SETTINGS`).

### 1.6 ما لم يُبنَ (حدود معروفة)
- لا ماسح ضوئي ولا كاميرا من داخل Access: يُصوَّر الملف أولًا ثم يُرفق (على الهاتف يرفع المتصفح صورة الكاميرا مباشرة).
- لا أزرار مرفقات على كل شاشات المستندات في Access (أُضيفت على فاتورة الشراء والشيكات والموارد البشرية)؛ الباقي من الشاشة نفسها.
- تطبيق المندوب ونقطة البيع على ويندوز لا يرفعان مرفقات.
- الحجم الكبير يكبّر قاعدة البيانات (ملف Access حده 2 جيجابايت): لذلك الحد الأقصى للمرفق، والأفضل SQL Server عند كثرة المرفقات.

## 2. الملفات
| الملف | التغيير |
|---|---|
| `tools/schema.py` | الجدول، الحقل `AttachMaxKB`، الصلاحية، الشاشة |
| `tools/queries.py`، `tools/reports_catalog.py`، `tools/forms.py` | `AttachmentListQuery`، `AttachmentReportQuery`، التقرير ومجموعته |
| `tools/forms_attachments.py` (جديد)، `forms_accounting.py`، `forms_purchases.py`، `forms_bank.py`، `forms_hr.py`، `tools/master_en.py` | الشاشة، المربع، أزرار المرفقات، الأسماء الإنجليزية |
| `src/vba/modAttachments.bas` (جديد)، `modAudit.bas`، `modSqlServer.bas`، `modTestAll.bas`، `tools/generate.py` | المنطق، تخطي `FileData` في التدقيق، النقل بالأجزاء، الاختبار |
| `tools/attachment_reference.py` (جديد)، `tools/sql_transfer_reference.py` | مرآة Python |
| `web/src/RetailStore.Data/Services/AttachmentService.cs`، `RetailStore.UI/Pages/AttachmentsPage.razor`، `RetailStore.Web/Api/AttachmentsApi.cs`، `RetailStore.Web/AttachmentDownload.cs` (جديدة)، `Audit.cs`، `WorkPages.cs`، `NavGroups.cs`، `ServiceCollectionExtensions.cs`، `ApiEndpoints.cs`، `Program.cs` | الويب والـ API |
| `tools/i18n_en.py`، `tools/i18n_web.py` | النصوص الإنجليزية |
| `tests/test_attachments.py` (جديد)، `web/tests/RetailStore.Tests/AttachmentTests.cs` (جديد)، وتحديث `test_relations` و`test_sql_transfer` و`ApiTests` | الاختبارات |

## 3. التثبيت
1. **Access:**
   - استورد من `dist/vba/` الوحدة الجديدة `modAttachments`، واستبدل `modAudit` و`modSqlServer` و`modTestAll` والوحدات المولَّدة
     (`modBuildSchema`، `modBuildForms`، `modBuildQueries`، `modBuildReports`، `modAppData`، `modServerQueryData`، `modLang`،
     `modLangData1` وما بعدها).
   - **Debug ← Compile**، ثم في Immediate بالترتيب:
     ```
     BuildSchema
     BuildQueries
     BuildForms
     BuildReports
     ```
   (أو شغّل `dist\tools\BuildFrontEnd.vbs` من جديد، ثم `BuildSchema` على قاعدة البيانات الخلفية.)
   - أعطِ صلاحية «المرفقات» لمن يرفع الملفات (المدير يأخذها تلقائيًا).
2. **SQL Server:** السكربتان من جديد (`python tools\deploy_web.py sql`).
3. **الويب:** الموقع بالإصدار الجديد (`python tools\deploy_web.py all`).

## 4. الاختبار
- **داخل Access:** `TestAttachments` (داخل معاملة تُلغى: Base64 ذهابًا وعودة، الأنواع والامتدادات، فحوص الإضافة بترتيبها، حفظ مرفق
  على مورد وعدّه، الحذف من غير صاحبه، الحذف، فحوص الحد)، ثم `RunAllTests`.
- **Python:** `tests/test_attachments.py` (المرآة، الاستعلامات والتقرير على SQLite، النقل بالأجزاء، الرسائل وترتيبها في VBA وC#، الويب
  والـ API).
- **xUnit:** `AttachmentTests` (2).

### خطوات يدوية
1. مركز المحاسبة ← «المرفقات» ← النوع «مورد» ← اختر موردًا ← وصف «عقد التوريد» ← «إضافة ملف» واختر PDF: يظهر في القائمة.
2. «فتح» (أو نقر مزدوج): يُفتح بقارئ PDF. «حفظ باسم» إلى سطح المكتب.
3. أضف ملف `exe`: «نوع الملف غير مسموح …». غيّر الحد إلى 10 وأضف صورة أكبر: «حجم الملف أكبر من الحد المسموح: 10 كيلوبايت.»
   ثم أرجع الحد 2048.
4. عرض فاتورة شراء ← «المرفقات»: تفتح الشاشة على الفاتورة؛ أرفق صورة فاتورة المورد. الشيكات ← «المرفقات» على شيك؛ الموارد البشرية ←
   «مرفقات العقد».
5. ادخل بمستخدم آخر بصلاحية المرفقات وحاول حذف ملف لم يضفه: «يحذف المرفق من أضافه أو من يملك صلاحية الإعدادات.»
6. مركز التقارير (الرقابة) ← «المرفقات المضافة على المستندات».
7. على الويب `/attachments`: نفس الخطوات، والملف يُفتح في المتصفح؛ وبعد نقل البيانات إلى SQL Server تظهر المرفقات نفسها في Access.
