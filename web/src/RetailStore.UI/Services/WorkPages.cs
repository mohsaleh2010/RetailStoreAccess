namespace RetailStore.UI.Services;

/// <summary>A screen of the web that is not a data screen: its route, the Access form whose permission opens it, its
/// caption and subtitle.</summary>
public sealed record WorkPage(string Route, string FormName, string Caption, string Subtitle);

/// <summary>The work screens of the web (plan 6C, docs/79; plan 6D, docs/80; plan 6E, docs/81; plan 6F, docs/82), in the menu after the data
/// screens.</summary>
public static class WorkPages
{
    public static readonly IReadOnlyList<WorkPage> All =
    [
        new("pos", "frmPOS", "نقطة البيع", "فاتورة بيع: الأصناف بالباركود أو الاسم، والعميل، والدفع"),
        new("touch", "frmTouchPOS", "نقطة بيع المطعم", "شاشة لمس: طلب داخلي بطاولته أو سفري أو توصيل، والأصناف بفئاتها الملونة، والدفع نقدًا أو بطاقة"),
        new("cafe", "frmCafePOS", "نقطة بيع الكافيه", "شاشة لمس: المشروب بحجمه وإضافاته وملاحظاته، واسم العميل على الكوب، والدفع نقدًا أو بطاقة"),
        new("sales", "frmSalesInvoice", "فواتير المبيعات", "الفواتير بتاريخها وطباعتها مع رمز الفاتورة الإلكترونية"),
        new("quotations", "frmQuotation", "عروض الأسعار", "عرض سعر للعميل يُصدر بأسعاره وضريبته، ثم يتحوّل إلى طلبية أو فاتورة"),
        new("loyalty", "frmLoyalty", "نقاط الولاء وبطاقات الهدايا", "نقاط على مشتريات العملاء تُستبدل بكوبون خصم، وبطاقات هدايا مسبقة الدفع تُصرف في نقطة البيع"),
        new("sales-orders", "frmSalesOrder", "طلبيات العملاء", "طلبية العميل تُعتمد فتُحجز كمياتها، ثم تُسلَّم بأذونات التسليم وتُفوتر منها"),
        new("rep-day", "frmRepDay", "يوم المندوب", "فتح يوم المندوب، وتحميل السيارة وتفريغها وجردها، والبيع باسمه، ثم التسوية"),
        new("rep-visits", "frmRepVisits", "زيارات المندوبين", "خطة اليوم من خط السير، والزيارات خارجه، وتسجيل نتيجة كل زيارة"),
        new("commissions", "frmCommissions", "عمولات المندوبين", "مسير عمولات المندوبين لكل شهر: مسودة تُعدَّل، ثم ترحيل قيدها، والصرف بسند صرف نقدية"),
        new("payments", "frmCustomerPayment", "سندات القبض", "تحصيل من العملاء نقدًا أو بالبطاقة أو التحويل"),
        new("batches", "frmBatches", "التشغيلات وتواريخ الانتهاء", "رقم التشغيلة وتاريخ انتهائها عند الاستلام، والبيع من الأقرب انتهاءً، وتقرير قرب الانتهاء، وإتلاف المنتهي"),
        new("serials", "frmSerials", "الأرقام التسلسلية والضمان", "رقم لكل قطعة من الأصناف المتتبعة: استلامها وربطها بفاتورة البيع وضمانها وطلبات صيانتها"),
        new("product-variants", "frmProductVariants", "المقاسات والألوان", "صنف بمقاسات وألوان: كل مقاس ولون صنف له كوده وباركوده ورصيده، والموديل لا يُباع"),
        new("purchase", "frmPurchaseInvoice", "فاتورة شراء", "الأصناف بسعر الشراء ووحدتها، والمورد، والدفع، والمخزن"),
        new("purchase-orders", "frmPurchaseOrder", "أوامر الشراء", "أمر شراء للمورد يدويًا أو من اقتراح الشراء، ثم الاستلام بأذونات الاستلام"),
        new("purchases", "frmPurchaseView", "فواتير المشتريات", "فواتير الموردين بتاريخها وأسطرها"),
        new("landed-costs", "frmLandedCosts", "تكاليف الاستيراد", "توزيع الشحن والجمارك والتخليص على أصناف فاتورة الشراء وتحميلها على التكلفة"),
        new("supplier-payments", "frmSupplierPayment", "سندات الصرف", "الدفع للموردين نقدًا أو بالتحويل"),
        new("stock", "frmInventory", "المخزون", "رصيد كل صنف في كل مخزن، وكارت الصنف"),
        new("transfers", "frmStockTransfer", "التحويل بين المخازن", "إرسال الأصناف من مخزن إلى آخر واستلامها"),
        new("stock-documents", "frmStockDocument", "سندات الصرف والاستلام المخزني", "صرف أصناف من مخزن لجهة أو استلامها منها: مسودة ثم ترحيل"),
        new("assembly", "frmAssembly", "التجميع والتصنيع", "مكونات الصنف، وأمر تجميع يصرف المكونات ويستلم الصنف بمجموع تكلفتها"),
        new("stock-notes", "frmStockNote", "أذونات التسليم والاستلام", "تسليم أصناف لعميل أو استلامها من مورد قبل الفاتورة، ثم الفاتورة من الإذن"),
        new("barcode-labels", "frmBarcodeLabels", "طباعة ملصقات الباركود", "قائمة أصناف بعدد ملصقات كل صنف، تُطبع بمقاسات إعدادات الملصقات"),
        new("stock-count", "frmStockCount", "الجرد", "جرد مخزن بالباركود أو بالكتابة، ثم ترحيل الفروقات تسويات"),
        new("treasury", "frmTreasury", "الخزينة", "رصيد كل صندوق وحركته، واستلام التحويلات بين الصناديق"),
        new("cash-vouchers", "frmCashVoucher", "سندات النقدية والتحويل", "قبض وصرف نقدية من الصناديق، والتحويل بينها"),
        new("cash-transfers", "frmCashTransfers", "التحويلات بالطريق", "تحويلات بين الصناديق تنتظر تأكيد الاستلام من أمين الصندوق المستلم"),
        new("cheques", "frmCheques", "الشيكات الواردة والصادرة", "شيكات العملاء تحت التحصيل وشيكات الموردين حتى يصرفها البنك أو ترتد"),
        new("bank-transactions", "frmBankTx", "الحركات البنكية", "أرصدة البنوك، والإيداع والسحب والتحويل وتسوية مدى"),
        new("accounting", "frmAccounting", "المحاسبة والمالية", "كل شاشات الحسابات في مكان واحد"),
        new("accounts", "frmAccounts", "دليل الحسابات", "شجرة الحسابات: الحسابات الرئيسية والفرعية ورصيد كل حساب"),
        new("journal", "frmJournal", "قيود اليومية", "القيود المبنية من العمليات، وسطور كل قيد"),
        new("ledger", "frmLedger", "كشف حساب ودفتر الأستاذ", "رصيد أول المدة، ثم كل سطر قيد بالرصيد بعده"),
        new("trial-balance", "frmLedger", "ميزان المراجعة", "رصيد أول المدة وحركة الفترة والرصيد الختامي لكل حساب"),
        new("aging", "frmAging", "أعمار الديون", "المتبقي من كل فاتورة آجلة حسب تأخيرها عن تاريخ الاستحقاق"),
        new("allocation", "frmAllocation", "ربط السداد بالفواتير", "اختر السند ثم الفاتورة التي يسددها. ما لا يُربط يسدد أقدم الفواتير استحقاقًا"),
        new("installments", "frmInstallments", "البيع بالتقسيط", "جدول أقساط لكل فاتورة آجلة، وتحصيل القسط بسند قبض مربوط بالفاتورة، والأقساط المتأخرة"),
        new("fiscal-periods", "frmFiscalPeriods", "الفترات المالية", "السنوات أو الفترات المالية بالترتيب، وأرصدة أول كل فترة وميزانيتها الافتتاحية"),
        new("period-closing", "frmPeriodClosing", "إقفال الفترات والسنة المالية", "بعد الإقفال لا يُضاف ولا يُعدَّل ولا يُحذف أي مستند بتاريخ مقفل"),
        new("vat-return", "frmVatReturn", "إقرار ضريبة القيمة المضافة", "خانات نموذج الإقرار الضريبي من المستندات، ثم الاعتماد وقيد التسوية والسداد"),
        new("opening-balances", "frmOpeningBalances", "أرصدة بداية التشغيل", "رصيد كل حساب وعميل ومورد وصندوق وبنك وصنف يوم بدء التشغيل، مقابل حساب الأرصدة الافتتاحية"),
        new("budget", "frmBudget", "الموازنة التقديرية", "مبلغ شهري لكل حساب إيرادات أو مصروفات (ويمكن لكل مركز)، ثم المقارنة بالفعلي"),
        new("fixed-assets", "frmAssets", "الأصول الثابتة", "سجل الأصول وقيد شرائها، والإهلاك بالقسط الثابت أو المتناقص، والبيع أو الاستبعاد"),
        new("depreciation", "frmDepreciation", "الإهلاك الشهري", "قيد إهلاك كل شهر بالترتيب: مصروف الإهلاك ومجمع الإهلاك لكل أصل"),
        new("asset-changes", "frmAssetChanges", "إعادة تقييم الأصول ونقلها", "قيمة جديدة للأصل وعمره الباقي، أو نقله إلى فرع أو مركز تكلفة آخر"),
        new("hr", "frmHR", "الموارد البشرية: الوثائق والعقود", "وثائق الموظف وتواريخ انتهائها، وعقود العمل وتجديدها"),
        new("attendance", "frmAttendance", "الحضور والانصراف", "يوم كل موظف: حاضر بوقتي الحضور والانصراف، أو غائب، أو إجازة، ودقائق التأخير والإضافي"),
        new("my-attendance", "frmMyAttendance", "حضوري وانصرافي", "سجّل حضورك عند بدء العمل وانصرافك عند انتهائه"),
        new("messages", "frmMessages", "الرسائل SMS وواتساب", "الفاتورة للعميل، والتذكير بالسداد، وجاهزية الطلبية، ورسالة حرة"),
        new("attachments", "frmAttachments", "المرفقات", "صورة فاتورة المورد والعقد والشيك وغيرها، محفوظة مع المستند داخل قاعدة البيانات"),
        new("approvals", "frmApprovals", "الاعتمادات", "طلبات اعتماد أوامر الشراء والخصم والمصروفات بمستوياتها، ومستويات كل نوع"),
        new("payroll", "frmPayroll", "مسير الرواتب", "مسير كل شهر: الرواتب والبدلات والإضافي والخصومات والتأمينات، ثم الترحيل والصرف"),
        new("financials", "frmFinancials", "القوائم المالية", "قائمة الدخل والميزانية من القيود، مع فترة المقارنة"),
        new("sales-returns", "frmSalesReturn", "مرتجعات المبيعات", "إشعار دائن من رقم الفاتورة: الكمية المرتجعة، والرد نقدًا أو الخصم من الرصيد"),
        new("purchase-returns", "frmPurchaseReturn", "مرتجعات المشتريات", "إرجاع أصناف فاتورة شراء للمورد: نقدًا أو خصمًا من المستحق له"),
        new("cash-closing", "frmCashClosing", "تصفية يومية الكاشير", "الرصيد الدفتري للصندوق من آخر تصفية، والنقدية الفعلية، والعجز أو الزيادة، والترحيل للخزينة"),
        new("bank-reconciliation", "frmBankRecon", "التسوية البنكية", "مطابقة كشف البنك مع الدفاتر واعتماد التسوية"),
        new("manual-entries", "frmManualEntry", "القيود اليدوية", "قيد يومية يدوي بأسطره المدينة والدائنة، وتعديله وحذفه وعكسه"),
        new("reports", "frmReportCenter", "مركز التقارير", "تقارير البرنامج كلها من استعلاماته: المبيعات والمخزون والخزينة والحسابات"),
        // plan 8, batch 8I (docs/106): the roles, the screens of each user, the audit trail and the advanced search
        new("roles", "frmRoles", "الأدوار والصلاحيات", "حدد ما يستطيع كل دور فعله"),
        new("user-screens", "frmUserScreens", "صلاحيات الشاشات", "الشاشات التي يفتحها كل مستخدم، والإضافة والتعديل والحذف في كل شاشة"),
        new("audit-log", "frmAuditLog", "سجل التدقيق", "من أضاف أو عدّل أو حذف، ومتى، ومن أي جهاز، والقيم قبل وبعد"),
        new("search", "frmSearch", "البحث المتقدم", "ابحث بالاسم أو الكود أو الباركود أو رقم الفاتورة أو الجوال"),
        // plan 8, batch 8J-1 (docs/107): e-invoicing, the office tasks and the English names
        new("einvoices", "frmEInvoices", "الفاتورة الإلكترونية", "حالة إرسال فواتير البيع والمرتجعات للمنظومة، وإعادة الإرسال"),
        new("office-sync", "frmOfficeSync", "مهام المكتب", "تحديث القيود وإرسال الفواتير الإلكترونية لمستندات الويب ونقاط البيع وتطبيق المندوب"),
        new("english-names", "frmEnglishNames", "الأسماء الإنجليزية", "اسم إنجليزي لكل عميل ومورد ومنتج وصندوق وحساب: يظهر في الواجهة الإنجليزية"),
        // plan 8, batch 8J-2 (docs/108): the setup of the e-invoicing platforms
        new("zatca-setup", "frmZatcaSetup", "إعداد ربط منصة فاتورة", "تسجيل الجهاز لدى هيئة الزكاة والضريبة والجمارك بخطواته الثلاث، ومفتاحه وشهادته (السعودية)"),
        new("eta-setup", "frmEtaSetup", "إعداد ربط منظومة الإيصال الإلكتروني", "بيانات دخول جهاز نقطة البيع والبرنامج وبرنامج التوقيع لدى مصلحة الضرائب (مصر)"),
        // plan 8, batch 8K (docs/109): the backup, the database and the activations
        new("backup", "frmBackup", "النسخ الاحتياطي", "نسخة احتياطية من قاعدة البيانات على الخادم، أو نسخة بيانات للتنزيل، وقائمة النسخ والاستعادة"),
        new("database", "frmSqlServer", "قاعدة البيانات", "حالة قاعدة SQL Server وإصدار استعلاماتها، وجداولها وصفوفها، وتشغيل سكربتي الترقية"),
        new("activation", "frmActivation", "تفعيل البرنامج", "الأجهزة المفعّل عليها Access وإلغاء تفعيل أحدها؛ الموقع لا يحتاج تفعيلًا"),
    ];

    // ------------------------------------------------------------------ the users screens (batch 8I, docs/106): modSecurityScreens

    /// <summary>lblNote of ShowUserScreensState: an administrator, a user with his own screens, a user who follows his role.</summary>
    public const string AdminScreensNote = "مدير النظام يفتح كل الشاشات بكل الصلاحيات دائمًا.";
    public const string CustomScreensNote = "حدد الشاشات والإجراءات ثم اضغط «حفظ». الصلاحيات الخاصة (تقارير الأرباح، تعديل السعر، " +
                                            "الخصم...) تبقى من دور المستخدم في شاشة الأدوار.";
    public const string RoleScreensNote = "المستخدم يتبع صلاحيات دوره كما في القائمة. فعّل «صلاحيات شاشات خاصة» لتحديد شاشاته وحده.";

    /// <summary>lblRules of frmChangePassword (ChangePasswordLoad, MIN_PASSWORD_LENGTH = 6).</summary>
    public const string PasswordRules = "6 أحرف على الأقل، ولا تساوي اسم المستخدم";

    /// <summary>The name of a ZatcaStatus, as EInvoiceReportQuery shows it (tools/queries.py).</summary>
    public static string StatusName(string status) => status switch
    {
        "PENDING" => "بانتظار الإرسال",
        "REPORTED" => "مُبلَّغ",
        "CLEARED" => "معتمد",
        "WARNING" => "مقبول مع تحذير",
        "REJECTED" => "مرفوض",
        "SUBMITTED" => "مُرسل",
        "VALID" => "صالح",
        "INVALID" => "غير صالح",
        "CANCELLED" => "ملغى",
        _ => "لا يُرسل",
    };

    /// <summary>modRepRoutes.VisitResultRows: the name of a visit result (PENDING = not done yet).</summary>
    public static string VisitResultName(string? code) => code switch
    {
        "ORDER" => "طلبية",
        "SALE" => "بيع",
        "PAYMENT" => "تحصيل",
        "NO_SALE" => "بلا نتيجة",
        "CLOSED" => "المحل مغلق",
        _ => "لم تتم",
    };

    /// <summary>RepVisitListQuery.PlanName.</summary>
    public static string VisitPlanName(bool planned) => planned ? "من خط السير" : "خارج الخط";

    public const string RouteAlreadyPlanned = "عملاء خط السير موجودون في زيارات هذا اليوم.";
    public const string ChooseVisit = "اختر الزيارة من القائمة.";
    public const string RepDaySettled = "تمت تسوية يوم المندوب ";

    /// <summary>The messages of frmCommissions (modSalesReps: CommissionsCreate, CommissionsRebuild / Post / Unpost).</summary>
    public const string ChooseMonth = "اختر الشهر.";
    public const string CommissionRebuilt = "تمت إعادة إنشاء الأسطر.";
    public const string CommissionPosted = "تم ترحيل مسير العمولات.";
    public const string CommissionUnposted = "عاد المسير مسودة.";

    /// <summary>The messages of frmCheques (modCheque: SaveCheque, CollectCheque, BounceCheque, UndoCheque, DeleteSelectedCheque).</summary>
    public const string ChequeSaved = "تم تسجيل الشيك ";
    public const string ChequeCollected = "تم تحصيل الشيك في البنك.";
    public const string ChequePaid = "تم تسجيل صرف الشيك.";
    public const string ChequeBounced = "تم تسجيل ارتداد الشيك.";
    public const string ChequeUndone = "عاد الشيك تحت التحصيل.";
    public const string ChequeDeleted = "تم حذف الشيك.";
    public const string AskBounceIn = "تسجيل ارتداد الشيك؟ يعود مبلغه على العميل.";
    public const string AskBounceOut = "تسجيل ارتداد الشيك؟ يعود مبلغه على المورد.";
    public const string AskUndoCheque = "إرجاع الشيك إلى «تحت التحصيل» وحذف قيد تحصيله أو ارتداده؟";
    public const string AskDeleteCheque = "حذف الشيك المحدد وقيده؟";

    /// <summary>The choices of cboShow of frmCheques.</summary>
    public static readonly (string Key, string Name)[] ChequeShows =
        [("PENDING", "تحت التحصيل"), ("DUE", "مستحقة خلال 7 أيام أو فات استحقاقها"), ("COLLECTED", "المحصَّلة / المصروفة"), ("BOUNCED", "المرتدة"), ("ALL", "الكل")];

    /// <summary>The choices of cboDirection of frmCheques.</summary>
    public static readonly (string Key, string Name)[] ChequeDirections = [("IN", "شيكات واردة (من العملاء)"), ("OUT", "شيكات صادرة (للموردين)")];

    /// <summary>The status of a cheque as ChequesQuery names it.</summary>
    public static string ChequeStatusName(string status, string direction) => status switch
    {
        "PENDING" => "تحت التحصيل",
        "COLLECTED" => direction == "IN" ? "محصَّل" : "مصروف",
        _ => "مرتد",
    };

    /// <summary>The hint of frmCashTransfers (TransfersLoad).</summary>
    public const string TransfersHint = "التحويل يدخل الصندوق المستلم عند تأكيد استلامه، وحتى ذلك في حساب «نقدية بالطريق». " +
                                        "إلغاء التحويل يعيد المبلغ للصندوق المرسِل.";

    /// <summary>cboKind of frmAging and frmAllocation.</summary>
    public static readonly (string Key, string Name)[] PartyKinds = [("C", "العملاء"), ("S", "الموردون")];

    /// <summary>The states of a serial and of its warranty (frmSerials, docs/119).</summary>
    public static readonly (string Key, string Name)[] SerialStates = [("IN_STOCK", "في المخزون"), ("SOLD", "مباع"),
        ("NONE", "بدون ضمان"), ("IN", "داخل الضمان"), ("ENDED", "انتهى الضمان")];

    /// <summary>The states of a batch (frmBatches, docs/121): EMPTY, EXPIRED, NEAR, OK.</summary>
    public static readonly (string Key, string Name)[] BatchStates = [("EMPTY", "نفدت"), ("EXPIRED", "منتهية"),
        ("NEAR", "قرب الانتهاء"), ("OK", "سارية")];

    /// <summary>The moves of a batch (BatchMoveQuery, docs/121).</summary>
    public static readonly (string Key, string Name)[] BatchMoveTypes = [("RECEIVE", "استلام"), ("SALE", "بيع"),
        ("RETURN", "مرتجع بيع"), ("WRITE_OFF", "إتلاف"), ("ADJUST", "تسوية"), ("TRANSFER", "نقل")];

    /// <summary>The states of a repair request (frmSerials, docs/119).</summary>
    public static readonly (string Key, string Name)[] RepairStates = [("OPEN", "مفتوح"), ("DONE", "تم الإصلاح"),
        ("DELIVERED", "سُلِّم للعميل")];

    /// <summary>The names of the moves of frmLoyalty (docs/118): EARN, REDEEM, ADJUST.</summary>
    public static readonly (string Key, string Name)[] LoyaltyMoveTypes = [("EARN", "كسب"), ("REDEEM", "استبدال النقاط"), ("ADJUST", "تعديل")];

    /// <summary>cboShow of frmInstallments (docs/115): OPEN, LATE, DONE, ALL.</summary>
    public static readonly (string Key, string Name)[] InstallmentShows =
        [("OPEN", "الجارية والمتأخرة"), ("LATE", "المتأخرة فقط"), ("DONE", "المكتملة"), ("ALL", "الكل")];

    /// <summary>The messages of frmAging and frmAllocation (modAging: AgingRefresh, PickedParty, DoAllocate, DoRemoveAllocation,
    /// DoAutoAllocate).</summary>
    public const string AgingNoDate = "أدخل تاريخ أعمار الديون.";
    public const string AgingInfoCustomers = "مستند مفتوح. اختر عميلًا لعرض فواتيره.";
    public const string AgingInfoSuppliers = "مستند مفتوح. اختر موردًا لعرض فواتيره.";
    public const string PickCustomer = "اختر العميل.";
    public const string PickSupplier = "اختر المورد.";
    public const string PickPaymentAndInvoice = "اختر السند والفاتورة.";
    public const string AskRemoveAllocation = "إلغاء ربط هذا المبلغ بالفاتورة؟";
    public const string AskAutoAllocate = "ربط كل المبالغ غير المربوطة بأقدم الفواتير استحقاقًا؟";
    public const string NothingToAllocate = "لا توجد مبالغ غير مربوطة أو فواتير مفتوحة.";
    public const string Allocated = "تم الربط";

    /// <summary>The texts of frmFiscalPeriods (modFiscal: FiscalPeriodsRefresh, FiscalAddPeriod, FiscalDeleteLast).</summary>
    public const string FirstPeriodHint = "الفترة الأولى تبدأ في 1 يناير (والسنوات قبلها ميلادية) أو قبل أول قيد. " +
                                          "بعدها تُضاف الفترات بالترتيب، ولا تزيد الفترة على 24 شهرًا.";
    public const string NextPeriodHint = "الفترة الجديدة تبدأ في اليوم التالي لنهاية آخر فترة، ولا تنتهي فترتان في سنة ميلادية " +
                                         "واحدة. تُحذف آخر فترة فقط، وهي غير مقفلة.";
    public const string PeriodAdded = "تمت إضافة الفترة";
    public const string AskDeleteLastPeriod = "حذف آخر فترة مالية؟";

    /// <summary>The texts of frmPeriodClosing (modClosing: PeriodClosingRefresh, DoClosePeriod, DoReopenPeriod, DoCloseYear,
    /// DoReopenYear).</summary>
    public const string ClosedThroughText = "الفترة مقفلة حتى";
    public const string NothingClosed = "لا توجد فترة مقفلة";
    public const string YearWord = "السنة";
    public const string YearClosedInfo = "مقفلة: صافي الربح المرحَّل للأرباح المحتجزة";
    public const string YearOpenInfo = "غير مقفلة";
    public const string YearNetInfo = "صافي الربح (الخسارة)";
    public const string PickClosingDay = "اختر آخر يوم في الفترة التي تُقفل.";
    public const string AskClosePeriod = "إقفال كل المستندات حتى";
    public const string AskClosePeriodNote = "بعدها لا يُضاف ولا يُعدَّل ولا يُحذف أي مستند بتاريخ حتى هذا اليوم.";
    public const string PeriodClosedText = "تم إقفال الفترة حتى";
    public const string AskReopenPeriod = "إعادة الفتح: تصبح الفترة مقفلة";
    public const string ReopenAll = "بالكامل (لا تبقى فترة مقفلة)";
    public const string PeriodReopened = "تمت إعادة فتح الفترة.";
    public const string AskCloseYear = "إقفال السنة";
    public const string AskCloseYearNet = "يُقيَّد صافي الربح (الخسارة)";
    public const string AskCloseYearThrough = "في الأرباح المحتجزة، وتُقفل السنة كلها حتى";
    public const string YearClosedText = "تم إقفال السنة";
    public const string AskReopenYear = "إعادة فتح السنة";
    public const string AskReopenYearNote = "يُحذف قيد إقفالها وتُفتح فترتها.";
    public const string YearReopenedText = "تمت إعادة فتح السنة";

    /// <summary>The action of a row of PeriodClosings as CLOSING_HISTORY names it.</summary>
    public static string ClosingActionName(string action) => action switch
    {
        "CLOSE" => "إقفال فترة",
        "REOPEN" => "إعادة فتح",
        "YEAR_CLOSE" => "إقفال سنة",
        _ => "إعادة فتح سنة",
    };

    /// <summary>The texts of frmVatReturn (plan 8, batch 8G-2, docs/101: VatSaveDraft, VatDeleteDraft, VatFile, VatUnfile, VatPay,
    /// VatUnpay, VatShowNet).</summary>
    public const string VatPeriodMissing = "أدخل بداية الفترة الضريبية ونهايتها.";
    public const string VatDraftSaved = "تم حفظ مسودة الإقرار.";
    public const string AskDeleteVatDraft = "حذف مسودة الإقرار؟";
    public const string VatFiledDateMissing = "أدخل تاريخ اعتماد الإقرار (يوم تقديمه).";
    public const string AskFileVat = "اعتماد الإقرار؟";
    public const string AskFileVatNote = "تُحفظ قيمه كما هي الآن، ويُنشأ قيد التسوية بتاريخ";
    public const string VatFiledText = "تم اعتماد الإقرار";
    public const string AskCloseAfterVat = "إقفال الفترة حتى";
    public const string AskCloseAfterVatNote = "حتى لا تتغير مستندات الإقرار؟";
    public const string CloseAfterVatReason = "بعد اعتماد الإقرار الضريبي";
    public const string AskUnfileVat = "إلغاء اعتماد الإقرار؟ يُحذف قيد التسوية ويعود الإقرار مسودة.";
    public const string VatPayMissing = "أدخل تاريخ السداد والمبلغ وحساب البنك.";
    public const string VatPaidText = "تم تسجيل سداد الضريبة.";
    public const string AskUnpayVat = "إلغاء سداد الإقرار؟ يُحذف قيد السداد.";
    public const string VatNetDueText = "صافي الضريبة المستحقة:";
    public const string VatRefundText = "ضريبة مستردة (تُرحَّل للإقرار التالي):";

    public static string VatStatusName(string status) => status == "FILED" ? "معتمد" : "مسودة";

    public static string PaymentTypeName(string type) => type == "CREDIT" ? "آجل" : "نقدي";

    /// <summary>The texts of frmOpeningBalances (plan 8, batch 8G-3, docs/102: OpeningSaveDate, OpeningShowPart, OpeningRemoveLine,
    /// OpeningGridAfterUpdate, OpeningStockFill, OpeningStockPost, OpeningStockImport, OpeningStockTemplate, OpeningStockRemoveLine).</summary>
    public const string OpeningDateMissing = "أدخل تاريخ بدء التشغيل.";
    public const string AskOpeningDate = "كل الأرصدة الافتتاحية تصبح بتاريخ";
    public const string AskContinue = "متابعة؟";
    public const string OpeningDateSaved = "تم حفظ تاريخ بدء التشغيل.";
    public const string OpeningDateHint = "كل الأرصدة الافتتاحية بهذا التاريخ. لا يكون بعد أول مستند، ولا في فترة مقفلة.";
    public const string OpeningDateFirst = "احفظ تاريخ بدء التشغيل أولًا، ثم أدخل الأرصدة.";
    public const string OpeningChanged = "تغيرت الأرصدة: اضغط «تحديث الإجمالي».";
    public const string AskDeleteOpeningLine = "حذف رصيد هذا الحساب؟";
    public const string AskDeleteStockLine = "حذف هذا السطر؟";
    public const string AskUnpostStockLine = "إلغاء ترحيل رصيد هذا الصنف؟ تُحذف حركته ويعود رصيده صفرًا.";
    public const string StockFilledPrefix = "أُضيف";
    public const string StockFilledSuffix = "صنفًا بكمية صفر. اكتب الكميات، ثم «ترحيل الرصيد».";
    public const string AskPostOpeningStock = "ترحيل الرصيد الافتتاحي للأصناف بتاريخ";
    public const string AskPostOpeningStockNote = "بعد الترحيل لا يُعدَّل الرصيد إلا بإلغاء ترحيله.";
    public const string StockPostedPrefix = "رُحِّل رصيد";
    public const string StockPostedSuffix = "صنفًا.";
    public const string StockSkippedPrefix = "لم يُرحَّل";
    public const string StockSkippedSuffix = "صنفًا لأن لها حركات أو لا تتابع المخزون.";
    public const string TemplateSavedNote = "اكتب الكميات والتكلفة، ثم «استيراد من Excel».";
    public const string FileReadError = "تعذر قراءة الملف:";
    public const string OpeningTemplateName = "OpeningStock";

    /// <summary>The texts of frmBudget (plan 8, batch 8G-4, docs/103: BudgetTotals, BudgetCreate, BudgetAddAccounts, BudgetFill,
    /// BudgetSpread, BudgetDelete).</summary>
    public const string CreateBudgetFirst = "أنشئ موازنة للسنة.";
    public const string BudgetCreated = "أُنشئت الموازنة بسطر لكل حساب إيرادات ومصروفات";
    public const string BudgetCreatedNote = "اكتب المبالغ، أو انسخها من فعلي سنة سابقة.";
    public const string AccountsAddedSuffix = "حساب.";
    public const string FillYearMissing = "اكتب السنة التي يُنسخ فعليها.";
    public const string AskFillBudget = "ملء كل أشهر الموازنة من فعلي سنة";
    public const string AskFillBudgetBy = "بزيادة";
    public const string AskFillBudgetNote = "تُستبدل المبالغ الحالية.";
    public const string SpreadMissing = "اختر سطرًا في الجدول واكتب المبلغ السنوي.";
    public const string AskDeleteBudget = "حذف الموازنة كلها بأسطرها؟";

    /// <summary>The months of the lines (forms_budget.MONTHS).</summary>
    public static readonly string[] MonthNames = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];

    /// <summary>The texts of frmAssets, frmDepreciation and frmAssetChanges (plan 8, batch 8H-1, docs/104: AssetSave, AssetDelete,
    /// AssetDispose, AssetUndoDisposal, AssetOpenChanges, AssetRefresh, DepreciationRefresh, DepreciationRun, DepreciationUndo,
    /// AssetChangesRefresh, AssetChangesRevalue, AssetChangesUndoReval, AssetChangesTransfer, AssetChangesUndoTransfer).</summary>
    public const string AssetSaved = "تم حفظ الأصل وقيد شرائه.";
    public const string AssetEdited = "تم حفظ التعديل.";
    public const string AskDeleteAsset = "حذف الأصل وقيد شرائه؟";
    public const string PickAsset = "اختر الأصل من القائمة.";
    public const string AskDisposeAsset = "بيع أو استبعاد الأصل في";
    public const string AskUndoDisposal = "إلغاء بيع / استبعاد الأصل؟";
    public const string NewAssetFirstMonth = "أصل جديد: قسط الشهر الأول";
    public const string NextDepreciationMonth = "الشهر التالي للتسجيل:";
    public const string PickDepreciationMonth = "اختر آخر شهر يُسجَّل إهلاكه.";
    public const string AskRecordDepreciation = "تسجيل الإهلاك لكل شهر لم يُسجَّل حتى";
    public const string DepreciationRecorded = "تم تسجيل إهلاك";
    public const string DepreciationRecordedMonths = "شهر.";
    public const string AskDeleteDepreciation = "حذف قيد إهلاك شهر";
    public const string PickAssetOfAssets = "اختر الأصل من شاشة الأصول الثابتة.";
    public const string NewValueMissing = "اكتب القيمة الجديدة للأصل.";
    public const string AskRevalue = "إعادة تقييم الأصل إلى";
    public const string Revalued = "تمت إعادة التقييم وقيدها.";
    public const string AskDeleteRevaluation = "حذف آخر إعادة تقييم للأصل؟";
    public const string AskTransferAsset = "نقل الأصل إلى مركز التكلفة المختار؟";
    public const string AssetTransferred = "تم نقل الأصل وقيده.";
    public const string AskDeleteAssetTransfer = "حذف آخر نقل للأصل وإرجاعه إلى مركزه السابق؟";

    /// <summary>The texts of frmPayroll (plan 8, batch 8H-2, docs/105: PayrollRebuild, PayrollPost, PayrollUnpost, PayrollDelete,
    /// PayrollPay, PayrollUndoPay, SaveGosiRates, PayrollTotals).</summary>
    public const string AskRebuildPayroll = "إعادة إنشاء أسطر المسير من بيانات الموظفين؟ تضيع التعديلات المكتوبة فيه.";
    public const string AskPostPayroll = "ترحيل المسير وإنشاء قيد الرواتب؟";
    public const string AskUnpostPayroll = "إلغاء ترحيل المسير وحذف قيده؟";
    public const string AskDeletePayroll = "حذف مسودة المسير؟";
    public const string AskUndoPayrollPay = "إلغاء صرف الرواتب وحذف قيده؟";
    public const string PayrollPosted = "تم ترحيل المسير.";
    public const string PayrollPaid = "تم تسجيل صرف الرواتب.";
    public const string PayrollUnpaid = "تم إلغاء الصرف.";
    public const string GosiRatesSaved = "تم حفظ نسب التأمينات. تُطبَّق على المسودات عند تعديلها أو ترحيلها.";
    public const string PayrollDraftState = "مسودة مسير";
    public const string PayrollDraftHint = "عدّل الإضافي والخصومات ثم «ترحيل المسير».";
    public const string PayrollPostedState = "مرحَّل";
    public const string PayrollPaidIn = "ومصروف في";
    public const string PayrollNotPaid = "لم يُصرف بعد";

    /// <summary>The amounts a draft line of frmPayrollLines edits (EDITABLE of forms_payroll), in the order of the grid.</summary>
    public static readonly (string Title, string Field)[] PayrollAmountColumns =
    [
        ("الإضافي", "Overtime"), ("مكافآت", "Additions"), ("غياب", "AbsenceDeduction"), ("سلفة", "AdvanceDeduction"), ("جزاءات", "OtherDeduction"),
    ];

    public static string SubTypeName(string subType) => subType == "STANDARD" ? "فاتورة ضريبية" : "فاتورة ضريبية مبسطة";

    public const string NoProduct = "لا يوجد صنف بهذا الرمز أو الاسم.";
    public const string ChooseCustomer = "اختر العميل.";
    public const string InvoiceSaved = "تم حفظ الفاتورة ";
    public const string ChangeDue = " - الباقي للعميل ";
    public const string PaymentSaved = "تم حفظ سند القبض ";
    public const string ChooseSupplier = "اختر المورد.";
    public const string PurchaseSaved = "تم حفظ فاتورة الشراء ";
    public const string SupplierPaymentSaved = "تم حفظ سند الصرف ";
    public const string TransferSaved = "تم حفظ التحويل ";
    public const string TransferDone = "تمت العملية على التحويل ";
    public const string VoucherSaved = "تم حفظ السند ";
    public const string BankTxSaved = "تم حفظ الحركة ";
    public const string BankTxDeleted = "تم حذف الحركة ";
    public const string JournalUpdated = "تم تحديث القيود.";
    public const string ClosingSaved = "تم حفظ التصفية ";
    public const string SalesReturnSaved = "تم حفظ المرتجع ";
    public const string PurchaseReturnSaved = "تم حفظ مرتجع المشتريات ";
    public const string ManualSaved = "تم حفظ القيد ";
    public const string ManualDeleted = "تم حذف القيد.";
    public const string ReconFinished = "تم اعتماد التسوية البنكية.";
    public const string StockDocSaved = "تم حفظ السند ";
    public const string StockDocDone = "تمت العملية على السند ";
    public const string StockNoteSaved = "تم حفظ الإذن ";
    public const string StockNoteDone = "تمت العملية على الإذن ";
    public const string NoteInvoiced = "صدرت الفاتورة ";
    public const string QuotationSaved = "تم حفظ العرض ";
    public const string QuotationDone = "تمت العملية على العرض ";
    public const string OrderSaved = "تم حفظ الطلبية ";
    public const string OrderDone = "تمت العملية على الطلبية ";
    public const string PurchaseOrderSaved = "تم حفظ أمر الشراء ";
    public const string PurchaseOrderDone = "تمت العملية على أمر الشراء ";
    public const string SuggestCreated = "أُنشئت مسودات أوامر الشراء: ";
    public const string SuggestSkipped = "أصناف بلا مورد نشط لم تدخل، حدّد مورد الصنف في شاشة المنتجات: ";
    public const string CountOpened = "تم بدء الجرد ";
    public const string CountCancelled = "تم إلغاء الجرد ";
    public const string NegativeCount = "الكمية الفعلية لا يمكن أن تكون سالبة.";

    /// <summary>modCash VOUCHER_TYPES.</summary>
    public static string VoucherTypeName(string type) => type switch
    {
        "IN" => "سند قبض نقدية",
        "OUT" => "سند صرف نقدية",
        _ => "تحويل بين الصناديق",
    };

    /// <summary>The categories of a cash voucher (modCash IN_CATEGORIES / OUT_CATEGORIES; the advance of an employee and the
    /// commission of a rep since batch 8F-1, docs/98).</summary>
    public static readonly (string Key, string Name)[] CashInCategories =
        [("OTHER", "قبض نقدية (إيرادات أخرى)"), ("OWNER", "إيداع من المالك"), ("ADVANCE", "سداد سلفة موظف")];

    public static readonly (string Key, string Name)[] CashOutCategories =
        [("EXPENSE", "مصروف (يُسجل في المصروفات)"), ("OWNER", "تسوية / مسحوبات المالك"), ("ADVANCE", "سلفة موظف"),
         ("COMMISSION", "صرف عمولة مندوب"), ("OTHER", "صرف آخر")];

    /// <summary>Where the cash of a closing goes (frmCashClosing.cboDestination).</summary>
    public static readonly (string Key, string Name)[] ClosingDestinations =
        [("MAIN", "ترحيل إلى الخزينة الرئيسية"), ("OWNER", "تسليم للمالك (تسوية)"), ("KEEP", "يبقى في الصندوق")];

    /// <summary>The name of a transfer status (frmStockTransfer).</summary>
    public static string TransferStatusName(string status) => status switch
    {
        "DRAFT" => "مسودة",
        "SENT" => "بالطريق",
        _ => "مستلم",
    };

    /// <summary>The type of a stock voucher (StockDocListRefresh).</summary>
    public static string StockDocTypeName(string type) => type == "ISSUE" ? "صرف" : "استلام";

    /// <summary>The name of a note type (StockNoteListRefresh).</summary>
    public static string StockNoteTypeName(string type) => type == "DELIVERY" ? "تسليم" : "استلام";

    /// <summary>The name of a stock count status (ShowStockCount).</summary>
    public static string CountStatusName(string status) => status switch
    {
        "OPEN" => "مفتوح",
        "POSTED" => "مُرحّل",
        _ => "ملغى",
    };

    /// <summary>Format$(x, "#,##0.00").</summary>
    public static string Money(decimal v) => v.ToString("#,##0.00", System.Globalization.CultureInfo.InvariantCulture);

    public static string Qty(decimal v) => v.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture);
}
