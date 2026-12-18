namespace RetailStore.UI.Services;

/// <summary>The texts of the users and account security pages of the web (docs/92), translated where they are shown.</summary>
public static class AccountTexts
{
    public const string PasswordSet = "تم تعيين كلمة المرور، وانتهت جلسات المستخدم.";
    public const string Unlocked = "تم فك قفل الحساب.";
    public const string TwoFactorReset = "تمت إعادة ضبط التحقق بخطوتين.";
    public const string SessionEnded = "تم إنهاء الجلسة.";
    public const string OtherSessionsEnded = "تم إنهاء الجلسات الأخرى.";
    public const string TwoFactorOn = "تم تفعيل التحقق بخطوتين.";
    public const string TwoFactorOff = "تم إيقاف التحقق بخطوتين.";
    public const string RoleSaved = "تم حفظ صلاحيات الدور.";
    public const string ScreensSaved = "تم حفظ صلاحيات الشاشات.";
    public const string Saved = "تم الحفظ";

    /// <summary>UserAdminService.StateOf.</summary>
    public static string StateName(string state) => state switch
    {
        "DISABLED" => "معطّل",
        "LOCKED" => "مقفل مؤقتًا",
        "NO_PASSWORD" => "بلا كلمة مرور",
        "TEMPORARY" => "كلمة مرور مؤقتة",
        _ => "نشط",
    };

    /// <summary>UserSessions.Channel.</summary>
    public static string ChannelName(string channel) => channel == "API" ? "التطبيقات (API)" : "المتصفح";

    /// <summary>The audit actions of a login.</summary>
    public static string LoginActionName(string action) => action switch
    {
        "LOGIN" => "دخول",
        "LOGOUT" => "خروج",
        "TWO_FACTOR_FAILED" => "رمز تحقق خاطئ",
        _ => "محاولة دخول فاشلة",
    };
}
