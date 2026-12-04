namespace RetailStore.UI.Pages.Accounting;

/// <summary>The Arabic name of an account type (Accounts.AccountType), translated where it is shown.</summary>
public static class AccountTypes
{
    public static string Name(string type) => type switch
    {
        "ASSET" => "أصول",
        "LIABILITY" => "خصوم",
        "EQUITY" => "حقوق ملكية",
        "REVENUE" => "إيرادات",
        "EXPENSE" => "مصروفات",
        _ => type,
    };
}
