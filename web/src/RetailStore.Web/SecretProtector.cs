using System.Security.Cryptography;
using Microsoft.AspNetCore.DataProtection;
using RetailStore.Data.Services;

namespace RetailStore.Web;

/// <summary>The secrets kept in the database (the TOTP secret of two-step verification, docs/92) protected with the Data
/// Protection keys of the site (App_Data/keys, Hosting:KeysFolder): the database alone does not give them.</summary>
public sealed class DataProtectionSecretProtector(IDataProtectionProvider provider) : ISecretProtector
{
    private readonly IDataProtector protector = provider.CreateProtector("RetailStore.TwoFactor.v1");

    public string Protect(string plain) => protector.Protect(plain);

    public string? Unprotect(string protectedText)
    {
        try
        {
            return protector.Unprotect(protectedText);
        }
        catch (CryptographicException)
        {
            return null;                    // other keys (a database copied to another site): set it up again
        }
    }
}
