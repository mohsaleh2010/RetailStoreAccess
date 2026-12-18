using System.Security.Cryptography;
using System.Text;

namespace RetailStore.Domain.Security;

/// <summary>Two-step verification (docs/92): time-based one-time passwords of RFC 6238 (HMAC-SHA1, 30 seconds, 6 digits),
/// the codes of Google Authenticator, Microsoft Authenticator and the like. The secret is 20 random bytes written in
/// Base32 (RFC 4648, no padding).</summary>
public static class Totp
{
    public const int StepSeconds = 30;
    public const int Digits = 6;
    /// <summary>A code of the step before or after is accepted too (a phone clock a little off).</summary>
    public const int Window = 1;
    private const string Alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567";

    public static string NewSecret() => Base32Encode(RandomNumberGenerator.GetBytes(20));

    /// <summary>The time step of a moment (Unix seconds / 30).</summary>
    public static long StepOf(DateTimeOffset at) => at.ToUnixTimeSeconds() / StepSeconds;

    /// <summary>The 6-digit code of a step (RFC 4226 dynamic truncation).</summary>
    public static string Code(string secret, long step)
    {
        byte[] key = Base32Decode(secret);
        byte[] counter = BitConverter.GetBytes(step);
        if (BitConverter.IsLittleEndian)
        {
            Array.Reverse(counter);
        }
        byte[] hash = HMACSHA1.HashData(key, counter);
        int offset = hash[^1] & 0x0F;
        int binary = ((hash[offset] & 0x7F) << 24) | (hash[offset + 1] << 16) | (hash[offset + 2] << 8) | hash[offset + 3];
        return (binary % 1_000_000).ToString("D6");
    }

    /// <summary>The step of a code typed now, or -1 when it is wrong or was already used (a step not after lastStep):
    /// a code read over someone's shoulder cannot be used again.</summary>
    public static long Verify(string secret, string? code, DateTimeOffset at, long lastStep)
    {
        string c = new((code ?? "").Where(char.IsDigit).ToArray());
        if (c.Length != Digits || string.IsNullOrEmpty(secret))
        {
            return -1;
        }
        long now = StepOf(at);
        for (long s = now - Window; s <= now + Window; s++)
        {
            if (s > lastStep && CryptographicOperations.FixedTimeEquals(Encoding.ASCII.GetBytes(Code(secret, s)), Encoding.ASCII.GetBytes(c)))
            {
                return s;
            }
        }
        return -1;
    }

    /// <summary>The link the authenticator app reads from the QR code (otpauth://totp/Issuer:account?secret=...).</summary>
    public static string ProvisioningUri(string issuer, string account, string secret)
    {
        string label = Uri.EscapeDataString(issuer) + ":" + Uri.EscapeDataString(account);
        return "otpauth://totp/" + label + "?secret=" + secret + "&issuer=" + Uri.EscapeDataString(issuer) +
               "&algorithm=SHA1&digits=" + Digits + "&period=" + StepSeconds;
    }

    /// <summary>The secret in groups of four, to type it by hand when the QR code cannot be read.</summary>
    public static string Grouped(string secret) =>
        string.Join(" ", Enumerable.Range(0, (secret.Length + 3) / 4).Select(i => secret.Substring(i * 4, Math.Min(4, secret.Length - i * 4))));

    public static string Base32Encode(byte[] data)
    {
        var sb = new StringBuilder((data.Length * 8 + 4) / 5);
        int buffer = 0, bits = 0;
        foreach (byte b in data)
        {
            buffer = (buffer << 8) | b;
            bits += 8;
            while (bits >= 5)
            {
                sb.Append(Alphabet[(buffer >> (bits - 5)) & 31]);
                bits -= 5;
            }
        }
        if (bits > 0)
        {
            sb.Append(Alphabet[(buffer << (5 - bits)) & 31]);
        }
        return sb.ToString();
    }

    public static byte[] Base32Decode(string text)
    {
        var output = new List<byte>();
        int buffer = 0, bits = 0;
        foreach (char ch in text.ToUpperInvariant())
        {
            int v = Alphabet.IndexOf(ch);
            if (v < 0)
            {
                continue;                       // spaces, dashes and padding
            }
            buffer = (buffer << 5) | v;
            bits += 5;
            if (bits >= 8)
            {
                output.Add((byte)((buffer >> (bits - 8)) & 0xFF));
                bits -= 8;
            }
        }
        return output.ToArray();
    }
}

/// <summary>The one-time recovery codes of two-step verification (docs/92): ten codes of ten characters shown once;
/// Employees.RecoveryCodes keeps only their digests (SHA-256, 16 hex characters each, comma-separated).</summary>
public static class RecoveryCodes
{
    public const int Count = 10;
    private const string Chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";     // no 0 / O, 1 / I

    public static List<string> New()
    {
        var list = new List<string>();
        for (int i = 0; i < Count; i++)
        {
            var c = new char[10];
            for (int j = 0; j < c.Length; j++)
            {
                c[j] = Chars[RandomNumberGenerator.GetInt32(Chars.Length)];
            }
            list.Add(new string(c, 0, 5) + "-" + new string(c, 5, 5));
        }
        return list;
    }

    public static string Normalize(string? code) =>
        new((code ?? "").ToUpperInvariant().Where(ch => Chars.Contains(ch) || char.IsDigit(ch) || char.IsLetter(ch)).ToArray());

    public static string Digest(string code) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(Normalize(code))))[..16];

    public static string Store(IEnumerable<string> codes) => string.Join(",", codes.Select(Digest));

    /// <summary>The stored digests less the code typed, or null when it is not one of them.</summary>
    public static string? Use(string? stored, string? code)
    {
        string n = Normalize(code);
        if (n.Length != 10)
        {
            return null;
        }
        var digests = (stored ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries).ToList();
        string d = Digest(n);
        return digests.Remove(d) ? string.Join(",", digests) : null;
    }

    public static int Left(string? stored) => (stored ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries).Length;
}
