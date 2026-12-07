using System.Formats.Asn1;
using System.Globalization;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;

namespace RetailStore.Domain.EInvoicing;

/// <summary>The onboarding of the device at ZATCA in C# (plan 8, batch 8J-2, docs/108): what modZatcaApi asks OpenSSL for
/// (the secp256k1 key, the certificate request, the test certificate of modZatcaXml) made by .NET, and the six compliance
/// samples of ZatcaSampleXml (tools/zatca_api_reference.py). The request carries the subject, the template name extension and
/// the device data (subjectAltName dirName) of ZatcaCsrConfig, encoded as "openssl req" with "string_mask = utf8only" does.</summary>
public static class ZatcaOnboarding
{
    public const string SolutionName = "RetailStoreAccess";

    /// <summary>Standard (B2B) and simplified (B2C) invoices.</summary>
    public const string InvoiceTypes = "1100";

    private const string TemplateOid = "1.3.6.1.4.1.311.20.2";

    /// <summary>The six document types of "1100": type code, sub-type and the caption of the report (ZatcaComplianceChecks).</summary>
    public static readonly (string TypeCode, string SubType, string Caption)[] Samples =
    [
        ("388", "0100000", "فاتورة ضريبية"), ("381", "0100000", "إشعار دائن ضريبي"), ("383", "0100000", "إشعار مدين ضريبي"),
        ("388", "0200000", "فاتورة مبسطة"), ("381", "0200000", "إشعار دائن مبسط"), ("383", "0200000", "إشعار مدين مبسط"),
    ];

    /// <summary>The buyer of the standard samples.</summary>
    public static readonly ZatcaParty SampleBuyer = new("Compliance Test Buyer", "399999999800003", "", "Prince Sultan", "2322", "",
                                                        "Al-Murabba", "Riyadh", "23333");

    /// <summary>modZatcaApi.ZatcaTemplateName.</summary>
    public static string TemplateName(string? env) => env switch
    {
        "PRODUCTION" => "ZATCA-Code-Signing",
        "SIMULATION" => "PREZATCA-Code-Signing",
        _ => "TSTZATCA-Code-Signing",
    };

    /// <summary>modZatcaApi.ZatcaConfigValue: one line, no comment (#) nor variable ($), single spaces.</summary>
    public static string ConfigValue(string? s)
    {
        string v = (s ?? "").Replace('#', ' ').Replace('$', ' ').Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ');
        return Regex.Replace(v, " {2,}", " ").Trim();
    }

    /// <summary>modZatcaApi.ZatcaCsrConfig: the configuration OpenSSL reads in Access, kept as the description of the request.</summary>
    public static string CsrConfig(string env, string serial, string vat, string location, string industry, string commonName,
                                   string branch, string organization) =>
        "[req]\nprompt = no\nutf8 = yes\nstring_mask = utf8only\ndistinguished_name = dn\nreq_extensions = v3_req\n\n" +
        "[dn]\nC = SA\nOU = " + ConfigValue(branch) + "\nO = " + ConfigValue(organization) + "\nCN = " + ConfigValue(commonName) + "\n\n" +
        "[v3_req]\n" + TemplateOid + " = ASN1:UTF8String:" + TemplateName(env) + "\nsubjectAltName = dirName:dir_sect\n\n" +
        "[dir_sect]\nSN = 1-" + SolutionName + "|2-1.0|3-" + ConfigValue(serial) + "\nUID = " + ConfigValue(vat) + "\ntitle = " +
        InvoiceTypes + "\nregisteredAddress = " + ConfigValue(location) + "\nbusinessCategory = " + ConfigValue(industry) + "\n";

    /// <summary>"openssl ecparam -name secp256k1 -genkey": a new key of the device.</summary>
    public static ECDsa NewKey() => ECDsa.Create(ECCurve.CreateFromFriendlyName("secp256k1"));

    /// <summary>The key as OpenSSL writes it ("-----BEGIN EC PRIVATE KEY-----", SEC1), which ZatcaDocument.SignHash and Access read.</summary>
    public static string KeyPem(ECDsa key) => key.ExportECPrivateKeyPem().Replace("\r\n", "\n") + "\n";

    private static X500DistinguishedName Name(IEnumerable<(string Oid, string Value, UniversalTagNumber Type)> parts)
    {
        // the builder encodes the last part first: added the other way round, the name is encoded in the order of the
        // section of the configuration, as OpenSSL writes it
        var b = new X500DistinguishedNameBuilder();
        foreach (var (oid, value, type) in parts.Reverse())
        {
            b.Add(oid, value, type);
        }
        return b.Build();
    }

    /// <summary>"openssl req -new -sha256 -key ... -config (ZatcaCsrConfig)": the certificate request of the device (PEM, lines of
    /// 64 characters ending with a line feed, as Access reads the file).</summary>
    public static string CsrPem(string env, string serial, string vat, string location, string industry, string commonName,
                                string branch, string organization, ECDsa key)
    {
        var subject = Name(
        [
            ("2.5.4.6", "SA", UniversalTagNumber.PrintableString), ("2.5.4.11", ConfigValue(branch), UniversalTagNumber.UTF8String),
            ("2.5.4.10", ConfigValue(organization), UniversalTagNumber.UTF8String),
            ("2.5.4.3", ConfigValue(commonName), UniversalTagNumber.UTF8String),
        ]);
        var device = Name(
        [
            ("2.5.4.4", "1-" + SolutionName + "|2-1.0|3-" + ConfigValue(serial), UniversalTagNumber.UTF8String),
            ("0.9.2342.19200300.100.1.1", ConfigValue(vat), UniversalTagNumber.UTF8String),
            ("2.5.4.12", InvoiceTypes, UniversalTagNumber.UTF8String),
            ("2.5.4.26", ConfigValue(location), UniversalTagNumber.UTF8String),
            ("2.5.4.15", ConfigValue(industry), UniversalTagNumber.UTF8String),
        ]);
        var req = new CertificateRequest(subject, key, HashAlgorithmName.SHA256);
        var template = new AsnWriter(AsnEncodingRules.DER);
        template.WriteCharacterString(UniversalTagNumber.UTF8String, TemplateName(env));
        req.CertificateExtensions.Add(new X509Extension(TemplateOid, template.Encode(), false));
        var san = new AsnWriter(AsnEncodingRules.DER);
        using (san.PushSequence())
        {
            using (san.PushSequence(new Asn1Tag(TagClass.ContextSpecific, 4, true)))      // directoryName [4] Name
            {
                san.WriteEncodedValue(device.RawData);
            }
        }
        req.CertificateExtensions.Add(new X509Extension("2.5.29.17", san.Encode(), false));
        return req.CreateSigningRequestPem().Replace("\r\n", "\n") + "\n";
    }

    /// <summary>ZatcaMakeTestCertificate: a secp256k1 key and a self-signed certificate (C = SA, O = Test, CN = TST-EGS-RetailStore,
    /// a year) to try the signing before ZATCA issues the device's certificate: the key (PEM) and the certificate body (base64).</summary>
    public static (string KeyPem, string Certificate) TestCertificate(DateTime now)
    {
        using var key = NewKey();
        var req = new CertificateRequest(Name(
        [
            ("2.5.4.6", "SA", UniversalTagNumber.PrintableString), ("2.5.4.10", "Test", UniversalTagNumber.UTF8String),
            ("2.5.4.3", "TST-EGS-RetailStore", UniversalTagNumber.UTF8String),
        ]), key, HashAlgorithmName.SHA256);
        using var cert = req.CreateSelfSigned(new DateTimeOffset(now.AddMinutes(-5)), new DateTimeOffset(now.AddDays(365)));
        return (KeyPem(key), Convert.ToBase64String(cert.Export(X509ContentType.Cert)));
    }

    /// <summary>modZatcaApi.TokenCertificate: the certificate in a binarySecurityToken (the base64 of the certificate's base64 text).</summary>
    public static string TokenCertificate(string? token)
    {
        try
        {
            return ZatcaDocument.CertificateBody(Encoding.UTF8.GetString(Convert.FromBase64String(token ?? "")));
        }
        catch (FormatException)
        {
            return "";
        }
    }

    /// <summary>modZatcaApi.MaskSecret: a reply that carries the secret of a certificate, as it is kept in the log.</summary>
    public static string MaskSecret(string reply)
    {
        string? secret = JsonPath.Text(JsonPath.Parse(reply), "secret");
        return string.IsNullOrEmpty(secret) ? reply : reply.Replace(secret, "***");
    }

    /// <summary>modZatcaApi.ZatcaSampleXml: a compliance sample (one line of 100.00 + 15% VAT) and the totals of its QR code.</summary>
    public static (string Xml, (string Timestamp, decimal Total, decimal Vat, string Seller, string SellerVat) Totals) SampleInvoice(
        string typeCode, string subType, int icv, string pih, string uuid, ZatcaParty seller, DateTime now)
    {
        bool standard = subType == "0100000";
        bool note = typeCode != "388";
        string d = now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        string t = now.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
        var doc = new ZatcaInvoice("SME" + icv.ToString("00000", CultureInfo.InvariantCulture), uuid, d, t, typeCode, subType, "SAR",
                                   note ? "SME00001" : "", icv, pih, seller, standard ? SampleBuyer : null, standard ? d : "", "10",
                                   note ? "Compliance check" : "", 15m, [new ZatcaTaxSubtotal(100m, 15m, "S", 15m)], 100m, 100m, 115m,
                                   [new ZatcaLine(1, 1m, "PCE", 100m, 0m, 15m, 115m, "Compliance item", "S", 15m, 100m)]);
        return (ZatcaDocument.InvoiceXml(doc), (d + "T" + t, 115m, 15m, seller.Name, seller.Vat));
    }
}
