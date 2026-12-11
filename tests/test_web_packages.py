"""The NuGet packages of the web solution (docs/dev/05-Progress.md, 2026-12-11):
two packages that come in indirectly got high severity advisories (NU1903), and every project treats warnings as
errors, so `dotnet build` stopped:
  * Microsoft.Extensions.Validation 10.0.13 (GHSA-rqwp-67g9-2w53), through Microsoft.AspNetCore.Components.Web;
  * Microsoft.Bcl.Cryptography 10.0.2 (GHSA-jhxf-6qff-p2jg), through JwtBearer -> Microsoft.IdentityModel.Tokens.
The fix moves the ASP.NET Core packages to 10.0.16 (the first release the audit accepts) and pins
Microsoft.Bcl.Cryptography in RetailStore.Web; the audit itself stays on.
"""
import glob
import os
import re
import unittest

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "web")
PATCHED = (10, 0, 16)
WATCHED = ("Microsoft.AspNetCore.Components.Web", "Microsoft.AspNetCore.Components.Authorization",
           "Microsoft.AspNetCore.Authentication.JwtBearer", "Microsoft.AspNetCore.OpenApi", "Microsoft.AspNetCore.Mvc.Testing",
           "Microsoft.Extensions.Hosting", "Microsoft.Extensions.Hosting.WindowsServices", "Microsoft.Bcl.Cryptography",
           "Microsoft.Extensions.Validation")


def projects():
    return sorted(glob.glob(os.path.join(ROOT, "src", "*", "*.csproj")) + glob.glob(os.path.join(ROOT, "tests", "*", "*.csproj")))


def read(path):
    with open(path, encoding="utf-8") as fh:
        return fh.read()


class PackageTests(unittest.TestCase):

    def test_the_audit_is_never_turned_off(self):
        files = projects() + glob.glob(os.path.join(ROOT, "*.props")) + glob.glob(os.path.join(ROOT, "*.targets"))
        for f in files:
            text = read(f)
            with self.subTest(os.path.basename(f)):
                self.assertNotIn("<NuGetAudit>false", text)
                self.assertNotRegex(text, r"<(NoWarn|WarningsNotAsErrors)>[^<]*NU19")

    def test_no_package_below_the_patched_release(self):
        for f in projects():
            for name, version in re.findall(r'<PackageReference Include="([^"]+)" Version="([0-9.]+)"', read(f)):
                if name in WATCHED:
                    with self.subTest(f"{os.path.basename(f)} {name}"):
                        self.assertGreaterEqual(tuple(int(x) for x in version.split(".")), PATCHED)

    def test_the_crypto_package_is_pinned_where_the_token_library_brings_it(self):
        web = read(os.path.join(ROOT, "src", "RetailStore.Web", "RetailStore.Web.csproj"))
        self.assertIn('<PackageReference Include="Microsoft.Bcl.Cryptography"', web)


if __name__ == "__main__":
    unittest.main()
