"""Plan 8, step 8A-0 (docs/90): the design system and its preview page.
  * docs/90 holds every section the plan asks for (colours, fonts, spacing, radius, elevation, icons, states,
    messages, page types, UX checklist);
  * the six ready colours of docs/90 are the ones of the preview, and each passes 4.5:1 for its text in both modes;
  * the preview loads nothing from the network (docs/89 principle 5) and its fonts are bundled with their OFL licences;
  * every Arabic text of the preview has its English."""
import os
import re
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
DOC = os.path.join(ROOT, "docs", "90-Design-System.md")
PREVIEW = os.path.join(ROOT, "docs", "design", "preview", "index.html")
FONTS = os.path.join(ROOT, "docs", "design", "preview", "fonts")


def read(path):
    with open(path, encoding="utf-8") as f:
        return f.read()


def luminance(hex_colour):
    h = hex_colour.lstrip("#")
    channels = [int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    lin = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in channels]
    return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]


def contrast(a, b):
    la, lb = sorted([luminance(a), luminance(b)], reverse=True)
    return (la + 0.05) / (lb + 0.05)


class DesignDocTests(unittest.TestCase):
    def test_sections(self):
        doc = read(DOC)
        for heading in ("الألوان", "الخطوط", "المسافات", "الحواف", "الظلال", "الأيقونات", "الحالات", "الرسائل",
                        "أنماط الصفحات", "قائمة فحص"):
            self.assertIn(heading, doc, heading)

    def test_six_colours_match_the_preview(self):
        doc, page = read(DOC), read(PREVIEW)
        rows = re.findall(r"^\| `(\w+)` \| [^|]+ \| `(#[0-9A-F]{6})` \| `(#[0-9A-F]{6})` \|", doc, re.M)
        self.assertEqual(len(rows), 6, rows)
        for key, light, dark in rows:
            self.assertIn(f'[data-color="{key}"]', page)
            self.assertRegex(page, rf'\[data-color="{key}"\]\s*\{{ --primary: {light}; --primary-d: {dark}; \}}')
            self.assertGreaterEqual(contrast(light, "#FFFFFF"), 4.5, key)   # white text on the light primary
            self.assertGreaterEqual(contrast(light, "#F5F7FA"), 4.5, key)   # primary text on the light page
            self.assertGreaterEqual(contrast(dark, "#171D26"), 4.5, key)    # primary text on the dark surface
            self.assertGreaterEqual(contrast(dark, "#0B1220"), 4.5, key)    # dark text on the dark primary

    def test_status_and_text_contrast(self):
        for fg, bg in (("#111827", "#FFFFFF"), ("#4B5563", "#F5F7FA"), ("#E5E9F0", "#171D26"), ("#9AA6B8", "#1E2530"),
                       ("#15803D", "#FFFFFF"), ("#B45309", "#FFFFFF"), ("#B42318", "#FFFFFF"), ("#0369A1", "#FFFFFF"),
                       ("#4ADE80", "#171D26"), ("#FBBF24", "#171D26"), ("#F97066", "#171D26"), ("#38BDF8", "#171D26")):
            self.assertGreaterEqual(contrast(fg, bg), 4.5, (fg, bg))


class PreviewTests(unittest.TestCase):
    def test_nothing_from_the_network(self):
        page = read(PREVIEW)
        self.assertNotRegex(page, r"(?i)https?://|@import|(src|href)=\"//")

    def test_fonts_are_bundled_with_their_licences(self):
        page = read(PREVIEW)
        for url in re.findall(r'url\("(fonts/[^"]+)"\)', page):
            self.assertTrue(os.path.exists(os.path.join(ROOT, "docs", "design", "preview", url)), url)
        for family in ("IBM Plex Sans Arabic", "Cairo"):
            self.assertIn(f'font-family: "{family}"', page)
        for licence in ("OFL-IBM-Plex-Sans-Arabic.txt", "OFL-Cairo.txt"):
            self.assertIn("SIL Open Font License", read(os.path.join(FONTS, licence)))

    def test_every_arabic_text_has_its_english(self):
        page = read(PREVIEW)
        en_block = page[page.index("const EN = {"):page.index("};", page.index("const EN = {"))]
        keys = set(re.findall(r'"([^"]+)":"', en_block))
        used = set(re.findall(r'T\("([^"]+)"\)', page))
        for arr in re.findall(r'\[\s*"([^"]*[\u0600-\u06FF][^"]*)"', page):
            used.add(arr)
        missing = sorted(t for t in used if re.search(r"[\u0600-\u06FF]", t) and t not in keys)
        self.assertEqual(missing, [])


if __name__ == "__main__":
    unittest.main()
