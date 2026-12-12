"""Plan 8 (docs/89, principle 7; added in batch 8A, docs/90): every Access screen of SCREEN_LIST has a page on the web
or waits in a batch of appendix A of docs/89, so no screen is forgotten while the batches move them. A row of the
appendix marked done (its batch cell holds ✅) must be on the web. Batch 8M (docs/111) ended the plan with no row left
waiting: every screen of SCREEN_LIST has its page, every row of the appendix is done, and every Access form (sub-forms,
dialogs and tabs too) has its place on the web in docs/dev/Screens-Index.md."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(ROOT, "tools"))

import forms as F  # noqa: E402
import gen_web  # noqa: E402
from schema import SCREEN_LIST  # noqa: E402

PLAN = os.path.join(ROOT, "docs", "89-Plan-Web-All-Screens.md")
WORK_PAGES = os.path.join(ROOT, "web", "src", "RetailStore.UI", "Services", "WorkPages.cs")


def web_forms():
    """The Access forms with a page on the web: the data screens (WEB_SCREENS) and the work pages (WorkPages)."""
    with open(WORK_PAGES, encoding="utf-8") as fh:
        text = fh.read()
    return {f for _r, f in gen_web.WEB_SCREENS} | set(re.findall(r'new\("[\w/-]+", "(frm\w+)"', text))


def appendix_rows():
    """(screens of the row, batch cell) for every row of appendix A of docs/89."""
    with open(PLAN, encoding="utf-8") as fh:
        text = fh.read()
    part = text.split("## الملحق أ")[1].split("## سجل التنفيذ")[0]
    rows = []
    for line in part.splitlines():
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if len(cells) < 4 or not cells[0].startswith("`frm"):
            continue
        rows.append((re.findall(r"`(frm\w+)`", cells[0]), cells[2]))
    return rows


class CoverageTests(unittest.TestCase):
    def test_every_access_screen_is_on_the_web_or_in_a_batch(self):
        on_web = web_forms()
        waiting = {s for screens, _b in appendix_rows() for s in screens}
        missing = [name for name, *_ in SCREEN_LIST if name not in on_web and name not in waiting]
        self.assertEqual([], missing, "add the screen to a batch of docs/89 (appendix A) or give it a web page")

    def test_the_plan_ended_with_every_screen_on_the_web(self):
        """Batch 8M: no screen of SCREEN_LIST waits in a batch, and no row of appendix A is left without ✅."""
        on_web = web_forms()
        self.assertEqual([], [name for name, *_ in SCREEN_LIST if name not in on_web])
        self.assertEqual([], [screens for screens, batch in appendix_rows() if "✅" not in batch])

    def test_every_access_form_has_its_place_on_the_web(self):
        """docs/dev/Screens-Index.md, column «على الويب»: a page, or the page a sub-form, dialog or tab is part of; every
        route named there is a page of the web."""
        models = F.all_forms()
        place = gen_web.web_place_of_forms(models)
        self.assertEqual([], [m.name for m in models if not place[m.name]])
        pages = set()
        for folder in ("RetailStore.UI", "RetailStore.Web"):
            for base, _dirs, files in os.walk(os.path.join(ROOT, "web", "src", folder)):
                for name in files:
                    if name.endswith(".razor"):
                        with open(os.path.join(base, name), encoding="utf-8") as fh:
                            pages.update(re.findall(r'@page "([^"{]+?)/?"', fh.read()))
        pages.add("/")
        named = {r for text in place.values() for r in re.findall(r"`(/[\w/-]*)`", text)}
        self.assertEqual(set(), named - pages, "a route of Screens-Index that is no page of the web")
        with open(os.path.join(ROOT, "docs", "dev", "Screens-Index.md"), encoding="utf-8") as fh:
            self.assertIn("| على الويب |", fh.read())

    def test_a_row_marked_done_is_on_the_web(self):
        on_web = web_forms()
        place = gen_web.web_place_of_forms(F.all_forms())
        for screens, batch in appendix_rows():
            if "✅" in batch:
                # the first screen of the row is the page; the others are its lines or tabs. A row of tabs only (the opening
                # balances, the lines of the opening accounts) is part of the page of its parent (gen_web.web_place_of_forms).
                if screens[0] not in on_web:
                    self.assertTrue(place[screens[0]].startswith("ضمن"), f"{screens[0]} is marked done ({batch}) but has no web page")

    def test_every_web_form_is_an_access_screen(self):
        names = {name for name, *_ in SCREEN_LIST}
        # frmActivation (docs/109) is no screen of the permissions list: Access opens it for everyone (permission "")
        # frmMyAttendance (docs/124) and frmApprovals (docs/125) open for every user from the dashboard header, like frmActivation
        self.assertEqual(set(), web_forms() - names - {"frmPurchaseView", "frmActivation", "frmMyAttendance", "frmApprovals"} - {d.name for d in F.DATA_SCREENS})

    def test_batch_8a_is_on_the_web(self):
        on_web = web_forms()
        for name in ("frmAccounting", "frmCategories", "frmUnits", "frmExpenseTypes", "frmCostCenters", "frmBanks",
                     "frmStockParties", "frmCurrencies", "frmCurrencyRates"):
            self.assertIn(name, on_web)


if __name__ == "__main__":
    unittest.main()
