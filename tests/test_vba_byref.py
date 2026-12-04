"""A variable written ByRef by two calls of one VBA statement must not be read in that statement.

TestEInvoice ("reading the reply of the platform") and TestZatcaApi ("clearance and reporting accepted") failed on the
owner's PC: `Record F(x, msg) = "A" And msg = "a" And F(y, msg) = "B"` - Access ran both calls before reading msg,
so msg held what the second call wrote. Each call goes in its own statement, its result in a variable.
"""
import glob
import os
import re
import unittest

from helpers import ROOT

SIGNATURE = re.compile(r"^\s*(?:Public |Private |Friend )?(?:Function|Sub) (\w+)\((.*?)\)(?:\s+As\s+[\w.]+)?\s*$")


def joined(text):
    """The module with its line continuations joined."""
    return re.sub(r" _\r?\n\s*", " ", text)


def byref_positions(texts):
    out = {}
    for text in texts:
        for line in joined(text).split("\n"):
            m = SIGNATURE.match(line)
            if not m or not m.group(2).strip():
                continue
            params = [p.strip() for p in m.group(2).split(",")]
            pos = [i for i, p in enumerate(params)
                   if not p.startswith(("ByVal", "ParamArray")) and not re.match(r"Optional\s+ByVal", p)]
            if pos:
                out[m.group(1)] = pos
    return out


def call_args(code, start):
    """The arguments of the call whose "(" is at start, and the index of its ")"."""
    depth, cur, out = 0, "", []
    for i in range(start, len(code)):
        c = code[i]
        if c == "(":
            depth += 1
            if depth == 1:
                continue
        elif c == ")":
            depth -= 1
            if depth == 0:
                out.append(cur.strip())
                return out, i
        elif c == "," and depth == 1:
            out.append(cur.strip())
            cur = ""
            continue
        cur += c
    return out, len(code)


def problems(texts):
    refs = byref_positions(texts.values())
    found = []
    for name, text in texts.items():
        for line in joined(text).split("\n"):
            s = line.strip()
            if s.startswith("'") or SIGNATURE.match(line) or re.match(r"(Dim|ReDim|Const)\b", s):
                continue
            code = re.sub(r'"(?:[^"]|"")*"', '""', s)
            written, spans = {}, []
            for m in re.finditer(r"\b(\w+)\(", code):
                if m.group(1) not in refs:
                    continue
                args, end = call_args(code, m.end() - 1)
                for k in refs[m.group(1)]:
                    if k < len(args) and re.fullmatch(r"\w+", args[k] or ""):
                        written[args[k]] = written.get(args[k], 0) + 1
                spans.append((m.start(), end))
            for var, calls in written.items():
                if calls < 2:
                    continue
                rest = code
                for a, b in sorted(spans, reverse=True):
                    rest = rest[:a] + " " + rest[b + 1:]
                if re.search(r"\b%s\b" % re.escape(var), rest):
                    found.append("%s: %s (%s)" % (name, s[:120], var))
    return found


class ByRefTests(unittest.TestCase):

    def modules(self):
        out = {}
        for path in sorted(glob.glob(os.path.join(ROOT, "src", "vba", "*.bas"))):
            with open(path, encoding="utf-8") as fh:
                out[os.path.basename(path)] = fh.read()
        return out

    def test_detects_the_pattern(self):
        texts = {"m": 'Public Function F(ByVal a As String, ByRef m As String) As String\nEnd Function\n'
                      'Sub T()\n    Record F("a", msg) = "A" And msg = "a" And _\n        F("b", msg) = "B", "x"\nEnd Sub\n'}
        self.assertEqual(len(problems(texts)), 1)
        texts["m"] = texts["m"].replace('F("b", msg) = "B"', 'True')
        self.assertEqual(problems(texts), [], "one call that writes msg, read after it: left to right")

    def test_the_byref_list(self):
        refs = byref_positions(self.modules().values())
        self.assertTrue({3, 4} <= set(refs["ZatcaReplyResult"]))
        self.assertIn(1, refs["SplitResult"])

    def test_no_variable_written_by_two_calls_and_read_in_one_statement(self):
        self.assertEqual(problems(self.modules()), [])


if __name__ == "__main__":
    unittest.main()
