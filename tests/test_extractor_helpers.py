"""Runs the Outlook-independent parts of OutlookEmailExtractor-VBA.txt for real.

The test code in ExtractorHelperTests.txt is appended to the paste file
(so it can call its Private functions) and the whole module is run
in LibreOffice Basic.  Loading it also proves the full module compiles.

    python3 -m unittest discover -s tests -v      (from OutlookEmailExtractor/)
"""

import os
import random
import re
import unittest
import zlib

from lo_basic import LibreOfficeBasic, read_module

HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.join(HERE, "..", "OutlookEmailExtractor-VBA.txt")


def modules():
    """The program with the checks of ExtractorHelperTests.txt, some at a time: a module in
    LibreOffice Basic holds at most 63 K characters of names and texts, and the program needs most of that."""
    extractor = read_module(CODE)
    head, *checks = re.split(r"(?m)^(?=Private Sub T_\w+\(\))", read_module(os.path.join(HERE, "ExtractorHelperTests.txt")))
    groups = [[]]
    for check in checks:
        if sum(map(len, groups[-1])) + len(check) > 12000 and groups[-1]:
            groups.append([])
        groups[-1].append(check)
    for group in groups:
        calls = "\r\n    ".join(re.match(r"Private Sub (T_\w+)", check).group(1) for check in group)
        assert head.count("'CALLS") == 1
        yield extractor + "\r\n" + head.replace("'CALLS", calls) + "".join(group)


class ExtractorHelperTests(unittest.TestCase):
    def test_helpers(self):
        samples = ["", "a", "123456789", "00000000A1B2C3D4E5F60708090A0B0C",
                   "Caf\u00e9 \u4e2d\U0001F600", "x" * 500]
        checked = 0
        with LibreOfficeBasic() as lo:
            for module in modules():
                lo.add_module("EmailExtractor", module)
                result = lo.call("EmailExtractor", "T_RunAll")
                self.assertTrue(result, "the module did not compile or the tests crashed")
                self.assertTrue(result.startswith("OK "), "\n" + result)
                checked += int(result.split()[1])
            crcs = [lo.call("EmailExtractor", "T_Crc", s) for s in samples]
        self.assertGreater(checked, 300)
        # CRC-32 of the UTF-16LE bytes, exactly as zlib computes it
        for s, crc in zip(samples, crcs):
            self.assertEqual(crc, "%08X" % zlib.crc32(s.encode("utf-16-le")), repr(s))

    def test_no_text_of_an_email_gets_lost(self):
        """Random, often broken HTML: every word of the text is still there, in the
        same order - in the simple version (which has no tags but <br>), and after
        the clean-up of the full version."""
        rnd = random.Random(20261231)
        tags = ["p", "div", "table", "tr", "td", "b", "span style='color:red'", "a href=\"https://x.example/a>b\"", "li",
                "h1", "center", "o:p", "font face=Arial", "form action=x", "textarea", "button", "head", "body"]

        def page(depth=0):
            """(html, the words in it that are text)"""
            out, words = [], []
            for _ in range(rnd.randint(1, 5)):
                kind = rnd.random()
                word = "w%dz" % rnd.randrange(10 ** 9)
                if kind < 0.4 or depth > 5:
                    out.append(rnd.choice(["%s", " %s ", "\r\n%s\t", "&nbsp;%s&#8217;", "%s 3 < 4 ", "\u00e9%s\u4e2d"]) % word)
                    words.append(word)
                elif kind < 0.5:                                      # never text
                    out.append(rnd.choice(["<!-- %s -->", "<style>%s{a}</style>", "<script>%s</script>", "<title>%s</title>",
                                           "<select><option>%s</select>", "<!--[if mso]><p>%s</p><![endif]-->"]) % word)
                elif kind < 0.6:
                    out.append(rnd.choice(["<br>", "<hr/>", "<img src='cid:x%s'>", "<input value='%s'>",
                                           "<img src=\"http://x.example/%s.gif\">", "<![if !vml]>", "<![endif]>"])
                               .replace("%s", word))
                else:
                    tag = rnd.choice(tags)
                    inner, w = page(depth + 1)
                    out.append("<%s>%s%s" % (tag, inner, "" if rnd.random() < 0.3 else "</%s>" % tag.split()[0]))
                    words += w
            return "".join(out), words

        pages = [page() for _ in range(250)]
        pages.append(("<style>w1z<p>w2z", ["w1z", "w2z"]))            # never closed: shown rather than lost
        pages.append(("<!-- w3z <p>w4z", ["w3z", "w4z"]))
        with LibreOfficeBasic() as lo:
            lo.add_module("EmailExtractor", next(modules()))
            for html, words in pages:
                simple = lo.call("EmailExtractor", "T_Simple", html)
                self.assertEqual(re.findall(r"w\d+z", simple), words, html)
                self.assertEqual(re.sub(r"<br>", "", simple).count("<"), 0, simple)
                self.assertEqual(simple.count("3 &lt; 4"), html.count("3 < 4") - sum(
                    x.count("3 < 4") for x in re.findall(r"<!--.*?-->", html, re.S)), html)
                clean = lo.call("EmailExtractor", "T_Clean", html)
                left = re.findall(r"w\d+z", clean)
                for w in words:
                    self.assertIn(w, left, html)
                for gone in ("<form", "<input", "<select", "<button", "<textarea", "<script", "cid:x", "http://x.example"):
                    self.assertNotIn(gone, clean, html)


if __name__ == "__main__":
    unittest.main(verbosity=2)
