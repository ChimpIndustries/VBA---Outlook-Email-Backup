"""The VBA must paste cleanly into a new module in Outlook's VBA editor.

OutlookEmailExtractor-VBA.txt is the whole program: one module, copied and
pasted (Insert > Module, Ctrl+A, Ctrl+V).  It and the test modules must be

* plain ASCII (the VBA editor stores code in the PC's ANSI code page, so any
  other character could be garbled - use ChrW() in code instead),
* Windows CRLF line endings (so it also reads correctly in old Notepad),
* paste-ready: no "Attribute VB_..." lines (those exist only in exported
  .bas files and are a syntax error when pasted), the comment header first,
  exactly one "Option Explicit", no two procedures with the same name, and
  inside the VBA editor's limits (1023 characters a line, 24 line
  continuations a statement), and free of the compile errors Microsoft VBA
  reports but LibreOffice lets through (see vba_static.py: declarations after
  a procedure, duplicate names and labels, ByRef argument type mismatches),
* free of the constructs LibreOffice Basic mishandles, so the tests stay
  meaningful: a one-line "If ... Then ReDim", "If ... Then Resume" or
  "If ... Then Call x, y Else ...", vbObjectError, or a variable called "base",
* free of anything managed Microsoft 365 PCs block in macros (Win32 API
  calls, script hosts, command lines) - only standard Microsoft components,
* small enough for GitHub to show in the browser, with its "Copy raw file"
  button: copying it from the page is the whole installation.

All of this holds for the test version too (OutlookEmailExtractor-TEST-last-
month.txt, the same program for the last 31 days only), which must be up to
date with the program: tests/make_test_version.py makes it.
"""

import collections
import glob
import os
import re
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import vba_static  # noqa: E402
import make_test_version  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.normpath(os.path.join(HERE, "..", "OutlookEmailExtractor-VBA.txt"))
TEST_CODE = make_test_version.TEST_CODE
PROGRAMS = [CODE, TEST_CODE]
FILES = PROGRAMS + sorted(glob.glob(os.path.join(HERE, "*.txt")))

PROC_RE = re.compile(r"(?i)^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?"
                     r"(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)")


def read_text(path):
    with open(path, "rb") as fh:
        return fh.read().decode("ascii")


def code_lines(text):
    """Each line with its comment removed (the code never puts ' in a string)."""
    return [line.split("'")[0] for line in text.split("\r\n")]


class SourceFileTests(unittest.TestCase):
    def test_files_found(self):
        self.assertTrue(os.path.isfile(CODE), CODE)
        names = {os.path.basename(f) for f in FILES}
        self.assertTrue({"ExtractorHelperTests.txt", "PortfolioScenario.txt"} <= names, names)
        root = os.path.join(HERE, "..")
        self.assertEqual(glob.glob(os.path.join(root, "**", "*.bas"), recursive=True), [],
                         "the program is delivered as copy-and-paste text, not .bas files")

    def test_ascii_crlf(self):
        for path in FILES:
            with self.subTest(path=os.path.basename(path)):
                with open(path, "rb") as fh:
                    data = fh.read()
                self.assertTrue(all(b < 128 for b in data), "non-ASCII byte")
                self.assertNotIn(b"\t", data, "tab character")
                bad = re.search(rb"[\x00-\x09\x0b\x0c\x0e-\x1f\x7f]", data)
                self.assertIsNone(bad, "control character at byte %d" % (bad.start() if bad else 0))
                self.assertEqual(data.count(b"\n"), data.count(b"\r\n"), "line ending is not CRLF")
                self.assertNotIn(b"\r\r", data)
                self.assertTrue(data.endswith(b"\r\n"))

    def test_paste_ready(self):
        for path in FILES:
            text = read_text(path)
            lines = text.split("\r\n")
            code = code_lines(text)
            with self.subTest(path=os.path.basename(path)):
                self.assertTrue(lines[0].startswith("'"), "must start with the comment header")
                self.assertFalse(any(re.match(r"(?i)^\s*Attribute\s+VB_", l) for l in lines),
                                 "Attribute lines are a syntax error when pasted")
                for n, line in enumerate(lines, 1):
                    self.assertLessEqual(len(line), 1023, f"line {n} is too long for the VBA editor")
                run = 0
                for n, line in enumerate(code, 1):
                    run = run + 1 if line.rstrip().endswith(" _") else 0
                    self.assertLessEqual(run, 24, f"line {n}: too many line continuations")

        for path in PROGRAMS:
            code = code_lines(read_text(path))
            options = [l for l in code if re.match(r"(?i)^\s*Option\s+Explicit\b", l)]
            self.assertEqual(len(options), 1, "exactly one Option Explicit")
            self.assertTrue(all(re.match(r"(?i)^\s*Option\s+Explicit\s*$", l) for l in options))

    def test_one_module_without_duplicate_names(self):
        # The paste file is the whole program; the helper tests are appended to it
        # when they run, so neither may repeat a procedure name.
        procs = collections.Counter()
        kinds = collections.defaultdict(set)
        for path in (CODE, os.path.join(HERE, "ExtractorHelperTests.txt")):
            for line in code_lines(read_text(path)):
                m = PROC_RE.match(line)
                if m:
                    kind = re.sub(r"\s+", " ", m.group(1)).title()
                    name = m.group(2).lower()
                    procs[(kind, name)] += 1
                    kinds[name].add(kind)
        self.assertEqual([k for k, n in procs.items() if n > 1], [])
        # The same name may only be shared by a Property Get / Let / Set trio.
        for name, k in kinds.items():
            if len(k) > 1:
                self.assertTrue(all(x.startswith("Property") for x in k), name)

        # Every block ends where it should: as many End Subs as Subs, and so on.
        text = "\n".join(code_lines(read_text(CODE)))
        for word in ("Sub", "Function", "Property", "Type", "Enum"):
            begins = len(re.findall(rf"(?im)^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?{word}\s+\w", text))
            ends = len(re.findall(rf"(?im)^\s*End\s+{word}\b", text))
            self.assertEqual(begins, ends, word)

    def test_no_errors_only_microsoft_vba_reports(self):
        # LibreOffice compiles code that Microsoft VBA rejects (declarations after
        # a procedure, duplicate names or labels), so check for those directly.
        self.assertEqual(vba_static.problems(read_text(CODE)), [])
        self.assertEqual(vba_static.problems(read_text(TEST_CODE)), [])
        self.assertEqual(vba_static.problems(read_text(os.path.join(HERE, "PortfolioScenario.txt"))), [])
        # The helper tests are appended to the code only in LibreOffice, so for
        # them only the names matter.
        combined = read_text(CODE) + read_text(os.path.join(HERE, "ExtractorHelperTests.txt"))
        self.assertEqual([p for p in vba_static.problems(combined) if "after the first procedure" not in p], [])
        # ...and the checker does find them.
        broken = ("Private Const A As Long = 1\r\nPrivate mX As Long, A As String\r\n"
                  "Private Function Foo(ByVal x As Long) As Long\r\n    Dim y As Long, x As Long\r\n"
                  "    Dim foo As Long\r\nFailed:\r\nFailed:\r\nEnd Function\r\n"
                  "Private Sub mX()\r\nEnd Sub\r\nPrivate Const Late As Long = 2\r\n")
        self.assertEqual(len(vba_static.problems(broken)), 6, vba_static.problems(broken))

    def test_no_byref_argument_type_mismatch(self):
        for path in (CODE, TEST_CODE, os.path.join(HERE, "PortfolioScenario.txt")):
            with self.subTest(path=os.path.basename(path)):
                self.assertEqual(vba_static.byref_mismatches(read_text(path)), [])
        broken = ("Private Sub Foo(ByRef a As Long, b As String, ByVal c As Long)\r\nEnd Sub\r\n"
                  "Private Sub Bar()\r\n    Dim x As Integer, y As String, z, w As Long\r\n"
                  "    Foo x, y, z\r\n    Foo w, z, 1\r\n    Call Foo(w, y, x)\r\nEnd Sub\r\n")
        self.assertEqual(len(vba_static.byref_mismatches(broken)), 2, vba_static.byref_mismatches(broken))

    def test_no_other_differences(self):
        for path in (CODE, TEST_CODE):
            with self.subTest(path=os.path.basename(path)):
                self.assertEqual(vba_static.other_differences(read_text(path)), [])
        broken = ("Private mAll As Collection, mCount As Long\r\nPrivate Type Rec\r\n    A As Long\r\nEnd Type\r\n"
                  "Private Sub Foo(ByVal r As Rec, ByRef q As Rec)\r\n    Dim s As String, v As Variant\r\n"
                  "    For Each s In mAll\r\n    Next\r\n    For Each v In mAll\r\n        If Len(v) > Len(s) Then s = v\r\n"
                  "    Next\r\n    s = Space$(8 - Len(mCount))\r\nEnd Sub\r\n")
        self.assertEqual(len(vba_static.other_differences(broken)), 3, vba_static.other_differences(broken))

    def test_no_integer_overflow(self):
        # Found on a real PC: "20 * 3600" stopped the run with "Overflow".
        for path in (CODE, TEST_CODE):
            with self.subTest(path=os.path.basename(path)):
                self.assertEqual(vba_static.integer_overflows(read_text(path)), [])
        code = "x = 20 * 3600\r\ny = 20 * 3600#\r\nz = 20 * 360 + 32000 + 1000\r\nw = 20 * 86400\r\n"
        self.assertEqual(len(vba_static.integer_overflows(code)), 2, vba_static.integer_overflows(code))
        # Typed names count too: (code, does it overflow?)
        samples = [("x = n * 2", True), ("x = n * 2&", False), ("x = b(0) * 256 + b(1)", True),
                   ("x = b(0) * 256& + b(1)", False), ("x = b(0) - b(1)", True), ("x = b(0) - 1", False),
                   ("x = Hour(Now) * 3600 + Minute(Now) * 60", True), ("x = Hour(Now) * 3600#", False),
                   ("x = Minute(Now) * 60 + Second(Now)", False), ("x = x * 3600 + b(1)", False),
                   ("x = r.Small + 1", True), ("x = r.Big + 1", False), ("x = UNTYPED * 10", True),
                   ("x = TYPED * 10", False), ("x = mCount + 1", True), ("x = Twice(1, b, r) + 1", False),
                   ("x = Tag() + 1", True), ("If x < 3600 * 10 Then x = 1", True), ("x = (n Mod 100) * 300", False),
                   ("x = (n Mod 100) * 400", True), ("x = Len(s) * 3600 * 20", False), ("Foo x, -n - 2", True),
                   ("ReDim b(0 To x * 4 + 3)", False), ("ReDim b(0 To 200 * 200)", True), ("x = &HFF * 129", True)]
        for line, overflows in samples:
            code = ("Private Const TYPED As Long = 30000\r\nPrivate Const UNTYPED = 30000\r\n"
                    "Private mCount As Integer\r\nPrivate Type Rec\r\n    Small As Integer\r\n    Big As Long\r\n"
                    "End Type\r\nPrivate Function Tag() As Integer\r\nEnd Function\r\n"
                    "Private Function Twice(ByVal n As Integer, b() As Byte, r As Rec) As Long\r\n"
                    f"    Dim x As Long, s As String\r\n    {line}\r\nEnd Function\r\n")
            with self.subTest(line=line):
                self.assertEqual(len(vba_static.integer_overflows(code)), int(overflows), vba_static.integer_overflows(code))

    def test_macros_listed_in_alt_f8(self):
        # The macros a user can run are the Public Subs without arguments: just
        # the one that does everything, and the optional setup check.
        for path, expected in ((CODE, {"CheckSetup", "ExportEmailsToBackup"}),
                               (TEST_CODE, {"TestCheckSetup", "TestExportLastMonth"})):
            text = "\n".join(code_lines(read_text(path)))
            macros = set(re.findall(r"(?im)^\s*(?:Public\s+)?Sub\s+(\w+)\s*\(\s*\)", text))
            macros -= set(re.findall(r"(?im)^\s*Private\s+Sub\s+(\w+)", text))
            self.assertEqual(macros, expected)

    def test_no_constructs_libreoffice_mishandles(self):
        for path in FILES:
            with self.subTest(path=os.path.basename(path)):
                for n, line in enumerate(code_lines(read_text(path)), 1):
                    self.assertNotRegex(line, r"(?i)\bThen\s+ReDim\b", f"line {n}")
                    self.assertNotRegex(line, r"(?i)\bThen\s+Resume\b", f"line {n}")
                    # "If x Then Foo a, b Else ..." (a call before Else) does not compile there
                    self.assertNotRegex(line, r"(?i)\bThen\s+(?![\w.$()]+\s*=)[\w.]+\s+\S.*\bElse\b", f"line {n}")
                    self.assertNotRegex(line, r"(?i)\bvbObjectError\b", f"line {n}")
                    self.assertNotRegex(line, r"(?i)(Dim|,)\s*base\s+As\b", f"line {n}")

    def test_safe_for_managed_microsoft_environments(self):
        # Microsoft Defender's attack-surface-reduction rules (on in the Microsoft
        # security baselines) block Win32 API calls from Office macros, and many
        # companies turn off scripting hosts and child processes.  So: no Declare,
        # no Shell / WScript / PowerShell / mshta, no VBScript.RegExp - only the
        # Microsoft components below.
        allowed = {"Scripting.FileSystemObject", "Scripting.Dictionary", "ADODB.Stream",
                   "Shell.Application", "Word.Application", "Excel.Application",
                   "PowerPoint.Application"}
        code = "\n".join(code_lines(read_text(CODE)) + code_lines(read_text(TEST_CODE)))
        self.assertNotRegex(code, r"(?i)\bDeclare\b")
        self.assertNotRegex(code, r"(?im)^\s*#If\b")
        self.assertNotRegex(code, r"(?i)\b(WScript|VBScript|PowerShell|mshta|cmd\.exe|Wscript\.Shell)\b")
        self.assertNotRegex(code, r"(?im)^\s*(Call\s+)?Shell\b")
        for progid in re.findall(r'(?i)(?:CreateObject|GetObject|NewObject)\(\s*(?:,\s*)?"([^"\n]+)"', code):
            self.assertIn(progid, allowed)
        for progid in re.findall(r'"([A-Za-z]+\.[A-Za-z]+)"', code):
            if progid.split(".")[0] in ("Scripting", "ADODB", "Shell", "Word", "Excel",
                                        "PowerPoint", "AcroExch", "WScript", "VBScript"):
                self.assertIn(progid, allowed)

    def test_fits_on_a_github_page(self):
        # GitHub shows a text file of up to 512 KB in the browser, with its "Copy
        # raw file" button; bigger ones only as a download, which many offices block.
        for path in PROGRAMS:
            self.assertLess(os.path.getsize(path), 480 * 1024)

    def test_test_version_is_up_to_date(self):
        # The test version is the program with only its banner, the number of days,
        # its name and its macro names changed - made by tests/make_test_version.py.
        self.assertEqual(read_text(TEST_CODE), make_test_version.make(read_text(CODE)),
                         "run: python3 tests/make_test_version.py")

    def test_read_only_markers(self):
        for line in read_text(CODE).split("\r\n") + read_text(TEST_CODE).split("\r\n"):
            code = line.split("'")[0]
            # Every call that has Outlook write a copy of an item (it) or an
            # attachment (att) to disk is marked.
            if re.search(r"\b(it|att)\.(SaveAs|SaveAsFile)\b", code):
                self.assertIn("READ-ONLY", line, line)
            # No call may change, move, send or save an item.
            self.assertNotRegex(code, r"(?i)\.(Delete|Move|Copy|Display|Send|UnRead\s*=|Save)\b(?!As)", line)
            # Nothing is ever written to an Outlook object's properties.
            self.assertNotRegex(code, r"(?i)\b(it|att|fld|sh|sel|startFolder|child)\.\w+\s*=[^=]", line)


if __name__ == "__main__":
    unittest.main(verbosity=2)
