"""Checks the PDF Portfolios written by the portfolio writer (Block 8b) of
OutlookEmailExtractor-VBA.txt.

The VBA code runs for real (in LibreOffice Basic); the PDF it writes is then
opened with qpdf (via pikepdf), pypdf, PyMuPDF and poppler, which must all
agree that it is a valid portfolio with the right files and columns.

    pip install pikepdf pypdf pymupdf
    python3 -m unittest discover -s tests -v      (from OutlookEmailExtractor/)
"""

import datetime as dt
import os
import re
import shutil
import subprocess
import tempfile
import unittest

import pymupdf as fitz
import pikepdf
import pypdf

from lo_basic import LibreOfficeBasic, read_module

HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.join(HERE, "..", "OutlookEmailExtractor-VBA.txt")
UNICODE_SAMPLE = "é中\U0001F600"
INPUT_NAMES = ["email.pdf", "big.bin", "empty.txt", "note.msg"]
INPUT_EXTS = ["pdf", "bin", "txt", "msg"]


def make_inputs(folder):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Hello from an email body. Budget meeting on Friday.")
    doc.save(os.path.join(folder, "email.pdf"))
    with open(os.path.join(folder, "big.bin"), "wb") as fh:
        fh.write(os.urandom(2_500_000))          # more than two 1 MB chunks
    open(os.path.join(folder, "empty.txt"), "wb").close()
    with open(os.path.join(folder, "note.msg"), "wb") as fh:
        fh.write(b"\xd0\xcf\x11\xe0 not really a msg file \x00\xff" * 50)
    contents = {}
    for name in INPUT_NAMES:
        with open(os.path.join(folder, name), "rb") as fh:
            contents[name] = fh.read()
    return contents


def entry_number(name):
    """The scenario names its files "Email <n> ..."."""
    return int(name.split()[1])


def raw_name_tree_keys(node, limits=None):
    """The keys of a name tree as raw bytes, in file order; checks each leaf's /Limits."""
    if "/Names" in node:
        arr = node.Names
        keys = [bytes(arr[i]) for i in range(0, len(arr), 2)]
        if "/Limits" in node:
            assert [bytes(x) for x in node.Limits] == [keys[0], keys[-1]], "wrong /Limits"
        return keys
    out = []
    for kid in node.Kids:
        out += raw_name_tree_keys(kid)
    return out


UNI_FOLDER = "Kunden \u00dcbersicht \u4e2d"
EXPECTED_FOLDERS = {1: ("me@example.com", 0), 2: ("Inbox", 1), 3: ("Client A", 2), 4: ("Sent Items", 1),
                    5: ("Q1_Q2_ plans", 1), 6: (UNI_FOLDER, 1)}
EXPECTED_FOLDER_KEYS = {"<2>Report.pdf": "A", "<2>Report (2).pdf": "B", "<3>Report.pdf": "C",
                        "<3>report (2).PDF": "D", "<4>Budget \u00e9\u4e2d.xlsx": "E", "Top level.txt": "F",
                        "<5>note.msg": "G", "<6>Notiz.txt": "H"}


def expected_entry(i):
    k = (i - 1) % 4
    return {
        "display": f"Email {i} {UNICODE_SAMPLE}.{INPUT_EXTS[k]}",
        "source": INPUT_NAMES[k],
        "subject": f"Subject {i} {UNICODE_SAMPLE}",
        "from": f"Sender {i}",
        "date": dt.datetime(2019, 1, 1, 9, 30, 15) + dt.timedelta(days=i),
        "seq": i % 3,
    }


class PortfolioTests(unittest.TestCase):
    ENTRY_COUNT = 260            # > 2 x 128, so the name tree needs three leaves

    @classmethod
    def setUpClass(cls):
        cls.work = tempfile.mkdtemp(prefix="portfolio_test_")
        cls.inputs = make_inputs(cls.work)
        cls.out = os.path.join(cls.work, "portfolio.pdf")
        cls.small = os.path.join(cls.work, "small.pdf")
        cls.folders = os.path.join(cls.work, "folders.pdf")
        with LibreOfficeBasic() as lo:
            lo.add_module("EmailExtractor", read_module(CODE))         # the whole paste file
            lo.add_module("PortfolioScenario", read_module(os.path.join(HERE, "PortfolioScenario.txt")))
            cls.result = lo.call("PortfolioScenario", "BuildScenario", cls.out, cls.work, cls.ENTRY_COUNT)
            cls.small_result = lo.call("PortfolioScenario", "BuildScenario", cls.small, cls.work, 3)
            cls.folder_result = lo.call("PortfolioScenario", "BuildFolderScenario", cls.folders, cls.work)
            cls.non_ascii = lo.call("PortfolioScenario", "NonAsciiOutputIsRefused", cls.work)
            cls.abort = lo.call("PortfolioScenario", "AbortRemovesFile", os.path.join(cls.work, "aborted.pdf"))

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.work, ignore_errors=True)

    def test_vba_reported_success(self):
        self.assertEqual(self.result, "OK")
        self.assertEqual(self.small_result, "OK")
        self.assertEqual(self.folder_result, "OK")

    def test_non_ascii_output_path_is_refused(self):
        self.assertTrue(self.non_ascii.startswith("refused"), self.non_ascii)

    def test_abort_removes_partial_file(self):
        self.assertEqual(self.abort, "OK")

    def test_qpdf_finds_no_problems(self):
        for path in (self.out, self.small, self.folders):
            with pikepdf.open(path) as pdf:
                check = getattr(pdf, "check_pdf_syntax", None) or pdf.check
                self.assertEqual(check(), [], path)
            result = subprocess.run(["pdfinfo", path], capture_output=True,
                                    encoding="utf-8", errors="replace")
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertEqual(result.stderr.strip(), "")

    def test_collection_schema_and_sort(self):
        with pikepdf.open(self.out) as pdf:
            coll = pdf.Root.Collection
            self.assertEqual(coll.Type, pikepdf.Name.Collection)
            self.assertEqual(coll.View, pikepdf.Name.D)
            schema = coll.Schema
            subtypes = {k[1:]: str(v.Subtype)[1:] for k, v in schema.items() if k != "/Type"}
            self.assertEqual(subtypes, {"Date": "D", "From": "S", "Subject": "S", "Kind": "S",
                                        "FileName": "F", "Size": "Size", "Seq": "N"})
            self.assertEqual(str(schema.Subject.N), "Subject " + UNICODE_SAMPLE)
            self.assertEqual(bool(schema.Seq.V), False)
            self.assertEqual(bool(schema.From.V), True)
            orders = [int(schema[k].O) for k in ("/Date", "/From", "/Subject", "/Kind", "/FileName", "/Size", "/Seq")]
            self.assertEqual(orders, sorted(orders))
            self.assertEqual([str(x) for x in coll.Sort.S], ["/Date", "/Seq"])
            self.assertEqual([bool(x) for x in coll.Sort.A], [False, True])
            self.assertEqual(str(pdf.docinfo.Title), 'Inbox - 2019 "Test" (a\\b) ' + UNICODE_SAMPLE)
            self.assertEqual(pdf.pdf_version, "1.7")

    def test_every_file_is_embedded_byte_for_byte(self):
        with pikepdf.open(self.out) as pdf:
            names = list(pdf.attachments.keys())
            self.assertEqual(len(names), self.ENTRY_COUNT)
            self.assertEqual(sorted(entry_number(n) for n in names), list(range(1, self.ENTRY_COUNT + 1)))
            for key in names:
                exp = expected_entry(entry_number(key))
                self.assertEqual(key, exp["display"])      # the key is the file's name
                spec = pdf.attachments[key]
                self.assertEqual(spec.filename, exp["display"])
                self.assertEqual(str(spec.obj.Desc), exp["subject"])
                data = spec.get_file().read_bytes()
                self.assertEqual(data, self.inputs[exp["source"]], key)
                params = spec.get_file().obj.Params
                self.assertEqual(int(params.Size), len(data))

    def test_name_tree_is_sorted(self):
        # A name tree must be in the byte order of its keys (UTF-16 text strings here).
        for path in (self.out, self.small, self.folders):
            with pikepdf.open(path) as pdf:
                keys = raw_name_tree_keys(pdf.Root.Names.EmbeddedFiles)
                self.assertTrue(keys)
                self.assertEqual(keys, sorted(keys), path)
                self.assertEqual(len(keys), len(set(keys)), path)
                self.assertTrue(all(k.startswith(b"\xfe\xff") for k in keys))

    def test_collection_item_values(self):
        with pikepdf.open(self.out) as pdf:
            for key in pdf.attachments.keys():
                i = entry_number(key)
                exp = expected_entry(i)
                ci = pdf.attachments[key].obj.CI
                self.assertEqual(str(ci.From), exp["from"])
                self.assertEqual(str(ci.Subject), exp["subject"])
                self.assertEqual(str(ci.Kind), "Email")
                self.assertEqual(int(ci.Seq), exp["seq"])
                self.assertEqual(str(ci.Date), "D:" + exp["date"].strftime("%Y%m%d%H%M%S"))
                self.assertNotIn("/NotAColumn", ci.keys())

    def test_ascii_fallback_names(self):
        with pikepdf.open(self.small) as pdf:
            first = pdf.attachments[expected_entry(1)["display"]].obj
            self.assertEqual(bytes(first.F), b"Email 1 ____.pdf")

    def test_other_readers_agree(self):
        reader = pypdf.PdfReader(self.out)
        files = list(reader.attachment_list)      # one entry per embedded file
        self.assertEqual(len(files), self.ENTRY_COUNT)
        self.assertIn(self.inputs["big.bin"], [f.content for f in files])
        # pypdf also lists every file under its display name
        self.assertEqual(reader.attachments[expected_entry(2)["display"]][0], self.inputs["big.bin"])

        doc = fitz.open(self.out)
        self.assertEqual(doc.page_count, 1)
        cover = doc[0].get_text()
        self.assertIn("Email archive test", cover)
        self.assertIn("Parentheses (like these) and a back\\slash", cover)
        # PyMuPDF's embfile_* helpers only read a single-level name tree
        # (the big portfolio uses several leaves, as Acrobat prefers), so
        # check them on the small portfolio.
        small = fitz.open(self.small)
        self.assertEqual(small.embfile_count(), 3)
        inner = fitz.open("pdf", small.embfile_get(0))
        self.assertIn("Budget meeting", inner[0].get_text())

        for path, count in ((self.small, 3), (self.out, self.ENTRY_COUNT)):
            listing = subprocess.run(["pdfdetach", "-list", path],
                                     capture_output=True, encoding="utf-8", errors="replace")
            self.assertEqual(listing.returncode, 0, listing.stderr)
            self.assertIn(f"{count} embedded files", listing.stdout)
            # poppler prints an emoji as two separate surrogate halves, so
            # compare only the part before it (pikepdf and pypdf check the rest)
            # (some builds put the name in quotes)
            self.assertRegex(listing.stdout, "(?m)^1: '?Email 1 \u00e9\u4e2d")

    def test_folders(self):
        with pikepdf.open(self.folders) as pdf:
            ext = pdf.Root.Extensions.ADBE                   # portfolio folders: extension level 3
            self.assertEqual(str(ext.BaseVersion), "/1.7")
            self.assertEqual(int(ext.ExtensionLevel), 3)
            root = pdf.Root.Collection.Folders
            self.assertEqual(root.Type, pikepdf.Name.Folder)
            self.assertEqual(int(root.ID), 0)
            self.assertEqual([int(x) for x in root.Free], [7, 2147483647])
            found = {}

            def walk(folder, parent_id):
                child = folder.get("/Child")
                while child is not None:
                    fid = int(child.ID)
                    self.assertEqual(child.Type, pikepdf.Name.Folder)
                    self.assertEqual(int(child.Parent.ID), parent_id)
                    self.assertNotIn(fid, found)
                    found[fid] = (str(child.Name), parent_id)
                    walk(child, fid)
                    child = child.get("/Next")

            walk(root, 0)
            self.assertEqual(found, EXPECTED_FOLDERS)
            # siblings in the order they were made
            self.assertEqual(int(root.Child.Child.ID), 2)
            self.assertEqual(int(root.Child.Child.Next.ID), 4)

            keys = list(pdf.attachments.keys())
            self.assertEqual(sorted(keys), sorted(EXPECTED_FOLDER_KEYS))
            for key in keys:
                spec = pdf.attachments[key]
                self.assertEqual(spec.filename, re.sub(r"^<\d+>", "", key))   # the name without its folder
                self.assertEqual(str(spec.obj.Desc), EXPECTED_FOLDER_KEYS[key])
            self.assertEqual(pdf.attachments["<4>Budget \u00e9\u4e2d.xlsx"].get_file().read_bytes(),
                             self.inputs["big.bin"])
        listing = subprocess.run(["pdfdetach", "-list", self.folders],
                                 capture_output=True, encoding="utf-8", errors="replace")
        self.assertEqual(listing.returncode, 0, listing.stderr)
        self.assertIn("8 embedded files", listing.stdout)

    def test_cover_lines_are_wrapped(self):
        doc = fitz.open(self.small)
        lines = [l for l in doc[0].get_text().splitlines() if l.strip()]
        self.assertTrue(all(len(l) <= 112 for l in lines), lines)
        self.assertTrue(any(l.strip().startswith("d" * 60) for l in lines), lines)


if __name__ == "__main__":
    unittest.main(verbosity=2)
