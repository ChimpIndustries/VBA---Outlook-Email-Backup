"""End-to-end pressure tests: the whole of OutlookEmailExtractor-VBA.txt runs
in LibreOffice Basic against the stand-ins of fake_outlook.py - a fake
mailbox with several folders and stores, fake Word, and a file system on a
real folder.  After every run the backup folder is checked from scratch:

* every email that should be archived is in the index exactly once, under the
  Outlook folder it is in now, with
  its exact .msg copy, its .eml copy, its PDF and its attachments, byte for
  byte, and nothing in Email Files that the index does not know about;
* both portfolios hold exactly the right files, named
  "YYYY.MM.DD Received - Subject" / "YYYY.MM.DD Sent - Subject", in folders
  like Outlook's, each byte for byte the same as in Email Files;
* every .eml opens with Python's email package and has the attachments;
* the staging area and the temporary files are gone;
* nothing in the mailbox was changed (the stand-ins record any attempt).

Then the hard cases: crashes at many points of a run (the backup folder is
copied exactly as a crash leaves it, and the next run must repair it),
stopping half-way, files locked by another program, attachments that cannot
be saved, conversions that fail, .eml copies that cannot be made, emails
added between runs, files deleted by hand, emails moved to other folders in
Outlook, and a backup made by an older version (no .eml copies yet).

    python3 -m unittest discover -s tests -v      (from OutlookEmailExtractor/)
    E2E_CRASH_POINTS=200 python3 -m unittest ...  (more crash points; "all" crashes at every
                                                   file operation of a run; "all:1/4" ... "all:4/4" or
                                                   "8:1/4" ... run them in parts)
"""

import copy
import datetime as dt
import email
import email.policy
import os
import re
import shutil
import tempfile
import time
import unicodedata
import unittest

import pikepdf

import fake_outlook as fo
from lo_basic import LibreOfficeBasic, read_module

HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.join(HERE, "..", "OutlookEmailExtractor-VBA.txt")
TEST_CODE = os.path.join(HERE, "..", "OutlookEmailExtractor-TEST-last-month.txt")

COLS = ["Date", "Folder", "From", "FromAddr", "To", "Cc", "Subject", "AttNames", "Status", "Pdf", "Msg",
        "AttFiles", "AttPdfs", "Problems", "Exported", "EntryID", "Keys"]


def program_source(path=CODE):
    code = read_module(path)
    # no waiting in the tests: between conversion attempts, and for the mail server
    for name, value in (("COOLDOWN_SECONDS", 2), ("SYNC_POLL_SECONDS", 2), ("SYNC_QUIET_SECONDS", 8)):
        assert code.count("Private Const %s As Long = %d" % (name, value)) == 1, name
        code = code.replace("Private Const %s As Long = %d" % (name, value), "Private Const %s As Long = 0" % name)
    # LibreOffice has no Immediate window (Debug.Print); the logs are checked instead
    assert code.count("    Debug.Print line") == 1
    code = code.replace("    Debug.Print line", "    ' Debug.Print line")
    return code + "\r\n" + read_module(os.path.join(HERE, "EndToEndHarness.txt"))


def from_index_text(s):
    if len(s) > 1 and s[0] == "'" and s[1] in "=+-@":
        return s[1:]
    return s


def read_index(root):
    path = os.path.join(root, "_System", "EmailIndex.tsv")
    with open(path, "rb") as fh:
        data = fh.read()
    assert data[:2] == b"\xff\xfe", "the index is UTF-16 with a BOM"
    lines = data[2:].decode("utf-16-le").split("\r\n")
    assert lines[-1] == "", "the index ends with a line break"
    rows = []
    for line in lines[1:-1]:
        cols = line.split("\t")
        assert len(cols) in (len(COLS) - 1, len(COLS)), line      # (rows of earlier versions have no keys)
        rows.append({k: from_index_text(v) for k, v in zip(COLS, cols)})
    return rows


def clean_file_name(s, max_len):
    """CleanFileName of the VBA code."""
    out = "".join(" " if ord(c) < 32 or ord(c) == 127 or c in '\\/:*?"<>|' else c for c in s)
    while "  " in out:
        out = out.replace("  ", " ")
    out = out.strip(" ")
    # VBA counts UTF-16 units
    units = out.encode("utf-16-le")
    if len(units) > 2 * max_len:
        out = units[:2 * max_len].decode("utf-16-le", "ignore")
    while out and (out[-1] in " ." or 0xD800 <= ord(out[-1]) <= 0xDBFF):
        out = out[:-1]
    if out.upper() in {"CON", "PRN", "AUX", "NUL"} | {"COM%d" % i for i in range(1, 10)} | \
            {"LPT%d" % i for i in range(1, 10)}:
        out = "_" + out
    return out


def portfolio_files(path):
    """[(folder path, name, bytes, collection item values)] of a PDF Portfolio."""
    out = []
    with pikepdf.open(path) as pdf:
        coll = pdf.Root.Collection
        folders = {}
        if "/Folders" in coll:
            def walk(node, prefix):
                while node is not None:
                    name = str(node.Name)
                    here = (prefix + "\\" + name) if prefix is not None else ""
                    folders[int(node.ID)] = here
                    if "/Child" in node:
                        walk(node.Child, here)
                    node = node.Next if "/Next" in node else None
            walk(coll.Folders, None)

        def leaves(node):
            if "/Names" in node:
                arr = node.Names
                for i in range(0, len(arr), 2):
                    yield str(arr[i]), arr[i + 1]
            for kid in node.get("/Kids", []):
                yield from leaves(kid)
        for key, spec in leaves(pdf.Root.Names.EmbeddedFiles):
            m = re.match(r"^<(\d+)>(.*)$", key, re.S)
            folder, name = (folders[int(m.group(1))].lstrip("\\"), m.group(2)) if m else ("", key)
            values = {}
            if "/CI" in spec:
                for k, v in spec.CI.items():
                    values[k[1:]] = str(v) if isinstance(v, pikepdf.String) else v
            out.append((folder, name, bytes(spec.EF.F.read_bytes()), values))
    return out


class Run:
    """One run of the program with fresh stand-ins (and, between runs, a fresh
    Outlook: nothing is kept in memory)."""

    def __init__(self, lo, base, mailbox):
        self.world = fo.World(base, mailbox)
        self.hooks = fo.Hooks(self.world)
        self.lo = lo

    def export(self, root, folder_data, recurse=True):
        folder = self.world.session.folder(folder_data)
        return self.lo.call("EmailExtractor", "H_Run", self.hooks, root, folder, recurse)


class EndToEnd(unittest.TestCase):
    first_backup = None                           # a folder with the backup of make_mailbox (see backed_up_mailbox)

    @classmethod
    def setUpClass(cls):
        cls.lo = LibreOfficeBasic().__enter__()
        cls.lo.add_module("EmailExtractor", program_source())

    @classmethod
    def tearDownClass(cls):
        cls.lo.__exit__(None, None, None)
        if cls.first_backup:
            shutil.rmtree(cls.first_backup, ignore_errors=True)
            cls.first_backup = None

    def setUp(self):
        self.still_sent = set()                   # emails that must stay "Sent" although they left Sent Items
        self.base = tempfile.mkdtemp(prefix="e2e_")
        self.root = self.base + "/Backup"
        os.mkdir(self.root)

    def tearDown(self):
        shutil.rmtree(self.base, ignore_errors=True)

    # ------------------------------------------------------------------ the mailbox
    def make_mailbox(self):
        mb = fo.Mailbox(accounts=("me@example.com",))
        me = mb.add_store("me@example.com", "S1")
        inbox = me.add("Inbox", "inbox")
        client = inbox.add("Client A \u00e9")
        sent = me.add("Sent Items", "sent")
        outbox = me.add("Outbox", "outbox")
        junk = me.add("Junk Email", "junk")
        me.add("Calendar", "calendar").items.append(fo.email_data("CAL1", "A meeting"))
        d = dt.datetime(2019, 3, 14, 9, 12, 5)
        pdf_bytes = make_pdf_bytes("attached pdf")
        inbox.items += [
            fo.email_data("E01", "Budget for Q2", attachments=[("Budget.xlsx", b"PK\x03\x04 xlsx" * 50),
                                                               ("Scan.pdf", pdf_bytes)], received=d),
            fo.email_data("E02", "Caf\u00e9 \u4e2d\u6587 \U0001F600 r\u00e9sum\u00e9", received=d + dt.timedelta(days=1),
                          sender=("J\u00fcrgen M\u00fcller", "jm@example.de"),
                          html="<html><body><img src=\"cid:logo1@x\"><p>Gr\u00fc\u00dfe</p></body></html>",
                          attachments=[("logo.png", b"\x89PNG" + bytes(range(256)) * 4, 1, "logo1@x"),
                                       ("Notiz \u00e4.txt", "Notiz \u00e4\r\n".encode("utf-8"))]),
            fo.email_data("E03", "Re: Fw: plan / draft? <v2>", received=d + dt.timedelta(days=2), body="plain\r\ntext"),
            fo.email_data("E04", "Note to self", sender=("Me", "me@example.com"), received=d + dt.timedelta(days=3)),
            fo.email_data("E05", "", received=d + dt.timedelta(days=4)),
            fo.email_data("E06", "Link only", received=d + dt.timedelta(days=5),
                          attachments=[("Shared file.docx", b"", 4)]),
            # an internal Exchange sender and recipient: no internet address at all
            fo.email_data("E11", "Internal memo", received=d + dt.timedelta(days=5, hours=3),
                          sender=("Board Office", "/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP/CN=BOARD"),
                          to=(("Me", "me@example.com"), ("All Staff", "/O=EXCHANGELABS/CN=ALLSTAFF"))),
            # rich text: its body must never be read from the mailbox through HTMLBody
            fo.email_data("E12", "Rich text é", received=d + dt.timedelta(days=5, hours=4), body="RTF body",
                          html="<html><body><b>RTF body</b></body></html>", body_format=3,
                          attachments=[("Forwarded.msg", fo.msg_bytes(fo.email_data("INNER", "Inner email")), 5)]),
        ]
        client.items += [
            fo.email_data("E07", "Weekly report", received=d + dt.timedelta(days=6, hours=1)),
            fo.email_data("E08", "Weekly report", received=d + dt.timedelta(days=6, hours=2),
                          attachments=[("report.docx", b"PK\x03\x04 docx" * 30)]),
        ]
        sent.items += [
            fo.email_data("E09", "Offer \u00e9", sender=("Me", "me@example.com"), received=None,
                          sent=d + dt.timedelta(days=7), to=(("Client", "client@example.org"),)),
            fo.email_data("E10", "Sent from an alias", sender=("Me", "alias@example.com"), received=None,
                          sent=d + dt.timedelta(days=8)),
        ]
        outbox.items.append(fo.email_data("OUT1", "Waiting to be sent", received=None, sent=None))
        junk.items.append(fo.email_data("JUNK1", "Spam", received=d))
        self.store_root = me
        return mb

    def expected_ids(self, mb, start=None):
        skip = {"outbox", "junk", "calendar"}
        ids = set()
        for root in ([start] if start else mb.stores):
            for f in root.walk():
                if f.kind in skip:
                    continue
                ids |= {it["EntryID"] for it in f.items}
        return ids

    # ------------------------------------------------------------------ running
    def run_export(self, mb, start=None, crash_at=None, snapshot=None, setup=None, recurse=True):
        run = Run(self.lo, self.base, mb)
        run.world.crash_at = crash_at
        run.world.snapshot = snapshot
        if setup:
            setup(run.world)
        result = run.export(self.root, start or self.store_root, recurse)
        self.assertIsNotNone(result, "the module did not compile, or the run crashed LibreOffice")
        self.assertEqual(sorted(run.world.unknown), [], "members the stand-ins do not have")
        self.assertEqual(run.world.violations, [], "the mailbox was changed")
        self.check_summary(run.world)
        if not run.world.fail_display:
            self.assertNotIn("could not be brought up to date", self.problems())
        return result, run.world

    @staticmethod
    def summary(world):
        """The last message of a run ("" if there was none)."""
        return next((a for a in reversed(world.asked) if "Open the backup folder now?" in a), "")

    def check_summary(self, world):
        """How many emails there are = in the backup + outside the age limits + not in it, and why."""
        text = self.summary(world)
        if "Emails in the folders you chose: " not in text:
            return
        number = lambda label: int((re.search(re.escape(label) + r"(\d+)", text) or [0, "0"])[1])
        found, inside = number("Emails in the folders you chose: "), number("In the backup: ")
        outside, missing = number("Outside the age limits: "), number("NOT in the backup yet: ")
        self.assertEqual(found, inside + outside + missing, text)
        self.assertEqual("all of them" in text, inside == found, text)
        if missing:
            why = re.search(r"NOT in the backup yet: \d+ \((.*)\)", text)[1]
            self.assertEqual(sum(int(x) for x in re.findall(r"(?:^|, )(\d+) ", why)), missing, text)
        self.assertLess(len(text), 1000, "a message box shows about 1,000 characters")

    # ------------------------------------------------------------------ the checks
    def check_backup(self, mb, expected_ids, no_eml=(), deleted=(), failed_atts=(), statuses=None,
                     eml_failed_atts=(), folders=None, gone=None, files_elsewhere=()):
        """The whole backup folder, from scratch.  no_eml: emails without an
        .eml copy; deleted: emails whose files were deleted by hand;
        failed_atts: attachment names that could not be saved; folders: where
        an email is in the backup, if not where it is in Outlook; gone:
        archived emails that are not in Outlook any more, EntryID -> (folder, email);
        files_elsewhere: emails whose files are not in the folder the index names."""
        root = self.root
        rows = read_index(root)
        ids = [r["EntryID"] for r in rows]
        self.assertEqual(len(ids), len(set(ids)), "an email is in the index twice")
        self.assertEqual(len({r["Msg"].lower() for r in rows}), len(rows), "two emails have one file")
        items = {it["EntryID"]: (f, it) for f, it in mb.all_items()}
        items.update(gone or {})
        self.assertEqual(set(ids), set(expected_ids))
        full = lambda rel: os.path.join(root, rel.replace("\\", "/"))

        referenced = set()
        on_disk_as = {}                                       # an Outlook folder -> its folder in Email Files
        for r in rows:
            f, it = items[r["EntryID"]]
            self.assertEqual(r["Folder"], (folders or {}).get(r["EntryID"], self.path_of(f)), "the folder of " + r["EntryID"])
            if statuses and r["EntryID"] in statuses:
                self.assertEqual(r["Status"], statuses[r["EntryID"]], r)
            if "Keys" in r:
                self.assertEqual(r["Keys"], it["SearchKey"].upper() + " " + it["MessageID"].lower(), "what tells it from others")
            if r["EntryID"] in deleted:
                continue
            msg = r["Msg"]
            self.assertTrue(msg, r)
            with open(full(msg), "rb") as fh:
                self.assertEqual(fh.read(), fo.msg_bytes(it), "the .msg is the exact Outlook copy")
            referenced.add(msg.lower())
            if r["EntryID"] not in files_elsewhere:
                here = msg.rsplit("\\", 1)[0]
                self.assertEqual(on_disk_as.setdefault(r["Folder"], here), here, "one folder's emails are in two places")
            if r["Pdf"]:
                self.assertTrue(os.path.isfile(full(r["Pdf"])), r["Pdf"])
                referenced.add(r["Pdf"].lower())
            atts = [a for a in it["Attachments"]
                    if a["Type"] != 4 and not a["ContentId"] and a["FileName"] not in failed_atts]
            files = [x for x in r["AttFiles"].split("|") if x]
            self.assertEqual(len(files), len(atts), r)
            for a, rel in zip(atts, files):
                with open(full(rel), "rb") as fh:
                    self.assertEqual(fh.read(), fo.base64.b64decode(a["Data"]), rel)
                referenced.add(rel.lower())
            for rel in r["AttPdfs"].split("|"):
                if rel:
                    self.assertTrue(os.path.isfile(full(rel)), rel)
                    referenced.add(rel.lower())
            eml_rel = msg[:-4] + ".eml"
            if r["EntryID"] in no_eml:
                self.assertFalse(os.path.exists(full(eml_rel)), eml_rel)
            else:
                self.check_eml(full(eml_rel), it, eml_failed_atts)
                referenced.add(eml_rel.lower())
        self.assertEqual(len(set(on_disk_as.values())), len(on_disk_as), "two Outlook folders in one")
        # nothing in Email Files that the index does not know about
        on_disk = set()
        for d, _, names in os.walk(os.path.join(root, "Email Files")):
            for n in names:
                on_disk.add(os.path.relpath(os.path.join(d, n), root).replace("/", "\\").lower())
        self.assertEqual(on_disk - referenced, set(), "files in Email Files that the index does not know")
        self.assertEqual(referenced - on_disk, set(), "files in the index that are missing")
        # no left-overs
        staging = os.path.join(root, "_System", "Staging")
        self.assertEqual([n for n in os.listdir(staging) if n.startswith("txn_")] if os.path.isdir(staging) else [],
                         [], "staging folders left behind")
        for d, dirs, names in os.walk(root):
            for n in names + dirs:
                self.assertFalse(n.endswith((".em_", ".replaced", ".new", ".old")) or n == "Portfolio being written"
                                 or n in ("RUNNING.lock", "MovesInProgress.txt", "EmlInProgress.txt"), os.path.join(d, n))
        live = [r for r in rows if r["EntryID"] not in deleted]
        self.check_portfolios(live, items, [r for r in live if r["EntryID"] not in no_eml])
        return rows

    def check_eml(self, path, it, failed_atts=()):
        with open(path, "rb") as fh:
            data = fh.read()
        self.assertTrue(all(b < 128 for b in data), path)
        msg = email.message_from_bytes(data, policy=email.policy.default)
        self.assertEqual(msg.defects, [], path)
        self.assertEqual(str(msg["Subject"]), it["Subject"])
        smtp = lambda a: a if "@" in a else ""
        sender = msg["From"]
        if smtp(it["SenderEmailAddress"]):
            self.assertEqual(sender.addresses[0].addr_spec, it["SenderEmailAddress"])
            self.assertEqual(sender.addresses[0].display_name, it["SenderName"])
        else:                                    # only an internal Exchange address: "Name": ;
            self.assertEqual(sender.addresses, ())
            self.assertEqual(sender.groups[0].display_name, it["SenderName"])
        self.assertEqual(msg["Message-ID"] or "", it["MessageID"])
        to = msg["To"]
        self.assertEqual(sorted([a.addr_spec for a in to.addresses] + [g.display_name for g in to.groups if g.display_name]),
                         sorted(smtp(r[1]) or r[0] for r in it["Recipients"] if r[2] == 1))
        self.assertIn("X-Outlook-Folder", msg)
        got = {}
        for part in msg.walk():
            disp = part.get_content_disposition()
            if disp in ("attachment", "inline"):
                got[str(part["Content-Disposition"].params.get("filename"))] = part.get_payload(decode=True)
        want = {a["FileName"]: fo.base64.b64decode(a["Data"]) for a in it["Attachments"]
                if a["Type"] != 4 and a["FileName"] not in failed_atts}
        self.assertEqual(got, want, path)
        body = msg.get_body(("plain",))
        self.assertEqual(body.get_content(), it["Body"])

    @staticmethod
    def path_of(folder):
        """An Outlook folder as the index names it: mailbox\\folder\\subfolder."""
        return "\\".join(clean_file_name(name, 80) for name in folder.path()[2:].split("\\"))

    def entry_name(self, r, items):
        f, it = items[r["EntryID"]]
        day = r["Date"][:10].replace("-", ".")
        subject = clean_file_name(r["Subject"], 80) or "No subject"
        return day + " " + self.direction(f, it) + " - " + subject

    def direction(self, f, it):
        sent_folder = any(x.kind == "sent" for x in self._ancestors(f))
        own = it["SenderEmailAddress"].lower() in [a.lower() for a in self.mailbox_accounts]
        return "Sent" if sent_folder or own or it["EntryID"] in self.still_sent else "Received"

    @staticmethod
    def _ancestors(f):
        while f is not None:
            yield f
            f = f.parent

    def check_portfolios(self, rows, items, eml_rows):
        root = self.root
        full = lambda rel: os.path.join(root, rel.replace("\\", "/"))
        expected_pdf, expected_eml = [], []
        for r in sorted(rows, key=lambda r: r["Date"]):
            name = self.entry_name(r, items)
            folder = r["Folder"]
            if r["Pdf"] and os.path.isfile(full(r["Pdf"])):
                expected_pdf.append((folder, name + ".pdf", full(r["Pdf"])))
            elif os.path.isfile(full(r["Msg"])):
                expected_pdf.append((folder, name + ".msg", full(r["Msg"])))
            else:
                continue
            origs = r["AttFiles"].split("|") if r["AttFiles"] else []
            copies = r["AttPdfs"].split("|") if r["AttPdfs"] else []
            for j, o in enumerate(origs):
                if o and os.path.isfile(full(o)):
                    expected_pdf.append((folder, name + " - " + o.split("\\")[-1], full(o)))
                c = copies[j] if j < len(copies) else ""
                if c and os.path.isfile(full(c)):
                    expected_pdf.append((folder, name + " - " + c.split("\\")[-1], full(c)))
        for r in sorted(eml_rows, key=lambda r: r["Date"]):
            expected_eml.append((r["Folder"], self.entry_name(r, items) + ".eml", full(r["Msg"][:-4] + ".eml")))
        for pf_name, expected in (("Email Archive", expected_pdf), ("Email Archive (EML)", expected_eml)):
            got = []
            for n in sorted(os.listdir(root)):
                if n == pf_name + ".pdf" or (n.startswith(pf_name + " - part ") and n.endswith(".pdf")):
                    part = portfolio_files(os.path.join(root, n))
                    keys = [(g[0], g[1].lower()) for g in part]
                    self.assertEqual(len(keys), len(set(keys)), "%s: a name twice in one folder" % n)
                    got += part
            if not expected:
                self.assertEqual(got, [], pf_name)
                continue
            # a name repeated in one folder gets " (2)" there (each part file on its own)
            plain = lambda name: re.sub(r" \(\d+\)(?=\.[^.]*$)", "", name)
            want = []
            for folder, name, path in expected:
                with open(path, "rb") as fh:
                    want.append((folder, plain(name), fh.read()))
            have = [(g[0], plain(g[1]), g[2]) for g in got]
            self.assertEqual(sorted(k[:2] for k in have), sorted(k[:2] for k in want), pf_name)
            self.assertEqual(sorted(have), sorted(want), "%s: a file is not the same as in Email Files" % pf_name)
            for folder, name, data, values in got:
                self.assertRegex(name, r"^\d{4}\.\d{2}\.\d{2} (Received|Sent) - ", name)
                self.assertIn(values.get("Dir"), ("Received", "Sent"))

    # ------------------------------------------------------------------ the tests
    def test_full_run_then_nothing_new(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        result, world = self.run_export(mb)
        self.assertTrue(result.startswith("OK "), result)
        rows = self.check_backup(mb, self.expected_ids(mb, self.store_root))
        names = {r["EntryID"]: self.entry_name(r, {it["EntryID"]: (f, it) for f, it in mb.all_items()}) for r in rows}
        self.assertEqual(names["E09"], "2019.03.21 Sent - Offer \u00e9")
        self.assertEqual(names["E04"], "2019.03.17 Sent - Note to self")
        self.assertEqual(names["E01"], "2019.03.14 Received - Budget for Q2")
        self.assertEqual(names["E05"], "2019.03.18 Received - No subject")
        # the second run finds nothing new and changes nothing
        before = snapshot_tree(self.root)
        result, world = self.run_export(mb)
        self.assertTrue(result.startswith("OK 0 "), result)
        after = snapshot_tree(self.root)
        changed = {k for k in set(before) | set(after) if before.get(k) != after.get(k)
                   and not k.startswith(("logs", "_system"))}
        self.assertEqual(changed, set())
        self.check_backup(mb, self.expected_ids(mb, self.store_root))


    # ------------------------------------------------------------------ helpers for the hard cases
    def all_ids(self, mb):
        return self.expected_ids(mb, self.store_root)

    def events(self):
        p = os.path.join(self.root, "Logs", "Events.log")
        with open(p, "rb") as fh:
            return fh.read()[2:].decode("utf-16-le")

    def problems(self):
        p = os.path.join(self.root, "Logs", "Problems.log")
        if not os.path.exists(p):
            return ""
        with open(p, "rb") as fh:
            return fh.read()[2:].decode("utf-16-le")

    def reload(self, replacements):
        code = program_source()
        for old, new in replacements:
            self.assertIn(old, code)
            code = code.replace(old, new)
        self.lo.add_module("EmailExtractor", code)

    def restore(self):
        self.lo.add_module("EmailExtractor", program_source())

    def new_email(self, mb, entry_id, subject, days, folder=None, **kw):
        it = fo.email_data(entry_id, subject, received=dt.datetime(2019, 3, 14, 9, 12, 5) + dt.timedelta(days=days), **kw)
        (folder or self.store_root.children[0]).items.append(it)
        return it

    def first_ok(self, result):
        self.assertTrue(result.startswith("OK "), result)
        return [int(x) for x in result.split()[1:]]

    def test_the_window_says_when_to_check(self):
        """How long a step usually takes, and until when all is well: a macro that waits for Word
        cannot count the time.  A step that takes longer is marked where it can be, and logged."""
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        result, world = self.run_export(mb)
        self.first_ok(result)
        for phase, percent, line, step in world.progress:
            self.assertRegex(step.split("\x0b")[-1], r"^OK until \d+:\d\d( [AP]M)?\.  If nothing here has changed by then, ")
        self.assertTrue(any("  -  usually takes about 1 s" in p[3] for p in world.progress))
        self.assertNotIn("longer than usual", self.events())

        self.new_email(mb, "N01", "Slow one", 30)
        self.new_email(mb, "N02", "Quick one", 31)
        self.reload([("MIN_CHECK_SECONDS As Long = 120 ", "MIN_CHECK_SECONDS As Long = 1 "),
                     ("FIRST_CHECK_SECONDS As Long = 180 ", "FIRST_CHECK_SECONDS As Long = 1 "),
                     ("MAX_CHECK_SECONDS As Long = 600 ", "MAX_CHECK_SECONDS As Long = 1 "),
                     ("    mMoreTime = 60 ", "    mMoreTime = 0 "),
                     ("SYNC_POLL_SECONDS As Long = 0 ", "SYNC_POLL_SECONDS As Long = 1 "),
                     ("SYNC_QUIET_SECONDS As Long = 0 ", "SYNC_QUIET_SECONDS As Long = 3 ")])
        try:
            result, world = self.run_export(mb, setup=lambda w: w.slow_convert.update({"Slow one": 2.5}))
        finally:
            self.restore()
        self.assertEqual(self.first_ok(result)[0], 2)
        late = [e for e in self.events().splitlines() if "longer than usual: Making the email PDF" in e]
        self.assertEqual(len(late), 1, late)
        self.assertRegex(late[0], r"\| INFO  \| This took \d+ s, longer than usual: .* \| email: .*Slow one")
        marked = {p[3].split("\x0b")[0] for p in world.progress if "TAKING LONGER THAN USUAL" in p[3]}
        self.assertIn("Waiting until all new mail is there", marked)
        self.check_backup(mb, self.all_ids(mb))

    def test_what_the_progress_window_shows(self):
        """The window's own code, with a stand-in for its Word document: the texts, and the
        line that says when to check - green, red when something takes too long, green again."""
        run = Run(self.lo, self.base, self.make_mailbox())
        self.reload([(call, call.replace(", r", ", r.Number").replace("(r,", "(r.Number,")) for call in
                     ("mProgressDoc.Bookmarks.Add name, r", "doc.Bookmarks.Add CStr(names(i)), r", "doc.Tables.Add(r, 1, 2)")])
        try:
            self.assertEqual(self.lo.call("EmailExtractor", "H_Window", run.hooks), "OK")
        finally:
            self.restore()
        self.assertEqual(run.world.unknown, set())
        doc, (start, step, late, after) = run.world.window, run.world.looks
        green, red = 56 + 142 * 256 + 60 * 65536, 192
        ok = r"OK until \d+:\d\d( [AP]M)?"
        for seen in (start, step, after):
            self.assertRegex(seen["Check"][0], "^" + ok + r"\.  If nothing here has changed by then, see below what to check\.$")
            self.assertEqual(seen["Check"][1], green)
        self.assertEqual(late["Check"], ("TAKING LONGER THAN USUAL.  See below what to check.", red))
        self.assertEqual(start["Phase"][0], "Starting")
        self.assertEqual(step["Phase"][0], "Step 2 of 5:  Archiving the new emails  -  0 of 200 done")
        self.assertRegex(step["Now"][0], r"^Making the email PDF\x0bStarted at \d+:\d\d:\d\d( [AP]M)?$")
        self.assertRegex(after["Now"][0], r"^Saving attachment 1 of 2: a\.txt\x0bStarted at ")
        self.assertRegex(step["title"], "^0% - " + ok + " - Outlook Email Extractor$")
        self.assertEqual(late["title"], "0% - LONGER THAN USUAL - Outlook Email Extractor")
        self.assertEqual((step["bar"], after["bar"]), (1, 25))
        self.assertRegex(after["title"], "^25% - " + ok + " - Outlook Email Extractor$")
        self.assertEqual([p.values["Text"].split("\x0b")[0][:22] for p in doc.paragraphs][6:],
                         ["Is it past the time ab", "Close this window to s"])
        self.assertTrue(doc.protected and doc.saved, "closing the window would ask to save it")
        self.assertEqual(len(doc.changes), after["changes"], "the same again: nothing is written, so nothing flickers")

    def test_trouble_with_the_progress_window_never_stops_a_run(self):
        """Found on a real PC: an error while the time left was worked out
        stopped the whole run."""
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts

        def setup(w):
            w.fail_display = True
        result, world = self.run_export(mb, setup=setup)
        self.assertTrue(result.startswith("OK "), result)
        self.check_backup(mb, self.all_ids(mb))
        self.assertEqual(self.problems().count("could not be brought up to date ("), 1)
        self.assertIn("Overflow", self.problems())
        self.assertNotIn("| ERROR |", self.problems())

    # ------------------------------------------------------------------ crashes
    def test_crash_at_many_points_then_repair(self):
        """A crash at many different moments of a run (before a file operation
        of each kind, and spread over the whole run): the next run repairs it."""
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        result, world = self.run_export(mb)
        log = list(world.op_log)
        how_many, _, share = os.environ.get("E2E_CRASH_POINTS", "8").partition(":")
        if how_many == "all":                             # every file operation
            points = list(range(1, len(log) + 1))
        else:
            points = pick_crash_points(log, int(how_many))
        if share:                                         # "8:2/4" = the second quarter of them (to run in parallel)
            shard, shards = (int(x) for x in share.split("/"))
            points = points[shard - 1::shards]
        self.assertGreater(len(log), 100)
        snap = self.base + "_snap"
        for k in points:
            with self.subTest(crash_before=log[k - 1][:120], at=k):
                shutil.rmtree(self.base)
                os.makedirs(self.root)
                shutil.rmtree(snap, ignore_errors=True)
                result, world = self.run_export(mb, crash_at=k, snapshot=snap)
                self.assertTrue(world.dead, "the crash did not happen")
                shutil.rmtree(self.base)
                shutil.move(snap, self.base)                  # exactly what the crash left
                errors_before = self.problems().count("| ERROR |")
                result, world = self.run_export(mb)
                self.first_ok(result)
                self.check_backup(mb, self.all_ids(mb))
                self.assertEqual(self.problems().count("| ERROR |"), errors_before, "the repair run reported errors")

    def test_crash_just_after_the_index_is_made(self):
        """Found by the long crash run: a crash between making the index file and
        writing its first line left a file the next runs refused ("changed by
        another program"), so the backup could not be used again."""
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        snap = self.base + "_snap"

        def setup(w):
            w.crash_when = lambda op: op == "Write EmailIndex.tsv"
        result, world = self.run_export(mb, setup=setup, snapshot=snap)
        self.assertTrue(world.dead)
        shutil.rmtree(self.base)
        shutil.move(snap, self.base)
        self.assertEqual(read_file(os.path.join(self.root, "_System", "EmailIndex.tsv")), b"\xff\xfe")
        self.first_ok(self.run_export(mb)[0])
        self.check_backup(mb, self.all_ids(mb))

    # ------------------------------------------------------------------ stopping half-way
    def test_stop_half_way_then_carry_on(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        for answer in (7, 6):                                 # No, then Yes: bring the portfolios up to date?
            with self.subTest(answer=answer):
                shutil.rmtree(self.root)
                os.makedirs(self.root)

                def setup(w):                                 # the window is closed after the 4th email
                    w.stop_when = lambda w: sum(1 for op in w.op_log if op.startswith("SaveAs ")) >= 4
                    w.answers = [("Bring the portfolios up to date", answer)]
                result, world = self.run_export(mb, setup=setup)
                archived = self.first_ok(result)[0]
                self.assertTrue(0 < archived < len(self.all_ids(mb)), result)
                self.assertTrue(any("Bring the portfolios up to date" in a for a in world.asked))
                rows = read_index(self.root)
                done = {r["EntryID"] for r in rows}
                self.assertEqual(len(done), archived)
                if answer == 7:
                    self.assertFalse(os.path.exists(os.path.join(self.root, "Email Archive.pdf")))
                    self.assertIn("not updated in this run", self.events())
                else:
                    self.check_backup(mb, done)
                # the next run carries on and finishes everything
                result, world = self.run_export(mb)
                self.assertEqual(self.first_ok(result)[0], len(self.all_ids(mb)) - archived)
                self.check_backup(mb, self.all_ids(mb))

    def test_stop_while_making_eml_copies(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts

        def setup(w):                                         # closed after the 3rd .eml copy
            w.stop_when = lambda w: sum(1 for op in w.op_log if op.startswith("MoveFile") and op.endswith(".eml")) >= 3
        result, world = self.run_export(mb, setup=setup)
        made = self.first_ok(result)[3]
        self.assertTrue(2 <= made < len(self.all_ids(mb)), result)
        self.assertIn("stopped before they were all finished", self.events())
        result, world = self.run_export(mb)
        self.assertEqual(self.first_ok(result)[0], 0)
        self.check_backup(mb, self.all_ids(mb))

    def test_backup_folder_with_a_name_in_another_language(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        shutil.rmtree(self.root)
        self.root = self.base + "/Sicherung M\u00fcller \u4e2d"
        os.makedirs(self.root)
        self.first_ok(self.run_export(mb)[0])
        self.check_backup(mb, self.all_ids(mb))

    # ------------------------------------------------------------------ files in use
    def test_portfolio_open_in_acrobat_is_kept_until_it_is_closed(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        self.first_ok(self.run_export(mb)[0])
        target = os.path.join(self.root, "Email Archive.pdf")
        before = read_file(target)
        self.new_email(mb, "N01", "Arrived later", 20)

        def setup(w):
            w.locked.add(target.lower())                    # open in Adobe Acrobat
        result, world = self.run_export(mb, setup=setup)
        self.assertEqual(self.first_ok(result)[0], 1)
        self.assertIn("NOT fully up to date", self.events())
        self.assertEqual(read_file(target), before, "the open portfolio was left as it was")
        # the EML portfolio, not open, is up to date already; the next run does the rest
        result, world = self.run_export(mb)
        self.assertEqual(self.first_ok(result)[0], 0)
        self.check_backup(mb, self.all_ids(mb))

    # ------------------------------------------------------------------ what cannot be saved or converted
    def test_failed_attachment_and_conversions(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts

        def broken(w):
            w.fail_save_attachment.add("Budget.xlsx")       # e.g. removed by antivirus software
            w.fail_convert["Weekly report"] = 1             # Word fails on these emails
        result, world = self.run_export(mb, setup=broken)
        self.first_ok(result)
        # E01's .eml waits: one of its attachments could not be saved, so the next run tries again
        self.check_backup(mb, self.all_ids(mb), failed_atts={"Budget.xlsx"}, no_eml={"E01"},
                          statuses={"E01": "Partial", "E07": "OriginalOnly", "E08": "OriginalOnly", "E02": "Success"})
        self.assertIn("could not save Budget.xlsx", self.problems())

        def still_broken(w):
            w.fail_save_attachment.add("Budget.xlsx")
        # Word works now: the emails without a PDF are made again.  The attachment still
        # cannot be saved, and on its last try E01's .eml is made without it.
        result, world = self.run_export(mb, setup=still_broken)
        self.first_ok(result)
        self.check_backup(mb, self.all_ids(mb), failed_atts={"Budget.xlsx"}, eml_failed_atts={"Budget.xlsx"},
                          statuses={"E01": "Partial", "E07": "Success", "E08": "Success"})
        self.assertIn("made without Budget.xlsx", self.problems())

    def test_no_eml_run_where_nothing_works_does_not_count(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        everything = {it["Subject"] for f, it in mb.all_items()}

        def setup(w):
            w.fail_open_shared.update(everything)
        result, world = self.run_export(mb, setup=setup)
        self.assertEqual(self.first_ok(result)[3], 0)
        self.assertIn("None of the %d .eml copies could be made" % len(self.all_ids(mb)), self.problems())
        self.assertFalse(os.path.exists(os.path.join(self.root, "_System", "EmlNotMade.txt")))
        result, world = self.run_export(mb)
        self.assertEqual(self.first_ok(result)[3], len(self.all_ids(mb)))
        self.check_backup(mb, self.all_ids(mb))

    def test_encrypted_email_gets_no_eml(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        self.new_email(mb, "S01", "Secret", 9, message_class="IPM.Note.SMIME")
        self.new_email(mb, "S02", "Signed only", 9, message_class="IPM.Note.SMIME.MultipartSigned")
        for run in range(2):
            self.first_ok(self.run_export(mb)[0])
            self.check_backup(mb, self.all_ids(mb), no_eml={"S01"})
        self.assertIn("No .eml copy: the email is encrypted", self.events())
        self.assertNotIn("Secret", self.problems())

    def test_email_that_stops_outlook_does_not_hold_up_the_rest(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        snap = self.base + "_snap"

        def setup(w):                                 # Outlook dies whenever it opens this one .msg
            w.crash_when = lambda op: op.startswith("CopyFile") and "Note to self.msg" in op and "\\eml" in op
        for attempt in range(2):
            result, world = self.run_export(mb, setup=setup, snapshot=snap)
            self.assertTrue(world.dead)
            shutil.rmtree(self.base)
            shutil.move(snap, self.base)
            # Email Archive.pdf is up to date all the same: it is made before the .eml copies
            self.assertTrue(os.path.exists(os.path.join(self.root, "Email Archive.pdf")))
        result, world = self.run_export(mb, setup=setup)  # the third run passes that email over
        self.first_ok(result)
        self.assertFalse(world.dead)
        self.check_backup(mb, self.all_ids(mb), no_eml={"E04"})
        self.assertEqual(self.problems().count("Outlook stopped while it had the archived copy of an email open"), 2)

    def test_sent_stays_sent_after_its_data_file_is_removed(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        pst = mb.add_store("Archive 2018", "S2")
        psent = pst.add("Sent Items", "sent")
        psent.items.append(fo.email_data("P03", "Old offer", sender=("Me", "old-alias@example.com"), received=None,
                                         sent=dt.datetime(2018, 6, 2, 8, 0, 0)))
        self.first_ok(self.run_export(mb)[0])
        self.first_ok(self.run_export(mb, start=pst)[0])
        pst.removed = True                            # the data file is closed in Outlook
        self.new_email(mb, "N01", "Arrived later", 20)    # so the portfolios are written again
        self.first_ok(self.run_export(mb)[0])
        rows = self.check_backup(mb, self.all_ids(mb) | {"P03"})
        items = {it["EntryID"]: (f, it) for f, it in mb.all_items()}
        self.assertEqual({r["EntryID"]: self.entry_name(r, items) for r in rows}["P03"], "2018.06.02 Sent - Old offer")

    def test_eml_that_cannot_be_made_is_tried_twice(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts

        def setup(w):
            w.fail_open_shared.add("Note to self")
        for run in range(3):
            result, world = self.run_export(mb, setup=setup)
            self.first_ok(result)
            self.check_backup(mb, self.all_ids(mb), no_eml={"E04"})
        text = self.problems()
        self.assertEqual(text.count("Its .eml copy could not be made"), 2, text)
        self.assertIn("is not tried again", text)
        self.assertIn("1 email(s) have no .eml copy", self.events())
        # once it is taken out of _System\EmlNotMade.txt (and Outlook can open it), it is made
        os.remove(os.path.join(self.root, "_System", "EmlNotMade.txt"))
        self.first_ok(self.run_export(mb)[0])
        self.check_backup(mb, self.all_ids(mb))

    # ------------------------------------------------------------------ a program that gets stuck
    def cut_short(self, mb, when, setup=None):
        """A run that never gets past the first file operation `when` is true for,
        so the user ends Outlook: what is on disk then is what the next run finds."""
        snap = self.base + "_snap"

        def prepare(w):
            w.crash_when = when
            if setup:
                setup(w)
        result, world = self.run_export(mb, setup=prepare, snapshot=snap)
        self.assertTrue(world.dead, "the run was to be cut short")
        shutil.rmtree(self.base)
        shutil.move(snap, self.base)

    def older_index(self):
        """Makes the index one of an earlier version of the macro: without the emails' own keys."""
        path = os.path.join(self.root, "_System", "EmailIndex.tsv")
        lines = read_file(path)[2:].decode("utf-16-le").split("\r\n")
        with open(path, "wb") as fh:
            fh.write(b"\xff\xfe" + "\r\n".join("\t".join(l.split("\t")[:16]) for l in lines).encode("utf-16-le"))

    def delete_files_of(self, eid):
        r = self.row(eid)
        for rel in (r["Msg"], r["Pdf"], r["Msg"][:-4] + ".eml"):
            os.remove(os.path.join(self.root, rel.replace("\\", "/")))

    def row(self, eid):
        return {r["EntryID"]: r for r in read_index(self.root)}[eid]

    def pdf_text(self, rel):
        import pymupdf
        with pymupdf.open(os.path.join(self.root, rel.replace("\\", "/"))) as doc:
            return "".join(page.get_text() for page in doc)

    def forget_steps(self):
        """Makes the staging folders those of the version before steps were noted."""
        staging = os.path.join(self.root, "_System", "Staging")
        for name in os.listdir(staging):
            path = os.path.join(staging, name, "transaction.txt")
            if os.path.exists(path):
                text = read_file(path)[2:].decode("utf-16-le")
                text = "".join(l for l in text.splitlines(True) if not l.startswith("Step="))
                with open(path, "wb") as fh:
                    fh.write(b"\xff\xfe" + text.encode("utf-16-le"))

    def test_word_stuck_on_an_email_then_outlook_ended(self):
        """The next run makes a simple PDF of that email instead, and never holds up again."""
        for older_version in (False, True):
            with self.subTest(older_version=older_version):
                shutil.rmtree(self.root)
                os.makedirs(self.root)
                mb = self.make_mailbox()
                self.mailbox_accounts = mb.accounts
                n = len(self.all_ids(mb))
                self.cut_short(mb, lambda op: "email.pdf (kind 1) Note to self" in op)
                if older_version:
                    self.forget_steps()
                result, world = self.run_export(mb)
                self.assertEqual(self.first_ok(result)[2], 0)
                self.check_backup(mb, self.all_ids(mb), statuses={"E04": "Partial", "E01": "Success", "E05": "Success"})
                self.assertFalse(any("(kind 1) Note to self" in op for op in world.op_log), "tried in full again")
                r = self.row("E04")
                self.assertIn("shows only the text (Word got stuck on the full version in an earlier run)", r["Problems"])
                self.assertIn("Note to self (kind 6)", self.pdf_text(r["Pdf"]))
                self.assertIn("The last run ended while Word was making the PDF of this email" +
                              ("" if older_version else ' "Note to self"'), self.problems())
                self.assertIn(" - all of them", self.summary(world))
                before = read_index(self.root)                # and so it stays
                result, world = self.run_export(mb)
                self.assertEqual(self.first_ok(result)[:2], [0, n])
                self.assertEqual(read_index(self.root), before)

    def test_word_stuck_on_the_simple_pdf_too(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        n = len(self.all_ids(mb))
        self.cut_short(mb, lambda op: "email.pdf (kind 1) Note to self" in op)
        self.cut_short(mb, lambda op: "email.pdf (kind 6) Note to self" in op)
        for run in range(2):
            result, world = self.run_export(mb)
            self.assertFalse(any("Convert email.pdf" in op and "Note to self" in op for op in world.op_log))
            self.check_backup(mb, self.all_ids(mb), statuses={"E04": "OriginalOnly", "E05": "Success"})
            self.assertEqual(self.row("E04")["Pdf"], "")
            self.assertIn("2nd attempt", self.row("E04")["Problems"])
        self.assertEqual(self.first_ok(result)[:2], [0, n], "it was made again")

    def test_attachment_that_gets_excel_stuck(self):
        for older_version in (False, True):
            with self.subTest(older_version=older_version):
                shutil.rmtree(self.root)
                os.makedirs(self.root)
                mb = self.make_mailbox()
                self.mailbox_accounts = mb.accounts
                self.cut_short(mb, lambda op: "001.xlsx.pdf (kind 4) Budget for Q2" in op)
                if older_version:
                    self.forget_steps()
                result, world = self.run_export(mb)
                self.first_ok(result)
                self.check_backup(mb, self.all_ids(mb), statuses={"E01": "Partial", "E08": "Success"})
                r = self.row("E01")
                self.assertIn("Budget for Q2 (kind 1)", self.pdf_text(r["Pdf"]), "its own PDF is the full one")
                self.assertEqual(r["AttPdfs"], "|", "no PDF copy of the workbook")
                self.assertIn("as an earlier run got stuck on it (the original is kept): Budget.xlsx", r["Problems"])

    def test_outlook_stuck_on_an_email(self):
        """Outlook itself does not come back from an email: tried twice, then passed over."""
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        ids = self.all_ids(mb)
        self.cut_short(mb, lambda op: op.startswith("SaveAs ") and "email.msg (9)" in op)   # (the first email, E01)
        self.assertEqual(read_index(self.root), [])
        self.cut_short(mb, lambda op: op.startswith("SaveAs ") and "email.msg (9)" in op)
        self.assertIn("The last run ended while Outlook was reading and saving the .msg copy", self.problems())
        for run in range(2):
            result, world = self.run_export(mb)
            self.assertEqual(self.first_ok(result)[0], (len(ids) - 1, 0)[run])
            self.assertEqual({r["EntryID"] for r in read_index(self.root)}, ids - {"E01"})
            self.assertIn("NOT in the backup yet: 1 (1 skipped", self.summary(world))
        self.assertIn("Outlook itself got stuck on this email in 2 runs", self.problems())
        staging = os.path.join(self.root, "_System", "Staging")
        for name in os.listdir(staging):                      # as the message says: to have it tried again
            if name.startswith("txn_"):
                shutil.rmtree(os.path.join(staging, name))
        self.assertEqual(self.first_ok(self.run_export(mb)[0])[0], 1)
        self.check_backup(mb, ids)

    def test_outlook_stuck_on_an_attachment(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        for run in range(2):
            self.cut_short(mb, lambda op: op.startswith("SaveAsFile Budget.xlsx"))
        self.first_ok(self.run_export(mb)[0])
        self.check_backup(mb, self.all_ids(mb), failed_atts={"Budget.xlsx"}, statuses={"E01": "Partial"})
        self.assertIn("Attachment not saved: Budget.xlsx (Outlook got stuck on it in 2 runs", self.problems())

    def test_word_stuck_and_ended_while_the_run_goes_on(self):
        """The user ends the stuck Word in the Task Manager: no second try with the full version."""
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts

        def setup(w):
            w.fail_convert[("Note to self", 1)] = 4
        result, world = self.run_export(mb, setup=setup)
        self.first_ok(result)
        self.assertEqual(sum("(kind 1) Note to self" in op for op in world.op_log), 1)
        self.check_backup(mb, self.all_ids(mb), statuses={"E04": "Partial", "E03": "Success", "E05": "Success"})
        self.assertIn("(Word got stuck on the full version and was ended)", self.row("E04")["Problems"])
        self.assertEqual(self.first_ok(self.run_export(mb)[0])[0], 0, "it was made again")

    def test_word_stuck_on_three_emails_in_a_row(self):
        """Then the cause is the PC: simple PDFs for the rest of the run, and full ones in the next."""
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        stuck = {"E03": "Re: Fw: plan / draft? <v2>", "E04": "Note to self", "E05": ""}

        def setup(w):
            for subject in stuck.values():
                w.fail_convert[(subject, 1)] = 4
        result, world = self.run_export(mb, setup=setup)
        self.first_ok(result)
        rows = {r["EntryID"]: r for r in self.check_backup(mb, self.all_ids(mb))}
        simple = {e for e, r in rows.items() if "shows only the text" in r["Problems"]}
        self.assertEqual(simple, self.all_ids(mb) - {"E01", "E02"})
        self.assertIn("so the rest of this run makes simple PDFs", self.problems())
        result, world = self.run_export(mb)
        self.assertEqual(self.first_ok(result)[0], len(simple) - 3)
        rows = {r["EntryID"]: r for r in self.check_backup(mb, self.all_ids(mb))}
        self.assertEqual({e for e, r in rows.items() if "shows only the text" in r["Problems"]}, set(stuck))
        self.assertEqual(self.first_ok(self.run_export(mb)[0])[0], 0)

    def test_email_word_cannot_lay_out(self):
        """Word gives an error: a simple PDF at once, and one more try in the next run."""
        for works_later in (True, False):
            with self.subTest(works_later=works_later):
                shutil.rmtree(self.root)
                os.makedirs(self.root)
                mb = self.make_mailbox()
                self.mailbox_accounts = mb.accounts

                def setup(w):
                    w.fail_convert[("Note to self", 1)] = 1
                self.first_ok(self.run_export(mb, setup=setup)[0])
                self.check_backup(mb, self.all_ids(mb), statuses={"E04": "Partial"})
                self.assertIn("(Word could not make the full version); the .msg copy has the original look. It is "
                              "tried once more in the next run.", self.row("E04")["Problems"])
                result, world = self.run_export(mb, setup=None if works_later else setup)
                self.assertEqual(self.first_ok(result)[0], 1)
                self.check_backup(mb, self.all_ids(mb), statuses={"E04": "Success" if works_later else "Partial"})
                if not works_later:
                    self.assertIn("2nd attempt - still only the text", self.row("E04")["Problems"])
                    self.assertNotIn("tried once more", self.row("E04")["Problems"])
                self.assertEqual(self.first_ok(self.run_export(mb, setup=setup)[0])[0], 0, "made a third time")

    # ------------------------------------------------------------------ the mailbox changes during a run
    def test_emails_moved_and_deleted_during_a_run(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        inbox = self.store_root.children[0]
        client = inbox.children[0]
        later = inbox.add("Later")

        def on_open(w, eid):                                  # at the first email opened, after all were listed
            if any(it["EntryID"] == "E07" for it in client.items):
                moved = next(it for it in client.items if it["EntryID"] == "E07")
                client.items.remove(moved)
                moved["EntryID"] = "E07-moved"                # (a move gives an email another EntryID)
                later.items.append(moved)
                inbox.items[:] = [it for it in inbox.items if it["EntryID"] != "E05"]   # deleted

        def setup(w):
            w.on_open = on_open
        result, world = self.run_export(mb, setup=setup)
        self.first_ok(result)
        self.check_backup(mb, self.all_ids(mb) - {"E07-moved"})
        self.assertIn("NOT in the backup yet: 2 (2 moved or deleted in Outlook during the run)", self.summary(world))
        self.assertNotIn("| ERROR |", self.problems())
        self.assertEqual(self.first_ok(self.run_export(mb)[0])[0], 1)
        self.check_backup(mb, self.all_ids(mb))

    def test_folder_whose_emails_all_changed_during_a_run(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        big = self.store_root.children[0].add("Big")
        for i in range(40):
            self.new_email(mb, "B%02d" % i, "Number %d" % i, 10 + i, folder=big)

        def on_open(w, eid):
            for it in big.items:
                if not it["EntryID"].endswith("-new"):
                    it["EntryID"] += "-new"
        result, world = self.run_export(mb, setup=lambda w: setattr(w, "on_open", on_open))
        self.assertEqual(self.first_ok(result)[0], len(self.all_ids(mb)))
        self.check_backup(mb, self.all_ids(mb))
        self.assertIn("so the folder is listed again", self.events())
        self.assertNotIn("| ERROR |", self.problems())
        self.assertNotIn("could not be opened", self.problems())
        shown = [p for p in world.progress if p[0].startswith("Step 2 of 5")]
        self.assertTrue(all(0 <= p[1] <= 100 for p in shown), shown)

    def test_emails_that_cannot_be_opened_by_their_ids(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        for i in range(30):
            self.new_email(mb, "B%02d" % i, "Number %d" % i, 10 + i)
        result, world = self.run_export(mb, setup=lambda w: w.fail_open_item.add("*"))
        self.assertEqual(self.first_ok(result)[0], len(self.all_ids(mb)))
        self.assertIn("going through it item by item", self.events())
        self.check_backup(mb, self.all_ids(mb))
        # one email that cannot be opened is an error, and does not hold up the rest
        self.new_email(mb, "N01", "Damaged", 60)
        self.new_email(mb, "N02", "Fine", 61)
        result, world = self.run_export(mb, setup=lambda w: w.fail_open_item.add("N01"))
        self.assertEqual(self.first_ok(result)[0], 1)
        self.check_backup(mb, self.all_ids(mb) - {"N01"})
        self.assertIn("NOT in the backup yet: 1 (1 could not be opened)", self.summary(world))
        self.assertIn("could not be opened (", self.problems())

    def test_table_ids_that_differ_from_the_emails_own(self):
        """Some mail stores list emails under other (short-term) IDs than the emails give themselves."""
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        n = len(self.all_ids(mb))
        self.assertEqual(self.first_ok(self.run_export(mb, setup=lambda w: setattr(w, "short_ids", True))[0])[:2], [n, 0])
        self.check_backup(mb, self.all_ids(mb))
        self.assertEqual(self.first_ok(self.run_export(mb, setup=lambda w: setattr(w, "short_ids", True))[0])[:2], [0, n])
        self.assertEqual(self.events().count("lists its emails under temporary IDs"), 2)    # (once a run)
        self.check_backup(mb, self.all_ids(mb))

    # ------------------------------------------------------------------ the progress window
    def test_percentage_counts_the_new_emails(self):
        """The test version in a mailbox with many old emails: the percentage is of what there is
        to do, not of the whole mailbox (where it would stay at 0%)."""
        mb = fo.Mailbox(accounts=("me@example.com",))
        me = mb.add_store("me@example.com", "S1")
        inbox = me.add("Inbox", "inbox")
        now = dt.datetime.now().replace(microsecond=0)
        inbox.items += [fo.email_data("OLD%d" % i, "Old %d" % i, received=now - dt.timedelta(days=100 + i))
                        for i in range(300)]
        inbox.items += [fo.email_data("M%d" % i, "New %d" % i, received=now - dt.timedelta(days=1 + i)) for i in range(5)]
        self.store_root = me
        self.mailbox_accounts = mb.accounts
        self.lo.add_module("EmailExtractor", program_source(TEST_CODE))
        try:
            result, world = self.run_export(mb)
            self.assertEqual(self.first_ok(result)[:2], [5, 0])
            self.assertIn("Outside the age limits: 300", self.summary(world))
        finally:
            self.restore()
        shown = [p for p in world.progress if p[0].startswith("Step 2 of 5:  Archiving the new emails")]
        self.assertEqual(sorted({p[1] for p in shown} - {100}), [0, 20, 40, 60, 80])    # (100: only on a busy PC)
        self.assertEqual([p[1] for p in shown], sorted(p[1] for p in shown), "it only goes up")
        self.assertIn("  -  2 of 5 done", " ".join(p[0] for p in shown))
        steps = [p[3] for p in shown]
        self.assertTrue(any(t.startswith("Making the email PDF\x0bStarted at ") and "New 3" in t for t in steps), steps[:9])
        phases = [p[0].split(":")[0] for p in world.progress]
        self.assertEqual(sorted(set(phases) - {"Starting"}), ["Step %d of 5" % i for i in range(1, 6)], set(phases))

    # ------------------------------------------------------------------ Outlook is brought up to date first
    def empty_outbox(self, mb):
        for f in self.store_root.walk():
            if f.kind == "outbox":
                f.items.clear()

    def test_new_mail_is_fetched_first(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        self.first_ok(self.run_export(mb)[0])
        self.assertIn("Mail is waiting in the Outbox, so Outlook is not asked", self.events())   # (it would be sent)
        self.empty_outbox(mb)

        def setup(w):
            w.on_sync = lambda: self.new_email(mb, "N01", "[EXTERNAL] Just in", 20)
        result, world = self.run_export(mb, setup=setup)
        self.assertEqual((world.sync_calls, self.first_ok(result)[0]), (1, 1))
        self.check_backup(mb, self.all_ids(mb))
        self.assertIn("Outlook is up to date (1 more items than at the start)", self.events())
        self.assertIn(" - all of them", self.summary(world))
        self.assertFalse(os.path.exists(os.path.join(self.root, "_System", "SendReceive.txt")))

    def test_outlook_stuck_on_send_receive(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        self.empty_outbox(mb)
        self.cut_short(mb, lambda op: op == "SendAndReceive")
        for run in range(2):                                  # never asked again
            result, world = self.run_export(mb)
            self.first_ok(result)
            self.assertEqual(world.sync_calls, 0)
        self.assertIn("as an earlier run got stuck on that", self.events())
        self.check_backup(mb, self.all_ids(mb))

    def test_outlook_offline(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts

        def setup(w):
            w.offline = True
            w.answers = [("Outlook is offline right now", 2)]
        self.assertEqual(self.run_export(mb, setup=setup)[0], "NOT STARTED")
        self.assertEqual(os.listdir(self.root), [])
        result, world = self.run_export(mb, setup=lambda w: setattr(w, "offline", True))
        self.first_ok(result)
        self.assertEqual(world.sync_calls, 0)
        self.assertIn("Outlook was offline", self.summary(world))
        self.check_backup(mb, self.all_ids(mb))

    def test_email_that_is_not_downloaded_yet_waits(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        result, world = self.run_export(mb, setup=lambda w: w.header_only.add("E03"))
        self.first_ok(result)
        self.check_backup(mb, self.all_ids(mb) - {"E03"})
        self.assertIn("NOT in the backup yet: 1 (1 not downloaded by Outlook yet)", self.summary(world))
        self.assertEqual(self.first_ok(self.run_export(mb)[0])[0], 1)
        self.check_backup(mb, self.all_ids(mb))

    def test_search_folder(self):
        """A search folder shows emails of many folders: each is archived under its own
        one - and those in folders that are left out are neither archived nor counted."""
        for tables in ("works", None):
            with self.subTest(tables=tables):
                shutil.rmtree(self.root)
                os.mkdir(self.root)
                mb = self.make_mailbox()
                self.mailbox_accounts = mb.accounts
                items = {it["EntryID"]: it for _, it in mb.all_items()}
                search = self.store_root.add_search("Large mail", [items[k] for k in ("E01", "JUNK1", "E07", "E09")])
                result, world = self.run_export(mb, start=search, setup=lambda w: setattr(w, "table_mode", tables))
                self.assertEqual(self.first_ok(result)[:3], [3, 0, 0])
                rows = self.check_backup(mb, ["E01", "E07", "E09"])
                self.assertEqual({r["EntryID"]: r["Folder"].split("\\")[1:] for r in rows},
                                 {"E01": ["Inbox"], "E07": ["Inbox", "Client A \u00e9"], "E09": ["Sent Items"]})
                self.assertIn("Emails in the folders you chose: 3\r\nIn the backup: 3 - all of them", self.summary(world))
                # the whole mailbox after that: the three are not archived twice
                self.assertEqual(self.first_ok(self.run_export(mb)[0])[:2], [len(self.all_ids(mb)) - 3, 3])
                self.check_backup(mb, self.all_ids(mb))

    def test_what_is_left_out_is_said(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        result, world = self.run_export(mb)
        self.assertIn("Folders left out: Junk Email (1)", self.summary(world))
        self.assertNotIn("Outlook may not keep it on this PC", self.summary(world))
        self.assertIn("Left out: \\\\me@example.com\\Junk Email (1 items)", self.events())
        # Outlook keeps the last 12 months on the PC: the oldest email is just that old
        now = dt.datetime.now().replace(microsecond=0)
        for months_old, noted in ((12, True), (9, False)):
            with self.subTest(months_old=months_old):
                shutil.rmtree(self.root)
                os.makedirs(self.root)
                mb = fo.Mailbox(accounts=("me@example.com",))
                me = mb.add_store("me@example.com", "S1")
                me.add("Inbox", "inbox").items += [
                    fo.email_data("M1", "Oldest", received=now - dt.timedelta(days=months_old * 30.4)),
                    fo.email_data("M2", "Newest", received=now - dt.timedelta(days=3))]
                self.store_root = me
                result, world = self.run_export(mb, setup=lambda w: setattr(w, "cached", True))
                self.first_ok(result)
                self.assertEqual("Any mail older than 12 months?" in self.summary(world), noted, self.summary(world))

    # ------------------------------------------------------------------ between runs
    def test_new_mail_and_files_deleted_by_hand(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        self.first_ok(self.run_export(mb)[0])
        rows = {r["EntryID"]: r for r in read_index(self.root)}
        # take E03 out: delete its files from Email Files
        r = rows["E03"]
        for rel in [r["Msg"], r["Pdf"], r["Msg"][:-4] + ".eml"]:
            os.remove(os.path.join(self.root, rel.replace("\\", "/")))
        self.new_email(mb, "N01", "Arrived later \u4e2d", 20, attachments=[("new.pdf", make_pdf_bytes("new"))])
        result, world = self.run_export(mb)
        # only the new one; E03 is not archived again
        self.assertEqual(self.first_ok(result)[:2], [1, len(self.all_ids(mb)) - 1])
        self.check_backup(mb, self.all_ids(mb), deleted={"E03"})

    def test_backup_of_an_older_version_gets_eml_copies(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        self.first_ok(self.run_export(mb)[0])
        # as an earlier version left it: no .eml copies, no EML portfolio, the old names
        for d, _, names in os.walk(os.path.join(self.root, "Email Files")):
            for n in names:
                if n.endswith(".eml"):
                    os.remove(os.path.join(d, n))
        os.remove(os.path.join(self.root, "Email Archive (EML).pdf"))
        state = os.path.join(self.root, "_System", "Portfolio.txt")
        text = read_file(state)[2:].decode("utf-16-le")
        text = "".join(l for l in text.splitlines(True) if "(EML)" not in l).replace("/v3", "/v1")
        with open(state, "wb") as fh:
            fh.write(b"\xff\xfe" + text.encode("utf-16-le"))
        before = read_file(os.path.join(self.root, "Email Archive.pdf"))
        result, world = self.run_export(mb)
        n = len(self.all_ids(mb))
        self.assertEqual(self.first_ok(result)[:4], [0, n, 0, n])
        self.assertIn("Making the .eml copies of %d email(s)" % n, self.events())
        self.assertNotEqual(read_file(os.path.join(self.root, "Email Archive.pdf")), before,
                            "the old portfolio is written again with the new names")
        self.check_backup(mb, self.all_ids(mb))

    def test_lost_index_is_not_replaced_by_an_empty_one(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        self.first_ok(self.run_export(mb)[0])
        os.remove(os.path.join(self.root, "_System", "EmailIndex.tsv"))
        result, world = self.run_export(mb)
        self.assertEqual(result, "NOT STARTED")
        self.assertTrue(any("EmailIndex.tsv" in a for a in world.asked), world.asked)

    # ------------------------------------------------------------------ emails moved in Outlook after they were archived
    def backed_up_mailbox(self):
        """The mailbox of make_mailbox, and its backup (made once, then copied for each test)."""
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        cls = type(self)
        if cls.first_backup is None:
            self.first_ok(self.run_export(mb)[0])
            cls.first_backup = tempfile.mkdtemp(prefix="e2e_first_")
            shutil.copytree(self.root, cls.first_backup + "/Backup")
        else:
            shutil.rmtree(self.root)
            shutil.copytree(cls.first_backup + "/Backup", self.root)
        self.inbox, self.sent = self.store_root.children[:2]
        self.client = self.inbox.children[0]
        self.old_problems = self.problems()
        self.assertEqual((self.inbox.name, self.sent.name, self.client.name), ("Inbox", "Sent Items", "Client A \u00e9"))
        return mb

    def check_moves(self, mb, moved, archived=0, no_empty_folders=True, setup=None, start=None, **checks):
        """A run that moves so many emails in the backup and archives so many;
        the next one finds nothing to do."""
        ids = checks.pop("ids", None) or self.all_ids(mb)
        result, world = self.run_export(mb, start=start, setup=setup)
        got = self.first_ok(result)
        self.assertEqual((got[0], got[2], got[4]), (archived, 0, moved), (result, self.events()[-3000:]))
        self.check_backup(mb, ids, **checks)
        if no_empty_folders:
            empty = [d for d, dirs, names in os.walk(os.path.join(self.root, "Email Files")) if not dirs and not names]
            self.assertEqual(empty, [])
        before = snapshot_tree(self.root)
        result, again = self.run_export(mb, start=start, setup=setup)
        got = self.first_ok(result)
        self.assertEqual((got[0], got[2], got[4]), (0, 0, 0), result)
        after = snapshot_tree(self.root)
        self.assertEqual({k for k in set(before) | set(after) if before.get(k) != after.get(k)
                          and not k.startswith(("logs", "_system"))}, set(), "the second run changed something")
        self.check_backup(mb, ids, **checks)
        return world

    def test_moved_emails_in_a_microsoft_365_mailbox(self):
        """A moved email gets a new ID there: it is recognised, and its files move; nothing is
        archived or converted again."""
        for how in ("tables", "one by one", "temporary IDs"):
            with self.subTest(how=how):
                mb = self.backed_up_mailbox()
                deep = self.inbox.add("Projects").add("2019")
                mb.move("E01", deep, "E01m")                      # with attachments
                mb.move("E02", self.client, "E02m")
                mb.move("E07", self.inbox, "E07m")
                mb.move("E12", deep, "E12m")

                def setup(w):
                    w.table_mode = None if how == "one by one" else "works"
                    w.short_ids = how == "temporary IDs"
                world = self.check_moves(mb, 4, setup=setup)
                self.assertEqual(world.convert_calls, 0)
                self.assertFalse(any(op.startswith("SaveAs ") for op in world.op_log), "nothing is archived again")
                self.assertIn("Moved to other folders, as in Outlook: 4", self.summary(world))
                self.assertIn(" - all of them", self.summary(world))
                self.assertIn("Moved, as in Outlook, from me@example.com\\Inbox to me@example.com\\Inbox\\Projects\\2019",
                              self.events())
                self.assertEqual(self.problems(), self.old_problems)

    def test_moved_emails_that_keep_their_ids(self):
        """So it is in a data file (.pst), and when a folder is renamed."""
        for how in ("tables", "one by one"):
            with self.subTest(how=how):
                mb = self.backed_up_mailbox()
                mb.move("E01", self.client)
                mb.move("E03", self.inbox.add("Done"))
                self.client.name = "Client B"                     # (E07 and E08 are in it)
                world = self.check_moves(mb, 4, setup=lambda w: setattr(w, "table_mode", "works" if how == "tables" else None))
                self.assertEqual(world.convert_calls, 0)
                self.assertFalse(os.path.exists(os.path.join(self.root, "Email Files/me@example.com/Inbox/Client A \u00e9")))
                self.assertEqual(self.problems(), self.old_problems)

    def test_folders_moved_and_renamed_with_new_ids(self):
        """A whole folder dragged into another one, in a Microsoft 365 mailbox."""
        mb = self.backed_up_mailbox()
        clients = self.store_root.add("Clients")
        self.inbox.children.remove(self.client)
        clients.children.append(self.client)
        self.client.parent = clients
        self.client.name = "A: the first / best?"
        for it in self.client.items:
            it["EntryID"] += "m"
        self.check_moves(mb, 2)

    def test_copied_email_is_archived_as_a_copy(self):
        mb = self.backed_up_mailbox()
        mb.copy("E03", self.client, "E03c")
        self.check_moves(mb, 0, archived=1)
        # the copy moves, and the original goes where the copy was: nobody can tell the two apart, so the files
        # that are there already stay, and the others move.  Then both are in one folder (the same name, so " (2)")
        done = self.inbox.add("Done")
        mb.move("E03c", done, "E03d")
        mb.move("E03", self.client, "E03n")
        self.check_moves(mb, 1)
        mb.move("E03n", done, "E03o")
        self.check_moves(mb, 1)
        self.assertEqual(sorted(re.sub(r".* - Re Fw plan draft v2", "", self.row(k)["Msg"]) for k in ("E03d", "E03o")),
                         [" (2).msg", ".msg"])

    def test_deleted_emails_stay_where_they_are_in_the_backup(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        inbox = self.store_root.children[0]
        client = inbox.children[0]
        bin_ = self.store_root.add("Deleted Items", "deleted")
        self.new_email(mb, "D01", "Deleted before the first run", 12, folder=bin_)
        self.first_ok(self.run_export(mb)[0])
        before = {k: self.row(k)["Msg"] for k in ("E01", "E07", "E02")}
        mb.move("E01", bin_, "E01d")
        mb.move("E07", bin_)                                      # (a data file: the same ID)
        mb.move("E02", bin_.add("A deleted folder"), "E02d")
        stay = {"E01d": self.path_of(inbox), "E02d": self.path_of(inbox), "E07": self.path_of(client)}
        world = self.check_moves(mb, 0, folders=stay)
        self.assertEqual([self.row(k)["Msg"] for k in ("E01d", "E07", "E02d")], [before[k] for k in ("E01", "E07", "E02")])
        self.assertIn("In Deleted Items now, so they stay in their folders in the backup: 2.", self.events())
        self.assertNotIn("Moved to other folders", self.summary(world))
        # taken out of there again: back in the same folder, or in another one
        mb.move("E01d", client, "E01r")
        mb.move("E07", client)
        mb.move("E02d", inbox, "E02r")
        mb.move("D01", inbox, "D01r")
        self.check_moves(mb, 2)

    def test_mailbox_with_another_name_moves_nothing(self):
        mb = self.backed_up_mailbox()
        old = {it["EntryID"]: self.path_of(f) for f, it in mb.all_items()}
        self.store_root.name = "Renamed mailbox"
        self.new_email(mb, "N01", "Under the new name", 20)
        self.check_moves(mb, 0, archived=1, folders=old)

    def test_emails_moved_to_and_from_a_data_file(self):
        mb = self.backed_up_mailbox()
        pst = mb.add_store("Archive 2018", "S2")
        pin = pst.add("Inbox", "inbox")
        pst.add("Sent Items", "sent")
        old = pin.add("Old clients")
        pin.items.append(fo.email_data("P01", "From a client", received=dt.datetime(2018, 6, 1, 8, 0, 0)))
        self.first_ok(self.run_export(mb, start=pst)[0])
        mb.move("E08", old, "P-E08")
        mb.move("P01", self.client, "E-P01")
        both = self.expected_ids(mb)
        result, world = self.run_export(mb, start=pst)            # each run sees one of them
        self.assertEqual(self.first_ok(result)[::4], [0, 1])
        self.check_moves(mb, 1, ids=both)
        # the data file is closed: is an email that looks the same a copy?  It cannot be told, so it is archived too.
        it = mb.move("P-E08", self.client, "E08again")
        gone = {"P-E08": (old, dict(it, EntryID="P-E08"))}
        pst.removed = True
        self.check_moves(mb, 0, archived=1, ids=both | {"E08again"}, gone=gone)

    def test_sent_email_that_leaves_sent_items_stays_sent(self):
        mb = self.backed_up_mailbox()
        mb.move("E09", self.client, "E09m")                       # sent from an address of this Outlook
        mb.move("E10", self.client, "E10m")                       # ... and from another one
        self.still_sent = {"E10m"}
        self.check_moves(mb, 2)
        self.new_email(mb, "N01", "So that the portfolios are written again", 20)
        self.check_moves(mb, 0, archived=1)
        mb.move("E10m", self.inbox, "E10n")
        self.still_sent = {"E10n"}
        self.check_moves(mb, 1)

    def test_how_a_moved_email_is_recognised(self):
        """By what the index notes of it - or, for an email an earlier version archived, by its .msg copy."""
        for older in (False, True):
            with self.subTest(older_version=older):
                mb = self.backed_up_mailbox()
                has = {"K0": ("key",), "K1": ("id",), "K2": ("key", "id"), "T0": ("id",), "T1": ("key", "id"), "T2": ("key",),
                       "T3": ()}
                for n, (k, what) in enumerate(has.items()):
                    it = self.new_email(mb, k, "Automatic report", 30 + n)
                    it["SearchKey"], it["MessageID"] = it["SearchKey"] if "key" in what else "", \
                        it["MessageID"] if "id" in what else ""
                self.first_ok(self.run_export(mb)[0])
                if older:
                    self.older_index()
                # by its key alone, its message ID alone (its key could be another one now), or both
                gone = {}
                mb.move("K0", self.client, "K0m")
                mb.move("K1", self.client, "K1m")["SearchKey"] = "4B31"
                mb.move("K2", self.client, "K2m")
                # not the same email, or it cannot be told: another message ID - even if the key is the same -
                # another key, or nothing to go by although all the rest is the same
                for k, change in (("T0", {"MessageID": "<another@mail.example.com>"}),
                                  ("T1", {"MessageID": "<another@mail.example.com>"}),
                                  ("T2", {"SearchKey": "5432"}), ("T3", {})):
                    it = next(it for it in self.inbox.items if it["EntryID"] == k)
                    gone[k] = (self.inbox, dict(it))
                    self.inbox.items.remove(it)
                    self.client.items.append(dict(it, EntryID=k + "new", **change))
                result, world = self.run_export(mb)
                self.assertEqual(self.first_ok(result)[::4], [4, 3])
                opened = [op for op in world.op_log if op.startswith("CopyFile") and op.endswith("email.msg")]
                self.assertEqual(len(opened), 4 + (7 if older else 1), opened)       # (4: to make the .eml copies)
                next(it for it in self.client.items if it["EntryID"] == "K1m")["SearchKey"] = ""   # (as in its .msg copy)
                self.check_backup(mb, self.all_ids(mb) | set(gone), gone=gone)
                self.assertEqual(self.first_ok(self.run_export(mb)[0])[::4], [0, 0])

    def test_folder_lists_with_dates_a_second_off(self):
        """(Outlook could round a time in a folder's list.)  Emails a second apart stay apart."""
        mb = self.backed_up_mailbox()
        self.new_email(mb, "A1", "Automatic report", 30)["MessageID"] = ""
        self.new_email(mb, "A2", "Automatic report", 30)["MessageID"] = ""
        second = next(it for _, it in mb.all_items() if it["EntryID"] == "A2")
        second["ReceivedTime"] = (dt.datetime.fromisoformat(second["ReceivedTime"]) + dt.timedelta(seconds=1)).isoformat()
        for off in (-1, 0.6, 1):
            with self.subTest(off=off):
                shutil.rmtree(self.root)
                shutil.copytree(self.first_backup + "/Backup", self.root)
                box = copy.deepcopy(mb)
                self.store_root = box.stores[0]
                client = self.store_root.children[0].children[0]
                self.assertEqual(self.first_ok(self.run_export(box)[0])[0], 2)
                for k in ("E01", "E09", "A1", "A2"):
                    box.move(k, client, k + "m")
                self.check_moves(box, 4, setup=lambda w: setattr(w, "list_dates_off", off))

    def test_old_id_that_still_opens_a_moved_email(self):
        """Then the email it opens is the moved one, not a second one."""
        mb = self.backed_up_mailbox()
        mb.move("E01", self.client, "E01m", old_id_opens=True)
        mb.move("E07", self.inbox, "E07m", old_id_opens=True)
        mb.copy("E03", self.client, "E03c")
        self.check_moves(mb, 2, archived=1)

    def test_copy_that_gets_the_name_of_a_moved_email(self):
        """An email moves out of a folder, and a copy of it is archived there under the name that is
        free then: if the moves are undone, the copy's files must not be taken for its own."""
        for tables in ("works", None):
            for cut in ("crash", "index"):
                with self.subTest(tables=tables, cut=cut):
                    mb = self.backed_up_mailbox()
                    was = {it["EntryID"]: (f, dict(it)) for f, it in mb.all_items()}
                    mb.copy("E07", self.client, "E07c")
                    mb.move("E07", self.inbox, "E07m")            # (the Inbox is listed before the folder in it)
                    mode = lambda w: setattr(w, "table_mode", tables)
                    if cut == "crash":
                        self.cut_short(mb, lambda op: op.startswith("Write EmailIndex.tsv.new"), setup=mode)
                    else:
                        def setup(w):
                            mode(w)
                            w.fail_move = lambda src, dst: dst.endswith(".old")
                        self.first_ok(self.run_export(mb, setup=setup)[0])
                        self.check_backup(mb, self.all_ids(mb) - {"E07m"} | {"E07"}, gone={"E07": was["E07"]})
                    result, world = self.run_export(mb, setup=mode)
                    self.assertEqual(self.first_ok(result)[::4], [int(cut == "crash"), 1])
                    self.check_backup(mb, self.all_ids(mb))
                    self.check_moves(mb, 0, setup=mode)

    def test_name_whose_files_are_still_to_be_put_back(self):
        """Files of a move that was cut short cannot be put back yet: no new email gets their name."""
        mb = self.backed_up_mailbox()
        was = {it["EntryID"]: (f, dict(it)) for f, it in mb.all_items()}
        mb.move("E07", self.inbox, "E07m")
        self.cut_short(mb, lambda op: op.startswith("Write EmailIndex.tsv.new"))
        other = mb.copy("E07m", self.client, "N07")               # another email of that second, sender and subject
        other.update(MessageID="<n07@mail.example.com>", SearchKey="4E3037", Body="another text")
        fail = lambda src, dst: "Weekly report" in src
        result, world = self.run_export(mb, setup=lambda w: setattr(w, "fail_move", fail))
        self.assertEqual(self.first_ok(result)[::4], [1, 0])
        self.assertIn("could not all be undone yet", self.problems())
        self.assertIn("Weekly report (2).msg", self.row("N07")["Msg"])
        self.assertEqual(len({r["Msg"].lower() for r in read_index(self.root)}), len(read_index(self.root)))
        self.check_moves(mb, 1)

    def test_two_different_emails_that_look_the_same(self):
        """(Automatic reports, say.)  One is in the backup and gone from Outlook; the other one, of the same
        second, sender, recipients and subject, is new.  It must not pass for the first one, whatever is
        known about that."""
        for how, older in ((how, older) for how in ("other keys", "encrypted", "no keys", "cannot be opened", "deleted by hand")
                           for older in (False, True)):
            with self.subTest(how=how, older_version=older):
                mb = self.backed_up_mailbox()
                kw = {"message_class": "IPM.Note.SMIME"} if how == "encrypted" else {}
                first = self.new_email(mb, "R1", "Automatic report", 30, body="Report of plant A", **kw)
                other = self.new_email(mb, "R2", "Automatic report", 30, folder=self.client, body="Report of plant B", **kw)
                if how in ("other keys", "no keys"):
                    first["MessageID"] = other["MessageID"] = ""
                if how == "no keys":
                    first["SearchKey"] = other["SearchKey"] = ""
                self.assertEqual(self.first_ok(self.run_export(mb, start=self.inbox, recurse=False)[0])[0], 1)
                if older:
                    self.older_index()
                if how == "deleted by hand":
                    self.delete_files_of("R1")
                self.inbox.items.remove(first)
                fail = {"Automatic report"} if how == "cannot be opened" else set()
                result, world = self.run_export(mb, setup=lambda w: w.fail_open_shared.update(fail))
                self.assertEqual(self.first_ok(result)[::4], [1, 0])
                self.first_ok(self.run_export(mb)[0])             # (its .eml, if that could not be made)
                self.check_backup(mb, self.all_ids(mb) | {"R1"}, gone={"R1": (self.inbox, first)},
                                  no_eml={"R1", "R2"} if kw else (), deleted={"R1"} if how == "deleted by hand" else ())

    def test_name_of_an_email_whose_files_were_deleted_by_hand(self):
        """The index still has that name, so no other email gets it: one would take the other's files along."""
        for new_ids in (False, True):
            with self.subTest(new_ids=new_ids):
                mb = self.backed_up_mailbox()
                self.new_email(mb, "A1", "Order confirmation", 30, body="Order 1")
                self.new_email(mb, "A2", "Order confirmation", 30, body="Order 2")
                self.first_ok(self.run_export(mb)[0])
                self.delete_files_of("A1")
                self.new_email(mb, "A3", "Order confirmation", 30, body="Order 3")
                self.check_moves(mb, 0, archived=1, deleted={"A1"})
                here = "A2"
                for folder, new in ((self.client, "A2m"), (self.inbox, "A2n")):       # there and back again
                    mb.move(here, folder, new if new_ids else None)
                    here = new if new_ids else here
                    self.check_moves(mb, 1, deleted={"A1"})
                mb.move("A1", self.client, "A1m" if new_ids else None)
                self.check_moves(mb, 1, deleted={"A1m" if new_ids else "A1"})

    def test_journal_of_moves_that_cannot_be_read(self):
        """A crash while an email's files moved, and then a run that cannot see what was moved: an email
        that is archived in that run does not get the name the index still has for the first one."""
        for new_id in (None, "E07m"):
            with self.subTest(new_id=new_id):
                mb = self.backed_up_mailbox()
                mb.move("E07", self.inbox, new_id)
                self.cut_short(mb, lambda op: op.startswith("Write EmailIndex.tsv.new"))
                other = mb.copy(new_id or "E07", self.client, "N07")
                other.update(MessageID="<n07@mail.example.com>", SearchKey="4E3037", Body="another text")
                result, world = self.run_export(mb, setup=lambda w: w.unreadable.add("MovesInProgress.txt"))
                self.assertEqual(self.first_ok(result)[::4], [1, 0])
                self.assertIn("could not all be undone yet", self.problems())
                self.check_moves(mb, 1)

    def test_journal_of_moves_that_cannot_be_deleted(self):
        """No more emails are moved then: a later crash must not undo what the index has already."""
        mb = self.backed_up_mailbox()
        for k in ("E01", "E02", "E03", "E07"):
            mb.move(k, self.inbox if k == "E07" else self.client, k + "m")
        self.reload([("MOVES_PER_PASS As Long = 500 ", "MOVES_PER_PASS As Long = 2 ")])
        try:
            held = lambda w: setattr(w, "fail_delete", lambda p: p.endswith("MovesInProgress.txt"))
            result, world = self.run_export(mb, setup=held)
            self.assertEqual(self.first_ok(result)[::4], [0, 2])
            self.assertIn("MovesInProgress.txt could not be deleted", self.problems())
            result, world = self.run_export(mb, setup=held)       # (still not: nothing moves)
            self.assertEqual(self.first_ok(result)[::4], [0, 0])
            self.check_moves(mb, 2)
        finally:
            self.restore()

    def test_copy_of_an_email_whose_files_cannot_move_yet(self):
        """An archived email was moved and copied, and its files cannot move in this run: the one of the
        two that is not in the backup is archived all the same."""
        for tables, copy_first, stuck in ((t, c, s) for t in ("works", None) for c in (False, True) for s in (False, True)):
            with self.subTest(tables=tables, copy_first=copy_first, stuck=stuck):
                mb = self.backed_up_mailbox()
                was = {it["EntryID"]: (f, dict(it)) for f, it in mb.all_items()}
                done = self.inbox.add("Done")
                if stuck:                                         # (a move cut short before cannot be undone)
                    mb.move("E01", self.client, "E01m")
                    self.cut_short(mb, lambda op: op.startswith("Write EmailIndex.tsv.new"))
                mb.copy("E07", self.inbox if copy_first else done, "E07c")
                mb.move("E07", done if copy_first else self.inbox, "E07m")
                pdf = os.path.join(self.root, self.row("E07")["Pdf"].replace("\\", "/")).lower()

                def setup(w):
                    w.table_mode = tables
                    if stuck:
                        w.fail_move = lambda src, dst: "Budget for Q2" in src
                    else:
                        w.locked.add(pdf)
                result, world = self.run_export(mb, setup=setup)
                self.assertEqual(self.first_ok(result)[::4], [1, 0])
                self.assertIn(" - all of them", self.summary(world))
                if not stuck:
                    met_first = "E07c" if copy_first else "E07m"
                    self.check_backup(mb, self.all_ids(mb) - {met_first} | {"E07"}, gone={"E07": was["E07"]})
                self.check_moves(mb, 2 if stuck else 1, setup=lambda w: setattr(w, "table_mode", tables))

    def test_email_that_does_not_tell_its_folder(self):
        """It is looked at one by one, in a second mailbox, and may be an archived one: it is found again there."""
        mb = self.backed_up_mailbox()
        pst = mb.add_store("Archive 2018", "S2")
        old = pst.add("Old mail")
        mb.copy("E07", old, "P07")
        mb.copy("E08", old, "P08")

        def setup(w):
            w.table_mode = None
            w.no_parent |= {"P07", "P08"}
        result, world = self.run_export(mb, start=pst, setup=setup)
        self.assertEqual(self.first_ok(result)[::4], [2, 0])
        self.check_backup(mb, self.expected_ids(mb))

    def test_unfinished_eml_file_does_not_stay_behind(self):
        """An .eml copy is put in place under another name first.  One that never got its real name goes,
        also when its email is moved in Outlook before the next run."""
        for crash in (False, True):
            with self.subTest(crash=crash):
                mb = self.backed_up_mailbox()
                self.new_email(mb, "N01", "Its copy is cut short", 20)
                if crash:
                    self.cut_short(mb, lambda op: op.startswith("MoveFile") and op.endswith("cut short.eml"))
                    self.assertTrue([f for f in snapshot_tree(self.root) if f.endswith(".em_")])
                else:
                    world = self.run_export(mb, setup=lambda w: setattr(w, "fail_move", lambda s, d: d.endswith(".eml")))[1]
                    self.assertIn(".eml copies made: 0  (1 could not be made)", self.summary(world))
                    self.assertEqual([f for f in snapshot_tree(self.root) if f.endswith(".em_")], [])
                mb.move("N01", self.client, "N01m")
                self.check_moves(mb, 1)

    def test_mailbox_whose_emails_all_get_new_ids(self):
        """(It was moved to another server, say.)  Nothing is archived again, and nothing moves - not even
        the two copies of one email, although each could be the other."""
        mb = self.backed_up_mailbox()
        mb.copy("E07", self.inbox, "E07i")                        # (the Inbox is looked at first, and has the later row)
        self.first_ok(self.run_export(mb)[0])
        before = {r["Msg"] for r in read_index(self.root)}
        for tables in ("works", None):
            with self.subTest(tables=tables):
                for _, it in mb.all_items():
                    it["EntryID"] = "X" + it["EntryID"]
                self.check_moves(mb, 0, setup=lambda w: setattr(w, "table_mode", tables))
                self.assertEqual({r["Msg"] for r in read_index(self.root)}, before)

    def test_moved_emails_older_than_the_age_limit(self):
        """An archived email is followed whatever its age; one that is not archived stays out."""
        for tables in ("works", None):
            with self.subTest(tables=tables):
                mb = self.backed_up_mailbox()
                old = self.path_of(self.inbox)
                mb.move("E01", self.client, "E01m")
                mb.move("E03", self.client)
                mb.move("E12", self.client, "E12m")
                mb.copy("E04", self.client, "E04c")               # (a copy that is too old: not archived)
                self.new_email(mb, "N01", "Too old as well", 20)
                self.reload([("ONLY_NEWER_THAN_DAYS As Long = 0 ", "ONLY_NEWER_THAN_DAYS As Long = 31 ")])
                try:
                    world = self.check_moves(mb, 3, ids=self.all_ids(mb) - {"E04c", "N01"},
                                             setup=lambda w: setattr(w, "table_mode", tables))
                    self.assertIn("Outside the age limits: 2", self.summary(world))
                    self.assertIn("In the backup: 12", self.summary(world))
                finally:
                    self.restore()

    def test_following_moves_switched_off(self):
        mb = self.backed_up_mailbox()
        old = mb.move("E01", self.client, "E01m")
        mb.move("E03", self.client)
        self.reload([("FOLLOW_MOVED_EMAILS As Boolean = True ", "FOLLOW_MOVED_EMAILS As Boolean = False ")])
        try:
            self.check_moves(mb, 0, archived=1, ids=self.all_ids(mb) | {"E01"}, folders={"E03": self.path_of(self.inbox)},
                             gone={"E01": (self.inbox, dict(old, EntryID="E01"))})
        finally:
            self.restore()

    def test_moved_email_whose_files_were_deleted_by_hand(self):
        """It is not archived again - unless an earlier version archived it: then nothing tells it from others."""
        for older in (False, True):
            with self.subTest(older_version=older):
                mb = self.backed_up_mailbox()
                if older:
                    self.older_index()
                was = next(dict(it) for it in self.inbox.items if it["EntryID"] == "E03")
                self.delete_files_of("E03")
                mb.move("E03", self.client, "E03m")
                if older:
                    self.check_moves(mb, 0, archived=1, ids=self.all_ids(mb) | {"E03"}, deleted={"E03"},
                                     gone={"E03": (self.inbox, was)})
                else:
                    self.check_moves(mb, 1, deleted={"E03m"})

    def test_moved_email_with_a_file_in_use(self):
        mb = self.backed_up_mailbox()
        was = {it["EntryID"]: (f, dict(it)) for f, it in mb.all_items()}
        mb.move("E01", self.client, "E01m")
        mb.move("E02", self.client, "E02m")
        att = os.path.join(self.root, self.row("E01")["AttFiles"].split("|")[0].replace("\\", "/"))
        result, world = self.run_export(mb, setup=lambda w: w.locked.add(att.lower()))
        self.assertEqual(self.first_ok(result)[::4], [0, 1])
        self.assertIn("its files could not be moved there yet", self.problems())
        self.assertIn(" - all of them", self.summary(world))
        self.check_backup(mb, self.all_ids(mb) - {"E01m"} | {"E01"}, gone={"E01": was["E01"]})
        self.check_moves(mb, 1)

    def test_files_that_cannot_be_put_back_at_once(self):
        """A move fails half-way and so does undoing it: the next run puts things right."""
        mb = self.backed_up_mailbox()
        mb.move("E01", self.client, "E01m")
        mb.move("E02", self.client, "E02m")
        mb.move("E03", self.client)
        self.new_email(mb, "N01", "New mail is archived all the same", 20)

        def fail(src, dst):                                       # the .eml cannot move, nor the .msg back
            return src.endswith("Budget for Q2.eml") or (src.endswith("Budget for Q2.msg") and "Client A" in src)
        for run in range(2):
            result, world = self.run_export(mb, setup=lambda w: setattr(w, "fail_move", fail))
            self.assertEqual(self.first_ok(result)[::4], [1 - run, 0])
            self.assertTrue(os.path.exists(os.path.join(self.root, "_System", "MovesInProgress.txt")))
            self.assertIn("  could not all be undone yet" if run else "which also puts back those already moved",
                          "  " + re.sub(r"^.*Moves in Email Files that were cut short", " ", self.problems(), flags=re.S)
                          if run else self.problems())
        self.check_moves(mb, 3)

    def test_index_that_cannot_be_written_while_emails_move(self):
        mb = self.backed_up_mailbox()
        was = {it["EntryID"]: (f, dict(it)) for f, it in mb.all_items()}
        mb.move("E01", self.client, "E01m")
        mb.move("E03", self.client)
        result, world = self.run_export(mb, setup=lambda w: setattr(w, "fail_move", lambda src, dst: dst.endswith(".old")))
        self.assertEqual(self.first_ok(result)[::4], [0, 0])
        self.assertIn("Their files go back, and the next run moves them again.", self.problems())
        self.check_backup(mb, self.all_ids(mb) - {"E01m"} | {"E01"}, gone={"E01": was["E01"]},
                          folders={"E03": self.path_of(self.inbox)})
        self.check_moves(mb, 2)

    def test_moved_to_a_folder_with_a_very_long_path(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        inbox = self.store_root.children[0]
        self.new_email(mb, "L01", "Long names", 20, attachments=[("a" * 90 + ".txt", b"x")])
        self.first_ok(self.run_export(mb)[0])
        before = self.row("L01")["Msg"]
        deep = inbox
        for name in ("Projects of the last ten years and longer", "Contracts with the agencies of the state", "Correspondence"):
            deep = deep.add(name)
        mb.move("L01", deep, "L01m")
        self.check_moves(mb, 1, files_elsewhere={"L01m"})
        self.assertEqual(self.row("L01m")["Msg"], before)
        self.assertIn("as their paths would be too long for Windows in the new folder", self.problems())

    def test_stop_while_emails_are_moved(self):
        mb = self.backed_up_mailbox()
        was = {it["EntryID"]: (f, dict(it)) for f, it in mb.all_items()}
        moved = ["E01", "E02", "E03", "E04", "E05"]
        for k in moved:
            mb.move(k, self.client, k + "m")
        self.new_email(mb, "N01", "New", 20)

        def setup(w):                                             # the window is closed after the second one
            w.stop_when = lambda w: len({op.split(" -> ")[0] for op in w.op_log if op.startswith("MoveFile")
                                         and op.endswith(".msg")}) >= 2
        result, world = self.run_export(mb, setup=setup)
        done = self.first_ok(result)[4]
        self.assertEqual((self.first_ok(result)[0], done), (0, 2))
        ids = {r["EntryID"] for r in read_index(self.root)}
        self.assertEqual(ids, self.all_ids(mb) - {"N01"} - {k + "m" for k in moved[2:]} | set(moved[2:]))
        self.check_backup(mb, ids, gone={k: was[k] for k in moved[2:]})
        self.check_moves(mb, 3, archived=1)

    def test_emails_that_change_places(self):
        """The portfolios follow although the number of emails, and of bytes, in them is the same."""
        mb = self.backed_up_mailbox()
        for a, b in (("m", "n"), ("", "")):
            mb.move("E03" if a == "m" else "E03m", self.client if a == "m" else self.inbox, "E03m" if a == "m" else None)
            mb.move("E07" if a == "m" else "E07m", self.inbox if a == "m" else self.client, "E07m" if a == "m" else None)
            self.check_moves(mb, 2)

    def test_email_made_again_and_moved(self):
        """An email that has no PDF yet is made again in the next run; in the meantime it was moved."""
        for new_id in (None, "E07m"):
            with self.subTest(new_id=new_id):
                shutil.rmtree(self.root)
                os.makedirs(self.root)
                mb = self.make_mailbox()
                self.mailbox_accounts = mb.accounts
                self.first_ok(self.run_export(mb, setup=lambda w: w.fail_convert.update({"Weekly report": 1}))[0])
                mb.move("E07", self.store_root.children[0], new_id)
                here = new_id or "E07"
                result, world = self.run_export(mb)
                if new_id:                                        # moved now, made again in the next run
                    self.check_backup(mb, self.all_ids(mb), statuses={"E07m": "OriginalOnly", "E08": "Success"})
                    self.assertEqual(self.first_ok(result)[::4], [1, 1])
                    self.assertEqual(self.first_ok(self.run_export(mb)[0])[::4], [1, 0])
                else:
                    self.assertEqual(self.first_ok(result)[::4], [2, 0])
                self.check_backup(mb, self.all_ids(mb), statuses={here: "Success", "E08": "Success"})

    def test_email_made_again_in_a_mailbox_with_temporary_ids(self):
        """Its folder's list has it under another ID, so it looks like a moved one - which it can be as well."""
        for new_id in ("stays", None, "E07m"):
            with self.subTest(new_id=new_id):
                shutil.rmtree(self.root)
                os.makedirs(self.root)
                mb = self.make_mailbox()
                self.mailbox_accounts = mb.accounts
                short = lambda w: setattr(w, "short_ids", True)

                def no_pdf(w):
                    short(w)
                    w.fail_convert.update({"Weekly report": 1})
                self.first_ok(self.run_export(mb, setup=no_pdf)[0])
                if new_id != "stays":
                    mb.move("E07", self.store_root.children[0], new_id)
                here = new_id if new_id == "E07m" else "E07"
                for made_again, moved in (((1, 1), (1, 0)) if here == "E07m" else ((2, 0),)):
                    self.assertEqual(self.first_ok(self.run_export(mb, setup=short)[0])[::4], [made_again, moved])
                self.check_backup(mb, self.all_ids(mb), statuses={here: "Success", "E08": "Success"})
                self.check_moves(mb, 0, setup=short)

    def test_name_of_an_email_made_again_is_used_by_another(self):
        """The old files of an email that is made again go; a copy of that email may get their
        names in the same run, and must not go with them - nor after a crash."""
        for moved_there, crash in ((False, False), (True, False), (True, True)):
            with self.subTest(moved_there=moved_there, crash=crash):
                shutil.rmtree(self.root)
                os.makedirs(self.root)
                mb = self.make_mailbox()
                self.mailbox_accounts = mb.accounts
                inbox = self.store_root.children[0]
                client = inbox.children[0]
                if moved_there:
                    mb.copy("E07", inbox, "E07c")
                self.first_ok(self.run_export(mb, setup=lambda w: w.fail_convert.update({("Weekly report", 1): 1}))[0])
                if moved_there:
                    self.assertEqual(self.first_ok(self.run_export(mb, start=inbox, recurse=False)[0])[0], 1)
                    mb.move("E07c", client, "E07d")
                else:
                    mb.copy("E07", client, "E07d")
                    client.items.append(client.items.pop(0))      # (E07 comes last, and its copy after it)
                    client.items.append(client.items.pop(next(i for i, it in enumerate(client.items)
                                                              if it["EntryID"] == "E07d")))
                one_by_one = lambda w: setattr(w, "table_mode", None)     # (E07 is made again, and then the other one moves)
                if crash:
                    self.cut_short(mb, lambda op: op.startswith("Write EmailIndex.tsv.new"), setup=one_by_one)
                result, world = self.run_export(mb, setup=one_by_one)
                self.first_ok(result)
                self.check_backup(mb, self.all_ids(mb), statuses={"E07": "Success"})
                self.first_ok(self.run_export(mb)[0])
                self.check_backup(mb, self.all_ids(mb), statuses={"E07": "Success", "E07d": "Success"})

    def test_portfolio_has_the_eml_copy_of_an_email_made_again(self):
        """Its new .eml copy can be exactly as big as the earlier one, and still not be the same."""
        mb = self.backed_up_mailbox()
        self.new_email(mb, "O1", "Order", 30, body="Order 1")
        self.first_ok(self.run_export(mb)[0])
        self.new_email(mb, "O2", "Order", 30, body="Order 2")
        self.first_ok(self.run_export(mb, setup=lambda w: w.fail_convert.update({("Order", 1): 1}))[0])
        self.assertIn("Order (2).msg", self.row("O2")["Msg"])
        time.sleep(1.1)                                       # (two runs are never in one second)
        self.assertEqual(self.first_ok(self.run_export(mb)[0])[::4], [1, 0])
        self.assertIn("Order (3).msg", self.row("O2")["Msg"])
        self.check_backup(mb, self.all_ids(mb), statuses={"O1": "Success", "O2": "Success"})

    def test_crash_before_the_old_files_of_an_email_made_again_go(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        self.first_ok(self.run_export(mb, setup=lambda w: w.fail_convert.update({"Weekly report": 1}))[0])
        self.cut_short(mb, lambda op: op.startswith("DeleteFile") and op.endswith("Weekly report.msg") and "Email Files" in op)
        self.first_ok(self.run_export(mb)[0])
        self.check_backup(mb, self.all_ids(mb), statuses={"E07": "Success", "E08": "Success"})

    def test_outlook_stuck_on_comparing_an_email(self):
        """(An email that an earlier version archived.)  The next run does not open that .msg copy again, so
        it cannot be told whether it is the same email: it is archived as a new one."""
        mb = self.backed_up_mailbox()
        self.older_index()
        was = next(dict(it) for it in self.inbox.items if it["EntryID"] == "E01")
        mb.move("E01", self.client, "E01m")
        mb.move("E02", self.client, "E02m")
        its_msg = self.row("E01")["Msg"]
        opens = lambda op: op.startswith("CopyFile") and its_msg in op and op.endswith("email.msg")
        self.cut_short(mb, opens)
        world = self.check_moves(mb, 1, archived=1, ids=self.all_ids(mb) | {"E01"}, gone={"E01": (self.inbox, was)})
        self.assertFalse(any(opens(op) for op in world.op_log))
        self.assertIn("Outlook stopped while it had the archived copy of an email open", self.problems())
        self.assertFalse(os.path.exists(os.path.join(self.root, "_System", "EmlNotMade.txt")))

    def test_encrypted_email_that_is_moved_is_not_tried_again(self):
        mb = self.backed_up_mailbox()
        self.new_email(mb, "S01", "Secret", 9, message_class="IPM.Note.SMIME")
        self.first_ok(self.run_export(mb)[0])
        for folder, new_id in ((self.client, "S01m"), (self.inbox, "S01n")):
            mb.move("S01" if new_id == "S01m" else "S01m", folder, new_id)
            self.check_moves(mb, 1, no_eml={new_id})
        self.assertEqual(self.events().count("No .eml copy: the email is encrypted"), 1)

    def test_comparing_that_fails(self):
        """Better twice in the backup than not at all."""
        mb = self.backed_up_mailbox()
        was = {it["EntryID"]: (f, dict(it)) for f, it in mb.all_items()}
        for k in ("E01", "E07", "E03"):
            mb.move(k, self.inbox if k == "E07" else self.client, k + "m")
        for tables in ("works", None):
            for where, instead, twice in (
                    ("        keys = ItemKeys(it) ",
                     '        If StrComp(ownId, "E07m") = 0 Then Err.Raise 5, , "injected"\r\n        keys = ItemKeys(it) ', ["E07"]),
                    ("    ReadIndexLines wanted, byLine, lineOf\r\n", '    Err.Raise 5, , "injected"\r\n', ["E01", "E07", "E03"])):
                with self.subTest(tables=tables, where=where):
                    shutil.rmtree(self.root)
                    shutil.copytree(self.first_backup + "/Backup", self.root)
                    self.reload([(where, instead)])
                    try:
                        result, world = self.run_export(mb, setup=lambda w: setattr(w, "table_mode", tables))
                        self.assertEqual(self.first_ok(result)[::4], [len(twice), 3 - len(twice)])
                        self.assertIn("injected", self.problems())
                        self.check_backup(mb, self.all_ids(mb) | set(twice), gone={k: was[k] for k in twice})
                    finally:
                        self.restore()

    def test_moved_email_seen_through_a_search_folder(self):
        mb = self.backed_up_mailbox()
        it = mb.move("E07", self.inbox, "E07m")
        same = mb.move("E03", self.client)
        search = self.store_root.add_search("Unread", [it, same])
        self.check_moves(mb, 1, start=search, folders={"E03": self.path_of(self.inbox)})
        self.check_moves(mb, 1)                                   # (one that kept its ID: when its folder is looked at)

    def test_crash_at_many_points_while_emails_move(self):
        """The same as above, for a run that finds emails moved in Outlook, with and without new IDs,
        and new mail: in several batches, and in one with the emails looked at one by one."""
        snap = self.base + "_snap"
        keep = self.base + "_keep"
        mb = self.backed_up_mailbox()
        shutil.copytree(self.base, keep)
        self.addCleanup(shutil.rmtree, keep, True)
        mb.move("E01", self.client, "E01m")
        mb.move("E02", self.inbox.add("Done"), "E02m")
        mb.move("E10", self.client, "E10m")
        mb.move("E12", self.store_root.add("Deleted Items", "deleted"), "E12m")
        mb.move("E03", self.client)
        self.client.name = "Client B"
        mb.copy("E04", self.client, "E04c")
        mb.copy("E09", self.sent, "E09c")                         # (it gets the name E09 had)
        mb.move("E09", self.inbox, "E09m")
        self.new_email(mb, "N01", "New", 20, attachments=[("notes.txt", b"hello")])
        self.still_sent = {"E10m"}
        stays = {"E12m": self.path_of(self.inbox)}
        how_many, _, share = os.environ.get("E2E_CRASH_POINTS", "8").partition(":")
        kinds = ["MovesInProgress", "EmailIndex.tsv.new", "SentHints", "email.msg"]
        for tables, per_batch in (("works", 2), (None, 500)):
            self.reload([("MOVES_PER_PASS As Long = 500 ", "MOVES_PER_PASS As Long = %d " % per_batch)])
            try:
                mode = lambda w: setattr(w, "table_mode", tables)
                shutil.rmtree(self.base)
                shutil.copytree(keep, self.base)
                result, world = self.run_export(mb, setup=mode)
                self.assertEqual(self.first_ok(result)[::4], [3, 7])
                self.check_backup(mb, self.all_ids(mb), folders=stays)
                log = list(world.op_log)
                if how_many == "all":
                    points = list(range(1, len(log) + 1))
                else:                                             # (mostly what is about the moves)
                    points = pick_crash_points([op if any(k in op for k in kinds + ["MoveFile"]) else "" for op in log],
                                               int(how_many) if tables else 2, kinds)
                if share:
                    shard, shards = (int(x) for x in share.split("/"))
                    points = points[shard - 1::shards]
                for k in points:
                    for again in (0, 7):                          # (0: the repair runs through; 7: it is cut short as well)
                        if again and (k % 5 or not any("MovesInProgress" in op for op in log[:k])):
                            continue
                        with self.subTest(crash_before=log[k - 1][:120], at=k, again=again, tables=tables):
                            shutil.rmtree(self.base)
                            shutil.copytree(keep, self.base)
                            for crash_at in (k, again):
                                if crash_at:
                                    shutil.rmtree(snap, ignore_errors=True)
                                    result, world = self.run_export(mb, crash_at=crash_at, snapshot=snap, setup=mode)
                                    self.assertTrue(world.dead, "the crash did not happen")
                                    shutil.rmtree(self.base)
                                    shutil.move(snap, self.base)
                            errors_before = self.problems().count("| ERROR |")
                            result, world = self.run_export(mb, setup=mode)
                            self.first_ok(result)
                            self.check_backup(mb, self.all_ids(mb), folders=stays)
                            self.assertEqual(self.problems().count("| ERROR |"), errors_before,
                                             "the repair run reported errors")
            finally:
                self.restore()

    # ------------------------------------------------------------------ more mailboxes, more parts
    def test_second_mailbox_and_sent_detection(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        pst = mb.add_store("Archive 2018", "S2")
        pin = pst.add("Inbox", "inbox")
        psent = pst.add("Sent Items", "sent")
        d = dt.datetime(2018, 6, 1, 8, 0, 0)
        pin.items += [fo.email_data("P01", "From a client", received=d),
                      fo.email_data("P02", "My own note", sender=("Me", "ME@example.com"), received=d)]
        psent.items.append(fo.email_data("P03", "Old offer", sender=("Me", "old-alias@example.com"), received=None,
                                         sent=d + dt.timedelta(days=1)))
        self.first_ok(self.run_export(mb)[0])
        self.first_ok(self.run_export(mb, start=pst)[0])
        rows = self.check_backup(mb, self.all_ids(mb) | {"P01", "P02", "P03"})
        items = {it["EntryID"]: (f, it) for f, it in mb.all_items()}
        names = {r["EntryID"]: self.entry_name(r, items) for r in rows}
        self.assertEqual(names["P01"], "2018.06.01 Received - From a client")
        self.assertEqual(names["P02"], "2018.06.01 Sent - My own note")
        self.assertEqual(names["P03"], "2018.06.02 Sent - Old offer")

    def test_many_parts_and_only_changed_parts_written(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        self.reload([("Private Const MAX_PORTFOLIO_FILES As Long = 5000", "Private Const MAX_PORTFOLIO_FILES As Long = 5")])
        try:
            self.first_ok(self.run_export(mb)[0])
            self.check_backup(mb, self.all_ids(mb))
            parts = sorted(n for n in os.listdir(self.root) if n.endswith(".pdf"))
            self.assertIn("Email Archive - part 3.pdf", parts)
            self.assertIn("Email Archive (EML) - part 2.pdf", parts)
            before = {n: read_file(os.path.join(self.root, n)) for n in parts}
            # a new email (the newest): only the last part of each portfolio changes
            self.new_email(mb, "N01", "Newest", 30)
            self.first_ok(self.run_export(mb)[0])
            self.check_backup(mb, self.all_ids(mb))
            after = {n: read_file(os.path.join(self.root, n)) for n in os.listdir(self.root)
                     if n.endswith(".pdf")}
            changed = sorted(n for n in after if after[n] != before.get(n))
            last_pdf = max((n for n in after if not n.startswith("Email Archive (EML)")), key=part_no)
            last_eml = max((n for n in after if n.startswith("Email Archive (EML)")), key=part_no)
            self.assertLessEqual(set(changed), {last_pdf, last_eml, prev_part(last_pdf), prev_part(last_eml)})
            self.assertIn(last_pdf, changed)
            self.assertIn(last_eml, changed)
            # fewer emails: the parts move up, and a part no longer needed goes
            rows = {r["EntryID"]: r for r in read_index(self.root)}
            for eid in ("E01", "E02", "E03", "E04"):
                r = rows[eid]
                for col in ("Msg", "Pdf", "AttFiles", "AttPdfs"):
                    for rel in r[col].split("|"):
                        if rel:
                            os.remove(os.path.join(self.root, rel.replace("\\", "/")))
                os.remove(os.path.join(self.root, r["Msg"].replace("\\", "/")[:-4] + ".eml"))
            self.first_ok(self.run_export(mb)[0])
            self.check_backup(mb, self.all_ids(mb), deleted={"E01", "E02", "E03", "E04"})
        finally:
            self.restore()

    def test_store_without_tables_falls_back_to_item_by_item(self):
        mb = self.make_mailbox()
        self.mailbox_accounts = mb.accounts
        for mode in ("raise", "garbage", None):    # the table fails to read, gives rows that cannot be used, or is missing
            with self.subTest(mode=mode):
                shutil.rmtree(self.root)
                os.makedirs(self.root)

                def setup(w):
                    w.table_mode = mode
                result, world = self.run_export(mb, setup=setup)
                self.assertEqual(self.first_ok(result)[:2], [len(self.all_ids(mb)), 0])
                self.assertIn("going through it item by item" if mode else "items, looked at one by one", self.events())
                self.check_backup(mb, self.all_ids(mb))
                self.assertEqual(self.first_ok(self.run_export(mb, setup=setup)[0])[:2], [0, len(self.all_ids(mb))])

    def test_test_version_archives_only_the_last_month(self):
        """OutlookEmailExtractor-TEST-last-month.txt: only the emails of the last 31 days."""
        mb = fo.Mailbox(accounts=("me@example.com",))
        me = mb.add_store("me@example.com", "S1")
        inbox = me.add("Inbox", "inbox")
        sent = me.add("Sent Items", "sent")
        now = dt.datetime.now().replace(microsecond=0)
        inbox.items += [
            fo.email_data("M1", "Two days ago", received=now - dt.timedelta(days=2),
                          attachments=[("notes.txt", b"hello")]),
            fo.email_data("M2", "Twenty days ago", received=now - dt.timedelta(days=20)),
            fo.email_data("OLD1", "Forty-five days ago", received=now - dt.timedelta(days=45)),
            fo.email_data("OLD2", "Last year", received=now - dt.timedelta(days=400)),
        ]
        sent.items.append(fo.email_data("M3", "Sent last week", sender=("Me", "me@example.com"), received=None,
                                        sent=now - dt.timedelta(days=7)))
        self.store_root = me
        self.mailbox_accounts = mb.accounts
        self.lo.add_module("EmailExtractor", program_source(TEST_CODE))
        try:
            result, world = self.run_export(mb)
            self.assertEqual(self.first_ok(result)[:2], [3, 0])
            self.check_backup(mb, {"M1", "M2", "M3"})
            self.assertTrue(any("Outside the age limits: 2" in a for a in world.asked), world.asked[-1:])
            self.assertIn("(test: last 31 days)", self.events())
        finally:
            self.restore()

    def test_setup_check_makes_the_samples(self):
        mb = self.make_mailbox()
        run = Run(self.lo, self.base, mb)
        result = self.lo.call("EmailExtractor", "H_SetupCheck", run.hooks, self.root)
        self.assertTrue(result.startswith("OK"), result)
        test_dir = os.path.join(self.root, "_System", "Setup check")
        with open(os.path.join(test_dir, "Sample email.eml"), "rb") as fh:
            msg = email.message_from_bytes(fh.read(), policy=email.policy.default)
        self.assertEqual(msg.defects, [])
        self.assertIn("Caf\u00e9", str(msg["Subject"]))
        got = portfolio_files(os.path.join(test_dir, "Sample EML portfolio.pdf"))
        self.assertEqual(len(got), 1)
        self.assertRegex(got[0][1], r"^\d{4}\.\d{2}\.\d{2} Received - Setup check\.eml$")
        report = read_file(os.path.join(self.root, "Logs", "SetupCheck.txt"))[2:].decode("utf-16-le")
        self.assertIn(".eml copies", report)


def snapshot_tree(root):
    out = {}
    for d, _, names in os.walk(root):
        for n in names:
            p = os.path.join(d, n)
            with open(p, "rb") as fh:
                out[os.path.relpath(p, root).lower()] = fh.read()
    return out


def make_pdf_bytes(text):
    path = tempfile.mktemp(suffix=".pdf")
    fo.write_pdf(path, text)
    with open(path, "rb") as fh:
        data = fh.read()
    os.remove(path)
    return data


if __name__ == "__main__":
    unittest.main(verbosity=2)


def part_no(name):
    m = re.search(r" - part (\d+)\.pdf$", name)
    return int(m.group(1)) if m else 1


def pick_crash_points(log, spread, more_kinds=()):
    """The first file operation of each kind that matters, a few in the middle
    of committing an email, the last one, and `spread` more over the whole run."""
    points = set()
    kinds = ["CreateFolder", "transaction.txt", "SaveAs ", "Convert", "SaveAsFile", "committed.txt",
             "MoveFile", "EmailIndex", "Write EmailIndex", "DeleteFolder", "ModifyDate", ".em_", "Email Archive.pdf",
             "Email Archive (EML).pdf", "Portfolio.txt", "EmlNotMade", "RUNNING.lock", "DeleteFile"]
    for kind in kinds + list(more_kinds):
        hits = [i + 1 for i, op in enumerate(log) if kind in op]
        if hits:
            points.add(hits[0])
            points.add(hits[len(hits) // 2])
    points.add(len(log))
    if spread > 1:
        points |= {round(1 + j * (len(log) - 1) / (spread - 1)) for j in range(spread)}
    return sorted(points)


def prev_part(name):
    n = part_no(name)
    stem = re.sub(r" - part \d+\.pdf$", "", name).replace(".pdf", "")
    return stem + (".pdf" if n <= 2 else " - part %d.pdf" % (n - 1))


def read_file(path):
    with open(path, "rb") as fh:
        return fh.read()
