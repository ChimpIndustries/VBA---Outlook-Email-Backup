"""End-to-end pressure tests: the whole of OutlookEmailExtractor-VBA.txt runs
in LibreOffice Basic against the stand-ins of fake_outlook.py - a fake
mailbox with several folders and stores, fake Word, and a file system on a
real folder.  After every run the backup folder is checked from scratch:

* every email that should be archived is in the index exactly once, with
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
added between runs, files deleted by hand, and a backup made by an older
version (no .eml copies yet).

    python3 -m unittest discover -s tests -v      (from OutlookEmailExtractor/)
    E2E_CRASH_POINTS=200 python3 -m unittest ...  (more crash points; "all" crashes at every
                                                   file operation of a run; "all:1/4" ... "all:4/4" or
                                                   "8:1/4" ... run them in parts)
"""

import datetime as dt
import email
import email.policy
import os
import re
import shutil
import tempfile
import unicodedata
import unittest

import pikepdf

import fake_outlook as fo
from lo_basic import LibreOfficeBasic, read_module

HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.join(HERE, "..", "OutlookEmailExtractor-VBA.txt")
TEST_CODE = os.path.join(HERE, "..", "OutlookEmailExtractor-TEST-last-month.txt")

COLS = ["Date", "Folder", "From", "FromAddr", "To", "Cc", "Subject", "AttNames", "Status", "Pdf", "Msg",
        "AttFiles", "AttPdfs", "Problems", "Exported", "EntryID"]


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
        assert len(cols) == len(COLS), line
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
    @classmethod
    def setUpClass(cls):
        cls.lo = LibreOfficeBasic().__enter__()
        cls.lo.add_module("EmailExtractor", program_source())

    @classmethod
    def tearDownClass(cls):
        cls.lo.__exit__(None, None, None)

    def setUp(self):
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
                     eml_failed_atts=()):
        """The whole backup folder, from scratch.  no_eml: emails without an
        .eml copy; deleted: emails whose files were deleted by hand;
        failed_atts: attachment names that could not be saved."""
        root = self.root
        rows = read_index(root)
        ids = [r["EntryID"] for r in rows]
        self.assertEqual(len(ids), len(set(ids)), "an email is in the index twice")
        items = {it["EntryID"]: (f, it) for f, it in mb.all_items()}
        self.assertEqual(set(ids), set(expected_ids))
        full = lambda rel: os.path.join(root, rel.replace("\\", "/"))

        referenced = set()
        for r in rows:
            f, it = items[r["EntryID"]]
            if statuses and r["EntryID"] in statuses:
                self.assertEqual(r["Status"], statuses[r["EntryID"]], r)
            if r["EntryID"] in deleted:
                continue
            msg = r["Msg"]
            self.assertTrue(msg, r)
            with open(full(msg), "rb") as fh:
                self.assertEqual(fh.read(), fo.msg_bytes(it), "the .msg is the exact Outlook copy")
            referenced.add(msg.lower())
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
                                 or n == "RUNNING.lock", os.path.join(d, n))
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
        self.assertEqual(msg["Message-ID"], it["MessageID"])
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

    def entry_name(self, r, items):
        f, it = items[r["EntryID"]]
        day = r["Date"][:10].replace("-", ".")
        subject = clean_file_name(r["Subject"], 80) or "No subject"
        return day + " " + self.direction(f, it) + " - " + subject

    def direction(self, f, it):
        sent_folder = any(x.kind == "sent" for x in self._ancestors(f))
        own = it["SenderEmailAddress"].lower() in [a.lower() for a in self.mailbox_accounts]
        return "Sent" if sent_folder or own else "Received"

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
        self.assertEqual(self.problems().count("Outlook stopped while it was making the .eml copy"), 2)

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
    def cut_short(self, mb, when):
        """A run that never gets past the first file operation `when` is true for,
        so the user ends Outlook: what is on disk then is what the next run finds."""
        snap = self.base + "_snap"

        def setup(w):
            w.crash_when = when
        result, world = self.run_export(mb, setup=setup, snapshot=snap)
        self.assertTrue(world.dead, "the run was to be cut short")
        shutil.rmtree(self.base)
        shutil.move(snap, self.base)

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
        self.assertEqual(sorted({p[1] for p in shown}), [0, 20, 40, 60, 80])
        self.assertEqual([p[1] for p in shown], sorted(p[1] for p in shown), "it only goes up")
        self.assertIn("  -  2 of 5 done", " ".join(p[0] for p in shown))
        steps = [p[3] for p in shown]
        self.assertTrue(any(t.startswith("Making the email PDF  (since ") and "New 3" in t for t in steps), steps[:9])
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
        text = "".join(l for l in text.splitlines(True) if "(EML)" not in l).replace("/v2", "/v1")
        with open(state, "wb") as fh:
            fh.write(b"\xff\xfe" + text.encode("utf-16-le"))
        before = read_file(os.path.join(self.root, "Email Archive.pdf"))
        result, world = self.run_export(mb)
        n = len(self.all_ids(mb))
        self.assertEqual(self.first_ok(result), [0, n, 0, n])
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


def pick_crash_points(log, spread):
    """The first file operation of each kind that matters, a few in the middle
    of committing an email, the last one, and `spread` more over the whole run."""
    points = set()
    kinds = ["CreateFolder", "transaction.txt", "SaveAs ", "Convert", "SaveAsFile", "committed.txt",
             "MoveFile", "EmailIndex", "Write EmailIndex", "DeleteFolder", "ModifyDate", ".em_", "Email Archive.pdf",
             "Email Archive (EML).pdf", "Portfolio.txt", "EmlNotMade", "RUNNING.lock", "DeleteFile"]
    for kind in kinds:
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
