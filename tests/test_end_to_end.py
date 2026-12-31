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
                                                   file operation of a run, "all:1/4" ... "all:4/4" in parts)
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
    # no waiting between conversion attempts in the tests
    code = code.replace("Private Const COOLDOWN_SECONDS As Long = 2", "Private Const COOLDOWN_SECONDS As Long = 0")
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
        return result, run.world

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
        setting = os.environ.get("E2E_CRASH_POINTS", "8")
        if setting.startswith("all"):                     # every file operation: "all" or "all:<shard>/<shards>"
            points = list(range(1, len(log) + 1))
            if ":" in setting:
                shard, shards = (int(x) for x in setting.split(":")[1].split("/"))
                points = points[shard - 1::shards]
        else:
            points = pick_crash_points(log, int(setting))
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
        for mode in ("raise", "garbage"):          # the table fails to read, or gives rows that cannot be used
            with self.subTest(mode=mode):
                shutil.rmtree(self.root)
                os.makedirs(self.root)

                def setup(w):
                    w.table_mode = mode
                result, world = self.run_export(mb, setup=setup)
                self.assertEqual(self.first_ok(result)[:2], [len(self.all_ids(mb)), 0])
                self.assertIn("going through it item by item", self.events())
                self.check_backup(mb, self.all_ids(mb))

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
