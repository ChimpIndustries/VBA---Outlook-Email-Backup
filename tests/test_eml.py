"""Pressure tests for the .eml writer (Block 8a) of OutlookEmailExtractor-VBA.txt.

The VBA code runs for real in LibreOffice Basic (EmlTests.txt is appended to
the paste file so it can reach the Private functions).  Python is the
reference: every UTF-8 and base64 result must match Python's own encoders
byte for byte, every header must decode with Python's email package to
exactly the text that went in, and whole .eml files - with attachments,
pictures in the HTML text and names in many languages - must parse with
Python's email package (the strict "default" policy) into the same text,
names and bytes.  Hundreds of random inputs are tried.

    python3 -m unittest discover -s tests -v      (from OutlookEmailExtractor/)
"""

import base64
import email
import email.header
import email.policy
import email.utils
import datetime as dt
import os
import random
import shutil
import tempfile
import unittest

from lo_basic import LibreOfficeBasic, read_module

HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.join(HERE, "..", "OutlookEmailExtractor-VBA.txt")

# Pieces random texts are made of: plain ASCII, the characters headers treat
# specially, accents, other scripts, emoji (surrogate pairs in VBA) and the
# characters that look like encoded words.
ALPHABET = (list("abcdefghijklmnopqrstuvwxyz ABCDEFGHIJ 0123456789") +
            list(".,;:!?()[]<>@\"\\'/=_-+*%&#~|^`{}$") +
            ["=?", "?=", "\u00e9", "\u00fc", "\u00df", "\u00c5", "\u0142", "\u0434", "\u0416", "\u05d0",
             "\u0627", "\u0928", "\u0e01", "\u4e2d", "\u6587", "\u65e5", "\u672c", "\uac00", "\u3042",
             "\u20ac", "\u2019", "\u201c", "\u00a0", "\u0301", "\U0001F600", "\U0001F4E7", "\U00020000",
             "\U0001F468\u200d\U0001F469", "\ufeff", "\ufffd"])


def read_file(path):
    with open(path, "rb") as fh:
        return fh.read()


def random_text(rng, max_len=60):
    return "".join(rng.choice(ALPHABET) for _ in range(rng.randint(0, max_len)))


def unfold(value):
    return value.replace("\r\n ", " ").replace("\r\n\t", " ")


def decode_words(value):
    """What a mail program shows for a header value."""
    return str(email.header.make_header(email.header.decode_header(unfold(value))))


def filename_of(part):
    """The file name of a MIME part, as it was sent.  (Read from the parsed
    parameter rather than with get_filename(), which some Python builds change
    so that a name with "/" cannot be a path.)"""
    value = part["Content-Disposition"].params.get("filename") if part["Content-Disposition"] else None
    return None if value is None else str(value)


class EmlWriterTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.work = tempfile.mkdtemp(prefix="eml_test_")
        cls.lo = LibreOfficeBasic().__enter__()
        code = read_module(CODE) + "\r\n" + read_module(os.path.join(HERE, "EmlTests.txt"))
        cls.lo.add_module("EmailExtractor", code)
        cls.rng = random.Random(20261231)
        if cls.call("E_Plain", "x") is None:
            raise RuntimeError("the module did not compile in LibreOffice")

    @classmethod
    def tearDownClass(cls):
        cls.lo.__exit__(None, None, None)
        shutil.rmtree(cls.work, ignore_errors=True)

    @classmethod
    def call(cls, name, *args):
        return cls.lo.call("EmailExtractor", name, *args)

    # ------------------------------------------------------------ UTF-8 and base64
    def test_utf8_matches_python(self):
        samples = ["", "a", "Caf\u00e9", "\u4e2d\u6587", "\U0001F600", "\U0010FFFF", "\u07ff\u0800\uffff",
                   "\U00010000", "x" * 3000 + "\u00e9"]
        samples += [random_text(self.rng, 200) for _ in range(150)]
        for s in samples:
            with self.subTest(text=s[:40]):
                self.assertEqual(self.call("E_Utf8Hex", s), s.encode("utf-8").hex().upper())

    def test_broken_utf16_becomes_replacement_character(self):
        fffd = "\ufffd".encode("utf-8").hex().upper()
        self.assertEqual(self.call("E_Utf8Broken"),
                         " ".join(["61" + fffd, fffd + "62", fffd + "\U0001F600".encode("utf-8").hex().upper()]))

    def test_base64_matches_python(self):
        sizes = list(range(0, 80)) + [113, 114, 115, 116, 1000, 57 * 20, 57 * 20 + 1, 65536 + 7]
        for size in sizes:
            data = bytes(self.rng.getrandbits(8) for _ in range(size))
            with self.subTest(size=size):
                got = self.call("E_Base64", data.hex())
                want = base64.encodebytes(data).decode("ascii").replace("\n", "\r\n")
                self.assertEqual(got, want)
                if size:
                    self.assertTrue(all(len(line) <= 76 for line in got.split("\r\n")))

    # ------------------------------------------------------------ headers
    def test_encoded_words_round_trip(self):
        samples = ["Budget for Q2", "", "Re: =?not encoded?=", "Caf\u00e9 \u4e2d\u6587 \U0001F600",
                   "\U0001F600" * 40, "\u00e9" * 100, "a" * 950, "tab\there\r\nnew line", " leading", "trailing "]
        samples += [random_text(self.rng, 150) for _ in range(200)]
        for s in samples:
            with self.subTest(text=s[:40]):
                got = self.call("E_Words", s)
                expected = s.replace("\r", " ").replace("\n", " ").replace("\t", " ")
                self.assertTrue(all(ord(c) < 128 for c in got), got)
                for line in got.split("\r\n"):
                    self.assertLessEqual(len(line), 76, got)
                for word in unfold(got).split(" "):
                    if word.startswith("=?"):
                        self.assertLessEqual(len(word), 75, word)
                if self.call("E_Plain", expected):
                    self.assertEqual(got, expected)
                else:
                    self.assertEqual(decode_words(got), expected)

    def test_mailboxes_parse_back(self):
        cases = [("Ann Smith", "ann@example.com"), ("", "bob@example.com"), ("Caf\u00e9 \u4e2d", "x@example.com"),
                 ('Smith, "Ann" \\ Jr.', "ann@example.com"), ("ann@example.com", "ann@example.com"),
                 ("No Address", ""), ("Bad Address", "/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP"),
                 ("\U0001F600 Emoji", "e@example.com")]
        cases += [(random_text(self.rng, 50), "user%d@example.com" % i) for i in range(80)]
        policy = email.policy.default
        for name, addr in cases:
            with self.subTest(name=name, addr=addr):
                box = self.call("E_Mailbox", name, addr)
                self.assertTrue(all(ord(c) < 128 for c in box), box)
                msg = email.message_from_string("To: " + box + "\r\n\r\nx", policy=policy)
                parsed = msg["To"].addresses[0] if msg["To"].addresses else None
                good_addr = addr if "@" in addr and " " not in addr else ""
                self.assertEqual(msg["To"].defects, ())
                if good_addr:
                    self.assertEqual(parsed.addr_spec, good_addr)
                else:
                    # no internet address (an internal Exchange one): "Name": ; - an
                    # empty group, the standard way to name someone without an address
                    self.assertTrue(box.endswith(": ;"), box)
                    self.assertEqual(msg["To"].addresses, ())
                    group = msg["To"].groups[0]
                    self.assertEqual(" ".join(group.display_name.split()), " ".join(name.split()))
                shown = " ".join(name.replace("\t", " ").split()) if name.strip() else good_addr
                if good_addr and shown != good_addr:
                    self.assertEqual(" ".join(parsed.display_name.split()), shown)

    def test_file_name_parameters_parse_back(self):
        names = ["Budget.xlsx", "Caf\u00e9 r\u00e9sum\u00e9.docx", "\u4e2d\u6587\u6587\u4ef6\u540d.pdf",
                 'quote " and \\ backslash.txt', "=?looks encoded?=.txt", "\U0001F600.png",
                 "\u00e9" * 120 + ".pdf", "a" * 200 + ".txt", "semi;colon, comma (1).zip"]
        names += [random_text(self.rng, 80) or "x" for _ in range(120)]
        for name in names:
            name = " ".join(name.replace("\r", " ").replace("\n", " ").replace("\t", " ").split(" "))
            with self.subTest(name=name[:40]):
                disp = self.call("E_Param", "filename", name)
                ctype = self.call("E_Param", "name", name)
                for value in (disp, ctype):
                    self.assertTrue(all(ord(c) < 128 for c in value), value)
                    self.assertTrue(all(len(line) <= 998 for line in value.split("\r\n")))
                raw = ("Content-Type: application/octet-stream;\r\n " + ctype +
                       "\r\nContent-Disposition: attachment;\r\n " + disp + "\r\n\r\nx")
                msg = email.message_from_string(raw, policy=email.policy.default)
                self.assertEqual(filename_of(msg), name)
                self.assertEqual(decode_words(msg.get_param("name")), name)

    def test_dates_parse_back(self):
        no_offset = self.call("E_NoOffset")
        for _ in range(200):
            when = dt.datetime(1990, 1, 1) + dt.timedelta(seconds=self.rng.randint(0, 40 * 365 * 86400))
            offset = self.rng.choice([0, 60, -300, 330, 345, -150, 840, -720, no_offset])
            text = self.call("E_Date", when.year, when.month, when.day, when.hour, when.minute, when.second, offset)
            with self.subTest(text=text):
                parsed = email.utils.parsedate_to_datetime(text)
                self.assertEqual(parsed.replace(tzinfo=None), when)
                if offset == no_offset:
                    self.assertTrue(text.endswith(" -0000"), text)
                    self.assertIsNone(parsed.tzinfo)
                else:
                    self.assertEqual(parsed.utcoffset(), dt.timedelta(minutes=offset))
                self.assertEqual(text[:3], when.strftime("%a"))

    def test_message_ids(self):
        self.assertEqual(self.call("E_Ids", "abc@x.com", True), "<abc@x.com>")
        self.assertEqual(self.call("E_Ids", "<a@x> <b@x>\r\n\t<c@x>", False), "<a@x>\r\n <b@x>\r\n <c@x>")
        self.assertEqual(self.call("E_Ids", "<a@x><b@x>", True), "<a@x>")
        self.assertEqual(self.call("E_Ids", "", False), "")
        self.assertEqual(self.call("E_Ids", "<\u00e9@x>", False), "")

    # ------------------------------------------------------------ whole .eml files
    def write_part(self, name, data):
        path = os.path.join(self.work, name)
        with open(path, "wb") as fh:
            fh.write(data)
        return path

    def check_eml(self, subject, plain, html, parts):
        out = os.path.join(self.work, "out.eml")
        spec = "\n".join("\t".join(p[:3]) for p in parts)
        problem = self.call("E_WriteEml", out, subject, "Ann " + "\u00e9", "ann@example.com", "Bob", "bob@example.com",
                            plain, html, spec)
        self.assertEqual(problem, "")
        with open(out, "rb") as fh:
            data = fh.read()
        self.assertTrue(all(b < 128 for b in data), "an .eml must be plain ASCII")
        self.assertTrue(all(len(line) <= 998 for line in data.split(b"\r\n")))
        self.assertEqual(data.count(b"\n"), data.count(b"\r\n"), "CRLF line ends only")
        msg = email.message_from_bytes(data, policy=email.policy.default)
        self.assertEqual(msg.defects, [])
        self.assertEqual(str(msg["Subject"]), " ".join(subject.split(" ")))
        self.assertEqual(msg["From"].addresses[0].addr_spec, "ann@example.com")
        self.assertEqual(msg["From"].addresses[0].display_name, "Ann \u00e9")
        self.assertEqual([a.addr_spec for a in msg["To"].addresses], ["bob@example.com", "second@example.com"])
        self.assertEqual(msg["Message-ID"], "<abc.123@example.com>")
        self.assertEqual(email.utils.parsedate_to_datetime(msg["Date"]),
                         dt.datetime(2019, 3, 14, 9, 12, 5, tzinfo=dt.timezone(dt.timedelta(hours=1))))
        for part in msg.walk():
            self.assertEqual(part.defects, [], part.get_content_type())
        if plain:
            self.assertEqual(msg.get_body(("plain",)).get_content(), plain)
        if html:
            self.assertEqual(msg.get_body(("html",)).get_content(), html)
        # every attachment and picture, byte for byte, with its name
        got = {}
        for part in msg.walk():
            if part.is_multipart() or part.get_content_maintype() == "text" and filename_of(part) is None:
                continue
            got[filename_of(part)] = (part.get_payload(decode=True), part.get("Content-ID"),
                                      part.get_content_disposition())
        expected = {}
        for path, name, cid, data_ in parts:
            inline = bool(cid) and bool(html)
            expected[name] = (data_, "<%s>" % cid if inline else None, "inline" if inline else "attachment")
        self.assertEqual(got, expected)
        return msg

    def test_plain_text_only(self):
        self.check_eml("Plain", "Hello\r\nLine two \u00e9\r\n", "", [])

    def test_html_with_pictures_and_attachments(self):
        pic = bytes(self.rng.getrandbits(8) for _ in range(5000))
        doc = os.urandom(200_000)
        parts = [(self.write_part("p1.bin", pic), "logo \u00e9.png", "logo123@01D9"),
                 (self.write_part("p2.bin", doc), "Report \u4e2d\u6587 2019.xlsx", ""),
                 (self.write_part("p3.bin", b""), "empty.txt", ""),
                 (self.write_part("p4.bin", b"MSG"), "Forwarded.msg", ""),
                 (self.write_part("p5.bin", b"EML"), "attached.eml", "")]
        msg = self.check_eml("Budget \u4e2d\u6587 \U0001F600", "Plain version", "<html><body><img src=\"cid:logo123@01D9\">"
                             "<p>HTML \u00e9</p></body></html>", [p + (read_file(p[0]),) for p in parts])
        self.assertEqual(msg.get_content_type(), "multipart/mixed")
        types = [p.get_content_type() for p in msg.walk()]
        self.assertIn("multipart/alternative", types)
        self.assertIn("multipart/related", types)
        self.assertNotIn("message/rfc822", types, "an attached .eml goes in as a plain file, base64 is not allowed there")

    def test_picture_without_html_is_an_attachment(self):
        data = os.urandom(300)
        p = self.write_part("q1.bin", data)
        msg = self.check_eml("No HTML", "text", "", [(p, "pic.png", "cid1", data)])
        self.assertEqual(msg.get_content_type(), "multipart/mixed")

    def test_big_attachment_is_streamed(self):
        data = os.urandom(3 * 570000 + 12345)        # several read chunks, and a short last one
        p = self.write_part("big.bin", data)
        self.check_eml("Big", "", "<p>big</p>", [(p, "big.bin", "", data)])

    def test_random_emails(self):
        for i in range(25):
            parts = []
            for j in range(self.rng.randint(0, 4)):
                data = bytes(self.rng.getrandbits(8) for _ in range(self.rng.randint(0, 3000)))
                name = (random_text(self.rng, 40).strip() or "file") + self.rng.choice([".pdf", ".txt", "", ".docx"])
                name = " ".join(name.split(" "))
                cid = self.rng.choice(["", "img%d.%d@x" % (i, j)])
                if any(p[1] == name for p in parts):
                    continue
                parts.append((self.write_part("r%d_%d.bin" % (i, j), data), name, cid, data))
            plain = random_text(self.rng, 300)
            html = self.rng.choice(["", "<html><body>" + random_text(self.rng, 200).replace("<", "&lt;") +
                                    "".join('<img src="cid:%s">' % p[2] for p in parts if p[2]) + "</body></html>"])
            if not plain and not html:
                plain = "x"
            subject = " ".join(random_text(self.rng, 120).replace("\r", " ").replace("\n", " ")
                               .replace("\t", " ").split(" ")) or "s"
            with self.subTest(i=i):
                self.check_eml(subject, plain.replace("\r", "").replace("\n", "\r\n"), html, parts)


if __name__ == "__main__":
    unittest.main(verbosity=2)
