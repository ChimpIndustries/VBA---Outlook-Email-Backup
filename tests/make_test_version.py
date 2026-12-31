"""Makes OutlookEmailExtractor-TEST-last-month.txt, the test version of the
program: the same code, set to archive only the emails of the last 31 days,
so that a first try takes minutes.  Its macros have names of their own
(TestExportLastMonth, TestCheckSetup) and it remembers its own folders, so
it is never mistaken for the real one.

test_source_files.py checks that the file is up to date.  After changing
OutlookEmailExtractor-VBA.txt, make it again:

    python3 tests/make_test_version.py      (from OutlookEmailExtractor/)
"""

import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.normpath(os.path.join(HERE, "..", "OutlookEmailExtractor-VBA.txt"))
TEST_CODE = os.path.normpath(os.path.join(HERE, "..", "OutlookEmailExtractor-TEST-last-month.txt"))
DAYS = 31

BANNER = """'  OUTLOOK EMAIL EXTRACTOR FOR ADOBE - TEST VERSION                  MIT License
'  Copy-and-paste VBA for classic Outlook on Windows / Microsoft 365.
'
'  THIS TEST VERSION ARCHIVES ONLY THE EMAILS OF THE LAST %d DAYS, so that a
'  first try takes minutes (ONLY_NEWER_THAN_DAYS below sets the number of
'  days).  Choose a new, empty folder for its backup.  Its macros are called
'  TestExportLastMonth and TestCheckSetup; otherwise it is the same program.
'  For the real backup, paste OutlookEmailExtractor-VBA.txt over this one
'  (Ctrl+A, then Ctrl+V, in the same module) and run ExportEmailsToBackup.
""" % DAYS


def make(source):
    """The test version of the program's text (CRLF in, CRLF out)."""
    s = source.replace("\r\n", "\n")

    def change(old, new):
        nonlocal s
        if s.count(old) != 1:
            raise ValueError("expected exactly one %r in the program" % old)
        s = s.replace(old, new)

    s = re.sub(r"\bExportEmailsToBackup\b", "TestExportLastMonth", s)
    s = re.sub(r"\bCheckSetup\b", "TestCheckSetup", s)
    change("'    TestExportLastMonth   the one to run.", "'    TestExportLastMonth    the one to run.")
    change("'    TestCheckSetup             optional:", "'    TestCheckSetup         optional:")
    change("'  OUTLOOK EMAIL EXTRACTOR FOR ADOBE                                 MIT License\n"
           "'  Copy-and-paste VBA for classic Outlook on Windows / Microsoft 365.\n", BANNER)
    change("Private Const ONLY_NEWER_THAN_DAYS As Long = 0              ' e.g. 3650 = only the last ten years (0 = off)",
           "Private Const ONLY_NEWER_THAN_DAYS As Long = %d             ' TEST VERSION: only the last %d days (0 = all)"
           % (DAYS, DAYS))
    change('Private Const APP_NAME As String = "Outlook Email Extractor"',
           'Private Const APP_NAME As String = "Outlook Email Extractor (test: last %d days)"' % DAYS)
    change('Private Const APP_KEY As String = "OutlookEmailExtractor"',
           'Private Const APP_KEY As String = "OutlookEmailExtractorTest"   \' (its own remembered folders)')
    return s.replace("\n", "\r\n")


def main():
    with open(CODE, "rb") as fh:
        source = fh.read().decode("ascii")
    with open(TEST_CODE, "wb") as fh:
        fh.write(make(source).encode("ascii"))
    print("written:", TEST_CODE)


if __name__ == "__main__":
    main()
