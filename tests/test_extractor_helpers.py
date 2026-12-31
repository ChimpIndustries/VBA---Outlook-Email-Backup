"""Runs the Outlook-independent parts of OutlookEmailExtractor-VBA.txt for real.

The test code in ExtractorHelperTests.txt is appended to the paste file
(so it can call its Private functions) and the whole module is run
in LibreOffice Basic.  Loading it also proves the full module compiles.

    python3 -m unittest discover -s tests -v      (from OutlookEmailExtractor/)
"""

import os
import unittest
import zlib

from lo_basic import LibreOfficeBasic, read_module

HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.join(HERE, "..", "OutlookEmailExtractor-VBA.txt")


class ExtractorHelperTests(unittest.TestCase):
    def test_helpers(self):
        extractor = read_module(CODE)
        tests = read_module(os.path.join(HERE, "ExtractorHelperTests.txt"))
        samples = ["", "a", "123456789", "00000000A1B2C3D4E5F60708090A0B0C",
                   "Caf\u00e9 \u4e2d\U0001F600", "x" * 500]
        with LibreOfficeBasic() as lo:
            lo.add_module("EmailExtractor", extractor + "\r\n" + tests)
            result = lo.call("EmailExtractor", "T_RunAll")
            crcs = [lo.call("EmailExtractor", "T_Crc", s) for s in samples]
        self.assertTrue(result is not None, "the module did not compile or the tests crashed")
        self.assertTrue(result.startswith("OK "), "\n" + result)
        self.assertGreater(int(result.split()[1]), 150)
        # CRC-32 of the UTF-16LE bytes, exactly as zlib computes it
        for s, crc in zip(samples, crcs):
            self.assertEqual(crc, "%08X" % zlib.crc32(s.encode("utf-16-le")), repr(s))


if __name__ == "__main__":
    unittest.main(verbosity=2)
