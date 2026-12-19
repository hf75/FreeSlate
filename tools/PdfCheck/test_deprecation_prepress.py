"""An explicit prepress deprecation policy keeps passive document inventories."""
import unittest

import test_pdf as core
from test_deprecation_profile import TestDeprecationProfile as _Profile
from test_prepress_proxies import MINIMAL, SECOND
from test_opi_production import fixture
from test_preseparated import separated
from test_trap_networks import DATE, example


class TestDeprecationPrepress(unittest.TestCase):
    setUp = core.TestImport.setUp
    request = _Profile.request
    compare = _Profile.compare

    def test_deprecation_prepress_trap_proofs(self):
        for modern in (False, True):
            ordinary, selected = self.compare(example(modern=modern), "traps")
            self.assertEqual(ordinary["raw"], ["Matched"])
            self.assertEqual(selected["raw"], ordinary["raw"])
            self.assertEqual(ordinary["normal"]["sample"], 64)
            self.assertEqual(ordinary["named"]["sample"], 191)
            self.assertEqual(ordinary["omitted"]["sample"], 0)
            self.assertGreater(ordinary["print"]["ink"], 0)
            if modern:
                self.assertEqual(selected["normal"], ordinary["omitted"])
                self.assertEqual(selected["named"]["status"], "NotSupportedException")
                self.assertEqual(selected["print"]["ink"], 0)
                self.assertEqual(selected["view"]["ink"], 0)
                self.assertEqual(selected["supplied"]["status"], "ok")
                self.assertEqual(ordinary["supplied"]["status"], "InvalidOperationException")
            else:
                self.assertEqual(ordinary, selected)

    def test_deprecation_prepress_stale_traps_remain_identifiable(self):
        for modern in (False, True):
            raw = example(DATE, b"/LastModified (D:20261217110501Z)", modern=modern)
            ordinary, selected = self.compare(raw, "traps")
            self.assertEqual(ordinary["raw"], ["Stale"])
            self.assertEqual(selected["raw"], ordinary["raw"])
            self.assertEqual(ordinary["normal"]["status"], "InvalidDataException")
            self.assertEqual(selected["normal"], ordinary["omitted"] if modern else ordinary["normal"])

    def test_deprecation_prepress_separation_grouping(self):
        for modern in (False, True):
            ordinary, selected = self.compare(separated(modern), "plates")
            self.assertEqual(ordinary["stored"], ["Deep Blue", "Cyan"])
            self.assertEqual(selected["stored"], ordinary["stored"])
            self.assertEqual(ordinary["rendered"], ordinary["stored"])
            self.assertEqual(ordinary["Colorants"], ordinary["stored"])
            self.assertTrue(ordinary["PressProof"])
            self.assertEqual(ordinary["cyan"], 255)
            if modern:
                self.assertEqual(selected["rendered"], ["Cyan", "Magenta", "Yellow", "Black"])
                self.assertEqual(selected["Colorants"], selected["rendered"])
                self.assertFalse(selected["PressProof"])
                self.assertEqual(selected["cyan"], 0)
                self.assertGreater(selected["total"][3], 0)
            else:
                self.assertEqual(ordinary, selected)

    def test_deprecation_prepress_opi_replacement(self):
        for modern in (False, True):
            for form, version, values in ((False, b"1.3", MINIMAL), (True, b"2.0", SECOND)):
                raw = fixture(modern, form, b"/OPI << /" + version + b" << " + values + b" >> >>")
                ordinary, selected = self.compare(raw, "opi")
                self.assertEqual(ordinary["sample"], selected["sample"])
                self.assertEqual(ordinary["Version"], version.decode())
                self.assertEqual(selected["Version"], version.decode())
                self.assertEqual(ordinary["state"], "prepared")
                self.assertEqual(selected["state"], "disabled" if modern else "prepared")


del _Profile
