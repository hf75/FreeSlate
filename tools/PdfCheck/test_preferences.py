"""Passive viewer presets, presentation effects and article reading order."""
import unittest

import test_document as base
import test_pdf as core


class TestPreferences(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = base.TestDocument.inspect

    def test_view_and_print_presets(self):
        data = core.pdf(extra={
            1: base.catalog(b"/PageLayout /TwoPageRight /PageMode /FullScreen /ViewerPreferences 6 0 R"),
            2: b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 120 90] >>",
            5: core.PAGE,
            6: b"""<< /HideToolbar true /HideMenubar true /HideWindowUI true /FitWindow true
                /CenterWindow true /DisplayDocTitle true /NonFullScreenPageMode /UseOC /Direction /R2L
                /ViewArea /MediaBox /ViewClip /TrimBox /PrintArea /BleedBox /PrintClip /ArtBox
                /PrintScaling /None /Duplex /DuplexFlipLongEdge /PickTrayByPDFSize false
                /PrintPageRange [1 1 2 2] /NumCopies 3 >>"""})
        prefs = self.inspect(data)["ViewerPreferences"]
        self.assertEqual(prefs["PageLayout"], "TwoPageRight")
        self.assertEqual(prefs["PageMode"], "FullScreen")
        for flag in ("HideToolbar", "HideMenubar", "HideWindowUI", "FitWindow", "CenterWindow", "DisplayDocTitle"):
            self.assertIs(prefs[flag], True)
        self.assertEqual(prefs["NonFullScreenPageMode"], "UseOC")
        self.assertEqual(prefs["Direction"], "R2L")
        self.assertEqual([prefs[k] for k in ("ViewArea", "ViewClip", "PrintArea", "PrintClip")],
                         ["MediaBox", "TrimBox", "BleedBox", "ArtBox"])
        self.assertEqual(prefs["PrintScaling"], "None")
        self.assertEqual(prefs["Duplex"], "DuplexFlipLongEdge")
        self.assertIs(prefs["PickTrayByPDFSize"], False)
        self.assertEqual(prefs["PrintPageRange"], [{"First": 1, "Last": 1}, {"First": 2, "Last": 2}])
        self.assertEqual(prefs["NumCopies"], 3)

    def test_defaults_and_malformed_preferences(self):
        data = core.pdf(extra={1: base.catalog(b"""/PageMode /Bad /PageLayout /Bad /ViewerPreferences <<
            /PrintScaling /Bad /ViewClip /Bad /NumCopies 1.5 /Duplex /Bad /PrintPageRange [1 1 2] >>""")})
        plain, malformed = self.inspect(core.pdf()), self.inspect(data)
        self.assertEqual(plain["ViewerPreferences"], malformed["ViewerPreferences"])
        prefs = plain["ViewerPreferences"]
        self.assertEqual((prefs["PageLayout"], prefs["PageMode"], prefs["ViewClip"], prefs["PrintScaling"]),
                         ("SinglePage", "UseNone", "CropBox", "AppDefault"))
        self.assertIsNone(prefs["PickTrayByPDFSize"])
        self.assertIsNone(prefs["NumCopies"])
        self.assertEqual(prefs["PrintPageRange"], [])
        self.assertIsNone(plain["PageTransition"])
        self.assertEqual(plain["Articles"], [])

    def test_presentation_effect_and_page_durations_are_distinct(self):
        data = core.pdf(extra={3: base.page(b"/Dur 12 /Trans 5 0 R"),
                               5: b"<< /Type /Trans /S /Fly /D .75 /M /O /Di /None /SS .25 /B true >>"})
        doc = self.inspect(data)
        self.assertEqual(doc["Page"]["DurationSeconds"], 12)
        self.assertEqual(doc["PageTransition"], {
            "Style": "Fly", "DurationSeconds": .75, "Dimension": "H", "Motion": "O",
            "DirectionDegrees": None, "Scale": .25, "Opaque": True})
        for params, angle, dimension in [(b"/S /Split /Dm /V", 0, "V"), (b"/S /Wipe /Di 90", 90, "H"),
                                         (b"/S /Glitter /Di 315", 315, "H"), (b"", 0, "H")]:
            effect = core.pdf(extra={3: base.page(b"/Trans << " + params + b" >>")})
            transition = self.inspect(effect)["PageTransition"]
            self.assertEqual((transition["DirectionDegrees"], transition["Dimension"]), (angle, dimension))
            self.assertEqual(transition["DurationSeconds"], 1)

    def test_article_order_and_malformed_subcycle(self):
        data = core.pdf(extra={
            1: base.catalog(b"/Threads [6 0 R 9 0 R]"),
            2: b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 120 90] >>",
            3: base.page(b"/B [8 0 R]"), 5: base.page(b"/B [7 0 R]"),
            6: b"<< /Type /Thread /F 7 0 R /I << /Title (Part one) /Author (Ada) >> >>",
            7: b"<< /Type /Bead /T 6 0 R /N 8 0 R /V 8 0 R /P 5 0 R /R [10 15 100 80] >>",
            8: b"<< /Type /Bead /N 7 0 R /V 7 0 R /P 3 0 R /R [0 0 60 90] >>",
            9: b"<< /F 10 0 R >>",
            10: b"<< /T 9 0 R /N 11 0 R /P 3 0 R /R [1 2 3] >>",
            11: b"<< /N 11 0 R /P 3 0 R /R [1 2 3 4] >>"})
        valid, broken = self.inspect(data)["Articles"]
        self.assertEqual((valid["Title"], valid["Author"]), ("Part one", "Ada"))
        self.assertTrue(valid["IsClosed"])
        self.assertEqual([b["Page"] for b in valid["Beads"]], [2, 1])
        self.assertEqual(valid["Beads"][0]["Rect"], [10, 15, 100, 80])
        self.assertFalse(broken["IsClosed"])
        self.assertEqual(broken["Beads"], [{"Index": 1, "Page": 1, "Rect": [1, 2, 3, 4]}])


if __name__ == "__main__":
    unittest.main()
