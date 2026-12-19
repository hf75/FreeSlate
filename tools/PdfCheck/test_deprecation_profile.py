"""Independent PDF 2.0 presentation flags and the retained exceptions to §3.15."""
import json
import subprocess
import unittest

import test_pdf as core
from test_annotations import soft_mask
from test_editions import example
from test_path_semantics import state
from test_pdf_metadata import metadata, packet
from test_plates import INVERT, screen

INFO = (b"/Title (Old) /Author (A) /Creator (B) /Producer (C) /Keywords (D) /Subject (E) "
        b"/CreationDate (D:20260101000000Z) /ModDate (D:20260201000000Z)")
PREFS = (b"/ViewerPreferences << /ViewArea /MediaBox /ViewClip /ArtBox "
         b"/PrintArea /TrimBox /PrintClip /ArtBox /PrintScaling /None "
         b"/Duplex /Simplex /Direction /R2L /NumCopies 3 >>")
BOXES = (b"/Resources << >> /CropBox [10 10 110 80] /TrimBox [20 20 100 70] "
         b"/ArtBox [35 30 85 60]")
BLACK = b"/G gs 0 g 0 0 120 90 re f"


def targets(modern=True, portable=False, chain=False):
    legacy = (b"/Win << /F (unused) /P (hidden-parameter) >> "
              b"/Mac << /F (unused) >> /Unix << /F (unused) >>")
    target = b"/F << /UF (portable.pdf) /F (fallback.pdf) >> " if portable else b""
    launch = b"<< /S /Launch " + target + legacy + b" >>"
    read = b"/UF (portable.fdf) /F (fallback.fdf) " if portable else b""
    importing = b"<< /S /ImportData /F << " + read + b"/DOS (unused) /Unix (unused) /Mac (unused) >> >>"
    action = b"<< /S /Named /N /LastPage /Next " + launch + b" >>" if chain else launch
    return example(b"2.0" if modern else b"1.7", b"/OpenAction " + launch,
                   b"/Resources << >> /Annots [5 0 R]",
                   {5: b"<< /Subtype /Link /Rect [0 0 30 30] /A " + action +
                    b" /AA << /D " + importing + b" >> >>"})


class TestDeprecationProfile(unittest.TestCase):
    setUp = core.TestImport.setUp

    def request(self, data, mode):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "deprecations", self.source, "profile-" + mode],
                              capture_output=True, timeout=30)
        self.assertEqual(self.source.read_bytes(), data)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertNotIn(b"hidden-parameter", proc.stdout + proc.stderr)
        return json.loads(proc.stdout)

    def compare(self, data, mode):
        result = self.request(data, mode)
        self.assertEqual(result["ordinary"], result["unrelated"])
        self.assertEqual(result["selected"], result["combined"])
        return result["ordinary"], result["selected"]

    def test_deprecation_profile_info_only_and_document_date_exceptions(self):
        for modern in (False, True):
            raw = metadata(info=INFO, modern=modern)
            ordinary, selected = self.compare(raw, "info")
            self.assertEqual(ordinary["title"], 3)
            self.assertEqual((selected["raw"], ordinary["raw"]), (8, 8))
            self.assertGreater(selected["created"], 0)
            self.assertGreater(selected["modified"], 0)
            if not modern:
                self.assertEqual(ordinary, selected)
                continue
            for key in ["Title", "Author", "Creator", "Producer", "Keywords", "Subject"]:
                self.assertEqual(selected[key.lower()], 0)
                self.assertEqual(selected["selected"][key]["Selected"], "None")
                self.assertEqual(selected["selected"][key]["Comparison"], "OnlyInfo")
            for key in ["CreationDate", "ModDate"]:
                self.assertEqual(selected["selected"][key]["Selected"], "Info")

    def test_deprecation_profile_xmp_and_invalid_metadata(self):
        current = packet(b'<dc:title><rdf:Alt><rdf:li xml:lang="x-default">Current</rdf:li>'
                         b'</rdf:Alt></dc:title>', b'xmp:CreateDate="bogus"')
        ordinary, selected = self.compare(metadata(current, INFO), "info")
        self.assertEqual((ordinary["title"], selected["title"]), (7, 7))
        self.assertEqual(selected["selected"]["Title"]["Comparison"], "Different")
        self.assertEqual(selected["selected"]["CreationDate"]["Selected"], "Info")
        self.assertEqual(selected["created"], len("D:20260101000000Z"))
        for data in (packet(), b"<broken"):
            _, fallback = self.compare(metadata(data, INFO), "info")
            self.assertEqual(fallback["title"], 0)
            self.assertGreater(fallback["created"], 0)
            self.assertGreater(fallback["modified"], 0)

    def test_deprecation_profile_view_clip_and_print_clip(self):
        for modern in (False, True):
            data = example(b"2.0" if modern else b"1.7", PREFS, BOXES)
            ordinary, selected = self.compare(data, "bounds")
            self.assertEqual((ordinary["view"]["Width"], ordinary["print"]["Width"]), (120, 80))
            if not modern:
                self.assertEqual(ordinary, selected)
                continue
            self.assertEqual([selected[k] for k in ("ViewArea", "ViewClip", "PrintArea", "PrintClip")],
                             4 * ["CropBox"])
            for view in ("view", "print"):
                self.assertEqual((selected[view]["Width"], selected[view]["Height"]), (100, 70))
                self.assertGreater(selected[view]["ink"], ordinary[view]["ink"])
            self.assertEqual([selected[k] for k in ("NumCopies", "Duplex", "Direction", "PrintScaling")],
                             [3, "Simplex", "R2L", "None"])
        ordinary, selected = self.compare(example(b"2.0", page=BOXES), "bounds")
        self.assertEqual(ordinary, selected)

    def test_deprecation_profile_transfer_and_retained_halftone_function(self):
        for key in (b"/TR", b"/TR2"):
            for modern in (False, True):
                data = state(key + b" 5 0 R /HT 6 0 R", BLACK, modern,
                             {5: INVERT, 6: screen(b"\x80", 1)})
                ordinary, selected = self.compare(data, "screen")
                self.assertEqual(ordinary["dots"], [255, 0])
                if not modern:
                    self.assertEqual(ordinary, selected)
                    continue
                self.assertEqual(selected["dots"], [0, 255])
                for view in ("view", "print"):
                    self.assertGreater(ordinary[view]["Red"], 245)
                    self.assertLess(selected[view]["Red"], 10)
        keep = state(b"/HT 6 0 R", BLACK, True,
                     {5: INVERT, 6: screen(b"\x80", 1, b"/TransferFunction 5 0 R")})
        ordinary, selected = self.compare(keep, "screen")
        self.assertEqual(ordinary, selected)
        self.assertEqual(selected["dots"], [255, 0])

    def test_deprecation_profile_retains_required_array_order_and_mask_transfer(self):
        blend = state(b"/BM [/Unknown /Multiply /Normal]",
                      b"1 0 0 rg 0 0 120 90 re f /G gs 0 1 0 rg 0 0 120 90 re f", True)
        ordinary, selected = self.compare(blend, "paint")
        self.assertEqual(ordinary, selected)
        self.assertEqual([selected["view"][key] for key in ("Red", "Green", "Blue")], [0, 0, 0])
        mask = soft_mask(b"Alpha", b"0 g 0 0 50 90 re f", b"/TR " + INVERT)
        ordinary, selected = self.compare(mask.replace(b"%PDF-1.7", b"%PDF-2.0"), "paint")
        self.assertEqual(ordinary, selected)
        self.assertEqual([selected["view"][key] for key in ("Red", "Green", "Blue")], [255, 0, 0])

    def test_deprecation_profile_platform_only_targets_and_next(self):
        for modern in (False, True):
            for chain in (False, True):
                ordinary, selected = self.compare(targets(modern, chain=chain), "targets")
                self.assertEqual([a["Type"] for a in ordinary["Delivered"]], ["Launch", "Launch", "ImportData"])
                self.assertEqual(ordinary["Delivered"][1]["Trigger"], "Next" if chain else "A")
                if not modern:
                    self.assertEqual(ordinary, selected)
                    continue
                self.assertEqual(selected["Delivered"], [])
                self.assertNotIn("Launch", selected["Offered"])
                self.assertEqual(selected["blocked"], ["Launch", "Launch", "ImportData"])

    def test_deprecation_profile_portable_actions_keep_user_control(self):
        ordinary, selected = self.compare(targets(portable=True), "targets")
        self.assertEqual([x["platforms"] for x in ordinary["Delivered"]], [3, 3, 0])
        self.assertEqual([x["platforms"] for x in selected["Delivered"]], [0, 0, 0])
        self.assertEqual(selected["Offered"], ["Launch", "Launch", "ImportData"])
        self.assertTrue(all(x["portable"] for x in selected["Delivered"]))
        self.assertEqual([x["selected"] for x in selected["Delivered"]], ["F", "F", None])

    def test_deprecation_profile_rejects_unknown_switches_before_io(self):
        self.assertEqual(self.request(example(b"2.0"), "invalid"), {"Length": 0})
