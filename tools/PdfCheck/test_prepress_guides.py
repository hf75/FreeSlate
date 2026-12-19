"""ISO 32000-1/-2, 14.11.2–3. Press guides and stored printer's marks."""
import unittest

import test_pdf as core
import test_document as doc
import test_incremental_copy as incremental
import test_page_boundaries as bounds
import test_annotation_details as details
import test_appearance_iso as appearance
import test_validation as diag
from test_annotation_validation import annot


def printer(mark_rect=b"10 10 110 80", trim=b"/TrimBox [20 20 100 70]", modern=True, trap=False):
    items = {
        3: doc.page(b"/Resources << >> " + trim + b" /Annots [5 0 R" + (b" 9 0 R" if trap else b"") + b"]"),
        5: annot(b"PrinterMark", details.MARK + b" /M (D:20250101)", mark_rect),
        6: appearance.paint(b"0 1 0"), 7: appearance.paint(b"0 0 1"), 8: appearance.paint(b"1 0 1")
    }
    if trap:
        items[9] = annot(b"TrapNet", b"/AS /Light /F 68 /AP << /N << /Light 6 0 R >> >> "
                        b"/Version [4 0 R] /AnnotStates [/First]", b"0 0 120 90")
    return diag.base(b"", items, modern)


class TestPrepressGuides(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend
    read = incremental.TestIncrementalCopy.read
    validate = diag.TestValidation.validate
    preview = bounds.TestPageBoundaries.preview
    inspect = doc.TestDocument.inspect
    mode = appearance.TestStoredAppearance.mode

    def test_styles_preserve_private_keys_and_clear_independently(self):
        for modern in (False, True):
            original = bounds.boxes(modern, styles=b"/CropBox << /Custom 17 /D [1] /S /D >> "
                                                  b"/TrimBox << /W 7 >> /ArtBox << /S /D >> /Private /Keep")
            edit = dict(Page=1, BoxStyles=dict(CropBox=dict(Rgb=0xff0000, Width=2),
                                              ArtBox=None, BleedBox=dict(Dashed=True, Dash=[6, 4], Width=3)))
            saved = self.amend(original, dict(Pages=[edit]))
            self.validate(saved)
            info = self.read(saved).pages[0]["/BoxColorInfo"]
            self.assertEqual(info["/Private"], "/Keep")
            self.assertEqual(info["/CropBox"]["/Custom"], 17)
            self.assertNotIn("/D", info["/CropBox"])
            self.assertNotIn("/ArtBox", info)
            self.assertEqual(info["/TrimBox"]["/W"], 7)
            proof = self.preview(saved, Show=["CropBox"])
            self.assertEqual(proof.getpixel((20, 40)), (255, 0, 0))
            self.assertEqual(self.box["BleedBox"]["Style"]["Dash"], [6, 4])
            self.assertFalse(self.box["ArtBox"]["Custom"])
            self.assertEqual(self.preview(saved, Show=[]).getextrema(), ((255, 255),) * 3)

    def test_guides_require_explicit_bounds_even_when_equal_to_the_default(self):
        for modern in (False, True):
            original = diag.base(b"", v20=modern)
            style = dict(Rgb=0x123456, Width=2)
            prepared = self.amend(original, dict(Pages=[dict(Page=1, BoxStyles=dict(CropBox=style, TrimBox=style))]))
            self.validate(prepared)
            self.preview(prepared)
            self.assertFalse(self.box["TrimBox"]["Defined"] or self.box["CropBox"]["Defined"])
            rectangle = incremental.rect(0, 0, 120, 90)
            edit = dict(Page=1, CropBox=rectangle, TrimBox=rectangle)
            saved = self.amend(prepared, dict(Pages=[edit]))
            self.validate(saved)
            self.preview(saved)
            for box in ["CropBox", "TrimBox"]:
                self.assertEqual(self.read(saved).pages[0]["/" + box], [0, 0, 120, 90])
                self.assertTrue(self.box[box]["Defined"] and self.box[box]["Custom"])
                self.assertEqual(self.box[box]["Style"]["Rgb"], 0x123456)
            cleared = self.amend(saved, dict(Pages=[dict(Page=1, BoxStyles=dict(CropBox=None, TrimBox=None))]))
            self.assertNotIn("/BoxColorInfo", self.read(cleared).pages[0])

    def test_printer_mark_overlaps_effective_trim_only_in_modern_advice(self):
        for modern in (False, True):
            for rect, trim, overlap in (
                (b"10 10 110 80", b"/TrimBox [20 20 100 70]", True),
                (b"10 10 20 25", b"/TrimBox [20 20 100 70]", False),
                (b"30 30 20 20", b"/CropBox [25 25 100 70]", True),
                (b"130 30 140 40", b"/TrimBox [25 25 160 60]", False),
            ):
                self.validate(printer(rect, trim, modern))
                advice = [a for a in self.report["PortabilityAdvice"] if a["Code"] == "PrinterMarkTrim"]
                self.assertEqual(bool(advice), modern and overlap)
                if advice:
                    item, = advice
                    self.assertEqual((item["Clause"], item["Page"], item["ObjectNumber"]), ("14.11.3", 1, 5))

    def test_select_print_mark_normal_state_without_replacing_appearance(self):
        for modern in (False, True):
            original = printer(modern=modern)
            old = self.read(original)
            self.assertEqual(self.mode(original, "Down"), (0, 255, 0))
            edit = dict(Pages=[dict(Page=1, PrinterMarkStates={"0": "Other"})])
            saved = self.amend(original, edit)
            self.validate(saved)
            self.assertEqual(self.mode(saved, "Rollover"), (0, 0, 255))
            self.assertEqual(self.mode(saved, "Down"), (0, 0, 255))
            current = self.read(saved)
            self.assertEqual(current.get_object(5)["/AS"], "/Other")
            self.assertNotEqual(current.get_object(5)["/M"], old.get_object(5)["/M"])
            for index in (6, 7, 8):
                self.assertEqual(old.get_object(index).get_data(), current.get_object(index).get_data())
            mark = self.inspect(saved)["PrinterMarks"][0]
            self.assertEqual([form["Selected"] for form in mark["Forms"]], [False, True, False, False])
            self.assertEqual(self.amend(saved, edit), saved)

    def test_invalid_guides_states_and_trapped_marks_do_not_mutate(self):
        for styles in (dict(MediaBox={}), dict(ArtBox=dict(Width=-1)), dict(CropBox=dict(Rgb=0x1000000)),
                       dict(TrimBox=dict(Dash=[0, 0])), dict(BleedBox=dict(Dash=[-1, 2]))):
            self.amend(printer(), dict(Pages=[dict(Page=1, BoxStyles=styles)]), fail=True)
        for states in ({"1": "Other"}, {"0": "R"}, {"0": "Missing"}):
            self.amend(printer(), dict(Pages=[dict(Page=1, PrinterMarkStates=states)]), fail=True)
        self.amend(printer(trap=True), dict(Pages=[dict(Page=1, PrinterMarkStates={"0": "Other"})]), fail=True)
        legacy = diag.base().replace(b"PDF-1.7", b"PDF-1.3")
        self.amend(legacy, dict(Pages=[dict(Page=1, BoxStyles=dict(ArtBox={}))]), fail=True)
