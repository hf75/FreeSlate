"""ISO 32000-1/-2 rectangles, number trees and page labelling ranges."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks


class TestRectanglesAndLabels(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate
    render = core.TestImport.render

    def test_page_rectangles_either_diagonal_and_inherited_corners(self):
        for modern in (False, True):
            objects = {2: b"<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [120 90 0 0] "
                          b"/CropBox [0 90 120 0] >>",
                       3: b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 4 0 R "
                          b"/TrimBox [5 0 R 5 5 85] /BleedBox [115 85 5 5] /ArtBox [5 85 115 5] >>",
                       5: b"115"}
            data = checks.base(extra=objects, v20=modern)
            self.validate(data)
            page = self.inspect(data)["Page"]
            for key in ["MediaBox", "CropBox"]:
                self.assertEqual(page[key], [0, 0, 120, 90])
            for key in ["TrimBox", "BleedBox", "ArtBox"]:
                self.assertEqual(page[key], [5, 5, 115, 85])
            self.assertEqual(self.render(data), (255, 0, 0))

    def test_rectangle_degenerate_and_invalid_coordinates(self):
        for modern in (False, True):
            def page(box):
                return checks.base(extra={3: doc.page(b"/Resources << >> /ArtBox " + box)}, v20=modern)
            data = page(b"[20.5 77 20.5 -1]")
            self.validate(data)
            self.assertEqual(self.inspect(data)["Page"]["ArtBox"], [20.5, -1, 20.5, 77])
            for box in (b"[0 10 20]", b"[0 10 20 /Zero]", b"[0 10 null 20]", b"[0 10 20 30 40]"):
                self.validate(page(box), "PageRectangle")

    def test_reversed_form_rectangle_clips_painted_content(self):
        for modern in (False, True):
            def sample(corners):
                return checks.base(b"/F Do", extra={
                    3: doc.page(b"/Resources << /XObject << /F 5 0 R >> >>"),
                    5: core.stream(core.RED, b"/Type /XObject /Subtype /Form /Resources << >> /BBox [" +
                                   corners + b"]")}, v20=modern)
            for box in (b"120 0 0 90", b"120 90 0 0"):
                data = sample(box)
                self.validate(data)
                self.assertEqual(self.render(data), (255, 0, 0))
            self.assertNotEqual(self.render(sample(b"5 5 0 0")), (255, 0, 0))

    def test_page_label_tree_multiple_ranges_and_prefixes(self):
        for modern in (False, True):
            data = checks.base(extra={
                1: doc.catalog(b"/PageLabels << /Kids [10 0 R 11 0 R] >>"),
                2: b"<< /Type /Pages /Kids [3 0 R 5 0 R 6 0 R 7 0 R 8 0 R 9 0 R] /Count 6 "
                   b"/MediaBox [0 0 120 90] /Resources << >> >>",
                5: core.PAGE, 6: core.PAGE, 7: core.PAGE, 8: core.PAGE, 9: core.PAGE,
                10: b"<< /Limits [0 2] /Nums [0 12 0 R 2 << /P (Cover) >>] >>",
                11: b"<< /Limits [3 5] /Nums [3 << /S /A /St 26 >> 5 << >>] >>",
                12: b"<< /Type /PageLabel /P <feff03a9002d> /S /r /St 4 >>"}, v20=modern)
            self.validate(data)
            labels = [self.inspect(data, str(p))["Page"]["Label"] for p in range(1, 7)]
            self.assertEqual(labels, ["Ω-iv", "Ω-v", "Cover", "Z", "AA", ""])

    def test_page_label_dictionary_types_and_start(self):
        for modern in (False, True):
            def label(value):
                return checks.base(extra={1: doc.catalog(b"/PageLabels << /Nums [0 5 0 R] >>"),
                                          5: value}, v20=modern)
            self.validate(label(b"<< /S /D /P (P-) /St 1 >>"))
            self.validate(label(b"[]"), "PageLabelDictionary")
            errors = self.validate(label(b"<< /Type /Other /S (D) /St 1.0 /P /Number >>"),
                                   "PageLabelType", "PageLabelStyle", "PageLabelStart", "PageLabelPrefix")
            self.assertEqual((errors["PageLabelStart"]["ObjectNumber"], errors["PageLabelStart"]["Clause"]),
                             (5, "12.4.2"))
            self.validate(label(b"<< /S /Z /St 0 >>"), "PageLabelStyle", "PageLabelStart")
            self.validate(label(b"<< /P <feffd800> >>"), "TextEncoding")

    def test_page_label_ranges_must_belong_to_stored_pages(self):
        for modern in (False, True):
            def tree(entries):
                return checks.base(extra={1: doc.catalog(b"/PageLabels << /Nums [" + entries + b"] >>")},
                                   v20=modern)
            self.validate(tree(b"0 << >> 1 << >>"), "PageLabelIndex")
            self.validate(tree(b"-1 << >> 0 << >>"), "FirstPageLabel", "PageLabelIndex")
            self.validate(tree(b"0 << >> 0 << >>"), "TreeOrder")
            invalid = tree(b"0 << /P (front) >> 0.5 << /P (bad) >>")
            self.validate(invalid, "TreeKey")
            self.assertEqual(self.inspect(invalid)["Page"]["Label"], "front")
