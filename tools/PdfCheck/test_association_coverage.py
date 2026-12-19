"""Geometry at 72 dpi, in page coordinates. No external files are opened."""
import base64
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_layer_usage as layers
from test_association_marks import BODY, RES, PROPERTIES, FORM, TYPE3, named


def covered(data, index=0, dpi=72, page=1):
    return subprocess.run([*core.CHECK, "file-coverage", data, str(page), str(index), str(dpi)],
                          capture_output=True, timeout=30)


class TestAssociationCoverage(unittest.TestCase):
    setUp = core.TestImport.setUp

    def coverage(self, data, index=0, dpi=72):
        self.source.write_bytes(data)
        proc = covered(self.source, index, dpi)
        self.assertEqual(self.source.read_bytes(), data)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        plane = json.loads(proc.stdout)
        alpha = base64.b64decode(plane["Alpha"])
        w, h = plane["Width"], plane["Height"]
        self.assertEqual(len(alpha), w*h)
        box = plane["Bounds"]
        return (None if not box else tuple(box[k] for k in ("Left", "Top", "Width", "Height"))), alpha

    def test_file_coverage_nested_clips_and_other_paint(self):
        data = named(b"0 0 120 90 re f q 10 5 20 50 re W n /AF /MF BDC 0 10 80 20 re f "
                     b"/AF /MF BDC 15 42 13 40 re f EMC EMC Q 1 g 0 0 120 90 re f")
        outer, full = self.coverage(data)
        inside, part = self.coverage(data, 1)
        self.assertEqual((outer, inside), ((10, 35, 20, 45), (15, 35, 13, 13)))
        self.assertEqual((full.count(255), part.count(255)), (569, 169))
        self.assertEqual(full[120*50+20], 0)

    def test_file_coverage_rotated_cross_stream(self):
        data = named(b"/AF /MF", {3: doc.page(RES + b"/Rotate 90 /UserUnit 2").replace(b"4 0 R", b"[4 0 R 8 0 R]"),
                                  8: core.stream(b"BDC 8 12 30 25 re f EMC")})
        box, band = self.coverage(data, dpi=144)
        self.assertEqual(box, (24, 16, 50, 60))
        self.assertEqual(band.count(255), 50*60*4)

    def test_file_coverage_hidden_form_precedes_repeated_form(self):
        data = named(b"/OC /H BDC /F Do EMC 1 0 0 1 30 20 cm /F Do 1 0 0 1 25 0 cm /F Do",
                     {1: layers.catalog(b"9 0 R", extra=b"/OFF [9 0 R]"),
                      3: doc.page(b"/Resources << /XObject << /F 8 0 R >> /Properties << /H 9 0 R >> >>"),
                      8: core.stream(BODY, FORM + RES + b"/Group << /S /Transparency >>"),
                      9: layers.group(b"hidden")})
        self.assertEqual([self.coverage(data, i)[0] for i in [1, 2, 3]],
                         [None, (30, 60, 10, 10), (55, 60, 10, 10)])

    def test_file_coverage_annotation_selected_state_only(self):
        data = named(b"", {3: doc.page(RES + b"/Annots [8 0 R 10 0 R]"),
            8: b"<< /Subtype /Stamp /AS /On /Rect [20 35 40 55] "
               b"/AP << /N << /Off 9 0 R /On 9 0 R >> /R 9 0 R >> >>",
            9: core.stream(BODY, FORM.replace(b"120 90", b"10 10") + RES),
            10: b"<< /Subtype /Stamp /Rect [80 10 90 40] /AP << /N 9 0 R >> >>"})
        self.assertEqual([self.coverage(data, i)[0] for i in range(4)],
                         [None, (20, 35, 20, 20), None, (80, 50, 10, 30)])

    def test_file_coverage_glyph_byte_and_tj_component(self):
        face = TYPE3.replace(b"6 0 R", b"9 0 R").replace(b"7 0 R", b"10 0 R")[:-2] + RES + b">>"
        data = named(b"BT /F 50 Tf 1 0 0 1 5 5 Tm [(AA) 100 (A)] TJ ET", {
            3: doc.page(b"/Resources << /Font << /F 8 0 R >> >>"), 8: face,
            9: core.stream(b"80 0 d0 " + BODY), 10: core.stream(b"80 0 d0 " + BODY)})
        self.assertEqual([self.coverage(data, i)[0] for i in range(3)],
                         [(5, 80, 5, 5), (45, 80, 5, 5), (80, 80, 5, 5)])

    def test_file_coverage_tiling_paint_reuses_selected_brush(self):
        tile = b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 20 20] /XStep 20 /YStep 20 "
        data = named(b"/Pattern cs /T scn 0 0 40 20 re f 60 0 20 20 re f /T scn 40 60 20 20 re f", {
            3: doc.page(b"/Resources << /Pattern << /T 8 0 R >> >>"), 8: core.stream(BODY, tile + RES)})
        first, a = self.coverage(data)
        second, b = self.coverage(data, 1)
        self.assertEqual((first, second), ((0, 80, 70, 10), (40, 20, 10, 10)))
        self.assertEqual((a.count(255), b.count(255)), (300, 100))

    def test_file_coverage_earlier_mask_and_mask_fragment(self):
        data = named(b"/M gs /AF /MF BDC 0 0 120 90 re f EMC", {
            3: doc.page(b"/Resources << " + PROPERTIES + b"/ExtGState << /M << /SMask << /S /Alpha /G 8 0 R >> >> >> >>"),
            8: core.stream(BODY + b" 35 50 12 13 re f", FORM + RES + b"/Group << /S /Transparency >>")})
        inside, a = self.coverage(data)
        covered_box, b = self.coverage(data, 1)
        self.assertEqual((inside, covered_box), ((0, 80, 10, 10), (0, 27, 47, 63)))
        self.assertEqual((a.count(255), b.count(255)), (100, 256))

    def test_file_coverage_point_missing_and_density_limits(self):
        self.source.write_bytes(named(b"/Span /MF DP " + BODY))
        for index, dpi in [(0, 72), (-1, 72), (2, 72), (1, 0), (1, 9600)]:
            proc = covered(self.source, index, dpi)
            self.assertEqual((proc.returncode, proc.stdout), (2, b""))
