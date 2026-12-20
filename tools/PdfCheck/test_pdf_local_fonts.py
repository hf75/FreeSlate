"""Local and in-memory PDF substitutes, independent of installed fonts."""
import json
from pathlib import Path
import unittest

import test_fonts as fonts
import test_pdf as core
import test_document as doc
import test_validation as diag
from test_pdf_metadata import packet


def simple(name):
    return fonts.document(b"<< /Type /Font /Subtype /Type1 /BaseFont /" + name + b" >>")


def explicit(width=667, face=b"Helvetica", code=b"AB"):
    return diag.base(b"BT /A 24 Tf 12 35 Td (" + code + b") Tj ET", {
        1: doc.catalog(b"/Metadata 7 0 R"),
        3: doc.page(b"/Resources << /Font << /A 5 0 R >> >>"),
        5: (b"<< /Type /Font /Subtype /Type1 /BaseFont /%s /FirstChar 65 /LastChar 66 "
            b"/Widths [667 %d] /Encoding /WinAnsiEncoding /FontDescriptor 6 0 R >>" % (face, width)),
        6: (b"<< /Type /FontDescriptor /FontName /%s /Flags 32 /ItalicAngle 0 /StemV 88 "
            b"/CapHeight 718 /Ascent 718 /Descent -207 /FontBBox [-170 -225 1117 931] >>" % face),
        7: core.stream(packet(), b"/Type /Metadata /Subtype /XML")}, True)


class TestPdfLocalFonts(unittest.TestCase):
    setUp = core.TestImport.setUp
    shelf = Path(core.CHECK[1]).resolve().parent / "Pdf" / "Fonts"

    def probe(self, data, verb, *args):
        self.source.write_bytes(data)
        proc = core.probe(verb, self.source, *args, timeout=40)
        self.assertIn(proc.returncode, (0, 1, 3), proc.stderr)
        self.assertEqual(self.source.read_bytes(), data)
        return json.loads(proc.stdout)

    def verify(self, data, folder=None):
        return self.probe(data, "validate-with-options", "8192", "-", folder or self.shelf)

    def test_symbol_twin_uses_named_slots(self):
        folder = self.shelf / "Countersign"
        for data, labels, expected in (
                (simple(b"Symbol"), "\u0391\u0392", [36, 37]),
                (fonts.document(b"<< /Type /Font /Subtype /Type1 /BaseFont /Symbol "
                                b"/Encoding << /Differences [65 /Beta /alpha] >> >>"), "\u0392\u03b1", [37, 68])):
            disk = self.probe(data, "local-fonts", folder)
            self.assertEqual(disk, self.probe(data, "local-fonts", folder, "--memory"))
            self.assertEqual(disk["Text"], labels)
            self.assertEqual([g["Id"] for g in disk["Glyphs"]], expected)
            report = self.verify(data, folder)
            evidence, = report["LocalFonts"]
            self.assertEqual((evidence["Family"], evidence["Checked"], evidence["Unverified"]),
                             ("Countersign", 2, 0))

    def test_isolated_standard_metric_twins(self):
        for name, family in ((b"Helvetica", "Arimo CF"), (b"Times-Italic", "Tinos CF"),
                             (b"Courier-BoldOblique", "Curunír CF")):
            with self.subTest(name=name):
                report = self.verify(simple(name))
                self.assertEqual(report["Outcome"], "NoViolationsDetected", report["Issues"])
                face, = report["LocalFonts"]
                self.assertEqual((face["Family"], face["Source"]), (family, "MetricTwin"))
                self.assertEqual((face["Checked"], face["Unverified"]), (2, 0))
                self.assertLessEqual(face["MaximumAdvanceDifference"], 1)
                self.assertIn("LocalFontMetrics", {w["Code"] for w in report["PortabilityAdvice"]})

    def test_local_width_mismatch_and_unused_codes(self):
        for width, shown, expected in ((667, b"AB", True), (780, b"A", True), (780, b"AB", False)):
            data = explicit(width, code=shown)
            report = self.verify(data)
            face, = report["LocalFonts"]
            self.assertEqual(report["Completed"], expected)
            self.assertEqual(face["Checked"], len(shown) - int(not expected))
            self.assertEqual(face["Unverified"], int(not expected))
            if not expected:
                self.assertGreater(face["MaximumAdvanceDifference"], 110)
                self.assertEqual([i["Code"] for i in report["Issues"]], ["ReaderWarning"])
        default = self.probe(explicit(), "validate")
        self.assertEqual(default["Outcome"], "NoViolationsDetected")
        self.assertEqual(default["LocalFonts"][0]["Checked"], 2)

    def test_missing_width_inkless_space(self):
        data = explicit(code=b"A B")
        result = self.verify(data)
        face, = result["LocalFonts"]
        self.assertEqual((face["Checked"], face["BlankSpaceOverrides"], face["Unverified"]), (2, 1, 0))
        self.assertGreater(face["MaximumAdvanceDifference"], 277)
        self.assertTrue(result["Completed"])
        self.assertIn("MissingWidth", {i["Code"] for i in result["PortabilityAdvice"]})
        glyphs = self.probe(data, "local-fonts", self.shelf)["Glyphs"]
        self.assertAlmostEqual(glyphs[1]["X"], glyphs[2]["X"])
        nonblank = self.verify(explicit(code=b"AC"))
        self.assertFalse(nonblank["Completed"])
        self.assertEqual(nonblank["LocalFonts"][0]["FirstUnverifiedCode"], 67)

    def test_blank_twin_placeholder_cannot_supply_ink(self):
        # The Arimo CF face has a named but inkless fill0531 for Armenian AYB.
        font = (b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica "
                b"/Encoding << /Differences [65 /uni0531] >> >>")
        data = fonts.document(font, b"(A)")
        glyph, = self.probe(data, "local-fonts", self.shelf)["Glyphs"]
        self.assertEqual(glyph["Id"], 0)
        self.assertFalse(self.verify(data)["Completed"])

    def test_font_inventory_cannot_mask_an_unknown_face(self):
        for data, folder in ((simple(b"Helvetica"), self.out), (simple(b"UnknownOfficeFace"), self.shelf),
                             (simple(b"Helvetica-Bold"), self.out)):
            report = self.verify(data, folder)
            self.assertFalse(report["Completed"])
            self.assertFalse(report["LocalFonts"])
            self.assertTrue(any("Substituted font" in issue["Message"] for issue in report["Issues"]))

    def test_memory_twins_keep_style_and_pdf_advances(self):
        rasters = set()
        for name, width in ((b"Helvetica", 667), (b"Helvetica-Bold", 722), (b"Helvetica-Oblique", 667)):
            data = simple(name)
            disk = self.probe(data, "local-fonts", self.shelf)
            memory = self.probe(data, "local-fonts", self.shelf, "--memory")
            self.assertEqual(memory, disk)
            self.assertEqual(disk["Warnings"], [f"Substituted font {name.decode()} (Arimo CF)"])
            self.assertEqual(disk["Text"], "AB")
            self.assertTrue(all(g["Id"] for g in disk["Glyphs"]))
            self.assertAlmostEqual(disk["Glyphs"][1]["X"], 10 + width * .05)
            rasters.add(disk["Raster"])
        self.assertEqual(len(rasters), 3)

    def test_embedded_program_wins_over_the_inventory(self):
        data = fonts.embedded(*fonts.type1(False), fmt=b"FontFile")
        shown = self.probe(data, "local-fonts", self.shelf, "--memory")
        self.assertEqual(shown, self.probe(data, "local-fonts", self.out))
        self.assertFalse(any("Substituted font" in item for item in shown["Warnings"]))
        self.assertFalse(self.verify(data)["LocalFonts"])
