"""Independent observations of advances, glyph geometry and missing metrics."""
import json
import subprocess
import unittest

from PIL import Image, ImageChops

import test_document as doc
import test_fonts as fonts
import test_form_validation as forms
import test_pdf as core
import test_pdf_local_fonts as local
import test_rich_font_names as rich
import test_validation as diag
from test_pdf_metadata import packet


def mark(name, code, subtype=b"Type1", width=None):
    entries = b"/Type /Font /Subtype /" + subtype + b" /Encoding /WinAnsiEncoding /BaseFont /" + name
    extra = {}
    if width is not None:
        entries += b" /FirstChar %d /LastChar %d /Widths 7 0 R /FontDescriptor 6 0 R" % (code, code)
        extra = {
            6: (b"<< /Type /FontDescriptor /FontName /%s /Flags 32 /ItalicAngle 0 /StemV 88 "
                b"/CapHeight 718 /Ascent 718 /Descent -207 /FontBBox [-170 -225 1117 931] >>" % name),
            7: b"[%d]" % width,
        }
    return fonts.document(b"<< " + entries + b" >>", b"<%02X%02X>" % (code, code), extra, size=100)


class TestStandardGlyphFit(unittest.TestCase):
    setUp = core.TestImport.setUp
    shelf = local.TestPdfLocalFonts.shelf
    probe = local.TestPdfLocalFonts.probe
    verify = local.TestPdfLocalFonts.verify

    def test_core_glyph_advance_and_origin(self):
        for name, code, model, units, char in (
                (b"Helvetica", 183, "Helvetica", 278, "\u00b7"),
                (b"Helvetica", 175, "Helvetica", 333, "\u00af"),
                (b"Times-Roman", 183, "Times-Roman", 250, "\u00b7")):
            with self.subTest(name=name, code=code):
                data = mark(name, code)
                report = self.verify(data)
                evidence, = report["LocalFonts"]
                self.assertTrue(report["Completed"], report["Issues"])
                self.assertEqual(evidence["Reference"], "Standard")
                self.assertEqual(evidence["StandardFace"], model)
                self.assertEqual((evidence["FittedToStandardBox"], evidence["FirstFittedCode"]), (2, code))
                self.assertEqual((evidence["Checked"], evidence["Unverified"]), (0, 0))
                self.assertGreater(evidence["MaximumAdvanceDifference"], 50)
                self.assertIn("StandardGlyphFit", {i["Code"] for i in report["PortabilityAdvice"]})
                disk = self.probe(data, "local-fonts", self.shelf)
                self.assertEqual(disk, self.probe(data, "local-fonts", self.shelf, "--memory"))
                self.assertEqual(disk["Text"], char * 2)
                self.assertAlmostEqual(disk["Glyphs"][1]["X"], 10 + units/10)
                self.assertEqual(disk["Glyphs"][0]["Id"], disk["Glyphs"][1]["Id"])

    def test_independent_standard_ink_rectangles(self):
        # The source PDF is 120 x 90 pt, origin (10,12), size 100 pt. Compare
        # the union of two actual raster outlines with the published AFM boxes.
        for code, advance, bounds in ((183, 278, (77,190,202,315)), (175, 333, (10,627,323,684))):
            data = mark(b"Helvetica", code)
            self.source.write_bytes(data)
            proc = subprocess.run([*core.CHECK, "render", self.source, self.out, "288", "1",
                                   "--font-directory", self.shelf], capture_output=True, timeout=40)
            self.assertEqual(proc.returncode, 0, proc.stderr)
            page = json.loads((self.out / "page-1.json").read_bytes())
            with Image.open(self.out / "page-1.png") as image:
                self.assertEqual(image.size, (480, 360))
                ink = ImageChops.invert(image.convert("L")).point(lambda x: 255 if x >= 128 else 0)
                actual = ink.getbbox()
                self.assertIsNotNone(actual)
                left, bottom, right, top = bounds
                expected = (40+.4*left, 312-.4*top, 40+.4*(advance+right), 312-.4*bottom)
                for observed, target in zip(actual, expected):
                    self.assertAlmostEqual(observed, target, delta=1.5)
            self.assertEqual([g["CharacterCode"] for g in page["Glyphs"]], [code, code])

    def test_declared_alias_requires_independent_width(self):
        for name, advance in ((b"ArialMT", 278), (b"TimesNewRomanPSMT", 250)):
            for width in (advance, advance + 20):
                data = mark(name, 183, b"TrueType", width)
                report = self.verify(data)
                evidence, = report["LocalFonts"]
                self.assertEqual(evidence["Reference"], "Declared")
                self.assertEqual(evidence["ObjectNumber"], 5)
                good = width == advance
                self.assertEqual(report["Completed"], good)
                self.assertEqual(evidence["FittedToStandardBox"], 2 if good else 0)
                self.assertEqual(evidence["Unverified"], 0 if good else 2)
                self.assertAlmostEqual(self.probe(data, "local-fonts", self.shelf)["Glyphs"][1]["X"],
                                       10 + width/10)
                if not good:
                    self.assertEqual(evidence["FirstUnverifiedCode"], 183)
                    self.assertTrue(any(i["Severity"] == "Limitation" for i in report["Issues"]))

    def test_invalid_simple_interval_has_no_fitted_evidence(self):
        for changed in (b"/LastChar 184", b"/LastChar /No"):
            data = mark(b"Helvetica", 183, width=278).replace(b"/LastChar 183", changed)
            report = self.verify(data)
            self.assertFalse(report["Completed"])
            self.assertFalse(report["LocalFonts"])
            self.assertIn("font.widths", {i["Code"] for i in report["Issues"]})
            self.assertNotIn("StandardGlyphFit", {i["Code"] for i in report["PortabilityAdvice"]})

    def test_local_inventory_controls_rich_family_choice(self):
        for modern in (False, True):
            # The helper writes an unmarked PDF string. Spell the accent using
            # CSS escapes so the same bytes are meaningful in both editions.
            data = rich.field(r"font:10pt 'Curun\ed r CF', F0", modern)
            for directory, expected in ((self.shelf, 6), (self.shelf / "ArimoCF", 9.44)):
                result = self.probe(data, "local-fonts", directory)
                self.assertEqual(result, self.probe(data, "local-fonts", directory, "--memory"))
                self.assertEqual(result["Text"], "WW")
                a, b = result["Glyphs"]
                self.assertAlmostEqual(b["X"] - a["X"], expected, delta=.01)

    def test_pdf20_standard_recovery_keeps_file_error(self):
        for suffix in (b"", b" /FirstChar 65"):
            data = diag.base(b"BT /A 14 Tf 10 40 Td (AB) Tj ET", {
                1: doc.catalog(b"/Metadata 6 0 R"),
                3: doc.page(b"/Resources << /Font << /A 5 0 R >> >>"),
                5: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica" + suffix + b" >>",
                6: core.stream(packet(), b"/Type /Metadata /Subtype /XML")}, True)
            r = self.verify(data)
            self.assertEqual(r["Outcome"], "ViolationsFound")
            self.assertIn(("font.requiredMetrics", 5, "Error"),
                          {(i["Code"], i["ObjectNumber"], i["Severity"]) for i in r["Issues"]})
            self.assertEqual(r["Completed"], not suffix)
            if not suffix:
                face, = r["LocalFonts"]
                self.assertEqual((face["Reference"], face["Checked"]), ("StandardRecovery", 2))
                self.assertIn("StandardFontRecovery", {i["Code"] for i in r["PortabilityAdvice"]})
            else:
                self.assertFalse(r["LocalFonts"])

    def test_additional_trusted_inventory(self):
        # Exact PostScript names are resolved only from the paths supplied by the caller.
        data = mark(b"ArimoCF-Regular", 65, b"TrueType", 667)
        first = self.shelf / "TinosCF"
        second = self.shelf / "ArimoCF"
        self.assertFalse(self.verify(data, first)["Completed"])
        both = self.probe(data, "validate-with-options", "8192", "-", first, second)
        self.assertTrue(both["Completed"], both["Issues"])
        face, = both["LocalFonts"]
        self.assertEqual((face["Source"], face["Family"], face["Checked"]), ("LocalName", "Arimo CF", 2))
        self.assertNotIn(str(second), json.dumps(both))

    def test_generated_appearance_default_is_not_an_input_font(self):
        data = forms.form(forms.WIDGET.replace(b"[0 0 0 0]", b"[4 10 98 29]") + b"/FT /Tx /T (Test) /V (A)",
                          annots=b"[5 0 R]")
        r = self.verify(data)
        self.assertIn("Appearance", {f["Reference"] for f in r["LocalFonts"]})
        self.assertFalse(any(i["Message"].startswith("Substituted font Helvetica") for i in r["Issues"]))
        malformed = self.verify(fonts.document(b"<< /Type /Font /BaseFont /Helvetica >>"))
        self.assertFalse(malformed["Completed"])
        self.assertFalse(malformed["LocalFonts"])
