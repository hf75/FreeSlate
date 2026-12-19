"""Original appearance fixtures for ISO 32000-2 12.5 and 12.7, corrections 444 and 850."""
import json
import os
import subprocess
import unittest

from PIL import Image
import test_pdf as core
from test_annotations import annotations

RED, GREEN, BLUE, WHITE = (255, 0, 0), (0, 255, 0), (0, 0, 255), (255, 255, 255)
SQUARE = b"/Subtype /Square /Rect [10 10 110 80] "
BG = b"1 1 0 rg 0 0 120 90 re f"


def appearance(content, group=b"", resources=b"<< >>"):
    return core.stream(content, b"/Type /XObject /Subtype /Form /BBox [0 0 100 70] /Resources "
                       + resources + b" " + group)


def paint(rgb):
    return appearance(rgb + b" rg 0 0 100 70 re f")


def modern(data):
    ident = b"<00112233445566778899aabbccddeeff>"
    return data.replace(b"%PDF-1.7", b"%PDF-2.0", 1).replace(
        b"/Root 1 0 R >>", b"/Root 1 0 R /ID [" + ident + ident + b"] >>")


class TestStoredAppearance(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def mode(self, data, requested, *options, index=0):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "render", self.source, self.out, "72", "1",
                               "--appearance", "1", str(index), requested, *options],
                              capture_output=True, timeout=30)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(self.source.read_bytes(), data)
        self.page = json.loads((self.out / "page-1.json").read_bytes())
        with Image.open(self.out / "page-1.png") as im:
            self.rgb = im.convert("RGB")
        return self.rgb.getpixel((60, 45))

    def findings(self, data):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertTrue(proc.stdout, proc.stderr)
        return {i["Code"]: i["ObjectNumber"] for i in json.loads(proc.stdout)["Issues"]
                if i["Code"].startswith("annotation.")}

    def test_blend_over_entire_appearance_not_each_mark(self):
        # Overlap must be magenta times yellow, not magenta times cyan times yellow.
        for group in (b"", b"/Group << /S /Transparency >>", b"/Group << /S /Transparency /I true >>"):
            program = appearance(b"0 1 1 rg 0 0 70 70 re f 1 0 1 rg 30 0 70 70 re f", group)
            data = modern(annotations(SQUARE + b"/BM /Multiply /AP << /N 6 0 R >>", content=BG,
                                      more={6: program}, page=b"/Resources << >>"))
            self.assertEqual(self.render(data), RED)
            self.assertEqual(self.rgb.getpixel((20, 45)), GREEN)
            self.assertEqual(self.rgb.getpixel((100, 45)), RED)
            self.assertEqual(self.html.count("mix-blend-mode:multiply"), 1)

    def test_opacity_belongs_to_appearance_stream(self):
        # The stored appearance carries 50% fill alpha. The two annotation
        # entries must have no further effect when an AP stream exists.
        program = appearance(b"/Half gs 1 0 0 rg 0 0 100 70 re f",
                             resources=b"<< /ExtGState << /Half << /ca .5 >> >> >>")
        data = modern(annotations(SQUARE + b"/CA 0 /ca 0 /AP << /N 6 0 R >>",
                                  more={6: program}, page=b"/Resources << >>"))
        self.assertIn(self.render(data), ((255, 127, 127), (255, 128, 128)))
        self.assertEqual(self.findings(data), {})
        if os.environ.get("FREESLATE_PDF_ORACLES") == "1":
            import pymupdf
            with pymupdf.open(stream=data, filetype="pdf") as doc:
                mu = doc[0].get_pixmap().pixel(60, 45)
            subprocess.run(["pdftoppm", "-singlefile", "-png", "-r", "72", self.source, self.out / "pop"],
                           check=True, capture_output=True, timeout=30)
            with Image.open(self.out / "pop.png") as im:
                pop = im.convert("RGB").getpixel((60, 45))
            for other in (mu, pop):
                self.assertLessEqual(max(abs(c - r) for c, r in zip(self.rgb.getpixel((60, 45)), other)), 1)

    def test_blend_combines_with_preceding_annotation(self):
        data = modern(annotations(SQUARE + b"/AP << /N 7 0 R >>",
                                  SQUARE + b"/AP << /N 8 0 R >> /BM /Multiply",
                                  more={7: paint(b"1 1 0"), 8: paint(b"0 1 1")}))
        self.assertEqual(self.render(data), GREEN)

    def test_rollover_down_and_print_export(self):
        data = annotations(SQUARE + b"/F 4 /AP << /N 6 0 R /D 7 0 R /R 8 0 R >>",
                           more={6: paint(b"1 0 0"), 7: paint(b"0 1 0"), 8: paint(b"0 0 1")})
        self.assertEqual(self.mode(data, "Rollover"), BLUE)
        self.assertEqual(self.mode(data, "Down"), GREEN)
        self.assertEqual(self.mode(data, "Down", "--appearance", "1", "0", "Normal"), RED)
        self.assertEqual(self.mode(data, "Down", "--usage", "Print"), RED)
        self.assertEqual(self.mode(data, "Rollover", "--usage", "Export"), RED)
        # Two annotations may share the same AP object. The index is in the
        # original Annots array and only the selected annotation should change.
        pair = annotations(b"/Subtype /Square /Rect [0 0 40 90] /AP 7 0 R",
                           b"/Subtype /Square /Rect [40 0 100 90] /AP 7 0 R",
                           more={7: b"<< /N 8 0 R /R 9 0 R >>", 8: paint(b"1 0 0"), 9: paint(b"0 1 0")})
        self.assertEqual(self.mode(pair, "Rollover", index=1), GREEN)
        self.assertEqual(self.rgb.getpixel((20, 45)), RED)

    def test_need_appearances_respects_as_in_state_dictionaries(self):
        data = annotations(b"/Subtype /Widget /Rect [10 10 110 80] /FT /Btn /T (accept) /AS /Yes /V /Off "
                           b"/AP << /N << /Yes 6 0 R /Off 7 0 R >> /R << /Yes 8 0 R /Off 7 0 R >> >>",
                           acro=b"/Fields [5 0 R] /NeedAppearances true",
                           more={6: paint(b"1 0 0"), 7: paint(b"0 1 0"), 8: paint(b"0 0 1")})
        self.assertEqual(self.render(data), RED)
        self.assertEqual(self.mode(data, "Rollover"), BLUE)
        self.assertEqual(self.mode(data, "Down"), RED)
        self.assertEqual(self.page["Annotations"][0]["Value"], "Off")

    def test_toggle_no_view_and_invisible_flag(self):
        def sample(kind, flags):
            return annotations(b"/Subtype /" + kind + b" /Rect [10 10 110 80] /F %d /AP << /N 6 0 R >>" % flags,
                               more={6: paint(b"0 1 0")})
        self.assertEqual(self.render(sample(b"Square", 1)), GREEN)
        self.assertEqual(self.render(sample(b"FutureAnnot", 1)), WHITE)
        self.assertEqual(self.render(sample(b"FutureAnnot", 0)), GREEN)
        self.assertEqual(self.render(sample(b"Square", 288)), WHITE)
        self.assertEqual(self.mode(sample(b"Square", 288), "Rollover"), GREEN)
        self.assertEqual(self.mode(sample(b"Square", 256), "Down"), WHITE)
        self.assertEqual(self.mode(sample(b"Square", 290), "Rollover"), WHITE)
        hidden = annotations(SQUARE + b"/IC [1 0 0] /AP << /N 6 0 R >>", more={
            1: core.CATALOG[:-2] + b"/OCProperties << /OCGs [7 0 R] /D << /OFF [7 0 R] >> >> >>",
            6: appearance(b"0 1 0 rg 0 0 100 70 re f", b"/OC 7 0 R"),
            7: b"<< /Type /OCG /Name (Details) >>"})
        self.assertEqual(self.render(hidden), WHITE)
        self.assertEqual(self.mode(hidden, "Normal", "--layer", "0", "on"), GREEN)

    def test_alternate_pushbutton_captions(self):
        data = annotations(b"/Subtype /Widget /Rect [0 0 120 90] /FT /Btn /Ff 65536 "
                           b"/MK << /CA (OK) /RC (Hover) /AC (Down) >>")
        for mode, caption in (("Normal", "OK"), ("Rollover", "Hover"), ("Down", "Down")):
            self.mode(data, mode)
            self.assertEqual(self.page["Text"], caption)

    def test_path_overrides_legacy_vertices_and_ink_points(self):
        for kind in (b"Ink", b"PolyLine", b"Polygon"):
            legacy = b"/InkList [[10 10 110 10]]" if kind == b"Ink" else b"/Vertices [10 10 110 10 110 12]"
            data = modern(annotations(b"/Subtype /" + kind + b" /Rect [0 0 120 90] /C [0 0 1] /BS << /W 4 >> "
                                      b"/Path [[10 15] [10 55 110 55 110 15]] " + legacy))
            self.assertEqual(self.render(data), BLUE)
            self.assertEqual(self.rgb.getpixel((60, 80)), WHITE)
            self.assertIn("M10 15C10 55 110 55 110 15", self.html)
            self.assertEqual(self.findings(data), {})

    def test_invalid_markup_and_alternate_dictionary_diagnostics(self):
        data = modern(annotations(b"/Subtype /Ink /Rect [0 0 120 90] /Path [[1 2 3 4 5 6]] "
                                  b"/AP << /N 6 0 R /R << /On 123 >> >> /CA 2 /AS 7 /BM [/Multiply]",
                                  more={6: paint(b"1 0 0")}))
        issues = self.findings(data)
        for key in ["path", "coordinates", "opacity", "alternate", "blend", "state"]:
            self.assertEqual(issues["annotation." + key], 5)

    def test_leader_offsets_and_extensions(self):
        red = (255, 0, 0)
        for length, rows in [(22, [19, 15, 40, 45, 13]), (-22, [71, 74, 49, 45, 76])]:
            data = annotations(b"/Subtype /Line /Rect [0 0 120 90] /L [10 45 110 45] /BS << /W 2 >> "
                               b"/C [1 0 0] /LL %d /LLE 5 /LLO 4" % length)
            self.render(data)
            points = [(60, rows[0]), (10, rows[1]), (110, rows[2]), (10, rows[3]), (10, rows[4])]
            self.assertEqual([self.rgb.getpixel(pt) for pt in points], [red, red, red, WHITE, WHITE])
            if os.environ.get("FREESLATE_PDF_ORACLES") == "1":
                import pymupdf
                with pymupdf.open(stream=data, filetype="pdf") as doc:
                    image = doc[0].get_pixmap()
                    for x, y in points:
                        self.assertEqual(self.rgb.getpixel((x, y)), image.pixel(x, y))

    def test_caption_position_and_gap(self):
        common = (b"/Subtype /Line /Rect [0 0 120 90] /L [10 45 110 45] /BS << /W 2 >> "
                  b"/C [1 0 0] /Cap true /Contents (ONE TWO)")
        self.render(annotations(common + b" /CP /Inline"))
        self.assertEqual(self.page["Text"], "ONE TWO")
        self.assertEqual(self.rgb.getpixel((60, 45)), WHITE)
        first = self.page["Glyphs"][0]
        self.render(annotations(common + b" /CP /Top /CO [4 2]"))
        self.assertEqual(self.rgb.getpixel((60, 45)), RED)
        top = self.page["Glyphs"][0]
        self.assertAlmostEqual(top["X"] - first["X"], 4, delta=0.1)
        self.assertLess(top["Y"], first["Y"] - 8)

    def test_leader_and_caption_diagnostics(self):
        malformed = annotations(b"/Subtype /Line /Rect [0 0 120 90] /L [0 1 2] /LLE 7 /LLO -1 /CP /Left")
        self.assertEqual(self.findings(malformed), {
            "annotation.line": 5, "annotation.leader": 5, "annotation.caption": 5})
