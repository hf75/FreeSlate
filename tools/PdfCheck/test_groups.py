"""PDF 1.7 §11.4 transparency groups. Set FREESLATE_PDF_ORACLES=1 for MuPDF and Poppler."""
from io import BytesIO
import os
import subprocess
import unittest

from PIL import Image

import test_pdf as core


def form(content, group=b"/I true /K true", resources=b"", box=b"0 0 120 90"):
    return core.stream(content, b"/Type /XObject /Subtype /Form /BBox [" + box +
                       b"] /Group << /S /Transparency " + group + b" >> /Resources << " +
                       resources + b" >>")


STATES = (b"/ExtGState << /H << /ca .5 >> /A << /ca .5 /AIS true >> "
          b"/M << /BM /Multiply >> /Z << /ca 0 >> /S << /CA .5 >> >>")
FILL = b"1 0 0 rg 10 5 70 80 re f "
BLUE = b"0 0 1 rg 40 5 70 80 re f"
BACKGROUND = b".4 .8 .6 rg 0 0 120 90 re f "
TINT = b"/M gs 1 .5 0 rg 40 5 70 80 re f"
POINTS = ((20, 45), (60, 45), (100, 45))
BOTH = ("MuPDF", "Poppler")
WHITE = (255, 255, 255)


def grouped(content, group=b"/I true /K true", before=b"", resources=STATES, extra=None,
            external=b"/ca 1"):
    return core.pdf(before + b"/Outer gs /Layer Do", {
        3: core.PAGE[:-2] + b"/Resources << /ExtGState << /Outer << " + external +
           b" >> >> /XObject << /Layer 5 0 R >> >> >>",
        5: form(content, group, resources),
        **(extra or {})})


def oracles(data, directory):
    import pymupdf
    with pymupdf.open(stream=data, filetype="pdf") as document:
        pixmap = document[0].get_pixmap()
        yield "MuPDF", [pixmap.pixel(*p) for p in POINTS]
    result = subprocess.run(["pdftoppm", "-r", "72", "-singlefile", "-png", "-"],
                            input=data, capture_output=True, check=True, timeout=15, cwd=directory)
    with Image.open(BytesIO(result.stdout)) as reference:
        yield "Poppler", [reference.getpixel(p) for p in POINTS]


class TestGroups(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def check(self, data, expected, *, source_renderers=BOTH):
        self.render(data, export=True)
        self.assertNotIn("Knockout group approximated", self.info["Warnings"])
        actual = [self.rgb.getpixel(p) for p in POINTS]
        self.assertNear(actual, expected)
        if os.getenv("FREESLATE_PDF_ORACLES") == "1":
            # Source renderers differ on K, AIS and TK. The formula above is
            # authoritative. Check the flattened export with both in all cases.
            for label, payload, renderers in (("source", data, source_renderers),
                                             ("export", (self.out / "export.pdf").read_bytes(), BOTH)):
                for backend, reference in oracles(payload, self.out):
                    if backend in renderers:
                        with self.subTest(backend=backend, kind=label):
                            self.assertNear(actual, reference)

    def assertNear(self, pixels, reference):
        for p, actual, expected in zip(POINTS, pixels, reference, strict=True):
            self.assertLessEqual(max(abs(a-b) for a, b in zip(actual, expected)), 3,
                                 f"{p} in {pixels} should match {reference}")

    def test_isolated_knockout(self):
        for flag, overlap in [(b"true", (127, 127, 255)), (b"false", (127, 63, 191))]:
            with self.subTest(knockout=flag):
                data = grouped(b"/H gs " + FILL + BLUE, b"/I true /K " + flag)
                self.check(data, [(255, 127, 127), overlap, (127, 127, 255)],
                           source_renderers=("MuPDF",) if flag == b"true" else BOTH)

    def test_alpha_is_shape(self):
        data = grouped(FILL + b"/A gs " + BLUE)
        self.check(data, [(255, 0, 0), (127, 0, 127), (127, 127, 255)], source_renderers=("Poppler",))

    def test_empty_opacity_still_has_shape(self):
        data = grouped(FILL + b"/Z gs " + BLUE)
        self.check(data, [(255, 0, 0), WHITE, WHITE], source_renderers=())

    def test_clip_is_not_a_painting_object(self):
        data = grouped(FILL + b"q 50 0 20 90 re W n /H gs " + BLUE + b" Q")
        self.check(data, [(255, 0, 0), (127, 127, 255), WHITE], source_renderers=("MuPDF",))

    def test_stroke_uses_its_outline(self):
        data = grouped(FILL + b"/S gs 0 0 1 RG 20 w 60 5 m 60 85 l S")
        self.check(data, [(255, 0, 0), (127, 127, 255), WHITE], source_renderers=("MuPDF",))

    def test_dependent_blend_inside_translucent_group(self):
        for isolation, color in [(b"true", (179, 166, 77)), (b"false", (102, 153, 77))]:
            with self.subTest(isolated=isolation):
                data = grouped(TINT, b"/I " + isolation, BACKGROUND, external=b"/ca .5")
                self.check(data, [(102, 204, 153), color, color])
                self.assertEqual('operator="arithmetic"' in self.html, isolation == b"false")

    def test_nonisolated_knockout_uses_initial_backdrop(self):
        data = grouped(FILL + TINT, b"/I false /K true", BACKGROUND)
        self.check(data, [(255, 0, 0), (102, 102, 0), (102, 102, 0)])

    def test_group_opacity_is_applied_once(self):
        data = grouped(FILL + BLUE, b"/I true", external=b"/ca .5")
        self.check(data, [(255, 127, 127), (127, 127, 255), (127, 127, 255)])

    def test_isolate_page_before_compositing_with_paper(self):
        data = core.pdf(b"/Scr gs " + core.RED, {
            3: core.PAGE[:-2] + b"/Resources << /ExtGState << /Scr << /BM /Screen >> >> >> >>"})
        self.check(data, [(255, 0, 0)] * 3)

    def test_page_group_knockout(self):
        data = core.pdf(b"/H gs " + FILL + BLUE, {
            3: core.PAGE[:-2] + b"/Group << /S /Transparency /I false /K true >> /Resources << " +
               STATES + b" >> >>"})
        self.check(data, [(255, 127, 127), (127, 127, 255), (127, 127, 255)], source_renderers=())

    def test_soft_mask_controls_opacity(self):
        data = grouped(FILL + b"/Mask gs " + BLUE,
                       resources=b"/ExtGState << /Mask << /SMask << /S /Alpha /G 6 0 R >> >> >>",
                       extra={6: form(b"/H gs 1 g 40 0 40 90 re f", b"/I true", STATES)})
        self.check(data, [(255, 0, 0), (127, 127, 255), WHITE], source_renderers=("Poppler",))

    def test_decoded_soft_image_mask_and_stencil_have_different_shapes(self):
        image = b"/Type /XObject /Subtype /Image /Width 2 /Height 1 "
        mask = core.stream(b"\x00\x80", image + b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        blue = core.stream(b"\x00\x00\xff" * 2, image + b"/ColorSpace /DeviceRGB /BitsPerComponent 8 /SMask 7 0 R")
        stencil = core.stream(b"\x80", image + b"/ImageMask true /BitsPerComponent 1")
        for objects, expected in [({6: blue, 7: mask}, [WHITE, (127, 127, 255), (127, 127, 255)]),
                                  ({6: stencil}, [(255, 0, 0), (0, 0, 255), (0, 0, 255)])]:
            with self.subTest(soft=7 in objects):
                data = grouped(core.RED + b" 0 0 1 rg 120 0 0 90 0 0 cm /Pic Do",
                               resources=b"/XObject << /Pic 6 0 R >>", extra=objects)
                self.check(data, expected, source_renderers=() if 7 in objects else BOTH)

    def test_combined_stroke_knocks_out_its_own_fill(self):
        data = grouped(b"/H gs /S gs 0 0 1 RG 1 0 0 rg 20 w 5 5 60 80 re B", b"/I true")
        self.check(data, [(255, 127, 127), (127, 127, 255), WHITE], source_renderers=("MuPDF",))

    def test_explicit_colour_key_overrides_current_soft_mask(self):
        image = core.stream(b"\xff\x00\x00\x00\x00\xff",
                            b"/Type /XObject /Subtype /Image /Width 2 /Height 1 /ColorSpace /DeviceRGB "
                            b"/BitsPerComponent 8 /Mask [255 255 0 0 0 0]")
        data = grouped(b"/Empty gs 120 0 0 90 0 0 cm /Pic Do", b"/I true",
                       resources=b"/XObject << /Pic 6 0 R >> /ExtGState << /Empty << "
                                 b"/SMask << /S /Alpha /G 7 0 R >> >> >>",
                       extra={6: image, 7: form(b"", b"/I true")})
        self.check(data, [WHITE, (0, 0, 255), (0, 0, 255)], source_renderers=())

    def test_alpha_shape_blends_against_the_initial_backdrop(self):
        data = grouped(FILL + b"/A gs " + TINT, b"/I false /K true", BACKGROUND)
        self.check(data, [(255, 0, 0), (179, 51, 0), (102, 153, 77)], source_renderers=())

    def test_outer_blend_applied_after_backdrop_removal(self):
        data = grouped(TINT, b"/I false", BACKGROUND, external=b"/ca .5 /BM /Screen")
        self.check(data, [(102, 204, 153), (133, 214, 153), (133, 214, 153)])

    def test_nonisolated_alpha_under_parent_clip(self):
        data = grouped(b"/H gs " + TINT, b"/I false", BACKGROUND + b"30 0 50 90 re W n ",
                       external=b"/ca .5")
        self.check(data, [(102, 204, 153), (102, 178, 115), (102, 204, 153)])

    def test_nested_group_in_knockout_ignores_earlier_sibling(self):
        data = grouped(FILL + b"/Inner Do", b"/I false /K true", BACKGROUND,
                       resources=b"/XObject << /Inner 6 0 R >>", extra={6: form(TINT, b"/I false", STATES)})
        self.check(data, [(255, 0, 0), (102, 102, 0), (102, 102, 0)], source_renderers=("MuPDF",))

    def test_knockout_group_inside_tiling_cell(self):
        data = core.pdf(b"/Pattern cs /P scn 0 0 120 90 re f", {
            3: core.PAGE[:-2] + b"/Resources << /Pattern << /P 5 0 R >> >> >>",
            5: core.stream(b".25 0 0 .33333333 0 0 cm /Layer Do",
                           b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 "
                           b"/BBox [0 0 30 30] /XStep 30 /YStep 30 /Resources << /XObject << /Layer 6 0 R >> >>"),
            6: form(core.RED + b" /H gs 0 0 1 rg 30 0 60 90 re f", resources=STATES)})
        self.check(data, [(127, 127, 255), (255, 0, 0), (127, 127, 255)], source_renderers=("MuPDF",))

    def test_nonisolated_group_with_partially_transparent_backdrop(self):
        data = grouped(b"/H gs 1 0 0 rg 0 0 120 90 re f /Inner Do", b"/I true", BACKGROUND,
                       resources=STATES + b" /XObject << /Inner 6 0 R >>",
                       extra={6: form(TINT, b"/I false", STATES)})
        self.check(data, [(179, 102, 76), (217, 83, 38), (217, 83, 38)])

    def test_overlapping_glyphs_honor_text_knockout(self):
        for tk, overlap in [(b"", (127, 127, 255)), (b"/TK false", (127, 63, 191))]:
            with self.subTest(text_knockout=tk):
                data = core.pdf(b"/H gs BT /F 70 Tf 1 0 0 rg 1 0 0 1 45 20 Tm (H) Tj "
                                b"0 0 1 rg 1 0 0 1 45 20 Tm (H) Tj ET", {
                    3: core.PAGE[:-2] + b"/Resources << /ExtGState << /H << /ca .5 " + tk +
                       b" >> >> /Font << /F << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> >>"})
                self.check(data, [WHITE, overlap, WHITE], source_renderers=BOTH if tk else ())


if __name__ == "__main__":
    unittest.main()
