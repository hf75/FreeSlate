"""Device-space curves, stroke adjustment, smoothness and tiling graphics state."""
import re
import unittest

import test_pdf as core
import test_validation as validation


def document(program, resources=b"", objects=None):
    page = core.PAGE[:-2] + b"/Resources << " + resources + b" >> >>"
    return core.pdf(program, {3: page, **(objects or {})})


CURVE = b"10 10 m 10 80 110 80 110 10 c S "
PATTERN = b"/Pattern << /P 5 0 R >>"
TILE = b"/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 20 20] /XStep 20 /YStep 20 /Resources << >>"
PAINT = b"/Pattern cs /P scn 0 0 120 90 re f"


class TestGraphicsPrecision(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = validation.TestValidation.validate

    def paths(self):
        return re.findall(r'<path d="([^"]*)"', self.html)

    def test_flatness_i_fl_restore_and_zero(self):
        data = document(CURVE + b".5 i " + CURVE + b"q /Fine gs " + CURVE + b"Q " + CURVE + b"/Auto gs " + CURVE,
                        b"/ExtGState << /Fine << /FL .02 >> /Auto << /FL 0 >> >>")
        self.render(data)
        native, coarse, fine, restored, automatic = self.paths()
        self.assertIn("C", native)
        self.assertEqual(native, automatic)
        self.assertEqual(coarse, restored)
        self.assertNotIn("C", coarse + fine)
        self.assertGreater(fine.count("L"), coarse.count("L"))
        self.validate(data)

    def test_flatness_after_affine_transform_bounds_deviation(self):
        # The HTML layout has 96 CSS pixels per inch. Test independent
        # nearest segment distances from true cubic samples in that space.
        self.render(document(b".08 i " + CURVE + b"q 4 1 1 3 0 0 cm " + CURVE + b"Q"))
        plain, transformed = self.paths()
        self.assertGreater(transformed.count("L"), plain.count("L"))

        def mapping(x, y):
            return complex(4*x + y, x + 3*y) * (96/72)

        points = [mapping(*map(float, p.split())) for p in transformed[1:].split("L")]
        def distance(z, a, b):
            t = max(0, min(1, ((z-a)/(b-a)).real))
            return abs(z - (a + t*(b-a)))
        for i in range(251):
            t = i / 250
            z = mapping(10 + 100*t*t*(3-2*t), 10 + 210*t*(1-t))
            self.assertLessEqual(min(distance(z, a, b) for a, b in zip(points, points[1:])), .08001)

    def test_flatness_close_shorthand_and_clip(self):
        self.render(document(b"1 i 5 5 8 8 re 10 10 m 10 80 60 80 v 110 80 110 10 y h "
                             b"40 40 m 60 10 80 40 40 40 c W* n 0 0 120 90 re f"))
        clip = self.paths()[0]
        self.assertTrue(clip.startswith("M5 5h8v8h-8ZM10 10L"), clip)
        self.assertIn("L60 80L", clip)
        self.assertIn("L110 10ZM40 40L", clip)
        self.assertTrue(clip.endswith("L40 40"))
        self.assertIn('clip-rule="evenodd"', self.html)
        self.assertNotIn("C", clip)

    def test_flatness_budget_falls_back_to_complete_curves(self):
        # The approximation would exceed the per-path segment ceiling.
        self.render(document(b".00000002 i " + CURVE + b"0 i " + CURVE))
        self.assertIn("C", self.paths()[0])
        self.assertEqual(*self.paths())
        self.assertFalse(self.info["Warnings"])

    def test_flatness_in_form_and_tiling_parent(self):
        form = core.stream(b".01 i " + CURVE, b"/Subtype /Form /BBox [0 0 120 90] /Resources << >>")
        cell = core.stream(b"1 0 0 RG " + CURVE, TILE)
        self.render(document(b".5 i /F Do " + CURVE + PAINT,
                             b"/XObject << /F 6 0 R >> " + PATTERN, {5: cell, 6: form}))
        paths = [p for p in self.paths() if p.startswith("M10 10")]
        self.assertGreater(paths[0].count("L"), paths[1].count("L"))
        self.assertIn("C", paths[2])

    def test_adjusted_strokes_use_device_pixels(self):
        data = document(b"1.2 w q /A gs 0 10.2 m 120 10.2 l 0 20.8 m 120 20.8 l S "
                        b"q 2 0 0 1 0 0 cm 15.1 30 m 15.1 70 l S Q Q 0 80.2 m 120 80.2 l S",
                        b"/ExtGState << /A << /SA true >> >>")
        self.render(data)
        self.assertEqual(self.html.count('shape-rendering="crispEdges"'), 2)
        def rows(top):
            return [self.rgb.getpixel((60, y))[0] for y in range(top, top + 5)]
        self.assertEqual(rows(77), [255, 255, 0, 255, 255])
        self.assertEqual(rows(67), [255, 255, 0, 255, 255])
        self.assertEqual([self.rgb.getpixel((x, 45))[0] for x in range(28, 32)], [255, 0, 0, 255])
        self.assertTrue(any(0 < v < 255 for v in rows(7)))

    def test_adjustment_leaves_oblique_geometry_and_export_alone(self):
        program = b"2.3 w 1 0 0 RG 20 30 m 95 60 l S "
        self.render(document(program))
        expected = self.rgb.tobytes()
        self.render(document(b"/A gs " + program, b"/ExtGState << /A << /SA true >> >>"), export=True)
        self.assertEqual(expected, self.rgb.tobytes())

    def test_smoothness_refines_nonlinear_gradients_and_restores(self):
        resources = (b"/Shading << /S << /ShadingType 2 /ColorSpace /DeviceGray /Coords [0 0 120 0] "
                     b"/Function << /FunctionType 2 /Domain [0 1] /N 1024 >> >> >> "
                     b"/ExtGState << /Loose << /SM 1 >> /Tight << /SM 0 >> >>")
        self.render(document(b"/Loose gs /S sh q /Tight gs /S sh Q /S sh", resources))
        loose, tight, restored = re.findall(r"<linearGradient .*?</linearGradient>", self.html)
        self.assertEqual(loose.count("<stop "), 257)
        self.assertGreater(tight.count("<stop "), 257)
        self.assertLessEqual(tight.count("<stop "), 4097)
        self.assertEqual(restored.count("<stop "), 257)

    def test_tiling_starts_with_parent_line_style(self):
        tile = core.stream(b"1 0 0 RG 10 0 m 10 20 l S", TILE)
        self.render(document(b"10 w [3 9] 0 d " + PAINT, PATTERN, {5: tile}))
        self.assertIn('stroke-width="1"', self.html)
        self.assertNotIn('stroke-dasharray', self.html)
        self.assertEqual(self.rgb.getpixel((33, 45)), (255, 255, 255))
        self.assertLess(self.rgb.getpixel((30, 45))[1], 230)
        form = core.stream(b"1 w " + PAINT, b"/Subtype /Form /BBox [0 0 120 90] /Resources << " + PATTERN + b" >>")
        self.render(document(b"8 w /F Do", b"/XObject << /F 6 0 R >>", {5: tile, 6: form}))
        self.assertEqual(self.rgb.getpixel((33, 45)), (255, 0, 0))

    def test_stencil_tiling_uses_current_operands_after_state_reset(self):
        tile = core.stream(b"10 0 m 10 20 l S", TILE.replace(b"PaintType 1", b"PaintType 2"))
        self.render(document(b"10 w /C cs 0 0 1 /P scn 0 0 120 90 re f",
                             PATTERN + b" /ColorSpace << /C [/Pattern /DeviceRGB] >>", {5: tile}))
        self.assertEqual(self.rgb.getpixel((33, 45)), (255, 255, 255))
        r, g, b = self.rgb.getpixel((30, 45))
        self.assertLess(r, 230)
        self.assertEqual(g, r)
        self.assertEqual(b, 255)

    def test_validate_graphics_state_definitions(self):
        good = (b"/ExtGState << /A << /Type /ExtGState /FL 100 /SM 1 /SA false /LW 0 /LC 2 /LJ 1 "
                b"/D [[0 4 2] 0] /OP true /op false /OPM 1 /TR2 /Default /RI /Future /HT /Default >> >>")
        self.validate(document(b"/A gs " + core.RED, good))
        bad = (b"/ExtGState << /Unused << /FL 101 /SM -.001 /SA /Yes /LW -3 /LC 2.5 /LJ -1 /D [[0] 2] "
               b"/Font [/F 20] /OP 1 /op false /OPM 2 /RI true /ML false /TR [] /BG /Identity /HT 3 >> >>")
        self.validate(document(core.RED, bad), *["graphics." + name for name in
            ["flatness", "smoothness", "adjustment", "width", "style", "dash", "font", "overprint",
             "intent", "miter", "transfer", "black", "halftone"]])

    def test_validate_tiling_and_shading_resources_without_painting(self):
        self.validate(document(core.RED, PATTERN, {5: core.stream(b"", TILE)}))
        bad = b"<< /PatternType 1 /PaintType 0 /TilingType 4 /BBox [1 2] /Matrix [0] /XStep 0 /YStep 8 >>"
        issues = self.validate(document(core.RED, PATTERN, {5: bad}), *["pattern." + name for name in
            ["stream", "paint", "tiling", "bbox", "matrix", "step", "resources"]])
        self.assertEqual(issues["pattern.step"]["ObjectNumber"], 5)
        self.validate(document(core.RED, PATTERN, {5: b"<< /PatternType 2 /ExtGState << /FL /Wrong >> >>"}),
                      "pattern.shading", "graphics.flatness")

    def test_validate_graphics_transparency_types(self):
        self.validate(document(core.RED, b"/ExtGState << /A << /BM [/Normal 1] /CA 1.1 /TK /Yes >> >>"),
                      "graphics.blend", "graphics.alpha", "graphics.transparency")
