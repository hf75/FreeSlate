"""Replay stroke adjustment in device pixels, independently of vector export."""
import json
import math
import re
import subprocess
import unittest

from PIL import Image

import test_pdf as core
from test_graphics_precision import document

PARAMS = b"/ExtGState << /A << /SA true >> /O << /SA false >> >>"


def adjusted(program, transform=b""):
    return document(b"/A gs " + (transform + b" cm " if transform else b"") + program, PARAMS)


def nearest(width):
    return max(1, math.floor(width + .5))


class TestStrokeAdjustment(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def pixels(self, program, dpi):
        self.source.write_bytes(program)
        result = subprocess.run([*core.CHECK, "render", self.source, self.out, str(dpi)], timeout=30, capture_output=True)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertFalse(json.loads(result.stdout)["Warnings"])
        with Image.open(self.out / "page-1.png") as image:
            self.rgb = image.convert("RGB")

    def width(self, x, y, vertical=False, r=8):
        def ink(i):
            return 1 - self.rgb.getpixel((x+i, y) if vertical else (x, y+i))[0]/255
        return sum(ink(i) for i in range(-r, r+1))

    def test_device_subpixel_lines_and_dpi_scaling(self):
        for dpi in (72, 144, 216, 288):
            widths = [0, .07, .49, .5, 1.2, 1.75, 2.5]
            segments = [b"%s w 8 %s m 112 %s l S " %
                        tuple(str(x).encode() for x in (w, 8.29+12*i, 8.29+12*i)) for i, w in enumerate(widths)]
            self.pixels(adjusted(b"".join(segments)), dpi)
            factor = dpi//72
            for i, width in enumerate(widths):
                h = round((90-8.29-12*i)*factor)
                self.assertAlmostEqual(self.width(50*factor, h, r=5*factor), nearest(width*factor), delta=.025)

    def test_device_mixed_rectangular_widths_rotation_and_reflection(self):
        data = adjusted(b"1.16 w 6 14 29 44 re S", b"2.3 0 0 .94 7.3 8.1")
        for dpi in (72, 144, 216):
            self.pixels(data, dpi)
            factor = dpi//72
            self.assertAlmostEqual(self.width(round(21.1*factor), 50*factor, True), nearest(2.3*1.16*factor), delta=.02)
            self.assertAlmostEqual(self.width(45*factor, round(68.74*factor)), nearest(.94*1.16*factor), delta=.02)
        self.render(adjusted(b"1.16 w 6 14 29 44 re S", b"0 -2.3 -.94 0 77.3 87.1"))
        self.assertAlmostEqual(self.width(45, 17), 3, delta=.02)
        self.assertAlmostEqual(self.width(64, 40, True), 1, delta=.02)
        self.assertIn('shape-rendering="crispEdges"', self.html)

    def test_device_curve_extrema_and_incident_segments(self):
        p = b"1.3 w 10.1 15.2 m 40.1 15.2 l 40.1 64 79.9 64 79.9 15.2 c 110 15.2 l S"
        self.render(adjusted(p))
        self.assertNotIn("crispEdges", self.html)
        self.assertGreaterEqual(re.search(r'<path d="([^"]+)', self.html)[1].count("C"), 2)
        for x in (15, 30, 90, 103):
            self.assertAlmostEqual(self.width(x, 75), 1, delta=.025)
        # At t=.5, y=.25*15.2 + .75*64 = 51.8, the device tangent is horizontal.
        self.assertAlmostEqual(self.width(60, 38), 1, delta=.13)
        self.assertLess(self.rgb.getpixel((60, 38))[0], 38)
        self.render(adjusted(b".001 w 10 5 m 10 80 110 80 110 5 c S"))
        self.assertAlmostEqual(self.width(60, 29), 1, delta=.15)

    def test_device_sheared_axis_and_oblique_hairline(self):
        self.render(adjusted(b"1.4 w 0 18.4 m 65 18.4 l 75 28 l S", b"1.1 0 .45 1.3 5.2 6.1"))
        self.assertAlmostEqual(self.width(52, 60), 2, delta=.025)
        self.assertNotIn("crispEdges", self.html)
        # The centreline is oblique and the transformed pen is thinner than a pixel.
        self.render(adjusted(b".01 w 10 10 m 95 50 l S", b"1 .1 .1 1 5 1"))
        first = self.rgb.tobytes()
        self.render(adjusted(b"0 w 10 10 m 95 50 l S", b"1 .1 .1 1 5 1"))
        self.assertEqual(first, self.rgb.tobytes())

    def test_device_fill_clip_and_retained_geometry_are_independent(self):
        p = b"1 0 0 rg 0 0 1 RG 1.65 w 10.1 12.1 70.7 31.7 re B"
        data = adjusted(p)
        self.render(data, export=True)
        paths = re.findall(r'<path d="([^"]+)"[^>]+>', self.html)
        self.assertIn("M10.1 12.1h70.7v31.7h-70.7Z", paths)
        self.assertGreaterEqual(len(paths), 2)
        with __import__("pymupdf").open(self.out / "export.pdf") as exported:
            drawn = [item for item in exported[0].get_drawings() if item["type"] in ("s", "fs")]
            self.assertAlmostEqual(drawn[-1]["width"], 1.65, places=3)
        self.render(adjusted(b"10 10 30 30 re W n 0 w 0 15.2 m 120 15.2 l S"))
        self.assertEqual(self.rgb.getpixel((9, 74)), (255,)*3)
        self.assertEqual(self.rgb.getpixel((10, 74)), (0,)*3)
        self.assertEqual(self.rgb.getpixel((40, 74)), (255,)*3)

    def test_device_restore_and_dashed_transforms(self):
        self.render(adjusted(b"1.2 w [6 3] 0 d 10 10.2 m 85 10.2 l S q /O gs 10 30.2 m 85 30.2 l S "
                             b"Q 10 50.2 m 85 50.2 l S"))
        for x in range(10, 85):
            expected = 1 if (x-10)%9 < 6 else 0
            self.assertAlmostEqual(self.width(x, 80), expected, delta=.03)
            self.assertAlmostEqual(self.width(x, 40), expected, delta=.03)
        self.assertGreater(self.width(12, 60), 1.1)

    def test_device_dash_lengths_preserve_original_metric(self):
        for pattern, phase in ((b"[6 4]", 0), (b"[6 4]", 3), (b"[6 0 0 4]", 0)):
            p = b"1.28 w " + pattern + b" %d d 5.25 10.5 m 45.25 10.5 l 45.25 70.5 l S" % phase
            self.render(adjusted(p, b"2 0 0 1 0 0"))
            for distance in range(2, 39):
                at = (distance+phase)%10
                if at in (0, 6):
                    continue
                self.assertAlmostEqual(self.width(10+2*distance, 79), 1 if at < 6 else 0, delta=.06)
            for distance in range(5, 59):
                at = (distance+phase)%10
                if at in (0, 6):
                    continue
                self.assertAlmostEqual(self.width(90, 79-distance, True), 3 if at < 6 else 0, delta=.06)

    def test_device_dash_curve_closure_and_bounded_fallback(self):
        path = b"1.2 w [6 2] 1 d 10 5 m 5 75 55 75 50 5 c h S"
        self.render(adjusted(path, b"2 0 0 1 0 0"))
        self.assertIn('stroke-width="1.2"', self.html)
        self.assertGreater(self.html.count('L'), 20)
        self.assertNotIn('stroke-dasharray', self.html)
        # Exhaust the optional rewrite, but keep the original vector path complete.
        long = b"1.2 w [1 1] 0 d -200000 15 m 100 15 l 100 60 l S"
        self.render(adjusted(long, b"2 0 0 1 0 0"))
        self.assertIn('stroke-dasharray="1 1"', self.html)
        self.assertIn('M-200000 15L100 15L100 60', self.html)
