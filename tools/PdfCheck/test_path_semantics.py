"""ISO 32000, 8.2-8.5. Exercise both strict validation and retained drawing."""
import json
import re
import subprocess
import unittest

from PIL import Image

import test_pdf as core
import test_document as doc
import test_validation as checks


def state(entries, program=b"/G gs", modern=False, objects=None):
    page = doc.page(b"/Resources << /ExtGState << /G << " + entries + b" >> >> >>")
    return checks.base(program, {3: page, **(objects or {})}, modern)


class TestPathSemantics(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def test_device_mapping_crop_rotation_and_unit(self):
        # The inherited crop is clipped to the media box at x=0. The visible
        # default-user rectangle is [0,10,100,80]. At 144 dpi one unit is 4 px.
        for angle, expected in [(0, (60, 200)), (90, (80, 60)), (180, (340, 80)), (-90, (200, 340))]:
            tree = core.PAGES[:-2] + b"/Rotate %d /CropBox [-10 10 100 80] >>" % angle
            self.source.write_bytes(checks.base(extra={2: tree, 3: doc.page(b"/Resources << >> /UserUnit 2")}))
            for dpi in (72, 144):
                actual = json.loads(subprocess.check_output([*core.CHECK, "coordinates", self.source, "1",
                                                             str(dpi), "15", "30"], timeout=20))
                self.assertEqual((actual["X"], actual["Y"]), tuple(v * dpi / 144 for v in expected))
                self.assertEqual((actual["UserX"], actual["UserY"]), (15, 30))

    def test_device_mapping_submicron_unit_and_invalid_dpi(self):
        self.source.write_bytes(checks.base(extra={3: doc.page(b"/Resources << >> /UserUnit .0000001")}))
        cmd = [*core.CHECK, "coordinates", self.source, "1"]
        value = json.loads(subprocess.check_output([*cmd, "72", "15", "30"], timeout=20))
        self.assertAlmostEqual(value["Y"], .000006, places=12)
        self.assertAlmostEqual(value["UserY"], 30)
        for dpi in ("0", "-1", "NaN", "Infinity"):
            self.assertEqual(subprocess.run([*cmd, dpi, "15", "30"], capture_output=True, timeout=20).returncode, 2)

    def test_ctm_concatenation_and_stack_across_streams(self):
        page = doc.page(b"/Resources << >>").replace(b"4 0 R", b"[4 0 R 5 0 R]")
        data = checks.base(b"q 2 0 0 3 10 5 cm 1 0 0 rg q 1 0 0 1 20 10 cm ",
                           {3: page, 5: core.stream(b"0 0 5 5 re f Q 0 0 5 5 re f Q 0 0 5 5 re f")})
        self.validate(data)
        self.render(data)
        self.assertEqual(self.rgb.getpixel((55, 50)), (255, 0, 0))
        self.assertEqual(self.rgb.getpixel((15, 80)), (255, 0, 0))
        self.assertEqual(self.rgb.getpixel((2, 88)), (0, 0, 0))
        self.assertEqual(self.rgb.getpixel((35, 70)), (255, 255, 255))

    def test_miter_and_empty_dash_phase_by_edition(self):
        for modern in (False, True):
            self.validate(checks.base(b"1 M [] 0 d", v20=modern))
            self.validate(state(b"/ML 1 /D [[] 0]", modern=modern))
            self.validate(checks.base(b".99 M [] 1 d", v20=modern),
                          *(["content.miter", "content.dash.phase"] if modern else []))
            self.validate(state(b"/ML .99 /D [[] 1]", b"q Q", modern),
                          *(["graphics.miter", "graphics.dash"] if modern else []))

    def test_graphics_state_integer_and_font_reference(self):
        font = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
        for modern in (False, True):
            # Validate an unused resource to separate the reference check from system font substitution.
            from test_text_dictionaries import details
            complete = font[:-2]+b"/FirstChar 65 /LastChar 65 /Widths [667] /FontDescriptor 6 0 R >>"
            self.validate(state(b"/LC 1 /LJ 2 /OPM 0 /Font [5 0 R 12.5]", b"q Q", modern,
                                {5:complete,6:details()}))
            self.validate(state(b"/LC 1.0 /LJ 2.0 /OPM 0.0 /Font [" + font + b" 12.5]", b"q Q", modern),
                          "graphics.style", "graphics.overprint", "graphics.font")

    def test_dash_phase_repeats_before_float_conversion(self):
        commands = b" 4 w 0 45 m 120 45 l S"
        self.render(checks.base(b"[2 1 3] 10 d" + commands))
        expected = self.rgb.tobytes()
        for data in (checks.base(b"[2 1 3] 120000010 d" + commands),
                     state(b"/D [[2 1 3] -2]", b"/G gs" + commands)):
            self.render(data)
            self.assertEqual(self.rgb.tobytes(), expected)
            self.assertIn('stroke-dasharray="2 1 3 2 1 3" stroke-dashoffset="10"', self.html)

    def test_close_restarts_subpath_and_repeated_moves(self):
        self.render(checks.base(b"1 1 m 5 5 m 10 5 l h h 15 15 l h 20 20 15 30 v S "
                                b"40 40 10 10 re h 40 60 40 70 y s"))
        self.assertEqual(re.findall(r'<path d="([^"]*)"', self.html),
                         ["M5 5L10 5ZM5 5L15 15ZM5 5C5 5 20 20 15 30",
                          "M40 40h10v10h-10ZM40 40C40 60 40 70 40 70Z"])

    def test_degenerate_stroke_only_round_caps(self):
        for cap in (0, 1, 2):
            self.render(checks.base(b"%d J 10 w 10 45 m h 30 45 m 30 45 l 50 45 0 0 re "
                                    b"70 45 m 70 45 70 45 70 45 c 90 45 m S" % cap))
            for x in (10, 30, 50, 70, 90):
                ink = cap == 1 and x != 90
                self.assertEqual(self.rgb.getpixel((x, 45)), (0, 0, 0) if ink else (255, 255, 255), (cap, x))
                self.assertEqual(self.rgb.getpixel((x + 4, 49)), (255, 255, 255))

    def test_degenerate_fill_and_clip_at_device_resolution(self):
        for end in (b"f", b"f*", b"W n 0 0 50 50 re f", b"W* n 0 0 50 50 re f"):
            data = checks.base(b"1 0 0 rg 2 0 0 2 10 0 cm 5.125 22.375 m h 25 25 m " + end)
            self.render(data)
            self.assertEqual(self.rgb.getpixel((20, 45)), (255, 0, 0), end)
            self.assertEqual(dict((rgb, n) for n, rgb in self.rgb.getcolors()), {(255, 0, 0): 1, (255, 255, 255): 10799})
            subprocess.check_output([*core.CHECK, "render", self.source, self.out, "144", "1"], timeout=30)
            with Image.open(self.out / "page-1.png") as image:
                rgb = image.convert("RGB")
                self.assertEqual(rgb.getpixel((40, 90)), (255, 0, 0))
                self.assertEqual(sorted(n for n, _ in rgb.getcolors()), [1, 43199])

    def test_point_combined_fill_and_stroke(self):
        self.render(checks.base(b"1 0 0 rg 0 0 1 RG 2 J 10 w 20.25 44.75 m h 60 30 30 30 re B"))
        self.assertEqual(self.rgb.getpixel((20, 45)), (255, 0, 0))
        self.assertEqual(self.rgb.getpixel((21, 45)), (255, 255, 255))
        self.assertEqual(self.rgb.getpixel((60, 45)), (0, 0, 255))
        self.assertEqual(self.rgb.getpixel((75, 45)), (255, 0, 0))
