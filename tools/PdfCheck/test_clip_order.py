"""Object boundaries, current point, delayed clipping and shape in ISO 32000 8.5."""
import unittest

import test_pdf as core
import test_validation as checks
import test_plates as printing
from test_groups import grouped
from test_process_groups import CMYK
from test_mask_sources import version

RED=(255,0,0)
BLUE=(0,0,255)
WHITE=(255,255,255)
GREEN=(0,255,0)


class TestClipOrder(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate

    def test_clip_uses_old_boundary_for_stroke_and_intersection_after_painting(self):
        for modern in (False,True):
            for rule in (b"W",b"W*"):
                # The outer clip starts 3 units left of the stroke centre.
                # A nested contour has the same winding as its parent.
                body=(b"q 17 10 92 70 re W n q 1 0 0 RG 12 w "
                      b"20 20 80 50 re 40 30 40 30 re "+rule+b" S "
                      b"0 0 1 rg 0 0 120 90 re f Q "
                      b"0 1 0 rg 0 74 120 6 re f Q 0 2 120 4 re f")
                pdf=checks.base(body,v20=modern)
                self.validate(pdf)
                self.render(pdf)
                for x,y,color in [(15,45,WHITE),(18,45,RED),(21,45,BLUE),(35,45,BLUE),
                                  (42,45,RED if rule==b"W*" else BLUE),
                                  (60,45,WHITE if rule==b"W*" else BLUE),(103,45,RED),
                                  (110,45,WHITE),(10,77,WHITE),(60,77,GREEN),(12,4,(0,0,0))]:
                    self.assertEqual(self.rgb.getpixel((x,89-y)),color,(x,y,rule))

    def test_each_paint_discards_current_point_and_both_clip_forms_require_a_path(self):
        for modern in (False,True):
            for op in [b"l",b"c",b"v",b"y",b"h"]:
                args={b"l":b"20 30",b"c":b"30 30 40 60 60 20",b"h":b""}.get(op,b"20 30 60 50")
                self.validate(checks.base(b"5 6 8 9 re S "+args+b" "+op+b" n",v20=modern),
                              "content.path.point")
            for rule in (b"W",b"W*"):
                self.validate(checks.base(b"2 6 m h n "+rule+b" n",v20=modern),"content.path.empty")
                self.validate(checks.base(b"1 5 m "+rule+b" 20 20 l S",v20=modern),"content.path.clip")
            self.validate(checks.base(b"10 10 m 20 20 l 5 w S",v20=modern),"content.path.interrupted")
            self.validate(checks.base(b"10 10 m 20 20 l",v20=modern),"content.path.open")

    def test_legacy_fill_and_closing_operators_match_explicit_equivalents(self):
        outline=b"0 0 1 RG 1 0 0 rg 6 w 12 10 m 12 60 l 58 60 l 35 20 m 35 70 l 105 70 l "
        for modern in (False,True):
            for first,second in ((b"F",b"f"),(b"s",b"h S"),(b"b",b"h B"),(b"b*",b"h B*")):
                data=checks.base(outline+first,v20=modern)
                self.render(data)
                expected=self.rgb.tobytes()
                self.assertGreater(120*90-sum(n for n,v in self.rgb.getcolors(120*90) if v==WHITE),380)
                self.render(checks.base(outline+second,v20=modern))
                self.assertEqual(self.rgb.tobytes(),expected)

    def test_overlapping_subpaths_composite_once_per_stroke(self):
        params=b"/ExtGState << /G << /CA .5 >> >>"
        content=b"/G gs 0 0 0 1 K 12 w 15 45 m 105 45 l 60 20 m 60 70 l 85 45 m 20 45 l S"
        for modern in (False,True):
            for data in (printing.proof(content,b"/G << /CA .5 >>",modern=modern),
                         version(grouped(content,CMYK,resources=params),modern)):
                self.render(data)
                for x,y in [(60,45),(21,45),(40,45),(60,28),(100,45)]:
                    self.assertAlmostEqual(self.rgb.getpixel((x,89-y))[0],127,delta=1)
                self.assertEqual(self.rgb.getpixel((45,61)),WHITE)
