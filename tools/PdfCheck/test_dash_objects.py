"""ISO 32000-1/-2 clauses 8.4.3 and 8.5.3.2 at the device pixel grid."""
import json
import math
import subprocess
import unittest

from PIL import Image

import test_pdf as core
from test_groups import grouped
from test_process_groups import CMYK
from test_mask_sources import version


class TestDashObjects(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    def pixels(self,source,dpi):
        self.source.write_bytes(source)
        data=subprocess.check_output([*core.CHECK,"render",self.source,self.out,str(dpi)],timeout=30)
        self.assertLessEqual(set(json.loads(data)["Warnings"]),{"DeviceCMYK converted without output profile"})
        with Image.open(self.out/"page-1.png") as image:
            self.rgb=image.convert("RGB")

    def samples(self,content,dpi=72):
        content=b"0 0 0 1 K "+content
        for modern in (False,True):
            for process in (False,True):
                data=grouped(content,CMYK,resources=b"") if process else core.pdf(content)
                if dpi==72:
                    self.render(version(data,modern))
                else:
                    self.pixels(version(data,modern),dpi)
                yield lambda x,y: 1-self.rgb.getpixel((x,self.rgb.height-1-y))[0]/255

    def test_device_hairline_keeps_user_dash_distances_in_each_subpath(self):
        # Run at the CMYK group's own sampling resolution and at a
        # higher resolution. The 72 dpi preview resamples group pixels.
        for scale in (2,3):
            path=b"0 w [6 4] 0 d 2 0 0 1 0 0 cm 5 20.25 m 43 20.25 l 5 50.25 m 45 50.25 l S"
            for ink in self.samples(path,72*scale):
                for y,stop in [(20*scale,86*scale),(50*scale,90*scale)]:
                    for x in range(120*scale):
                        self.assertAlmostEqual(sum(ink(x,row) for row in (y-1,y,y+1)),
                                               float(10*scale<=x<stop and (x-10*scale)%(20*scale)<12*scale),
                                               delta=.03,msg=(x,y))

    def test_zero_on_dashes_include_endpoints_with_both_caps(self):
        path=b"10 w [0 20] 0 d 2 J 10 20 m 110 20 l S 1 J 10 50 m 110 50 l S"
        for ink in self.samples(path):
            for y in (20,50):
                for x in range(120):
                    self.assertAlmostEqual(ink(x,y),float(5<=x%20<15),delta=.18,msg=(x,y))
            self.assertGreater(ink(114,24),.94)
            self.assertLess(ink(114,54),.05)

    def test_projected_zero_dash_respects_tangent_and_anisotropic_scale(self):
        path=b"10 w [0 20] 0 d 2 J 2 0 0 1 0 0 cm 9 10 m 49 50 l S"
        for ink in self.samples(path):
            for y in range(68):
                for x in range(120):
                    a,b=(x+.5)/2-9,y+.5-10
                    # Compare in the original tangent and normal coordinates.
                    radius=min(max(abs((a+b)/math.sqrt(2)-20*k),abs((a-b)/math.sqrt(2))) for k in range(3))
                    if abs(radius-5)>.85:
                        self.assertAlmostEqual(ink(x,y),float(radius<5),delta=.07,msg=(x,y,radius))

    def test_round_degenerate_subpath_is_independent_of_phase(self):
        for phase in (0,6):
            path=b"10 w 1 J [5 10] %d d 10 20 m h 60 20 m 60 20 l 90 20 m S " % phase
            for ink in self.samples(path+b"2 J 10 50 m h 60 50 m 60 50 l S"):
                for x in (10,60):
                    self.assertGreater(ink(x,20),.97)
                    self.assertLess(ink(x+4,24),.05)
                    self.assertLess(ink(x,50),.05)
                self.assertLess(ink(90,20),.05)

    def test_closed_on_dash_joins_while_open_or_interrupted_does_not(self):
        # The perimeter is 144. The closing edge ends 18 into the fourth
        # on interval. An explicit line to the same point has two butt caps.
        path=(b"12 w [34 8] 0 d 20 20 36 36 re S 78 20 m 114 20 l 114 56 l 78 56 l 78 20 l S "
              b"[16 26] 0 d 20 74 36 -36 re S")
        for ink in self.samples(path):
            self.assertGreater(ink(15,15),.95)
            self.assertLess(ink(73,15),.05)
            self.assertLess(ink(15,78),.05)
