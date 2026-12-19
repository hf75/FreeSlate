"""11.7.4.2, 11.7.4.5. White-preserving blend selection on a named plate."""
import unittest

import test_pdf as core
import test_plates as printing
import test_document as doc
import test_validation as checks
from test_compatible_plates import BOX, RED, CYAN
from test_process_groups import MODES, channel


def bands(modern,explicit):
    states=b""
    paint=b"/Ink cs .60 scn "+BOX
    for i,mode in enumerate(MODES):
        x,y=(i%4)*30,(i//4)*20
        name=b"/M%d"%i
        states+=name+b" << /BM /"+mode.encode()+b" /ca .5 >> "
        paint+=(b"q "+name+b" gs 1 0 0 1 %d %d cm "%(x,y)+
                b"/Ink cs .25 scn 0 0 10 20 re f "
                b"/Process cs .7 scn 10 0 10 20 re f /On gs 20 0 10 20 re f Q ")
    entries=(b"/Resources << /ColorSpace << /Process "+CYAN+b" /Ink "+RED+
             b" >> /ExtGState << /On << /op true >> "+states+b" >> >>")
    if explicit:
        entries+=b"/Group << /S /Transparency /I true /CS /DeviceRGB >>"
    return checks.base(paint,{3:doc.page(entries)},modern)


class TestSpotBlends(unittest.TestCase):
    setUp=core.TestImport.setUp
    plate=printing.TestPlateRendering.plate

    def test_sixteen_modes_specified_absent_and_retained_spot(self):
        for modern in (False,True):
            for explicit in (False,True):
                plane=self.plate(bands(modern,explicit),"RedInk")
                for i,mode in enumerate(MODES):
                    effective=mode if mode in MODES[:10] else "Normal"
                    for j,source in enumerate([.75,1,.4]):
                        light=.5*.4+.5*channel(effective,.4,source)
                        pt=(30*(i%4)+5+10*j,79-20*(i//4))
                        self.assertAlmostEqual(plane.getpixel(pt),255*light,delta=1,
                                               msg=(modern,explicit,mode,source))
