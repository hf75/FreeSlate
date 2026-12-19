"""11.7.3. Physical and alternate channel selection in explicitly coloured groups."""
import unittest

import test_pdf as core
import test_plates as printing
import test_document as doc
import test_validation as checks
from test_compatible_plates import BOX, RED

ALT=(b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 1 1] /C1 [0 0 1] >>")
INKS=(b"/R "+RED+b" /D [/DeviceN [/RedInk] /DeviceRGB "+printing.DOT+
      b"] /C [/Separation /Cyan /DeviceRGB "+ALT+b"] /Idx [/Indexed "+RED+b" 0 <99>]")
MIX=(b"/D [/DeviceN [/R /G /B /RedInk] /DeviceGray 5 0 R "
     b"<< /Subtype /NChannel /Process << /Components [/R /G /B] /ColorSpace /DeviceRGB >> "
     b"/Colorants << /RedInk "+RED+b" >> >>]")


def page(modern,space,resources,body,more=None):
    info=b"/Resources << /ExtGState << /Op << /op true >> /S << /BM /Screen >> >> /ColorSpace << "+resources+b" >> >>"
    if space: info+=b"/Group << /S /Transparency /I true /CS /Device"+space+b" >>"
    return checks.base(body,{3:doc.page(info),**(more or {})},modern)


class TestGroupInks(unittest.TestCase):
    setUp=core.TestImport.setUp
    plate=printing.TestPlateRendering.plate
    inks=printing.TestPlateRendering.inks

    def test_process_name_falls_back_in_mismatched_rgb_group(self):
        for modern in (False,True):
            for space,magenta in [(b"RGB",255),(b"CMYK",0),(None,0)]:
                data=page(modern,space,INKS,b"/C cs 1 scn "+BOX)
                self.assertEqual(self.inks(data,[60],names=["Cyan","Magenta"]),[(255,),(magenta,)])

    def test_spots_overprint_an_rgb_group_without_changing_primary_identity(self):
        # The alternate of RedInk is yellow plus magenta. A real named
        # channel is available on this device and must not tint the RGB group.
        for modern in (False,True):
            data=page(modern,b"RGB",INKS,
                      b".4 1 1 rg "+BOX+b"/Op gs /R cs .5 scn 0 0 40 90 re f "
                      b"/D cs .6 scn 40 0 40 90 re f /S gs /Idx cs 0 scn 80 0 40 90 re f ")
            actual=self.inks(data,[20,60,100],names=["Cyan","Magenta","RedInk"])
            # Screen against the spot's paper tint is paper, while the
            # overprinted cyan channel sees its own accumulated backdrop.
            for plane,want in zip(actual,[(153,153,92),(0,0,0),(128,153,0)]):
                for a,b in zip(plane,want):
                    self.assertAlmostEqual(a,b,delta=1,msg=actual)

    def test_additive_process_and_spot_survive_group_conversion(self):
        # The deliberately black alternate exposes accidental whole-object
        # conversion when a real RGB process and a real spot are available.
        fn=core.stream(b"{ pop pop pop pop 0 }",b"/FunctionType 4 /Domain [0 1 0 1 0 1 0 1] /Range [0 1]")
        for modern in (False,True):
            for group in (b"RGB",b"CMYK"):
                data=page(modern,group,MIX,b"/D cs .8 .4 .2 .6 scn "+BOX,{5:fn})
                actual=self.inks(data,[60],names=(*printing.PROCESS,"RedInk"))
                self.assertEqual(actual,[(0,),(102,),(153,),(51,),(153,)])
