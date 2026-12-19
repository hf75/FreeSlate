"""11.7.3. Per-colourant substitution in a transparency group on a press."""
import unittest

import test_pdf as core
import test_plates as printing
from test_group_inks import page, BOX

VARNISH=(b"[/Separation /Varnish /DeviceCMYK << /FunctionType 2 /Domain [0 1] /N 2 "
         b"/C0 [0 0 0 0] /C1 [0 1 0 0] >>]")
SILVER=(b"[/Separation /Silver /DeviceCMYK << /FunctionType 2 /Domain [0 1] /N 1 "
        b"/C0 [0 0 0 0] /C1 [0 0 0 1] >>]")
MIX=(b"/Mix [/DeviceN [/A /Varnish /Silver] /DeviceCMYK 5 0 R << /Subtype /NChannel "
     b"/Process << /Components [/A /B /C /D] /ColorSpace /DeviceCMYK >> "
     b"/Colorants << /Varnish "+VARNISH+b" /Silver "+SILVER+b" >> >>]")


class TestMissingGroupInks(unittest.TestCase):
    setUp=core.TestImport.setUp
    plate=printing.TestPlateRendering.plate
    inks=printing.TestPlateRendering.inks

    def test_substitute_only_missing_group_inks(self):
        # The whole-object alternate would give yellow. The two missing
        # channel substitutes give magenta and black independently.
        fn=core.stream(b"{ pop pop pop 0 0 1 0 }",b"/FunctionType 4 /Domain [0 1 0 1 0 1] /Range [0 1 0 1 0 1 0 1]")
        for modern in (False,True):
            data=page(modern,b"CMYK",MIX,b"/Mix cs .8 .5 .4 scn "+BOX,{5:fn})
            for available,want in [("Varnish,Silver",(204,0,0,0,128,102)),
                                   ("Silver",(204,64,0,0,0,102)),("",(204,64,0,102,0,0))]:
                values=self.inks(data,[60],names=(*printing.PROCESS,"Varnish","Silver"),
                                 options=("--spots",available))
                self.assertEqual(self.info["SpotNames"],sorted(available.split(",")) if available else [])
                for (value,),expected in zip(values,want):
                    self.assertAlmostEqual(value,expected,delta=1,msg=(modern,available,values))
