"""Independent probes for curve and colour tolerances in the current output device."""
import re
import unittest

import test_pdf as core
import test_validation as checks
import test_plates as plate
import test_graphics_precision as precision
from test_halftone_levels import state


class TestDeviceTolerance(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    paths=precision.TestGraphicsPrecision.paths
    validate=checks.TestValidation.validate

    def test_composite_halftone_rejects_nested_default_and_ink(self):
        leaf=plate.screen(b"\x77",1,b"/TransferFunction /Identity")
        for modern in (False,True):
            for entry in (b"/Default 5 0 R /Gold 6 0 R",b"/Default 6 0 R /Gold 5 0 R"):
                outer=b"<< /Type /Halftone /HalftoneType 5 "+entry+b" >>"
                self.validate(state(outer,modern,objects={5:leaf,6:leaf}))
                nested=b"<< /HalftoneType 5 /Default 6 0 R >>"
                self.validate(state(outer,modern,objects={5:nested,6:leaf}),"halftone.component")
            bad=state(b"<< /HalftoneType 5 /Type /Wrong /Default 5 0 R >>",modern,objects={5:leaf})
            self.validate(bad,"halftone.dictionary")

    def test_flatness_zero_restores_the_default_and_hundred_is_inclusive(self):
        curve=precision.CURVE
        for modern in (False,True):
            states=b"/Auto << /FL 0 >> /Loose << /FL 100 >>"
            program=curve+b"100 i "+curve+b"/Auto gs "+curve+b"/Loose gs "+curve+b"0 i "+curve
            data=plate.proof(program,states,modern=modern)
            self.validate(data)
            self.render(data)
            raw,upper,automatic,from_dict,zero=self.paths()
            self.assertIn("C",raw)
            self.assertNotIn("C",upper)
            self.assertEqual(raw,automatic)
            self.assertEqual(raw,zero)
            self.assertEqual(upper,from_dict)

    def test_smoothness_probes_each_component_independently(self):
        for modern in (False,True):
            for axis in (0,1,2):
                start=b"[0 0 0]"
                end=b"["+b" ".join(b"1" if j==axis else b"0" for j in range(3))+b"]"
                resources=(b"/Shading << /G << /ShadingType 2 /Coords [0 0 120 0] /ColorSpace /DeviceRGB "
                           b"/Function << /FunctionType 2 /Domain [0 1] /C0 "+start+b" /C1 "+end+b" /N 1024 >> >> >>")
                data=plate.proof(b"/T gs /G sh",b"/T << /SM .01 >>",extra=resources,modern=modern)
                self.validate(data)
                self.render(data)
                stops=[(float(t),bytes.fromhex(color)) for t,color in
                       re.findall(r'<stop offset="([0-9.]+)" stop-color="#([0-9A-Fa-f]{6})"',self.html)]
                self.assertGreater(len(stops),257)
                self.assertEqual((stops[0][0],stops[-1][0]),(0,1))
                for (a,start),(b,end) in zip(stops,stops[1:]):
                    self.assertLess(a,b)
                    for t in (1/8,1/4,1/2,3/4,7/8):
                        expected=((1-t)*a+t*b)**1024
                        for j in range(3):
                            observed=((1-t)*start[j]+t*end[j])/255
                            if j==axis:
                                self.assertLessEqual(abs(observed-expected),.01+1/255)
                            else:
                                self.assertEqual(observed,0)
