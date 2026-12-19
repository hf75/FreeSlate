"""Colour conversion at elementary, group and page boundaries in 11.7.5.3."""
import unittest

import test_pdf as core
import test_plates as printing
import test_groups as groups
import test_document as doc
import test_icc as icc
import test_icc_mpe as floating
import test_validation as checks

ZERO = b"/Off << /BG2 "+printing.ZERO+b" /UCR2 "+printing.ZERO+b" >> "
RESET = b"/Reset << /BG2 /Default /UCR2 /Default >> "
RES = b"/ExtGState << "+ZERO+RESET+b" >> "
RGB = b"/I true /CS /DeviceRGB"
PATCH = b".8 .4 .2 rg 0 0 30 90 re f"


def page(program,resources=b"",objects=None,space=b"/DeviceCMYK",modern=True):
    return checks.base(program,{3:doc.page(b"/Resources << "+resources+
        b" >> /Group << /S /Transparency /I true /CS "+space+b" >>"),**(objects or {})},v20=modern)


class TestGroupConversion(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    plate = printing.TestPlateRendering.plate
    inks = printing.TestPlateRendering.inks

    def patches(self,pdf):
        self.assertEqual(self.inks(pdf,[15,45,75,105]),
                         [(0,51,51,0),(102,153,153,102),(153,204,204,153),(51,0,0,51)])

    def test_device_conversion_functions_at_paint_and_group_invocation(self):
        # The child resets BG and UCR. Its RGB result is separated at Do
        # using the caller's parameters. q and Q bracket both parameters.
        data = (PATCH+b" q 1 0 0 1 30 0 cm /Off gs "+PATCH+
                b" 1 0 0 1 30 0 cm /Child Do Q q 1 0 0 1 90 0 cm /Child Do Q")
        objects = {5:groups.form(b"/Reset gs "+PATCH,RGB,RES)}
        for modern in (False,True):
            self.patches(page(data,RES+b"/XObject << /Child 5 0 R >>",objects,modern=modern))

    def test_repeated_image_retains_conversion_state_of_each_invocation(self):
        data = (b"q 30 0 0 90 0 0 cm /I Do /Off gs 1 0 0 1 1 0 cm /I Do "
                b"1 0 0 1 1 0 cm /I Do /Reset gs 1 0 0 1 1 0 cm /I Do Q")
        image = core.stream(bytes((204,102,51)),b"/Subtype /Image /ColorSpace /DeviceRGB "
            b"/Width 1 /Height 1 /BitsPerComponent 8")
        self.patches(page(data,RES+b"/XObject << /I 5 0 R >>",{5:image}))

    def test_page_group_projection_uses_default_generation_functions(self):
        data = (PATCH+b" q 1 0 0 1 30 0 cm /Off gs "+PATCH+
                b" 1 0 0 1 30 0 cm /Child Do Q q 1 0 0 1 90 0 cm /Child Do Q")
        objects = {5:groups.form(b"/Off gs "+PATCH,RGB,RES)}
        sampled = self.inks(page(data,RES+b"/XObject << /Child 5 0 R >>",objects,space=b"/DeviceRGB"),[15,45,75,105])
        self.assertEqual(sampled,[(0,)*4,(102,)*4,(153,)*4,(51,)*4])

    def test_reverse_profile_uses_intent_at_do_even_after_restore(self):
        # The destination has three deliberately different renderings.
        # Each pair of bars is an elementary object and an isolated RGB
        # group. The form changes intent internally, before the conversion.
        def intent(values):
            return floating.mpe(3,3,floating.matrix(3,3,*([0]*9),*values))
        display = floating.mpe(3,3,floating.matrix(3,3,
            .436041,.385113,.143046,.222485,.716905,.060610,.013920,.097067,.713913,0,0,0))
        profile = icc.profile(b"RGB ",b"XYZ ",{b"D2B1":display,b"B2D0":intent([1,0,0]),
                         b"B2D1":intent([0,1,0]),b"B2D2":intent([0,0,1])})
        objects = {5:groups.form(b"/Perceptual ri .7 .8 .9 rg 0 0 20 90 re f",RGB),
                   6:core.stream(profile,b"/N 3")}
        resources = b"/XObject << /G 5 0 R >>"
        data = b" ".join(b"q 1 0 0 1 %d 0 cm /%s ri .7 .8 .9 rg 0 0 20 90 re f 1 0 0 1 20 0 cm /G Do Q"%
                          (x,mode) for x,mode in ((0,b"Perceptual"),(40,b"RelativeColorimetric"),(80,b"Saturation")))
        for modern in (False,True):
            self.render(page(data,resources,objects,b"[/ICCBased 6 0 R]",modern))
            self.assertNotIn("Unsupported ICC profile, using alternate space",self.info["Warnings"])
            # In 2.0 the DeviceRGB paint and DeviceRGB child both inherit
            # this RGB profile. No inverse conversion is required (11.7.2).
            targets = ((255,0,0),(0,255,0),(0,0,255))
            for i,color in enumerate(targets):
                for x in (10,30):
                    self.assertEqual(self.rgb.getpixel((40*i+x,40)),(218,231,243) if modern else color,(modern,i,x))

        # In both editions an explicitly different calibration must still
        # use the inverse at the call site, independently of the inner ri.
        calibrated = (b"[/CalRGB << /WhitePoint [.9642 1 .8249] "
                      b"/Matrix [.436041 .222485 .01392 .385113 .716905 .097067 .143046 .060610 .713913] >>]")
        objects[5] = groups.form(b"/Perceptual ri .7 .8 .9 rg 0 0 20 90 re f",b"/I true /CS "+calibrated)
        resources += b" /ColorSpace << /Cal "+calibrated+b" >>"
        data = data.replace(b".7 .8 .9 rg",b"/Cal cs .7 .8 .9 sc")
        for modern in (False,True):
            self.render(page(data,resources,objects,b"[/ICCBased 6 0 R]",modern))
            for i,color in enumerate(targets):
                for x in (10,30):
                    self.assertEqual(self.rgb.getpixel((40*i+x,40)),color,(modern,i,x))
