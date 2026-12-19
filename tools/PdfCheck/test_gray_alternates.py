"""10.3.2 and 10.3.3, mirrored in 10.4.2.2 and 10.4.2.3."""
import unittest

import test_pdf as core
import test_plates as plate


CMYK=b"<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0 0] /C1 [1 0 0 .36] /N 1 >>"
SEP=b"[/Separation /Ink /DeviceCMYK "+CMYK+b"]"
RECT=b"0 0 120 90 re f"


def resources(table,more=b""):
    return b"/ColorSpace << "+table+b" >> "+more


class TestGrayAlternates(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    plate=plate.TestPlateRendering.plate

    def gray(self,source,points=(60,)):
        raster=self.plate(source,"Gray")
        return [raster.getpixel((x,45)) for x in points]

    def test_device_samples_and_named_ink_alternates_have_matching_lightness(self):
        for modern in False,True:
            for space in (SEP,b"[/DeviceN [/Ink] /DeviceCMYK "+CMYK+b"]"):
                colors=b"/S "+space+b" /I [/Indexed "+space+b" 1 <00ff>]"
                body=(b"1 0 0 .36 k 0 0 30 90 re f /S cs 1 scn 30 0 30 90 re f "
                      b"/I cs 1 sc 60 0 30 90 re f /S CS 1 SCN 30 w 105 0 m 105 90 l S")
                source=plate.proof(body,extra=resources(colors),modern=modern)
                self.assertEqual(self.gray(source,[15,45,75,105]),[87]*4)
                self.render(source)
                self.assertEqual([self.rgb.getpixel((x,45)) for x in (15,45,75,105)],[(0,163,163)]*4)

    def test_alternate_range_before_weighted_gray_conversion(self):
        for modern in False,True:
            colors=b"/S "+SEP.replace(b"1 0 0 .36",b"1.2 -.4 0 .36")
            data=plate.proof(b"/S cs 1 scn "+RECT,extra=resources(colors),modern=modern)
            self.assertEqual(self.gray(data),[87])
            # Out of range red and green must clamp before evaluating
            # weights. Channel input must be preserved through indexing.
            colors=b"/S [/Separation /Ink /DeviceRGB "+plate.DOT.replace(b"[1 0 0]",b"[1.4 -.8 .5]")+b"]"
            data=plate.proof(b"/S cs 1 scn "+RECT,extra=resources(colors),modern=modern)
            self.assertEqual(self.gray(data),[91])

    def test_implicit_nchannel_and_reserved_colorants(self):
        for modern in False,True:
            # The process subset has its own components in reverse order.
            # The fallback intentionally returns white for every sample.
            model=(b"[/DeviceN [/Black /Cyan] /DeviceRGB 5 0 R << /Subtype /NChannel >>]")
            fn=core.stream(b"{ pop pop 1 1 1 }",b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1]")
            colors=(b"/N "+model+b" /AllInk [/Separation /All /DeviceCMYK "+CMYK+
                    b"] /NoInk [/Separation /None /DeviceCMYK "+CMYK+b"]")
            data=plate.proof(b"/N cs .36 1 scn "+RECT+b" /NoInk cs .7 scn 40 0 40 90 re f "
                             b"/AllInk cs .8 scn 80 0 40 90 re f",extra=resources(colors),modern=modern,objects={5:fn})
            self.assertEqual(self.gray(data,[20,60,100]),[87,87,51])

    def test_image_and_isolated_gray_group_use_the_same_alternate(self):
        for modern in False,True:
            image=core.stream(b"\xff",b"/Type /XObject /Subtype /Image /ColorSpace "+SEP+
                              b" /BitsPerComponent 8 /Width 1 /Height 1")
            group=core.stream(b"/S cs 1 scn "+RECT,
                b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Group << /S /Transparency /CS /DeviceGray /I true >> "
                b"/Resources << "+resources(b"/S "+SEP)+b" >>")
            for number,paint in ((image,b"q 120 0 0 90 0 0 cm /A Do Q"),(group,b"/A Do")):
                data=plate.proof(paint,extra=b"/XObject << /A 5 0 R >>",objects={5:number},modern=modern)
                self.assertEqual(self.gray(data),[87])

    def test_default_space_applies_through_index_and_tint_once(self):
        # The default uses the same device space as its own alternate.
        # Its tint transform reverses ink level. Applying it recursively
        # would undo the reversal.
        for modern in False,True:
            spaces=(b"/DefaultGray [/Separation /Unavailable /DeviceGray "+plate.INVERT+
                    b"] /I [/Indexed /DeviceGray 1 <00cc>] /S [/Separation /Ink /DeviceGray "+plate.SQUARE+b"]")
            data=plate.proof(b".8 g 0 0 40 90 re f /I cs 1 sc 40 0 40 90 re f /S cs .8 scn 80 0 40 90 re f",
                             extra=resources(spaces),modern=modern)
            self.assertEqual(self.gray(data,[20,60,100]),[51,51,92])


if __name__=="__main__":
    unittest.main()
