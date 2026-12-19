"""ISO 32000 under 8.6.3, 8.6.5.1 and 8.6.8 including EC3 issue 551."""
import unittest

import test_pdf as core
import test_plates as printing
import test_validation as checks
from test_image_extra import page,image
from test_mask_sources import version

LEGACY=b"[/CalCMYK << /Gamma [3 3 3 3] /WhitePoint [0 0 0] /Matrix [42] >>]"


class TestColourFamilies(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate
    plate=printing.TestPlateRendering.plate
    inks=printing.TestPlateRendering.inks

    def test_historical_cmyk_ignores_calibration_and_restores_both_sources(self):
        for modern in (False,True):
            body=(b"1 0 0 rg q /Old cs 0 0 30 90 re f .2 .4 .6 0 sc 30 0 30 90 re f "
                  b"/Old CS 1 0 0 0 SCN 30 w 75 0 m 75 90 l S Q 90 0 30 90 re f")
            def source(space):
                return printing.proof(body,extra=b"/ColorSpace << /Old "+space+b" >>",modern=modern)
            data=source(LEGACY)
            # Keep declaration checks separate from the missing device
            # profile warning produced by actually displaying CMYK ink.
            self.validate(printing.proof(b"q Q",extra=b"/ColorSpace << /Old "+LEGACY+b" >>",modern=modern),
                          *(("color.calCmyk.removed",) if modern else ()))
            if not modern:
                self.assertIn("CalCMYK",{v["Code"] for v in self.report["PortabilityAdvice"]})
            self.render(data)
            pixels=self.rgb.tobytes()
            self.assertEqual([self.rgb.getpixel((x,45)) for x in (15,45,75,105)],
                             [(0,0,0),(204,153,102),(0,255,255),(255,0,0)])
            self.render(source(b"[/DeviceCMYK]"))
            self.assertEqual(self.rgb.tobytes(),pixels)

    def test_historical_cmyk_channels_are_preserved_in_images_and_plate_output(self):
        samples=bytes([19,40,179,9,130,220,10,111])
        for modern in (False,True):
            def source(space):
                return version(page(image(samples,b"/ColorSpace "+space,2)),modern)
            data=source(LEGACY)
            self.render(data)
            expected=self.rgb.tobytes()
            self.render(source(b"/DeviceCMYK"))
            self.assertEqual(expected,self.rgb.tobytes())
            self.assertEqual(self.inks(data,[20,100]),[tuple(samples[i::4]) for i in range(4)])

    def test_family_name_and_resource_key_have_separate_roles(self):
        for modern in (False,True):
            body=(b"/CalCMYK cs 0 1 0 sc 0 0 40 90 re f /Other cs 1 0 0 sc 40 0 40 90 re f "
                  b"/DeviceRGB cs 0 0 1 sc 80 0 40 90 re f")
            extra=b"/ColorSpace << /CalCMYK /DeviceRGB /Other [/DeviceRGB] /DeviceRGB /DeviceGray >>"
            data=printing.proof(body,extra=extra,modern=modern)
            self.validate(data)
            self.render(data)
            self.assertEqual([self.rgb.getpixel((x,45)) for x in (15,55,95)],[(0,255,0),(255,0,0),(0,0,255)])
            self.validate(printing.proof(b"[/DeviceRGB] cs",modern=modern),"content.operand.type")
            self.validate(printing.proof(b"/NoAlias CS",modern=modern),"content.resource")

    def test_lab_has_fixed_decoding_stages_and_range_clipping(self):
        def source(extra,modern):
            space=b"/ColorSpace << /Lab [/Lab << /WhitePoint [.95047 1 1.08883] /Range [2 30 -60 -5] "+extra+b" >>] >>"
            body=b"/Lab cs 0 0 40 90 re f 0 2 -5 sc 40 0 40 90 re f -5 -80 45 sc 80 0 40 90 re f"
            return printing.proof(body,extra=space,modern=modern)
        for modern in (False,True):
            doc=source(b"",modern)
            self.validate(doc)
            self.render(doc)
            self.assertEqual(len({self.rgb.getpixel((x,45)) for x in [20,60,100]}),1)
            for extra in [b"/Matrix [1 0 0 0 1 0 0 0 1]",b"/Gamma [1 1 1]",b"/DecodeLMN [/A /B /C]"]:
                self.validate(source(extra,modern),"color.lab.implicit")
