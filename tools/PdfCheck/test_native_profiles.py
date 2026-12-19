"""Matching output calibrations and nonzero overprint before quantisation (8.6.5.7, 8.6.7)."""
import subprocess
import unittest
from PIL import Image

import test_pdf as core
import test_plates as printing
import test_icc as icc
import test_group_conversion as group
from test_graphics_iso import inverse_cmyk
from test_image_extra import image


def calibration(other=False):
    # With a round trip through the PCS the reverse table always yields
    # (0,0,0,.8). Direct use of the original values is observable on all
    # four plates, including independently specified black and gray ink.
    forward=icc.legacy_lut(16,(lambda c,m,y,k:.5*(1-k)) if other else (lambda c,m,y,k:1-k))
    return icc.profile(b"CMYK",b"Lab ",{b"A2B0":forward,b"B2A0":inverse_cmyk("mft2")})


def swatches(entries,modern=True,implicit=False):
    body=b"/C cs .2 .4 .6 .8 scn 0 0 40 90 re f 1 .25 0 0 scn 40 0 40 90 re f 0 0 0 .4 scn 80 0 40 90 re f"
    if implicit:
        body=body.replace(b"/C cs ",b"").replace(b" scn",b" k")
    key=b"DefaultCMYK" if implicit else b"C"
    return printing.proof(body,extra=b"/ColorSpace << /"+key+b" [/ICCBased 5 0 R] >>",
                          objects={5:core.stream(entries,b"/N 4")},modern=modern)


class TestNativeProfiles(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    plate=printing.TestPlateRendering.plate
    inks=printing.TestPlateRendering.inks

    def target(self):
        path=self.out/"target.icc"
        path.write_bytes(calibration())
        return path

    def test_exact_profile_match_preserves_all_inks_and_real_difference_converts(self):
        path=self.target()
        expect=[(51,255,0),(102,64,0),(153,0,0),(204,0,102)]
        for modern in (False,True):
            for implicit in (False,True):
                data=swatches(calibration(),modern,implicit)
                self.assertEqual(self.inks(data,[20,60,100],options=("--profile",path)),expect)
            other=swatches(calibration(True),modern)
            self.assertEqual(self.inks(other,[20,60,100],names=("Cyan","Black"),options=("--profile",path)),
                             [(0,0,0),(204,204,204)])

    def test_identical_source_profile_proof_has_no_reverse_round_trip(self):
        path=self.target()
        for modern in (False,True):
            data=swatches(calibration(),modern)
            self.render(data)
            expected=self.rgb.tobytes()
            subprocess.run([*core.CHECK,"render",self.source,self.out,"72","--proof",path],
                           capture_output=True,timeout=30,check=True)
            with Image.open(self.out/"page-1.png") as picture:
                self.assertEqual(picture.convert("RGB").tobytes(),expected)

    def test_overprint_uses_source_zero_before_quantisation_except_for_image_samples(self):
        path=self.target()
        for modern in (False,True):
            for implicit in (False,True):
                alias=b"/DefaultCMYK" if implicit else b"/Ink"
                source=b"/DeviceCMYK cs" if implicit else b"/Ink cs"
                commands=(source+b" 1 0 0 0 scn 0 0 120 90 re f /Over gs "
                          b"0 1 0 0 scn 0 0 30 90 re f .00001 1 0 0 scn 30 0 30 90 re f "
                          b"0 0 0 0 scn 60 0 30 90 re f q 30 0 0 90 90 0 cm /A Do Q")
                extra=b"/ColorSpace << "+alias+b" [/ICCBased 5 0 R] >> /XObject << /A 6 0 R >>"
                data=printing.proof(commands,b"/Over << /OP true /OPM 1 >>",extra,
                                    {5:core.stream(calibration(),b"/N 4"),
                                     6:image(bytes([0,255,0,0]),b"/ColorSpace [/ICCBased 5 0 R]")},modern)
                self.assertEqual(self.inks(data,[15,45,75,105],names=("Cyan","Magenta"),options=("--profile",path)),
                                 [(255,0,255,0),(255,255,0,255)])

    def test_identical_profile_data_in_distinct_streams_share_group_colourants(self):
        profile=calibration()
        path=self.target()
        for modern in (False,True):
            resources=b"/ColorSpace << /C [/ICCBased 5 0 R] >> /ExtGState << /M << /OP true /OPM 1 >> >>"
            body=(b"/C cs 1 0 0 .25 scn 0 0 120 90 re f /M gs 0 1 0 0 scn 0 0 40 90 re f "
                  b".00001 0 1 0 scn 40 0 40 90 re f")
            data=group.page(body,resources,{5:core.stream(profile,b"/N 4"),6:core.stream(profile,b"/N 4")},
                            b"[/ICCBased 6 0 R]",modern)
            self.assertEqual(self.inks(data,[20,60,100],options=("--profile",path)),
                             [(255,0,255),(255,0,0),(0,255,0),(64,64,64)])
