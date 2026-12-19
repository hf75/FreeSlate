"""11.7.5.2 and Annex N. Per-component selector ownership through transparency."""
import unittest

import test_groups as groups
import test_plates as printout
import test_pdf as core
from test_image_extra import image
from test_plates import proof, screen, INVERT, SQUARE, ZERO

BACK = b".25 g 0 0 120 90 re f "
OBJECT = ("--halftones","object")
CLASSIC = ("--halftones","classic")
XS = (15,45,75,105)
SPOT = (b"/ColorSpace << /Spot [/Separation /Ink /DeviceCMYK << /FunctionType 2 /Domain [0 1] "
        b"/C0 [0 0 0 0] /C1 [1 0 0 0] /N 1 >>] >>")


def soft_mask(use_transfer=False):
    # Four bands of alpha 0, .25, 1, 0. Transfer can reverse the mask.
    mask = groups.form(b"/H gs 30 0 30 90 re f /F gs 60 0 30 90 re f",
                       b"/I true /CS /DeviceGray",b"/ExtGState << /H << /ca .25 >> /F << /ca 1 >> >>")
    state = b"/M << /TR2 "+ZERO+b" /SMask << /S /Alpha /G 5 0 R "+(
        b"/TR "+INVERT if use_transfer else b"")+b" >> >>"
    return proof(BACK+b"/M gs 1 g 0 0 120 90 re f",state,objects={5:mask})


class TestScreenSelection(unittest.TestCase):
    setUp = core.TestImport.setUp
    plate = printout.TestPlateRendering.plate

    def amounts(self,data,options=(),channel="Black",xs=XS,y=45,dpi=72):
        p = self.plate(data,channel,*options,dpi=dpi)
        return tuple(255-p.getpixel((x*dpi//72,y*dpi//72)) for x in xs)

    def near(self,got,want):
        for x,y in zip(got,want,strict=True):
            self.assertAlmostEqual(x,y,delta=1,msg=(got,want))

    def test_explicit_classic_matches_default_and_transparent_top_uses_page_settings(self):
        for modern in (False,True):
            data = proof(BACK + b"q /T gs 1 g 30 0 30 90 re f Q "
                         b"q /M gs .6 g 60 0 30 90 re f Q /C gs 1 g 90 0 30 90 re f",
                         b"/T << /ca .5 /TR "+ZERO+b" >> /M << /TR2 "+ZERO+b" /BM /Multiply >> "
                         b"/C << /TR2 "+ZERO+b" /BM /Compatible >>",modern=modern)
            default = self.amounts(data)
            self.near(default,(191,95,217,255))
            self.assertEqual(self.amounts(data,CLASSIC),default)
            self.near(self.amounts(data,OBJECT),(191,255,255,255))
        self.plate(data,"Black","--halftones","unknown",reject="classic or object")

    def test_watermark_chooses_top_transfer_and_halftone_per_component(self):
        # The N.3 case. Magenta is reduced by the transparent cyan foreground.
        data = proof(b"0 1 0 0 k 0 0 120 90 re f /A gs 1 0 0 0 k 30 0 90 90 re f "
                     b"/B gs 60 0 60 90 re f /C gs 90 0 30 90 re f",
                     b"/A << /ca .5 /TR2 "+SQUARE+b" /HT 5 0 R >> "
                     b"/B << /TR2 /Default /HT 6 0 R >> /C << /HT /Default >>",
                     objects={5:screen(b"\x10",1),6:screen(b"\xf0",1,b"/TransferFunction "+SQUARE)})
        self.near(self.amounts(data,CLASSIC,"Magenta"),(255,127,64,32))
        # Transfer tables address the final 8-bit amounts. The device
        # quantizes .5 opacity to 128/255 before compositing each mark.
        def transfer(ink):
            return 255-round((255-ink)**2/255)
        self.near(self.amounts(data,OBJECT,"Magenta"),(255,transfer(127),transfer(63),32))
        self.near(self.amounts(data,OBJECT,"Cyan"),(0,192,239,223))
        self.assertEqual(self.amounts(data,OBJECT+("--dots",),"Magenta"),(255,0,255,0))
        self.assertEqual(self.info["Screens"],2)

    def test_zero_opacity_and_zero_shape_have_distinct_ownership(self):
        states = (b"/B << /TR "+INVERT+b" >> /Zero << /ca 0 /TR2 "+ZERO+b" >> "
                  b"/Shape << /AIS true >> /Partial << /ca .25 /AIS false >>")
        data = proof(b"/B gs "+BACK+b"/Zero gs 1 g 30 0 30 90 re f "
                     b"/Shape gs 60 0 30 90 re f /Partial gs 90 0 30 90 re f",states)
        self.near(self.amounts(data,CLASSIC),(64,191,64,143))
        self.near(self.amounts(data,OBJECT),(64,64,64,255))

    def test_soft_mask_coverage_and_mask_transfer_at_each_pixel(self):
        for inverse in (False,True):
            data = soft_mask(inverse)
            expected = (255,255,191,255) if inverse else (191,255,255,191)
            for dpi in (72,144):
                self.near(self.amounts(data,OBJECT,dpi=dpi),expected)
            self.near(self.amounts(data,CLASSIC),(0,48,191,0) if inverse else (191,143,0,191))

    def test_image_soft_mask_including_one_level_of_alpha(self):
        data = proof(BACK+b"/T gs 120 0 0 90 0 0 cm /A Do",
                     b"/T << /TR2 "+ZERO+b" >>",b"/XObject << /A 5 0 R >>",
                     {5:image(bytes([255]*4),b"/ColorSpace /DeviceGray /SMask 6 0 R",4),
                      6:image(bytes([0,1,128,255]),b"/ColorSpace /DeviceGray",4)})
        self.near(self.amounts(data,CLASSIC),(191,190,95,0))
        self.near(self.amounts(data,OBJECT),(191,255,255,255))

    def test_group_opacity_selects_elementary_transfer_not_group_transfer(self):
        nested = groups.form(b"/B gs 1 g 20 0 100 90 re f",b"/I true /CS /DeviceGray",
                             b"/ExtGState << /B << /TR "+ZERO+b" >> >>")
        middle = groups.form(b"/Inner Do",b"/I false",b"/XObject << /Inner 6 0 R >>")
        data = proof(BACK+b"q /T gs 0 0 60 90 re W n /G Do Q /Z gs 60 0 60 90 re W n /G Do",
                     b"/T << /ca .5 /TR2 "+INVERT+b" >> /Z << /ca 0 >>",
                     b"/XObject << /G 5 0 R >>",{5:middle,6:nested})
        self.near(self.amounts(data,CLASSIC),(191,95,191,191))
        self.near(self.amounts(data,OBJECT),(191,255,191,191))

    def test_retained_plate_keeps_earlier_setting_or_borrows_the_only_mark(self):
        # The top object overprints cyan with a transfer on all four channels.
        # Magenta keeps the bottom transfer, including a deliberate Default.
        states = (b"/Top << /TR2 "+INVERT+b" /op true /OPM 1 /ca .5 >> "
                  b"/Bottom << /TR2 "+ZERO+b" >> /Reset << /TR2 /Default >>")
        data = proof(b"/Bottom gs 0 .25 0 0 k 0 0 30 90 re f "
                     b"/Reset gs 30 0 30 90 re f /Top gs .25 0 0 0 k 0 0 90 90 re f "
                     b"0 0 0 0 k 90 0 30 90 re f",states)
        self.near(self.amounts(data,CLASSIC,"Magenta"),(255,64,0,0))
        self.near(self.amounts(data,OBJECT,"Magenta"),(255,64,255,0))
        self.near(self.amounts(data,OBJECT,"Cyan"),(223,223,223,0))
        self.near(self.amounts(data,OBJECT,"Black"),(255,0,255,0))

    def test_named_inks_and_never_painted_areas(self):
        data = proof(b"0 1 0 0 k 0 0 30 90 re f /Top gs "
                     b"/Spot cs .3 scn 10 0 80 90 re f /None cs .8 scn 90 0 30 90 re f",
                     b"/Top << /op true /TR2 "+INVERT+b" >>",
                     SPOT[:-2]+b"/None [/Separation /None /DeviceGray "+INVERT+b"] >>")
        self.near(self.amounts(data,OBJECT,"Magenta"),(255,255,255,0))
        self.near(self.amounts(data,OBJECT,"Black"),(0,255,255,0))
        # The TR2 entry alone covers only primary process components (10.4).
        self.near(self.amounts(data,OBJECT,"Ink"),(77,77,77,0))
        job = proof(b"/Top gs /Spot cs .3 scn 10 0 80 90 re f",
                    b"/Top << /op true /ca .5 /HT << /HalftoneType 5 /Ink 5 0 R /Default 6 0 R >> >>",
                    SPOT,{5:screen(b"\x80",1,b"/TransferFunction "+INVERT),
                          6:screen(b"\x80",1,b"/TransferFunction /Identity")})
        self.near(self.amounts(job,CLASSIC,"Ink"),(39,39,39,0))
        self.near(self.amounts(job,OBJECT,"Ink"),(216,216,216,0))

    def test_absent_channel_under_stencil_image_and_shading(self):
        spot = SPOT.split(b"/Spot ",1)[1][:-3]
        data = proof(b"/Top gs /Spot cs .5 scn q 30 0 0 90 0 0 cm /A Do Q "
                     b"q 30 0 0 90 30 0 cm /B Do Q /S sh",
                     b"/Top << /op true /TR2 "+INVERT+b" >>",
                     SPOT+b" /XObject << /A 5 0 R /B 6 0 R >> /Shading << /S 7 0 R >>",{
                         5:image(bytes([0]),b"/ImageMask true",bits=1),
                         6:image(bytes([77]),b"/ColorSpace "+spot),
                         7:b"<< /ShadingType 2 /ColorSpace "+spot+b" /Coords [60 0 90 0] "
                            b"/Function << /FunctionType 2 /Domain [0 1] /N 1 >> >>"})
        self.near(self.amounts(data,OBJECT,"Black"),(255,255,255,0))
        self.near(self.amounts(data,OBJECT,"Ink"),(128,77,132,0))

    def test_tiling_cell_with_transparency_and_unpainted_holes(self):
        pattern = core.stream(b"/White gs 1 g 0 0 10 15 re f /Partial gs 10 0 10 15 re f",
                     b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 "
                     b"/BBox [0 0 30 15] /XStep 30 /YStep 15 "
                     b"/Resources << /ExtGState << /White << /TR2 "+ZERO+
                     b" >> /Partial << /ca .5 /TR2 "+INVERT+b" >> >> >>")
        data = proof(BACK+b"/Pattern cs /P scn 0 0 120 90 re f",
                     extra=b"/Pattern << /P 5 0 R >>",objects={5:pattern})
        points = tuple(range(5,120,10))
        self.near(self.amounts(data,CLASSIC,xs=points),(0,95,191)*4)
        self.near(self.amounts(data,OBJECT,xs=points),(255,160,191)*4)

    def test_zero_opacity_in_knockout_can_displace_a_mark(self):
        states = b"/ExtGState << /B << /TR "+INVERT+b" >> /Z << /ca 0 /TR "+ZERO+b" >> >>"
        for knockout in (False,True):
            group = groups.form(b"/B gs "+BACK+b"/Z gs 1 g 30 0 60 90 re f",
                                b"/I true /K "+(b"true" if knockout else b"false"),states)
            data = proof(b"/G Do",extra=b"/XObject << /G 5 0 R >>",objects={5:group})
            self.near(self.amounts(data,OBJECT),(64,255,255,64) if knockout else (64,64,64,64))

    def test_separate_stroking_and_nonstroking_constants(self):
        data = proof(BACK+b"/G gs 1 g 1 G 10 w 40 20 40 50 re B",
                     b"/G << /ca 0 /CA .5 /TR "+ZERO+b" >>")
        self.near(self.amounts(data,OBJECT,xs=(15,40,58,80,105)),(191,255,191,255,191))


if __name__ == "__main__":
    unittest.main()
