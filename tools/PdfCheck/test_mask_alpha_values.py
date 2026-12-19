"""11.5.2, 11.6.4 and 11.6.5. Separating alpha from colour computation."""
import unittest

import test_pdf as core
import test_groups as groups
import test_validation as checks
import test_plates as printing
from test_group_masks import byte, SQUARED, INVERT
from test_image_extra import image
from test_mask_sources import version, TINT
from test_transparency_more import mask

WHOLE=b"0 0 120 90 re f "
RGB=b"/I true /CS /DeviceRGB"
ALPHA=b"/S /Alpha /G 5 0 R"
STRETCH=b"/TR << /FunctionType 2 /Domain [0 1] /N 1 /C0 [-.5] /C1 [1.5] >>"


def alpha_mask(transfer):
    # The first column is opaque, the next is two overlapping layers at 50 %.
    # Group alpha is 1, .75, 0. BC must not contribute, including outside BBox.
    return mask(RGB,b"1 0 0 rg 0 0 40 90 re f /H gs 1 g "+WHOLE+b"0 g "+WHOLE,
                groups.STATES,b"/BC [1 1 1] "+transfer,subtype=b"Alpha")


def nested():
    controls=b"/ExtGState << /M << /SMask << /S /Luminosity /G 6 0 R >> >> /Off << /SMask /None >> >>"
    return mask(b"/I true",b"/M gs 1 0 0 rg 0 0 40 90 re f /Off gs 0 g 40 0 40 90 re f",
                controls,subtype=b"Alpha",more={6:groups.form(b"0 1 0 rg "+WHOLE,RGB)})


def reuse(reverse):
    # A two-cell image uses a nonlinear tint transform. Its cache entry for
    # coverage must never replace the coloured image in either paint order.
    left=b"q 80 0 0 90 0 0 cm /Pic Do Q "
    right=b"q /M gs 0 g 80 0 40 90 re f Q "
    page=core.PAGE[:-2]+b"/Resources << /ExtGState << /M << /SMask << "+ALPHA+b" >> >> >> /XObject << /Pic 6 0 R >> >> >>"
    return core.pdf(right+left if reverse else left+right,{
        3:page,5:groups.form(b"120 0 0 90 0 0 cm /Pic Do",b"/I true",b"/XObject << /Pic 6 0 R >>"),
        6:image(b"\0\xff",b"/ColorSpace "+TINT,2)})


def unused_colour():
    # The colour of the nested group would use a PDF 1.7 endpoint and would
    # require rasterisation in HTML. Its alpha can be emitted as vector paths.
    controls=(b"/ExtGState << /D << /BM /ColorDodge /ca .5 >> >> /ColorSpace << /Void "
              b"[/Separation /None /DeviceGray << /FunctionType 2 /Domain [0 1] /N 1 >>] >>")
    program=b"/D gs 1 0 0 rg 0 0 40 90 re f /Void cs 1 scn 40 0 40 90 re f"
    return mask(RGB,b"/Inner Do",b"/XObject << /Inner 6 0 R >>",subtype=b"Alpha",
                more={6:groups.form(program,b"/I true /CS /DeviceCMYK",controls)})


class TestMaskAlphaValues(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate
    check=groups.TestGroups.check
    assertNear=groups.TestGroups.assertNear
    plate=printing.TestPlateRendering.plate

    def test_alpha_transfer_follows_coverage_and_clips_both_ends(self):
        for modern in (False,True):
            for tr,expected in [(b"/TR /Identity",[1,.75,0]),(INVERT,[0,.25,1]),
                                (SQUARED,[1,.75**2,0]),(STRETCH,[1,1,0])]:
                with self.subTest(modern=modern,transfer=tr):
                    data=version(alpha_mask(tr),modern)
                    self.check(data,[byte(a) for a in expected],source_renderers=())
                    if tr==STRETCH:
                        self.validate(data)
                        plate=self.plate(data,"Black")
                        self.assertEqual([plate.getpixel(p) for p in groups.POINTS],
                                         [0,0,255])

    def test_coverage_only_skips_blend_and_preserves_no_ink(self):
        for modern in (False,True):
            data=version(unused_colour(),modern)
            self.check(data,[byte(.5),byte(0),byte(0)],source_renderers=())
            self.assertNotIn("mix-blend-mode:color-dodge",self.html)
            self.assertNotIn("data:image/png",self.html)
            self.validate(data)

    def test_luminosity_inside_alpha_and_none_resets_mask(self):
        for modern in (False,True):
            data=version(nested(),modern)
            self.check(data,[byte(.59),byte(1),byte(0)],source_renderers=())
            self.validate(data)

    def test_image_cache_distinguishes_coverage_from_colour(self):
        for modern in (False,True):
            for reverse in (False,True):
                data=version(reuse(reverse),modern)
                self.check(data,[(0,255,0),(255,0,255),(0,0,0)],source_renderers=())
                if reverse:
                    self.validate(data)
