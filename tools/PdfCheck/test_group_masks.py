"""11.5–11.6. Mask colour is independent of device tints and of the incoming group."""
import sys
import unittest
from pathlib import Path

import test_groups as groups
import test_icc as icc
import test_pdf as core
import test_plates as printing
import test_validation as checks
from test_mask_sources import version
from test_transparency_more import mask, gray
from test_process_groups import ALL, BASE, SOURCE, CMYK, B, S, channel

BC = (.2,.3,.4,.1)
PAPER = b"/BC [.2 .3 .4 .1]"
SQUARED = b"/TR << /FunctionType 2 /Domain [0 1] /N 2 >>"
INVERT = b"/TR << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1] /C1 [0] >>"


def luminance(ink):
    return max(0,1-sum(x*y for x,y in zip(ink,(.30,.59,.11,1))))


def byte(coverage):
    return gray(round(255*min(1,max(0,1-coverage))))


def multiply(a,b):
    return tuple(1-channel("Multiply",1-u,1-v) for u,v in zip(a,b))


def derived(isolated,transfer=b""):
    return mask((b"/I true " if isolated else b"")+b"/CS /DeviceCMYK",
                b"/M gs "+BASE+b"0 0 40 90 re f "+SOURCE+b"40 0 40 90 re f",
                groups.STATES,PAPER+b" "+transfer)


def mask_profile():
    return mask(b"/CS [/ICCBased 6 0 R]",b"/P cs .1 .2 .3 scn 0 0 80 90 re f /H gs .9 .8 .7 scn 40 0 40 90 re f",
                groups.STATES+b" /ColorSpace << /P [/ICCBased 6 0 R] >>",b"/BC [1 0 0] "+INVERT,
                more={6:core.stream(icc.swapped_rgb(),b"/N 3")})


def transformed():
    # The outer mask sees the translation active at gs and its own scale.
    # The inner alpha mask has half coverage on only the first 20 units.
    resources = b"/ExtGState << /M << /SMask << /S /Alpha /G 6 0 R >> >> >>"
    outer = groups.form(b"/M gs .4 .2 .1 .2 k 0 0 40 90 re f",CMYK,resources,b"0 0 40 90")
    outer = outer.replace(b"/Subtype /Form",b"/Subtype /Form /Matrix [2 0 0 1 0 0]")
    inner = groups.form(b"/H gs 1 g 0 0 20 90 re f",b"/I true",groups.STATES)
    state = b"/SMask << /S /Luminosity /G 5 0 R /BC [0 0 0 .75] "+SQUARED+b" >>"
    return core.pdf(b"1 0 0 1 40 0 cm /Outer gs 1 0 0 1 -40 0 cm 0 g"+ALL,{
        3:core.PAGE[:-2]+b"/Resources << /ExtGState << /Outer << "+state+b" >> >> >> >>",
        5:outer,6:inner})


def mixed_parent():
    # Transparency mask itself converts a named colour via the alternate.
    # The desktop printer might have that ink. This must not change the mask.
    res = printing.SPOT+b" /ExtGState << /T << /SMask << /S /Luminosity /G 6 0 R >> >> >>"
    data = groups.grouped(b"/T gs 1 0 0 0 k"+ALL,CMYK,resources=res,
        extra={6:groups.form(b"/Spot cs 1 scn 0 0 40 90 re f .5 scn 40 0 40 90 re f",
                             CMYK,printing.SPOT)})
    return data


class TestGroupMasks(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate
    check = groups.TestGroups.check
    assertNear = groups.TestGroups.assertNear
    plate = printing.TestPlateRendering.plate

    def test_device_luminance_clips_after_weighting_and_black(self):
        data = mask(CMYK,b"1 .25 .1 .4 k 0 0 40 90 re f .9 1 .8 .6 k 40 0 40 90 re f")
        for modern in (False,True):
            source = version(data,modern)
            self.check(source,[byte(luminance((1,.25,.1,.4))),byte(0),byte(0)],source_renderers=())
            self.validate(source)

    def test_backdrop_isolation_and_transfer_order(self):
        for isolated in (False,True):
            for transfer,fn in ((b"/TR /Identity",lambda v:v),(INVERT,lambda v:1-v),(SQUARED,lambda v:v*v)):
                data = derived(isolated,transfer)
                values = [B,S] if isolated else [multiply(BC,c) for c in (B,S)]
                with self.subTest(isolated=isolated,transfer=transfer):
                    self.check(data,[byte(fn(luminance(c))) for c in (*values,BC)],source_renderers=())

    def test_icc_luminance_is_pcs_y_of_composite(self):
        # The profile swaps the red and blue primaries. Green has a two-piece
        # response and blue has gamma 2. Compare the PCS before display gamma.
        y1 = .06061*.1+.716905*.1+.222485*.3**2
        y2 = .06061*.5+.716905*.25+.222485*.5**2
        for modern in (False,True):
            data = version(mask_profile(),modern)
            self.check(data,[byte(1-y) for y in (y1,y2,.06061)],source_renderers=())
            self.validate(data)

    def test_nested_masks_capture_transform_at_activation(self):
        v = (.25+luminance((.4,.2,.1,.2)))/2
        for modern in (False,True):
            data = version(transformed(),modern)
            self.check(data,[byte(x*x) for x in (.25,v,.25)],source_renderers=())
            self.validate(data)

    def test_spot_alternate_in_luminosity_mask_even_on_spot_device(self):
        values = [.3,.65,0]
        self.check(mixed_parent(),[(round(255*(1-v)),255,255) for v in values],source_renderers=())
        plate = self.plate(mixed_parent(),"Cyan")
        for pt,v in zip(groups.POINTS,values):
            self.assertAlmostEqual(plate.getpixel(pt),round(255*(1-v)),delta=2)
        self.assertEqual(self.plate(mixed_parent(),"RedInk").getextrema(),(255,255))

    def test_unused_mask_space_and_backdrop_are_checked(self):
        for modern in (False,True):
            for form_space,entries,expected in [(b"/I true",b"","smask.space"),(CMYK,b"/BC [1]","smask.backdrop"),
                    (b"/I true /CS [/Indexed /DeviceRGB 0 <000000>]",b"","group.space")]:
                data = mask(form_space,b"",extra=entries).replace(b"/M gs",b"     ")
                self.validate(version(data,modern),expected)

    def test_blending_profile_must_have_a_reverse_transform(self):
        from test_process_groups import profile_page
        for modern in (False,True):
            result = self.validate(version(profile_page(4,both=False),modern),"group.icc.direction")
            self.assertEqual(result["group.icc.direction"]["Clause"],"11.3.4")
            self.validate(version(profile_page(4),modern))
            self.validate(version(profile_page(3),modern))

    def test_alpha_mask_ignores_group_colour_and_backdrop(self):
        data = mask(CMYK,b"/H gs "+BASE+b"0 0 40 90 re f /Z gs "+SOURCE+b"40 0 40 90 re f",
                    groups.STATES,b"/BC [1 0 1 0] "+INVERT,subtype=b"Alpha")
        self.check(data,[byte(.5),byte(1),byte(1)],source_renderers=())

    def test_mask_luminosity_uses_native_image_samples(self):
        from test_image_extra import image
        data = mask(CMYK,b"80 0 0 90 0 0 cm /Pic Do",b"/XObject << /Pic 6 0 R >>",
                    more={6:image(bytes([255,64,26,102,64,220,32,64]),b"/ColorSpace /DeviceCMYK",2)})
        self.check(data,[byte(luminance([i/255 for i in v])) for v in ((255,64,26,102),(64,220,32,64),(0,0,0,255))],
                   source_renderers=())


def examples(directory):
    directory.mkdir(parents=True,exist_ok=True)
    for name,pdf in {"mixed":mixed_parent(),"xy":transformed(),"mask-icc":mask_profile(),
                     "mask-cmyk":derived(False,SQUARED),"mask-i":derived(True,SQUARED)}.items():
        (directory/(name+".pdf")).write_bytes(pdf)


if __name__ == "__main__":
    if len(sys.argv)==3 and sys.argv[1]=="--examples":
        examples(Path(sys.argv[2]))
    else:
        unittest.main()
