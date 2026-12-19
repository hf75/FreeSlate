"""Clause 11.6.7. State at definition, call and repeated pattern cells."""
import unittest

import test_pdf as core
import test_groups as groups
import test_plates as printing
import test_validation as checks
import test_document as doc
import test_icc as icc
import test_icc_mpe as floating

AREA = b" 0 0 120 90 re f "
PATTERN = b" /Pattern cs /P scn "+AREA
STENCIL = b"/ColorSpace << /PC [/Pattern /DeviceRGB] >> "
XGS = b"/ExtGState << /M << /BM /Multiply >> /Half << /ca .5 >> >>"
PAGE = b"/Group << /S /Transparency /I true /CS /DeviceCMYK >>"


def tile(drawing,resources=XGS,uncolored=False):
    return core.stream(drawing,b"/PatternType 1 /PaintType "+(b"2" if uncolored else b"1")+
                       b" /TilingType 2 /BBox [0 0 30 30] /XStep 30 /YStep 30 /Resources << "+resources+b" >>")


def pattern(content,definition,extra=b"",native=False,objects=None,modern=True):
    res = b"/Pattern << /P 5 0 R >> "+XGS+b" "+extra
    return checks.base(content,{3:doc.page((PAGE if native else b"")+b" /Resources << "+res+b" >>"),
                                5:definition,**(objects or {})},v20=modern)


def shading(state=b"",space=b"/DeviceRGB",paint=b"1 0 0"):
    return (b"<< /Type /Pattern /PatternType 2 /ExtGState << "+state+b" >> "
            b"/Shading << /ShadingType 2 /ColorSpace "+space+b" /Coords [0 0 120 0] "
            b"/Function << /FunctionType 2 /Domain [0 1] /N 1 /C0 ["+paint+b"] /C1 ["+paint+b"] >> >> >>")


class TestPatternTransparency(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    plate = printing.TestPlateRendering.plate
    validate = checks.TestValidation.validate

    def close(self,x,expected,y=40):
        rgb = self.rgb.getpixel((x,y))
        for got,want in zip(rgb,expected):
            self.assertAlmostEqual(got,want*255,delta=2,msg=(x,y,rgb,expected))

    def test_uncolored_cell_and_nested_groups_accept_transparency_but_no_color(self):
        for modern in (False,True):
            for nested in (False,True):
                body = b"/Half gs 0 0 30 30 re f"
                obj = {}
                resources = XGS
                if nested:
                    obj[6] = groups.form(body,b"/I false",XGS)
                    resources = b"/XObject << /F 6 0 R >>"
                    body = b"/F Do"
                data = pattern(b"/Half gs /PC cs 1 0 0 /P scn"+AREA,tile(body,resources,True),
                               STENCIL,objects=obj,modern=modern)
                self.validate(data)
                self.render(data)
                self.close(45,(1,.75,.75))
            bad = {6:groups.form(b"0 g 0 0 30 30 re f",b"/I false")}
            data = pattern(b"/PC cs 1 0 0 /P scn"+AREA,
                tile(b"/F Do",b"/XObject << /F 6 0 R >>",True),STENCIL,objects=bad,modern=modern)
            self.validate(data,"content.stencil.color")

    def test_repeated_nonisolated_tile_sees_local_backdrop_and_outer_opacity_once(self):
        background = b".8 .4 .2 rg 0 0 60 90 re f .2 .6 .8 rg 60 0 60 90 re f "
        cell = tile(b"/M gs .5 1 .5 rg 0 0 30 30 re f")
        for modern in (False,True):
            for alpha in (1,.5):
                data = pattern(background+(b"/Half gs" if alpha<1 else b"")+PATTERN,cell,modern=modern)
                self.render(data)
                for x in (10,40,70,100):
                    red,green,blue = (.8,.4,.2) if x < 60 else (.2,.6,.8)
                    self.close(x,(red*(1-alpha*.5),green,blue*(1-alpha*.5)))

    def test_repeated_tile_on_cmyk_group_multiplies_actual_plates(self):
        background = b".4 0 0 0 k 0 0 60 90 re f .8 0 0 0 k 60 0 60 90 re f /Half gs "
        cell = tile(b"/M gs .5 0 0 0 k 0 0 30 30 re f")
        data = pattern(background+PATTERN,cell,native=True)
        cyan = self.plate(data,"Cyan")
        for x in (10,40,70,100):
            self.assertAlmostEqual(cyan.getpixel((x,40)),(.6 if x<60 else .2)*.75*255,delta=2,msg=x)

    def test_shading_definition_and_object_have_separate_opacity(self):
        for modern in (False,True):
            for state,alpha in ((b"/ca .5",.25),(b"/CA .25 /LW 30",.5),(b"",.5)):
                data = pattern(b"/Half gs"+PATTERN,shading(state),modern=modern)
                self.render(data)
                self.close(25,(1,1-alpha,1-alpha))

    def test_shading_inherits_initial_stream_intent_and_uses_local_override(self):
        def neutral(y):
            return floating.mpe(1,3,floating.matrix(1,3,0,0,0,.9642*y,y,.8249*y))
        profile = icc.profile(b"GRAY",b"XYZ ",{b"D2B1":neutral(0),b"D2B0":neutral(1)})
        for setting,want in ((b"",0),(b"/RI /Perceptual",1)):
            data = pattern(b"/Perceptual ri"+PATTERN,
                shading(setting,b"[/ICCBased 6 0 R]",b"0"),objects={6:core.stream(profile,b"/N 1")})
            self.render(data)
            self.close(25,(want,)*3)

    def test_cell_overlaps_before_object_opacity_and_mask(self):
        cell = tile(b"1 0 0 rg 0 0 20 30 re f 0 0 1 rg 10 0 20 30 re f")
        data = pattern(b"/Half gs"+PATTERN,cell)
        self.render(data)
        for dx in (0,30,60,90):
            self.close(dx+5,(1,.5,.5))
            self.close(dx+15,(.5,.5,1))
            self.close(dx+25,(.5,.5,1))
