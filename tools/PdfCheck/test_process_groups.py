"""Independent component arithmetic for mixed transparency groups in both editions."""
from math import sqrt
from pathlib import Path
import sys
import unittest

import test_pdf as core
import test_groups as groups
import test_plates as printing
import test_icc as icc
from test_mask_sources import version

MODES = "Normal Multiply Screen Overlay Darken Lighten ColorDodge ColorBurn HardLight SoftLight Difference Exclusion Hue Saturation Color Luminosity".split()
B = (.64,.24,.08,.28)
S = (.08,.68,.44,.12)
ALL = b" 0 0 120 90 re f "
CMYK = b"/I true /CS /DeviceCMYK"
BASE = b".64 .24 .08 .28 k "
SOURCE = b".08 .68 .44 .12 k "


def channel(mode,b,s):
    if mode == "Normal": return s
    if mode == "Multiply": return b*s
    if mode == "Screen": return 1-(1-b)*(1-s)
    if mode == "Darken": return min(b,s)
    if mode == "Lighten": return max(b,s)
    if mode == "Overlay": return channel("HardLight",s,b)
    if mode == "HardLight": return b*s*2 if s <= .5 else 1-(1-b)*(2-2*s)
    if mode == "SoftLight":
        d = sqrt(b) if b>.25 else 16*b**3-12*b**2+4*b
        return b+(2*s-1)*((d-b) if s>.5 else b*(1-b))
    if mode == "ColorDodge": return 0 if b<=0 else 1 if s>=1 else min(1,b/(1-s))
    if mode == "ColorBurn": return 1 if b>=1 else 0 if s<=0 else max(0,1-(1-b)/s)
    if mode == "Difference": return abs(b-s)
    if mode == "Exclusion": return b*(1-s)+(1-b)*s
    raise ValueError(mode)


def lum(c):
    return sum(k*v for k,v in zip((.3,.59,.11),c))


def saturation(c,other):
    i,j,k = sorted(range(3),key=lambda p:c[p])
    result = [0]*3
    if c[k]>c[i]:
        result[k] = max(other[:3])-min(other[:3])
        result[j] = result[k]*(c[j]-c[i])/(c[k]-c[i])
    return result


def function(mode,b,s):
    if mode in MODES[:12]:
        return [channel(mode,u,v) for u,v in zip(b,s)]
    c = {"Color":s, "Luminosity":b, "Hue":saturation(s,b), "Saturation":saturation(b,s)}[mode]
    target = s if mode=="Luminosity" else b
    shift = lum(target)-lum(c)
    rgb = [v+shift for v in c[:3]]
    y = lum(rgb)
    low,high = min(rgb),max(rgb)
    if low<0:
        rgb = [y+(v-y)*y/(y-low) for v in rgb]
    if high>1:
        rgb = [y+(v-y)*(1-y)/(high-y) for v in rgb]
    return [*rgb,target[3]]


def lights(c):
    return [1-x for x in c]


def display(c,a=1):
    return tuple(round(255*(1-a+a*max(0,min(1,k+c[3]-1)))) for k in c[:3])


def modes_page(modern,spot=False,isolated=True,implicit=False):
    content = (b"/Spot cs .64 scn " if spot else BASE)+ALL
    states = b""
    for i,mode in enumerate(MODES):
        label = b"/M%d"%i
        states += label+b" << /BM /"+mode.encode()+b" >> "
        content += b"q "+label+b" gs "+(b".08 scn " if spot else SOURCE)+b"%d %d 30 20 re f Q "%(30*(i%4),20*(i//4))
    resources = b"/ExtGState << "+states+b" >> "+(printing.SPOT if spot else b"")
    if isolated:
        result = groups.grouped(content,CMYK,resources=resources)
    else:
        page_group = b"" if implicit else b"/Group << /S /Transparency /CS /DeviceCMYK >> "
        result = core.pdf(content,{3: core.PAGE[:-2]+page_group+b"/Resources << "+resources+b" >> >>"})
    return version(result,modern)


def nested(knockout=False,isolated=False,modern=True):
    flags = (CMYK if isolated else b"/I false")+(b" /K true" if knockout else b"")
    outer = b"q /A gs "+BASE+ALL+b"Q /G gs /Inner Do"
    inner = b"/D gs .1 .2 .3 .1 k 0 0 80 90 re f /M gs "+SOURCE+b"40 0 80 90 re f"
    res = b"/ExtGState << /D << /ca .8 >> /M << /BM /Multiply /ca .5 >> >>"
    return version(groups.grouped(outer,CMYK,resources=b"/ExtGState << /A << /ca .75 >> /G << /ca .6 >> >> "
        b"/XObject << /Inner 6 0 R >>",extra={6:groups.form(inner,flags,res)}),modern)


def profile_page(n=3,both=True):
    from test_graphics_iso import inverse_cmyk
    tags = {b"A2B0":icc.legacy_lut(16,lambda c,m,y,k: 1-k)}
    if both:
        tags[b"B2A0"] = inverse_cmyk("mft2")
    binary = icc.swapped_rgb() if n==3 else icc.profile(b"CMYK",b"Lab ",tags,version=2)
    a,b = (b".1 .2 .3",b".9 .8 .7") if n==3 else (b"0 .2 .4 .2",b".7 .2 0 .8")
    program = b"/P cs "+a+b" scn 0 0 80 90 re f /H gs "+b+b" scn 40 0 80 90 re f"
    return groups.grouped(program,b"/I true /CS [/ICCBased 6 0 R]",resources=groups.STATES+
                          b" /ColorSpace << /P [/ICCBased 6 0 R] >>",
                          extra={6:core.stream(binary,b"/N %d"%n)})


def composite(b,ab,s,a,mode="Normal"):
    out = ab+a-ab*a
    return ([(ab*(1-a)*v+a*(1-ab)*w+ab*a*f)/out for v,w,f in zip(b,s,function(mode,b,s))],out)


def expected_nested(first,second,k,isolated):
    b = lights(B)
    ab = .75
    x,a = (b,0) if isolated else (b,ab)
    if first and not (k and second):
        x,a = composite(x,a,lights((.1,.2,.3,.1)),.8)
    if second:
        x,a = composite(x,a,lights(S),.5,"Multiply")
    opacity = (.5 if second and (not first or k) else .9 if second else .8)
    if not isolated:
        x = [(c*a-(1-opacity)*v*ab)/opacity for c,v in zip(x,b)]
    return display(*composite(b,ab,x,opacity*.6))


class TestProcessGroups(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    plate = printing.TestPlateRendering.plate
    inks = printing.TestPlateRendering.inks
    check = groups.TestGroups.check
    assertNear = groups.TestGroups.assertNear

    def close(self,got,expected,context,limit=2):
        self.assertLessEqual(max(abs(u-v) for u,v in zip(got,expected)),limit,(context,got,expected))

    def test_sixteen_modes_in_subtractive_page_and_child(self):
        for modern in (False,True):
            for isolated in (False,True):
                data = modes_page(modern,isolated=isolated)
                self.render(data)
                for i,mode in enumerate(MODES):
                    point = (15+30*(i%4),79-20*(i//4))
                    expected = display(function(mode,lights(B),lights(S)))
                    self.close(self.rgb.getpixel(point),expected,(modern,isolated,mode))

    def test_plate_components_and_nonseparable_black(self):
        data = modes_page(True)
        for k,ink in enumerate(printing.PROCESS):
            image = self.plate(data,ink)
            for i,mode in enumerate(MODES):
                point = (15+30*(i%4),79-20*(i//4))
                self.assertAlmostEqual(image.getpixel(point),round(255*function(mode,lights(B),lights(S))[k]),
                                       delta=1,msg=(ink,mode))

    def test_nonseparable_modes_on_inherited_print_space(self):
        data = modes_page(False,isolated=False,implicit=True)
        for k,ink in enumerate(printing.PROCESS):
            image = self.plate(data,ink)
            for i,mode in enumerate(MODES):
                point = (15+30*(i%4),79-20*(i//4))
                self.assertAlmostEqual(image.getpixel(point),round(255*function(mode,lights(B),lights(S))[k]),
                                       delta=1,msg=(ink,mode))

    def test_device_transfer_survives_group_projection(self):
        states = b"/ExtGState << /Ink << /TR "+printing.INVERT+b" >> >>"
        data = groups.grouped(b".25 0 0 0 k 0 0 40 90 re f /Ink gs 40 0 40 90 re f",CMYK,resources=states)
        plane = self.plate(data,"Cyan")
        for pt,w in zip(groups.POINTS,[191,64,255]):
            self.assertAlmostEqual(plane.getpixel(pt),w,delta=1)
        self.assertEqual(self.info["TransferFunctions"],1)

    def test_spot_keeps_identity_and_uses_white_preserving_modes(self):
        for modern in (False,True):
            image = self.plate(modes_page(modern,spot=True),"RedInk")
            self.assertEqual(self.info["SpotNames"],["RedInk"])
            for i,mode in enumerate(MODES):
                expected = channel(mode if i<10 else "Normal",.36,.92)
                self.assertAlmostEqual(image.getpixel((15+30*(i%4),79-20*(i//4))),round(255*expected),
                                       delta=2,msg=mode)

    def test_knockout_and_initial_backdrop_with_group_opacity(self):
        for modern in (False,True):
            for knockout in (False,True):
                for isolated in (False,True):
                    expected = [expected_nested(a,b,knockout,isolated) for a,b in [(1,0),(1,1),(0,1)]]
                    with self.subTest(modern=modern,knockout=knockout,isolated=isolated):
                        self.check(nested(knockout,isolated,modern),expected,source_renderers=())

    def test_icc_component_interpolation_before_display_profile(self):
        def srgb(v):
            encoded = 12.92*v if v<=.0031308 else 1.055*v**(1/2.4)-.055
            return round(255*encoded)
        def swapped(r,g,b):
            return tuple(map(srgb,(b*b,g*.5 if g<=.5 else .25+(g-.5)*1.5,r)))
        # Outside the overlap the second object has no group backdrop.
        # Convert the unassociated sample before applying its alpha to paper.
        def over_paper(pixel):
            return tuple(round((v+255)/2) for v in pixel)
        rgb = [swapped(.1,.2,.3),swapped(.5,.5,.5),over_paper(swapped(.9,.8,.7))]
        gray = [(srgb(((y+16)/116)**3),)*3 for y in (80,50,20)]
        gray[2] = over_paper(gray[2])
        for modern in (False,True):
            for n,expected in ((3,rgb),(4,gray)):
                with self.subTest(n=n,modern=modern):
                    self.check(version(profile_page(n),modern),expected,source_renderers=())
                    self.assertFalse(self.info["Warnings"])

    def test_nested_rgb_and_gray_inherited_foreground_and_cmyk_overprint(self):
        # The DeviceRGB subgroup inherits the parent's original RGB paint.
        # Its RGB result is then separated. The gray group paints K alone.
        res = b"/XObject << /Red 6 0 R /Gray 7 0 R >> " + groups.STATES
        data = groups.grouped(BASE+ALL+b".8 .4 .2 rg /M gs /Red Do /Gray Do",CMYK,resources=res,
            extra={6:groups.form(b"0 0 40 90 re f",b"/I true /CS /DeviceRGB"),
                   7:groups.form(b".6 g 40 0 40 90 re f",b"/I true /CS /DeviceGray")})
        self.check(data,[display(function("Multiply",lights(B),s)) for s in (
            (1,.6,.4,.8),(1,1,1,.6),(1,1,1,1))],source_renderers=())
        data = groups.grouped(BASE+ALL+b"/O gs 0 .5 0 0 k 0 0 80 90 re f /N gs 0 .5 0 0 k 40 0 40 90 re f",
            CMYK,resources=b"/ExtGState << /O << /op true /OPM 1 >> /N << /op true /OPM 0 >> >>")
        self.check(data,[display(lights((.64,.5,.08,.28))),display(lights((0,.5,0,0))),display(lights(B))],
                   source_renderers=())

    def test_inline_xobject_and_named_colour_are_equivalent_in_a_group(self):
        from test_image_extra import image
        image_data = bytes((51,0,102,51))
        resources = (b"/XObject << /Pic 6 0 R >> /ColorSpace << /Four /DeviceCMYK >> "
                     b"/ExtGState << /M << /BM /Multiply /ca .8 >> >>")
        program = (BASE+ALL+b"/M gs q 40 0 0 90 0 0 cm BI /W 1 /H 1 /BPC 8 /CS /CMYK ID "+image_data+
                   b" EI Q q 40 0 0 90 40 0 cm /Pic Do Q /Four cs .2 0 .4 .2 scn 80 0 40 90 re f")
        expected = display(*composite(lights(B),1,lights((.2,0,.4,.2)),.8,"Multiply"))
        data = groups.grouped(program,CMYK,resources=resources,
                              extra={6:image(image_data,b"/ColorSpace /DeviceCMYK",1)})
        for modern in (False,True):
            self.check(version(data,modern),[expected]*3,source_renderers=())

    def test_images_stencils_shading_and_group_local_clips(self):
        from test_image_extra import image
        objects = {
            6:image(bytes([64,0,0,96]),b"/ColorSpace /DeviceCMYK",1),
            7:image(b"\x00",b"/ImageMask true",bits=1),
            8:(b"<< /ShadingType 2 /ColorSpace /DeviceCMYK /Coords [80 0 120 0] "
               b"/Function << /FunctionType 2 /Domain [0 1] /N 1 /C0 [.25 0 0 .4] /C1 [.25 0 0 .4] >> >>")
        }
        res = groups.STATES + b" /XObject << /I 6 0 R /S 7 0 R >> /Shading << /Gradient 8 0 R >>"
        data = groups.grouped(BASE+ALL+b"/M gs q 40 0 0 90 0 0 cm /I Do Q "
                              b"q .25 0 0 .4 k 40 0 0 90 40 0 cm /S Do Q "
                              b"q 80 0 40 90 re W n /Gradient sh Q",CMYK,resources=res,extra=objects)
        expected = [display(function("Multiply",lights(B),lights((.25,0,0,k)))) for k in (96/255,.4,.4)]
        self.check(data,expected,source_renderers=())

    def test_dashed_curve_glyph_path_and_rotated_tile(self):
        tile = core.stream(b".6 .4 .2 .1 k 0 0 4 8 re f",
            b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 2 /BBox [0 0 8 8] "
            b"/XStep 8 /YStep 8 /Resources << >> /Matrix [0 1 -1 0 120 0]")
        res = (b"/Pattern << /P 6 0 R >> "
               b"/Font << /F << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>")
        program = (b"0 0 0 1 K 4 w 1 J [10 10] 0 d 0 10 m 30 10 60 10 80 10 c S "
                   b"0 0 0 1 k BT /F 52 Tf 5 26 Td (A) Tj ET "
                   b"/Pattern cs /P scn 80 0 40 90 re f")
        self.render(groups.grouped(program,CMYK,resources=res,extra={6:tile}))
        for x,w in [(4,0),(15,255),(24,0),(35,255)]:
            self.close(self.rgb.getpixel((x,79)),(w,)*3,x)
        self.assertIn("A",self.page["Text"])
        self.assertIn('aria-label="A"',self.html)
        self.assertGreater(sum(self.rgb.crop((0,20,60,67)).convert("L").histogram()[:40]),80)
        for y in range(10,80,8):
            self.close(self.rgb.getpixel((91,89-y)),display(lights((.6,.4,.2,.1))),y)
            self.close(self.rgb.getpixel((91,85-y)),(255,255,255),y)

    def test_enter_icc_from_device_and_leave_for_device_gray(self):
        # A linear RGB ICC space with exchanged R/B and nonlinear G/B.
        # Device white and black in equal parts give native .5 on each
        # channel before display conversion and the gray weighted sum.
        resources = groups.STATES + b" /ColorSpace << /P [/ICCBased 7 0 R] >>"
        child = groups.form(b"0 0 0 rg 0 0 80 90 re f /H gs 1 1 1 rg 40 0 80 90 re f",
                            b"/I true /CS [/ICCBased 7 0 R]",resources)
        data = groups.grouped(b"/Inner Do",b"/I true /CS /DeviceGray",
            resources=b"/XObject << /Inner 6 0 R >>",extra={6:child,7:core.stream(icc.swapped_rgb(),b"/N 3")})
        self.check(data,[(0,)*3,(143,)*3,(255,)*3],source_renderers=())


def examples(directory):
    directory.mkdir(parents=True,exist_ok=True)
    for name,data in {
        "modes":modes_page(True),"page":modes_page(False,isolated=False),
        "spot":modes_page(True,True),"rgb":profile_page(),"quad":profile_page(4),
        **{f"nested-{k}-{i}":nested(k,i) for i in range(2) for k in range(2)},
    }.items():
        (directory/(name+".pdf")).write_bytes(data)


if __name__ == "__main__":
    if len(sys.argv)==3 and sys.argv[1]=="--examples":
        examples(Path(sys.argv[2]))
    else:
        unittest.main()
