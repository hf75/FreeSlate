"""Independent numeric counterparts of ISO 32000-1 Annex L, with original artwork."""
import unittest

import test_calibrated_output as cal
import test_fonts as fonts
import test_gradient_domain as gradients
import test_groups as groups
import test_icc as icc
import test_pdf as core
import test_plates as printing
import test_process_groups as blends
import test_shading as mesh
from test_prepress import sheet


def swatches(operators):
    size = 120 // len(operators)
    return b" ".join(p + b" %d 0 %d 90 re f" % (x*size, size)
                     for x, p in enumerate(operators))


def lab(lightness, a, b):
    f = (lightness + 16)/116
    xyz = [w * cal.lab_inverse(p) for w, p in zip(cal.D65, (f+a/500, f, f-b/200))]
    return tuple(round(255*cal.clamp(12.92*n if n <= .0031308 else 1.055*n**(1/2.4)-.055))
                 for n in cal.multiply(cal.LINEAR, xyz))


def devicen(inks, samples, code):
    name = b" ".join(b"/" + name.encode() for name in inks)
    function = core.stream(code, b"/FunctionType 4 /Domain [" + b"0 1 "*len(inks)
                           + b"] /Range [0 1 0 1 0 1 0 1]")
    image = core.stream(bytes(x for tint in samples for x in tint),
                        b"/Type /XObject /Subtype /Image /Width %d /Height 1 " % len(samples)
                        + b"/BitsPerComponent 8 /Interpolate false /ColorSpace [/DeviceN ["
                        + name + b"] /DeviceCMYK 6 0 R]")
    return sheet(b"q 120 0 0 90 0 0 cm /Im Do Q", b"/XObject << /Im 5 0 R >>", {5:image, 6:function})


def tiling(stencil):
    ink = b"" if stencil else b"0 0 1 rg "
    tile = core.stream(ink + b"0 0 10 5 re 0 5 5 5 re f",
                       b"/Type /Pattern /PatternType 1 /PaintType %d /TilingType 1 "
                       b"/BBox [0 0 10 10] /XStep 15 /YStep 15 /Resources << >>" % (2 if stencil else 1))
    commands = [b"/P cs 1 0 0 /T scn", b"/P cs 0 1 0 /T scn"] if stencil else [b"/Pattern cs /T scn"]
    return sheet(swatches(commands), b"/Pattern << /T 5 0 R >> /ColorSpace << /P [/Pattern /DeviceRGB] >>",
                 {5:tile})


def mixed(subtractive, front, back):
    # Each row has four different blend modes, applied to the same pair of opaque paints.
    op, space = (b" k ", b"/DeviceCMYK") if subtractive else (b" rg ", b"/DeviceRGB")
    commands = cal.values(back) + op + blends.ALL
    states = b""
    for i, mode in enumerate(blends.MODES):
        name = b"/Mode%d" % i
        states += name + b" << /BM /" + mode.encode() + b" >> "
        commands += (b"q " + name + b" gs " + cal.values(front) + op
                     + b"%d %d 30 20 re f Q " % (30*(i%4), 20*(i//4)))
    return groups.grouped(commands, b"/I true /CS " + space, resources=b"/ExtGState << " + states + b" >>")


def overprint():
    function = b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [0 0 1 0] /C1 [0 1 0 0] >>"
    resources = (b"/Shading << /Ramp << /ShadingType 2 /ColorSpace /DeviceCMYK /Coords [0 0 120 0] "
                 b"/Function " + function + b" >> >> /ExtGState << /Half << /ca .5 >> "
                 b"/OP << /op true /OPM 1 >> /Screen << /BM /Screen >> >>")
    commands = b"/Ramp sh .5 0 .5 0 k "
    for i in range(8):
        commands += b"q " + (b"/Screen gs " if i & 1 else b"") + (b"/OP gs " if i & 2 else b"")
        commands += (b"/Half gs " if i & 4 else b"") + b"0 %d 120 10 re f Q " % (i*10)
    return groups.grouped(commands, blends.CMYK, resources=resources)


class TestColourPlates(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = fonts.FontTests.render
    plate = printing.TestPlateRendering.plate

    def colour(self, point, expected, tolerance=1):
        actual = self.pixels.getpixel(point)
        self.assertEqual(len(expected), len(actual))
        self.assertLessEqual(max(abs(x-y) for x, y in zip(expected, actual)), tolerance,
                             (point, expected, actual))

    def test_primary_lights_and_paper_inks(self):
        # L.1. Different operators must produce the same two rows of colour.
        expected = [mesh.RED, mesh.GREEN, mesh.BLUE, (0,255,255), (255,0,255), (255,255,0)]
        for op, colours in ((b" rg", [tuple(v//255 for v in sample) for sample in expected]),
                            (b" k", [tuple(1-v//255 for v in sample)+(0,) for sample in expected])):
            self.render(core.pdf(swatches([cal.values(c)+op for c in colours])))
            for i, want in enumerate(expected):
                self.colour((20*i+10, 45), want)

    def test_uncalibrated_and_profile_based_rgb(self):
        # L.2. A profile exchanges two primaries and gives the middle axis a nonlinear tone curve.
        data = sheet(swatches([b"1 .5 0 rg", b"/C cs 1 .5 0 scn"]),
                     b"/ColorSpace << /C [/ICCBased 5 0 R] >>", {5:core.stream(icc.swapped_rgb(), b"/N 3")})
        self.render(data)
        self.colour((30, 45), (255,128,0))
        self.colour((90, 45), (0,137,255))

    def test_lab_axes_and_display_gamut(self):
        # L.3/4. Both endpoints and each signed quadrant cross device gamut boundaries.
        for samples in ([(0,0,0),(100,0,0),(50,100,0),(50,-100,0),(50,0,100),(50,0,-100)],
                        [(50,-8,8),(50,-90,90),(63,4,-2),(63,87,-82),(42,6,9),(42,90,90)]):
            self.render(sheet(swatches([b"/L cs "+cal.values(s)+b" sc" for s in samples]),
                              b"/ColorSpace << /L [/Lab << /WhitePoint [.95047 1 1.08883] >>] >>"))
            for i, sample in enumerate(samples):
                self.colour((20*i+10, 45), lab(*sample))

    def test_all_rendering_intents(self):
        # L.5. D50 media white makes the two colourimetric routes coincide.
        profile = icc.profile(b"CMYK", b"Lab ", {
            b"A2B0":icc.legacy_lut(16, lambda *p: 0),
            b"A2B1":icc.legacy_lut(16, lambda *p: .5),
            b"A2B2":icc.legacy_lut(16, lambda *p: 1)}, 2)
        intents = (b"AbsoluteColorimetric", b"RelativeColorimetric", b"Perceptual", b"Saturation")
        self.render(icc.paint(profile, 4, swatches([b"/"+i+b" ri /C cs 0 0 0 0 scn" for i in intents])))
        for i, want in enumerate((119,119,0,255)):
            self.colour((30*i+15, 45), (want,)*3)

    def test_duotone_and_quadtone_images(self):
        # L.6/7. Measure the physical channel tints and the converted composite.
        colours = [(0,0,0,0),(24,49,50,85),(0,128,0,73),(212,23,111,17),(255,255,255,255),(43,91,35,147)]
        for indexes, code in (((1,3), b"{ 0 3 1 roll 0 exch }"), ((0,1,2,3), b"{ }")):
            data = devicen([printing.PROCESS[k] for k in indexes],
                           [tuple(c[k] for k in indexes) for c in colours], code)
            self.render(data)
            plates = [self.plate(data, name) for name in printing.PROCESS]
            for i, sample in enumerate(colours):
                x = (20*i+10, 45)
                inks = [c if k in indexes else 0 for k,c in enumerate(sample)]
                self.colour(x, [max(0,255-c-inks[3]) for c in inks[:3]])
                for ink, image in zip(inks, plates):
                    self.assertAlmostEqual(255-image.getpixel(x), ink, delta=1)

    def test_coloured_and_reused_uncoloured_tiles(self):
        # L.8/9. Test the holes in every repeat as well as both painted arms.
        for stencil in (True, False):
            self.render(tiling(stencil))
            for x in range(0, 120, 15):
                paint = (mesh.RED if x < 60 else mesh.GREEN) if stencil else mesh.BLUE
                for y in range(0, 90, 15):
                    for u, v in ((2,2),(7,2),(2,7),(7,7),(12,2),(2,12)):
                        expected = paint if min(u,v) < 5 and max(u,v) < 10 else mesh.WHITE
                        self.colour((x+u,89-y-v), expected)

    def test_axial_cone_sphere_and_radial_extensions(self):
        # L.10-14. Include a moving centre, a shrinking annulus and two valid roots.
        for coords in ((20,42,98,42), (10,18,3,95,60,21), (58,46,3,60,45,34),
                       (48,56,31,45,51,8), (24,72,5,84,21,24)):
            for extend in ((False,False),(True,True)):
                self.render(gradients.gradient(coords, domain=(.1,.85), extend=extend, modern=False))
                for i in range(1,120,7):
                    for j in range(2,90,7):
                        x,y = i+.5, 89.5-j
                        if len(coords) == 4:
                            p = (x-coords[0])/(coords[2]-coords[0])
                            t = cal.clamp(p) if extend[0] or 0 <= p <= 1 else None
                            samples = [t]
                        else:
                            # The 144 dpi shading lattice resolves four independent
                            # samples per 72 dpi output pixel, including outside paper.
                            samples = [gradients.parameter(coords,x+dx,y+dy,extend)
                                       for dx in (-.25,.25) for dy in (-.25,.25)]
                        want = round(255*sum(1 if t is None else .1+.75*t for t in samples)/len(samples))
                        self.colour((i,j), (want,)*3)

    def test_analytic_coons_surface_after_boundary_deformation(self):
        # L.15. Only the bottom edge bends. Invert y = (1-v)*bottom(u) + v,
        # then evaluate the bilinear interpolation of four corner colours.
        for curved in (False,True):
            self.render(mesh.patch(6, curved))
            for i in range(4,120,7):
                u = (i+.5)/120
                bottom = 3*u*(1-u)*((1-u)*55+u*75)/255 if curved else 0
                for j in range(3,90,6):
                    v = ((89.5-j)/90-bottom)/(1-bottom)
                    if abs(v) > .04:
                        rgb = ((1-u)*(1-v)+u*v,u,v)
                        self.colour((i,j), [round(c*255) for c in rgb] if v>0 else mesh.WHITE, 2)

    def test_object_alpha_group_alpha_isolation_and_knockout(self):
        # L.16. Alpha on two objects differs from the same alpha on their parent.
        separate = sheet(b"/H gs "+groups.FILL+groups.BLUE, groups.STATES)
        together = groups.grouped(groups.FILL+groups.BLUE,b"/I true",external=b"/ca .5")
        for data, want in ((separate,(128,64,191)),(together,(128,128,255))):
            self.render(data)
            self.colour((60,45), want)
            self.colour((25,45), (255,128,128))

        # L.17. The last multiply sees either the top fill, an empty group or the original backdrop.
        for isolated in (True,False):
            for knockout in (True,False):
                flags = (b"/I true" if isolated else b"/I false") + (b" /K true" if knockout else b" /K false")
                paint = b".8 .25 .5 rg 10 5 70 80 re f /M gs .2 .35 .6 rg 40 5 70 80 re f"
                self.render(groups.grouped(paint, flags, before=groups.BACKGROUND))
                backdrop = (1,1,1) if isolated else (.4,.8,.6)
                for x, below in ((60,backdrop if knockout else (.8,.25,.5)), (100,backdrop)):
                    self.colour((x,45), [round(255*b*s) for b,s in zip(below,(.2,.35,.6))])

    def test_rgb_and_cmyk_blending_in_both_paint_orders(self):
        # L.18/19. All sixteen modes, including nonseparable modes and the fourth component.
        for front,back in ((blends.B,blends.S),(blends.S,blends.B)):
            self.render(mixed(False, front[:3], back[:3]))
            rgb_back, rgb_front = ([round(255*c)/255 for c in sample] for sample in (back,front))
            planes = [self.plate(mixed(True, front, back), name) for name in printing.PROCESS]
            for i, mode in enumerate(blends.MODES):
                point = (15+30*(i%4),79-20*(i//4))
                self.colour(point,[round(255*c) for c in blends.function(mode,rgb_back,rgb_front)[:3]])
                expected = blends.function(mode,blends.lights(back),blends.lights(front))
                for image,c in zip(planes,expected):
                    self.assertAlmostEqual(image.getpixel(point), round(255*c), delta=1, msg=mode)

    def test_compatible_overprint_before_screen_and_alpha(self):
        # L.20 and ISO 32000-2 figure 75. Screen on complemented lights is
        # component multiplication in ink space. A retained plate therefore
        # has b*b at full opacity, even where the source ink was zero.
        data = overprint()
        for modern in (False, True):
            planes = [self.plate(data.replace(b"%PDF-1.7",b"%PDF-2.0") if modern else data,name)
                      for name in printing.PROCESS]
            for i in range(8):
                alpha = .5 if i & 4 else 1
                for x in range(4,120,9):
                    m = (x+.5)/120
                    for image,b,s in zip(planes,(0,m,1-m,0),(.5,0,.5,0)):
                        compat = b if i & 2 and not s else s
                        blended = b*compat if i & 1 else compat
                        expected = b*(1-alpha)+blended*alpha
                        self.assertAlmostEqual(255-image.getpixel((x,84-10*i)),
                                               round(255*expected), delta=1, msg=(modern,i,x,b,s))


if __name__ == "__main__":
    unittest.main()
