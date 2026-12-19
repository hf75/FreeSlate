"""Independent probes for axial and radial colour functions (8.7.4.5)."""
from decimal import Decimal as D, localcontext
import unittest

import test_pdf as core
import test_more
from test_shading import shading, IDENTITY


def values(items):
    return " ".join(str(x) for x in items).encode()


def gradient(coords, fn=IDENTITY, domain=(0,1), extend=(True,True), content=b"/S sh", modern=True):
    return shading(b"<< /ShadingType %d /ColorSpace /DeviceGray /Coords [" % (len(coords)//2)
                   +values(coords)+b"] /Domain ["+values(domain)+b"] /Extend ["
                   + b" ".join(b"true" if x else b"false" for x in extend) +
                   b"] /Function 6 0 R >>",fn,content=content).replace(b"%PDF-1.7",b"%PDF-2.0" if modern else b"%PDF-1.7")


def parameter(coords, x, y, extend):
    # Decimal quadratic formula, independent of the binary64 implementation
    # and its product trick for near-tangent cones.
    with localcontext() as ctx:
        ctx.prec = 48
        cx,cy,r,u,v,s = map(lambda z:D(str(z)),coords)
        x,y = D(str(x))-cx,D(str(y))-cy
        a = (u-cx)**2+(v-cy)**2-(s-r)**2
        b = -2*((u-cx)*x+(v-cy)*y+(s-r)*r)
        c = x**2+y**2-r**2
        if not a:
            candidates = [-c/b] if b else ([D(1)] if c==0 else [])
        elif b*b < 4*a*c:
            candidates = []
        else:
            root = (b*b-4*a*c).sqrt()
            candidates = [(-b+root)/(2*a),(-b-root)/(2*a)]
        active = [t for t in candidates if (t>=0 or extend[0]) and (t<=1 or extend[1]) and r+t*(s-r)>=0]
        if active:
            return min(1,max(0,float(max(active))))


class TestGradientDomain(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    custom = test_more.TestMore.custom

    def test_coincident_axis_and_zero_radii_never_fill(self):
        for coords in ((20,30,20,30),(10,20,0,85,40,0),(50,40,0,50,40,0)):
            for extend in ((True,True),(False,True),(False,False)):
                self.render(gradient(coords,domain=(.3,.7),extend=extend))
                self.assertEqual(self.rgb.getextrema(),((255,255),)*3)
                self.assertNotIn("<linearGradient",self.html)

    def test_radial_circle_order_tangent_cones_and_descending_domain(self):
        cases = [
            (20,40,7,93,30,15), (90,30,15,20,40,7), (15,35,16,85,50,16),
            (40,40,10,75,40,45), (75,40,45,40,40,10),
            (60,50,38,60,50,12), (40,40,10,75.00000000001,40,45),
            (40,40,10,74.99999999999,40,45), (18.2,46.6,13.3,36.4,74.2,3.8)]
        errors = []
        for n,coords in enumerate(cases):
            for extend in ((True,True),(True,False),(False,True),(False,False)):
                domain = (.85,.1) if n%2 else (.1,.85)
                self.custom(gradient(coords,domain=domain,extend=extend,modern=n%2==0),dpi=144)
                gray = self.rgb.getchannel("R")
                for j in range(3,180,13):
                    for i in range(1,240,11):
                        t = parameter(coords,(i+.5)/2,90-(j+.5)/2,extend)
                        want = 255 if t is None else round(255*((1-t)*domain[0]+t*domain[1]))
                        got = gray.getpixel((i,j))
                        if abs(got-want)>1:
                            errors.append((coords,extend,i,j,t,want,got))
        self.assertFalse(errors,(len(errors),errors[:4]))

    def test_axial_narrow_stitch_and_clipped_extensions(self):
        # The entire black interval lies between consecutive 1/256 samples.
        constant = lambda c: b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [%d] /C1 [%d] >>" % (c,c)
        fn = (b"<< /FunctionType 3 /Domain [-2 3] /Functions [" + constant(1) + constant(0) + constant(1)
              + b"] /Bounds [.503 .516] /Encode [0 1 1 0 0 1] >>")
        for a,b in ((-2,3),(3,-2)):
            self.custom(gradient((0,0,120,0),fn,(a,b),modern=a<0),dpi=576)
            row = self.rgb.getchannel("G")
            black = [i for i in range(960) if .503 <= a + (b-a)*((i+.5)/960) < .516]
            self.assertGreaterEqual(len(black),2)
            self.assertEqual([x for x in range(960) if row.getpixel((x,30)) < 128],black)
            self.assertEqual(set(row.crop((0,30,960,31)).tobytes()),{0,255})

    def test_radial_narrow_calculator_band(self):
        # A discontinuity can be much narrower than a 1024-entry radius table.
        fn = core.stream(b"{ dup .5001 ge exch .50045 lt and { 0 } { 1 } ifelse }",
                         b"/FunctionType 4 /Domain [0 1] /Range [0 1]")
        coords = (-940,45.25,0,-940,45.25,2000)
        self.custom(gradient(coords,fn,extend=(False,True)),dpi=144)
        dark = [x for x in range(240) if self.rgb.getpixel((x,89))[0]<128]
        self.assertEqual(dark,[120,121])

    def test_axial_signed_function_domain_and_transformed_direction(self):
        fn = core.stream(b"{ 2 add 6 div }", b"/FunctionType 4 /Domain [-2 4] /Range [0 1]")
        for extend in ((True,False),(False,True),(False,False),(True,True)):
            data = gradient((0,0,30,40),fn,(4,-2),extend,content=b"q 0 1 -1 .25 70 10 cm /S sh Q")
            self.custom(data,dpi=144)
            for i in range(6,240,7):
                for j in range(3,180,9):
                    v = 70-(i+.5)*.5
                    u = 80-(j+.5)*.5-.25*v
                    t = (30*u+40*v)/2500
                    active = (extend[0] or t>=0) and (extend[1] or t<=1)
                    want = round(255*(1-min(1,max(0,t)))) if active else 255
                    self.assertAlmostEqual(self.rgb.getpixel((i,j))[0],want,delta=1)

    def test_function_surface_aliasing_and_domain_edges(self):
        # The threshold lies between the two subpixel columns of one pixel.
        fn = core.stream(b"{ pop .5015 gt { 1 } { 0 } ifelse }", b"/FunctionType 4 /Domain [-2 2 -1 1] /Range [0 1]")
        for flag,expected in ((b"false",255),(b"true",128)):
            data = shading(b"<< /ShadingType 1 /Matrix [120 0 0 -45 0 45] /Domain [0 1 -1 1] "
                           b"/ColorSpace /DeviceGray /Function 6 0 R /AntiAlias "+flag+b" >>",fn)
            self.custom(data,dpi=144)
            for y in (0,45,128,179):
                self.assertEqual([self.rgb.getpixel((x,y))[0] for x in (119,120,121)],[0,expected,255])

    def test_axial_supersampling_and_pattern_background(self):
        fn = core.stream(b"{ .5015 gt { 0 } { 1 } ifelse }", b"/FunctionType 4 /Domain [0 1] /Range [0 1]")
        self.custom(shading(b"<< /ShadingType 2 /ColorSpace /DeviceGray /Coords [0 0 120 0] "
                            b"/AntiAlias true /Function 6 0 R >>",fn),dpi=144)
        self.assertEqual(self.rgb.getpixel((120,45)),(128,)*3)
        page = core.PAGE[:-2] + b"/Resources << /Pattern << /P 5 0 R >> >> >>"
        data = core.pdf(b"/Pattern cs /P scn 0 0 120 90 re f", {
            3:page,5:b"<< /PatternType 2 /Shading 6 0 R >>",
            6:b"<< /ShadingType 2 /Coords [10 10 10 10] /BBox [10 10 110 80] /Background [.2] "
              b"/ColorSpace /DeviceGray /Extend [true true] /Function 7 0 R >>",7:IDENTITY})
        self.assertEqual(self.render(data),(51,)*3)
        self.assertEqual(self.rgb.getpixel((4,4)),(255,)*3)

    def test_exponential_smoothness_probes(self):
        for exponent in (.25,7,200,1024):
            fn = b"<< /FunctionType 2 /Domain [0 1] /N " + str(exponent).encode() + b" >>"
            self.custom(gradient((0,0,120,0),fn),dpi=432)
            row = self.rgb.getchannel("R").crop((0,400,720,401)).tobytes()
            expected = [round(255*((i+.5)/720)**exponent) for i in range(720)]
            peak = max(abs(a-b) for a,b in zip(row,expected))
            self.assertLessEqual(peak,2,(exponent,peak))


if __name__ == "__main__":
    unittest.main()
