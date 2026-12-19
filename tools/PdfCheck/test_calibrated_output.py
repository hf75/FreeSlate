"""Independent Bradford matrix construction for coloured and grey print targets."""
import math
import random
import subprocess
import unittest
from PIL import Image

import test_pdf as core
import test_plates as printing
from test_icc import profile,curve
from test_icc_mpe import mpe,matrix

D50 = (.9642,1,.8249)
D65 = (.95047,1,1.08883)
D75 = (.94972,1,1.22638)
WARM = (1.0985,1,.35585)
CONE = ((.8951,.2664,-.1614),(-.7502,1.7135,.0367),(.0389,-.0685,1.0296))
LINEAR = ((3.2404542,-1.5371385,-.4985314),(-.969266,1.8760108,.041556),(.0556434,-.2040259,1.0572252))
PRIMARIES = (.436041,.222485,.01392,.385113,.716905,.097067,.143046,.06061,.713913)
GAMMA = (1.7,2.1,2.5)
BLACK = (.02,.04,.03)
SAMPLES = 108


def clamp(x):
    return min(max(x,0),1)


def multiply(a,v):
    return tuple(sum(c*t for c,t in zip(row,v)) for row in a)


def adapt(color,white,target):
    # Solve M * target_xyz = diag(M*target/M*source) * M * source_xyz
    # directly, independent of the renderer's inverse matrix constants.
    out = [x*t/s for x,t,s in zip(multiply(CONE,color),multiply(CONE,target),multiply(CONE,white))]
    system = [list(row)+[value] for row,value in zip(CONE,out)]
    for i in range(3):
        row = [v/system[i][i] for v in system[i]]
        for j in range(3):
            if j != i:
                system[j] = [v-system[j][i]*k for v,k in zip(system[j],row)]
        system[i] = row
    return [row[-1] for row in system]


def values(k):
    return b" ".join(b"%.8f" % n for n in k)


def lab_inverse(x):
    if x**3 > 216/24389:
        return x**3
    return (116*x-16)*27/24389


def fixture(family, white):
    generator = random.Random(23173)
    params = b"/WhitePoint ["+values(white)+b"] /BlackPoint ["+values(BLACK)+b"] "
    if family == "CalGray":
        params += b"/Gamma 2.2"
    elif family == "CalRGB":
        params += b"/Matrix ["+values(PRIMARIES)+b"] /Gamma ["+values(GAMMA)+b"]"
    else:
        params += b"/Range [-80 75 -85 60]"
    extra = b"/ColorSpace << /C [/"+family.encode()+b" << "+params+b" >>] >>"
    states = b"/On << /UseBlackPtComp /ON >> /Off << /UseBlackPtComp /OFF >>"
    samples,commands = [],[b"/C cs"]
    for i in range(SAMPLES):
        operand = [round(generator.uniform(-.15,1.15),6) for _ in range(3)]
        if i < 4:
            operand = [[0,0,0],[1,1,1],[.5,.5,.5],[.05,.05,.05]][i]
        if family == "CalGray":
            operand = operand[:1]
            xyz = [w * clamp(operand[0])**2.2 for w in white]
        elif family == "CalRGB":
            light = [clamp(n)**g for n,g in zip(operand,GAMMA)]
            xyz = multiply([PRIMARIES[j::3] for j in range(3)],light)
        else:
            operand = [operand[0]*100,operand[1]*240-120,operand[2]*240-120]
            l,a,b = operand
            f = (min(max(l,0),100)+16)/116
            tx,tz = f + min(75,max(-80,a))/500, f - min(60,max(-85,b))/200
            xyz = [w*lab_inverse(t) for w,t in zip(white,(tx,f,tz))]
        active = i%2 == 0
        if active:
            xyz = [w*(c-k)/(w-k) for c,w,k in zip(xyz,white,BLACK)]
        x,y = 10*(i%12),10*(i//12)
        samples.append(((x+5,84-y),xyz))
        commands.append((b"/On" if active else b"/Off")+b" gs "+values(operand)+b" scn %d %d 10 10 re f" % (x,y))
    return printing.proof(b"\n".join(commands),states,extra),samples


class TestCalibratedOutput(unittest.TestCase):
    setUp = core.TestImport.setUp
    plate = printing.TestPlateRendering.plate

    def examine(self, name):
        # The three process outputs measure X, Y, Z. The fourth measures
        # inverted Y. This exposes premature clipping to display RGB.
        native = profile(b"CMYK",b"XYZ ",{b"B2D1":mpe(3,4,matrix(3,4,1,0,0, 0,1,0, 0,0,1, 0,-1,0, 0,0,0,1))})
        gray = profile(b"GRAY",b"XYZ ",{b"kTRC":curve(512)})
        press, mono = self.out/"xyz.icc", self.out/"mono.icc"
        press.write_bytes(native)
        mono.write_bytes(gray)
        for white in (D50,D65,D75,WARM):
            data,samples = fixture(name,white)
            self.source.write_bytes(data)
            proc = subprocess.run([*core.CHECK,"render", self.source, self.out, "72"], capture_output=True,timeout=30)
            self.assertEqual(proc.returncode,0,proc.stderr)
            with Image.open(self.out/"page-1.png") as original:
                preview = original.convert("RGB")
            planes = [self.plate(data,key,"--profile",press) for key in printing.PROCESS]
            single = self.plate(data,"Gray","--profile",mono)
            for pos,source in samples:
                xyz = adapt(source,white,D50)
                target = [round(255*clamp(n)) for n in (*xyz,1-xyz[1])]
                for plane,want in zip(planes,target):
                    self.assertAlmostEqual(255-plane.getpixel(pos),want,delta=1,msg=(white,pos,source))
                self.assertAlmostEqual(single.getpixel(pos),round(255*math.sqrt(clamp(xyz[1]))),
                                       delta=1,msg=(white,pos,source))
                linear = multiply(LINEAR,adapt(source,white,D65))
                rgb = [round(255*clamp(12.92*n if n <= .0031308 else 1.055*n**(1/2.4)-.055)) for n in linear]
                for actual,want in zip(preview.getpixel(pos),rgb):
                    self.assertAlmostEqual(actual,want,delta=1,msg=(white,pos,source))

    def test_calgray_display_and_profile_destinations(self):
        self.examine("CalGray")

    def test_calrgb_display_and_profile_destinations(self):
        self.examine("CalRGB")

    def test_lab_display_and_profile_destinations(self):
        self.examine("Lab")
