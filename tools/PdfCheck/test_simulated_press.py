"""Independent colour and separation checks for ISO 32000-1/-2 clause 10."""
import json
import subprocess
import unittest

from PIL import Image

import test_pdf as core
import test_plates as plates
import test_output_intents as outputs
import test_icc as icc


def flat(rgb):
    def linear(v):
        return v/12.92 if v <= .04045 else ((v+.055)/1.055)**2.4
    red,green,blue = (linear(v) for v in rgb)
    return (.436041*red+.385113*green+.143046*blue,
            .222485*red+.716905*green+.060610*blue,
            .013920*red+.097067*green+.713913*blue)


def on_paper(*layers):
    # Multiply white-normalised XYZ reflectances before display encoding.
    white = flat((1,1,1))
    value = list(white)
    for layer in layers:
        value = [a*b/c for a,b,c in zip(value,layer,white)]
    x,y,z = value
    def display(v):
        encoded = 12.92*v if v <= .0031308 else 1.055*v**(1/2.4)-.055
        return round(max(0,min(1,encoded))*255)
    return tuple(map(display,(3.13419*x-1.61721*y-.49069*z,
                              -.97875*x+1.91613*y+.03343*z,
                              .07196*x-.22899*y+1.40575*z)))


class TestSimulatedPress(unittest.TestCase):
    setUp = core.TestImport.setUp
    plate = plates.TestPlateRendering.plate
    inks = plates.TestPlateRendering.inks

    def simulate(self,pdf,*options,fail=None):
        self.source.write_bytes(pdf)
        path = self.out / "press.png"
        path.unlink(missing_ok=True)
        result = subprocess.run([*core.CHECK,"simulate",self.source,"1","72",path,*options],
                                capture_output=True,timeout=35)
        self.assertEqual(self.source.read_bytes(),pdf)
        if fail:
            self.assertNotEqual(result.returncode,0)
            self.assertFalse(path.exists())
            self.assertIn(fail,result.stderr.decode())
            return
        self.assertEqual(result.returncode,0,result.stderr)
        self.info = json.loads(result.stdout)
        with Image.open(path) as image:
            self.assertEqual(image.size,(self.info["Width"],self.info["Height"]))
            return image.convert("RGB")

    def color(self,image,x,expected,tolerance=1):
        for got,want in zip(image.getpixel((x,40)),expected):
            self.assertAlmostEqual(got,want,delta=tolerance,msg=(x,image.getpixel((x,40)),expected))

    def test_device_gray_conversions_avoid_clipping_before_weighting(self):
        drawing = (b"1 0 0 .4 k 0 0 20 90 re f 0 1 1 .35 k 20 0 20 90 re f "
                   b"0 .45 .35 .6 k 40 0 20 90 re f .1 .7 .8 rg 60 0 20 90 re f "
                   b".2 .2 .2 rg 80 0 20 90 re f .2 g 100 0 20 90 re f")
        for modern in (False,True):
            pdf = plates.proof(drawing,modern=modern)
            gray = self.plate(pdf,"Gray")
            for n,light in enumerate((.3,0,1-(.59*.45+.11*.35+.6),.03+.413+.088,.2,.2)):
                self.assertAlmostEqual(gray.getpixel((n*20+5,35)),255*light,delta=.51)
            self.assertEqual(self.inks(pdf,[90,110]),[(0,0),(0,0),(0,0),(204,204)])

    def test_device_gray_image_and_transparency_group_keep_black_contribution(self):
        image = core.stream(bytes((255,0,0,102)),b"/Subtype /Image /ColorSpace /DeviceCMYK "
            b"/Width 1 /Height 1 /BitsPerComponent 8")
        group = core.stream(b"1 0 0 .4 k 0 0 40 90 re f",b"/Subtype /Form /BBox [0 0 40 90] "
            b"/Resources << >> /Group << /S /Transparency /I true /CS /DeviceGray >>")
        drawing = b"q 40 0 0 90 40 0 cm /I Do Q /G Do 1 0 0 .4 k 80 0 40 90 re f"
        pdf = plates.proof(drawing,extra=b"/XObject << /I 5 0 R /G 6 0 R >>",objects={5:image,6:group})
        plane = self.plate(pdf,"Gray")
        for x in (20,60,100):
            self.assertAlmostEqual(plane.getpixel((x,35)),.3*255,delta=.51,msg=x)

    def test_process_multiply_overprint_and_knockout(self):
        drawing = (b"1 0 0 0 k 0 0 90 90 re f q /OP gs 0 0 1 0 k 30 0 30 90 re f Q "
                   b"0 0 1 0 k 60 0 30 90 re f")
        cyan,yellow = flat((0,1,1)),flat((1,1,0))
        for modern in (False,True):
            image = self.simulate(plates.proof(drawing,plates.BARS,modern=modern),"--scan")
            self.assertEqual(self.info["Colorants"],list(plates.PROCESS))
            self.assertIsNone(self.info["OutputIntentIndex"])
            self.assertFalse(self.info["Profiled"] or self.info["Limitations"])
            self.color(image,15,(0,255,255))
            self.color(image,45,on_paper(cyan,yellow))
            self.color(image,75,(255,255,0))
            self.color(image,110,(255,255,255))

    def test_available_spot_linear_tint_and_alternate(self):
        drawing = (b"/Spot cs 1 scn 0 0 30 90 re f .4 scn 30 0 30 90 re f "
                   b"1 0 0 0 k 60 0 30 90 re f /Over gs /Spot cs 1 scn 60 0 30 90 re f")
        data = plates.proof(drawing,plates.BARS,plates.SPOT)
        image = self.simulate(data,"--spot-color","RedInk","a04080")
        self.assertEqual(self.info["Colorants"],[*plates.PROCESS,"RedInk"])
        color = (160,64,128)
        solid = flat([v/255 for v in color])
        tint = [a*.4+b*.6 for a,b in zip(solid,flat([1,1,1]))]
        self.color(image,15,color)
        self.color(image,45,on_paper(tint))
        self.color(image,75,on_paper(flat([0,1,1]),solid))
        other = self.simulate(data)
        self.assertEqual(self.info["Colorants"],list(plates.PROCESS))
        self.color(other,15,on_paper(flat((1,0,1)),flat((1,1,0))))

    def test_select_process_profile_from_page_and_follow_overprint(self):
        drawing = (b"1 0 0 0 k 0 0 90 90 re f /OP gs 0 0 1 0 k 30 0 30 90 re f")
        objects = {5:outputs.material(.75),6:outputs.material(.5),7:outputs.material(0)}
        pdf = outputs.example(outputs.direct(7),outputs.direct(5)+b" "+outputs.direct(6),objects,
                              content=drawing,space=b"/ExtGState << "+plates.BARS+b" >>")
        for index,light,options in ((0,75,[]),(1,50,["--output-intent","1"])):
            image = self.simulate(pdf,*options)
            self.assertTrue(self.info["Profiled"])
            self.assertEqual(self.info["OutputIntentIndex"],index)
            y = ((light+16)/116)**3
            layer = [v*y for v in flat((1,1,1))]
            self.color(image,15,on_paper(layer),2)
            self.color(image,45,on_paper(layer,layer),2)
            self.color(image,110,(255,255,255))

    def test_process_table_without_local_bytes_never_opens_external_source(self):
        entry = outputs.entry(b"/DestOutputProfileRef << /ProfileCS (CMYK) /ColorantTable "
                              b"[/Cyan /Magenta /Yellow /Black] /URLs [<< /FS /URL "
                              b"/F (https://example.invalid/press.icc) >>] >>")
        image = self.simulate(outputs.example(entry,content=b"1 0 0 0 k"+outputs.BOX))
        self.assertFalse(self.info["Profiled"])
        self.assertEqual(self.info["OutputIntentIndex"],0)
        self.assertEqual(len(self.info["Limitations"]),1)
        self.color(image,40,(0,255,255))

    def test_bilevel_before_multiply_and_profile_override(self):
        pdf = plates.proof(b".25 0 0 0 k 0 0 60 90 re f .75 0 0 0 k 60 0 60 90 re f")
        image = self.simulate(pdf,"--dots")
        self.assertTrue(self.info["Bilevel"])
        self.color(image,20,(255,255,255))
        self.color(image,85,(0,255,255))
        path = self.out / "press.icc"
        path.write_bytes(icc.profile(b"CMYK",b"Lab ",{b"A2B0":icc.legacy_lut(16,lambda *ink:.5)}))
        other = self.simulate(pdf,"--profile",path)
        self.assertTrue(self.info["Profiled"])
        self.color(other,20,(119,119,119),2)
        self.color(other,85,(119,119,119),2)

    def test_reject_ambiguous_press_choices_and_process_spot_alias(self):
        pdf = plates.proof(b"0 g 1 1 30 30 re f")
        self.simulate(pdf,"--spot-color","Black","abcdef",fail="spot names")
        self.simulate(pdf,"--spot-color","Sky","abcdef","--spot-color","Sky","123456",fail="unique")
        self.simulate(pdf,"--spot-color","Sky","123",fail="hexadecimal")
        path = self.out / "display.icc"
        path.write_bytes(icc.swapped_rgb())
        self.simulate(pdf,"--profile",path,fail="CMYK")
        self.simulate(pdf,"--profile",path,"--output-intent","0",fail="only one")

    def test_device_gray_needs_only_black_on_a_profiled_cmyk_device(self):
        # The profile deliberately supplies no PCS-to-device table. No such
        # transform is needed to place a DeviceGray value on the black plate.
        raw = icc.profile(b"CMYK",b"Lab ",{b"A2B0":icc.legacy_lut(16,lambda c,m,y,k:1-k)})
        path = self.out / "gray-to-press.icc"
        path.write_bytes(raw)
        for modern in (False,True):
            pdf = plates.proof(b".2 g 0 0 60 90 re f .8 g 60 0 60 90 re f",modern=modern)
            options = ("--profile",path)
            self.assertEqual(self.inks(pdf,[20,90],options=options),[(0,0)]*3+[(204,51)])
            image = self.simulate(pdf,*options)
            self.color(image,20,(48,48,48),2)
            self.color(image,90,(198,198,198),2)
            subprocess.run([*core.CHECK,"render",self.source,self.out,"72","--proof",path],
                           check=True,capture_output=True,timeout=35)
            with Image.open(self.out/"page-1.png") as screen:
                self.color(screen.convert("RGB"),20,(48,48,48),2)
                self.color(screen.convert("RGB"),90,(198,198,198),2)
