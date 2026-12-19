"""Profile connection space, destination transforms and local proofs."""
import json
import subprocess
import unittest
from PIL import Image

import test_pdf as core
import test_icc as icc
import test_icc_mpe as floating
import test_plates as printing
from test_graphics_iso import inverse_cmyk

GRAY = icc.profile(b"GRAY", b"XYZ ", {b"kTRC":icc.curve()})


def ink_destination(level, attr=b"B2D1"):
    return icc.profile(b"CMYK",b"XYZ ",{attr:floating.mpe(3,4,
        floating.matrix(3,4,0,0,0, 0,0,0, 0,0,0, 0,-1,0, level,level/2,0,1))})


class TestDestinations(unittest.TestCase):
    setUp = core.TestImport.setUp
    plate = printing.TestPlateRendering.plate
    render = core.TestImport.render

    def convert(self,source,target,values,intent="RelativeColorimetric",bpc=False,reject=None):
        paths = [self.out/name for name in ("source.icc","target.icc","samples.json")]
        for path,data in zip(paths,(source,target,json.dumps(values).encode())):
            path.write_bytes(data)
        proc = subprocess.run([*core.CHECK,"icc",*paths,intent,str(bpc)],capture_output=True,timeout=30)
        if reject:
            self.assertNotEqual(proc.returncode,0)
            self.assertIn(reject,proc.stderr.decode())
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        return json.loads(proc.stdout)["Samples"]

    def close(self,got,want,tolerance=.00005):
        self.assertEqual(len(got),len(want))
        for a,b in zip(got,want):
            self.assertAlmostEqual(a,b,delta=tolerance)

    def test_inverse_matrix_and_tone_curves(self):
        samples = [1,.5,.75, 0,.3,.2, .5,1,.25]
        profile = icc.swapped_rgb()
        self.close(self.convert(profile,profile,samples),samples)
        self.close(self.convert(GRAY,profile,[.25]),[.25,.5,.5],.0004)
        gamma = icc.profile(b"GRAY",b"XYZ ",{b"kTRC":icc.parametric(0,2.2)})
        self.close(self.convert(GRAY,gamma,[0,.02,.5,1]),[0,.02**(1/2.2),.5**(1/2.2),1])
        self.assertEqual(self.convert(GRAY,gamma,[-.5,1.3]),[0,1])

    def test_lut_and_mba_reverse_pipeline(self):
        for kind in ("mBA","mft1","mft2"):
            profile = icc.profile(b"CMYK",b"Lab ",{b"B2A0":inverse_cmyk(kind)})
            self.close(self.convert(GRAY,profile,[0,.6,1]), [0,0,0,.8]*3)

    def test_reverse_float_exact_intent_and_lut_fallback(self):
        tags = {b"B2A0":inverse_cmyk("mBA")}
        for i in range(1,4):
            tags[b"B2D%d"%i] = floating.mpe(3,4,floating.matrix(3,4, 0,1,0, 0,0,0, 0,0,0, 0,-1,0, 0,.2*i,0,1))
        profile = icc.profile(b"CMYK",b"XYZ ",tags)
        for i,intent in enumerate(("Perceptual","RelativeColorimetric","Saturation","AbsoluteColorimetric")):
            self.close(self.convert(GRAY,profile,[.25],intent), [.25,.2*i,0,.75] if i else [0,0,0,.8])
        # ICC floating Lab uses unnormalised L*, a*, b* values.
        lab = icc.profile(b"GRAY",b"Lab ",{b"B2D1":floating.mpe(3,1,floating.matrix(3,1,.01,0,0,0))})
        self.close(self.convert(GRAY,lab,[0, (66/116)**3,1]),[0,.5,1])

    def test_destination_absolute_white_and_black_compensation(self):
        target = icc.profile(b"GRAY",b"XYZ ",{b"kTRC":icc.curve(6554,65535),
                b"wtpt":b"XYZ "+bytes(4)+icc.fixed(.9642*.8,.8,.8249*.8)})
        self.close(self.convert(GRAY,target,[0,.5,1],bpc=True), [0,.5,1])
        self.close(self.convert(GRAY,target,[0,.5,1],bpc=False), [0,4/9,1])
        for bpc in (True,False):
            self.close(self.convert(GRAY,target,[.4,.8],"AbsoluteColorimetric",bpc),[4/9,1])

    def test_destination_transform_rejects_damaged_tables_and_wrong_channels(self):
        bad = icc.profile(b"GRAY",b"XYZ ",{b"kTRC":icc.curve(0,65535,0)})
        self.convert(GRAY,bad,[.5],reject="destination transform")
        self.convert(GRAY,icc.profile(b"CMYK",b"XYZ ",{}),[.5],reject="destination transform")
        self.convert(GRAY,GRAY,[.5],"MadeUp",reject="rendering intent")
        self.convert(icc.swapped_rgb(),GRAY,[.5],reject="full ICC samples")
        self.convert(GRAY,b"abc",[.5],reject="bounded ICC")
        device = self.out/"device.icc"
        device.write_bytes(icc.swapped_rgb())
        self.plate(printing.proof(b""),"Cyan","--profile",device,reject="match the physical device")

    def test_device_destination_preserves_pcs_and_native_inks(self):
        device = self.out/"press.icc"
        device.write_bytes(ink_destination(.75))
        data = icc.paint(GRAY,1,b"/C cs .25 scn 0 0 60 90 re f .12 .2 .32 .4 k 60 0 60 90 re f")
        result = self.inks(data,[20,90],options=("--profile",device))
        self.assertEqual(result,[(191,31),(96,51),(0,82),(191,102)])

    inks = printing.TestPlateRendering.inks

    def test_soft_proof_converts_to_device_and_back_to_display(self):
        target = self.out/"press.icc"
        profile = icc.profile(b"CMYK",b"Lab ",{b"A2B0":icc.legacy_lut(16,lambda c,m,y,k:1-k),
                                                b"B2A0":inverse_cmyk("mBA")})
        target.write_bytes(profile)
        data = printing.proof(b"1 0 0 rg 0 0 60 90 re f 1 1 0 0 k 60 0 60 90 re f")
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK,"render", self.source, self.out, "72","--proof",target],
                               capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,0,proc.stderr)
        with Image.open(self.out/"page-1.png") as plane:
            rgb = plane.convert("RGB")
            self.close(rgb.getpixel((20,30)),(48,48,48),1)
            self.assertEqual(rgb.getpixel((90,30)),(255,255,255))
        self.assertEqual(self.render(data),(0,0,255))
