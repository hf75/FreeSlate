"""Positive-paper proofs of actual process and named ink channels."""
import json
import os
import subprocess
import unittest

from PIL import Image
import pymupdf as mu

import test_pdf as core
import test_validation as checks
import test_document as doc
from test_access_rights import encrypted

PROCESS = ("Cyan", "Magenta", "Yellow", "Black")
INVERT = b"<< /FunctionType 2 /Domain [0 1] /C0 [1] /C1 [0] /N 1 >>"
SQUARE = b"<< /FunctionType 2 /Domain [0 1] /N 2 >>"
ZERO = b"<< /FunctionType 2 /Domain [0 1] /C0 [0] /C1 [0] /N 1 >>"
DOT = b"<< /FunctionType 2 /Domain [0 1] /C0 [1 1 1] /C1 [1 0 0] /N 1 >>"
BARS = b"/OP << /OP true /OPM 1 >> /KO << /OP false >> /Over << /op true >>"
SPOT = b"/ColorSpace << /Spot [/Separation /RedInk /DeviceRGB " + DOT + b"] >>"


def proof(content, states=b"", extra=b"", objects=None, modern=True):
    page = doc.page(b"/Resources << /ExtGState << " + states + b" >> " + extra + b" >>")
    return checks.base(content, {3: page, **(objects or {})}, v20=modern)


def screen(raw, width, extra=b""):
    return core.stream(raw, b"/HalftoneType 6 /Width %d /Height %d " % (width, len(raw)//width) + extra)


class TestPlateRendering(unittest.TestCase):
    setUp = core.TestImport.setUp

    def plate(self, data, name, *options, dpi=72, reject=None, password=""):
        self.source.write_bytes(data)
        target = self.out / "plane.png"
        target.unlink(missing_ok=True)
        args = [*core.CHECK, "plate", self.source, "1", name, str(dpi), target, *options]
        proc = subprocess.run(args, capture_output=True, timeout=30, env=dict(os.environ, FREESLATE_PDF_PASSWORD=password))
        if reject:
            self.assertNotEqual(proc.returncode, 0)
            self.assertIn(reject, proc.stderr.decode())
            self.assertFalse(target.exists())
            return
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.info = json.loads(proc.stdout)
        self.assertFalse(self.info["Limitations"])
        self.assertEqual(self.info["Colorant"], name)
        self.assertEqual(self.info["Dpi"], dpi)
        self.assertEqual(self.source.read_bytes(), data)
        with Image.open(target) as plane:
            self.assertEqual(plane.size, (self.info["Width"], self.info["Height"]))
            return plane.convert("L")

    def inks(self, data, x, y=50, names=PROCESS, options=()):
        return [tuple(255-image.getpixel((pos,y)) for pos in x)
                for image in (self.plate(data, name, *options) for name in names)]

    def test_native_ink_plate_distinguishes_black_and_process_neutral(self):
        data = proof(b"0 0 0 1 k 0 0 40 90 re f 1 1 1 0 k 40 0 40 90 re f "
                     b".25 .75 .4 .8 k 80 0 40 90 re f")
        self.assertEqual(self.inks(data, [20, 60, 100]), [(0, 255, 64), (0, 255, 191), (0, 255, 102), (255, 0, 204)])

    def test_per_plate_overprint_mode_and_nonprocess_inks(self):
        data = proof(b".5 .25 .75 .125 k 0 0 120 90 re f /OP gs .8 0 0 0 k 0 0 30 90 re f "
                     b"q /Spot cs .6 scn 10 0 60 90 re f Q /Over gs 0 0 0 .4 k 75 0 15 90 re f "
                     b"/KO gs /Spot cs .4 scn 90 0 30 90 re f", BARS, SPOT)
        actual = self.inks(data, [5, 20, 45, 80, 110], names=(*PROCESS, "RedInk"))
        self.assertEqual(self.info["SpotNames"], ["RedInk"])
        self.assertEqual(actual, [(204,204,127,127,0), (64,64,64,64,0), (191,191,191,191,0),
                                  (32,32,32,102,0), (0,153,153,0,102)])

    def test_plate_transfer_override_and_gray_conversion(self):
        states = (b"/G << /TR2 [" + INVERT + b" " + INVERT + b" " + INVERT + b" " + SQUARE + b"] >> "
                  b"/H << /HT << /HalftoneType 5 /Cyan 5 0 R /Default 6 0 R >> >>")
        data = proof(b"/G gs .25 .25 .25 .25 k 0 0 40 90 re f q /H gs 40 0 40 90 re f Q "
                     b".25 g 80 0 40 90 re f", states,
                     objects={5: screen(b"\x88", 1, b"/TransferFunction /Identity"), 6: screen(b"\x77", 1)})
        self.assertEqual(self.inks(data, [20,60,100]), [(191,64,0), (191,191,0), (191,191,0), (112,112,239)])
        self.assertEqual(self.info["Screens"], 1)
        self.assertEqual(self.info["TransferFunctions"], 1)
        gray = self.plate(data, "Gray")
        self.assertEqual(gray.getpixel((102,56)), 16)

    def test_plate_screen_origin_is_fixed_after_ctm_changes(self):
        states = b"/H << /HT 5 0 R /HTO [3 86] >> /Other << /HT 6 0 R >>"
        raw = bytes([255,1,1,1,1,255])
        data = proof(b".4 g /H gs 0 0 40 90 re f q 1 0 0 1 40 0 cm 0 0 40 90 re f Q "
                     b"q /Other gs 80 0 20 90 re f Q 100 0 20 90 re f", states,
                     objects={5:screen(raw,3), 6:screen(bytes([1,255]),2)})
        for dpi in (72, 144):
            scale = dpi//72
            plane = self.plate(data,"Black","--dots",dpi=dpi)
            self.assertEqual(self.info["Screens"], 2)
            for x in range(120*scale):
                for y in range(15*scale):
                    row, col = (y-4*scale)%2, (x-3*scale)%3
                    threshold = (1,255)[(x-3*scale)%2] if 80*scale <= x < 100*scale else raw[3*row+col]
                    self.assertEqual(plane.getpixel((x,y)), 0 if threshold > 102 else 255, (x,y))

    def test_plate_default_for_transparency_and_per_component_ownership(self):
        states = (b"/G << /TR " + INVERT + b" >> /T << /ca .5 >> /I << /TR2 /Default /OP true /OPM 1 >> "
                  b"/B << /BM /Multiply >>")
        data = proof(b"/G gs .25 0 0 0 k 0 0 120 90 re f q /T gs .75 0 0 0 k 30 0 30 90 re f Q "
                     b"q /B gs .5 0 0 0 k 60 0 30 90 re f Q /I gs 0 .75 0 0 k 90 0 30 90 re f", states)
        cyan, magenta = self.inks(data,[15,45,75,105],names=("Cyan","Magenta"))
        for got,want in zip(cyan,(191,128,160,191)):
            self.assertAlmostEqual(got,want,delta=1)
        self.assertEqual(magenta, (255,0,0,191))

    def test_plate_black_generation_ucr_and_default(self):
        states = b"/Off << /BG " + ZERO + b" /UCR " + ZERO + b" >> /Back << /BG2 /Default /UCR2 /Default >>"
        data = proof(b".8 .4 .2 rg 0 0 40 90 re f /Off gs 40 0 40 90 re f /Back gs 80 0 40 90 re f", states)
        result = self.inks(data,[10,60,100])
        self.assertEqual(result, [(0,51,0),(102,153,102),(153,204,153),(51,0,51)])

    def test_plate_image_channel_independence_and_opm_exemption(self):
        image = core.stream(b"\x00\x80\x00\x00\x40\x00\xff\x00",
                            b"/Type /XObject /Subtype /Image /ColorSpace /DeviceCMYK /Width 2 /Height 1 /BitsPerComponent 8")
        data = proof(b"1 0 0 1 k 0 0 120 90 re f /OP gs 120 0 0 90 0 0 cm /I Do",
                     BARS,b"/XObject << /I 5 0 R >>",{5:image})
        self.assertEqual(self.inks(data,[30,90]),[(0,64),(128,0),(0,255),(0,0)])

    def test_plate_calibration_threshold_and_bounds(self):
        data = proof(b".25 g 0 0 120 90 re f")
        curve = bytes(255-i for i in range(256)).hex()
        self.assertEqual(self.plate(data,"Black","--calibration",curve).getpixel((30,30)),191)
        self.assertEqual(self.plate(data,"Black","--threshold","10000").getpixel((30,30)),255)
        self.plate(data,"Black","--calibration","ffff",reject="256 calibration")
        self.plate(data,"Black",dpi=0,reject="Dpi")
        self.plate(data,"None",reject="physical colorant")

    def test_device_n_spot_coverage_gain_and_laydown(self):
        def duo(order):
            red = b"[/Separation /RedInk /DeviceRGB " + DOT + b"]"
            blue = b"[/Separation /BlueInk /DeviceRGB " + DOT.replace(b"1 0 0", b"0 0 1") + b"]"
            space = (b"/ColorSpace << /D [/DeviceN [/RedInk /BlueInk] /DeviceRGB 5 0 R "
                     b"<< /Subtype /DeviceN /Colorants << /RedInk " + red + b" /BlueInk " + blue + b" >> "
                     b"/MixingHints << /Solidities << /Default 0 /BlueInk 1 >> /DotGain << /RedInk " +
                     SQUARE + b" >> /PrintingOrder [" + order + b"] >> >>] >>")
            alternate = core.stream(b"{ pop pop 0 1 0 }", b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1]")
            return proof(b"/D cs .5 1 scn 0 0 50 90 re f .5 0 scn 50 0 70 90 re f", extra=space,objects={5:alternate})
        first = duo(b"/RedInk /BlueInk")
        second = duo(b"/BlueInk /RedInk")
        for data in (first,second):
            self.assertEqual(self.inks(data,[20,80], names=("RedInk","BlueInk")),[(127,127),(255,0)])
            self.assertEqual(self.inks(data,[20,80],names=("RedInk",),options=("--gain",)),[(64,64)])
        self.assertEqual(self.preview(first,20), (0,255,0))
        self.assertEqual(self.preview(first,20,True), (0,0,255))
        self.assertEqual(self.preview(second,20,True), (0,0,191))
        self.assertEqual(self.preview(first,80,True), (255,191,191))

    def preview(self,data,x,mix=False):
        self.source.write_bytes(data)
        args = [*core.CHECK,"render", self.source, self.out, "72"]
        if mix:
            args.append("--mix-inks")
        result = subprocess.run(args,capture_output=True,timeout=30)
        self.assertEqual(result.returncode,0,result.stderr)
        with Image.open(self.out / "page-1.png") as picture:
            return picture.convert("RGB").getpixel((x,40))

    def test_display_transfer_screen_precedence_and_opaque_regions(self):
        data = proof(b"/Base gs .25 .5 .75 rg 0 0 40 90 re f /Red gs 40 0 40 90 re f "
                     b"/Half gs 80 0 40 90 re f",
                     b"/Base << /TR " + INVERT + b" >> /Red << /HT << /HalftoneType 5 /Red 5 0 R /Default 6 0 R >> >> "
                     b"/Half << /ca .5 >>",
                     objects={5:screen(b"\x80",1,b"/TransferFunction /Identity"),6:screen(b"\x70",1)})
        for x,want in [(10,(191,127,64)), (60,(64,127,64)), (100,(160,191,223))]:
            for got,v in zip(self.preview(data,x),want):
                self.assertAlmostEqual(got,v,delta=1)
        form = core.stream(b".25 .5 .75 rg 0 0 120 90 re f",
                           b"/Subtype /Form /BBox [0 0 120 90] /Group << /S /Transparency /I true /CS /DeviceRGB >>")
        group = proof(b"/T gs /Form Do", b"/T << /TR " + INVERT + b" /ca .5 >>",
                      b"/XObject << /Form 5 0 R >>",{5:form})
        for v,want in zip(self.preview(group,25),(160,191,223)):
            self.assertAlmostEqual(v,want,delta=1)

    def test_plate_cancellation_of_inherited_screen_and_transparent_topmost(self):
        p = proof(b"/Base gs .25 0 0 0 k 0 0 120 90 re f q /T gs .5 0 0 0 k 40 0 40 90 re f Q "
                  b"/Default gs .5 0 0 0 k 80 0 40 90 re f",
                  b"/Base << /HT 5 0 R >> /T << /ca 0 >> /Default << /HT /Default >>",
                  objects={5:screen(b"\x7f",1,b"/TransferFunction "+INVERT)})
        self.assertEqual(self.inks(p,[10,60,100],names=("Cyan",)),[(191,64,127)])

    def test_plate_access_requires_copy_and_high_quality_print(self):
        data = proof(b"1 0 0 0 k 0 0 120 90 re f")
        for value in (0,mu.PDF_PERM_PRINT | mu.PDF_PERM_COPY,mu.PDF_PERM_PRINT | mu.PDF_PERM_PRINT_HQ):
            protected = encrypted(mu.PDF_ENCRYPT_AES_256, value, data)
            self.plate(protected,"Cyan",reject="Plate export requires",password="reader")
            result = self.plate(protected,"Cyan",password="owner")
            self.assertEqual(result.getpixel((40,10)),0)

    def test_partial_ink_set_uses_individual_missing_separations(self):
        # The composite alternate is solid yellow. The two Separation
        # transforms describe individual magenta and black ink substitutes.
        spot = (b"/ColorSpace << /D [/DeviceN [/A /Varnish /Silver] /DeviceCMYK 5 0 R "
                b"<< /Subtype /NChannel /Process << /Components [/A /B /C /D] /ColorSpace /DeviceCMYK >> "
                b"/Colorants << /Varnish [/Separation /Varnish /DeviceCMYK "
                b"<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0 0] /C1 [0 1 0 0] /N 2 >>] "
                b"/Silver [/Separation /Silver /DeviceCMYK "
                b"<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0 0] /C1 [0 0 0 1] /N 1 >>] >> >>] >>")
        fn = core.stream(b"{ pop pop pop 0 0 1 0 }", b"/FunctionType 4 /Domain [0 1 0 1 0 1] /Range [0 1 0 1 0 1 0 1]")
        data = proof(b"/D cs .8 .5 .4 scn 0 0 120 90 re f", extra=spot, objects={5:fn})
        for available,want in [("Varnish,Silver",(204,0,0,0,127,102)),
                               ("Silver",(204,64,0,0,0,102)), ("",(204,64,0,102,0,0))]:
            result = self.inks(data,[60],names=(*PROCESS,"Varnish","Silver"),options=("--spots",available))
            self.assertEqual(tuple(i[0] for i in result),want)
            self.assertEqual(self.info["SpotNames"], sorted(available.split(",")) if available else [])
        self.assertEqual(self.preview(data,10),(31,115,153))

    def test_additive_process_and_spot_remain_independent(self):
        d = (b"/ColorSpace << /D [/DeviceN [/R /G /B /RedInk] /DeviceGray 5 0 R "
             b"<< /Subtype /NChannel /Process << /Components [/R /G /B] /ColorSpace /DeviceRGB >> "
             b"/Colorants << /RedInk [/Separation /RedInk /DeviceRGB " + DOT + b"] >> >>] >>")
        fn = core.stream(b"{ pop pop pop pop 0 }", b"/FunctionType 4 /Domain [0 1 0 1 0 1 0 1] /Range [0 1]")
        data = proof(b"/D cs .8 .4 .2 .6 scn 0 0 120 90 re f",extra=d,objects={5:fn})
        self.assertEqual(self.inks(data,[10],names=(*PROCESS,"RedInk")),[(0,),(102,),(153,),(51,),(153,)])
        self.assertEqual(self.preview(data,10),(204,41,20))
        self.assertEqual(self.info["SpotNames"],["RedInk"])

    def test_ordinary_devicen_and_separation_fall_back_as_units(self):
        space = (b"/ColorSpace << /D [/DeviceN [/Cyan /Gold] /DeviceCMYK 5 0 R] "
                 b"/S [/Separation /Gold /DeviceRGB " + DOT + b"] >>")
        fn = core.stream(b"{ pop pop 0 0 .6 0 }", b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1 0 1]")
        p = proof(b"/D cs .8 .4 scn 0 0 60 90 re f /S cs .4 scn 60 0 60 90 re f",extra=space,objects={5:fn})
        self.assertEqual(self.inks(p,[10,90],names=(*PROCESS,"Gold")),[(204,0),(0,0),(0,0),(0,0),(102,102)])
        self.assertEqual(self.inks(p,[10,90],names=(*PROCESS,"Gold"),options=("--spots","")),
                         [(0,0),(0,102),(153,102),(0,0),(0,0)])
