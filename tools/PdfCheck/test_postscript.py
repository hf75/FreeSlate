"""Opaque calibrated print jobs for ISO 32000-1 Annex K."""
import base64
import json
import os
import re
import subprocess
import unittest
import zlib

import pymupdf as mu
from PIL import Image,ImageCms

import test_pdf as core
import test_document as doc
from test_prepress import sheet, SPOTS
from test_validation import base


def blended(modern=False):
    return base(b"0 0 1 rg 0 0 120 90 re f /G gs 1 0 0 rg 0 30 80 60 re f",
                {3:doc.page(b"/Group << /S /Transparency /CS /DeviceRGB >> "
                            b"/Resources << /ExtGState << /G << /ca 0.5 >> >> >>")},modern)


def marks():
    return base(b"",{3:doc.page(b"""/Annots [
        << /Subtype /Stamp /Rect [0 0 40 90] /F 0 /AP << /N 5 0 R >> >>
        << /Subtype /Stamp /Rect [40 0 80 90] /F 36 /AP << /N 5 0 R >> >>
        << /Subtype /Stamp /Rect [80 0 120 90] /F 6 /AP << /N 5 0 R >> >>]"""),
        5:core.stream(core.RED,b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources << >>")})


def pages():
    return core.pdf(extra={
        2:b"<< /Type /Pages /Count 2 /MediaBox [0 0 120 90] /Kids [3 0 R 5 0 R] >>",
        3:doc.page(b"/Resources << >> /CropBox [10 10 110 75]"),
        5:b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 62.75 80.125] /Rotate 90 /Resources << >> /Contents 6 0 R >>",
        6:core.stream(b"0 1 0 rg 0 0 62.75 80.125 re f")})


def unpack(ps):
    result = []
    for m in re.finditer(rb"/ImageType 1 /Width (\d+) /Height (\d+) .*? >> image\n(.*?)~>\n",ps,re.S):
        w,h = map(int,m.group(1,2))
        data = zlib.decompress(base64.a85decode(m[3]))
        if len(data)!=w*h*3:
            raise ValueError("RGB stream length mismatch")
        if any(not x.startswith(b" ") or len(x)>76 for x in m[3].splitlines()):
            raise ValueError("Unsafe DSC data line")
        result.append(Image.frombytes("RGB",(w,h),data))
    return result


class TestPostScript(unittest.TestCase):
    setUp = core.TestImport.setUp

    def write(self,data,error=None,password="",**settings):
        self.source.write_bytes(data)
        options = self.out/"print.json"
        options.write_text(json.dumps({"Dpi":72,**settings}),encoding="utf-8")
        target = self.out/("print-%d.ps"%len(list(self.out.iterdir())))
        result = subprocess.run([*core.CHECK,"postscript",self.source,target,options],capture_output=True,timeout=60,
                                env={**os.environ,"FREESLATE_PDF_PASSWORD":password})
        self.assertEqual(self.source.read_bytes(),data)
        if error is not None:
            self.assertEqual(result.returncode,1,result.stderr)
            self.assertFalse(target.exists())
            self.assertIn(error,result.stderr)
            return
        self.assertEqual(result.returncode,0,result.stderr)
        self.report = json.loads(result.stdout)
        self.ps = target.read_bytes()
        self.assertTrue(self.ps.startswith(b"%!PS-Adobe-3.0\n"))
        self.assertTrue(self.ps.endswith(b"%%EOF\n"))
        self.assertTrue(all(x==10 or 32<=x<=126 for x in self.ps))
        self.assertIn(b"[/CIEBasedABC",self.ps)
        self.assertNotIn(b"/DeviceRGB",self.ps)
        self.assertEqual(self.ps.count(b"\nshowpage\n"),len(self.report))
        images = unpack(self.ps)
        self.assertEqual([x.size for x in images],[(r["Columns"],r["Rows"]) for r in self.report])
        return images

    def test_flatten_onto_white_and_preserve_opaque_colours(self):
        for modern in False,True:
            data = blended(modern)
            [image] = self.write(data)
            self.assertNotIn(b"/Transparency",self.ps)
            self.assertNotIn(b"/SMask",self.ps)
            self.assertEqual(image.getpixel((90,15)),(0,0,255))
            self.assertEqual(image.getpixel((20,75)),(0,0,255))
            with mu.open(stream=data,filetype="pdf") as out:
                reference = out[0].get_pixmap().pixel(35,15)
            self.assertLessEqual(max(abs(x-y) for x,y in zip(image.getpixel((35,15)),reference)),2)
            white = base(b"/G gs 0 0 0 rg 0 0 80 90 re f",
                         {3:doc.page(b"/Resources << /ExtGState << /G << /ca .25 >> >> >>")},modern)
            [image] = self.write(white)
            self.assertIn(image.getpixel((35,50)),[(191,)*3,(192,)*3])
            self.assertEqual(image.getpixel((95,50)),(255,)*3)

    def test_print_annotation_visibility_and_no_source_programs(self):
        [image] = self.write(marks())
        self.assertEqual([image.getpixel((x,40)) for x in (10,60,110)],[(255,)*3,(255,0,0),(255,)*3])
        data = base(b"% not-an-output-command\n0 1 0 rg 0 0 120 90 re f",{
            1:doc.catalog(b"/OpenAction << /S /JavaScript /JS (UNTRUSTED_ACTION) >>"),
            5:core.stream(b"UNTRUSTED_PROGRAM",b"/Type /XObject /Subtype /PS")})
        [image] = self.write(data)
        self.assertEqual(image.getpixel((30,20)),(0,255,0))
        self.assertNotIn(b"UNTRUSTED",self.ps)
        self.assertNotIn(b"not-an-output-command",self.ps)

    def test_device_calibration_and_opaque_spot_decisions(self):
        data = sheet(b"/Rose cs 1 scn 0 0 120 90 re f",SPOTS)
        [alternate] = self.write(data)
        self.assertEqual(alternate.getpixel((55,25)),(255,0,255))
        self.assertFalse(self.report[0]["PressProof"])
        [process] = self.write(data,SpotColors={})
        self.assertTrue(self.report[0]["PressProof"])
        [proof] = self.write(data,SpotColors={"Rose":0x00FF00})
        self.assertEqual(proof.getpixel((55,25)),(0,255,0))
        self.assertNotEqual(proof.getpixel((55,25)),process.getpixel((55,25)))
        matrix = list(map(float,re.search(rb"/MatrixABC \[([^]]+)]",self.ps)[1].split()))
        white = [float(x) for x in re.search(rb"/WhitePoint \[([^]]+)]",self.ps)[1].split()]
        self.assertEqual(len(matrix),9)
        reference = ImageCms.createProfile("sRGB")
        for i,k in enumerate(reference.media_white_point[0]):
            self.assertAlmostEqual(white[i],k,places=8)
            self.assertAlmostEqual(sum(matrix[i::3]),k,places=8)
        for i,channel in enumerate([reference.red_colorant,reference.green_colorant,reference.blue_colorant]):
            for x,y in zip(matrix[3*i:3*i+3],channel[0]):
                self.assertAlmostEqual(x,y,places=6)

    def test_page_sequence_crop_rotation_and_fractional_sizes(self):
        images = self.write(pages(),Pages=[2,1,2],Dpi=144)
        self.assertEqual([p["Page"] for p in self.report],[2,1,2])
        self.assertEqual([x.size for x in images],[(161,126),(200,130),(161,126)])
        self.assertEqual([x.getpixel((30,20)) for x in images],[(0,255,0),(255,0,0),(0,255,0)])
        self.assertIn(b"/PageSize [80.125 62.75]",self.ps)
        self.assertIn(b"%%BoundingBox: 0 0 100 65",self.ps)
        self.assertIn(b"%%Pages: 3",self.ps)
        [full] = self.write(pages(),Box="MediaBox",Pages=[1])
        self.assertEqual(full.size,(120,90))

    def test_authorization_cancellation_and_page_limits(self):
        from test_access_rights import encrypted
        for perm in (mu.PDF_PERM_PRINT | mu.PDF_PERM_COPY,mu.PDF_PERM_PRINT | mu.PDF_PERM_PRINT_HQ):
            data = encrypted(mu.PDF_ENCRYPT_AES_128,perm)
            self.write(data,error=b"permission",password="reader")
            [image] = self.write(data,password="owner")
            self.assertEqual(image.getpixel((2,2)),(255,0,0))
        self.write(pages(),error=b"page",Pages=[1,3])
        self.write(pages(),error=b"page",Pages=[])
        self.write(pages(),error=b"resolution",Dpi=0)
        self.write(pages(),error=b"limit",Dpi=9600)
        self.write(pages(),error=b"canceled",Cancel=True)
