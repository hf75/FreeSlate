"""7.4.8 and 8.9. New raster pages read through the public and independent PDF readers."""
import base64
import io
import json
from pathlib import Path
import random
import struct
import subprocess
import unittest

from PIL import Image
import pymupdf as mu
from pypdf import PdfReader

import test_pdf as core
import test_validation as checks
import test_fax_writing as fax
from test_stream_writing import stage


def page(data,w,h,space="DeviceGray",depth=8,**entries):
    return dict(columns=w,rows=h,colorSpace=space,bitsPerComponent=depth,dpi=72,
                samples=base64.b64encode(data).decode(),**entries)


def scan(width,height,n):
    return bytes((x*13+y*23+c*83+x*y*3)%256 for y in range(height)
                 for x in range(width) for c in range(n))


class TestRasterWriting(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def write(self,modern,pages,fail=False):
        target = self.out/("2.pdf" if modern else "1.pdf")
        while target.exists(): target = target.with_suffix(".copy"+target.suffix)
        proc = subprocess.run([*core.CHECK,"raster-pages",target,*(["--pdf20"] if modern else [])],
                              input=json.dumps(pages).encode(),capture_output=True,timeout=60)
        if fail:
            self.assertNotEqual(proc.returncode,0)
            self.assertFalse(target.exists())
            return
        self.assertEqual(proc.returncode,0,proc.stderr.decode(errors="replace")[:600])
        data = target.read_bytes()
        self.assertTrue(data.startswith(b"%PDF-2.0" if modern else b"%PDF-1.7"))
        if any(p["colorSpace"] in ("CyanMagenta","DeviceCMYK") and "iccProfile" not in p for p in pages):
            # Uncalibrated CMYK has no unique conversion to the screen.
            # Validation must report the preview limitation and no other fault.
            self.source.write_bytes(data)
            report = core.probe("validate", self.source, timeout=60)
            issues = json.loads(report.stdout)["Issues"]
            self.assertEqual(report.returncode,3,issues[:3])
            self.assertEqual({(i["Code"],i["Message"],i["Severity"]) for i in issues},
                             {("ReaderWarning","DeviceCMYK converted without output profile","Limitation")})
        else: self.validate(data)
        pdf = PdfReader(io.BytesIO(data),strict=True)
        self.assertEqual(len(pdf.pages),len(pages))
        self.assertEqual(len(pdf.trailer["/ID"][0].original_bytes),16)
        with mu.open(stream=data,filetype="pdf") as out:
            self.assertFalse(out.is_repaired)
            self.assertEqual(len(out),len(pages))
        return data,[p["/Resources"]["/XObject"]["/Scan"] for p in pdf.pages]

    def test_jpeg_scans_transform_choice_and_component_layout(self):
        for modern in (False,True):
            pages = []
            for n,space in enumerate(("DeviceGray","CyanMagenta","DeviceRGB","DeviceCMYK"),1):
                if modern and n==2: continue
                for progressive in (False,True):
                    for mode in ([None,0,1] if n>=3 else [None,0]):
                        raw = scan(19,13,n)
                        attrs = dict(colorTransform=mode,quality=100,progressive=progressive)
                        pages.append(page(raw,19,13,space,jpeg=attrs))
            data,images = self.write(modern,pages)
            with mu.open(stream=data,filetype="pdf") as out:
                for i,(source,img) in enumerate(zip(pages,images,strict=True)):
                    settings = source["jpeg"]
                    original = base64.b64decode(source["samples"])
                    n = len(original)//(19*13)
                    with self.subTest(modern=modern,n=n,options=settings):
                        mode = settings["colorTransform"]
                        self.assertEqual(img["/Filter"],"/DCTDecode")
                        if mode is None: self.assertNotIn("/DecodeParms",img)
                        else: self.assertEqual(img["/DecodeParms"]["/ColorTransform"],mode)
                        jpg = img._data
                        self.assertTrue(jpg.startswith(b"\xff\xd8"))
                        self.assertTrue(jpg.endswith(b"\xff\xd9"))
                        marker = b"\xff\xc2" if settings["progressive"] else b"\xff\xc0"
                        pos = jpg.index(marker)
                        self.assertEqual(jpg[pos+4:pos+10],struct.pack(">BHHB",8,13,19,n))
                        self.assertEqual(jpg.count(b"\xff\xda"),1+n if settings["progressive"] else 1)
                        self.assertIn(b"\xff\xdb",jpg)
                        self.assertIn(b"\xff\xc4",jpg)
                        if n in (1,3):
                            with Image.open(io.BytesIO(jpg)) as jpeg:
                                self.assertEqual(jpeg.size,(19,13))
                                self.assertLessEqual(max(abs(a-b) for a,b in
                                    zip(original,jpeg.tobytes(),strict=True)),5)
                        samples = out.xref_stream(img.indirect_reference.idnum)
                        self.assertLessEqual(max(abs(a-b) for a,b in zip(original,samples,strict=True)),5)

    def test_jpeg_entropy_intervals_and_single_block_edges(self):
        for modern in (False,True):
            pages = []
            for w,h in ((1,1),(8,8),(9,17),(120,90),(127,99)):
                for progressive in (False,True):
                    for step in (1,7,65535):
                        pixels = scan(w,h,1)
                        pages.append(page(pixels,w,h,jpeg=dict(progressive=progressive,
                                                               restartInterval=step,quality=97)))
            data,images = self.write(modern,pages)
            with mu.open(stream=data,filetype="pdf") as out:
                for i,(source,img) in enumerate(zip(pages,images,strict=True)):
                    w,h = source["columns"],source["rows"]
                    options = source["jpeg"]
                    step = options["restartInterval"]
                    jpg = img._data
                    units = ((w+7)//8)*((h+7)//8)
                    self.assertIn(b"\xff\xdd\x00\x04"+struct.pack(">H",step),jpg)
                    markers = [b for a,b in zip(jpg,jpg[1:]) if a==255 and 208<=b<216]
                    expected = [208+i%8 for i in range((units-1)//step)]
                    self.assertEqual(markers,expected*(2 if options["progressive"] else 1))
                    with Image.open(io.BytesIO(jpg)) as jpeg:
                        decoded = out.xref_stream(img.indirect_reference.idnum)
                        self.assertLessEqual(max(abs(x-y) for x,y in zip(jpeg.tobytes(),decoded,strict=True)),1)
                        if (w,h)==(120,90):
                            self.render(data,page=i+1)
                            self.assertLessEqual(max(abs(x-y) for x,y in
                                zip(jpeg.tobytes(),self.rgb.convert("L").tobytes(),strict=True)),1)

    def test_bilevel_and_continuous_lossless_pages(self):
        for modern in (False,True):
            pages = []
            for w in (8,73,1728):
                raw = fax.patterns(w,False)
                for order in ([stage("JBIG2")],[stage("CCITTFax")],
                              [stage("ASCII85"),stage("CCITTFax",fax=dict(columns=w,k=-1))]):
                    pages.append(page(raw,w,9,depth=1,filters=order))
            pages.append(page(scan(31,9,3),31,9,"DeviceRGB"))
            pages.append(page(bytes(range(112)),8,7,depth=16,filters=[]))
            data,images = self.write(modern,pages)
            with mu.open(stream=data,filetype="pdf") as out:
                for i,(source,img) in enumerate(zip(pages,images,strict=True)):
                    self.assertEqual(out[i].rect.width,source["columns"])
                    self.assertEqual(out[i].rect.height,source["rows"])
                    self.assertEqual(out.xref_stream(img.indirect_reference.idnum),
                                     base64.b64decode(source["samples"]))

    def test_bad_raster_inputs_leave_no_output(self):
        ordinary = page(b"\x23",1,1)
        for args in [dict(quality=0),dict(quality=101),dict(colorTransform=1),
                     dict(colorTransform=3),dict(restartInterval=-1),dict(restartInterval=65536)]:
            self.write(False,[ordinary,dict(ordinary,jpeg=args)],fail=True)
        for invalid in [dict(ordinary,filters=[stage("JBIG2")]),dict(ordinary,rows=2),
                        dict(ordinary,dpi=-1),dict(ordinary,dpi=0.0001),dict(ordinary,colorSpace="RGB"),
                        dict(ordinary,filters=[],jpeg={}),dict(ordinary,bitsPerComponent=1,jpeg={}),
                        page(b"A",8,1,depth=1,filters=[stage("CCITTFax",fax=dict(columns=7))]),
                        page(b"A",8,1,depth=1,filters=[stage("JBIG2"),stage("Flate")]),
                        page(b"xx",1,1,"CyanMagenta",jpeg={})]:
            self.write(True,[ordinary,invalid],fail=True)
        self.write(True,[],fail=True)

    def test_scans_with_explicit_profiles_and_two_ink_alternate(self):
        from test_icc import profile,legacy_lut,swapped_rgb
        rgb = swapped_rgb()
        cmyk = profile(b"CMYK",b"Lab ",{b"A2B0":legacy_lut(8,lambda c,m,y,k:1-k)})
        def tagged(data,n,space,**kwargs):
            return page(scan(24,16,n),24,16,space,iccProfile=base64.b64encode(data).decode(),**kwargs)
        for modern in (False,True):
            pages = [tagged(rgb,3,"DeviceRGB",jpeg=dict(progressive=True,quality=95)),
                     tagged(cmyk,4,"DeviceCMYK",jpeg=dict(colorTransform=1)),
                     tagged(cmyk,2,"CyanMagenta")]
            data,images = self.write(modern,pages)
            for i,img in enumerate(images):
                cs = img["/ColorSpace"]
                if i==2:
                    self.assertEqual(cs[0],"/DeviceN")
                    cs = cs[2]
                self.assertEqual(cs[0],"/ICCBased")
                stream = cs[1].get_object()
                self.assertEqual(stream["/N"],4 if i else 3)
                self.assertEqual(stream.get_data(),cmyk if i else rgb)
            for raw in (cmyk,b"",rgb+b"x"):
                self.write(modern,[tagged(raw,3,"DeviceRGB")],fail=True)
