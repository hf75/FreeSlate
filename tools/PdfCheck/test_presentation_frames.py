"""12.2. Actual screen and print boundaries, one-based presets and scaling lock."""
import io
import json
import subprocess
import unittest

from PIL import Image
import pymupdf as mu
from pypdf import PdfReader

import test_pdf as core
import test_document as base
import test_validation as checks

BOXES=(b"/CropBox [10 10 110 80] /BleedBox [5 5 115 85] /TrimBox [20 20 100 70] /ArtBox [40 30 80 60]")
FRAME=(b"/ViewArea /MediaBox /ViewClip /TrimBox /PrintArea /BleedBox /PrintClip /ArtBox ")
PREFER=(b"/PrintScaling /None /Duplex /DuplexFlipLongEdge /PickTrayByPDFSize true "
        b"/PrintPageRange [1 1 2 2] /NumCopies 3 /HideWindowUI true /HideToolbar true")


def source(modern,preferences=FRAME+PREFER,boxes=BOXES,rotation=0,unit=1):
    page=core.PAGE[:-2]+b"/Resources << >> "+boxes+b" /Rotate %d /UserUnit %d >>"%(rotation,unit)
    return checks.base(core.RED,{
        1:base.catalog(b"/ViewerPreferences 6 0 R"),
        2:core.PAGES.replace(b"[3 0 R]",b"[3 0 R 5 0 R]").replace(b"/Count 1",b"/Count 2"),
        3:page,5:page,6:b"<< "+preferences+b" >>"},modern)


def rectangle(img):
    green=img.convert("RGB").getchannel("G")
    return green.point(lambda g:255 if g<100 else 0).getbbox()


class TestPresentationFrames(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def preview(self,data,printing=False):
        self.source.write_bytes(data)
        target=self.out/"display.png"
        target.unlink(missing_ok=True)
        args=[*core.CHECK,"preferred-page",self.source,target,"1"]
        if printing: args.append("--print")
        result=subprocess.run(args,capture_output=True,timeout=30)
        self.assertEqual(result.returncode,0,result.stderr)
        self.settings=json.loads(result.stdout)["PrintPreset"]
        with Image.open(target) as canvas:
            return canvas.size,rectangle(canvas)

    def prepare(self,data,settings=None,fail=False):
        self.source.write_bytes(data)
        target=self.out/"print.pdf"
        target.unlink(missing_ok=True)
        args=[*core.CHECK,"print-copy",self.source,target]
        if settings is not None: args.append("--settings")
        proc=subprocess.run(args,input=json.dumps(settings).encode(),capture_output=True,timeout=30)
        self.assertEqual(self.source.read_bytes(),data)
        if fail:
            self.assertEqual(proc.returncode,2,proc.stderr)
            self.assertFalse(target.exists())
            return proc.stderr
        self.assertEqual(proc.returncode,0,proc.stderr)
        result=target.read_bytes()
        reader=PdfReader(io.BytesIO(result),strict=True)
        self.assertEqual(len(reader.pages),2)
        return result,reader.root_object["/ViewerPreferences"]

    def test_independent_view_print_and_clipping_boundaries(self):
        for modern in (False,True):
            data=source(modern)
            self.assertEqual(self.preview(data),((120,90),(20,20,100,70)))
            self.assertEqual(self.preview(data,True),((110,80),(35,25,75,55)))
            raw,_=self.prepare(data)
            with mu.open(stream=raw,filetype="pdf") as doc:
                for page in doc:
                    pix=page.get_pixmap()
                    self.assertEqual((pix.width,pix.height),(110,80))
                    self.assertEqual(rectangle(Image.frombytes("RGB",(110,80),pix.samples)),(35,25,75,55))

    def test_inheritance_rotation_units_and_empty_clip(self):
        boxes=b"/CropBox [10 15 90 60]"
        for rotation,red in [(0,(20,60,180,150)),(90,(30,20,120,180)),
                             (180,(60,30,220,120)),(270,(60,60,150,220))]:
            data=source(True,FRAME,boxes,rotation,2)
            self.assertEqual(self.preview(data),((180,240) if rotation%180 else (240,180),red))
            # Both optional print boxes default to the original CropBox.
            size=(90,160) if rotation%180 else (160,90)
            self.assertEqual(self.preview(data,True),(size,(0,0,*size)))
        data=source(False,b"/ViewArea /ArtBox /ViewClip /TrimBox",
                    b"/ArtBox [0 0 10 10] /TrimBox [45 30 55 40]")
        self.assertEqual(self.preview(data),((10,10),None))

    def test_presets_pass_through_without_hiding_destination_controls(self):
        for modern in (False,True):
            result,p=self.prepare(source(modern))
            self.assertTrue(result.startswith(b"%PDF-2.0" if modern else b"%PDF-1.7"))
            self.assertEqual(set(p),{"/PrintScaling","/Duplex","/PickTrayByPDFSize","/PrintPageRange","/NumCopies"})
            self.assertEqual(p["/PrintScaling"],"/None")
            self.assertEqual(p["/Duplex"],"/DuplexFlipLongEdge")
            self.assertTrue(p["/PickTrayByPDFSize"].value)
            self.assertEqual(list(p["/PrintPageRange"]),[1,1,2,2])
            self.assertEqual(p["/NumCopies"],3)
            self.validate(result)

    def test_enforced_print_scaling_cannot_be_overridden(self):
        for modern in (False,True):
            data=source(modern,PREFER+b" /Enforce [/PrintScaling]")
            settings=dict(PrintScaling="AppDefault",Duplex="DuplexFlipShortEdge",NumCopies=2,
                          PickTrayByPDFSize=False,PrintPageRange=[dict(First=2,Last=2)])
            if modern:
                self.assertIn(b"without scaling",self.prepare(data,settings,True))
                settings["PrintScaling"]="None"
            raw,p=self.prepare(data,settings)
            self.assertEqual(p["/PrintScaling"],"/None" if modern else "/AppDefault")
            self.assertEqual("/Enforce" in p,modern)
            if modern: self.assertEqual(list(p["/Enforce"]),["/PrintScaling"])
            self.assertEqual(p["/Duplex"],"/DuplexFlipShortEdge")
            self.assertEqual(p["/NumCopies"],2)
            self.assertFalse(p["/PickTrayByPDFSize"].value)
            self.assertEqual(list(p["/PrintPageRange"]),[2,2])
            self.validate(raw)

    def test_bad_options_rejected_and_unknown_scaling_defaults(self):
        data=source(True,b"/PrintScaling /Zoom /NumCopies 1.5 /PrintPageRange [0 1]")
        self.preview(data)
        self.assertEqual(self.settings,dict(PrintScaling="AppDefault",NumCopies=1,Duplex=None,
                                           PickTrayByPDFSize=None,PrintPageRange=[]))
        for value in (dict(PrintScaling="All"),dict(Duplex="Book"),dict(NumCopies=0),
                      dict(PrintPageRange=[dict(First=2,Last=1)]),dict(PrintPageRange=[dict(First=1,Last=3)])):
            self.prepare(data,value,True)
