"""12.5.6.22. Compare printed marks to physical points in the result."""
import json
import subprocess
import unittest
from PIL import Image
import pymupdf as mu
import pypdf

import test_pdf as core
from test_annotations import annotations
from test_appearance_iso import paint, modern, RED,GREEN,BLUE,WHITE


def page(v20=False,fixed=True,extra=b"",content=b"0 1 0 rg 0 0 60 90 re f 0 0 1 rg 60 0 60 90 re f"):
    # The upper-left of the red fixed mark is (5,8) in sheet points.
    fp=b"/FixedPrint << /Type /FixedPrint /Matrix [1 0 0 1 5 -18] /V 1 >> " if fixed else b""
    data=annotations(b"/Subtype /Watermark /Rect [20 50 40 60] /F 4 /AP << /N 6 0 R >> "+fp,
        page=b"/Resources << >> "+extra,content=content,more={6:paint(b"1 0 0")})
    return modern(data) if v20 else data


def sheet(width,height,*placements):
    return dict(Width=width,Height=height,Placements=placements)


def piece(left=0,top=0,w=60,h=45,**kw):
    return dict(Page=1,Left=left,Top=top,Width=w,Height=h,**kw)


class TestPrintSheets(unittest.TestCase):
    setUp=core.TestImport.setUp

    def impose(self,data,layout,fail=False):
        self.source.write_bytes(data)
        target=self.out/f"sheet-{len(list(self.out.iterdir()))}.pdf"
        run=subprocess.run([*core.CHECK,"print-copy",self.source,target,"--sheets"],
                           input=json.dumps(layout).encode(),capture_output=True,timeout=60)
        self.assertEqual(self.source.read_bytes(),data)
        if fail:
            self.assertEqual(run.returncode,2,run.stderr)
            self.assertFalse(target.exists())
            return
        self.assertEqual(run.returncode,0,run.stderr)
        ref=pypdf.PdfReader(target,strict=True)
        self.assertEqual(ref.root_object["/ViewerPreferences"]["/PrintScaling"],"/None")
        with mu.open(target) as parsed:
            self.assertEqual(len(parsed),len(layout))
            return [Image.frombytes("RGB",(p.width,p.height),p.samples) for p in (q.get_pixmap() for q in parsed)]

    def test_tiled_physical_mark(self):
        layout=[sheet(60,90,piece(h=90,OffsetX=x)) for x in (0,-60)]
        for v20 in (False,True):
            a,b=self.impose(page(v20),layout)
            for im,color in ((a,GREEN),(b,BLUE)):
                self.assertEqual(im.size,(60,90))
                self.assertEqual(im.getpixel((8,12)),RED)
                self.assertEqual(im.getpixel((24,17)),RED)
                self.assertEqual(im.getpixel((26,17)),color)
                self.assertEqual(im.getpixel((15,18)),color)
                self.assertEqual(im.getpixel((45,62)),color)

    def test_n_up_print_preserves_mark_and_clips_to_cell(self):
        cells=[piece(4,4,Scale=.5),piece(70,4,Scale=.5),piece(0,55,14,20,Scale=.25)]
        for v20 in (False,True):
            im,=self.impose(page(v20),[sheet(140,90,*cells)])
            for left,top in [(4,4),(70,4)]:
                self.assertEqual(im.getpixel((left+5,top+8)),RED)
                self.assertEqual(im.getpixel((left+24,top+17)),RED)
                self.assertEqual(im.getpixel((left+25,top+17)),GREEN)
                self.assertEqual(im.getpixel((left+40,top+19)),BLUE)
            self.assertEqual(im.getpixel((12,68)),RED)
            self.assertEqual(im.getpixel((15,68)),WHITE)
            self.assertEqual(im.getpixel((65,35)),WHITE)

    def test_nonfixed_watermark_scales_with_content(self):
        im,=self.impose(page(fixed=False),[sheet(60,45,piece(Scale=.5))])
        self.assertEqual(im.getpixel((15,17)),RED)
        self.assertEqual(im.getpixel((20,17)),GREEN)
        self.assertEqual(im.getpixel((10,12)),GREEN)

    def test_sheet_limits_and_scale_enforcement(self):
        for layout in [[],[sheet(0,90,piece())],[sheet(120,90,piece(),piece(20))],
                       [sheet(100,50,piece(41))],[sheet(60,45,piece(Scale=0))]]:
            self.impose(page(),layout,True)
        import test_document as doc
        proto=b"/ViewerPreferences << /PrintScaling /None /Enforce [/PrintScaling] >>"
        data=modern(core.pdf(core.RED,{1:doc.catalog(proto),3:doc.page(b"/Resources << >>")}))
        self.impose(data,[sheet(60,45,piece(Scale=.5))],True)
        self.impose(data,[sheet(60,45,piece())])
