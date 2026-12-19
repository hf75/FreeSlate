"""12.5.6.23. Check actual sample destruction in a new, independent PDF."""
import io
import json
import pypdf
import pymupdf as mu
import subprocess
import unittest
from PIL import Image

import test_pdf as core
import test_validation as checks
from test_appearance_iso import modern, paint, RED,GREEN,BLUE,WHITE
from test_annotations import annotations

BLACK=(0,0,0)
MARK=b"/Subtype /Redact /Rect [20 20 100 70] "
CONTENT=b"1 0 0 rg 0 0 120 90 re f"
QUADS=b"/QuadPoints [20 60 40 60 20 30 40 30 80 30 100 30 100 60 80 60] "
PRIVATE=b"PRIVATE-CONTENT-238407"


def redaction_source(v20=True):
    # The green image patch occupies exactly the requested half-open rectangle.
    data=bytearray(bytes(RED)*(120*90))
    for y in range(20,70):
        data[(120*y+20)*3:(120*y+100)*3]=bytes(GREEN)*80
    page=(b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 120 90] /Resources "
          b"<< /XObject << /PI 6 0 R >> /Font << /F 8 0 R >> >> "
          b"/Contents 4 0 R /Annots [5 0 R 7 0 R] /Thumb 6 0 R >>")
    program=(b"q 120 0 0 90 0 0 cm /PI Do Q BT /F 4 Tf 3 Tr 21 45 Td ("+PRIVATE+b") Tj ET")
    source=core.pdf(program,{
        1:core.CATALOG[:-2]+b"/Metadata 9 0 R /Names << /EmbeddedFiles << /Names [(x) 10 0 R] >> >> >>",
        3:page,5:b"<< /Type /Annot "+MARK+b"/Contents ("+PRIVATE+b") /AP << /N 12 0 R >> >>",
        6:core.stream(bytes(data),b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB "
                      b"/Width 120 /Height 90 /BitsPerComponent 8"),
        7:b"<< /Type /Annot /Subtype /Text /Rect [110 70 115 80] /Contents ("+PRIVATE+b") >>",
        8:b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        9:core.stream(b"<secret>"+PRIVATE+b"</secret>",b"/Type /Metadata /Subtype /XML"),
        10:b"<< /Type /Filespec /F (source.bin) /EF << /F 11 0 R >> >>",
        11:core.stream(PRIVATE,b"/Type /EmbeddedFile"),
        12:paint(b"0 0 1")})
    return modern(source) if v20 else source


def mark(extra=b"",box=b"",page=b"",content=CONTENT,more=None):
    item=MARK if not box else b"/Subtype /Redact /Rect ["+box+b"] "
    return annotations(item+extra,page=b"/Resources << >> "+page,content=content,more=more)


class TestRemoval(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def apply(self,data,*args,fail=False,exists=False,count=1):
        self.source.write_bytes(data)
        target=self.out/"removed-{}.pdf".format(len(list(self.out.iterdir())))
        if exists: target.write_bytes(b"existing file")
        command=[*core.CHECK,"redact-copy",self.source,target,*args]
        run=subprocess.run(command,capture_output=True,timeout=60)
        self.assertEqual(self.source.read_bytes(),data)
        if fail:
            self.assertEqual(run.returncode,2,run.stderr)
            if exists:self.assertEqual(target.read_bytes(),b"existing file")
            else:self.assertFalse(target.exists())
            return
        self.assertEqual(run.returncode,0,run.stderr)
        result=json.loads(run.stdout)
        self.assertEqual(result["Applied"],count)
        output=target.read_bytes()
        self.assertTrue(output.startswith(b"%PDF-"+(b"2.0" if "--pdf20" in args else b"1.7")))
        self.assertNotIn(PRIVATE,output)
        self.assertNotIn(b"/Prev ",output)
        return output

    def pixels(self,output):
        reader=pypdf.PdfReader(io.BytesIO(output),strict=True)
        self.assertEqual(len(reader.pages),1)
        self.assertEqual(set(reader.trailer["/Root"]),{"/Type","/Pages"})
        self.assertTrue(set(reader.trailer)<={"/Root","/Size","/ID"})
        p=reader.pages[0]
        self.assertEqual(set(p),{"/Parent","/Type","/Resources","/MediaBox","/Contents"})
        self.assertEqual(p.extract_text(),"")
        images=p["/Resources"]["/XObject"]
        self.assertEqual(set(images),{"/Scan"})
        scan=images["/Scan"]
        self.assertEqual((scan["/Filter"],scan["/ColorSpace"]),("/FlateDecode","/DeviceRGB"))
        self.assertFalse(set(scan)&{"/Mask","/SMask","/Alternates","/Metadata"})
        rgb=Image.frombytes("RGB",(scan["/Width"],scan["/Height"]),scan.get_data())
        self.assertEqual(len(scan.get_data()),rgb.width*rgb.height*3)
        return rgb

    def test_destroy_samples_and_interactive_data(self):
        for v20 in (False,True):
            source=redaction_source(v20)
            options=("--pdf20",) if v20 else ()
            output=self.apply(source,"--dpi","72",*options)
            rgb=self.pixels(output)
            self.assertEqual(rgb.size,(120,90))
            self.assertEqual(rgb.crop((19,19,101,71)).getcolors(),[(82*52,BLACK)])
            self.assertEqual(rgb.getpixel((6,61)),RED)
            self.assertNotIn(GREEN,rgb.getdata() if not hasattr(rgb,"get_flattened_data") else rgb.get_flattened_data())
            with mu.open(stream=output,filetype="pdf") as parsed:
                self.assertFalse(parsed.is_repaired)
                self.assertFalse(parsed.embfile_names())
                self.assertEqual(parsed[0].get_text(),"")
                self.assertFalse(list(parsed[0].annots()))
                self.assertFalse(parsed[0].get_links())
                self.assertEqual(parsed[0].get_pixmap().pixel(28,38),BLACK)
                self.assertEqual(len(parsed[0].get_images()),1)
                for i in range(1,parsed.xref_length()):
                    self.assertNotIn(PRIVATE,parsed.xref_object(i).encode())
                    if parsed.xref_is_stream(i):
                        self.assertNotIn(PRIVATE,parsed.xref_stream(i))
            self.validate(output)

    def test_quad_priority_hidden_and_multiple_marks(self):
        for v20 in (False,True):
            data=annotations(MARK+QUADS+b"/F 34",b"/Subtype /Redact /Rect [68 28 48 10] /F 64",
                page=b"/Resources << >>",content=CONTENT)
            if v20:data=modern(data)
            rgb=self.pixels(self.apply(data,count=2))
            self.assertEqual(rgb.size,(240,180))
            for x,y in [(60,90),(184,86),(104,146)]:self.assertEqual(rgb.getpixel((x,y)),BLACK)
            for x,y in [(110,80),(61,47),(201,148)]:self.assertEqual(rgb.getpixel((x,y)),RED)

    def test_crop_scale_rotation_and_fractional_size(self):
        for a in range(0,360,90):
            data=mark(box=b"20 60 40 70",page=b"/CropBox [10 10 110 80] /UserUnit 1.25 /Rotate %d"%a)
            output=self.apply(data,"--dpi","72")
            image=self.pixels(output)
            if a:image=image.rotate(a,expand=True)
            self.assertEqual(image.size,(125,88))
            self.assertEqual(image.getpixel((24,19)),BLACK)
            self.assertEqual(image.getpixel((63,50)),RED)
            with mu.open(stream=output,filetype="pdf") as parsed:
                self.assertEqual(sorted(parsed[0].rect[2:]),[87.5,125.0])

    def test_document_overlay_is_separate_from_preview(self):
        # A supplied form starts at Rect's lower-left. Its transparent
        # remainder shows white paper, never the red source or blue AP.
        ro=core.stream(b"0 1 0 rg 0 0 20 25 re f",b"/Type /XObject /Subtype /Form /BBox [0 0 60 35] /Resources << >>")
        source=mark(b"/AP << /N 6 0 R >> /RO 7 0 R /IC [0 0 1] /OverlayText (unused)",more={6:paint(b"0 0 1"),7:ro})
        self.assertEqual(self.pixels(self.apply(source)).getpixel((50,120)),BLACK)
        image=self.pixels(self.apply(modern(source),"--overlays"))
        self.assertEqual((image.getpixel((50,120)),image.getpixel((50,60)),image.getpixel((160,120))),
                         (GREEN,WHITE,WHITE))
        self.assertEqual(image.getpixel((24,44)),RED)
        plain=self.pixels(self.apply(mark(b"/IC [0 0 1]"),"--overlays"))
        self.assertEqual(plain.getpixel((124,88)),BLUE)
        self.assertEqual(self.pixels(self.apply(mark(),"--overlays")).getpixel((110,80)),WHITE)

    def test_replacement_labels_follow_alignment_and_repeat(self):
        style=b"/IC [1 1 1] /DA (/Helvetica 8 Tf 0 g) /OverlayText (YES) "
        def label(extra):
            image=self.pixels(self.apply(mark(style+extra),"--overlays"))
            return image.crop((40,40,200,140)).convert("L").point(lambda x:255 if x<100 else 0)
        left,center,right=[label(b"/Q %d"%q).getbbox() for q in range(3)]
        self.assertLess(left[0],center[0])
        self.assertLess(center[0],right[0])
        repeat=label(b"/Repeat true")
        self.assertGreater(repeat.getbbox()[3]-repeat.getbbox()[1],65)
        self.assertGreater(repeat.getbbox()[2]-repeat.getbbox()[0],100)

    def test_invalid_removal_has_no_output(self):
        for source in [core.pdf(CONTENT),mark(b"/QuadPoints [4 8]"),
                       mark(b"/QuadPoints [0 0 1 1 (bad) 2 0 1]"),mark(box=b"0 0 0 5"),
                       mark(b"/P 1 0 R"),mark(b"/QuadPoints []")]:
            self.apply(source,fail=True)
        self.apply(mark(),fail=True,exists=True)
        self.apply(mark(), "--dpi","999",fail=True)
        self.apply(mark(b"/IC [1 1]"),"--overlays",fail=True)
        self.apply(mark(b"/OverlayText (HELLO)"),"--overlays",fail=True)
