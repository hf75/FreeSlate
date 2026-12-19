"""Page geometry, proof frames and screen-only box guidelines in 14.11.2."""
import json
import subprocess
import unittest

from PIL import Image

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_plates as printing
from test_associated import version2

RECTS=(b"/CropBox [100 80 20 10] /BleedBox [-5 -5 125 86] "
       b"/TrimBox [30 20 90 70] /ArtBox [40 30 80 60]")
STYLES=(b"/CropBox << /C [1 0 0] /W 2 >> "
        b"/TrimBox << /S /D /W 2 /C [0 1 0] /D [6 4] >> "
        b"/ArtBox << /S /D /W 2 /C [0 0 1] >>")


def boxes(modern=True,rects=RECTS,styles=STYLES,program=b"",parent=b"",extra=b""):
    data={2:core.PAGES[:-2]+parent+b" >>",3:doc.page(b"/Resources << >> "+rects+b" /BoxColorInfo 5 0 R "+extra),
          5:b"<< "+styles+b" >>"}
    return version2(data,program) if modern else core.pdf(program,data)


class TestPageBoundaries(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate
    plate=printing.TestPlateRendering.plate

    def preview(self,data,fail=None,**options):
        dest=self.out/"boxes.png"
        dest.unlink(missing_ok=True)
        self.source.write_bytes(data)
        settings=self.out/"guide.json"
        settings.write_text(json.dumps(options),encoding="utf-8")
        proc=subprocess.run([*core.CHECK,"boundaries",self.source,"1",dest,settings],capture_output=True,timeout=30)
        self.assertEqual(self.source.read_bytes(),data)
        if fail:
            self.assertNotEqual(proc.returncode,0)
            self.assertIn(fail,proc.stderr.decode())
            self.assertFalse(dest.exists())
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.info=json.loads(proc.stdout)
        self.box={item["Box"]:item for item in self.info["Boundaries"]}
        with Image.open(dest) as image:
            return image.convert("RGB")

    def test_media_intersection_defaults_and_production_clipping(self):
        for modern in False,True:
            pdf=boxes(modern,program=b"0 g 0 0 20 90 re f")
            self.validate(pdf)
            for box,size in (("BleedBox",(120,86)),("CropBox",(80,70)),("TrimBox",(60,50)),
                             ("ArtBox",(40,30)),("MediaBox",(120,90))):
                frame=self.preview(pdf,Frame=box)
                self.assertEqual(frame.size,size)
                self.assertEqual(frame.getpixel((4,4)),(0,0,0) if box in {"MediaBox","BleedBox"} else (255,)*3)
            self.assertEqual(self.box["BleedBox"]["Bounds"],dict(Left=0,Bottom=0,Right=120,Top=86))
            self.assertEqual(self.box["CropBox"]["Bounds"],dict(Left=20,Bottom=10,Right=100,Top=80))
            normal=self.plate(pdf,"Black")
            self.assertEqual((normal.size,normal.getextrema()),((80,70),(255,255)))
            bleed=self.plate(pdf,"Black","--box","BleedBox")
            self.assertEqual((bleed.size,bleed.getpixel((4,4)),bleed.getpixel((30,20))),((120,86),0,255))

    def test_solid_dash_pattern_default_and_zero_phase_pixels(self):
        for modern in False,True:
            data=boxes(modern)
            preview=self.preview(data)
            self.assertEqual(self.box["ArtBox"]["Style"],dict(Rgb=255,Width=2,Dashed=True,Dash=[3]))
            self.assertEqual(self.box["TrimBox"]["Style"]["Dash"],[6,4])
            self.assertEqual(preview.getpixel((20,40)),(255,0,0))
            for x in range(32,85):
                self.assertEqual(preview.getpixel((x,70)),(0,255,0) if (x-30)%10<6 else (255,)*3)
            for x in range(42,78):
                self.assertEqual(preview.getpixel((x,60)),(0,0,255) if (x-40)%6<3 else (255,)*3)
            only=self.preview(data,Show=["CropBox"])
            self.assertEqual(only.getpixel((40,60)),(255,)*3)
            self.assertEqual(only.getpixel((20,40)),(255,0,0))
            self.assertEqual(self.preview(data,Show=[]).getextrema(),((255,255),)*3)

    def test_inheritance_styles_require_defined_boxes_and_entry_defaults(self):
        data=boxes(rects=b"/TrimBox [30 20 90 70] /ArtBox [40 30 80 60]",
                   parent=b"/CropBox [20 10 100 80]",styles=b"/BleedBox false /TrimBox << >>")
        self.validate(data)
        image=self.preview(data,Defaults=dict(CropBox=dict(Rgb=0xff00ff,Width=2),
                           BleedBox=dict(Rgb=123),TrimBox=dict(Rgb=0x336699),ArtBox=dict(Width=4)))
        self.assertEqual(image.getpixel((20,40)),(255,0,255))
        self.assertFalse(self.box["BleedBox"]["Defined"])
        self.assertIsNone(self.box["BleedBox"]["Style"])
        self.assertEqual(self.box["BleedBox"]["Bounds"],self.box["CropBox"]["Bounds"])
        self.assertFalse(self.box["CropBox"]["Custom"])
        self.assertTrue(self.box["TrimBox"]["Custom"])
        self.assertEqual(self.box["TrimBox"]["Style"],dict(Rgb=0,Width=1,Dashed=False,Dash=[3]))
        self.assertEqual(self.box["ArtBox"]["Style"]["Width"],4)
        self.preview(boxes(rects=b"",styles=b"/CropBox << /C [0 .5 1] >>"))
        self.assertFalse(any(item["Defined"] for key,item in self.box.items() if key!="MediaBox"))

    def test_rotation_and_user_unit_scale_geometry_and_width(self):
        points={0:(40,70),90:(70,40),180:(200,70),270:(110,200)}
        for rotation,(x,y) in points.items():
            pdf=boxes(extra=b"/UserUnit 2 /Rotate %d"%rotation)
            image=self.preview(pdf,Show=["CropBox"])
            self.assertEqual(image.size,(180,240) if rotation%180 else (240,180))
            for offset in range(-4,4):
                pixel=image.getpixel((x,y+offset) if rotation%180 else (x+offset,y))
                self.assertEqual(pixel,(255,0,0) if -2<=offset<2 else (255,)*3)
            size=self.plate(pdf,"Black","--box","TrimBox").size
            self.assertEqual(size,(100,120) if rotation%180 else (120,100))

    def test_empty_intersection_and_invalid_style_diagnostics(self):
        self.preview(boxes(rects=b"/TrimBox [200 210 250 260]"),Frame="TrimBox",fail="Empty page boundary")
        for field,code in ((b"/C [1 0]","color"),(b"/C [1 0 1.1]","color"),(b"/W -1","width"),
                           (b"/S /Other","line"),(b"/D [[4 2] 1]","dash"),(b"/D [0 0]","dash"),
                           (b"/D [-2 3]","dash"),(b"/D [1 /two]","dash")):
            self.validate(boxes(styles=b"/TrimBox << "+field+b" >>"),"guideline."+code)
        self.validate(boxes(styles=b"/CropBox 0"),"guideline.style")
        self.validate(boxes(styles=b"/CropBox << /W 0 /D [] >>"))
