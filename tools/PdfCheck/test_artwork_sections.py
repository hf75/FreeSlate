"""13.6.4.6. Section plane extent, orientation and removed geometry."""
import math
import unittest
from PIL import Image

import test_pdf as core
from test_artwork import DEFAULT, POINTS, art, model, run


class TestArtworkSections(unittest.TestCase):
    setUp=core.TestImport.setUp

    def test_artwork_section_extent_across_nodes_and_keyframes(self):
        view=DEFAULT+b" /SA [<< /O [0 0 null] /C [0 0 2] /PO 1 /PC [/DeviceRGB 0 0 1] >>]"
        moving=art((view,),data=model(motion=True),stream=b"/AN << /Subtype /Linear /PC -1 >>")
        path=self.out/"motion.png"
        rows=run(self.source,moving,"activate","time:1",f"raw:200x160:{path}")["log"]
        for item in rows[1:]:
            self.assertAlmostEqual(item["SectionPlaneSize"],math.sqrt(12**2+6**2))
        with Image.open(path) as image:
            self.assertEqual(image.getpixel((5,80))[:3],(0,0,255))
        shifted=[(x+6,y,z) for x,y,z in POINTS]
        pieces=[(b"first",POINTS,[(0,1,2)],(1,0,0)),(b"last",shifted,[(0,1,2)],(0,1,0))]
        static=art((view,),data=model(pieces))
        frame=run(self.source,static,"activate")["log"][-1]
        self.assertAlmostEqual(frame["SectionPlaneSize"],rows[-1]["SectionPlaneSize"])

    def test_artwork_section_visibility_and_orientation(self):
        view=DEFAULT+b" /SA [<< /O [null 60 90] /C [1 2 3] /PV false >>]"
        for modern in (False,True):
            result=run(self.source,art((view,),modern=modern),"activate")
            plane,=result["info"]["Views"][0]["Cuts"]
            self.assertEqual((plane["Plane"],plane["Intersection"]),(not modern,modern))
            self.assertEqual(plane["Center"],dict(X=1,Y=2,Z=3))
            self.assertAlmostEqual(plane["Normal"]["X"],0)
            self.assertAlmostEqual(plane["Normal"]["Y"],.5)
            self.assertAlmostEqual(plane["Normal"]["Z"],-math.sqrt(.75))
            self.assertEqual(result["log"][-1]["SectionPlaneSize"]==0,modern)

    def test_artwork_removed_half_uses_transparent_surface(self):
        cut=b" /SA [<< /O [null 0 0] /IV false /PV false /ST true >>]"
        for kind in (b"Wireframe",b"Vertices",b"Illustration",b"Transparent"):
            view=DEFAULT+cut+b" /RM << /Subtype /"+kind+b" /O .25 >>"
            path=self.out/f"{kind.decode()}.png"
            run(self.source,art((view,)),"activate",f"raw:200x160:{path}")
            with Image.open(path) as pic:
                image=pic.convert("RGBA")
                self.assertEqual(image.getpixel((116,96)),(255,128,128,255))
                expected=(255,191,191,255) if kind==b"Transparent" else (255,255,255,255)
                self.assertEqual(image.getpixel((84,96)),expected)
