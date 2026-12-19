"""ISO 32000, 12.3.2. Display-space targets, page marks and structure precedence."""
import html
import json
import re
import unittest

import test_document as doc
import test_pdf as core
from test_navigation import two_pages
from viewer_fixtures import destinations


class TestDestinationViews(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect

    def links(self,data):
        self.render(data)
        return [json.loads(html.unescape(s)) for s in re.findall(r' data-pdf-view="([^"]+)',self.html)]

    def box(self,data,page=1):
        self.render(data,page=page)
        return list(map(float,re.search(r' data-pdf-box="([^"]+)',self.html)[1].split()))

    def test_quarter_turns_crop_and_unit_preserve_named_coordinates(self):
        for edition in (False,True):
            for r,xy in [(0,(770,60)),(90,(1140,770)),(180,(30,1140)),(270,(60,30))]:
                with self.subTest(rotation=r,pdf20=edition):
                    views=self.links(destinations(r,edition))
                    self.assertEqual(len(views),12)
                    self.assertEqual([views[0][k] for k in ("Page","Mode","X","Y","Zoom")],[2,"XYZ",*xy,2.25])
                    self.assertIn('href="#page-2"',self.html)
                    self.assertEqual(len([s for s in self.page["Annotations"] if s["Target"]=="#page-2"]),10)

    def test_fit_axes_and_null_operands_rotate_together(self):
        for r in [0,90,180,270]:
            a=self.links(destinations(r))
            turns=r in (90,270)
            self.assertEqual([v["Mode"] for v in a[:8]],
                ["XYZ","Fit",*(("FitV","FitH") if turns else ("FitH","FitV")),"FitR","FitB",
                 *(("FitBV","FitBH") if turns else ("FitBH","FitBV"))])
            self.assertEqual((a[8]["X"],a[8]["Y"],a[8]["Zoom"]),(None,None,None))
            for fit,bounded,xyz in [(2,6,10),(3,7,11)]:
                axis="Y" if a[fit]["Mode"]=="FitH" else "X"
                self.assertIsNotNone(a[fit][axis])
                self.assertEqual(a[fit][axis],a[bounded][axis])
                self.assertEqual(a[fit][axis],a[xyz][axis])
                self.assertIsNone(a[xyz]["Y" if axis=="X" else "X"])

    def test_rectangle_and_content_bounds_on_rotated_crop(self):
        for r,rect,box in [(0,[180,720,300,160],[180,400,400,600]),
                           (90,[320,180,160,300],[200,180,600,400]),
                           (180,[320,320,300,160],[220,200,400,600]),
                           (270,[720,320,160,300],[400,220,600,400])]:
            with self.subTest(rotation=r):
                src=destinations(r)
                area=self.links(src)[4]["Rectangle"]
                self.assertEqual([area[k] for k in ("Left","Top","Width","Height")],rect)
                self.assertEqual(self.box(src,2),box)
                self.assertEqual(self.box(src),[100,200,200,400])

    def test_curve_stroke_clip_limits_and_unpainted_page(self):
        # The Bezier's maximum is 60. The control points reach 80.
        self.assertEqual(self.box(core.pdf(b"10 0 m 10 80 110 80 110 0 c f")),[10,30,100,60])
        self.assertEqual(self.box(core.pdf(b"4 w 40 30 20 10 re S")),[38,48,24,14])
        self.assertEqual(self.box(core.pdf(b"0 0 m 80 0 l 0 80 l h W n 40 10 60 60 re f")),[40,50,30,30])
        self.assertEqual(self.box(core.pdf(b"q -40 -22 60 70 re f Q")),[0,42,20,48])
        self.assertEqual(self.box(core.pdf(b"10 20 30 40 re n")),[0,0,120,90])

    def test_inapplicable_remote_or_invalid_view_never_becomes_clickable(self):
        for action in (b"/A << /S /GoToR /D [1 /Fit] /F (remote.pdf) >>",
                       b"/Dest [3 0 R /FitR 10 20 10 30]",b"/Dest [3 0 R /Unknown]"):
            data=core.pdf(extra={3:doc.page(b"/Annots [<< /Subtype /Link /Rect [20 20 45 45] "+action+b" >>]")})
            self.assertEqual(self.links(data),[])

    def structure(self,kids):
        return two_pages(b"/StructTreeRoot 6 0 R /OpenAction << /S /GoTo /D [5 0 R /Fit] "
                         b"/SD [7 0 R /XYZ 12 70 1.5] >>",
                         b"/Annots [<< /Subtype /Link /Rect [0 0 30 30] /A << /S /GoTo /D [3 0 R /Fit] "
                         b"/SD [7 0 R /XYZ 12 70 1.5] >> >>]",{
                             6:b"<< /Type /StructTreeRoot /K 7 0 R >>",
                             7:b"<< /Type /StructElem /S /Document /Pg 3 0 R /P 6 0 R /K "+kids+b" >>",
                             8:b"<< /Type /StructElem /S /Sect /Pg 3 0 R /P 7 0 R >>",
                             9:b"<< /Type /StructElem /S /P /Pg 5 0 R /P 7 0 R /K 0 >>",
                             10:b"<< /Type /StructElem /S /P /Pg 3 0 R /P 7 0 R /K 1 >>",
                         }).replace(b"%PDF-1.7",b"%PDF-2.0",1)

    def test_first_content_item_controls_structure_page(self):
        for kids,page in ((b"[8 0 R 9 0 R 10 0 R]",2),(b"[10 0 R 9 0 R]",1)):
            data=self.structure(kids)
            view=self.links(data)[0]
            self.assertEqual([view[k] for k in ("Page","Mode","X","Y","Zoom")],[page,"XYZ",12,20,1.5])
            self.assertEqual(self.inspect(data)["OpenAction"]["Destination"]["Page"],page)

    def test_empty_structure_uses_first_page_with_structure_view(self):
        info=self.inspect(self.structure(b"[8 0 R]"))["OpenAction"]["Destination"]
        self.assertEqual((info["Page"],info["StructureObjectNumber"],info["Mode"],info["Left"]),(1,7,"XYZ",12))


if __name__ == "__main__":
    unittest.main()
