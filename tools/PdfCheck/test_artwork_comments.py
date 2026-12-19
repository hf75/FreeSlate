"""13.6.5–6. Affine order, exact view identity, comment reachability and output."""
import hashlib
import unittest
from PIL import Image

import test_pdf as core
from test_artwork import DEFAULT, NORMAL, art, model, run
from test_document import page
import test_media_validation as validated


def note(owner=b"(art)", digest=None, view=b"8 0 R"):
    if digest is None:
        digest=hashlib.md5(model()).hexdigest().encode()
    return (b"<< /Type /Annot /Subtype /Stamp /Contents (note) /Rect [45 25 75 65] /F 4 /AP << /N 11 0 R >> "
            b"/ExData << /Type /ExData /Subtype /Markup3D /3DA "+owner+b" /3DV "+view+
            b" /MD5 <"+digest+b"> >> >>")


BLUE=core.stream(b"0 0 1 rg 0 0 100 80 re f",NORMAL+b" /Resources << >>")


class TestArtworkComments(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=validated.TestMediaValidation.validate
    parameter=validated.TestMediaValidation.parameter

    def test_artwork_child_world_camera_projection_pipeline(self):
        matrix=b"[0 1 0 -1 0 0 0 0 1 5 -2 1]"
        view=(b"/MS /M /C2W "+matrix+b" /P << /Subtype /O /OB /H /OS 0.1 /CS /XNF /N .1 /F 10 >>"
              b" /NA [<< /N (root) /M "+matrix+b" >> << /N (face) /M [1 0 0 0 1 0 0 0 1 1 2 3] >>]")
        for modern in (False,True):
            source=art((view,),modern=modern)
            state,front,behind=run(self.source,source,"activate","point:3:-1:4","point:3:-1:0")["log"][1:]
            origin=state["poses"][-1]["World"]["Origin"]
            self.assertEqual([origin[k] for k in "XYZ"],[3,-1,4])
            self.assertEqual([front["value"][k] for k in ("X","Y","Z","Visible")],[68,61,3,True])
            self.assertFalse(behind["value"]["Visible"])

    def test_artwork_comment_duplicate_view_and_output_identity(self):
        for modern in (False,True):
            # Two references to the same dictionary and a distinct equal dictionary.
            source=art((DEFAULT,DEFAULT),entries=b"/F 4 /3DA << /A /PO >>",modern=modern,other=b"10 0 R",extra={
                6:core.stream(model(),b"/Type /3D /Subtype /U3D /VA [8 0 R 8 0 R 9 0 R]"),
                9:b"<< /Type /3DView /XN (V0) "+DEFAULT+b" >>",10:note(),11:BLUE})
            a,b,c,d,e=[self.out/f"comment-{modern}-{n}.png" for n in range(5)]
            rows=run(self.source,source,"activate",f"page:{a}","view:1",f"page:{b}",f"paper:{c}",
                     "view:2",f"page:{d}",f"print:{e}")["log"]
            self.assertEqual([len(s["Comments"]) for s in rows],[0,1,1,1,1,1,0,0,0])
            self.assertEqual(rows[-1],rows[-2])
            self.assertFalse(rows[-1]["ChangedComments"])
            for p,rgb in [(a,(0,0,255)),(b,(0,0,255)),(c,(0,255,0)),(d,(255,0,0)),(e,(0,0,255))]:
                with Image.open(p) as im:
                    self.assertEqual(im.getpixel((60,45))[:3],rgb,p)

    def test_artwork_comment_reference_page_and_checksum(self):
        for modern in (False,True):
            def pages(target,digest):
                return validated.artwork(modern=modern,extra={
                    2:b"<< /Type /Pages /Count 2 /Kids [3 0 R 9 0 R] /MediaBox [0 0 120 90] >>",
                    9:page(b"/Resources << >> /Annots [10 0 R]"),10:note(target,digest),11:BLUE})
            valid=pages(b"5 0 R",b"00"*16)
            self.validate(valid)
            result=run(self.source,valid,"activate")["log"][-1]
            self.assertEqual([c["Page"] for c in result["Comments"]],[2])
            self.assertEqual(result["ChangedComments"],[0])
            self.parameter(pages(b"(art)",None),"3DA")
            self.parameter(pages(b"5 0 R",b"FF"*15),"MD5")
            self.assertEqual(run(self.source,pages(b"(art)",None),"activate")["log"][-1]["Comments"],[])
