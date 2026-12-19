"""13.6.7. Unit layers, view-local dimension geometry and projection comments."""
import unittest
from PIL import Image

import test_pdf as core
import test_media_validation as validated
from test_artwork import DEFAULT, NORMAL, art, run


def dimension(kind,entries):
    return (b"<< /Type /3DMeasure /Subtype /"+kind+b" /AP [0 0 1] /TY [0 1 0] /C [0 1 0] "
            b"/TS 6 /V 2.45 /P 2 "+(b"" if kind==b"AD3" else b"/U (mm) ")+entries+b" >>")


def marked(markup,more=b""):
    return art((DEFAULT+b" /MA ["+markup+b"]",DEFAULT),entries=more)


def green(path):
    with Image.open(path) as src:
        im=src.convert("RGB")
    return {(x,y) for y in range(im.height) for x in range(im.width)
            # The red model and white background both have equal G and B.
            # Their difference retains subpixel green strokes over either.
            if (rgb:=im.getpixel((x,y)))[1]>rgb[2]+30}


class TestArtworkDimensions(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=validated.TestMediaValidation.validate
    parameter=validated.TestMediaValidation.parameter

    def frame(self,markup,name):
        p=self.out/f"{name}.png"
        result=run(self.source,marked(markup),"activate",f"file:{p}")
        return result["info"]["Views"][0]["Measurements"][0],green(p)

    def test_artwork_measure_creation_user_display_and_unlabelled_scales(self):
        for entries,m,n,label in [
                (b"",1,1,"Model Units"),(b"/TU (in) /TSm 5 /TSn 2",5,2,"in"),
                (b"/TU (in) /TSm 5 /TSn 2 /UU (mm) /USn 1",5,1,"mm"),
                (b"/TU (in) /TSm 5 /TSn 2 /UU (mm) /USm 3 /DSn 5 /DSm 2 /DU (cm)",6,10,"cm"),
                (b"/TSm 4 /USm 6 /DSn 7 /DU (ft)",1,7,"ft"),
                (b"/UU (m) /USn 10 /DSm 2",1,10,"m")]:
            result=run(self.source,art(entries=b"/3DU << "+entries+b" >>"),"distance:20")
            self.assertEqual(result["info"]["Units"],{"Numerator":m,"Denominator":n,"Label":label})
            self.assertAlmostEqual(result["log"][-1]["value"],20*m/n)
        for tag in "TUD":
            for suffix in ("Sm","Sn"):
                key=tag+suffix
                self.parameter(validated.artwork(entries=b"/3DU << /"+key.encode()+b" 2 >>"),key)

    def test_artwork_linear_orientation_uses_plane_normal_and_text_side(self):
        obj=dimension(b"LD3",b"/A1 [-3 -2 3] /A2 [0 -2 3] /TP [1 0 3] /UT ( max) /TRL (Length)")
        m,plain=self.frame(obj,"linear")
        _,skew=self.frame(obj.replace(b"/TY [0 1 0]",b"/TY [2 1 0]"),"skew")
        _,flip=self.frame(obj.replace(b"/TY [0 1 0]",b"/TY [2 -1 0]"),"flip")
        self.assertEqual((m["DisplayLabel"],m["Title"]),("2.45 mm max","Length"))
        self.assertEqual(plain,skew)
        self.assertTrue(any(x>=60 and y<39 for x,y in plain))
        self.assertTrue(any(x>=60 and y>40 for x,y in flip))
        self.assertTrue(all(any((x,y) in plain for y in (39,40)) for x in range(26,58)))
        self.assertTrue({(26,56),(50,56)}<=plain)

    def test_artwork_perpendicular_leaders_and_angular_text(self):
        obj=dimension(b"PD3",b"/A1 [-2 -2 3] /A2 [1 -1 3] /D1 [0 4 0] /TP [-1 1 3]")
        _,perpendicular=self.frame(obj,"perpendicular")
        for x in range(34,58):
            self.assertTrue((x,31) in perpendicular or (x,32) in perpendicular)
        for x in (34,58):
            self.assertTrue(all((x,y) in perpendicular or (x-1,y) in perpendicular for y in range(33,48)))
        angle=dimension(b"AD3",b"/A1 [3 0 3] /A2 [0 3 3] /D1 [1 0 0] /D2 [0 1 0] /TP [0 2 3] "
                              b"/TX [1 0 0] /DR false /UT ( min)")
        m,pixels=self.frame(angle,"angle")
        self.assertEqual(m["DisplayLabel"],"2.45 rad min")
        self.assertTrue(any((x,y) in pixels for x in range(60,63) for y in range(27,30)))
        self.assertTrue({(74,40),(50,16)}<=pixels)

    def test_artwork_radial_arrow_extension_and_arc(self):
        obj=dimension(b"RD3",b"/A1 [0 0 3] /A2 [0 2 3] /TP [3 0 3] /TX [1 0 0] /EL 10")
        m,plain=self.frame(obj,"radius")
        self.assertEqual((m["Radius"],m["DisplayLabel"],m["Extension"]),(True,"R2.45 mm",10))
        self.assertTrue(all((x,39) in plain or (x,40) in plain for x in range(66,84)))
        self.assertFalse(any(x<48 for x,y in plain))
        m,circle=self.frame(obj.replace(b"/EL",b"/R false /SC true /EL"),"diameter")
        self.assertEqual((m["Radius"],m["DisplayLabel"]),(False,"⌀2.45 mm"))
        self.assertTrue(any((x,40) in circle for x in (33,34)))
        arc=obj.replace(b"/EL",b"/SC true /A3 [2 0 3] /A4 [0 2 3] /EL")
        _,quadrant=self.frame(arc,"quadrant")
        self.assertFalse(any(x<48 for x,y in quadrant))
        self.assertTrue(any((x,y) in quadrant for x in range(60,63) for y in range(27,30)))
        outside=arc.replace(b"/TP [3 0 3]",b"/TP [0 -3 3]").replace(b"/SC true",b"/SC false")
        _,continuation=self.frame(outside,"extension")
        self.assertTrue(any((x,y) in continuation for x in range(60,63) for y in range(50,53)))

    def test_artwork_projection_and_note_follow_current_view_and_node(self):
        note=(b"<< /Type /3DMeasure /Subtype /3DC /N1 (face) /A1 [0 0 3] /TP [0 0 3] /TRL (Callout) "
              b"/C [0 1 0] /TS 7 /TB [4 2] /UT (ABCD\\nEFGH) /S 11 0 R >>")
        projection=(b"<< /Type /Annot /Subtype /Projection /Rect [20 20 30 30] /AP << /N 12 0 R >> "
                    b"/Contents (comment) /ExData << /Type /ExData /Subtype /3DM /M3DREF 10 0 R >> >>")
        source=art((DEFAULT+b" /MA [10 0 R]",DEFAULT),other=b"11 0 R",extra={
            10:note,11:projection,12:core.stream(b"0 0 1 rg 0 0 100 80 re f",NORMAL)})
        first,zoom,other,hidden=[self.out/f"note-{i}.png" for i in range(4)]
        output=run(self.source,source,"activate",f"page:{first}","nav:0:0:0:0:0:2",f"page:{zoom}",
                   "view:1",f"page:{other}","view:0","visible:face:0",f"page:{hidden}")
        info=output["info"]["Views"][0]["Measurements"][0]
        self.assertEqual((info["CommentObject"],info["Comment"],info["Rows"],info["Columns"]),(11,"comment",2,4))
        self.assertEqual([len(s["measurements"]) for s in output["log"]],[0,1,1,1,1,0,0,1,0,0])
        self.assertGreater(len(green(first)),10)
        self.assertEqual(green(first),green(zoom))
        self.assertFalse(green(other) or green(hidden))
        for file in (first,zoom,other,hidden):
            with Image.open(file) as im:
                self.assertEqual(im.getpixel((25,65))[:3]==(0,0,255),file in (first,zoom))
