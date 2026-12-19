"""13.6.2. Activation, isolated page output, mandatory AP and 3D registration."""
import unittest
from PIL import Image

import test_pdf as core
import test_validation as checks
from test_artwork import art, run, model
from test_media_validation import AP, artwork
from test_document import page

GEO = (b"/GEO << /Type /Measure /Subtype /GEO /GCS << /Type /GEOGCS /EPSG 4326 >> "
       b"/LPTS [1 2 3  1 2 4] /GPTS [49 7 110  49 7 117] >>")


def pages():
    other=(b"<< /Type /Annot /Subtype /3D /Rect [10 5 110 85] /AP << /N 7 0 R >> "
           b"/3DA << /A /PO /D /PC >> /3DD 6 0 R >>")
    return art(entries=b"/3DA << /A /PO /D /PC >>",extra={
        2:b"<< /Type /Pages /Count 2 /Kids [3 0 R 9 0 R] /MediaBox [0 0 120 90] >>",
        9:page(b"/Resources << >> /Annots [10 0 R]"),10:other})


class TestArtworkOutput(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def test_artwork_pages_single_current_and_shared_visibility(self):
        result=run(self.source,pages(),"open:1","pages:1:1,2","open:0","pages:2:1,2","open:1",
                   "pages:-:","pages:1:1","open:0",allow=True)
        self.assertEqual([s["Active"] for s in result["log"]],
                         [False,False,False,True,False,True,False,False,True])
        self.assertFalse(run(self.source,pages(),"pages:1:1")["log"][-1]["Active"])
        visible=art(entries=b"/3DA << /A /PV /D /PI >>")
        result=run(self.source,visible,"pages:-:1","pages:1:1","pages:-:",allow=True)
        self.assertEqual([s["Active"] for s in result["log"]],[False,True,True,False])
        run(self.source,visible,"pages:1:1,2",allow=True,fail=True)

    def test_artwork_print_uses_isolated_initial_view(self):
        for modern,activation in [(False,b"PO"),(True,b"PV")]:
            source=art(entries=b"/F 4 /3DA << /A /"+activation+b" /AIS /L /Style /Windowed >>",
                       stream=b"/AN << /Subtype /Linear /PC -1 >> /OnInstantiate 9 0 R",modern=modern,
                       data=model(motion=True),extra={9:core.stream(b"never_execute()",b"/Filter /NeverDecode")})
            target=self.out/f"print-{modern}.png"
            result=run(self.source,source,"activate","time:1.2","visible:face:0",f"print:{target}")
            before,after=result["log"][-2:]
            self.assertEqual(before,after)
            self.assertEqual((after["Playing"],after["Time"],after["poses"][-1]["Visible"]),(True,1.2,False))
            with Image.open(target) as im:
                self.assertEqual(im.getpixel((60,45))[:3],(255,0,0))
        for name,entries,extra,activate,expected in [
                ("explicit",b"/F 4",{},["activate"],(0,255,0)),
                ("unsupported",b"/F 4 /3DA << /A /PO >>",
                 {6:core.stream(b"opaque",b"/Subtype /Future")},[],(0,255,0)),
                ("hidden",b"/F 6 /3DA << /A /PO >>",{},[],(255,255,255))]:
            target=self.out/f"{name}.png"
            result=run(self.source,art(entries=entries,extra=extra),*activate,f"print:{target}")
            self.assertEqual(result["log"][-1]["Active"],bool(activate))
            with Image.open(target) as im:
                self.assertEqual(im.getpixel((60,45))[:3],expected)

    def test_artwork_requires_normal_appearance_for_zero_rectangle(self):
        for modern in (False,True):
            def fixture(ap):
                return artwork(extra={5:b"<< /Subtype /3D /Rect [0 0 0 0] /3DD 6 0 R "+ap+b" >>",7:AP},
                               modern=modern)
            self.validate(fixture(b""),"media.normal")
            self.validate(fixture(b"/AP << /N 7 0 R >>"))
            self.validate(fixture(b"/AP << /N << /Idle 7 0 R >> >> /AS /Idle"))
            self.validate(fixture(b"/AP << /N << /Idle 7 0 R >> >> /AS /Other"),"media.normal")

    def test_artwork_presentation_defaults_and_page_underlay(self):
        for modern,style,transparent,corner,center in [
                (False,b"Windowed",True,(255,255,255),(255,0,0)),
                (True,b"Embedded",False,(255,255,255),(255,0,0)),
                (True,b"Embedded",True,(0,0,255),(255,0,0)),
                (True,b"Windowed",True,(0,255,0),(0,255,0))]:
            entries=(b"/3DA << /Style /"+style+b" /Transparent "+(b"true" if transparent else b"false")+
                     b" /Window << /Width << /Default 320 >> >> /TB false /NP true >>")
            source=art(entries=entries,modern=modern,extra={4:core.stream(b"0 0 1 rg 0 0 120 90 re f")})
            target=self.out/f"style-{modern}-{style.decode()}-{transparent}.png"
            result=run(self.source,source,"activate",f"page:{target}")
            layout=result["info"]["Presentation"]
            self.assertEqual((layout["Toolbar"],layout["NavigationPane"]),(False,True))
            self.assertEqual(layout["Window"]["Width"]["Default"],320 if modern else 288)
            with Image.open(target) as im:
                self.assertEqual(im.getpixel((17,12))[:3],corner)
                self.assertEqual(im.getpixel((60,45))[:3],center)

    def test_artwork_reference_preserves_highest_active_state(self):
        reference=b"<< /3DD 6 0 R >>"
        second=(b"<< /Subtype /3D /Rect [1 1 40 40] /AP << /N 7 0 R >> /3DD 9 0 R "
                b"/3DA << /AIS /L /DIS /L >> >>")
        source=art(entries=b"/3DD 9 0 R /3DA << /AIS /I /DIS /U >>",other=b"10 0 R",
                   stream=b"/AN << /Subtype /Linear /PC -1 >>",data=model(motion=True),
                   extra={9:reference,10:second})
        log=run(self.source,source,"activate","open:1","activate","time:1","open:0","open:1",
                "deactivate","open:0","deactivate")["log"]
        self.assertEqual([s["Status"] for s in log],["U","I","I","L","L","L","L","I","I","U"])
        self.assertEqual(log[5]["Time"],1)
        self.assertFalse(log[5]["Playing"])

    def test_artwork_map_keeps_the_z_component(self):
        source=artwork(entries=GEO)
        self.validate(source)
        result=run(self.source,source,"map:1:2:3","map:1:2:4","map:1:2:5")
        first,second,unknown=(s["value"] for s in result["log"][1:])
        self.assertEqual((first["Source"]["Z"],second["Source"]["Z"],unknown),(110,117,None))
        self.assertEqual(first["Method"],"ControlPoint")
        self.assertFalse(result["log"][-1]["Active"])
        direct=b"<< /Subtype /3D /Rect [0 0 60 60] /3DD 6 0 R /AP << /N 7 0 R >> "+GEO+b" >>"
        raw=art(extra={3:page(b"/Resources << >> /Annots ["+direct+b"]")})
        self.assertEqual(run(self.source,raw,"map:1:2:3")["log"][-1]["value"],first)
        self.assertIsNone(run(self.source,art(),"map:1:2:3")["log"][-1]["value"])
