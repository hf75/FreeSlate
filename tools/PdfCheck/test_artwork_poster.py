"""13.6.2. Generate original inactive 3D appearances for screen and print."""
import unittest
from PIL import Image

import test_pdf as core
import test_validation as checks
from test_artwork import DEFAULT, NORMAL, art as scene, model, run
from test_document import catalog, page


def art(*args,extra=None,**kwargs):
    # PDF 2.0 requires local resources on the form XObject.
    items={7:core.stream(b"0 1 0 rg 0 0 100 80 re f",NORMAL+b" /Resources << >>")}
    return scene(*args,extra={**items,**(extra or {})},**kwargs)


class TestArtworkPoster(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def poster(self,source,*steps,mode="replace",low=72,high=216,fail=False):
        target=self.out/f"poster-{len(list(self.out.glob('poster-*.pdf')))}.pdf"
        result=run(self.source,source,*steps,f"poster:{mode}:{low}:{high}:{target}",fail=fail)
        if fail:
            self.assertFalse(target.exists())
            return
        saved=target.read_bytes()
        self.assertTrue(saved.startswith(source))
        self.assertIn(b"/Prev",saved[len(source):])
        return saved,result["log"]

    def test_artwork_poster_resolution_events_and_session_isolation(self):
        for modern in (False,True):
            source=art(entries=b"/F 4 /3DA << /AIS /L >>",modern=modern,
                       data=model(motion=True),stream=b"/AN << /Subtype /Linear /PC -1 >>")
            saved,log=self.poster(source,"activate","time:1.2","visible:face:0")
            self.assertEqual(log[-2],log[-1])
            self.assertEqual((log[-1]["Time"],log[-1]["poses"][-1]["Visible"]),(1.2,False))
            self.validate(saved)
            self.assertEqual(self.report["RevisionCount"],2)
            target=self.out/f"first-{modern}.png"
            steps=["dimensions:0:"+v for v in ("View:1","View:1.49","View:1.5","View:8","Print:1","Export:1","View:1")]
            result=run(self.source,saved,*steps,f"page:{target}")
            low,high=[[100,80]],[[300,240]]
            self.assertEqual([s["value"] for s in result["log"][1:-1]],[low,low,high,high,high,high,low])
            self.assertFalse(result["log"][-1]["Active"])
            with Image.open(target) as im:
                self.assertEqual(im.getpixel((60,45))[:3],(255,0,0))

    def test_artwork_poster_preserve_existing_states_and_layers(self):
        layers=(b"/OCProperties << /OCGs [9 0 R] /D << /OFF [9 0 R] /Order [9 0 R] >> "
                b"/Configs [<< /Name (Custom) /BaseState /OFF /ON [9 0 R] >>] >>")
        owner=(b"<< /Type /Annot /Subtype /3D /Rect [10 5 110 85] /F 4 /3DD 6 0 R "
               b"/AP << /N 7 0 R /R 7 0 R /D 7 0 R >> >>")
        source=art(extra={1:catalog(layers),3:page(b"/Resources << >> /UserUnit 2 /Annots [5 0 R]"),
                          5:owner,9:b"<< /Type /OCG /Name (Author) >>"})
        self.poster(source,mode="keep",fail=True)
        saved,_=self.poster(source)
        self.validate(saved)
        added=saved[len(source):]
        for token in (b"/R 7 0 R",b"/D 7 0 R",b"/Locked",b"/Order"):
            self.assertIn(token,added)
        self.assertIn(b"/Original 7 0 R",added)
        self.assertIn(b"/AS /Poster1",added)
        named=owner.replace(b"/AP << /N 7 0 R /R 7 0 R",
                            b"/AS /Idle /AP << /N << /Idle 7 0 R /Poster1 7 0 R >> /R << /Idle 7 0 R >>")
        named_source=art(extra={5:named})
        named_copy,_=self.poster(named_source)
        self.validate(named_copy)
        self.assertIn(b"/AS /Poster2",named_copy[len(named_source):])
        self.assertIn(b"/Poster2 7 0 R",named_copy[len(named_source):])
        result=run(self.source,saved,"dimensions:1:View:1","dimensions:1:Print:1","dimensions:0:View:1")
        self.assertEqual([s["value"] for s in result["log"][1:]],[[[200,160]],[[600,480]],[[200,160]]])

    def test_artwork_poster_transparent_model_and_complete_scene(self):
        for overlay in (False,True):
            view=DEFAULT+(b" /O 9 0 R" if overlay else b"")
            extra={4:core.stream(b"0 0 1 rg 0 0 120 90 re f")}
            if overlay:
                extra[9]=core.stream(b"0 1 0 rg -1 -1 2 2 re f",b"/Type /XObject /Subtype /Form /BBox [-1 -1 1 1] /Resources << >>")
            source=art((view,),entries=b"/3DA << /Transparent true >>",extra=extra)
            if overlay:
                self.poster(source,fail=True)
            saved,_=self.poster(source,mode="scene" if overlay else "replace")
            self.validate(saved)
            self.assertEqual(saved[len(source):].count(b"/SMask"),2)
            target=self.out/f"trans-{overlay}.png"
            run(self.source,saved,f"page:{target}")
            with Image.open(target) as im:
                self.assertEqual(im.getpixel((11,6))[:3],(0,0,255))
                self.assertEqual(im.getpixel((60,45))[:3],(0,255,0) if overlay else (255,0,0))

    def test_artwork_poster_classic_translucent_face_is_composited_over_view_background(self):
        view=DEFAULT+b" /RM << /Subtype /Transparent /O .5 >>"
        source=art((view,),modern=False,extra={4:core.stream(b"0 0 1 rg 0 0 120 90 re f")})
        saved,_=self.poster(source)
        self.validate(saved)
        self.assertNotIn(b"/SMask",saved[len(source):])
        target=self.out/"opaque.png"
        run(self.source,saved,f"page:{target}")
        with Image.open(target) as im:
            self.assertEqual(im.getpixel((11,6))[:3],(255,255,255))
            self.assertEqual(im.getpixel((60,45))[:3],(255,128,128))

    def test_artwork_poster_local_decode_and_failure_boundaries(self):
        source=art(stream=b"/OnInstantiate 9 0 R",extra={9:core.stream(b"never_execute()",b"/Filter /NeverDecode")})
        saved,_=self.poster(source)
        self.assertNotIn(b"never_execute",saved[len(source):])
        for kw in (dict(mode="cancel"),dict(mode="bad"),dict(low=0),dict(low=216),dict(high=9600)):
            self.poster(source,fail=True,**kw)
        self.poster(art(data=b"malformed"),fail=True)
        signed=art(extra={1:catalog(b"/AcroForm << /Fields [] /SigFlags 1 >>")})
        self.poster(signed,fail=True)
        direct=b"<< /Type /Annot /Subtype /3D /Rect [10 5 110 85] /3DD 6 0 R >>"
        repair=art(extra={3:page(b"/Resources << >> /Annots ["+direct+b"]"),5:b"null"})
        saved,_=self.poster(repair,mode="keep")
        self.validate(saved)
        self.assertEqual(run(self.source,saved,"dimensions:0:View:1")["log"][-1]["value"],[[100,80]])
