"""13.6.3. Resources, fallback, animation and reference dictionaries."""
from base64 import b64decode
import math
import unittest
from PIL import Image

import test_pdf as core
import test_validation as checks
from test_associated import attachment, spec
from test_artwork import art, run, model
from test_media_validation import artwork


def resources(modern,key=b"<FEFF00E4>"):
    branch=b"/Resources << /Names [(../shade) 9 0 R (external) 10 0 R (vector) [1 0 0] "+key+b" 11 0 R] >>"
    return artwork(stream=branch+b" /OnInstantiate 13 0 R",modern=modern,
                   extra={9:core.stream(b"local"),10:b"<< /Type /Filespec /F (unavailable) >>",
                          11:spec(b"embedded",12),12:attachment(b"bytes"),
                          13:core.stream(b"never_execute()")})


class TestArtworkStreams(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def test_artwork_resources_text_keys_and_deprecation(self):
        for modern in (False,True):
            source=resources(modern)
            self.validate(source)
            self.assertEqual("ArtworkResources" in {i["Code"] for i in self.report["PortabilityAdvice"]},modern)
            result=run(self.source,source,"resource:../shade","resource:\u00e4","activate")
            self.assertEqual(result["info"]["ResourceNames"],["../shade","external","vector","\u00e4"])
            self.assertEqual([(r["Type"],r["Local"]) for r in result["info"]["Resources"]],
                             [("Stream",True),("Filespec",False),("Array",False),("Filespec",True)])
            self.assertTrue(result["info"]["HasScript"])
            self.assertEqual([b64decode(row["value"]) for row in result["log"][1:3]],[b"local",b"bytes"])
            self.assertFalse(result["log"][2]["Active"])
            self.assertTrue(result["log"][3]["Active"])
            self.validate(resources(modern,b"<FEFFD800>"),"TextEncoding")
        for key in ["external","vector","../Shade"]:
            run(self.source,source,"resource:"+key,fail=True)

    def test_artwork_unsupported_activation_keeps_normal_appearance(self):
        for modern in (False,True):
            source=art(entries=b"/3DA << /A /PO >>",modern=modern,
                       extra={6:core.stream(model(),b"/Type /3D /Subtype /Future")})
            fallback=self.out/f"normal-{modern}.png"
            result=run(self.source,source,"pages:1:1","try",f"page:{fallback}",allow=True)
            self.assertFalse(result["log"][2]["value"])
            self.assertTrue(all(not s["Active"] and s["Status"]=="U" for s in result["log"]))
            with Image.open(fallback) as image:
                self.assertEqual(image.getpixel((60,45))[:3],(0,255,0))

    def test_artwork_animation_styles_and_repeat_count(self):
        def sample(style,*times):
            source=art(stream=b"/AN << /Type /3DAnimationStyle "+style+b" >>",data=model(motion=True))
            return run(self.source,source,"activate",*(f"time:{t}" for t in times))
        for style in [b"",b"/Subtype /Future /PC 2 /TM 2",b"/Subtype /None /PC -1 /TM 4",
                      b"/Subtype /Linear",b"/Subtype /Linear /PC 0"]:
            result=sample(style,1)
            self.assertEqual((result["log"][-1]["Time"],result["log"][-1]["Status"]),(0,"I"))
        linear=sample(b"/Subtype /Linear /PC -2 /TM 2",.25,1,1.25,9.5)["log"]
        self.assertEqual([(r["Status"],r["Time"]) for r in linear[2:]],[("L",t) for t in (.5,0,.5,1)])
        wave=sample(b"/Subtype /Oscillating /PC 1 /TM 2",math.pi/4,math.pi/2,math.pi,8)["log"]
        for entry,expected in zip(wave[2:],[1,2,0,0]):
            self.assertAlmostEqual(entry["Time"],expected)
        self.assertEqual([r["Status"] for r in wave[2:]],["L","L","I","I"])
        for bad in (b"/PC 1.0",b"/TM 0",b"/Type /Wrong"):
            self.validate(artwork(stream=b"/AN << /Subtype /Linear "+bad+b" >>"),"media.parameter")

    def test_artwork_reference_requires_a_stream(self):
        for modern in (False,True):
            good=artwork(entries=b"/3DD 9 0 R",modern=modern,extra={9:b"<< /Type /3DRef /3DD 6 0 R >>"})
            self.validate(good)
            self.assertEqual(run(self.source,good,"activate")["info"]["Reference"],9)
            for bad in (b"/Type /Other /3DD 6 0 R",b"/3DD 9 0 R",b"/3DD << >>",b"/3DD (external)"):
                self.validate(artwork(entries=b"/3DD 9 0 R",modern=modern,
                                      extra={9:b"<< "+bad+b" >>"}),"media.parameter")
