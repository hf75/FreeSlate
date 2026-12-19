"""13.6.4.7. Instance-scoped node state and EC3 Table 323a."""
import base64
import unittest

import test_pdf as core
import test_validation as checks
import test_media_resources as resources
from test_artwork import DEFAULT, model, run
from test_media_validation import artwork, media


def models(mime=b"model#2Fu3d",name=b"face",data=None,selected=13):
    asset=core.stream(model() if data is None else data,b"/Type /EmbeddedFile /Subtype /"+mime)
    return media(b"/Activation << /Configuration %d 0 R >>"%selected,other={
        8:asset,10:asset,13:b"<< /Name (both) /Subtype /3D /Instances [15 0 R 16 0 R] >>",
        14:b"<< /Name (second) /Subtype /3D /Instances [16 0 R] >>",
        15:b"<< /Subtype /3D /Asset 7 0 R >>",16:b"<< /Subtype /3D /Asset 9 0 R >>",
        17:b"<< /XN (model) "+DEFAULT+
           b" /NA [<< /N ("+name+b") /Instance 15 0 R /Data (first) /O .5 >> "
           b"[<< /N ("+name+b") /Instance 16 0 R /Data 20 0 R /O .25 >>]] >>",
        20:core.stream(b"\x01\xff")})


class TestArtworkInstances(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate
    command=resources.TestMediaResources.command

    def test_artwork_node_state_is_scoped_to_the_active_instance(self):
        for selected,expected,opacity in [(13,b"first",.5),(14,b"\x01\xff",.25)]:
            data=models(selected=selected)
            self.validate(data)
            log=run(self.source,data,"activate","node:face","visible:face:0","node:face")["log"]
            self.assertEqual(log[1]["nodes"][0]["Opacity"],opacity)
            self.assertEqual([base64.b64decode(log[i]["value"]) for i in [2,4]],[expected,expected])
            self.assertFalse(log[-1]["poses"][-1]["Visible"])
        states=self.command(models(),"rich-media","0","deny","activate","save","select:1","restore")["log"]
        a,b=states[1]["State"]
        self.assertEqual((a["Node"],a["Text"],a["Instance"]),("face","first",0))
        self.assertEqual((b["Node"],base64.b64decode(b["Bytes"]),b["Instance"]),("face",b"\x01\xff",1))
        second,=states[3]["State"]
        self.assertEqual((second["Instance"],second["Bytes"]),(0,b["Bytes"]))
        self.assertEqual(states[4]["State"],[a,b])

    def test_artwork_step_registration_and_annotation_restrictions(self):
        key=b"00112233-4455-6677-8899-aabbccddeeff"
        for mime,fmt in [(b"step","STEP"),(b"step+xml","STEP-XML"),
                         (b"step+zip","STEP-ZIP"),(b"step-xml+zip","STEP-XML-ZIP")]:
            data=models(b"model#2F"+mime,key,b"opaque")
            self.validate(data)
            info=run(self.source,data,"try")
            self.assertEqual(info["info"]["Format"],fmt)
            self.assertFalse(info["log"][-1]["Active"])
        self.validate(models(b"model#2Fstep",b"caption",b"opaque"),"media.stepIdentifier")
        for mime in (b"model#2Fstep-xml",b"application#2Fprc",b"application#2Fvnd.u3d"):
            self.validate(models(mime,key,b"opaque"),"media.modelMime")
        self.validate(artwork(extra={6:core.stream(b"opaque",b"/Type /3D /Subtype /STEP")}),
                      "media.stepAnnotation")

    def test_artwork_unicode_node_identifier_and_view_render_mode(self):
        label="Fl\u00fcgel"
        key=(b"\xfe\xff"+label.encode("utf-16be")).hex().encode()
        raw=model([(label.encode(),[(-3,-3,3),(0,3,3),(3,-3,3)],[(0,1,2)],(1,0,0))])
        view=DEFAULT+b" /NA [<< /N <"+key+b"> /V false /O .4 /RM << /Subtype /Wireframe >> >>]"
        result=run(self.source,artwork((view,),extra={6:core.stream(raw,b"/Type /3D /Subtype /U3D /VA [8 0 R]")}),
                   "activate","visible:"+label+":1")
        before,after=result["log"][1:]
        self.assertFalse(before["poses"][-1]["Visible"])
        self.assertEqual(after["poses"][-1]["Mode"]["Type"],"Wireframe")
        self.assertTrue(after["poses"][-1]["Visible"])
        self.assertEqual(after["poses"][-1]["Opacity"],.4)
