"""PDF 2.0 13.7 including EC3. The host records events and executes no script."""
import base64
import unittest
from PIL import Image

import test_pdf as core
import test_media_resources as resources
import test_media_validation as validated
from test_artwork import DEFAULT, NORMAL, model, run
from test_artwork_output import GEO
from test_associated import spec
from test_document import page

CONTENT=(b"<< /Type /RichMediaContent /Configurations [13 0 R 14 0 R] "
         b"/Assets << /Names [(a) 7 0 R (b) 9 0 R (s) 11 0 R (t) 22 0 R] >> "
         b"/Views [17 0 R 18 0 R] >>")
JS=b"/Type /EmbeddedFile /Subtype /text#2Fjavascript"


def annotation(entries=b""):
    return (b"<< /Type /Annot /Subtype /RichMedia /Rect [20 20 100 80] /RichMediaContent 6 0 R "
            b"/AP << /N 21 0 R >> "+entries+b" >>")


class TestRichRuntime(unittest.TestCase):
    setUp=core.TestImport.setUp
    command=resources.TestMediaResources.command
    validate=validated.TestMediaValidation.validate
    parameter=validated.TestMediaValidation.parameter

    def read(self,raw,*steps,host="deny",fail=False):
        return self.command(raw,"rich-media","0",host,*steps,fail=fail)

    def test_rich_media_units_geospatial_and_configuration_toolbar(self):
        extra={5:annotation(GEO+b" /3DU << /TU (mm) /TSm 10 /DU (m) /DSn 1000 >>"),
               8:core.stream(model(),b"/Type /EmbeddedFile /Subtype /model#2Fu3d"),
               13:b"<< /Name (audio) /Instances [16 0 R] >>",
               14:b"<< /Name (model) /Instances [15 0 R] >>",
               15:b"<< /Subtype /3D /Asset 7 0 R >>",
               17:b"<< /XN (Detail) "+DEFAULT+b" >>"}
        data=validated.media(other=extra)
        self.validate(data)
        info=self.read(data)
        self.assertEqual([x["Plan"]["UserControls"] for x in info["alternatives"]],[False,True])
        self.assertEqual((info["info"]["Activation"],info["info"]["InitialConfiguration"]),("XA",0))
        extra[5]=annotation(GEO+b" /3DU << /TU (mm) /TSm 10 /DU (m) /DSn 1000 >> "
                            b"/RichMediaSettings << /Activation << /Configuration 14 0 R >> >>")
        result=run(self.source,validated.media(other=extra),"distance:100","map:1:2:4")
        self.assertEqual(result["log"][1]["value"],1)
        self.assertEqual(result["log"][2]["value"]["Source"]["Z"],117)
        for entries,key in [(b"/3DU false","3DU"),(b"/3DU << /DSn 0 >>","DSn"),(b"/GEO []","GEO")]:
            self.parameter(validated.media(other={5:annotation(entries)}),key)

    def test_rich_media_unlisted_spec_and_script_membership(self):
        objects={6:b"<< /Configurations [13 0 R] >>",13:b"<< /Instances [15 0 R] >>",
                 15:b"<< /Subtype /Video /Asset 22 0 R >>",22:spec(b"outside",23,b"/UF (outside)"),
                 23:core.stream(b"payload",b"/Type /EmbeddedFile /Subtype /video#2Fmp4")}
        raw=validated.media(other=objects)
        self.validate(raw)
        result=self.read(raw,"activate")
        instance=result["info"]["Configurations"][0]["Instances"][0]
        self.assertEqual((instance["Name"],instance["AssetIndex"]),("outside",0))
        plan=result["alternatives"][0]["Plan"]
        self.assertEqual((plan["AssetIndex"],plan["ContentType"]),(0,"video/mp4"))
        self.assertIsNone(result["info"]["InitialView"])
        external=validated.media(other={**objects,22:b"<< /Type /Filespec /F (external) >>"})
        self.assertIsNone(self.read(external)["alternatives"][0]["Plan"])
        script=b"/Activation << /Scripts [22 0 R] >>"
        alias=validated.media(script,{22:spec(b"alias",12,b"/UF (alias)")})
        self.validate(alias,"media.script")
        self.assertEqual(self.read(alias)["info"]["ScriptAssets"],[None])
        self.read(alias,"activate",host="record",fail=True)

    def test_rich_media_ordered_opt_in_runtime_and_state_copies(self):
        script=b"/Activation << /Scripts [22 0 R 11 0 R 22 0 R] >>"
        raw=validated.media(script,{6:CONTENT,12:core.stream(b"AB",JS),
                                    22:spec(b"t",23,b"/UF (t)"),23:core.stream(b"QRS",JS)})
        self.validate(raw)
        result=self.read(raw,"activate","save","view:1","restore","calls",host="record")
        self.assertEqual(result["log"][-1]["value"],[
            "request/0/0/3","script/0/3","script/1/2","script/2/3","load/15/0/-1","load/16/1/3",
            "save/15/0","save/16/1","load/15/0/-1","load/16/1/1"])
        self.assertEqual(base64.b64decode(result["log"][1]["State"][1]["Bytes"]),b"\0\xff\xab")
        state=result["log"][-1]["State"]
        self.assertEqual((state[0]["Text"],base64.b64decode(state[1]["Bytes"])),("host",b"*"))
        opaque=resources.rich(b"/Activation << /Scripts [11 0 R] >>")
        logs=self.read(opaque,"activate","calls",host="refuse")["log"]
        self.assertEqual(logs[-1]["value"],["request/0/0/1","load/15/0/-1","load/16/1/3"])
        self.read(opaque,"activate",host="record",fail=True)

    def test_rich_media_current_page_and_visibility_edges(self):
        for activation,deactivation,expected in [(b"PO",b"PC",[False,False,True,False,False]),
                                                  (b"PV",b"PI",[False,True,True,True,False])]:
            raw=resources.rich(b"/Activation << /Condition /"+activation+b" >> /Deactivation << /Condition /"+
                               deactivation+b" >>")
            rows=self.read(raw,"pages:-:1","pages:1:1","pages:-:1","pages:-:",host="allow")["log"]
            self.assertEqual([row["Active"] for row in rows],expected)
            self.assertFalse(self.read(raw,"pages:1:1")["log"][-1]["Active"])

    def test_rich_media_backdrop_replaces_only_the_active_appearance(self):
        for rotation in (0,90):
            raw=resources.rich(extra={3:page(b"/Resources << >> /Rotate %d /Annots [5 0 R 22 0 R]"%rotation),
                4:core.stream(b"1 0 0 rg 0 0 120 90 re f"),5:annotation(),
                21:core.stream(b"0 1 0 rg 0 0 100 80 re f",NORMAL),
                22:b"<< /Subtype /Stamp /Rect [1 1 12 12] /AP << /N 23 0 R >> >>",
                23:core.stream(b"0 0 1 rg 0 0 100 80 re f",NORMAL)})
            a,b,c=[self.out/f"rich-{rotation}-{i}.png" for i in range(3)]
            bounds=self.read(raw,f"sheet:{a}",f"back:{b}",f"sheet:{c}")["log"][2]["value"]
            self.assertEqual([bounds[key] for key in ["Left","Top","Width","Height"]],
                             [20,10,80,60] if rotation==0 else [20,20,60,80])
            self.assertEqual(a.read_bytes(),c.read_bytes())
            with Image.open(a) as normal, Image.open(b) as back:
                self.assertEqual(normal.getpixel((40,40))[:3],(0,255,0))
                self.assertEqual(back.getpixel((40,40))[:3],(255,0,0))
                self.assertEqual(back.getpixel((5,85 if rotation==0 else 5))[:3],(0,0,255))
        hidden=resources.rich(extra={5:annotation(b"/F 2")})
        path=self.out/"hidden.png"
        self.assertIsNone(self.read(hidden,f"back:{path}")["log"][-1]["value"])
        self.assertFalse(path.exists())
