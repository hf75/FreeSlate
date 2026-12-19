"""Rich media activation and inert 13.5 names. No script is evaluated."""
import base64
import json
import math
import subprocess
import unittest
from PIL import Image

import test_pdf as core
import test_document as doc
from test_associated import version2, attachment, spec
from test_layer_usage import FORM
from test_playback import mr, screen, window


IMAGE = core.stream(b"\x00\xff\x00", b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB "
                     b"/BitsPerComponent 8 /Width 1 /Height 1")


def rich(settings=b"", content=b"", extra=None, language=b"en", video=b"media"):
    return version2({
        1:doc.catalog(b"/Lang (" + language + b")"),
        3:doc.page(b"/Resources << >> /Annots [5 0 R]"),
        5:b"<< /Type /Annot /Subtype /RichMedia /Rect [20 20 100 80] /RichMediaContent 6 0 R "
          b"/RichMediaSettings << "+settings+b" >> /AP << /N 21 0 R >> >>",
        6:b"<< /Type /RichMediaContent /Assets << /Names [(a) 7 0 R (b) 9 0 R (s) 11 0 R] >> "
          b"/Configurations [13 0 R 14 0 R] /Views [17 0 R 18 0 R] "+content+b" >>",
        7:spec(b"a",8,b"/UF (a)"), 8:core.stream(video,b"/Type /EmbeddedFile /Subtype /video#2Fmp4"),
        9:spec(b"b",10,b"/UF (b)"), 10:core.stream(b"voice",b"/Type /EmbeddedFile /Subtype /audio#2Fwav"),
        11:spec(b"s",12,b"/UF (s)"),12:core.stream(b"never_execute()",b"/Type /EmbeddedFile "
           b"/Subtype /application#2Fjavascript /Filter /NeverDecode"),
        13:b"<< /Name (mix) /Instances [15 0 R 16 0 R] >>",
        14:b"<< /Name (audio) /Subtype /Sound /Instances [16 0 R] >>",
        15:b"<< /Subtype /Video /Asset 7 0 R >>",
        16:b"<< /Subtype /Sound /Asset 9 0 R >>",
        17:b"<< /XN (Detail) /IN (d) /Snapshot 19 0 R /Params [<< /Instance 15 0 R /Data (state) >> "
           b"<< /Instance 16 0 R /Data 20 0 R >>] >>",
        18:b"<< /XN (Complete) /IN (all) >>", 19:IMAGE,
        20:core.stream(b"\x00\xff\xab"),21:core.stream(b"",FORM), **(extra or {})})


def slides(root=b"../file", resource=None):
    return core.pdf(b"",{1:doc.catalog(b"/Names << /AlternatePresentations << /Names [(Show) 5 0 R] >> >>"),
        5:b"<< /Type /SlideShow /Subtype /Embedded /StartResource ("+root+
          b") /Resources << /Names [(../file) 6 0 R <c3bc> 8 0 R (image) 9 0 R] >> >>",
        6:spec(b"file",7),7:attachment(b"explicitly requested bytes"),
        8:resource or b"<< /Type /Filespec /F (external) >>",9:IMAGE})


class TestMediaResources(unittest.TestCase):
    setUp = core.TestImport.setUp

    def command(self,data,verb,*args,fail=False):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK,verb,self.source,*args],capture_output=True,timeout=30)
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(proc.returncode, 2 if fail else 0, proc.stderr)
        self.assertNotIn(b"never_execute",proc.stdout)
        if not fail and proc.stdout:
            return json.loads(proc.stdout)

    def test_media_form_xobject_implicit_player_and_transformed_box(self):
        data = screen(mr(b"<< /S /MCD /D 10 0 R >>"),
            {10:core.stream(b"1 0 0 rg 10 0 25 10 re f",
                b"/Type /XObject /Subtype /Form /BBox [10 0 35 20] /Matrix [0 1 -2 0 5 10]")})
        plan = self.command(data,"media-plan","0","-")["timeline"]["Plan"]
        self.assertEqual((plan["ContentType"],plan["AssetIndex"]),("application/pdf",0))
        target = self.out / "form.png"
        self.command(data,"media-form","0","0",target)
        with Image.open(target) as canvas:
            self.assertEqual(canvas.size,(40,25))
            self.assertEqual(canvas.getpixel((4,4))[:3],(255,255,255))
            self.assertEqual(canvas.getpixel((34,4))[:3],(255,0,0))

    def test_alternate_resource_utf8_start_and_opaque_key(self):
        path = self.out / "export.bin"
        info, = self.command(slides(),"alternate","0","../file",path)
        self.assertEqual((info["Name"],info["StartResource"]),("Show","../file"))
        self.assertEqual([(i["Name"],i["Local"]) for i in info["Resources"]],
                         [("../file",True),("ü",False),("image",True)])
        self.assertEqual(path.read_bytes(),b"explicitly requested bytes")
        self.command(slides(),"alternate","0","ü",self.out/"absent",fail=True)
        self.command(slides(),"alternate","0","file",self.out/"wrong",fail=True)
        self.assertEqual(set(self.out.iterdir()),{self.source,path})
        self.command(slides(),"alternate","0","image",self.out/"image.png")
        with Image.open(self.out/"image.png") as img:
            self.assertEqual(img.getpixel((0,0))[:3],(0,255,0))

    def test_alternate_missing_type_invalid_name_or_root(self):
        for bad in [slides(b"absent"),slides(resource=b"<< /F (external) >>"),slides().replace(b"c3bc",b"ff00")]:
            self.command(bad,"alternate",fail=True)

    def test_rich_media_inactive_defaults_and_opt_in_page_events(self):
        data = rich(b"/Activation << /Configuration 14 0 R /Condition /PV /View 18 0 R /Scripts [11 0 R] >> "
                    b"/Deactivation << /Condition /PI >>")
        blocked = self.command(data,"rich-media","0","deny","page:0:1")
        self.assertFalse(any(row["Active"] for row in blocked["log"]))
        info = blocked["info"]
        self.assertEqual((info["InitialConfiguration"],info["InitialView"],info["ScriptAssets"]),(1,1,[2]))
        self.assertEqual(info["Configurations"][0]["Subtype"],"Video")
        self.assertEqual([(c["Plan"]["Configuration"],c["Plan"]["AssetIndex"]) for c in blocked["alternatives"]],
                         [(1,1),(0,0),(0,1)])
        allowed = self.command(data,"rich-media","0","allow","page:0:1","page:1:1","page:0:1","page:0:0")
        self.assertEqual([x["Active"] for x in allowed["log"]],[False,True,True,True,False])

    def test_rich_media_view_parameters_save_restore_and_snapshot(self):
        picture = self.out/"snapshot.png"
        data = rich()
        result = self.command(data,"rich-media","0","deny","activate","file:"+str(picture),
                              "save","select:1","restore","state","view:1","restore","off","activate","close")
        logs = result["log"]
        self.assertTrue(logs[1]["ShowSnapshot"])
        with Image.open(picture) as snap:
            self.assertEqual(snap.getpixel((0,0))[:3],(0,255,0))
        first, second = logs[1]["State"]
        self.assertEqual(first["Text"],"state")
        self.assertEqual(base64.b64decode(second["Bytes"]),b"\x00\xff\xab")
        state, = logs[4]["State"]
        self.assertEqual((state["Instance"],state["Bytes"]),(0,second["Bytes"]))
        self.assertEqual(logs[5]["State"],logs[1]["State"])
        self.assertEqual(logs[7]["State"],[])
        self.assertFalse(logs[7]["ShowSnapshot"])
        self.assertEqual([s["Text"] for s in logs[8]["State"]],["a0","b1"])
        self.assertFalse(logs[-1]["Active"])

    def test_rich_media_invalid_selected_state_and_unlisted_asset(self):
        data = rich(extra={20:core.stream(b"never",b"/F (external)"),16:b"<< /Subtype /Sound /Asset 22 0 R >>",
                     22:spec(b"outside",10)})
        options = self.command(data,"rich-media","0","deny")["alternatives"]
        # EC3 #58 permits an instance FileSpec outside the Assets tree.
        self.assertEqual([x["Plan"] is not None for x in options],[True,True,True])
        self.assertEqual([x["Plan"]["AssetIndex"] for x in options],[0,1,1])
        self.command(data,"rich-media","0","deny","activate",fail=True)
        self.command(rich(),"rich-media","0","deny","view:1",fail=True)
        self.command(rich(),"rich-media","0","deny","select:3",fail=True)

    def test_rich_media_window_dimension_limits_and_direction(self):
        params = (b"/Activation << /Presentation << /Style /Windowed /Toolbar true /Transparent true "
                  b"/NavigationPane true /Window << /Width << /Min 80 /Max 220 /Default 300 >> >> >> >>")
        for lang, x in [(b"en",562),(b"ar-SA",18)]:
            result = self.command(rich(params,language=lang),"rich-media","0","deny","bounds:800:450","bounds:70:30")
            presentation = result["info"]["Presentation"]
            self.assertTrue(presentation["Transparent"] and presentation["Toolbar"] and presentation["NavigationPane"])
            self.assertEqual(result["log"][1]["value"],window(x,18,220,216))
            self.assertEqual(result["log"][2]["value"],window(0,0,70,30))

    def test_rich_media_keyframe_animation_styles_and_endpoints(self):
        for style,expected in [(b"Oscillating",[2,6,10,6,2,2]),(b"Linear",[2,4,6,8,10,10]),(b"Unknown",[2]*6)]:
            speed = math.pi/4 if style == b"Oscillating" else 1
            fields = b"/Activation << /Animation << /Subtype /"+style+b" /PlayCount 1 /Speed %.15f >> >>" % speed
            log = self.command(rich(fields),"rich-media","0","deny",*[f"time:{i}:2:10" for i in range(0,12,2)])["log"]
            for row, value in zip(log[1:],expected):
                self.assertAlmostEqual(row["value"],value,places=10)
