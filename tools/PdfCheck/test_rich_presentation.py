"""RichMedia window, controls and layer ordering under a deterministic local clock."""
import json
from pathlib import Path
import shutil
import subprocess
import unittest

import test_pdf as core
import test_media_resources as resources
import test_media_validation as validated
from test_movie_events import HOST


LAYERS = r"""
(async () => {
  const events=[], removed=[];
  let n=0;
  URL.createObjectURL=()=>('blob:layer'+ ++n);
  URL.revokeObjectURL=u=>removed.push(u);
  for (const graphic of [ui.paper,ui.snapshot])
    graphic.removeAttribute=()=>{graphic.src='';};
  ui.contextAction.focus=()=>events.push('runtime');
  ui.toggle.click=()=>ui.toggle.onclick();
  ui.frame.clientWidth=240;
  ui.frame.clientHeight=150;
  localPlayer.append("YQ==");
  localPlayer.layer([120,90,20,10,80,60]);
  localPlayer.append("Yg==");
  localPlayer.layer(null);
  localPlayer.append("Yw==");
  localPlayer.load("video/mp4");
  element.onloadedmetadata();
  localPlayer.configure({events:true,begin:0,end:1,rate:1,simple:1,active:1,volume:0.6,
    alternate:false,repeats:1,rotation:0,fit:0,background:[3,17,200],opacity:0});
  events.push(!ui.snapshot.hidden,!ui.paper.hidden,ui.preview.hidden);
  ui.stage.oncontextmenu({preventDefault:()=>events.push("viewer")});
  localPlayer.playerContext();
  ui.stage.oncontextmenu({preventDefault(){}});
  await localPlayer.play();
  events.push(ui.snapshot.hidden,element.paused);
  ui.preview.onclick();
  events.push(ui.snapshot.hidden,element.paused);
  localPlayer.close();
  process.stdout.write(JSON.stringify({events,removed,messages,page:ui.sheet.style,media:ui.stage.style}));
})().catch(err=>{console.error(err);process.exitCode=1;});
"""


class TestRichPresentation(unittest.TestCase):
    setUp=core.TestImport.setUp
    command=resources.TestMediaResources.command
    validate=validated.TestMediaValidation.validate

    @unittest.skipUnless(shutil.which("node"),"local Node runtime")
    def test_rich_media_player_page_snapshot_and_context(self):
        path=Path(__file__).resolve().parents[2]/"src/FreeSlate.Viewer/Resources/pdf-media.html"
        script=path.read_text(encoding="utf-8").split("</script>")[0].rsplit("<script",1)[1].split(">",1)[1]
        run=subprocess.run(["node","-"],input=(HOST+script+LAYERS).encode(),capture_output=True,timeout=20)
        self.assertEqual(run.returncode,0,run.stderr)
        state=json.loads(run.stdout)
        self.assertEqual(state["events"],[True,True,False,"viewer","runtime",True,False,False,True])
        self.assertEqual(state["messages"].count("context"),1)
        self.assertEqual(sorted(state["removed"]),["blob:layer1","blob:layer2","blob:layer3"])
        self.assertEqual(state["media"]["backgroundColor"],"rgba(3,17,200,0)")
        for key,want in {"width":200,"height":150,"left":20,"top":0}.items():
            self.assertAlmostEqual(float(state["page"][key][:-2]),want)
        for key,want in {"width":400/3,"height":100,"left":100/3,"top":50/3}.items():
            self.assertAlmostEqual(float(state["media"][key][:-2]),want)

    def test_rich_media_alignment_offset_and_local_controls(self):
        for lang,h,v,x,y in [(b"en",b"Near",b"Near",12,24),(b"en",b"Center",b"Center",268,141),
                             (b"en",b"Far",b"Far",500,210),(b"ar",b"Center",b"Far",244,210)]:
            settings=(b"/Activation << /Presentation << /Style /Windowed /PassContextClick true "
                      b"/Window << /Position << /HAlign /"+h+b" /VAlign /"+v+
                      b" /HOffset 12 /VOffset 24 >> >> >> >>")
            data=resources.rich(settings,language=lang)
            details=self.command(data,"rich-media","0","deny","bounds:800:450","bounds:120:100")
            layout=details["info"]["Presentation"]
            self.assertTrue(layout["PassContextClick"])
            self.assertFalse(layout["Toolbar"] or layout["NavigationPane"] or layout["Transparent"])
            self.assertEqual(details["log"][1]["value"],resources.window(x,y,288,216))
            self.assertEqual(details["log"][2]["value"],resources.window(0,0,120,100))

    def test_rich_media_relative_asset_name_and_count_bounds(self):
        def named(name):
            token=b"<"+name.hex().encode()+b">"
            return validated.media(other={
                6:b"<< /Assets << /Names ["+token+b" 7 0 R] >> /Configurations [13 0 R] >>",
                7:b"<< /Type /Filespec /F "+token+b" /UF "+token+b" /EF << /F 8 0 R >> >>"})
        for value in (b"a",b"a"*255,b"folder/entry%20number.mp4"):
            self.validate(named(value))
        for value in (b"",b"a"*256,b"./entry.",b"abc%xx",b"a\0b",b"a:b",b"a*b",b'a"b',b"a<b",b"a>b",b"a|b"):
            self.validate(named(value),"media.assetName")
        self.validate(validated.media(other={6:b"<< >>"}),"media.empty")

    def test_rich_media_default_repetition_and_zero_play_count(self):
        for style,expected in [(b"/Subtype /Linear /Speed 2",[2,4,6,2]),
                               (b"/Subtype /Linear /PlayCount 0",[2,2,2,2]),
                               (b"/Subtype /None /PlayCount 3 /Speed 2",[2,2,2,2])]:
            data=resources.rich(b"/Activation << /Animation << "+style+b" >> >>")
            info=self.command(data,"rich-media","0","deny",*[f"time:{t}:2:8" for t in (0,1,2,3)])
            self.assertEqual([x["value"] for x in info["log"][1:]],expected)
