"""Static local player with a controlled platform clock. No browser or device."""
from pathlib import Path
import json
import shutil
import subprocess
import unittest


HOST = r"""
const messages=[], ui={};
globalThis.window=globalThis;
let element, current=0, next;
globalThis.performance={now:()=>current};
globalThis.invokeCSharpAction=x=>messages.push(x);
globalThis.addEventListener=()=>{};
globalThis.cancelAnimationFrame=()=>{ next=null; };
globalThis.requestAnimationFrame=f=>{ next=f; return 1; };
globalThis.document={
  addEventListener(){},
  getElementById(k) { return ui[k]??= {style:{},clientWidth:90,clientHeight:50,appendChild(){}}; },
  createElement() {
    return element={style:{}, duration:1, paused:true, videoWidth:180, videoHeight:80,
      async play(){this.paused=false;}, pause(){this.paused=true;}, load(){},
      removeAttribute(){},remove(){this.gone=true;}};
  }
};
globalThis.URL={createObjectURL:()=>"blob:fixture", revokeObjectURL(){}};
globalThis.Blob=class{};
"""


PROBE = r"""
(async () => {
  localPlayer.load("video/mp4");
  element.onloadedmetadata();
  localPlayer.configure({events:true,begin:0,end:1,rate:1,simple:1,active:1,volume:0.6,
    alternate:false,repeats:1,rotation:90,fit:3,background:[3,17,200],opacity:0.7});
  const idle=element.paused;
  await localPlayer.play();
  current=300;
  next();
  localPlayer.pause();
  current=4000;
  await localPlayer.play();
  current=4900;
  next();
  const stopped=element.paused;
  await localPlayer.play();
  ui.stop.onclick();
  localPlayer.close();
  process.stdout.write(JSON.stringify({messages,idle,stopped,removed:element.gone,
    settings:[ui.stage.style.overflow,ui.stage.style.backgroundColor,element.style.transform]}));
})().catch(err=>{console.error(err);process.exitCode=1;});
"""


class TestMovieEvents(unittest.TestCase):
    @unittest.skipUnless(shutil.which("node"),"local Node runtime")
    def test_explicit_start_and_playback_events(self):
        path=Path(__file__).resolve().parents[2]/"src/FreeSlate.Viewer/Resources/pdf-media.html"
        script=path.read_text(encoding="utf-8").split("</script>")[0].rsplit("<script",1)[1].split(">",1)[1]
        run=subprocess.run(["node","-"],input=(HOST+script+PROBE).encode(),capture_output=True,timeout=20)
        self.assertEqual(run.returncode,0,run.stderr)
        result=json.loads(run.stdout)
        self.assertTrue(result["idle"] and result["stopped"] and result["removed"])
        self.assertEqual(result["settings"],["auto","rgba(3,17,200,0.7)","rotate(90deg)"])
        self.assertEqual(result["messages"],["duration:1","playing","playing","ended","playing","stopped"])
