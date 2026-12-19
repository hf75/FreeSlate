"""Real local Chromium media controls. Only generated test data and a muted player."""
import argparse
import base64
import html
import json
from pathlib import Path
import re
import subprocess
import tempfile
import time

from test_playback_source import labeled_wave

SCRIPT = r"""
const results = {};
const $ = id => document.getElementById(id);
function check(key,value) { results[key] = !!value; }
function done() {
    localPlayer.close();
    check('closed', !document.querySelector('audio,video,img'));
    document.body.replaceChildren();
    const out=document.createElement('pre');
    out.id = 'results';
    out.style.cssText = 'background:white;color:black;font:10px monospace;white-space:pre-wrap;overflow-wrap:anywhere';
    out.textContent=JSON.stringify(results);
    document.body.append(out);
}
window.onerror = () => { results.error=false; done(); };
window.invokeCSharpAction = message => {
  if (message==='error') { results.load=false; done(); return; }
  const elem=document.querySelector('audio,video,img');
  check('disabled', $('toggle').disabled && !window.forbidden);
  check('blob', elem.src.startsWith('blob:'));
  check('duration', message===('duration:still') || Math.abs(Number(message.slice(9))-1)<0.02);
  const still = elem.tagName==='IMG';
  const options = {begin:.1,end:still ? null : .7, simple:still ? null : .8, active:still ? null : 2,
    volume:.45, rate:1, alternate:true, repeats:2.5, fit:0, rotation:90,background:[50,60,70],opacity:1};
  localPlayer.configure(options);
  check('noAutoplay',still || elem.paused);
  check('configured', $('toggle').disabled===still && $('progress').disabled===still);
  if (still) {
    check('rotation', elem.style.transform==='rotate(90deg)' && elem.naturalWidth===48);
    done();
    return;
  }
  check('volume', Math.abs(elem.volume-.45)<1e-6);
  $('loud').value=0;
  $('loud').dispatchEvent(new Event('input'));
  check('mute',elem.volume===0);
  const at=t=>localPlayer.position(t);
  check('reverse', at(1).reverse && Math.abs(at(1).time-.5)<1e-10);
  check('frozen', at(.74).frozen && at(.74).time===.7);
  check('fraction', at(3).finished && at(3).t===2 && Math.abs(at(3).time-.5)<1e-10);
  localPlayer.seek(.4);
  check('seek',Math.abs(Number($('progress').value)-.4)<1e-8);
  $('stop').click();
  check('stop',elem.paused && $('progress').value==='0');
  if (elem.tagName==='VIDEO') check('video',elem.videoWidth===64 && elem.videoHeight===48);
  localPlayer.play().then(()=>{
    check('play',$('toggle').textContent==='Pause');
    localPlayer.pause();
    check('pause',elem.paused && $('toggle').textContent==='Starten');
    localPlayer.seek(1.1);
    check('seekReverse',Math.abs(Number($('progress').value)-1.1)<1e-8);
    done();
  }).catch(()=>{results.play=false;done();});
};
check('policy',document.querySelector('meta[http-equiv]').content.includes("connect-src 'none'"));
try { localPlayer.load('text/html'); results.deny=false; } catch { results.deny=true; }
@@CHUNKS@@
localPlayer.load('@@TYPE@@');
"""


def sources(work):
    yield "audio/wav", labeled_wave()
    for kind, file, options in [
            ("image/png","image.png",["-frames:v","1","-vf","scale=48:32"]),
            ("video/webm","film.webm",["-c:v","libvpx","-threads","1"]),
            ("video/mp4","film.mp4",["-c:v","libx264","-threads","1"])]:
        path = work/file
        subprocess.run(["ffmpeg","-v","error","-nostdin","-f","lavfi","-i",
                        "testsrc2=s=64x48:r=20:d=1",*options,path], timeout=30, check=True)
        yield kind, path.read_bytes()


def run(browser, work, kind, raw):
    nonce = "9a3287b5508020677ef9048f01734801"
    page = work/"check.html"
    player = Path(__file__).resolve().parents[2]/"src/FreeSlate.Viewer/Resources/pdf-media.html"
    js = SCRIPT.replace("@@TYPE@@",kind).replace("@@CHUNKS@@","\n".join(
        "localPlayer.append('"+base64.b64encode(raw[i:i+1331]).decode()+"');" for i in range(0,len(raw),1331)))
    data = player.read_text(encoding="utf-8").replace("__nonce__",nonce).replace(
        "</body>",'<script>window.forbidden=true</script><script nonce="'+nonce+'">'+js+'</script></body>')
    page.write_text(data,encoding="utf-8")
    printed = work/"status.pdf"
    edge = Path(browser).stem.lower()=="msedge"
    option = [f"--print-to-pdf={printed}","--no-pdf-header-footer"] if edge else ["--dump-dom"]
    argv = [browser,"--headless=new","--no-default-browser-check","--disable-sync","--disable-extensions",
            "--disable-background-networking","--disable-features=msEdgeFirstRunExperience","--no-first-run",
            "--disable-gpu","--mute-audio","--autoplay-policy=no-user-gesture-required","--virtual-time-budget=15000",
            f"--user-data-dir={work/'browser'}",*option,page.as_uri()]
    proc = subprocess.run(argv,capture_output=True,check=True,timeout=60)
    if edge:
        import pymupdf
        for _ in range(120):
            if printed.is_file() and printed.read_bytes().strip().endswith(b"%%EOF"):
                with pymupdf.open(printed) as pdf:
                    text = "".join(p.get_text() for p in pdf).replace("\n","")
                    return json.loads(text)
            time.sleep(.1)
    match = re.search('<pre id="results"[^>]*>(.*?)</pre>',proc.stdout.decode("utf-8"))
    if not match:
        note = re.search(rb'<div id="note".*?>(.*?)</div>',proc.stdout)
        raise ValueError(kind,"No results",note[1] if note else "",proc.stderr[-240:])
    return json.loads(html.unescape(match[1]))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--browser",required=True)
    parser.add_argument("--out",required=True,type=Path)
    args = parser.parse_args()
    outcomes = {}
    with tempfile.TemporaryDirectory(dir=args.out.parent.resolve(),ignore_cleanup_errors=True) as temp:
        for i,(kind,raw) in enumerate(sources(Path(temp))):
            folder = Path(temp)/str(i)
            folder.mkdir()
            try:
                outcomes[kind] = run(args.browser,folder,kind,raw)
            except (ValueError,subprocess.SubprocessError) as error:
                print(kind,str(error)[:250])
                outcomes[kind] = {"completed":False}
    args.out.write_text(json.dumps(outcomes,indent=2)+"\n")
    for kind,results in outcomes.items():
        print(kind,len(results),[n for n,ok in results.items() if not ok])
    return int(any(not item.get("closed") or not all(item.values()) for item in outcomes.values()))


if __name__=="__main__":
    raise SystemExit(main())
