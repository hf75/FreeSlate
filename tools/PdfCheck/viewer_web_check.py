"""Exercise the actual PDF HTML and viewer layout in a local headless Chromium."""
import argparse
import html
import json
from pathlib import Path
import re
import subprocess
import tempfile
import time

from test_layer_usage import spread
from viewer_fixtures import destinations, interactive
from test_pdf import CHECK

PROBES = """
const api = window.freeSlateViewer, outcomes = [];
function check(name,expected) {
  outcomes.push({name, expected, actual:api.visiblePages()});
}
api.zoom(1);
api.spread(1,false);
window.scrollTo(0,0);
check('facing',[1,2]);
window.scrollTo(0,600);
check('strips',[1,2,3,4]);
api.goTo(3);
check('next pair',[3,4]);
api.spread(0,false);
api.goTo(1);
check('column',[1]);
window.scrollTo(0,600);
check('column strips',[1,2]);
api.spread(2,false);
api.goTo(1);
check('cover',[1]);
api.goTo(2);
check('second and third',[2,3]);
api.zoom(3);
window.scrollTo(0,2750);
check('zoom left',[2]);
window.scrollTo(9999,2750);
check('zoom right',[3]);
api.zoom(1);
api.spread(2,true);
api.goTo(1);
check('rtl spread',[1,2]);
api.zoom(3);
window.scrollTo(0,0);
check('rtl left',[2]);
window.scrollTo(9999,0);
check('rtl right',[1]);
api.zoom(1);
api.spread(1,true);
api.goTo(1);
check('rtl cover',[1]);
api.spread(0,false);
api.goTo(2);
check('restored order',[2]);
const result=document.createElement('pre');
result.id='results';
result.textContent=JSON.stringify(outcomes);
document.body.appendChild(result);
// Edge for Windows may not forward --dump-dom through the launcher.
// A print stylesheet carries the exact same captured JSON in that case.
const print = document.createElement('style');
print.textContent = '@media print {body> :not(#results){display:none!important} body,html,#results{margin:0!important;display:block!important;position:static!important;height:auto!important;overflow:visible!important;width:auto!important}#results{font:10px monospace!important;white-space:pre-wrap!important;overflow-wrap:anywhere!important;color:black!important}}';
document.head.appendChild(print);
"""


DESTINATIONS = """
const api = window.freeSlateViewer, outcomes = [], anchors = document.querySelectorAll('a[data-pdf-view]');
const w=()=>document.documentElement.clientWidth*.75;
const h=()=>document.documentElement.clientHeight*.75;
const click = i => anchors[i].dispatchEvent(new MouseEvent('click',{bubbles:true,cancelable:true}));
function verify(name,n,x,y,z) {
  const box=document.getElementById('page-'+n).getBoundingClientRect();
  const actual = [box.left,box.top,parseFloat(document.querySelector('main').style.zoom)];
  const expected = [-x*z*4/3,-y*z*4/3,z];
  const ok = expected.every((p,i)=>Math.abs(p-actual[i])<(i===2 ? .0001 : 1.1));
  outcomes.push({name,expected:true,actual:ok || {actual,expected}});
}
function full(name,left,top,width,height) {
  const z = Math.min(w()/width,h()/height);
  verify(name,2,left+(width-w()/z)/2,top+(height-h()/z)/2,z);
}
api.navigate({Page:1,Mode:'XYZ',X:44,Y:125,Zoom:1.5});
verify('explicit view',1,44,125,1.5);
click(8);
verify('retained view',1,44,125,1.5);
click(0);
verify('named end',2,1140,770,2.25);
click(1);
full('Fit',0,0,1200,800);
click(2);
verify('FitV',2,120,0,h()/800);
click(3);
verify('FitH',2,0,110,w()/1200);
click(4);
full('FitR',320,180,160,300);
click(5);
full('FitB',200,180,600,400);
click(6);
verify('FitBV',2,120,180,h()/400);
click(7);
verify('FitBH',2,200,110,w()/600);
click(9);
verify('GoTo',1,44,125,1.5);
click(10);
verify('retained y',2,120,125,1.5);
click(11);
verify('retained x',2,120,110,1.5);
api.spread(1,false);
click(0);
verify('spread right margin',2,1140,770,2.25);
api.navigate({Page:2,Mode:'FitR',Rectangle:{Left:320,Top:180,Width:160,Height:300}});
full('bookmark',320,180,160,300);
api.spread(0,false);
api.navigate({Page:1,Mode:'FitR',Rectangle:{Left:0,Top:0,Width:10,Height:300}});
const topz = h()/300;
verify('centre near crop edge',1,(10-w()/topz)/2,0,topz);
api.navigate({Page:2,Mode:'XYZ',Zoom:1.75},[
  {Page:1,Mode:'XYZ',X:44,Y:125,Zoom:1.5},
  {Page:2,Mode:'XYZ',X:1140,Y:770,Zoom:2.25}
]);
verify('fragment keeps named destination',2,1140,770,1.75);
api.navigate({Page:2,Mode:'XYZ',Zoom:1.5},[
  {Page:2,Mode:'FitR',Rectangle:{Left:320,Top:180,Width:160,Height:300}}
]);
const prior = Math.min(w()/160,h()/300);
verify('fragment inherits null axes',2,320+(160-w()/prior)/2,180+(300-h()/prior)/2,1.5);
function fragmentCheck(name,ok) { outcomes.push({name,expected:true,actual:!!ok}); }
const markerPage = document.getElementById('page-2');
const original = markerPage.outerHTML;
const marks = [{Page:2,Box:{Left:6,Top:18,Width:8,Height:24}}, {Page:2,AnnotationIndex:1}];
const pageAreas = [{Index:1,Left:220,Right:230,Top:65,Bottom:80}];
api.controls('marks',[[],pageAreas],false,marks);
const visible = () => [...markerPage.querySelectorAll('.fs-fragment')];
const origin = markerPage.getBoundingClientRect();
const marker = visible()[0].getBoundingClientRect();
fragmentCheck('scaled fragment rectangle',visible().length===2 &&
  Math.abs(marker.left-origin.left-12)<.5 && Math.abs(marker.top-origin.top-36)<.5 &&
  Math.abs(marker.width-16)<.5 && Math.abs(marker.height-48)<.5);
fragmentCheck('non-interactive selection',visible().every(box=>box.getAttribute('aria-hidden')==='true'&&
  getComputedStyle(box).pointerEvents==='none'));
api.redraw('marks',2,original,[]);
fragmentCheck('preserve highlight and hide inactive annotation',visible().length===1);
api.redraw('marks',2,original,pageAreas);
fragmentCheck('redrawn annotation follows activity',visible().length===2);
api.controls('clear',[[],[]]);
fragmentCheck('no selection in new document',visible().length===0);
"""


INTERACTIVE = """
const api = window.freeSlateViewer, outcomes = [], messages = [];
window.invokeCSharpAction = s => messages.push(s);
const page = document.querySelector('section.page');
const key = k => document.dispatchEvent(new KeyboardEvent('keydown',{key:k, bubbles:true,cancelable:true}));
function send(type,x,y) {
  const box=page.getBoundingClientRect();
  const e=new PointerEvent(type,{bubbles:true,cancelable:true,isPrimary:true,pointerId:1,button:0,
    clientX:box.left+x*box.width/300,clientY:box.top+y*box.height/200});
  page.dispatchEvent(e);
}
function input(name,expected) {
  let actual=messages.filter(m=>m.startsWith('pdf-input ')).map(m=>m.slice('pdf-input id '.length).split(' ').slice(0,3).join(' '));
  messages.length=0;
  outcomes.push({name,expected,actual});
}
api.controls('id',AREA_DATA);
api.zoom(1);
send('pointermove',23,23);
send('pointerdown',23,23);
send('pointerup',23,23);
input('inactive corner',[]);
send('pointermove',70,55);
send('pointermove',72,55);
send('pointerdown',72,55);
input('enter and press',['Move 1 0','Press 1 0']);
api.redraw('stale',1,DOWN_DATA,null);
outcomes.push({name:'ignore stale repaint',expected:true,actual:page.innerHTML.includes('#FF0000')});
api.redraw('id',1,DOWN_DATA,null);
outcomes.push({name:'replace page in place',expected:true,actual:page.innerHTML.includes('#0000FF')});
send('pointermove',142,93);
send('pointerup',142,93);
input('outside release',['Move 0 -1','Release 0 -1']);
key('Escape');
key('Tab');
key(' ');
input('widget first',['Blur 0 -1','Focus 1 2','Activate 1 2']);
key('Tab');
key('Enter');
input('focus first text field',['Focus 1 3','Activate 1 3']);
api.zoom(2);
send('pointerdown',63,147);
send('pointerup',63,147);
input('scaled checkbox',['Press 1 2','Release 1 2']);
send('pointerdown',217,26);
send('pointercancel',217,26);
input('pointer cancellation',['Press 1 1','Cancel 0 -1']);
api.controls('view',AREA_DATA,true);
api.goTo(1);
outcomes.push({name:'visible page event',expected:true,actual:messages.includes('pdf-visible view 1 1')});
key('F11');
outcomes.push({name:'presentation command',expected:true,actual:messages.includes('pdf-present')});
"""


def run(browser, work, navigation=False, pointers=False):
    source = work / "generated.pdf"
    source.write_bytes(interactive() if pointers else destinations() if navigation else spread())
    probes = (DESTINATIONS + PROBES[PROBES.index("const result="):]) if navigation else PROBES
    if pointers:
        down = subprocess.run([*CHECK,"render",source,work,"72","1","--areas","1","--input","Press","1","0"],
                              capture_output=True,check=True,timeout=60)
        areas = json.loads(down.stdout)["Areas"]
        painted = (work/"page-1.html").read_text(encoding="utf-8")
        section = painted[painted.index("<section"):painted.rindex("</section>")+10]
        probes = INTERACTIVE.replace("AREA_DATA",json.dumps([areas])).replace("DOWN_DATA",json.dumps(section))
        probes += PROBES[PROBES.index("const result="):]
    subprocess.run([*CHECK,"render",source,work,"72"],capture_output=True,check=True,timeout=60)
    # Use the generated document's stylesheet and the real section boxes.
    pages = [(work/f"page-{n}.html").read_text(encoding="utf-8") for n in range(1,2 if pointers else 3 if navigation else 5)]
    doc = pages[0].split("<section",1)[0]
    doc += "".join(p[p.index("<section"):p.rindex("</section>")+10] for p in pages)
    script = (Path(__file__).resolve().parents[2]/"src/FreeSlate.Viewer/Resources/viewer.js").read_text(encoding="utf8")
    page = work/"check.html"
    page.write_text(doc+"</main><script>"+script+"\n"+probes+"</script></body></html>",encoding="utf8")
    printed = work/"outcome.pdf"
    use_print = Path(browser).stem.lower() == "msedge"
    option = [f"--print-to-pdf={printed}", "--no-pdf-header-footer"] if use_print else ["--dump-dom"]
    command = [browser,"--headless=new","--no-default-browser-check","--disable-sync","--disable-features=msEdgeFirstRunExperience","--disable-extensions","--no-first-run","--disable-background-networking",
               "--disable-gpu","--force-device-scale-factor=1","--window-size=1220,680",
               f"--user-data-dir={work/'browser'}",*option,page.as_uri()]
    result = subprocess.run(command,capture_output=True,check=True,timeout=60)
    if use_print:
        import pymupdf
        for _ in range(100):
            if printed.is_file() and printed.read_bytes().strip().endswith(b"%%EOF"):
                with pymupdf.open(printed) as pdf:
                    return json.loads("".join(p.get_text() for p in pdf).replace("\n",""))
            time.sleep(0.1)
    content = result.stdout.decode("utf8")
    data = re.search('<pre id="results">(.*?)</pre>',content)
    if not data:
        title = re.search(r"<title>(.*?)</title>",content)
        raise RuntimeError("The PDF page did not return results",len(content),title[1][:80] if title else None,
                           result.stderr.decode("utf8",errors="replace")[-280:])
    return json.loads(html.unescape(data[1]))


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--browser",required=True)
    cli.add_argument("--out",type=Path,required=True)
    args = cli.parse_args()
    with tempfile.TemporaryDirectory(dir=args.out.parent.resolve(),ignore_cleanup_errors=True) as temp:
        states = run(args.browser,Path(temp))
    with tempfile.TemporaryDirectory(dir=args.out.parent.resolve(),ignore_cleanup_errors=True) as temp:
        states.extend(run(args.browser,Path(temp),navigation=True))
    with tempfile.TemporaryDirectory(dir=args.out.parent.resolve(),ignore_cleanup_errors=True) as temp:
        states.extend(run(args.browser,Path(temp),pointers=True))
    args.out.write_text(json.dumps(states,indent=2)+"\n", encoding="utf-8")
    if not states or len(states) != PROBES.count("check('")+DESTINATIONS.count("verify('")+DESTINATIONS.count("full('")+INTERACTIVE.count("input('")+DESTINATIONS.count("fragmentCheck('")+4:
        raise RuntimeError("Missing or incomplete browser test results")
    errors = [s for s in states if s["expected"] != s["actual"]]
    print(len(states)-len(errors),"of",len(states),"passed",errors)
    raise SystemExit(int(bool(errors)))
