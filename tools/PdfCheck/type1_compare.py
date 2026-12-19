"""Compare every glyph of local Type 1 fonts with MuPDF's unhinted FreeType outlines."""
from collections import Counter
import json
from pathlib import Path
import re
import subprocess
import sys
import tempfile
from xml.etree import ElementTree

import freetype
import pymupdf as mu
import reportlab

import test_pdf as core


class Outlines(mu.mupdf.FzPathWalker2):
    def __init__(self):
        super().__init__()
        self.use_virtual_moveto()
        self.use_virtual_lineto()
        self.use_virtual_curveto()
        self.use_virtual_closepath()
        self.commands = []

    def moveto(self,ctx,x,y):
        self.commands.append(("M",x,y))

    def lineto(self,ctx,x,y):
        self.commands.append(("L",x,y))

    def curveto(self,ctx,*args):
        self.commands.append(("C",*args))

    def closepath(self,ctx):
        self.commands.append(("Z",))


def clean(commands):
    """FT inserts a closing line and discards empty contours and duplicate segments."""
    p = start = None
    line = []
    for c in commands+[("Z",)]:
        if c[0] in ("M","Z"):
            if len(line)>1:
                if line[-1][0]=="L" and all(abs(x-y)<0.001 for x,y in zip(p,start)):
                    line.pop()
                if len(line)>1:
                    yield from line
                    yield ("Z",)
            line = []
            if c[0]=="M":
                p = start = c[-2:]
                line.append(c)
        else:
            if c[0]=="L" and all(abs(x-y)<0.001 for x,y in zip(p,c[-2:])):
                continue
            p = c[-2:]
            line.append(c)


def reference(face,gid):
    f = face.this
    name = f.fz_get_glyph_name2(gid)
    width = f.fz_advance_glyph(gid,0)*1000
    matrix = mu.mupdf.FzMatrix(1000,0,0,-1000,0,0)
    path = f.fz_outline_glyph(gid,matrix)
    walker = Outlines()
    if path.m_internal:
        path.fz_walk_path(walker,walker.m_internal)
    return name,width,list(clean(walker.commands))


def document(program,names,extra=b"",label=b"Local",mm=False):
    """Select by Differences. Pairs are kept separate to measure each fallback width from the next origin."""
    page = core.PAGE[:-2] + b" /Resources << /Font << /F 5 0 R >> >> >>"
    encoding = " /".join(names).encode("ascii")
    font = (b"<< /Type /Font /Subtype /"+(b"MMType1" if mm else b"Type1")+b" /BaseFont /"+label+
            b" /FontDescriptor 6 0 R /Encoding << /Differences [0 /"+encoding+b"] >> >>")
    desc = b"<< /Type /FontDescriptor /FontName /"+label+b" /Flags 4 /FontFile 7 0 R >>"
    content = bytearray(b"BT /F 10 Tf\n")
    for i in range(len(names)):
        content.extend(b"1 0 0 1 %d 20 Tm <%02x> Tj 3 Tr <%02x> Tj 0 Tr\n"%(i,i,i))
    return core.pdf(bytes(content)+b"ET",{3:page,5:font,6:desc,7:core.stream(program,extra)})


def render(doc):
    with tempfile.TemporaryDirectory() as work:
        root = Path(work)
        pdf = root/"test.pdf"
        pdf.write_bytes(doc)
        result = subprocess.run([*core.CHECK,"render",pdf,root,"72","1"],capture_output=True,timeout=120)
        if result.returncode:
            raise RuntimeError(result.stderr.decode())
        page = json.loads((root/"page-1.json").read_bytes())
        html = (root/"page-1.html").read_text(encoding="utf-8-sig")
        svg = ElementTree.fromstring(re.search(r"<svg.*</svg>",html,re.S)[0])
        paths = {p.get("id"):p.get("d") for p in svg.findall(".//{*}path")}
        drawn = {}
        for use in svg.findall(".//{*}use"):
            x = float(use.get("transform").split()[4])
            path = paths[use.get("href")[1:]]
            commands = [(op,*map(float,args.split())) for op,args in re.findall(r"([MLCZ])([^MLCZ]*)",path)]
            drawn[round(x)] = list(clean(commands))
        glyphs = page["Glyphs"]
        for i in range(0,len(glyphs),2):
            yield (glyphs[i+1]["X"]-glyphs[i]["X"])*100,drawn.get(i//2,[])


def compare(file):
    face = mu.Font(fontfile=str(file))
    mm = " MM" in face.name
    # The MuPDF advance API returns zero for some MM Type 1 programs.
    # Ask FreeType directly for the unscaled metrics of those faces.
    metrics = freetype.Face(str(file)) if mm else None
    checks = Counter()
    failures = []
    for start in range(0,face.glyph_count,256):
        ref = [reference(face,i) for i in range(start,min(start+256,face.glyph_count))]
        doc = document(file.read_bytes(),[n for n,_,_ in ref],mm=mm)
        for (name,width,contour),(actual,path) in zip(ref,render(doc),strict=True):
            if metrics:
                gid = metrics.get_name_index(name.encode("ascii"))
                assert metrics.get_glyph_name(gid).decode("ascii")==name
                metrics.load_glyph(gid,freetype.FT_LOAD_NO_SCALE | freetype.FT_LOAD_NO_HINTING)
                width = metrics.glyph.advance.x*1000/metrics.units_per_EM
            checks["glyphs"] += 1
            checks["controlPoints"] += sum(len(c)//2 for c in contour)
            checks["maxWidthError"] = max(checks["maxWidthError"],abs(width-actual))
            if abs(width-actual)>1.01:
                failures.append(dict(name=name,kind="width",expected=width,actual=actual))
            if [x[0] for x in path]!=[x[0] for x in contour]:
                failures.append(dict(name=name,kind="operations",expected=len(contour),actual=len(path)))
            else:
                delta = max((abs(a-b) for c,d in zip(contour,path) for a,b in zip(c[1:],d[1:])),default=0)
                checks["maxPointError"] = max(checks["maxPointError"],delta)
                if delta>1.01:
                    failures.append(dict(name=name,kind="point",error=delta))
    return dict(font=file.name,multipleMaster=mm,checks=checks,mismatches=failures)


if __name__=="__main__":
    inputs = [Path(p) for p in sys.argv[2:]] or sorted((Path(reportlab.__file__).parent/"fonts").glob("*.pfb"))
    rows = []
    for p in inputs:
        r = compare(p)
        print(p.name,len(r["mismatches"]),r["checks"],flush=True)
        rows.append(r)
    payload = dict(freetype=freetype.version(),pymupdf=mu.VersionBind,reportLab=reportlab.Version,results=rows)
    Path(sys.argv[1]).write_text(json.dumps(payload,indent=2)+"\n",encoding="utf-8")
    sys.exit(any(r["mismatches"] for r in rows))
