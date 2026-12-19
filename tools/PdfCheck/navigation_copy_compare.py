"""Independent coordinate, ownership and local destination checks for static PDF copies."""
import argparse
from collections import Counter
import itertools
from importlib.metadata import version
import json
import math
from pathlib import Path
import subprocess
import tempfile

import pypdf
from pypdf.generic import NullObject
import pymupdf as mu

import test_pdf as core
import test_navigation_copy as fixture
from navigation_audit import inspect_navigation,require


def targets():
    yield ("Fit",)
    yield ("FitB",)
    for left,top,zoom in itertools.product((None,-1.625,44.375),(None,2.25,79.125),(None,0,1.0625)):
        yield "XYZ",left,top,zoom
    for mode in ("FitH","FitBH","FitV","FitBV"):
        for coordinate in (None,0,80.125):
            yield mode,coordinate
    yield "FitR",-8,1,65,21.5
    yield "FitR",91.625,81.125,7,-4


VIEWS = tuple(targets())
RECT = (15,12,39,33)
QUAD = ((15,13),(37,12),(39,30),(19,33))
PAPER = (-16.625,-10.25,134.25,121.75)
CROP = (-10.125,-14.5,124.25,104.125)
VISIBLE = (-10.125,-10.25,124.25,104.125)
STYLES = [0,8,16,24]


def nums(numbers):
    return b" ".join(b"null" if x is None else str(x).encode("ascii") for x in numbers)


def array(page,view):
    return b"[%d 0 R /"%page+view[0].encode("ascii")+b" "+nums(view[1:])+b"]"


def generate(unit,modern):
    page_ids = [3,5,6,7]
    pairs = []
    items = []
    objects = {2:fixture.pages(page_ids)}
    n = 0
    for a,page in enumerate(page_ids):
        children = []
        for b,target in enumerate(page_ids):
            for j,view in enumerate(VIEWS):
                key = b"(K%04d)"%n
                dest = array(target,view)
                pairs.append(key+b" "+dest)
                command = (b"/Dest "+dest,b"/Dest "+key,
                           b"/A << /S /GoTo /D "+dest+b" /Next << /S /JavaScript /JS (DO_NOT_EXPORT) >> >>",
                           b"/A << /S /GoTo /D "+key+b" >>")[n%4]
                flags = STYLES[(j+a+b)%4]
                more = b"/P %d 0 R /F %d /QuadPoints ["%(page,flags)+nums(x for p in QUAD for x in p)+b"]"
                children.append(fixture.link(command,more,nums(RECT)))
                items.append((a,b,view,flags))
                n += 1
        paper = b"/MediaBox ["+nums(PAPER)+b"] /CropBox ["+nums(CROP)+b"] /UserUnit "+nums([unit])
        objects[page] = fixture.leaf(*children,more=paper+b" /Rotate %d"%(a*90))
    objects[1] = fixture.doc.catalog(b"/Names << /Dests << /Names ["+b" ".join(pairs)+
                                       b"] >> >> /Outlines 8 0 R")
    objects[8] = b"<< /Type /Outlines /First 9 0 R /Last %d 0 R >>"%(8+n)
    for idx,(_,_,view,_) in enumerate(items):
        prev = b" /Prev %d 0 R"%(8+idx) if idx else b""
        after = b" /Next %d 0 R"%(10+idx) if idx+1<n else b""
        objects[9+idx] = b"<< /Title (K%04d) /Dest (K%04d) /Parent 8 0 R"%(idx,idx)+prev+after+b" >>"
    return fixture.as_pdf(objects,modern),items


def to_pdf(page,rotation,unit,x,y):
    # This is the physical rotation about the cropped sheet. Measure all
    # lengths from the new media box, including fractional grid padding.
    left,bottom,right,top = VISIBLE
    ax,ay = float(page.mediabox.left),float(page.mediabox.bottom)
    scale = unit/float(page.get("/UserUnit",1))
    def coord(origin,number,base,direction):
        return None if number is None else origin+direction*scale*(number-base)
    if rotation==0:
        return coord(ax,x,left,1),coord(ay,y,bottom,1)
    if rotation==1:
        return coord(ax,y,bottom,1),coord(ay,x,right,-1)
    if rotation==2:
        return coord(ax,x,right,-1),coord(ay,y,top,-1)
    return coord(ax,y,top,-1),coord(ay,x,left,1)


def parameters(page,rotation,unit,view):
    mode,*args = view
    project = lambda x,y: to_pdf(page,rotation,unit,x,y)
    if mode in ("Fit","FitB"):
        return mode,
    if mode=="XYZ":
        return mode,*project(*args[:2]),args[2]
    if mode=="FitR":
        points = [project(x,y) for x in args[::2] for y in args[1::2]]
        xs,ys = zip(*points)
        return mode,min(xs),min(ys),max(xs),max(ys)
    horizontal = mode.endswith("H")
    point = project(None,args[0]) if horizontal else project(args[0],None)
    output = "H" if horizontal != bool(rotation%2) else "V"
    return mode[:-1]+output,point[int(output=="H")]


def delta(a,b):
    if a is None:
        require(isinstance(b,NullObject),"missing null")
        return 0
    return abs(float(a)-float(b))

def validate(path,order,unit,items):
    read = pypdf.PdfReader(path,strict=True)
    stats = Counter(inspect_navigation(read))
    ids = {source:page for source,page in zip(order,read.pages,strict=True)}
    require(len(ids)==len(order),"page count")
    selected = {i:f for i,f in enumerate(items) if f[1] in ids}
    named = {}
    def names(node):
        row = node.get("/Names",[])
        named.update((key,ref.get_object()) for key,ref in zip(row[::2],row[1::2],strict=True))
        for child in node.get("/Kids",[]):
            names(child.get_object())
    names(read.root_object["/Names"]["/Dests"])
    require(len(named)==len(selected),"unexpected number of named destinations")
    outline = read.root_object["/Outlines"]["/First"]
    worst = 0

    def check(view,b,target):
        nonlocal worst
        page = ids[b]
        require(view[0]==page.indirect_reference,"incorrect target")
        desired = parameters(page,b,unit,target)
        require(view[1]=="/"+desired[0] and len(view)==len(desired)+1,"wrong mode or arity")
        for a,v in zip(desired[1:],view[2:],strict=True):
            worst = max(worst,delta(a,v))
            stats["parameters"] += 1
        stats["destinations"] += 1

    for i,(_,b,target,_) in selected.items():
        name = f"K{i:04d}"
        require(outline["/Title"]==name,"outline order")
        check(outline["/Dest"],b,target)
        check(named[name],b,target)
        outline = outline["/Next"] if "/Next" in outline else None
    require(outline is None,"too many bookmarks")
    for a,page in ids.items():
        indexes = [i for i in selected if items[i][0]==a]
        links = [r.get_object() for r in page["/Annots"]]
        for i,link in zip(indexes,links,strict=True):
            _,b,view,flags = selected[i]
            check(link["/Dest"],b,view)
            def transform(x,y):
                if not flags&16:
                    return to_pdf(page,a,unit,x,y)
                px,py = to_pdf(page,a,unit,RECT[0],RECT[3])
                ratio = unit/float(page.get("/UserUnit",1))
                return px+ratio*(x-RECT[0]),py+ratio*(y-RECT[3])
            corners = [transform(x,y) for x in RECT[::2] for y in RECT[1::2]]
            xs,ys = zip(*corners)
            bounds = [min(xs),min(ys),max(xs),max(ys)]
            points = [v for x,y in QUAD for v in transform(x,y)]
            for row,field in [(bounds,"/Rect"),(points,"/QuadPoints")]:
                worst = max(worst,max(delta(x,y) for x,y in zip(row,link[field],strict=True)))
                stats["activationCoordinates"] += len(row)

    with mu.open(path) as check_doc:
        require(not check_doc.is_repaired,"MuPDF recovered the file")
        toc = check_doc.get_toc()
        require(len(toc)==len(selected),"MuPDF outline count")
        for row,(i,(_,b,_,_)) in zip(toc,selected.items(),strict=True):
            require(row==[1,f"K{i:04d}",order.index(b)+1],"MuPDF outline target")
            stats["muOutlines"] += 1
        for a,page in zip(order,check_doc,strict=True):
            links = page.get_links()
            targets = [order.index(b) for src,b,_,_ in selected.values() if src==a]
            require(len(links)==len(targets),"MuPDF link count")
            for link,target in zip(links,targets,strict=True):
                require(link.get("page")==target,"MuPDF link target")
                stats["muLinks"] += 1
    require(worst<=1e-7,f"coordinate mismatch {worst:.9f}")
    return stats,worst


def compare(work,units):
    log = []
    counts = Counter()
    for unit,modern in itertools.product(units,(False,True)):
        source,items = generate(unit,modern)
        input_file = work/"source.pdf"
        input_file.write_bytes(source)
        for out20,order in itertools.product((False,True),((2,0,3,1),(3,0),(2,))):
            path = work/f"copy-{len(log)}.pdf"
            args = [*core.CHECK,"static-copy",input_file,path,"--navigation",
                    "--pages",",".join(str(x+1) for x in order)]
            if out20:
                args.append("--pdf20")
            res = subprocess.run(args,capture_output=True,timeout=120)
            require(res.returncode==0,res.stderr[:170])
            require(input_file.read_bytes()==source,"source changed")
            audit = subprocess.run([*core.CHECK,"validate",path],capture_output=True,timeout=120)
            require(audit.returncode==0,audit.stdout[:440])
            summary = json.loads(audit.stdout)
            require(summary["Completed"] and not summary["Recovered"],"incomplete copy")
            stats,error = validate(path,order,unit,items)
            counts.update(stats)
            log.append(dict(unit=unit,input20=modern,output20=out20,order=[i+1 for i in order],
                            counts=stats,maxError=error))
            print(len(log),unit,modern,out20,order,error,flush=True)
    return dict(pypdf=version("pypdf"),pymupdf=version("pymupdf"),counts=counts,details=log,
                maxError=max(row["maxError"] for row in log))


if __name__=="__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path,required=True)
    cli.add_argument("--units",type=float,nargs="+",default=[.25,1.375,192])
    args = cli.parse_args()
    with tempfile.TemporaryDirectory() as work:
        result = compare(Path(work),args.units)
    args.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    print(len(result["details"]),result["counts"],result["maxError"])
