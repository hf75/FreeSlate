"""Independent reader checks of page comments, form slots and raster geometry.

Generate both editions from scratch. Use the original zero-based Annots
positions reported through pypdf and cross-check relationship edges in
MuPDF. This script reads no user documents.
"""
from collections import Counter, defaultdict
from io import BytesIO
import argparse
import json
from pathlib import Path
import random
import subprocess
import tempfile

import pymupdf as mu
import pypdf
from PIL import Image

import test_pdf as core
from test_document import page
from test_annotation_validation import annot
from test_validation import base


def require(ok,where):
    if not ok:
        raise ValueError(where)


def native(*args):
    call = subprocess.run([*core.CHECK,*map(str,args)],capture_output=True,timeout=60)
    if call.returncode:
        raise ValueError((str(args[0]),call.returncode,call.stderr[:400]))
    return json.loads(call.stdout)


def ref(n):
    return b"%d 0 R"%n


def graph(modern,seed):
    # A primary, a subgroup of two shapes with ignored contents, its
    # own popup, two users' review chains, replies and a cross-link to
    # the first subordinate. Flatten only after shuffling Annots.
    items={}
    for j in range(32):
        i=5+len(items)
        tag=("thread%03d"%j).encode()
        main=annot(data=b"/Contents ("+tag+b") /T (Ada) /Popup "+ref(i+1))
        items[i]=main
        items[i+1]=annot(b"Popup",b"/Parent "+ref(i))
        for t in (b"Square",b"Circle"):
            items[5+len(items)]=annot(t,b"/IRT "+ref(i)+b" /RT /Group /Contents (ignored)")
        for author in (b"(Lin)",b"<feff004100640061>"):
            previous=i
            for state in (b"Accepted",b"Cancelled",b"Completed"):
                n=5+len(items)
                items[n]=annot(data=b"/T "+author+b" /StateModel (Review) /State ("+state+b") /IRT "+ref(previous))
                previous=n
        for parent in (i,i+2,i+4,i):
            items[5+len(items)]=annot(data=b"/RT /R /IRT "+ref(parent)+b" /T (Max) /Contents (see "+tag+b")")
        items[5+len(items)]=annot(b"Link",b"/Dest [3 0 R /Fit]")
    order=list(items)
    random.Random(seed).shuffle(order)
    common=5+len(items)
    for n,item in items.items():
        if b"/Subtype /Popup" not in item and b"/Subtype /Link" not in item:
            items[n]=item[:-2]+b"/AP << /N "+ref(common)+b" >> >>"
    items[common]=core.stream(b"",b"/Subtype /Form /BBox [0 0 20 30] /Resources << >>")
    items[3]=page(b"/Resources << >> /Annots ["+b" ".join(map(ref,order))+b"]")
    return base(b"",items,modern)


def threads(source,data,totals):
    source.write_bytes(data)
    expected=defaultdict(list)
    groups=defaultdict(list)
    nodes={}
    with mu.open(stream=data,filetype="pdf") as doc:
        obj=pypdf.PdfReader(BytesIO(data),strict=True)
        a=obj.pages[0]["/Annots"]
        positions={item.idnum:i for i,item in enumerate(a)}
        require(list(positions)==[n for n,_,_ in doc.page_annot_xrefs(0)],"Annots order")
        for i,raw in enumerate(a):
            d=raw.get_object()
            kind=d["/Subtype"][1:]
            if kind in ("Link","Popup"): continue
            relation={}
            for key in ("IRT","Popup"):
                target=d.raw_get("/"+key).idnum if "/"+key in d else None
                typ,v=doc.xref_get_key(raw.idnum,key)
                other=int(v.split()[0]) if typ=="xref" else None
                require(target==other,("edge",i,key))
                relation[key]=positions.get(target)
            parent=relation["IRT"]
            if d.get("/RT")=="/Group":
                require(doc.xref_get_key(raw.idnum,"RT")==("name","/Group"),"group")
                groups[parent].append(i)
                totals["members"]+=1
                continue
            expected[parent].append(i)
            vals={key:str(d.get("/"+key,"")) for key in ("T","Contents","State","StateModel")}
            for key,val in vals.items():
                typ,other=doc.xref_get_key(raw.idnum,key)
                require(val==(other if typ=="string" else ""),("value",i,key))
            nodes[i]=dict(Index=i,ObjectNumber=raw.idnum,ReplyTo=parent,Type=kind,
                          Author=vals["T"],Content=vals["Contents"],State=vals["State"],
                          StateModel=vals["StateModel"],PopupIndex=relation["Popup"])
            totals["messages"]+=1
            totals["reviews"]+=int(bool(vals["State"]))
            totals["replies"]+=int(parent is not None)
    got=native("comments",source,1)
    require(expected[None]==[i["Root"] for i in got],"root order")
    for result in got:
        root=result["Root"]
        require(not result["Broken"] and result["Page"]==1,"root status")
        ordered=[]
        def append(index,level):
            ordered.append(dict(**nodes[index],Depth=level,GroupMembers=groups[index]))
            for origin in [index,*groups[index]]:
                for child in expected[origin]:
                    append(child,level+1)
        append(root,0)
        require(len(result["Messages"])==len(ordered),"message count")
        for wanted,item in zip(ordered,result["Messages"]):
            require(all(item[k]==v for k,v in wanted.items()),("message",wanted["Index"]))
        totals["threads"]+=1
    require(source.read_bytes()==data,"input mutation")
    totals["threadFiles"]+=1

MATRICES=(b"2 0 0 3", b"0 1 -3 0", b"-1 0 0 -3", b"0 -2 1 0", b"-2 0 0 2", b"1 0 0 -1",
          b"0 2 3 0", b"0 -3 -2 0")
COLORS=(b"1 0 0",b"0 1 0",b"0 0 1")
MODES={"Normal":"N","Rollover":"R","Down":"D"}


def geometry(modern):
    # Shifted boxes and translations make the expected result independent
    # of shortcuts such as treating all appearances like unit image masks.
    forms={}
    for i,axes in enumerate(MATRICES):
        for j,rgb in enumerate(COLORS):
            forms[69+3*i+j]=core.stream(rgb+b" rg -2 7 5 6 re f",
                b"/Type /XObject /Subtype /Form /BBox [-2 7 8 13] /Resources << >> /Matrix ["+axes+b" 19 -32]")
    pointers=[]
    for i in range(64):
        n=5+i
        pointers.append(ref(n))
        x,y=i%8*15+1,i//8*11+1
        rect=b"%d %d %d %d"%(x,y,x+12,y+8)
        slot=[]
        for j,key in enumerate((b"/N",b"/R",b"/D")):
            index=69+(i%8)*3+(i//8+j)%3
            entry=ref(index)
            if (i//8)&(1<<j):
                other=ref(69+(i%8)*3+(i//8+j+1)%3)
                entry=b"<< /Unused "+other+b" /Show "+entry+b" >>"
            slot.extend((key,entry))
        forms[n]=annot((b"Square",b"Circle")[i%2],b"/AS /Show /F 4 /AP << "+b" ".join(slot)+b" >>",rect)
    forms[3]=page(b"/Resources << >> /Annots ["+b" ".join(pointers)+b"]")
    return base(b"",forms,modern)


def sample_points(item,chosen):
    x,y,r,t=item["/Rect"]
    a,b,c,d,e,f=chosen["/Matrix"]
    left,bottom,right,top=chosen["/BBox"]
    box=[(a*u+c*v+e,b*u+d*v+f) for u in (left,right) for v in (bottom,top)]
    xs,ys=zip(*box)
    rgb=tuple(int(k)*255 for k in chosen.get_data().split()[:3])
    for dx in (1,4,7,10):
        for dy in (1,3,5,7):
            xx=min(xs)+(dx+.5)*(max(xs)-min(xs))/(r-x)-e
            yy=min(ys)+(dy+.5)*(max(ys)-min(ys))/(t-y)-f
            u=(xx*d-yy*c)/(a*d-b*c)
            yield (int(x)+dx,89-int(y)-dy),rgb if u<(left+right)/2 else (255,255,255)


def pixels(folder,source,data,totals):
    source.write_bytes(data)
    marks=pypdf.PdfReader(BytesIO(data),strict=True).pages[0]["/Annots"]
    for mode,key in MODES.items():
        switches=[word for i in range(len(marks)) for word in ("--appearance",1,i,mode)]
        native("render",source,folder,72,1,*switches)
        with Image.open(folder/"page-1.png") as im:
            image=im.convert("RGB")
        expected=[]
        with mu.open(stream=data,filetype="pdf") as doc:
            for i,refobj in enumerate(marks):
                item=refobj.get_object()
                choice=item["/AP"]["/"+key]
                if not hasattr(choice,"get_data"):
                    choice=choice[item["/AS"]]
                chosen=choice.indirect_reference.idnum
                # MuPDF's public raster API renders the normal state.
                # Project the requested state into /N for the other two
                # modes in this in-memory reference copy only.
                if key!="N":
                    doc.xref_set_key(refobj.idnum,"AP/N",f"{chosen} 0 R")
                    doc.xref_set_key(refobj.idnum,"AS","null")
                expected.extend(sample_points(item,choice))
                totals["selectedForms"]+=1
            oracle=doc[0].get_pixmap(annots=True,alpha=False)
            for coords,rgb in expected:
                other=oracle.pixel(*coords)
                own=image.getpixel(coords)
                require(own==rgb,("FreeSlate",mode,coords,own,rgb))
                require(other==rgb,("MuPDF",mode,coords,other,rgb))
                totals["pixels"]+=1
        totals["images"]+=1
    require(source.read_bytes()==data,"input mutation")


def compare():
    counts=Counter()
    with tempfile.TemporaryDirectory() as tmp:
        folder=Path(tmp)
        source=folder/"sample.pdf"
        for modern in (False,True):
            for seed in range(8):
                threads(source,graph(modern,seed),counts)
            pixels(folder,source,geometry(modern),counts)
    return dict(pymupdf=mu.VersionBind,pypdf=pypdf.__version__,editions=["1.7","2.0"],**counts)


if __name__=="__main__":
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path)
    args=cli.parse_args()
    facts=compare()
    if args.out:
        args.out.write_bytes((json.dumps(facts,indent=2)+"\n").encode())
    print(json.dumps(facts))
