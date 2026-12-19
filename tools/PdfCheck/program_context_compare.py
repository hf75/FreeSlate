"""Reconstruct resource scope and call counts independently for a bounded set of PDF programs."""
import argparse
from collections import Counter, defaultdict
import hashlib
import io
from itertools import product
import json
from pathlib import Path
import subprocess
import tempfile

import pymupdf as mu
import pypdf
from pypdf.generic import ContentStream
from test_glyph_programs import FONT
from test_pdf import CHECK, CATALOG, PAGES, PAGE, stream
from test_validation import base


def require(test, label):
    if not test:
        raise ValueError(label)


def form(program, resources=b"<< >>", entries=b""):
    return stream(program,b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] "+entries+
                  (b"" if resources is None else b" /Resources "+resources))


def fixture(modern, hidden, count, flags, level, missing):
    def resources(omit):
        entries=b" ".join(b"/"+k+b" << /LW 1 >>" for k in (b"Pick",b"Af",b"Gg") if k!=omit)
        return (b"<< /Font << /F 11 0 R >> /XObject << /Main 8 0 R /Sub 9 0 R >> "
                b"/Pattern << /T 10 0 R >> /Properties << /H 7 0 R >> "
                b"/ExtGState << /M << /SMask << /S /Alpha /G 14 0 R >> >> "+entries+b" >> >>")
    def appearance():
        return (b"<< /Type /Annot /Subtype /Square /Rect [20 20 60 60] /F %d "%flags+
                b"/AP << /N 15 0 R /R << /Up 16 0 R >> /D 19 0 R >> >>")
    def page(number):
        local = b"/Resources "+resources(missing) if number==18 else b""
        return PAGE.replace(b"/Contents 4 0 R",b"/Contents [4 0 R 6 0 R] /Annots [%d 0 R] "%number+local)

    # A caller's /Pick cannot supply names to a legacy Form without its own
    # dictionary. The two pages share streams but have different page scopes.
    form_map=b"<< /XObject << /Sub 9 0 R >> /ExtGState << /Pick << /LW 4 >> >> >>"
    scoped=b"/Resources << /ExtGState << /Gg << /LW 2 >> >> >>"
    face=FONT.replace(b"/A 6 0 R /B 7 0 R",b"/A 12 0 R /B 13 0 R")
    if level==1:
        face=face[:-2]+scoped+b" >>"
    # Dropping /Resources is intentional in the negative PDF 2.0 cases.
    # The reader can diagnose this and still inspect the fallback.
    first=b"q "+(b"/OC /H BDC " if hidden else b"")+b"/Main Do "*count+b"/M gs"
    second=(b"q /Pattern cs /T scn 0 0 11 12 re f Q BT /F 10 Tf "+(b"3 Tr " if flags else b"")+
            b"[(A) 15 (B)] TJ ET "+(b"EMC " if hidden else b"")+b"Q")
    tile=(b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 8 8] "
          b"/XStep 8 /YStep 8 /Resources "+form_map)
    extra={
        1:CATALOG[:-2]+b"/OCProperties << /OCGs [7 0 R] /D << /OFF [7 0 R] >> >> >>",
        2:PAGES[:-2].replace(b"[3 0 R]",b"[3 0 R 5 0 R]").replace(b"/Count 1",b"/Count 2")+
          b"/Resources "+resources(None)+b" >>",
        3:page(17),5:page(18),6:stream(second),
        7:b"<< /Type /OCG /Name (hidden) >>",8:form(b"q /Sub Do Q",form_map),
        9:form(b"q /Pick gs Q",None),10:stream(b"q /Sub Do Q 0 0 1 1 re f",tile),
        11:face,12:stream(b"80 0 d0 /Gg gs 0 0 1 1 re f",scoped if level==2 else b""),
        13:stream(b"80 0 d0 0 0 1 1 re f"),14:form(b"q 0 g 0 0 120 90 re f Q",entries=b"/Group << /S /Transparency >>"),
        15:form(b"q 0 g 0 0 40 40 re f Q"),16:form(b"/Af gs /Sub Do",None),
        17:appearance(),18:appearance(),19:form(b"BX 1 (ignored) FutureOperator EX")}
    return base(first,extra,v20=modern)


def trace(data):
    """Use pypdf for syntax and object resolution, MuPDF for all raw object numbers and streams."""
    doc=pypdf.PdfReader(io.BytesIO(data),strict=True)
    modern=doc.pdf_header=="%PDF-2.0"
    calls=Counter()
    operators=Counter()
    identities=defaultdict(set)
    missing=set()
    streams=set()
    required=set()
    with mu.open(stream=data,filetype="pdf") as check:
        require(not check.is_repaired and len(check)==len(doc.pages)==2,"page tree")
        def obj(d):
            return d.indirect_reference.idnum

        def walk(s, role, face=None):
            calls[role]+=1
            if role=="Page":
                r=page_map
                body=s["/Contents"]
                operands=[item.get_object() for item in body]
            else:
                r=s["/Resources"] if "/Resources" in s and (modern or face is None) else (
                    face["/Resources"] if face is not None and "/Resources" in face else page_map)
                if modern and face is None and "/Resources" not in s:
                    required.add(obj(s))
                body=s
                operands=[s]
            for item in operands:
                number=obj(item)
                if number not in streams:
                    require(check.xref_stream(number)==item.get_data(),("stream data",number))
                    streams.add(number)
                identities[role].add(number)
            font=None
            tile=None
            for args,raw in ContentStream(body,doc).operations:
                op=raw.decode("ascii")
                if op=="FutureOperator":
                    continue
                operators[op]+=1
                if op=="Do":
                    walk(r["/XObject"][args[0]],"Form")
                if op=="gs":
                    state=r.get("/ExtGState",{}).get(args[0])
                    if state is None:
                        missing.add((page_index,obj(s)))
                    elif "/SMask" in state:
                        walk(state["/SMask"]["/G"],"SoftMask")
                if op=="scn":
                    tile=r["/Pattern"][args[-1]]
                if op=="f" and tile is not None:
                    walk(tile,"Pattern")
                    tile=None
                if op=="Tf":
                    font=r["/Font"][args[0]]
                if op=="TJ":
                    for text in args[0]:
                        if isinstance(text,str):
                            for ch in text:
                                walk(font["/CharProcs"]["/"+ch],"Type3",font)
        for page_index,page in enumerate(doc.pages,1):
            require(check[page_index-1].xref==obj(page),"page object")
            page_map=page["/Resources"]
            walk(page,"Page")
            for ref in page["/Annots"]:
                annotation=ref.get_object()
                for state in annotation["/AP"].values():
                    state=state.get_object()
                    if hasattr(state,"get_data"):
                        walk(state,"Appearance")
                    else:
                        for value in state.values():
                            walk(value.get_object(),"Appearance")
    return calls,operators,identities,missing,required,len(streams)


def compare():
    pending={}
    totals=Counter()
    with tempfile.TemporaryDirectory() as work:
        for i,arguments in enumerate(product((False,True),(False,True),(1,3),(0,2),range(3),(None,b"Pick",b"Af",b"Gg"))):
            data=fixture(*arguments)
            name=f"calls-{i:03}.pdf"
            Path(work,name).write_bytes(data)
            pending[name]=(hashlib.sha256(data).hexdigest().upper(),trace(data))
        run=subprocess.run([*CHECK,"validate",work],capture_output=True,timeout=240)
        require(run.returncode in (0,1,3),run.stderr[:300])
        for line in run.stdout.splitlines():
            entry=json.loads(line)
            name=entry["relative"]
            fingerprint,expected=pending.pop(name)
            calls,operators,identities,missing,required,streams=expected
            report=entry["report"]
            require(entry["hash"]==fingerprint and report["PagesExamined"]==2,(name,"identity"))
            roles={r["Kind"]:r for r in report["ContentPrograms"]}
            require(roles.keys()==calls.keys(),(name,"program kinds",roles,calls))
            for kind,n in calls.items():
                stat=roles[kind]
                require(stat["Started"]==stat["Finished"]==n and stat["DistinctStreams"]==len(identities[kind]),
                        (name,kind,n,stat))
                totals[kind]+=n
            actual=Counter(report["ContentOperators"])
            require(actual==operators,(name,"operators",operators-actual,actual-operators))
            found={(r["Page"],r["ObjectNumber"]) for r in report["Issues"] if r["Code"]=="content.resource"}
            require(found==missing,(name,"resolution",found,missing))
            absent={r["ObjectNumber"] for r in report["Issues"] if r["Code"]=="content.form.resources"}
            require(absent==required,(name,"form independence",absent,required))
            other=[r["Code"] for r in report["Issues"] if r["Code"].startswith("content.") and
                   r["Code"] not in ("content.resource","content.form.resources")]
            require(not other,(name,other))
            totals.update(files=1,pages=2,operators=sum(operators.values()),streams=streams,
                          missing=len(missing),required=len(required),invocations=sum(calls.values()))
    require(not pending, list(pending)[:3])
    return dict(pypdf=pypdf.__version__,pymupdf=mu.VersionBind,**totals)


if __name__=="__main__":
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path)
    args=cli.parse_args()
    facts=compare()
    if args.out:
        args.out.write_bytes((json.dumps(facts,indent=2)+"\n").encode())
    print(json.dumps(facts))
