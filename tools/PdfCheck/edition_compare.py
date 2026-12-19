"""Independent PDF syntax and version controls for the diagnostic edition reader."""
import argparse
from collections import Counter
import csv
import hashlib
import io
import json
from pathlib import Path
import re
import subprocess
import tempfile

import pymupdf as mu
import pypdf
from test_pdf import CHECK, ROOT, RED, stream
from test_editions import example


# The expected cutovers are checked against the pinned model independently
# of the packed map used by the reader. Each path is read back through pypdf.
CASES = (
    ("Catalog","Threads","[]","1.1"),
    ("Catalog","ViewerPreferences","<< >>","1.2"),
    ("Catalog","PageLabels","<< /Nums [0 << /S /D >>] >>","1.3"),
    ("Catalog","Lang","(en)","1.4"),
    ("Catalog","OCProperties","<< /OCGs [] /D << >> >>","1.5"),
    ("Catalog","NeedsRendering","false","1.7"),
    ("PageObject","Dur","2","1.1"),
    ("PageObject","AA","<< >>","1.2"),
    ("PageObject","TrimBox","[0 0 100 80]","1.3"),
    ("PageObject","BoxColorInfo","<< >>","1.4"),
    ("PageObject","Tabs","/R","1.5"),
    ("PageObject","UserUnit","2","1.6"),
    ("PageObject","OutputIntents","[]","2.0"),
    ("ViewerPreferences","Direction","/R2L","1.3"),
    ("ViewerPreferences","DisplayDocTitle","true","1.4"),
    ("ViewerPreferences","ViewArea","/CropBox","1.4"),
    ("ViewerPreferences","PrintScaling","/None","1.6"),
    ("ViewerPreferences","NumCopies","2","1.7"),
    ("MarkInfo","Suspects","false","1.6"),
    ("Stream","DL",str(len(RED)),"1.5"),
    ("FieldTx","TU","(hint)","1.3"),
    ("FieldTx","DS","(style)","1.5"),
    ("AnnotLink","NM","(link)","1.4"),
    ("AnnotLink","Lang","(en)","2.0"),
    ("GraphicsStateParameter","LW","1","1.3"),
    ("GraphicsStateParameter","ca",".8","1.4"),
    ("GraphicsStateParameter","UseBlackPtComp","/ON","2.0"),
    ("GraphicsStateParameter","HTO","[1 1]","2.0"),
    ("OutlineItem","F","2","1.4"),
    ("ActionGoToR","NewWindow","true","1.2"),
    ("FileSpecification","UF","(file.pdf)","1.7"),
    ("FileSpecification","Desc","(origin)","1.6"),
)


def require(ok, label):
    if not ok:
        raise ValueError(label)


def make(role, key, value, header, requested):
    data = f"/{key} {value}".encode("ascii")
    version = max(header,requested)
    catalog = b""
    page = b"/Resources << >>"
    extra = {}
    if role=="Catalog":
        catalog = data
    elif role=="PageObject":
        page += b" " + data
    elif role in ("ViewerPreferences","MarkInfo"):
        catalog = b"/"+role.encode()+b" << " + data + b" >>"
    elif role=="Stream":
        extra[4] = stream(RED,data)
    elif role=="FieldTx":
        catalog = b"/AcroForm << /Fields [5 0 R] >>"
        extra[5] = b"<< /T (Title) /FT /Tx "+data+b" >>"
    elif role=="AnnotLink":
        page += b" /Annots [5 0 R]"
        extra[5] = b"<< /Subtype /Link /Rect [2 3 12 13] /Dest [3 0 R /Fit] "+data+b" >>"
    elif role=="GraphicsStateParameter":
        page = b"/Resources << /ExtGState << /G 5 0 R >> >>"
        extra[5] = b"<< /Type /ExtGState "+data+b" >>"
    elif role=="OutlineItem":
        catalog = b"/Outlines 5 0 R"
        extra[5] = b"<< /Type /Outlines /First 6 0 R /Last 6 0 R /Count 1 >>"
        extra[6] = b"<< /Parent 5 0 R /Title (heading) /Dest [3 0 R /Fit] "+data+b" >>"
    elif role=="ActionGoToR":
        catalog = b"/OpenAction << /S /GoToR /D [0 /Fit] /F (file.pdf) "+data+b" >>"
    elif role=="FileSpecification":
        catalog = b"/OpenAction << /S /GoToR /D [0 /Fit] /F 5 0 R >>"
        extra[5] = b"<< /Type /Filespec /F (file.pdf) "+data+b" >>"
    else:
        raise ValueError(role)
    if requested:
        catalog += b" /Version /"+requested.encode()
    source=example(version.encode(),catalog,page,extra)
    return source.replace(b"%PDF-"+version.encode(),b"%PDF-"+header.encode(),1)


def independent(source,role,key):
    pdf=pypdf.PdfReader(io.BytesIO(source),strict=True)
    require(len(pdf.pages)==1,"incorrect pages")
    cat=pdf.trailer["/Root"]
    page=pdf.pages[0]
    target={
        "Catalog":lambda:cat,"PageObject":lambda:page,
        "ViewerPreferences":lambda:cat["/ViewerPreferences"],"MarkInfo":lambda:cat["/MarkInfo"],
        "Stream":lambda:page["/Contents"],"FieldTx":lambda:cat["/AcroForm"]["/Fields"][0].get_object(),
        "AnnotLink":lambda:page["/Annots"][0].get_object(),
        "GraphicsStateParameter":lambda:page["/Resources"]["/ExtGState"]["/G"],
        "OutlineItem":lambda:cat["/Outlines"]["/First"],"ActionGoToR":lambda:cat["/OpenAction"],
        "FileSpecification":lambda:cat["/OpenAction"]["/F"]}[role]()
    require("/"+key in target,(role,key))
    return max(pdf.pdf_header[-3:],str(cat.get("/Version","")).lstrip("/"))


def controls():
    with (ROOT/"catalog/format/pdf/objects.tsv").open(encoding="utf-8",newline="") as stream:
        rules={(r["object"],r["key"]):r for r in csv.DictReader(stream,delimiter="\t")}
    counters=Counter()
    pending={}
    with tempfile.TemporaryDirectory() as work:
        for role,key,value,since in CASES:
            row=rules[role,key]
            require(since==row["introduced"] or (role,key,since)==("Catalog","NeedsRendering","1.7"),
                    ("cutover disagrees with table",role,key))
            versions=[(f"1.{i}","") for i in range(8)]+[("2.0",""),("1.4","1.7"),("1.7","2.0"),("2.0","1.7")]
            for header,requested in versions:
                source=make(role,key,value,header,requested)
                effective=independent(source,role,key)
                name=f"{role}-{key}-{header}-{requested or 'base'}.pdf"
                Path(work,name).write_bytes(source)
                pending[name]=(source,role,key,since,effective,row["deprecated"])
        run=subprocess.run([*CHECK,"validate",work],capture_output=True,timeout=240)
        require(run.returncode==1,run.stderr[:300])
        for line in run.stdout.splitlines():
            item=json.loads(line)
            name=item["relative"]
            src,role,key,since,effective,deprecated=pending.pop(name)
            q=item["report"]
            require(hashlib.sha256(src).hexdigest().upper()==item["hash"],"source hash")
            require(q["EffectiveVersion"]==effective,name)
            eligible=[i for i in q["Issues"] if i["Code"]=="FeatureVersion" and i["Message"].startswith("/"+key+" ")]
            require(bool(eligible)==(effective<since),(name,since,eligible))
            advisory=any(d["Role"]==role and d["Key"]==key for d in q["DeprecatedFeatures"])
            require(advisory==bool(deprecated and effective>=deprecated),(name,deprecated,advisory))
            counters["files"]+=1
            counters["before" if eligible else "atOrAfter"]+=1
            counters["deprecated"]+=int(advisory)
        require(not pending, list(pending)[:4])
    counters["entries"]=len(CASES)
    return dict(counters)


def observed(prefix, baseline):
    result=Counter()
    identities=Counter()
    for group in ("spec","generated","external"):
        def rows(base):
            with Path(str(base)+"-"+group+".jsonl").open(encoding="utf-8-sig") as file:
                for line in file:
                    item=json.loads(line)
                    yield item["hash"],item
        def findings(report):
            return {(i["ObjectNumber"],i["Message"]) for i in report["Issues"] if i["Code"]=="FeatureVersion"}
        previous={h:findings(row["report"]) for h,row in rows(baseline)}
        for sha,item in rows(prefix):
            result["files"]+=1
            report=item["report"]
            result["entriesExamined"]+=report["VersionEntriesExamined"]
            result["filesWithDeprecations"]+=int(bool(report["DeprecatedFeatures"]))
            changes=findings(report)-previous[sha]
            if not changes:
                continue
            root=ROOT/"spec" if group=="spec" else ROOT/"artifacts/fidelity/docx"/group
            with mu.open(root/item["relative"]) as pdf:
                result["affectedFiles"]+=1
                header=pdf.metadata["format"].split()[-1]
                kind,raw=pdf.xref_get_key(pdf.pdf_catalog(),"Version")
                version=max(header,raw[1:] if kind=="name" else "")
                require(report["EffectiveVersion"]==version,"effective edition")
                for number,message in changes:
                    m=re.match(r"/(\S+) was introduced in core PDF (\d\.\d)",message)
                    require(m and m[2]>version,("minimum version",number,message))
                    require(number is not None,("unlocated version issue",m[1]))
                    kind,value=pdf.xref_get_key(number,m[1])
                    require(kind!="null",("unconfirmed property",number,m[1]))
                    identities[m[1]]+=1
                    result["newObjectKeys"]+=1
    return dict(result,observedKeys=dict(identities))


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--corpus",type=Path)
    parser.add_argument("--baseline",type=Path)
    options=parser.parse_args()
    result={"pypdf":pypdf.__version__,"pymupdf":mu.VersionBind,"synthetic":controls()}
    if options.corpus:
        require(options.baseline,"comparison prefix required")
        result["corpus"]=observed(options.corpus,options.baseline)
    options.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    print(json.dumps(result))


if __name__=="__main__":
    main()
