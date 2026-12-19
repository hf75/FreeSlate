"""Independent traversal of structure trees, parent trees and reading order."""
import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path
import random
import subprocess
import tempfile

import pymupdf
import pypdf
from pypdf.generic import IndirectObject,NullObject

import test_document as doc
import test_pdf as core
from test_validation import base


def digest(rows):
    return hashlib.sha256("".join(row+"\n" for row in rows).encode()).hexdigest().upper()


def target(obj):
    return obj.get_object() if isinstance(obj,IndirectObject) else obj


def number(obj):
    return obj.idnum if isinstance(obj,IndirectObject) else -1


def walk(path):
    reader=pypdf.PdfReader(path)
    pages={p.indirect_reference.idnum:i for i,p in enumerate(reader.pages,1)}
    root=reader.root_object["/StructTreeRoot"]
    present=set()
    order=[]
    reverse=[]
    counts=Counter(elements=0,sequences=0,objects=0,parents=0,ids=0,unresolved=0)
    def visit(raw,parent,pg):
        node=target(raw)
        if isinstance(node,list):
            for item in node:
                visit(item,parent,pg)
            return
        if isinstance(node,int):
            counts["sequences"]+=1
            order.append(f"M {parent} {pg} -1 {node}")
            return
        if not isinstance(node,dict):
            return
        page=pages.get(number(node.get("/Pg")),pg)
        if node.get("/Type")=="/OBJR":
            obj=node.get("/Obj")
            counts["objects"]+=1
            order.append(f"O {parent} {page} {number(obj)} {obj.generation}")
        elif "/MCID" in node:
            counts["sequences"]+=1
            order.append(f"M {parent} {page} {number(node.get('/Stm'))} {node['/MCID']}")
        else:
            counts["elements"]+=1
            nid=number(raw)
            present.add(nid)
            ident="-"
            if "/ID" in node:
                counts["ids"]+=1
                ident=node["/ID"].original_bytes.hex().upper()
            order.append(f"E {parent} {nid} {ident}")
            visit(node.get("/K"),nid,page)
            order.append("end")

    def mapping(raw):
        node=target(raw)
        if not isinstance(node,dict):return
        for child in target(node.get("/Kids",[])):mapping(child)
        entries=target(node.get("/Nums",[]))
        # One ECMA leaf has 129 entries and no initial integer.
        # Compare only syntactically valid associations. Also verify the
        # validator signals the malformed tree independently below.
        pairs=iter(entries)
        for key,value in zip(pairs,pairs):
            obj=target(value)
            key=target(key)
            if not isinstance(key,int) or key<0:continue
            if isinstance(obj,list):
                for i,v in enumerate(obj):
                    if v is not None and not isinstance(v,NullObject):reverse.append((key,i,number(v)))
            else:reverse.append((key,-1,number(value)))
    visit(root.get("/K"),-1,-1)
    mapping(root.get("/ParentTree"))
    missing=[key for key,idx,parent in reverse if parent not in present]
    reverse=[entry for entry in reverse if entry[2] in present]
    counts["parents"]=len(reverse)
    result=dict(counts,order=digest(order),reverse=digest(f"{k} {i} {v}" for k,i,v in sorted(reverse)),pages=[])
    reader.close()
    return result,len(missing)


def compare(path,expected_pages=None):
    ref,orphans=walk(path)
    ref["pages"]=expected_pages or []
    proc=subprocess.run([*core.CHECK,"structure-audit",path,*(["--reading"] if expected_pages else [])],
                         capture_output=True,timeout=240)
    if not proc.stdout:
        raise RuntimeError(f"No structural result for {path.name} ({proc.returncode}): {proc.stderr[:280]}")
    got=json.loads(proc.stdout)
    if orphans or path.name.startswith("Ecma Office Open XML Part 3"):
        report=json.loads(subprocess.run([*core.CHECK,"validate",path],capture_output=True,timeout=240).stdout)
        assert any(i["Code"]==("structure.parentTarget" if orphans else "structure.parentKey") for i in report["Issues"])
    return dict(orphans=orphans,counters={k:v for k,v in ref.items() if isinstance(v,int)},pages=len(ref["pages"]),
                mismatches=[k for k in ref if ref[k]!=got[k]])


def reading(edition):
    rng=random.Random(352)
    n=48
    items={1:doc.catalog(b"/StructTreeRoot 3 0 R /MarkInfo << /Marked true >> /Lang (en)")}
    page_ids=[]
    parent_entries=[]
    sections=[]
    expected=[]
    count=5
    def ref(i):
        return b"%d 0 R"%i
    def array(a):
        return b"["+b" ".join(a)+b"]"
    for index in range(n):
        page,stream,section=count,count+1,count+2
        count+=3
        page_ids.append(ref(page))
        sections.append(ref(section))
        names=[f"p{index}x{id}" for id in range(rng.randint(3,35))]
        issued=list(range(len(names)))
        rng.shuffle(issued)
        physical=[b"/Artifact BMC /Span << /ActualText (header) >> BDC EMC EMC"]
        for i in issued:
            physical.append(b"/Span << /MCID %d /ActualText (%s) >> BDC EMC"%(i,names[i].encode()))
        items[page]=b"<< /Type /Page /Parent 2 0 R /Resources << >> /StructParents %d /Contents %d 0 R >>"%(index,stream)
        items[stream]=core.stream(b"\n".join(physical))
        references=[]
        for i in range(len(names)):
            references.append(ref(count))
            extra=b""
            if i%7==3:
                names[i]="replaced"+str(i)
                extra=b"/ActualText ("+names[i].encode()+b")"
            items[count] = b"<< /P %d 0 R /S /P /Pg %d 0 R /K %d "%(section,page,i)+extra+b" >>"
            count+=1
        parent_entries.append(str(index).encode()+b" "+array(references))
        rng.shuffle(issued)
        # Keep consecutive structure replacements separate in this fixture.
        # The dedicated adjacency fixture tests the no-break case.
        ordered=[]
        last=False
        for i in issued:
            if last and i%7==3:ordered[-1]+=names[i]
            else:ordered.append(names[i])
            last=i%7==3
        items[section]=b"<< /P 4 0 R /S /Sect /K "+array([references[i] for i in issued])+b" >>"
        expected.append(hashlib.sha256("\n".join(ordered).encode()).hexdigest().upper())
    items[2]=b"<< /Type /Pages /Count %d /MediaBox [0 0 100 100] /Kids "%n+array(page_ids)+b" >>"
    items[3]=b"<< /Type /StructTreeRoot /K 4 0 R /ParentTree << /Nums "+array(parent_entries)+b" >> >>"
    items[4]=b"<< /S /Document /P 3 0 R /K "+array(sections)+b" >>"
    return base(b"",items,edition=="2.0"),expected


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--corpus",type=Path,default=Path("spec"))
    args=parser.parse_args()
    reports={}
    restricted=0
    for path in sorted(args.corpus.rglob("*.pdf")):
        with pymupdf.open(path) as source:
            if source.needs_pass or source.xref_get_key(source.pdf_catalog(),"StructTreeRoot")[0]=="null":continue
            if not source.permissions & pymupdf.PDF_PERM_COPY:
                restricted+=1
                continue
        label=path.relative_to(args.corpus).as_posix()
        reports[label]=compare(path)
        print(path.name,reports[label]["mismatches"],flush=True)
    with tempfile.TemporaryDirectory() as work:
        for edition in ["1.7","2.0"]:
            path=Path(work)/"order.pdf"
            data,expected=reading(edition)
            path.write_bytes(data)
            reports[edition]=compare(path,expected)
    totals=Counter()
    for result in reports.values():
        totals.update(result["counters"])
    summary=dict(pypdf=pypdf.__version__,sources=len(reports),restricted=restricted,totals=totals,
                 orphans=sum(r["orphans"] for r in reports.values()),errors=sum(bool(r["mismatches"]) for r in reports.values()))
    args.out.write_text(json.dumps(dict(summary=summary,files=reports),indent=2)+"\n",encoding="utf-8")
    print(summary)
    return int(summary["errors"]>0)


if __name__=="__main__":
    raise SystemExit(main())
