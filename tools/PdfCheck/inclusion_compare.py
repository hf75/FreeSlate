"""Compare actual validation of independent PDF fixtures with local tables.

The reference is read from the user's ISO 32000-2 EC3 and ISO/TS 32005
copies at run time. Do not copy the standards or include table contents in
the report. Results only include aggregate counts and mismatches.
"""
import argparse
import json
from pathlib import Path
import subprocess
import tempfile

import test_pdf as core
import test_document as doc
from test_validation import base

from collections import defaultdict, Counter
import pymupdf
def tables(doc,first,last):
 out=defaultdict(dict)
 reverse=defaultdict(dict)
 for page in doc[first-1:last]:
  words=page.get_text("words")
  x,y=next((x,y) for x,y,_,_,w,*_ in words if w=="Children")
  coords=[-103,0,29.5,200.5,230] if first>100 else [-101,0,28,192.5,221]
  norm = {}
  for xx,yy,_,_,w,*_ in sorted(words,key=lambda a:a[1]):
   if yy<=y+(23 if first>100 else 4) or yy>760 or abs(yy-(y+15))<1: continue
   dx=xx-x
   col=min(range(5),key=lambda col:abs(dx-coords[col]))
   if abs(dx-coords[col])>2:continue
   row=next((j for j in reversed(norm) if abs(j-yy)<1.9),yy)
   norm.setdefault(row,{})[col]=w
  parent=None
  for i,tok in sorted(norm.items()):
   if 0 in tok:parent=tok[0]
   if not parent:continue
   if 1 in tok and 2 in tok:
    out[parent][tok[2]]=tok[1]
   if 3 in tok and 4 in tok:
    reverse[tok[4]][parent]=tok[3]
 return out, reverse


def reference(path,first,last):
    with pymupdf.open(path) as source:
        allowed,parents = tables(source, first, last)
    assert {(p,c) for p,row in allowed.items() for c in row if c!="content"} == {
        (p,c) for p,row in parents.items() for c in row}
    # Approved corrections to Annex L.2. The technical specification
    # already includes P/Table. The undefined c is corrected to 0..n.
    allowed["P"]["Table"]="0..n"
    allowed["WP"]["Figure"]="0..n"
    del allowed["StructTreeRoot"]
    return allowed


DECLARATION = b"""<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:pdfd="https://pdfa.org/declarations/">
<pdfd:declarations><rdf:Bag><rdf:li rdf:parseType="Resource">
<pdfd:conformsTo>https://pdfa.org/declarations#iso32005</pdfd:conformsTo>
</rdf:li></rdf:Bag></pdfd:declarations></rdf:Description></rdf:RDF>"""


def combination(parent,child,legacy,mixed,mode):
    def item(role,owner,kids=b""):
        name = b"H12" if role=="Hn" else role.encode("ascii")
        return (b"<< /S /"+name+b" /P %d 0 R "%owner+(b"" if role in legacy else b"/NS 7 0 R ")+
                (b"/K "+kids if kids else b"")+b">>")
    objects = {
        1:doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >>"+
                      (b" /Metadata 8 0 R" if mixed else b"")),
        5:b"<< /Type /StructTreeRoot /K 6 0 R /Namespaces [7 0 R] >>",
        7:b"<< /Type /Namespace /NS (http://iso.org/pdf2/ssn) >>"}
    if mixed:
        objects[8] = core.stream(DECLARATION,b"/Type /Metadata /Subtype /XML")
    i = max(objects)+1
    if mode=="inline":
        objects[6]=item("P",5,b"%d 0 R"%i)
        owner,number = 6,i
        i += 1
    else:
        owner,number = 5,6
    if child=="content":
        kids = b"0 /Pg 3 0 R"
    else:
        objects[i]=item(child,number)
        kids = b"%d 0 R"%i
        if mode=="twice":
            objects[i+1]=item(child,number)
            kids = b"["+kids+b" %d 0 R]"%(i+1)
    objects[number]=item(parent,owner,kids)
    if mixed and parent in legacy and (child in legacy or child=="content"):
        # 5.2 exempts an all-legacy tree. Include a separate modern
        # element without introducing an inherited parent restriction.
        n = max(objects)+1
        objects[n] = item("P",5)
        objects[5] = objects[5].replace(b"/K 6 0 R",b"/K [6 0 R %d 0 R]"%n)
    return base(b"",objects,True),number


def compare(allowed, legacy, mixed):
    failures=[]
    checks=Counter()
    expect={}
    with tempfile.TemporaryDirectory() as name:
        for parent,row in allowed.items():
            for child in list(allowed)+["content"]:
                marker = row.get(child)
                for mode in ["one"]+(["inline"] if marker=="∅*" else [])+(["twice"] if marker=="0..1" else []):
                    data,number = combination(parent,child,legacy,mixed,mode)
                    file = f"pair{len(expect)}.pdf"
                    Path(name,file).write_bytes(data)
                    expect[file] = (number,parent,child,mode,marker is None or mode!="one")
        proc = subprocess.run([*core.CHECK,"validate",name],timeout=300,capture_output=True)
        assert proc.returncode==1,(proc.returncode,proc.stderr[:500])
        for raw in proc.stdout.splitlines():
            item=json.loads(raw)
            number,parent,child,mode,forbidden=expect.pop(item["relative"])
            report = item["report"]
            assert report["Completed"] and not report["OmittedIssues"], (parent,child,report)
            code = "structure.multiplicity" if mode=="twice" else "structure.relationship"
            # Check only the target edge. The parent is deliberately put
            # at the root to isolate it from inherited containment rules.
            rejected = any(i["Code"]==code and i["ObjectNumber"]==number for i in report["Issues"])
            if rejected!=forbidden:
                failures.append([parent,child,mode,forbidden])
            checks[mode]+=1
    assert not expect
    return dict(counts=checks,mismatches=failures)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--references",type=Path,default=Path("spec/pdfs"))
    args=parser.parse_args()
    newer=reference(args.references/"ISO_32000-2_sponsored_EC3.pdf",963,987)
    mixed=reference(args.references/"ISO-TS-32005-2023-sponsored.pdf",14,46)
    assert (len(newer),len(mixed))==(41,52)
    legacy=set(mixed)-set(newer)
    results = {"base":compare(newer,legacy,False),"profile":compare(mixed,legacy,True)}
    args.out.write_text(json.dumps(results,indent=2)+"\n",encoding="utf-8")
    print(json.dumps(results))
    return int(any(r["mismatches"] for r in results.values()))


if __name__=="__main__":
    raise SystemExit(main())
