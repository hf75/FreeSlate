"""Independent byte, page and stream checks for large single-save updates."""
from argparse import ArgumentParser
from collections import Counter
import hashlib
import json
from pathlib import Path
import re
import struct
import subprocess
import tempfile
import zlib

import pymupdf as mu
import pypdf

import test_pdf as core
from test_rotation_revision import startxref


PERMANENT = bytes(range(16))
BRANCH = 64
WIDTHS = dict(Left=6,Bottom=3,Right=90,Top=45)


def generation(i):
    return 17 if i%37==0 else 0


def source(path, modern, pages, padding):
    """Two-level hierarchy, inherited paper and a shared content program."""
    groups = (pages+BRANCH-1)//BRANCH
    first = groups+4
    offsets = [(0,65535)]
    with path.open("xb") as f:
        def add(i,data,gen=0):
            if i!=len(offsets):
                raise ValueError("Object order")
            offsets.append((f.tell(),gen))
            f.write(b"%d %d obj\n"%(i,gen)+data+b"\nendobj\n")

        f.write((b"%PDF-2.0\n" if modern else b"%PDF-1.7\n")+b"%\xe1\xe2\xe3\xe4\n")
        add(1,b"<< /Type /Catalog /Pages 2 0 R >>")
        kids = b" ".join(b"%d 0 R"%(4+j) for j in range(groups))
        add(2,b"<< /Type /Pages /Resources << >> /MediaBox [0 0 96 48] /Count %d /Kids ["%pages+kids+b"] >>")
        add(3,core.stream(b"1 0 0 rg 6 3 19 14 re f"))
        for j in range(groups):
            group = range(j*BRANCH,min(pages,(j+1)*BRANCH))
            kids = b" ".join(b"%d %d R"%(first+i,generation(i)) for i in group)
            add(4+j,b"<< /Type /Pages /Parent 2 0 R /Count %d /Kids ["%len(group)+kids+b"] >>")
        marker = b"/Private (endobj % harmless "+b"z"*padding+b")"
        for i in range(pages):
            add(first+i,b"<< /Type /Page /Parent %d 0 R /Contents 3 0 R "%(4+i//BRANCH)+marker+b" >>",generation(i))
        xref = f.tell()
        ids = PERMANENT.hex().encode()
        entries = b"/Root 1 0 R /ID [<"+ids+b"> <"+ids+b">] /Size %d"%(len(offsets)+int(modern))
        if modern:
            rows = b"".join(struct.pack(">BIH",int(i!=0),at,gen) for i,(at,gen) in
                            enumerate(offsets+[(xref,0)]))
            add(len(offsets),core.stream(zlib.compress(rows),b"/Type /XRef /W [1 4 2] /Filter /FlateDecode "+entries))
        else:
            f.write(b"xref\n0 %d\n0000000000 65535 f \n"%len(offsets))
            for at,gen in offsets[1:]:
                f.write(b"%010d %05d n \n"%(at,gen))
            f.write(b"trailer\n<< "+entries+b" >>\n")
        f.write(b"startxref\n%d\n%%%%EOF\n"%xref)
    return first,xref


def addresses(data, modern, prefix, previous):
    xref = startxref(data)
    tail = data[xref:]
    if not re.search(rb"/Prev\s+%d\b"%previous,tail):
        raise ValueError("Unexpected previous offset")
    found = {}
    if modern:
        header,body = tail.split(b"stream\n",1)
        if b"/Type /XRef" not in header or b"/W [1 4 2]" not in header:
            raise ValueError("Unexpected cross-reference stream")
        runs = list(map(int,re.search(rb"/Index\s*\[([^\]]+)\]",header)[1].split()))
        length = int(re.search(rb"/Length\s+(\d+)",header)[1])
        if length!=sum(runs[1::2])*7 or not body[length:].startswith(b"\nendstream"):
            raise ValueError("Wrong length")
        rows = iter(struct.iter_unpack(">BIH",body[:length]))
        for start,count in zip(runs[::2],runs[1::2],strict=True):
            for number in range(start,start+count):
                kind,at,gen = next(rows)
                if kind!=1 or number in found:
                    raise ValueError("Invalid replacement")
                found[number] = at,gen
        if not any(at==xref for at,gen in found.values()):
            raise ValueError("Cross-reference stream missing from its own index")
    else:
        pos = len(b"xref\n")
        if not tail.startswith(b"xref\n"):
            raise ValueError("Missing new cross-reference table")
        while not tail.startswith(b"trailer",pos):
            end = tail.index(b"\n",pos)
            start,count = map(int,tail[pos:end].split())
            pos = end+1
            for number in range(start,start+count):
                row = tail[pos:pos+20]
                if not re.fullmatch(rb"\d{10} \d{5} n \n",row) or number in found:
                    raise ValueError("Invalid replacement row")
                found[number] = int(row[:10]),int(row[11:16])
                pos += 20
    for n,(at,gen) in found.items():
        if at<prefix or not data.startswith(b"%d %d obj\n"%(n,gen),at):
            raise ValueError("Wrong absolute object address")
    return found


def compare(work, pages, padding, modern):
    name = "2.0" if modern else "1.7"
    src,dst,edit = (work/(name+part) for part in ("-before.pdf","-after.pdf",".json"))
    first,previous = source(src,modern,pages,padding)
    size = src.stat().st_size
    with src.open("rb") as f:
        digest = hashlib.file_digest(f,"sha256").digest()
    changes = { "Metadata": {"Titles":{"x-default":"Revision check"}},
                "Pages":[dict(Page=i+1,Rotation=(1+i%3)*90,CropBox=WIDTHS) for i in range(pages)] }
    edit.write_text(json.dumps(changes,separators=(",",":")),encoding="utf-8")
    del changes
    run = subprocess.run([*core.CHECK,"amend",src,dst,edit],capture_output=True,timeout=900)
    if run.returncode:
        raise ValueError(run.stderr[:160])
    with src.open("rb") as f:
        if digest!=hashlib.file_digest(f,"sha256").digest():
            raise ValueError("Input changed")
    data = dst.read_bytes()
    if digest!=hashlib.sha256(memoryview(data)[:size]).digest():
        raise ValueError("Prefix changed")
    found = addresses(data,modern,size,previous)
    if data.count(b"/Private (endobj % harmless ")!=pages*2:
        raise ValueError("Private entry was not preserved")
    if any(found[first+i][1]!=generation(i) for i in range(pages)):
        raise ValueError("Replacement generation")
    del data
    counts = Counter(pages=pages,sourceBytes=size,appendedBytes=dst.stat().st_size-size,
                     entries=len(found),nonzero=sum(gen!=0 for _,gen in found.values()))
    with dst.open("rb") as binary, mu.open(dst) as pdf:
        independent = pypdf.PdfReader(binary,strict=True)
        if pdf.is_repaired or len(pdf)!=pages or len(independent.pages)!=pages:
            raise ValueError("Page count or repair")
        a,b = independent.trailer["/ID"]
        if a.original_bytes!=PERMANENT or b.original_bytes==PERMANENT:
            raise ValueError("Wrong identifiers")
        if independent.xmp_metadata.dc_title["x-default"]!="Revision check":
            raise ValueError("Missing metadata")
        for i,p in enumerate(independent.pages):
            angle = (1+i%3)*90
            if (p.indirect_reference.idnum,p.indirect_reference.generation)!=(first+i,generation(i)):
                raise ValueError("Page references")
            if tuple(p.cropbox)!=(6,3,90,45) or p.rotation!=angle:
                raise ValueError("Unexpected page geometry")
            ref = pdf[i]
            w,h = (42,84) if angle!=180 else (84,42)
            if ref.rotation!=angle or (ref.rect.width,ref.rect.height)!=(w,h):
                raise ValueError("Unexpected display geometry")
            if i%BRANCH==0 or i==pages-1:
                pic = ref.get_pixmap()
                x,y = {90:(5,6),180:(74,5),270:(35,74)}[angle]
                if pic.pixel(x,y)!=(255,0,0):
                    raise ValueError("Paint lost after rotation")
                counts["sampled"] += 1
        counts["lastObject"] = max(found)
    return dict(edition=name,**counts)


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("--pages",type=int,default=65536)
    parser.add_argument("--padding",type=int,default=512)
    parser.add_argument("--out",type=Path,required=True)
    args = parser.parse_args()
    if not (1<=args.pages<=100000 and 0<=args.padding<=16000 and (args.padding+360)*args.pages<=120_000_000):
        parser.error("Choose a supported positive page count and payload")
    with tempfile.TemporaryDirectory() as work:
        results = []
        for modern in (False,True):
            results.append(compare(Path(work),args.pages,args.padding,modern))
            print(json.dumps(results[-1]),flush=True)
    args.out.write_text(json.dumps(results,indent=2)+"\n",encoding="utf-8")


if __name__=="__main__":
    main()
