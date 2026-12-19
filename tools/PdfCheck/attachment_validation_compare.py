"""Independent, local inspection of ISO 32000 embedded files and collection bindings."""
import argparse
from collections import Counter
import hashlib
from io import BytesIO
import json
from pathlib import Path
import random
import re
import subprocess
import tempfile
import zlib

import pymupdf as mu
import pypdf

import test_pdf as core
from test_associated import spec
from test_document import catalog
from test_validation import base


ROOT = Path(__file__).resolve().parents[2]


def verify(ok, value):
    if not ok:
        raise ValueError(value)


def digest(data):
    return hashlib.md5(data, usedforsecurity=False).digest()


def make(modern, batch):
    rng = random.Random(6592+batch)
    items, names, linked = {}, [], []
    for row in range(16):
        n = 5+5*row
        label = f"{row:02}".encode("ascii")
        names += [b"("+label+b"a) %d 0 R" % n, b"("+label+b"b) %d 0 R" % n]
        if modern and row % 2:
            linked.append(b"%d 0 R" % n)
        items[n] = (b"<< /Type /Filespec /F (fallback) /UF (item"+label+b") "
                    b"/EF << /F %d 0 R /UF %d 0 R >> " % (n+1,n+2) +
                    b"/RF << /UF [(alternate) %d 0 R (third) %d 0 R] >> " % (n+1,n+3) +
                    b"/CI %d 0 R " % (n+4) + (b"/AFRelationship /Data " if modern and row % 2 else b"") + b">>")
        for pos in range(3):
            obj = n+pos+1
            raw = rng.randbytes(rng.randint(0, 16383)) + (b"payload" * (37*row))
            packed = (pos+row) % 3
            encoded = zlib.compress(raw) if packed else raw
            corrupt = (batch*48+3*row+pos)
            size = len(raw)+int(corrupt % 13 == 0)
            md5 = digest(raw if corrupt % 7 else raw+b"*").hex().encode()
            media = b"/Subtype /application#2Foctet-stream " if pos != 2 or packed else b""
            items[obj] = core.stream(encoded,
                (b"/Type /EmbeddedFile " if packed else b"") + media +
                (b"/Filter /FlateDecode " if packed else b"") +
                b"/Params << /ModDate (D:20260101) /Size %d /CheckSum <%s> >>" % (size,md5))
            if pos == 1:
                field = len(encoded) + int(row % 3 == 0) if modern else size + int(row % 3 == 0)
                items[n+4] = b"<< /length << /P (bytes ) /D %d >> /title (item%s) >>" % (field,label)
    policy = b"/AF ["+b" ".join(linked)+b"]" if linked else b""
    items[1] = catalog(b"/Names << /EmbeddedFiles << /Names [" + b" ".join(names) + b"] >> >> "
                       b"/Collection << /Schema << /length << /N (Length) /Subtype /" +
                       (b"CompressedSize" if modern else b"Size") +
                       b" >> /title << /Subtype /F /N (Name) >> >> >> " + policy)
    return base(extra=items,v20=modern)


def run(source, data, command="validate", args=()):
    source.write_bytes(data)
    proc = subprocess.run([*core.CHECK,command,source,*args],capture_output=True,timeout=60)
    verify(proc.returncode in (0,1,3) and source.read_bytes()==data, (command,proc.returncode))
    return json.loads(proc.stdout)


def compare_files(source, counts):
    for modern in (False,True):
        for batch in range(8):
            data = make(modern,batch)
            native = run(source, data)
            stats = native["Attachments"]
            check = pypdf.PdfReader(BytesIO(data),strict=True)
            entries = check.root_object["/Names"]["/EmbeddedFiles"]["/Names"]
            uses = check.root_object.get("/AF",[])
            distinct = {entry.idnum:entry.get_object() for entry in entries[1::2]}
            findings, streams = set(), {}
            with mu.open(stream=data,filetype="pdf") as doc:
                verify(not doc.is_repaired, batch)
                verify(len(entries)//2==doc.embfile_count(), "Name tree membership")
                for n,item in distinct.items():
                    ef = item["/EF"]
                    related = item["/RF"]["/UF"]
                    for ref in [ef.raw_get("/F"), ef.raw_get("/UF"), *related[1::2]]:
                        streams[ref.idnum]=ref.get_object()
                    primary = ef["/UF"]
                    physical = len(doc.xref_stream_raw(ef.raw_get("/UF").idnum))
                    value = physical if modern else primary["/Params"]["/Size"]
                    cells = item["/CI"]
                    if value != cells["/length"]["/D"] or cells["/title"] != item["/UF"]:
                        findings.add((n,"attachment.derivedValue"))
                size = 0
                for n,stream in streams.items():
                    content = stream.get_data()
                    verify(content==doc.xref_stream(n), ("decoded data",n))
                    size += len(content)
                    attrs = stream["/Params"]
                    if attrs["/Size"]!=len(content):
                        findings.add((n,"attachment.sizeMismatch"))
                    if attrs["/CheckSum"].original_bytes!=digest(content):
                        findings.add((n,"attachment.checksumMismatch"))
            actual = {(e["ObjectNumber"],e["Code"]) for e in native["Issues"] if e["Severity"]=="Error"}
            verify(findings==actual and native["Completed"], (modern,batch,findings ^ actual))
            expected = dict(Uses=len(entries)//2+len(uses),Specifications=len(distinct),
                            AssociatedSpecifications=len(uses),AvailableStreams=len(streams),LinkedStreams=len(streams),
                            CheckedBytes=size,CheckedDigests=len(streams),CheckedSizes=len(streams),
                            RelatedEntries=len(distinct)*2,ComparedValues=len(distinct)*2)
            for key, value in expected.items():
                verify(stats[key]==value, (key,stats[key],value))
            counts.update(expected)
            counts["fileSets"] += 1
            counts.update(e for _,e in findings)


def compare_media(source, counts):
    # Generate every printable byte in the middle of a subtype, with PDF
    # escapes for all variable bytes. RFC 2045 token syntax, then EC3 #155.
    token = re.compile(rb"[A-Za-z0-9!#$%&'*+.^_\x60{|}~-]")
    for modern in (False,True):
        names, extra, expected = [], {}, set()
        for i in range(1,128):
            n = 5+2*(i-1)
            names.append(b"(item%03d) %d 0 R" % (i,n))
            extra[n] = spec(b"example.bin", n+1)
            extra[n+1] = core.stream(b"", b"/Type /EmbeddedFile /Subtype /application#2Fx#%02Xy" % i)
            if not token.fullmatch(bytes([i])) or modern and i==35:
                expected.add(n+1)
        extra[1] = catalog(b"/Names << /EmbeddedFiles << /Names ["+b" ".join(names)+b"] >> >>")
        data = base(extra=extra,v20=modern)
        result = run(source, data)
        actual = {e["ObjectNumber"] for e in result["Issues"] if e["Code"]=="attachment.mediaType"}
        verify(expected==actual, (modern,expected ^ actual))
        counts["mediaTokens"] += len(names)
        counts["mediaRejected"] += len(expected)


def tree(*children):
    names, items = [], {}
    for i, data in enumerate(children):
        n = 5+2*i
        names.append(b"(child%03d) %d 0 R" % (i,n))
        items[n] = spec(b"example.pdf",n+1)
        items[n+1] = core.stream(zlib.compress(data), b"/Type /EmbeddedFile /Filter /FlateDecode "
                                  b"/Subtype /application#2Fpdf")
    items[1] = catalog(b"/Names << /EmbeddedFiles << /Names [" + b" ".join(names) + b"] >> >>")
    return base(extra=items,v20=True)


def compare_trees(source, counts):
    leaves = [base(v20=i%2==1) for i in range(10)]
    for level in range(1,6):
        data = tree(*leaves)
        for _ in range(1,level):
            data = tree(base(),data,base(v20=True))
        items = [(data,())]
        expected = {}
        while items:
            member, parent = items.pop()
            doc = pypdf.PdfReader(BytesIO(member),strict=True)
            index = doc.root_object.get("/Names",{}).get("/EmbeddedFiles",{}).get("/Names",[])
            with mu.open(stream=member,filetype="pdf") as m:
                verify(len(m)==len(doc.pages) and not m.is_repaired, ("pages",parent))
                verify(m.embfile_count()==len(index)//2, ("nested",parent))
                if parent:
                    expected[parent] = (len(member), len(doc.pages), doc.pdf_header[5:])
                for j, spec in enumerate(index[1::2]):
                    stream = spec.get_object()["/EF"]["/F"].get_data()
                    verify(stream==m.embfile_get(str(index[j*2])), ("child stream",j))
                    items.append((stream, parent+(j,)))
        for d in range(1,level+1):
            report = run(source, data, "embedded-check", ["--depth",str(d)])
            actual = {tuple(x["Path"]):(x["Bytes"],x["PagesExamined"],x["Version"]) for x in report["Documents"]}
            selected = {k:v for k,v in expected.items() if len(k)<=d}
            verify(all(x["Completed"] for x in report["Documents"]), ("incomplete",level,d))
            verify(actual==selected, ("selection",level,d))
            verify(report["AdmittedBytes"]==sum(v[0] for v in actual.values()),("admission",level,d))
            deferred = sum(len(k)==d+1 for k in expected)
            verify(deferred==report["BeyondDepth"] and report["Completed"]==(deferred==0), ("depth",level,d))
            counts.update({"nestedPasses":1,"nestedDocuments":len(selected),"deferred":deferred})


def corpus(prefix):
    counts,roles = Counter(), Counter()
    for group in ("generated","external","spec"):
        folder = ROOT/"spec" if group=="spec" else ROOT/"artifacts/fidelity/docx"/group
        with prefix.with_name(prefix.name+"-"+group+".jsonl").open(encoding="utf-8-sig") as src:
            for i,line in enumerate(src):
                entry = json.loads(line)
                data = (folder/entry["relative"]).read_bytes()
                verify(hashlib.sha256(data).hexdigest().upper()==entry["hash"].upper(), (group,i))
                stats = entry["report"]["Attachments"]
                verify(stats is not None, ("incomplete",group,i))
                counts["files"] += 1
                roles.update(stats["Roles"])
                with mu.open(stream=data,filetype="pdf") as doc:
                    verify(not doc.is_repaired and not doc.needs_pass,("open",group,i))
                    tree_count = doc.embfile_count()
                    embedded = sum(doc.xref_get_key(n,"Type")[1]=="/EmbeddedFile"
                                   for n in range(1,doc.xref_length()) if doc.xref_is_stream(n))
                    verify(stats["Roles"].get("EmbeddedFiles",0)==tree_count, ("tree",group,i))
                    verify(stats["EmbeddedStreams"]>=embedded, ("stream",group,i))
                    if stats["Roles"].get("FileAttachment",0) or tree_count:
                        checks = pypdf.PdfReader(BytesIO(data),strict=True)
                        reference = []
                        for page in checks.pages:
                            for raw in page.get("/Annots",pypdf.generic.ArrayObject()).get_object():
                                annotation = raw.get_object()
                                if annotation.get("/Subtype")=="/FileAttachment":
                                    reference.append(annotation["/FS"])
                        verify(len(reference)==stats["Roles"].get("FileAttachment",0),("attachments",group,i))
                        counts["fileAnnotations"] += len(reference)
                        if tree_count:
                            index = checks.root_object["/Names"]["/EmbeddedFiles"]["/Names"]
                            reference.extend(item.get_object() for item in index[1::2])
                        digests = []
                        for entry_spec in reference:
                            ef = entry_spec["/EF"]
                            key = "/UF" if "/UF" in ef else "/F"
                            stream = ef[key]
                            content = stream.get_data()
                            verify(content==doc.xref_stream(ef.raw_get(key).idnum),("member",group,i))
                            attrs = stream.get("/Params",pypdf.generic.DictionaryObject()).get_object()
                            if "/CheckSum" in attrs:
                                verify(attrs["/CheckSum"].original_bytes==digest(content),("checksum",group,i))
                                counts["verifiedDigests"] += 1
                            if "/Size" in attrs:
                                verify(attrs["/Size"]==len(content),("size",group,i))
                                counts["verifiedSizes"] += 1
                            digests.append(hashlib.sha256(content).hexdigest().upper())
                            counts["bytes"] += len(content)
                        proc = subprocess.run([*core.CHECK,"attachment-access",folder/entry["relative"]],
                                              capture_output=True,timeout=120)
                        verify(proc.returncode==0,("access",group,i))
                        verify(Counter(x["Initial"] for x in json.loads(proc.stdout))==Counter(digests),
                               ("payload",group,i))
                        counts["nativeMatches"] += len(digests)
                    counts.update({"members":tree_count,"typed":embedded,"streams":stats["EmbeddedStreams"],
                                   "specifications":stats["Specifications"],"definitions":stats["Fields"]})
    return {"counts":counts,"roles":roles}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--corpus",type=Path)
    args = parser.parse_args()
    counts = Counter()
    with tempfile.TemporaryDirectory() as work:
        source = Path(work)/"local.pdf"
        compare_files(source, counts)
        compare_media(source, counts)
        compare_trees(source, counts)
    summary = {"versions":{"mupdf":mu.VersionBind,"pypdf":pypdf.__version__},"synthetic":counts}
    if args.corpus:
        summary["corpus"] = corpus(args.corpus)
    args.out.write_text(json.dumps(summary, indent=2)+"\n", encoding="utf-8")
    print(json.dumps(summary))


if __name__=="__main__":
    main()
