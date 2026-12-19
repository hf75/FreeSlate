"""Independent check of stream counts, filter declarations and sample bytes.

Use only local generated fixtures and the hash-checked validation manifests.
The output contains aggregate counts and case numbers, never stream content.
"""
import argparse
import base64
import collections
import hashlib
import io
import itertools
import json
import logging
from pathlib import Path
import random
import re
import subprocess
import tempfile
import zlib

import PIL
from PIL import Image
import pymupdf
import pypdf

import test_pdf as core
from test_document import catalog
from test_validation import base
from test_filter_validation import lzw

ROOT = Path(__file__).resolve().parents[2]
DOCUMENTS = ROOT / "artifacts/fidelity/docx"
KINDS = {"AHx":"ASCIIHexDecode","A85":"ASCII85Decode","Fl":"FlateDecode","LZW":"LZWDecode",
         "DCT":"DCTDecode","CCF":"CCITTFaxDecode","RL":"RunLengthDecode"}
COUNT = collections.Counter


def decl(doc, number, field):
    kind, raw = doc.xref_get_key(number, field)
    if kind == "xref":
        raw = doc.xref_object(int(raw.split()[0]),compressed=False)
    if kind == "null":
        return []
    def lookup(match):
        return doc.xref_object(int(match[1]),compressed=False)
    raw = re.sub(r"(\d+) \d+ R\b",lookup,raw)
    return [KINDS.get(word,word) for word in re.findall(r"/([A-Za-z0-9]+)",raw)]


def corpus(prefix):
    measured = COUNT()
    native = COUNT()
    reference = COUNT()
    differences = []
    peak = 0
    for collection in ("generated","external","spec"):
        manifest = prefix.with_name(prefix.name+"-"+collection+".jsonl")
        folder = ROOT/"spec" if collection == "spec" else DOCUMENTS/collection
        with manifest.open(encoding="utf-8-sig") as src:
            for index,line in enumerate(src):
                entry = json.loads(line)
                report = entry["report"]
                stats = dict(report["Filters"])
                called = stats.pop("Stages")
                peak = max(peak,stats.pop("LongestChain"))
                measured.update(stats)
                native.update(called)
                data = (folder/entry["relative"]).read_bytes()
                if hashlib.sha256(data).hexdigest().upper() != entry["hash"].upper():
                    raise ValueError(f"{collection}/{index} changed")
                measured["documents"] += 1
                local = COUNT()
                with pymupdf.open(stream=data,filetype="pdf") as doc:
                    if doc.is_repaired or doc.needs_pass:
                        measured["unavailable"] += 1
                        continue
                    streams = 0  # indexed separately from inline occurrences
                    for n in range(1,doc.xref_length()):
                        if not doc.xref_is_stream(n):
                            continue
                        streams += 1
                        key = "Filter" if doc.xref_get_key(n,"F")[0]=="null" else "FFilter"
                        local.update(decl(doc,n,key))
                measured["independentStreams"] += streams
                reference.update(local)
                delta = COUNT(called)
                delta.subtract(local)
                if streams != stats["Streams"] or any(v<0 for v in delta.values()) or (
                        not stats["InlineImages"] and any(delta.values())):
                    differences.append([collection,index,streams,stats["Streams"],dict(+delta),dict(-delta)])
                if stats["InlineImages"]:
                    measured["documentsWithInlineImages"] += 1
                    if stats["InlineImages"] != report["ContentOperators"].get("BI",0):
                        measured["differentInlineCounts"] += 1
    return dict(counts=measured,longest=peak,stages=native,independentStreamStages=reference,
                additionalInline=native-reference,disagreements=differences)


def pack(codes,width):
    bits = "".join(format(k,f"0{width}b") for k in codes)
    bits += "0" * (-len(bits)%8)
    return int(bits,2).to_bytes(len(bits)//8,"big")


def tiff_payload(rng,channels,bits):
    rows = []
    packed = []
    maxvalue = 1 << bits
    for _ in range(7):
        row = [rng.randrange(maxvalue) for _ in range(channels*9)]
        rows.append(pack(row,bits))
        packed.append(pack([(value - (row[i-channels] if i>=channels else 0))%maxvalue
                            for i,value in enumerate(row)],bits))
    return b"".join(rows),b"".join(packed)


def png_payload(rng,channels,bits):
    unit = (bits*channels+7)//8
    stride = (9*channels*bits+7)//8
    prev = bytes(stride)
    encoded = bytearray()
    decoded = bytearray()
    for mode in list(range(5))*2:
        encoded.append(mode)
        row = rng.randbytes(stride)
        decoded.extend(row)
        for i,value in enumerate(row):
            a,c = (row[i-unit],prev[i-unit]) if i>=unit else (0,0)
            b = prev[i]
            p = a+b-c
            paeth = min((a,b,c),key=lambda x:abs(p-x))
            delta = (0,a,b,(a+b)//2,paeth)[mode]
            encoded.append((value-delta)&255)
        prev = row
    return bytes(decoded),bytes(encoded)


def encode(data,key):
    if key == "FlateDecode":
        return zlib.compress(data)
    if key == "ASCIIHexDecode":
        return data.hex().encode()+b">"
    if key == "ASCII85Decode":
        return base64.a85encode(data)+b"~>"
    if key == "LZWDecode":
        return lzw([256,*data,257])
    if key == "RunLengthDecode":
        return b"".join(bytes((len(row)-1,))+row for row in
                        (data[i:i+127] for i in range(0,len(data),127)))+b"\x80"
    if key == "Crypt":
        return data
    raise ValueError(key)


def samples():
    rng = random.Random(320002)
    general = ("FlateDecode","ASCIIHexDecode","ASCII85Decode","LZWDecode","RunLengthDecode")
    for n in (1,2,3):
        for chain in itertools.permutations(general,n):
            raw = rng.randbytes(128+rng.randrange(32))
            current = raw
            for key in reversed(chain):
                current = encode(current,key)
            yield "envelopes",chain,[],raw,current
    for length in (4,5,8,11,15,16):
        chain = ("Crypt",)+tuple(itertools.islice(itertools.cycle(("ASCII85Decode","FlateDecode","RunLengthDecode")),length-1))
        raw = rng.randbytes(523)
        current = raw
        for key in reversed(chain):
            current = encode(current,key)
        yield "identity",chain,[],raw,current
    for length in (0,1,253,254,255,256,765,766,767,768,1790,1791,1792,3700):
        raw = rng.randbytes(length)
        for early in (0,1):
            values = [256]+list(raw)+[257]
            yield "lzw"+str(early),("LZWDecode",),[f"/EarlyChange {early}"],raw,lzw(values,early)
    for channels,bits,kind in itertools.product((1,2,3,4,5),(1,2,4,8,16),("tiff","png")):
        raw,encoded = (tiff_payload if kind=="tiff" else png_payload)(rng,channels,bits)
        dp = f"/Predictor {2 if kind=='tiff' else 15} /Columns 9 /Colors {channels} /BitsPerComponent {bits}"
        for compression in ("FlateDecode","LZWDecode"):
            data = encode(encode(encoded,compression),"ASCII85Decode")
            yield kind+"-"+compression,("ASCII85Decode",compression),[None,dp],raw,data
    for literal in (b"A",b"41>",b"FF>",b"\x00*\x80"):
        out = io.BytesIO()
        Image.frombytes("L",(len(literal),1),literal).save(out,"JPEG",quality=100,subsampling=0)
        data = out.getvalue()
        with Image.open(io.BytesIO(data)) as decoded:
            assert decoded.tobytes()==literal
        if literal==b"A":
            yield "jpeg",("DCTDecode",),[],literal,data
        elif literal.endswith(b">"):
            yield "jpeg",("DCTDecode","ASCIIHexDecode"),[],bytes.fromhex(literal[:-1].decode()),data
        else:
            yield "jpeg",("DCTDecode","RunLengthDecode"),[],b"*",data


def build(entries,modern):
    records = {}
    references = []
    for i,(_,chain,parameters,_,encoded) in enumerate(entries):
        name = f"doc{i:04d}".encode()
        key = 5+2*i
        references.append(b"("+name+b") %d 0 R" % key)
        records[key] = (b"<< /Type /Filespec /F (%s) /UF (%s) /EF << /F %d 0 R /UF %d 0 R >> >>"
                        % (name,name,key+1,key+1))
        filters = ["/"+k for k in chain]
        options = [f"<< {value} >>" if value else "null" for value in parameters]
        def component(values):
            return values[0] if len(values)==1 else "["+" ".join(values)+"]"
        parms = " /DecodeParms "+component(options) if options else ""
        attrs = "/Type /EmbeddedFile /Subtype /application#2Foctet-stream /Filter "+component(filters)+parms
        records[key+1] = core.stream(encoded,attrs.encode())
    records[1] = catalog(b"/Names << /EmbeddedFiles << /Names [" + b" ".join(references)+b"] >> >>")
    return base(extra=records,v20=modern)


def compare():
    counts = collections.defaultdict(COUNT)
    allcases = list(samples())
    documents = 0
    inputs = 0
    stages = COUNT()
    difference = []
    with tempfile.TemporaryDirectory() as path:
        target = Path(path)/"pipeline.pdf"
        for version in ("1.7","2.0"):
            for start in range(0,len(allcases),44):
                entries = allcases[start:start+44]
                blob = build(entries,version=="2.0")
                target.write_bytes(blob)
                documents += 1
                def run(cmd):
                    p = subprocess.run([*core.CHECK,cmd,target],capture_output=True,timeout=90)
                    if p.returncode:
                        raise ValueError(f"{version}/{start} "+(p.stdout+p.stderr)[:1024].decode(errors="replace"))
                    if target.read_bytes()!=blob:
                        raise RuntimeError("Modified fixture")
                    return json.loads(p.stdout)
                observed = run("validate")
                stats = observed["Filters"]
                expected = COUNT(k for _,chain,*_ in entries for k in chain)
                assert stats["Stages"]==expected and stats["Filtered"]==len(entries)
                assert stats["Cascades"]==sum(len(e[1])>1 for e in entries)
                assert stats["LongestChain"]==max(len(e[1]) for e in entries)
                stages.update(expected)
                attachments = run("inspect")["Attachments"]
                assert len(attachments)==len(entries)
                py = pypdf.PdfReader(io.BytesIO(blob),strict=True)
                with pymupdf.open(stream=blob,filetype="pdf") as mu:
                    assert not mu.is_repaired
                    for i,(category,chain,params,raw,encoded) in enumerate(entries):
                        oid = 6+2*i
                        counts[category]["tested"] += 1
                        inputs += len(raw)
                        if attachments[i]["Hash"]!=hashlib.sha256(raw).hexdigest().upper():
                            raise ValueError(f"{version}/{start+i}/{category} native byte mismatch")
                        counts[category]["native"] += 1
                        assert mu.xref_stream_raw(oid)==encoded
                        for library,read in [("mupdf",lambda: mu.xref_stream(oid)),
                                            ("pypdf",lambda: py.get_object(oid).get_data())]:
                            try:
                                data = read()
                                status = "match" if data==raw else "different"
                            except (ValueError,TypeError,NotImplementedError,IndexError,pypdf.errors.PyPdfError,
                                    zlib.error,RuntimeError,AssertionError,OverflowError) as err:
                                status = type(err).__name__
                            counts[category][library+"."+status] += 1
                            if status!="match":
                                difference.append([version,start+i,category,library,status])
    return dict(documents=documents,expectedBytes=inputs,stages=stages,cases=counts,referenceDifferences=difference)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--corpus",type=Path,help="prefix of the three matching validation manifests")
    parser.add_argument("--out",type=Path,required=True)
    opt = parser.parse_args()
    pymupdf.TOOLS.mupdf_display_warnings(False)
    pymupdf.TOOLS.mupdf_display_errors(False)
    logging.getLogger("pypdf").setLevel(logging.ERROR)
    report = dict(pymupdf=pymupdf.VersionBind,pypdf=pypdf.__version__,pillow=PIL.__version__,
                  editions=["1.7","2.0"],synthetic=compare())
    if opt.corpus:
        report["corpus"] = corpus(opt.corpus)
    opt.out.write_text(json.dumps(report,indent=2)+"\n",encoding="utf-8")
    totals = COUNT()
    for results in report["synthetic"]["cases"].values():
        totals.update(results)
    print("synthetic",dict(totals))
    if opt.corpus:
        reference = report["corpus"]
        print("corpus",reference["counts"])
        if reference["disagreements"] or reference["counts"].get("unavailable"):
            raise SystemExit("Unreconciled stream inventory")


if __name__=="__main__":
    main()
