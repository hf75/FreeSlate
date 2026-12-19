"""Reconstruct the size of every indexed image from the corpus independently."""
import argparse
from collections import Counter
import hashlib
import io
import json
from pathlib import Path
import re

import pymupdf
import pypdf

ROOT = Path(__file__).resolve().parents[2]
OFFICE = ROOT / "artifacts/fidelity/docx"


def key(doc, n, k):
    kind, value = doc.xref_get_key(n,k)
    if kind == "xref":
        return doc.xref_object(int(value.split()[0]),compressed=False)
    return value


def component_count(doc,n):
    if key(doc,n,"ImageMask") == "true":
        return 1
    space = key(doc,n,"ColorSpace")
    family = re.search(r"/([A-Za-z0-9]+)",space)
    if not family:
        raise ValueError(f"Unresolved colour space in object {n}")
    name = family[1]
    if name == "ICCBased":
        ref = re.search(r"/ICCBased\s+(\d+)\s+\d+\s+R",space)
        return int(key(doc,int(ref[1]),"N"))
    if name == "DeviceN":
        array = re.search(r"/DeviceN\s*\[([^\]]*)\]",space)
        return len(re.findall(r"/[^\s/]+",array[1]))
    return {"DeviceGray":1,"DeviceRGB":3,"DeviceCMYK":4,"Indexed":1,"CalRGB":3,
            "CalGray":1,"Separation":1,"Lab":3}[name]


def read(prefix):
    total = Counter()
    summary = Counter()
    exceptions = []
    discrepancy = []
    for group in ("generated","external","spec"):
        folder = ROOT/"spec" if group=="spec" else OFFICE/group
        path = prefix.with_name(prefix.name+"-"+group+".jsonl")
        with path.open(encoding="utf-8-sig") as src:
            for i,line in enumerate(src):
                entry = json.loads(line)
                data = (folder/entry["relative"]).read_bytes()
                if hashlib.sha256(data).hexdigest().upper()!=entry["hash"].upper():
                    raise ValueError(f"{group}/{i} changed")
                report = entry["report"]
                stats = report["Images"]
                summary.update(stats)
                counts = Counter(Files=1)
                issues = {x["ObjectNumber"] for x in report["Issues"] if x["Code"]=="ImageDataLength"}
                excess = set()
                extra = None
                with pymupdf.open(stream=data,filetype="pdf") as doc:
                    if doc.is_repaired or doc.needs_pass:
                        raise ValueError(f"Cannot audit {group}/{i}")
                    for n in range(1,doc.xref_length()):
                        if not doc.xref_is_stream(n) or key(doc,n,"Subtype")!="/Image":
                            continue
                        counts["Images"] += 1
                        if key(doc,n,"ImageMask")=="true":
                            counts["Stencils"] += 1
                        if doc.xref_get_key(n,"SMask")[0]=="xref":
                            counts["SoftMasks"] += 1
                        filters = re.findall(r"/([A-Za-z0-9]+)",key(doc,n,"Filter"))
                        if filters and filters[-1] in ("DCTDecode","JPXDecode","JBIG2Decode"):
                            mode = {"DCTDecode":"Jpeg","JPXDecode":"Jpeg2000","JBIG2Decode":"Jbig2"}[filters[-1]]
                            counts[mode] += 1
                            continue
                        w,h = int(key(doc,n,"Width")),int(key(doc,n,"Height"))
                        bpc = key(doc,n,"BitsPerComponent")
                        bits = 1 if bpc=="null" else int(bpc)
                        components = component_count(doc,n)
                        expected = h*((w*bits*components+7)//8)
                        raw = doc.xref_stream(n)
                        actual = len(raw)
                        counts["PackedGrids"] += 1
                        counts["DecodedBytes"] += actual
                        counts["ExpectedBytes"] += expected
                        if actual!=expected:
                            excess.add(n)
                            if extra is None:
                                extra = pypdf.PdfReader(io.BytesIO(data))
                            second = extra.get_object(n).get_data()
                            if second != raw:
                                raise ValueError("Reference decoders disagree")
                            outside = False
                            if n in extra.xref.get(0,{}):
                                start = data.index(b"stream",extra.xref[0][n])+6
                                start += 2 if data[start:start+2]==b"\r\n" else 1
                                end = start+int(key(doc,n,"Length"))
                                outside = data[end:end+12].startswith((b"\r\nendstream",b"\nendstream",b"\rendstream"))
                            exceptions.append(dict(group=group,index=i,object=n,width=w,height=h,components=components,
                                              bits=bits,expected=expected,observed=actual,independent=len(second),
                                              encrypted=extra.is_encrypted,extraLF=raw[expected:]==b"\n",outsideEOL=outside))
                total.update(counts)
                if (any(counts[k]!=stats[k] for k in ("Images","Stencils","SoftMasks","Jpeg","Jpeg2000","Jbig2"))
                        or counts["PackedGrids"]!=stats["Packed"]+stats["Streamed"]+stats["Unverified"] or excess!=issues):
                    discrepancy.append([group,i,dict(counts),stats,sorted(excess),sorted(issues)])
    return dict(pymupdf=pymupdf.VersionBind,pypdf=pypdf.__version__,native=summary,independent=total,
                extentExceptions=exceptions,discrepancies=discrepancy)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--corpus",type=Path,required=True)
    parser.add_argument("--out",type=Path,required=True)
    args = parser.parse_args()
    pymupdf.TOOLS.mupdf_display_warnings(False)
    pymupdf.TOOLS.mupdf_display_errors(False)
    comparison = read(args.corpus)
    args.out.write_text(json.dumps(comparison,indent=2)+"\n",encoding="utf-8")
    print(comparison["independent"])
    print("exceptions",len(comparison["extentExceptions"]),"differences",len(comparison["discrepancies"]))
    if comparison["discrepancies"]:
        raise SystemExit(1)


if __name__=="__main__":
    main()
