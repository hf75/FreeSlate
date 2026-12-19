"""Independent check of Type 3 width findings in a validation run using pypdf."""
from collections import Counter
import json
from pathlib import Path
import re
import sys

import pypdf


def inspect(path):
    reader = pypdf.PdfReader(path)
    mismatches = set()
    for generation,entries in reader.xref.items():
        if generation == 65535:
            continue
        for number in entries:
            font = reader.get_object(pypdf.generic.IndirectObject(number,generation,reader))
            if not isinstance(font,dict) or font.get('/Subtype')!='/Type3':
                continue
            procedures = font["/CharProcs"]
            first = font["/FirstChar"]
            widths = font["/Widths"]
            enc = font["/Encoding"]
            if not isinstance(enc,dict):
                continue
            i = None
            for key in enc["/Differences"]:
                if isinstance(key,int):
                    i = key
                    continue
                if key in procedures and first<=i<first+len(widths):
                    proc = procedures[key]
                    tokens = re.sub(rb"%[^\r\n]*",b"",proc.get_data()).split(None,7)
                    assert tokens[2]==b"d0" or tokens[6]==b"d1"
                    metric = float(tokens[0])
                    width = float(widths[i-first])
                    if abs(width-metric)>max(1,abs(width))*1e-6:
                        mismatches.add((proc.indirect_reference.idnum,i,str(key),width,metric))
                i += 1
    return mismatches


def check(prefix):
    counts = Counter()
    failures = []
    identifiers = Counter()
    for kind in ("external","generated","spec"):
        for line in Path(f"{prefix}-{kind}.jsonl").read_text(encoding="utf-8-sig").splitlines():
            if "font.glyphMetric" not in line:
                continue
            entry = json.loads(line)
            root = Path(kind) if kind=="spec" else Path("artifacts/fidelity/docx",kind)
            path = root/entry["relative"]
            mismatches = inspect(path)
            counts["files"] += 1
            counts["codes"] += len(mismatches)
            identifiers.update(name for _,_,name,_,_ in mismatches)
            counts["zeroWidth"] += sum(width==0 for _,_,_,width,_ in mismatches)
            found = {(issue["ObjectNumber"],int(re.search(r"code (\d+)",issue["Message"])[1]))
                     for issue in entry["report"]["Issues"] if issue["Code"]=="font.glyphMetric"}
            expected = {(stream,code) for stream,code,_,_,_ in mismatches}
            counts["streams"] += len({stream for stream,_ in expected})
            if not found.issubset(expected) or {n for n,_ in expected}!={n for n,_ in found}:
                failures.append(entry["hash"])
    return dict(pypdf=pypdf.__version__,counts=counts,names=identifiers,failures=failures)


if __name__=="__main__":
    result = check(sys.argv[1])
    print(result["counts"],len(result["failures"]),"disagreements")
    Path(sys.argv[2]).write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    sys.exit(bool(result["failures"]))
