"""Independent 7.5 comparisons on synthetic contiguous save chains and the local corpus.

The optional corpus scan records object positions and key presence only.
Neither passwords nor document text are copied into the report.
"""
import argparse
from collections import Counter
import hashlib
import io
import json
import logging
from pathlib import Path
import re
import subprocess
import tempfile

import pymupdf as mu
import pypdf

import test_pdf as core
from test_revisions import update
from test_validation import base
from test_file_syntax import appendix, packed, ROOT, IDS


def require(condition, label):
    if not condition:
        raise ValueError(label)


def chains(modern, n):
    tag = b"/ID [<" + b"41" * (16+n) + b"><" + b"42" * 17 + b">]"
    start = base(extra={5: b"(initial %d)" % n}, v20=modern)
    if modern:
        start = start[:start.index(b"/ID [")] + tag + start[start.index(b"] >>\nstartxref") + 1:]
    else:
        start = start.replace(ROOT, ROOT + b" " + tag)
    # Reserve 5, replace it, release, re-use with generation 1 and replace again.
    chain = [start]
    for obj, free, gen in [([(5, b"(present)")], [], 0), ([], [(0,5,65535),(5,0,1)], 0),
                           ([(5, b"(back)")], [(0,0,65535)], 1), ([(5, b"(again)")], [], 1)]:
        chain.append(appendix(chain[-1],obj,free=free,gen=gen,extra=tag))
    yield "table", chain, [5,5,4,5,5]

    prefixes = [packed(modern,prefix=b"7 0 8 4 ", values=b"120 90" + b" " * n)]
    for index in range(1,4):
        prefixes.append(appendix(prefixes[-1], [(4, core.stream(core.RED + b" " * index))],size=9))
    yield "stream", prefixes, [8] * len(prefixes)

    original = base(core.RED + b" " * n, v20=modern)
    trailer = ROOT + (b" " + IDS if modern else b"")
    hybrid = update(original,hybrid=True,trailer=trailer)
    yield "hybrid", [original, hybrid, update(hybrid,size=6,trailer=trailer)], [4,5,5]


def examine(prefix, count, stats):
    """Both parsers must open the precise original prefix without a repair."""
    with mu.open(stream=prefix, filetype="pdf") as doc:
        require(not doc.is_repaired and len(doc)==1,"MuPDF recovery")
        require(tuple(doc[0].rect)==(0,0,120,90),"MuPDF page rectangle")
        require(doc[0].get_pixmap().pixel(20,20) in ((255,0,0),(0,255,0)),"MuPDF page colour")
        require(sum(doc.xref_object(k)!="null" and bool(doc.xref_object(k)) for k in range(1,doc.xref_length())) == count,
                ("MuPDF object count",count,doc.xref_length()))
    pdf = pypdf.PdfReader(io.BytesIO(prefix),strict=True)
    require(len(pdf.pages)==1 and tuple(pdf.pages[0].mediabox)==(0,0,120,90),"pypdf page rectangle")
    require(pdf.pages[0].get_contents().get_data().rstrip() in (core.RED,b"0 1 0 rg 0 0 120 90 re f"),"pypdf stream")
    for generation, group in pdf.xref.items():
        for number, at in group.items():
            if number <= 0 or pdf.xref_free_entry.get(generation,{}).get(number):
                continue
            require(prefix[at:].startswith(b"%d %d obj" % (number,generation)),("pypdf object offset",number,generation,at))
            stats["direct"] += 1
    stats["packed"] += len(pdf.xref_objStm)
    start = int(prefix.rsplit(b"startxref\n",1)[1].split()[0])
    require(prefix[start:].startswith((b"xref\n",b"6 0 obj\n")), "physical section offset")
    stats["prefixes"] += 1
    stats["parsedObjects"] += count


def synthetic():
    stats = Counter()
    seen = {}
    with tempfile.TemporaryDirectory() as work:
        for modern in (False,True):
            for n in range(1,9):
                for kind,chain,counts in chains(modern,n):
                    for prefix,count in zip(chain,counts):
                        examine(prefix,count,stats)
                    name = f"{20 if modern else 17}-{kind}-{n}.pdf"
                    Path(work,name).write_bytes(chain[-1])
                    seen[name] = (chain,counts)
                    stats[kind] += 1
        p = subprocess.run([*core.CHECK,"validate",work],capture_output=True,timeout=120)
        require(p.returncode in (0,1,3),p.stderr.decode())
        for line in p.stdout.splitlines():
            item = json.loads(line)
            chain,counts = seen.pop(item["relative"])
            rep = item["report"]
            require(hashlib.sha256(chain[-1]).hexdigest().upper()==item["hash"],"source hash")
            require(rep["RevisionCount"]==len(chain), "save count")
            require(rep["Outcome"]=="NoViolationsDetected", (item["relative"],rep["Issues"]))
            for index, row in enumerate(rep["HistoricalFiles"]+[rep]):
                require(row["Outcome"]=="NoViolationsDetected" and row["Completed"],"prefix invalid")
                require(row["ObjectsExamined"]==counts[index],"object count")
                if "Number" in row:
                    require(row["Number"]==index+1 and row["ByteLength"]==len(chain[index]),"prefix length")
            stats["files"] += 1
        require(not seen, "absent validation results")
    return dict(stats)


def corpus(base_path):
    stats = Counter()
    # The classic index check uses byte reads independent of both libraries.
    for group in ("spec","generated","external"):
        with Path(str(base_path)+"-"+group+".jsonl").open(encoding="utf-8-sig") as file:
            for line in file:
                record = json.loads(line)
                report = record["report"]
                parent = Path("spec") if group == "spec" else Path("artifacts/fidelity/docx",group)
                f = parent / record["relative"]
                data = f.read_bytes()
                require(record["hash"]==hashlib.sha256(data).hexdigest().upper(),"corpus input changed")
                stats["files"] += 1
                hits = [i for i in report["Issues"] if i["Code"]=="PageModified"]
                if hits:
                    with mu.open(f) as doc:
                        for hit in hits:
                            obj = hit["ObjectNumber"]
                            require(doc[hit["Page"]-1].xref==obj and doc.xref_get_key(obj,"PieceInfo")[0]!="null"
                                    and doc.xref_get_key(obj,"LastModified")[0]=="null","PieceInfo check")
                            stats["missingLastModified"] += 1
                        stats["filesWithMissingLastModified"] += 1
                # Check every ordinary in-use row in a complete one-section table.
                if report["RevisionCount"] != 1 or report["Recovered"]:
                    continue
                ptr = int(data.rsplit(b"startxref",1)[1].split()[0])
                header = re.compile(rb"xref\r?\n0 ([0-9]+)\r?\n").match(data,ptr)
                if not header:
                    continue
                total = int(header[1])
                pos = header.end()
                if not data.startswith(b"trailer",pos+total*20):
                    continue
                good = True
                examined = 0
                for index in range(1,total):
                    row = data[pos+20*index:pos+20*(index+1)]
                    if row[17] == 102:
                        continue
                    if not (row[:10].isdigit() and row[11:16].isdigit() and row[17] == 110):
                        good = False
                        break
                    at = int(row[:10])
                    if not data.startswith(b"%d %d obj" % (index,int(row[11:16])),at):
                        good = False
                        break
                    examined += 1
                if good:
                    require(examined==report["ObjectsExamined"],"classic offset count")
                    stats["checkedOffsets"] += examined
                    stats["classicTables"] += 1
                else:
                    stats["noncanonicalRows"] += 1
    return dict(stats)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--corpus",type=Path)
    options = parser.parse_args()
    warnings = Counter()
    class Count(logging.Handler):
        def emit(self,record):
            warnings[record.getMessage().splitlines()[0][:130]] += 1
    log = logging.getLogger("pypdf")
    log.addHandler(Count())
    log.propagate = False
    result = {"pypdf":pypdf.__version__, "pymupdf":mu.VersionBind, "synthetic":synthetic(), "warnings":dict(warnings)}
    if options.corpus:
        result["corpus"] = corpus(options.corpus)
    options.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    print(json.dumps(result))


if __name__=="__main__":
    main()
