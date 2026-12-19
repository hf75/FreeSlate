"""Recreate imported static pages with the production writer, verify both output editions.

Only scratch copies are written, with fresh names. A saved JSONL report
contains group, row and page numbers, check codes and aggregate metrics.
No file paths, text, file identifiers or page rasters are included.
"""
import argparse
from collections import Counter
import hashlib
from io import BytesIO
import itertools
import json
import multiprocessing as mp
from pathlib import Path
import re
import subprocess
import tempfile

import pymupdf as mu
import pypdf

import test_pdf as core


ROOT = Path(__file__).resolve().parents[2]


def index(prefix, groups, sample, pages):
    for group in groups:
        root = ROOT/"spec" if group=="spec" else ROOT/"artifacts/fidelity/docx"/group
        with prefix.with_name(prefix.name+"-"+group+".jsonl").open(encoding="utf-8-sig") as src:
            for i,line in enumerate(src):
                if sample and i not in sample:
                    continue
                row = json.loads(line)
                n = row["report"]["PageCount"]
                for first in range(1,n+1,pages):
                    yield (group,i,str(root/row["relative"]),row["hash"],first,min(n,first+pages-1))


def inspect_xref(data,version):
    """Check all rows and the entire free chain before delegating object reads."""
    if not data.startswith(b"%PDF-"+version.encode()+b"\n%") or sum(b>=128 for b in data.split(b"\n",2)[1])<4:
        return "header"
    footer = re.search(rb"startxref\n([0-9]+)\n%%EOF\n\Z",data)
    if not footer:
        return "footer"
    table = int(footer[1])
    head = re.compile(rb"xref\n0 ([1-9][0-9]*)\n").match(data,table)
    if not head:
        return "startxref"
    count = int(head[1])
    free = {}
    for i in range(count):
        start = head.end()+20*i
        row = data[start:start+20]
        if not re.fullmatch(rb"[0-9]{10} [0-9]{5} [nf] \n",row):
            return "width"
        offset = int(row[:10])
        if row[17:18]==b"f":
            free[i] = offset
        elif int(row[11:16])!=0 or not data.startswith(b"%d 0 obj\n"%i,offset):
            return "offset"
    if data[head.end()+11:head.end()+19]!=b"65535 f ":
        return "generation"
    sequence = 0
    while free:
        if sequence not in free:
            return "freelist"
        sequence = free.pop(sequence)
    if sequence:
        return "end-of-freelist"
    trailer = data[head.end()+20*count:footer.start()]
    if not trailer.startswith(b"trailer\n<<") or b"/Prev" in trailer or b"/Size %d "%count not in trailer:
        return "trailer"
    if not re.search(rb"/ID \[<([0-9A-F]{32})> <\1>\]",trailer):
        return "identifier"
    return count


def reference_pixels(original, size, grid, rendered):
    """Report differences, including areas where previously visible marks disappear."""
    import numpy as np
    rect = original.rect
    if max(rect.width,rect.height)*grid > 2048:
        raise ValueError("Unexpected original dimensions")
    before = original.get_pixmap(matrix=mu.Matrix(grid,grid),alpha=False)
    w,h = max(before.width,rendered.width), max(before.height,rendered.height)

    def array(pix):
        a = np.frombuffer(pix.samples_mv,dtype=np.uint8).reshape((pix.height,pix.width,3))
        if (pix.height,pix.width) != (h,w):
            a = np.pad(a,((0,h-pix.height),(0,w-pix.width),(0,0)),constant_values=255)
        return a.astype(np.int16)

    a,b = array(before),array(rendered)
    diff = np.abs(a-b)
    return dict(pixels=w*h,delta=int(diff.sum()),changed=int(np.count_nonzero(diff.max(axis=-1)>16)),
                original=int((255-a).sum()),copy=int((255-b).sum()),peak=int(diff.max()),
                sizeError=max(abs(rect.width-size[0]),abs(rect.height-size[1])))


def reference_summary(pages):
    """Give each page one vote for the percentile measures and weight the mean by pixel count."""
    totals = Counter()
    errors = []
    for p in pages:
        n = p["pixels"]
        totals["pages"] += 1
        totals["pixels"] += n
        totals["delta"] += p["delta"]
        totals["above16"] += p["changed"]
        totals["identical"] += p["peak"] == 0
        totals["size"] += p["sizeError"] > .02
        totals["lostInk"] += p["copy"] == 0 and p["original"] > n*3
        totals["addedInk"] += p["original"] == 0 and p["copy"] > n*3
        errors.append(p["delta"]/(3*n))
    if not errors:
        return None
    errors.sort()
    percentiles = {str(q):errors[round((len(errors)-1)*q/100)] for q in (50,90,95,99,100)}
    return dict(totals,mean=totals["delta"]/(3*totals["pixels"]),pageErrors=percentiles)


def inspect(scratch, result, sizes, initial, dpi, navigation, reference=None, first=1):
    path = Path(scratch)/result["name"]
    data = path.read_bytes()
    record = dict(version=result["version"],length=len(data),objects=result["ObjectsExamined"],
                  pages=result["PagesExamined"],outcome=result["Outcome"],complete=result["Completed"],
                  codes=dict(Counter(i["Code"] for i in result["issues"])),omitted=result["OmittedIssues"],
                  deprecated=len(result["DeprecatedFeatures"]),advice=result["advice"],
                  operators=sorted(result["ContentOperators"]))
    errors = record["failures"] = []
    xref = inspect_xref(data,result["version"])
    if isinstance(xref,str):
        errors.append(xref)
    else:
        record["xref"] = xref
    if not (result["RevisionCount"]==1 and result["EffectiveVersion"]==result["HeaderVersion"]==result["version"]
            and not result["Recovered"] and result["PagesExamined"]==len(sizes)):
        errors.append("native")
    read = pypdf.PdfReader(BytesIO(data),strict=True)
    root = read.root_object
    if len(read.pages)!=len(sizes) or read.is_encrypted:
        errors.append("page-count")
    if result["version"]=="1.7":
        if read.metadata is None or read.metadata.producer!="FreeSlate" or "/Metadata" in root:
            errors.append("info")
    elif "/Info" in read.trailer or "/Metadata" not in root or root["/Metadata"].get("/Subtype")!="/XML":
        errors.append("metadata")
    if {"/AcroForm","/OpenAction","/Perms","/AA","/AF","/StructTreeRoot"} & root.keys():
        errors.append("interactive")
    if navigation:
        from navigation_audit import inspect_navigation
        try:
            record["navigation"] = inspect_navigation(read)
        except (ValueError,TypeError,KeyError,IndexError) as error:
            errors.append("navigation."+str(error)[:80])
    elif {"/Outlines","/Dests","/Names","/PageLabels"} & root.keys():
        errors.append("bookmarks")
    rasters = []
    messages = []
    mu.TOOLS.mupdf_warnings(reset=True)
    with mu.open(stream=data,filetype="pdf") as doc:
        if doc.is_repaired or len(doc)!=len(sizes) or doc.needs_pass:
            errors.append("open")
        deviation = 0
        for i, (w,h) in enumerate(sizes):
            page = read.pages[i]
            view = doc[i]
            scale = float(page.get("/UserUnit",1))
            deviation = max(deviation, abs(float(page.mediabox.width)*scale-w),abs(float(page.mediabox.height)*scale-h),
                            abs(view.rect.width-w),abs(view.rect.height-h))
            if "/StructParents" in page or "/AA" in page or (not navigation and "/Annots" in page):
                errors.append("page-entry")
            if result["version"]=="2.0" and "/ProcSet" in page["/Resources"]:
                errors.append("procset")
            if dpi:
                grid = min(dpi/72,1024/max(w,h))
                pix = view.get_pixmap(matrix=mu.Matrix(grid,grid),alpha=False)
                rasters.append((pix.width,pix.height,hashlib.sha256(pix.samples_mv).digest()))
                if reference is not None:
                    # Warnings in the original must never be attributed to the copy.
                    messages.append(mu.TOOLS.mupdf_warnings(reset=True))
                    source = reference[first+i-1]
                    record.setdefault("reference",[]).append(reference_pixels(source,(w,h),grid,pix))
                    if mu.TOOLS.mupdf_warnings(reset=True):
                        record["sourceWarnings"] = record.get("sourceWarnings",0)+1
        if deviation > max(0.001, max(max(pair) for pair in sizes)*1e-6):
            errors.append("geometry")
        record["maxDeviation"] = deviation
    messages.append(mu.TOOLS.mupdf_warnings(reset=True))
    warnings = "\n".join(filter(None,messages)).lower()
    if warnings:
        record["mupdf"] = ["stitching" if "stitching function" in warning else
                           "syntax" if "syntax" in warning else "other" for warning in warnings.splitlines()][:16]
    if initial is not None and rasters!=initial:
        errors.append("edition-pixels")
    return record,rasters


class Worker:
    def __init__(self,options):
        self.options = options
        self.proc = None
        self.scratch = None
        self.current = None
        self.permitted = False
        self.reference = None

    def stop(self):
        if self.reference is not None:
            self.reference.close()
            self.reference = None
        self.current = None
        if self.proc is not None:
            self.proc.stdin.close()
            self.proc.stdout.close()
            self.proc.wait(timeout=30)
        if self.scratch is not None:
            self.scratch.cleanup()
        self.scratch = self.proc = None

    def check(self, task):
        group,i,source,digest,first,last = task
        row = dict(group=group,index=i,first=first,last=last)
        if self.proc is not None and self.proc.poll() is not None:
            self.stop()
        # Expect a refusal only when a second reader confirms a copy
        # restriction on exactly the bytes indexed for the native reader.
        if self.current != (source,digest):
            with open(source,"rb") as stream:
                if hashlib.file_digest(stream,"sha256").hexdigest().lower()!=digest.lower():
                    return {**row,"error":"ChangedSource"}
            with mu.open(source) as check:
                self.permitted = not check.needs_pass and bool(check.permissions & mu.PDF_PERM_COPY)
            self.current = (source,digest)
            if self.reference is not None:
                self.reference.close()
            self.reference = mu.open(source) if self.permitted and self.options.source_raster else None
        if self.proc is None:
            self.scratch = tempfile.TemporaryDirectory()
            command = [*core.CHECK,"static-check",self.scratch.name]
            if self.options.navigation:
                command.append("--navigation")
            self.proc = subprocess.Popen(command,stdin=subprocess.PIPE,stdout=subprocess.PIPE,text=True,encoding="utf8")
        request = dict(Path=source,Hash=digest,First=first,Last=last)
        self.proc.stdin.write(json.dumps(request)+"\n")
        self.proc.stdin.flush()
        line = self.proc.stdout.readline()
        if not line:
            return {**row,"error":"WorkerExit"}
        result = json.loads(line)
        if "error" in result:
            if result["error"]=="UnauthorizedAccessException" and not self.permitted:
                return {**row,"denied":True}
            return {**row,**result}
        if not self.permitted:
            row["error"] = "AccessMismatch"
        row["copies"] = []
        row["warnings"] = result["warnings"]
        previous = None
        for item in result["copies"]:
            try:
                record, previous = inspect(self.scratch.name,item,result["sizes"],previous,
                                           self.options.dpi,self.options.navigation,
                                           self.reference if item["version"]=="1.7" else None,first)
                row["copies"].append(record)
            except Exception as exc:
                row["copies"].append(dict(version=item["version"],failures=[type(exc).__name__]))
            finally:
                # The helper created this exact file under this worker's
                # private directory. Do not remove any input or external path.
                if re.fullmatch(r"[a-f0-9]{32}\.pdf",item["name"]):
                    (Path(self.scratch.name)/item["name"]).unlink()
        return row


def segment(pair):
    tasks, options = pair
    mu.TOOLS.mupdf_display_warnings(False)
    mu.TOOLS.mupdf_display_errors(False)
    worker = Worker(options)
    try:
        # Reuse an open source within each bounded chunk.
        return [worker.check(task) for task in tasks]
    finally:
        worker.stop()


def evaluate(options,tasks):
    if options.workers == 1:
        mu.TOOLS.mupdf_display_warnings(False)
        mu.TOOLS.mupdf_display_errors(False)
        worker = Worker(options)
        try:
            for task in tasks:
                yield worker.check(task)
        finally:
            worker.stop()
    else:
        groups = [list(g) for k,g in itertools.groupby(tasks,key=lambda x:x[:2])]
        slices = []
        current, cost = [],0
        for g in groups:
            for task in g:
                current.append(task)
                cost += task[-1]-task[-2]+1
                if cost>=512:
                    slices.append(current)
                    current,cost = [],0
            if cost>=128:
                slices.append(current)
                current,cost = [],0
        if current:
            slices.append(current)
        with mp.get_context("spawn").Pool(options.workers) as pool:
            for chunk in pool.imap_unordered(segment,((s,options) for s in slices)):
                yield from chunk


def summary(rows):
    counts, issues, errors, advice = Counter(), Counter(), Counter(), Counter()
    sources, tokens = set(),set()
    maximum = 0
    references = []
    for row in rows:
        counts["batches"] += 1
        counts["sourcePages"] += row["last"]-row["first"]+1
        sources.add((row["group"],row["index"]))
        if row.get("denied"):
            counts["denied"] += 1
            counts["deniedPages"] += row["last"]-row["first"]+1
        if "error" in row:
            errors[row["error"]] += 1
        for copy in row.get("copies",[]):
            counts["copies"] += 1
            counts[copy.get("outcome","independentFailure")] += 1
            counts["complete"] += int(copy.get("complete",False))
            counts.update({k:copy.get(k,0) for k in ("xref","objects","omitted","pages","length","deprecated")})
            counts.update({"navigation."+key:n for key,n in copy.get("navigation",{}).items()})
            references.extend(copy.get("reference",[]))
            advice.update(copy.get("advice",[]))
            issues.update(copy.get("codes",{}))
            errors.update(copy["failures"])
            errors.update('mupdf.'+k for k in copy.get('mupdf',[]))
            tokens.update(copy.get("operators",[]))
            maximum = max(maximum,copy.get("maxDeviation",0))
    return dict(counts=counts,sources=len(sources),issues=issues,errors=errors,advice=advice,
                operators=sorted(tokens),maxDeviation=maximum,reference=reference_summary(references))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--prefix",type=Path,required=True)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--groups",nargs="+",default=["generated","external","spec"],
                        choices=["generated","external","spec"])
    parser.add_argument("--sample",nargs="+",type=int)
    parser.add_argument("--pages",type=int,default=16)
    parser.add_argument("--workers",type=int,default=1)
    parser.add_argument("--navigation",action="store_true")
    parser.add_argument("--dpi",type=int,default=18)
    parser.add_argument("--source-raster",action="store_true",
                        help="Measure the first copy against the original in addition to comparing both editions")
    args = parser.parse_args()
    if args.pages<1 or args.workers<1 or args.dpi<0 or (args.source_raster and not args.dpi):
        parser.error("Provide positive sizes")
    tasks = index(args.prefix,args.groups,args.sample,args.pages)
    with args.out.open("w",encoding="utf-8") as log:
        for i,row in enumerate(evaluate(args,tasks),1):
            print(json.dumps(row,separators=(",",":")),file=log,flush=True)
            if i%500==0:
                print(i, "batches",flush=True)
    with args.out.open(encoding="utf-8") as src:
        result = summary(map(json.loads,src))
    print(json.dumps(result))
    counts = result["counts"]
    expected = 2*(counts["batches"]-counts["denied"])
    compared = (result.get("reference") or {}).get("pages",0)
    return int(bool(result["errors"]) or counts["batches"]==0 or
               (args.source_raster and compared!=counts["sourcePages"]-counts["deniedPages"]) or
               counts["NoViolationsDetected"]!=expected or counts["copies"]!=expected or
               counts["pages"]!=2*(counts["sourcePages"]-counts["deniedPages"]))


if __name__=="__main__":
    raise SystemExit(main())
