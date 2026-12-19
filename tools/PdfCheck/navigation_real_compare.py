"""Verify complete sets of local link endpoints on large multi-page source PDFs."""
import argparse
from collections import Counter,defaultdict
import hashlib
from importlib.metadata import version
import json
from pathlib import Path
import subprocess
import tempfile

import pymupdf as mu
import pypdf

from navigation_audit import inspect_navigation,require
from test_pdf import CHECK


def links(page):
    return [x["page"]+1 for x in page.get_links()
            if x["kind"] in (mu.LINK_GOTO,mu.LINK_NAMED) and x.get("page",-1)>=0]


def chunks(graph,estimates,budget):
    # Every edge must be exercised with both of its endpoints in one
    # actual export. Skip a source if all of its edges were already covered.
    # Per-page cost is only an estimate. A large batch can be split again.
    selected = set()
    cost = 0
    covered = set()

    def charge():
        for i in selected:
            covered.update((i,j) for j in graph[i] if j in selected)
        return sorted(selected,reverse=True)

    def overload(extra):
        return cost+sum(estimates[x] for x in extra)>budget or len(selected)+len(extra)>480

    for source,targets in graph.items():
        required = {target for target in targets if (source,target) not in covered}
        if not required and (source in selected or targets):
            continue
        required.add(source)
        if selected and overload(required-selected):
            yield charge()
            selected.clear()
            cost = 0
        for target in sorted(required):
            extra = {source,target}-selected
            if selected and overload(extra):
                yield charge()
                selected.clear()
                cost = 0
                extra = {source,target}
            cost += sum(estimates[x] for x in extra)
            selected.update(extra)
    if selected:
        yield charge()


def weights(log):
    result = defaultdict(dict)
    for line in log.open(encoding="utf-8-sig"):
        row = json.loads(line)
        if row["group"]!="spec" or row.get("denied"):
            continue
        first,last = row["first"],row["last"]
        size = max(c["length"] for c in row["copies"])
        for n in range(first,last+1):
            result[row["index"]][n] = max(16384,size//(last-first+1))
    return result


def read_labels(read,count):
    """Expand the actual number tree. Decode the stored prefix bytes by edition."""
    if "/PageLabels" not in read.root_object:
        return {}
    from pypdf.generic import decode_pdfdocencoding
    def pairs(node,depth=0):
        require(depth<48,"number tree depth")
        if "/Kids" in node:
            for child in node["/Kids"]:
                yield from pairs(child.get_object(),depth+1)
        else:
            numbers = node["/Nums"]
            for key,ref in zip(numbers[::2],numbers[1::2],strict=True):
                yield int(key),ref.get_object()
    def text(prefix):
        if prefix is None:
            return ""
        raw = prefix.get_object().original_bytes
        if raw.startswith(b"\xfe\xff"):
            return raw[2:].decode("utf-16-be")
        if raw.startswith(b"\xef\xbb\xbf") and read.pdf_header=="%PDF-2.0":
            return raw.decode("utf-8-sig")
        return decode_pdfdocencoding(raw)
    def suffix(style,n):
        if style is None:
            return ""
        if style=="/D":
            return str(n)
        if style in ("/a","/A"):
            copies,letter = divmod(n-1,26)
            require(0<=copies<16384,"label length")
            return chr(ord(style[1])+letter)*(copies+1)
        require(style in ("/r","/R") and 0<n<1_000_000,"roman numeral range")
        result = ""
        for unit,token in [(1000,"M"),(900,"CM"),(500,"D"),(400,"CD"),(100,"C"),(90,"XC"),(50,"L"),
                           (40,"XL"),(10,"X"),(9,"IX"),(5,"V"),(4,"IV"),(1,"I")]:
            q,n = divmod(n,unit)
            result += token*q
        return result if style=="/R" else result.lower()
    result = {}
    ranges = list(pairs(read.root_object["/PageLabels"]))
    require(ranges and ranges[0][0]==0,"missing label origin")
    for (first,data),stop in zip(ranges,[i for i,_ in ranges[1:]]+[count],strict=True):
        require(first<stop<=count,"unordered label keys")
        prefix = text(data.get("/P"))
        for index in range(first,stop):
            result[index+1] = prefix+suffix(data.get("/S"),index-first+int(data.get("/St",1)))
    return result


def outline(toc,mapping):
    # A missing destination can leave a grouping parent whose children
    # still have selected targets. Drop empty branches from the bottom up.
    levels = set()
    result = {}
    for i in reversed(range(len(toc))):
        level,title,page = toc[i]
        if page in mapping or level+1 in levels:
            result[i] = [level,title,mapping.get(page,-1)]
            levels.add(level)
        levels = {x for x in levels if x<=level}
    return result


def coverage(graph,ordered):
    require(set().union(*map(set,ordered))==set(graph),"missing source page")
    covered = {(n,j) for batch in ordered for n in batch for j in graph[n] if j in batch}
    require(covered=={(n,j) for n in graph for j in graph[n]},"missing link endpoint")


class DecodeLimit(ValueError):
    pass


def plan(manifest,counts,budget,indices):
    for i,line in enumerate(manifest.open(encoding="utf-8-sig")):
        if indices and i not in indices:
            continue
        item = json.loads(line)
        path = Path("spec")/item["relative"]
        require(hashlib.sha256(path.read_bytes()).hexdigest().upper()==item["hash"],"source digest")
        with mu.open(path) as src:
            if src.needs_pass or not src.permissions & mu.PDF_PERM_COPY:
                yield i,path,None,None,None,None
                continue
            toc = src.get_toc()
            graph = {n:links(p) for n,p in enumerate(src,1)}
            labels = {}
            if src.get_page_labels():
                canonical = read_labels(pypdf.PdfReader(path,strict=True),len(src))
                require(len(canonical)==len(src),"missing label")
                labels = {n:(canonical[n],p.get_label()) for n,p in enumerate(src,1)}
            ordered = list(chunks(graph,counts[i],budget))
            coverage(graph,ordered)
            yield i,path,graph,toc,labels,ordered


def check(path,target,graph,toc,labels,order,modern):
    mapping = {n:k for k,n in enumerate(order,1)}
    require(len(mapping)==len(order),"repeated page in selection")
    cmd = [*CHECK,"static-copy",path,target,"--navigation","--pages",",".join(map(str,order))]
    if modern:
        cmd.append("--pdf20")
    res = subprocess.run(cmd,capture_output=True,timeout=600)
    require(res.returncode==0,f"copy failed with code {res.returncode}")
    validation = subprocess.run([*CHECK,"validate",target],capture_output=True,timeout=600)
    require(validation.returncode in (0,1,3),f"validator exit {validation.returncode}")
    audit = json.loads(validation.stdout)
    codes = {item["Code"] for item in audit["Issues"]}
    if validation.returncode==3 and "DecodeBudget" in codes and codes<={"DecodeBudget","ProcessingLimit"}:
        raise DecodeLimit()
    require(validation.returncode==0,f"validator exit {validation.returncode} {sorted(codes)[:5]}")
    require(audit["Completed"] and not audit["Recovered"],"incomplete validation")
    read = pypdf.PdfReader(target,strict=True)
    stats = Counter(inspect_navigation(read))
    stats.update(outputs=1,bytes=target.stat().st_size,pages=len(order))
    output_labels = read_labels(read,len(order))
    require(bool(labels)==bool(output_labels),"label tree presence")
    failures = []
    with mu.open(target) as doc:
        require(not doc.is_repaired and len(doc)==len(order),"MuPDF page tree")
        expected = outline(toc,mapping)
        actual = doc.get_toc()
        wanted = [expected[x] for x in sorted(expected)]
        stats.update(muOutlines=len(actual),expectedOutlines=len(wanted))
        if actual!=wanted:
            a = Counter(tuple(row) for row in actual)
            b = Counter(tuple(row) for row in wanted)
            first = next((i for i,(before,after) in enumerate(zip(wanted,actual)) if before!=after),
                         min(len(actual),len(wanted)))
            failures.append(dict(outline=first,removed=(b-a).total(),added=(a-b).total()))
        for n,page in zip(order,doc,strict=True):
            if labels:
                expected,source_label = labels[n]
                actual_label = output_labels[mapping[n]]
                if actual_label!=expected:
                    failures.append(dict(label=n))
                stats["labelsCompared"] += 1
                stats["sourceLabelDifferences"] += int(source_label!=expected)
                stats["copyLabelDifferences"] += int(page.get_label()!=actual_label)
                stats["muLabels"] += int(page.get_label()==source_label)
            targets = [mapping[j] for j in graph[n] if j in mapping]
            out = links(page)
            if targets!=out:
                failures.append(dict(page=n,removed=list((Counter(targets)-Counter(out)).elements())[:6],
                                     added=list((Counter(out)-Counter(targets)).elements())[:6]))
            stats.update(expectedLinks=len(targets),muLinks=len(out))
        require(stats["links"]==stats["muLinks"],"MuPDF link count")
        require(stats["bookmarks"]==stats["muOutlines"],"MuPDF bookmark count")
    return stats,failures


def run_batch(path,graph,toc,labels,order,edition,part="1"):
    row = dict(part=part,version=edition)
    try:
        with tempfile.TemporaryDirectory() as working:
            counts,errors = check(path,Path(working)/"copy.pdf",graph,toc,labels,order,edition=="2.0")
        row.update(counts=counts)
        if errors:
            row.update(problems=errors[:12],problemCount=len(errors))
    except DecodeLimit:
        # Keep the document-wide resource limit. Re-export smaller subsets,
        # verifying that the union still contains every edge of this selection.
        if len(order)<=2:
            row.update(problemCount=1,issue="irreducible decode limit")
        else:
            yield dict(part=part,version=edition,decodeLimit=len(order))
            selected = set(order)
            local = {n:[j for j in graph[n] if j in selected] for n in sorted(order)}
            smaller = list(chunks(local,{n:1 for n in local},max(2,len(order)//2)))
            coverage(local,smaller)
            require(max(map(len,smaller))<len(order),"could not reduce the selection")
            for n,pages in enumerate(smaller,1):
                yield from run_batch(path,graph,toc,labels,pages,edition,f"{part}.{n}")
            return
    except (ValueError,KeyError,subprocess.TimeoutExpired,pypdf.errors.PyPdfError) as err:
        row.update(problemCount=1,issue=str(err) if type(err) is ValueError else type(err).__name__)
    yield row


def compare(args):
    estimates = weights(args.sizes)
    total = Counter()
    failures = 0
    with args.out.open("w",encoding="utf-8") as log:
        print(json.dumps(dict(pypdf=version("pypdf"),pymupdf=version("pymupdf"))),file=log,flush=True)
        for i,path,graph,toc,labels,ordered in plan(args.manifest,estimates,args.budget*1024**2,args.indices):
            if graph is None:
                total["denied"] += 1
                print(json.dumps(dict(index=i,denied=True)),file=log,flush=True)
                continue
            before = hashlib.sha256(path.read_bytes()).digest()
            total.update(sources=1,sourcePages=len(graph),sourceLinks=sum(map(len,graph.values())),
                         sourceOutlines=len(toc),sourceLabels=len(labels))
            for n,order in enumerate(ordered,1):
                if args.batches and n not in args.batches:
                    continue
                for edition in args.versions:
                    for row in run_batch(path,graph,toc,labels,order,edition):
                        row.update(index=i,batch=n)
                        total.update(row.get("counts",{}))
                        if row.get("decodeLimit"):
                            total["splitAtDecodeLimit"] += 1
                        failures += row.get("problemCount",0)
                        print(json.dumps(row),file=log,flush=True)
                        print(i,n,len(ordered),row["part"],edition,len(order),row.get("problemCount",0),
                              row.get("issue","split" if row.get("decodeLimit") else ""),flush=True)
            require(hashlib.sha256(path.read_bytes()).digest()==before,"source changed")
        print(json.dumps(dict(total=total,problems=failures)),file=log,flush=True)
        print(total,failures,flush=True)
    return 1 if failures else 0


if __name__=="__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--manifest",type=Path,required=True)
    cli.add_argument("--sizes",type=Path,required=True)
    cli.add_argument("--out",type=Path,required=True)
    cli.add_argument("--indices",type=int,nargs="+")
    cli.add_argument("--batches",type=int,nargs="+")
    cli.add_argument("--versions",choices=["1.7","2.0"],nargs="+",default=["1.7","2.0"])
    cli.add_argument("--budget",type=int,default=36,help="approximate output size in MiB")
    raise SystemExit(compare(cli.parse_args()))
