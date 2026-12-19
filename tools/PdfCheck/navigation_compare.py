"""Compare bookmark hierarchy and link target pages with a separate PDF engine."""
import argparse
from collections import Counter
import json
from pathlib import Path
import subprocess
import tempfile

import pymupdf

from test_pdf import CHECK
from viewer_fixtures import destinations


def compare(path):
    with pymupdf.open(path) as source:
        if source.needs_pass or not source.permissions & pymupdf.PDF_PERM_COPY:
            return dict(restricted=True)
        outline = [[level,page] for level,_,page in source.get_toc()]
        targets = [(n,entry["page"]+1) for n,page in enumerate(source,1)
                        for entry in page.get_links()
                        if entry["kind"] in (pymupdf.LINK_GOTO,pymupdf.LINK_NAMED) and entry.get("page",-1)>=0]
        links=Counter(targets)
    audit=subprocess.run([*CHECK,"navigation-audit",path],capture_output=True,check=True,timeout=120)
    actual=json.loads(audit.stdout)
    items=actual["outlines"]
    actual_targets=list(map(tuple,actual["links"]))
    local=Counter(actual_targets)
    delta=[(i,x,y) for i,(x,y) in enumerate(zip(items,outline),1) if x!=y]
    def change(diff):
        return [(*k,count) for k,count in diff.items()][:8]
    return dict(outlines=len(outline),links=links.total(),extraOutlines=len(items)-len(outline),
                different=len(delta),examples=delta[:6],order=int(targets!=actual_targets),
                extraLinks=(local-links).total(),missingLinks=(links-local).total(),
                onlyReader=change(local-links),onlyReference=change(links-local))


def main():
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path,required=True)
    cli.add_argument("--spec",type=Path,default=Path("spec"))
    args=cli.parse_args()
    reports={}
    for path in sorted(args.spec.rglob("*.pdf")):
        reports[path.relative_to(args.spec).as_posix()]=compare(path)
    with tempfile.TemporaryDirectory() as work:
        path=Path(work)/"views.pdf"
        for modern in [False,True]:
            for rot in range(0,360,90):
                path.write_bytes(destinations(rot,modern))
                reports[f'fixture-{"20" if modern else "17"}-{rot}']=compare(path)
    counts=Counter()
    for result in reports.values():
        counts.update({k:v for k,v in result.items() if isinstance(v,int)})
    print(len(reports),"sources",counts)
    args.out.write_text(json.dumps(dict(pymupdf=pymupdf.VersionBind,counts=counts,files=reports),indent=2)+"\n",encoding="utf-8")
    return int(any(counts[k] for k in ("extraOutlines","different","extraLinks","missingLinks","order")))


if __name__=="__main__":
    raise SystemExit(main())
