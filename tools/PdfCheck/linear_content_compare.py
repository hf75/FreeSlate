"""Reproduce Annex F.4 interval checks without disclosing paths or PDF contents."""
import argparse
from collections import Counter
import json
from pathlib import Path
import re

import linear_compare
import test_pdf as core


def cohort(roots):
    counts=Counter()
    codes=Counter()
    selected={"LinearOpeningCoverage","LinearContentOffset","LinearContentLength","LinearWholePageContent"}
    for root in roots:
        for path in root.rglob("*.pdf"):
            counts["screened"]+=1
            with path.open("rb") as file:
                header=file.read(1024)
            if b"/Linearized" not in header:
                continue
            declared=re.search(rb"/L\s+([0-9]+)\b",header)
            if not declared or int(declared[1])!=path.stat().st_size:
                counts["stale"]+=1
                continue
            counts["active"]+=1
            result=core.probe("validate",path,timeout=180)
            page=json.loads(result.stdout)
            current=Counter(item["Code"] for item in page["Issues"] if item["Code"] in selected)
            counts["affected"]+=bool(current)
            counts["completed"]+=int(page["Completed"])
            codes.update(current)
    return dict(files=counts,findings=codes)


def generated():
    for edition in ("1.7","2.0"):
        for streams in (False,True):
            data=linear_compare.produce(3,edition,streams,True,True)
            result=linear_compare.sample(data,[3,1,2,2],True)
            assert result.get("compared")==4 and result["verified"] and not result["warnings"],result
            yield dict(edition=edition,streams=streams,**result)


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("roots",nargs="*",type=Path)
    args=parser.parse_args()
    print(json.dumps(dict(pikepdf=linear_compare.qpdf.__version__,
                          qpdf=linear_compare.qpdf.__libqpdf_version__,
                          cohort=cohort(args.roots),generated=list(generated())),indent=2))
