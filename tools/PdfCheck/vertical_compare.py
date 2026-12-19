"""Compare system vertical alternates with the fonts' independently decoded OpenType tables."""
import json
from pathlib import Path
import sys

import fontTools
from fontTools.ttLib import TTFont

from simple_compare import capture
from test_cid_maps import doc


def compare(path,ordering,cmap):
    with TTFont(path) as tt:
        family = tt["name"].getDebugName(16) or tt["name"].getDebugName(1)
        pdfname = family.replace(" ","#20").encode("ascii")
        gsub = tt["GSUB"].table
        lists = {tuple(f.Feature.LookupListIndex) for f in gsub.FeatureList.FeatureRecord if f.FeatureTag=="vert"}
        if len(lists)!=1:
            raise ValueError(f"{family} has no uniform script-independent vert feature")
        lookups = []
        for i in next(iter(lists)):
            table = {}
            for sub in gsub.LookupList.Lookup[i].SubTable:
                if hasattr(sub,"ExtSubTable"):
                    sub = sub.ExtSubTable
                if not hasattr(sub,"mapping"):
                    raise ValueError("Expected single substitutions for CJK punctuation")
                table.update(sub.mapping)
            lookups.append(table)
        pairs = {}
        for cp,name in sorted(tt.getBestCmap().items()):
            if not (0x3000<=cp<=0x30ff or 0xff00<=cp<=0xffef):
                continue
            vertical = name
            for lookup in lookups:
                vertical = lookup.get(vertical,vertical)
            if name!=vertical:
                pairs[cp] = (tt.getGlyphID(name),tt.getGlyphID(vertical))
    assert pairs
    codes = "".join(f"{cp:04x}" for cp in pairs).encode()
    differences = []
    for mode,suffix in enumerate(("H","V")):
        data = doc(order=ordering.encode(),face=pdfname,enc=("/"+cmap+"-"+suffix).encode(),
                   data=b"BT /F 10 Tf 3 Tr 0 0 Td <"+codes+b"> Tj ET",modern=True)
        for (cp,pair),actual in zip(pairs.items(),capture(data),strict=True):
            if actual["Id"]!=pair[mode]:
                differences.append(dict(cp=hex(cp),mode=suffix,expected=pair[mode],got=actual["Id"]))
    return dict(face=family,characters=len(pairs),checks=2*len(pairs),differences=differences)


if __name__=="__main__":
    root = Path(sys.argv[1])
    rows = []
    for suffix,order,cmap in (("JP","Japan1","UniJIS"),("SC","GB1","UniGB"),("TC","CNS1","UniCNS"),("KR","Korea1","UniKS")):
        row = compare(root/("NotoSans"+suffix+"-VF.ttf"),order,cmap+"-UTF16")
        print(suffix,row["checks"],len(row["differences"]),row["differences"][:2])
        rows.append(row)
    report = dict(fontTools=fontTools.__version__,results=rows)
    Path(sys.argv[2]).write_text(json.dumps(report,indent=2)+"\n",encoding="utf-8")
    sys.exit(any(r["differences"] for r in rows))
