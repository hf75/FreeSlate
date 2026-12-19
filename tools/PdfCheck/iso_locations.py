"""Locate lexical and table review candidates in both supplied ISO 32000 PDFs.

The persistent inventory contains coordinates and short identifiers only. No
text hash, document ID, personal watermark or per-copy annotation identifier
is retained. These are review leads, never automatically satisfied rules.
"""
import argparse
from bisect import bisect_right
from collections import Counter, defaultdict
from dataclasses import dataclass
import hashlib
from pathlib import Path
import re

import pymupdf as mu
from catalog import CAT, LOCAL, sources
from iso_index import outline, SUPPLEMENTS

DEFAULT_EC3 = LOCAL.parents[1] / "pdfs/ISO_32000-2_sponsored_EC3.pdf"
MARK = re.compile(r"\b(shall|must|required|should|optional|may)\b",re.I)
ADDITIONAL = re.compile(r"\b(mandatory|forbidden|prohibited|recommended|permitted)\b",re.I)
HEADER = "edition clause item pdfPage x y source marker table issue".split()
# The source page of an addendum does not carry the base-page running head.
# Assign its clause from the individual correction, not the last bookmark.
EXTRA = {
    1004:"7.3.3", 1005:"7.7.2", 1006:"9.3.4", 1007:"12.7.5.5", 1008:"13.6.4.7",
    1009:"14.6.1", 1010:"14.8.4.7.3", 1011:"14.8.4.7.3", 1012:"14.8.4.7.3",
    1013:"14.8.5.4.1", 1014:"14.8.5.4.1", 1015:"14.13.5", 1016:"H.8.2",
    1017:"H.8.2", 1018:"H.8.2", 1019:"H.8.3", 1020:"7.3.10", 1021:"7.6.5.3",
    1022:"9.10.3", 1023:"13.7.2.1",
}


def terms(text):
    hits = [*MARK.finditer(text),*ADDITIONAL.finditer(text)]
    return [hit[1].lower() for hit in sorted(hits,key=lambda hit:hit.start())]


def numbers(label):
    return tuple(sorted({int(v) for v in re.findall(r"#(\d+)",label)}))


def refs(issues):
    return ",".join(str(i) for i in sorted(set(issues))) or "-"


def strikeouts(page):
    # A rectangle for each quadrilateral. Using the full annotation's
    # bounding box would cross unmarked words on its first and last lines.
    removed = []
    for annotation in page.annots(types=[mu.PDF_ANNOT_STRIKE_OUT]):
        issues = numbers(annotation.info["subject"])
        corners = annotation.vertices
        if not issues or not corners or len(corners)%4:
            raise ValueError(f"Unidentified EC3 deletion on PDF page {page.number+1}")
        for i in range(0,len(corners),4):
            removed.append((mu.Quad(corners[i:i+4]).rect,issues))
    return removed


def retired(word,regions):
    mid = mu.Point((word[0]+word[2])/2,(word[1]+word[3])/2)
    return tuple(i for rect,issues in regions if mid in rect for i in issues)


@dataclass(frozen=True)
class Spot:
    clause: str
    page: int
    x: float
    y: float
    source: str
    marker: str
    table: str = "-"
    issue: str = "-"


def locations(pdf,edition):
    old = edition == "1.7"
    offset,expected,end = (8,777,753) if old else (15,958,999)
    positions = {}
    sections,previous,tables = outline(pdf,edition,offset,expected,end,positions=positions)
    starts = positions["starts"]
    seen = defaultdict(Counter)
    valid = {s[1] for s in sections}
    valid.update(("front","references"))
    spots = []
    for key,(n,y) in positions["captions"].items():
        clause = sections[bisect_right(starts,(n,y+1))-1][1]
        spots.append(Spot(clause,n,0,y,"caption","table",key))
    supplements = {}
    if not old:
        for level,title,n in pdf.get_toc():
            if n>=1004 and level==2:
                supplements[n] = refs(map(int,re.findall(r"Issue #?(\d+)",title)))
        if set(EXTRA) != set(range(1004,len(pdf)+1)) or not set(EXTRA.values()) <= valid:
            raise ValueError("Check the EC3 addendum layout")
        for table,clause,issue,_,n in SUPPLEMENTS:
            spots.append(Spot(clause,n,0,0,"caption","table",table,str(issue)))
    def locate(n,y):
        if n in EXTRA:
            return EXTRA[n]
        if n >= end:
            return "references"
        index = bisect_right(starts,(n,y+1))-1
        return sections[index][1] if index>=0 else "front"
    extra_issues = "-"
    annotations = Counter()
    for n in range(1,len(pdf)+1):
        page = pdf[n-1]
        if n in EXTRA:
            extra_issues = supplements.get(n,extra_issues)
            if extra_issues == "-":
                raise ValueError(f"Missing EC3 issue for page {n}")
            spots.append(Spot(EXTRA[n],n,0,0,"supplement","page",issue=extra_issues))
        removed = [] if old else strikeouts(page)
        if starts[0][0] <= n < end or n in EXTRA:
            for word in page.get_text("words"):
                x,y = word[:2]
                if y>=810:
                    continue
                clause = locate(n,y)
                if clause=="front":
                    continue
                strikes = retired(word,removed) if removed else ()
                for marker in terms(word[4]):
                    if n not in EXTRA and MARK.fullmatch(marker):
                        seen[clause,n-offset][marker] += 1
                    source = "supplement" if n in EXTRA else "struck" if strikes else "print"
                    issue = extra_issues if n in EXTRA else refs(strikes)
                    spots.append(Spot(clause,n,x,y,source,marker,issue=issue))
        if old:
            continue
        for annotation in page.annots():
            issues = numbers(annotation.info["subject"])
            if not issues:
                # The remaining items are review status replies and three
                # editorial notes without an assigned correction number.
                if annotation.irt_xref:
                    continue
                if annotation.info["subject"] != "EDITOR NOTE":
                    raise ValueError(f"Uncatalogued annotation on PDF page {n}")
            x,y = annotation.rect.tl
            clause = locate(n,y)
            if (n,issues) == (22,(149,)):
                clause = "3.xxx" if y < 220 else "3.yyy"
            if (n,issues) == (102,(196,)) and annotation.type[1]=="Text" and 640 < y < 690:
                clause = "7.6.5.3"
            if (n,issues) == (779,(133,)) and annotation.type[1]=="Text":
                clause = "14.8.4.7.3"
            source = {"StrikeOut":"deletion","Caret":"insertion","Highlight":"highlight",
                      "Text":"note" if issues else "editor","FileAttachment":"attachment"}[annotation.type[1]]
            annotations[source] += 1
            # Keep even changes with no modal words. A changed condition or
            # inserted negation can reverse the meaning of an existing clause.
            spots.append(Spot(clause,n,x,y,source,"edit",issue=refs(issues)))
            for marker in terms(annotation.info["content"]):
                spots.append(Spot(clause,n,x,y,source,marker,issue=refs(issues)))
    if seen != previous:
        raise ValueError(f"Unreconciled base markers in {edition}")
    if not old and sum(annotations.values()) != 1088:
        raise ValueError(f"Unreconciled EC3 changes {annotations}")
    if sorted(x.table for x in spots if x.marker=="table")!=sorted(t[1] for t in tables):
        raise ValueError(f"Unreconciled table captions in {edition}")
    order = {s[1]:k for k,s in enumerate(sections)}
    order.update(front=-1,references=len(sections))
    counts = Counter()
    for s in sorted(spots,key=lambda x:(order[x.clause],x.page,x.y,x.x)):
        counts[s.clause] += 1
        yield [edition,s.clause,counts[s.clause],s.page,round(s.x,1),round(s.y,1),
               s.source,s.marker,s.table,s.issue]


def build(one,two):
    if hashlib.sha256(one.read_bytes()).hexdigest().upper()!=sources["pdf17Sha256"]:
        raise ValueError("Unexpected Adobe edition")
    with mu.open(one) as document:
        yield from locations(document,"1.7")
    with mu.open(two) as document:
        if len(document)!=1023 or "Errata Collection 3" not in document[0].get_text():
            raise ValueError("Expected PDF 2.0 with Errata Collection 3")
        yield from locations(document,"2.0")


def save(path,data,check):
    payload = ("\t".join(HEADER)+"\n"+"".join("\t".join(map(str,row))+"\n" for row in data)).encode()
    if check:
        if path.read_text(encoding="utf-8") != payload.decode():
            raise ValueError(f"Review changes in {path.name}")
    else:
        path.write_bytes(payload)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check",action="store_true")
    parser.add_argument("--out",type=Path,default=CAT/"locations.tsv")
    parser.add_argument("--adobe",type=Path,default=LOCAL/"PDF32000_2008.pdf")
    parser.add_argument("--ec3",type=Path,default=DEFAULT_EC3)
    args = parser.parse_args()
    data = list(build(args.adobe,args.ec3))
    save(args.out,data,args.check)
    for edition in ("1.7","2.0"):
        rows = [r for r in data if r[0]==edition]
        print(edition,len(rows),"locations",dict(Counter(r[6] for r in rows)))
        print(edition,"lexical or structural markers",dict(Counter(r[7] for r in rows)))


if __name__ == "__main__":
    main()
