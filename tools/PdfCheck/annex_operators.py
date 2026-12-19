"""Check PDF Annexes A and B against the supplied editions and local code.

No source text, personal watermarks or PDF pages are written to the report.
The coordinates below refer to the specific local editions in sources.json.
"""
import argparse
from collections import Counter
import csv
import json
from pathlib import Path
import re

import pymupdf

from catalog import CAT, LOCAL, ROOT
from test_operator_annex import TOKENS
from test_calculator_annex import ARITHMETIC, LOGIC, BRANCH, STACK

# Page number, first column x and vertical extent in points.
A17=[(651,85,320,774),(652,51,100,775),(653,85,100,600)]
A20=[(859,39,370,779),(860,72,100,779),(861,39,100,779),(862,72,100,710)]
B17=[(655,227,280,800),(656,193,80,330)]
B20=[(863,137,300,770),(864,173,110,425),(864,185,470,510),(864,181,530,714)]


def require(condition,reason):
    if not condition:
        raise ValueError(reason)


def tokens(page,x,top,bottom):
    return sorted((word for word in page.get_text("words") if abs(word[0]-x)<1 and
                   top<=word[1]<bottom and word[4]!="Operator"),key=lambda w:w[1])


def correction(page,issue,previous):
    subject=f"Issue #{issue}"
    annotations=[a for a in page.annots() if a.info.get("subject")==subject]
    strike,= [a for a in annotations if a.type[1]=="StrikeOut"]
    caret,= [a for a in annotations if a.type[1]=="Caret"]
    old=" ".join(word[4] for word in page.get_text("words") if strike.rect.contains(
        pymupdf.Rect(word[:4]).tl+(pymupdf.Rect(word[:4]).br-pymupdf.Rect(word[:4]).tl)*.5))
    require(previous in old,f"Unexpected original for EC3 {issue}")
    return strike.rect.y0,caret.info["content"].strip()


def operators(pdf,modern,refs):
    result={}
    linked=0
    applied=set()
    for number,x,top,bottom in A20 if modern else A17:
        page=pdf[number-1]
        entries=tokens(page,x,top,bottom)
        words=page.get_text("words")
        changes=[]
        if modern and number==859:
            for issue,old in [(108,"351"),(75,"60"),(541,"107")]:
                y,text=correction(page,issue,old)
                new=re.search(r"Table (\d+)",text)[1]
                changes.append((issue,y,old,new))
        for index,w in enumerate(entries):
            op=w[4].strip()
            require(op not in result,f"Repeated operator {op}")
            y=w[1]-5
            end=entries[index+1][1]-5 if index+1<len(entries) else bottom
            col=x+(350 if modern else 429)
            values=[t[4] for t in words if abs(t[0]-col)<2 and y<=t[1]<end and t[4].isdigit()]
            if not values and not modern:
                # The Adobe edition has seven empty text state reference
                # cells. Inspect the live destination in each cell.
                require(op in ("Tc","Tf","TL","Tr","Ts","Tw","Tz"),f"Unexpected blank reference for {op}")
                link,=[item for item in page.get_links() if abs(item["from"].x0-col)<2 and y<=item["from"].y0<end]
                require(link["page"]+1==int(refs["105"]["printedPage"])+8,"Text state link target changed")
                require("Table 105" in " ".join(pdf[link["page"]].get_text().split()),"Missing text state table")
                values=["105"]
                linked+=1
            require(len(values)==1,f"Missing or ambiguous operator table for {op}")
            table=values[0]
            for issue,position,old,new in changes:
                if y<=position<end:
                    require(table==old,f"Unexpected EC3 table for {op}")
                    table=new
                    applied.add(issue)
            result[op]=refs[table]["clause"]
    require(linked==(0 if modern else 7),"Unexpected number of blank text state cells")
    require(applied==({75,108,541} if modern else set()),"Unapplied operator correction")
    require(Counter(result.keys())==Counter(TOKENS),"Annex A tokens differ from exercised operators")
    for row in json.loads((ROOT/"catalog/features/pdf.json").read_bytes())["operators"]:
        clause=row["clause"]
        if modern and row["op"] in ("d0","d1"):
            clause="9.6.4"
        target=result[row["op"]]
        require(target==clause or target.startswith(clause+"."),f"Operator {row['op']} belongs to {target}")
    return dict(content=len(result),links=linked,corrections=sorted(applied))


def calculator(pdf,modern,refs):
    column=[]
    for n,x,lo,hi in B20 if modern else B17:
        column.extend(w[4].strip() for w in tokens(pdf[n-1],x,lo,hi))
    expected=ARITHMETIC+LOGIC+BRANCH+STACK
    require(Counter(column)==Counter(expected),"Annex B token list changed")
    target=int(refs["42"]["printedPage"])+(15 if modern else 8)
    page=pdf[target-1]
    text=" ".join(page.get_text().split()).rsplit("Table 42",1)[1]
    if modern:
        _,word=correction(page,269,"If")
        require(word=="if" and " If " in text,"Wrong conditional spelling in EC3")
        text=text.replace(" If "," "+word+" ",1)
    groups=re.split(r"Arithmetic operators|Relational, boolean, and bitwise operators|Conditional operators|Stack operators",text)
    require(len(groups)==5,"Missing function operator group in table 42")
    groups[-1]=groups[-1].split(" The operand syntax",1)[0]
    for raw,words in zip(groups[1:],[ARITHMETIC,LOGIC,BRANCH,STACK],strict=True):
        require(Counter(raw.split())==Counter(words),"Annex B and function operator table disagree")
    return dict(calculator=len(column),arithmetic=len(ARITHMETIC),logic=len(LOGIC),
                conditional=len(BRANCH),stack=len(STACK),corrections=[269] if modern else [])


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--ec3",type=Path,default=ROOT/"spec/pdfs/ISO_32000-2_sponsored_EC3.pdf")
    args=parser.parse_args()
    with (CAT/"tables.tsv").open(encoding="utf-8") as file:
        tables=list(csv.DictReader(file,delimiter="\t"))
    for v,path in [("1.7",LOCAL/"PDF32000_2008.pdf"),("2.0",args.ec3)]:
        refs={r["table"]:r for r in tables if r["edition"]==v}
        with pymupdf.open(path) as pdf:
            print(json.dumps({"edition":v,"A":operators(pdf,v=="2.0",refs),"B":calculator(pdf,v=="2.0",refs)}))


if __name__=="__main__":
    main()
