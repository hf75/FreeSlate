"""Verify the D.2-D.6 encoding vectors from the two local PDFs.

Only counts leave the process. The regression fixtures contain fingerprints,
not copies of the tables. Install FontTools, ReportLab and PyMuPDF to run.
"""
import argparse
import json
from pathlib import Path
import re

from fontTools import agl
import pymupdf
from reportlab.pdfbase import _fontdata as reportlab

from catalog import LOCAL, ROOT
from test_font_annex import digest, EXPECTED, LEGACY, PDFDOC, INVALID


def require(condition, reason):
    if not condition:
        raise ValueError(reason)


def rows(pdf, first, last):
    return " ".join(" ".join(pdf[n-1].get_text().split()).split("Sold by")[0] for n in range(first,last+1))


def latin(pdf, modern):
    text = rows(pdf,869,873) if modern else rows(pdf,661,664)
    pattern = r"\b([A-Za-z]+)(?:[1-6])? " + " ".join([r"([0-3][0-7]{2}|—)"]*4) + r"(?= |$)"
    records = re.findall(pattern,text)
    require(len(records)==len(set(row[0] for row in records))==229, "D.2 row count")
    return [[(int(record[i],8),record[0]) for record in records if record[i]!="—"] for i in range(1,5)]


def symbols(pdf, modern):
    def column(text):
        return [(int(code,8),name) for name,code in
                re.findall(r"(?<!\S)([a-zA-Z][a-zA-Z0-9]*) ([0-3][0-7]{2})(?= |$)",text)]
    if not modern:
        return [column(rows(pdf,i,j)) for i,j in [(673,675),(676,678),(679,680)]]
    data = rows(pdf,884,891)
    start = data.index("D.4 Expert")
    s = data.index("D.5 Symbol",start)
    z = data.index("D.6 Zapf",s)
    return [column(data[i:j]) for i,j in [(start,s),(s,z),(z,None)]]


def pdfdoc(pdf, modern, assigned):
    text = rows(pdf,874,884) if modern else rows(pdf,664,673)
    entries = re.findall(r"\b([0-9]+)\s*0x([a-fA-F0-9]{2})\s+([0-7]{4})\s+(?:U\+([A-Fa-f0-9]{4})|(\S+))",text)
    require(len(entries)==256, "D.3 row count")
    doc = {i:agl.toUnicode(name) for i,name in assigned}
    require(len(assigned)==len(doc)==229, "D.2 PDFDocEncoding column")
    doc.update({i:chr(i) for i in (9,10,13)})
    if modern:
        replacements = {(a.info["subject"],a.info["content"].strip()) for n in [874,875,879]
                        for a in pdf[n-1].annots() if a.type[1]=="Caret"}
        require({("Issue #285","U+0016"),("Issue #562","˘"),("Issue #562","ˇ"),
                 ("Issue #461","−")}<=replacements, "EC3 D.3 corrections")
    for pos,(decimal,hexcode,octal,value,missing) in enumerate(entries):
        require(pos==int(decimal)==int(hexcode,16)==int(octal,8), f"D.3 code {pos}")
        if pos in (127,159,173):
            require(missing=="Undefined" and pos not in doc, f"Undefined D.3 entry {pos}")
        elif pos in INVALID:
            # Both original tables print U+0017 for decimal 22, unused
            # in text strings. EC3 #285 corrects that label to U+0016.
            if pos==22 and value=="0017" and modern:
                value="0016"
            require(int(value,16)==(23 if pos==22 and not modern else pos), f"Control {pos}")
        else:
            require(doc[pos]==chr(int(value,16)), f"D.2 and D.3 disagree at {pos}")
    require(set(range(256))-set(doc)==set(INVALID), "D.3 invalid slots")
    require(digest([doc.get(i,"") for i in range(256)])==PDFDOC, "D.3 regression digest")
    return dict(defined=len(doc),invalid=len(INVALID),rows=len(entries))


def verify(pdf, modern):
    a,b,c,d = latin(pdf,modern)
    stats = {"D.3":pdfdoc(pdf,modern,d)}
    for label,table,count in zip(EXPECTED,[a,b,c,*symbols(pdf,modern)],[149,207,216,165,189,188],strict=True):
        mapping = dict(table)
        require(len(table)==len(mapping)==count, label + " column length")
        reference = reportlab.encodings[label+"Encoding"]
        if label=="MacRoman":
            mapping[0o312] = "space"
        if label=="WinAnsi":
            mapping.update({0o240:"space",0o255:"hyphen"})
            for code in range(0o41,256):
                mapping.setdefault(code,"bullet")
        stats[label] = dict(rows=count,aliases=len(mapping)-count)
        if label=="ZapfDingbats":
            # These slots appear in the traditional font but not in D.6.
            for code in range(0x80,0x8e):
                require(code not in mapping and reference[code], "Dingbats compatibility slot")
                mapping[code] = reference[code]
            stats[label]["extra"]=14
        require([mapping.get(i) for i in range(256)]==list(reference), label + " external comparison")
        seq = [agl.toUnicode(mapping.get(i,".notdef"),isZapfDingbats=label=="ZapfDingbats") for i in range(256)]
        # The two editions agree on the drawing names above. ISO 32000-1
        # assigns alternate meanings to three of those duplicate slots.
        if not modern and label=="WinAnsi":
            seq[0o240],seq[0o255]="\u00a0","\u00ad"
        if not modern and label=="MacRoman":
            seq[0o312]="\u00a0"
        expected = EXPECTED[label] if modern else LEGACY.get(label,EXPECTED[label])
        require((sum(bool(t.strip()) for t in seq),digest(seq))==expected, label + " regression digest")
    return stats


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--ec3",type=Path,default=ROOT/"spec/pdfs/ISO_32000-2_sponsored_EC3.pdf")
    args = parser.parse_args()
    for v,path in [("1.7",LOCAL/"PDF32000_2008.pdf"),("2.0",args.ec3)]:
        with pymupdf.open(path) as pdf:
            print(json.dumps({"edition":v,**verify(pdf,v=="2.0")}))


if __name__=="__main__":
    main()
