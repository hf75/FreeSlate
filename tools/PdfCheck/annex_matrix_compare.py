"""Recheck PDF 2.0 Annex L using both EC3 attachments and local generated PDFs.

The inputs stay in memory and the summary contains counts only. The optional
program uses the same public validator as inclusion_compare.py.
"""
import io
import json
from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

import pymupdf

from inclusion_compare import compare, reference


def workbook(data):
    with zipfile.ZipFile(io.BytesIO(data)) as book:
        def xml(name):
            return ET.fromstring(book.read("xl/"+name+".xml"))

        strings = ["".join(t.text or "" for t in s.findall(".//{*}t"))
                   for s in xml("sharedStrings")]
        rows = {}
        for row in xml("worksheets/sheet1").findall(".//{*}row"):
            cells = rows[int(row.get("r"))] = {}
            for cell in row.findall("{*}c"):
                value = cell.findtext("{*}v","")
                if value and cell.get("t")=="s":
                    value = strings[int(value)]
                if value:
                    cells[cell.get("r").rstrip("0123456789")] = value.strip()
    columns = list(rows[2])
    matrix = [[rows[n][column] for column in columns] for n in range(3,45)]
    assert len(columns)==len(matrix)==42
    assert matrix[0][0]=="1" and all(row[0]=="∅" for row in matrix[1:])
    rules = {rows[2][column]:{row["B"].replace("content item","content"):row[column]
             for n,row in rows.items() if 3<=n<=44 and row[column]!="∅"}
             for column in columns[1:]}
    return rules,matrix


def printed(data,matrix):
    with pymupdf.open(stream=data,filetype="pdf") as appendix:
        assert len(appendix)==1
        words = appendix[0].get_text("words")
    symbols = {mark for row in matrix for mark in row}
    cells = sorted((round(y),x,word) for x,y,_,_,word,*_ in words
                   if x>150 and y>135 and word in symbols)
    # Caption and legend are outside the first 42 rows of symbol cells.
    rows = []
    for y,x,word in cells:
        if not rows or y-rows[-1][0]>3:
            rows.append((y,[]))
        rows[-1][1].append((x,word))
    return [[word for x,word in sorted(values)] for y,values in rows[:42]]


def main():
    path = Path(__file__).resolve().parents[2]/"spec/pdfs/ISO_32000-2_sponsored_EC3.pdf"
    with pymupdf.open(path) as source:
        page = source[961]
        items = [a.get_file() for a in page.annots() or [] if a.type[1]=="FileAttachment"]
    actual,matrix = workbook(next(data for data in items if data.startswith(b"PK")))
    displayed = printed(next(data for data in items if data.startswith(b"%PDF")),matrix)
    assert displayed==matrix
    assert actual==reference(path,963,987)
    result = compare(actual,set(),False)
    summary = {"attachments":len(items),"cells":sum(map(len,matrix)),
               "listed":sum(map(len,actual.values())),"tests":dict(result["counts"]),
               "differences":len(result["mismatches"])}
    print(json.dumps(summary))
    return int(bool(summary["differences"]))


if __name__=="__main__":
    raise SystemExit(main())
