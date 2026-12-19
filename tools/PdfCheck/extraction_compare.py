"""Independent string and character-code checks for ISO 32000, 9.10 and 14.9.

Run with --external pointing at the existing Office external corpus. Only
aggregate measurements are saved, never the books' text, fonts or byte streams.
"""
import argparse
from collections import Counter
import io
import json
from pathlib import Path
import subprocess
import tempfile

import pymupdf
import pypdf
from pypdf._cmap import get_encoding

from test_extraction import sample, show, pairs, SPACE
from test_pdf import CHECK


def inspect(path, number=1):
    return json.loads(subprocess.check_output([*CHECK, "inspect", path, str(number)],timeout=120))["Text"]


def independent(path):
    reader = pypdf.PdfReader(path)
    assert reader.pdf_header.startswith("%PDF-1.")
    counts = Counter()
    mismatches = []
    whitespace = set()
    for number,page in enumerate(reader.pages,1):
        maps = {}
        for name,font in page["/Resources"]["/Font"].items():
            font = font.get_object()
            assert font["/Encoding"] == "/Identity-H"
            maps[name] = get_encoding(font)[1]
        tokens = []
        stack = []
        for args,op in page.get_contents().operations:
            if op == b"Tf":
                table = maps[args[0]]
            elif op in (b"BMC",b"BDC"):
                actual = args[1].get("/ActualText") if op == b"BDC" else None
                stack.append((args[0],len(tokens),actual))
                if args[0] == "/ReversedChars":
                    counts["reversedSpans"] += 1
            elif op == b"EMC":
                _,start,actual = stack.pop()
                if actual is not None:
                    assert isinstance(actual,str)
                    counts["substitutions"] += 1
                    tokens[start:] = [actual]
            elif op == b"Tj":
                counts["strings"] += 1
                raw = args[0].original_bytes
                assert len(raw) % 2 == 0
                codes = [chr(int.from_bytes(raw[i:i+2],"big")) for i in range(0,len(raw),2)]
                unknown = sum(code not in table for code in codes)
                if unknown:
                    counts["unmapped"] += unknown
                    assert any(a is not None for _,_,a in stack)
                chars = [table.get(c,"") for c in codes]
                counts["codes"] += len(chars)
                if any(tag == "/ReversedChars" for tag,_,_ in stack):
                    counts["reversedCodes"] += len(chars)
                    if " " in "".join(chars).strip(" "):
                        whitespace.add(number)
                        counts["interiorSpaces"] += 1
                    chars.reverse()
                tokens.append("".join(chars))
            else:
                assert op not in (b"TJ",b"'",b'"',b"Do")
        assert not stack
        # The PDF content has no instructions for physical line detection.
        def clean(s):
            return s.replace("\r","").replace("\n","")
        expected = clean("".join(tokens))
        got = clean(inspect(path,number))
        counts["matchedPages"] += int(expected == got)
        counts["pages"] += 1
        counts["characters"] += len(expected)
        if expected != got:
            mismatches.append(dict(page=number,expected=len(expected),actual=len(got)))
    report = dict(counts,interiorSpacePages=len(whitespace),mismatches=mismatches)
    validated = json.loads(subprocess.run([*CHECK,"validate",path],capture_output=True,timeout=120).stdout)
    flagged = {i["Page"] for i in validated["Issues"] if i["Code"]=="content.reversedSpace"}
    report["disagreements"] = sorted(whitespace ^ flagged)
    return report


def probes(name):
    counts = {}
    for modern in False,True:
        for first in ["a","Á","😀","o\u0308","क्ष"]:
            for mode,op,expected in [
                 ("plain",b"(AB) Tj",first+"fi"),
                 ("reverse",b"/ReversedChars BMC (AB) Tj EMC","fi"+first),
                 ("replacement",b"/Span << /ActualText (Hello) >> BDC (AB) Tj EMC","Hello")]:
                data = sample(show(op),SPACE+pairs((65,first),(66,"fi")),modern)
                name.write_bytes(data)
                with pymupdf.open(stream=data,filetype="pdf") as mupdf:
                    view = mupdf[0].get_text().rstrip("\r\n")
                other = pypdf.PdfReader(io.BytesIO(data)).pages[0].extract_text().rstrip("\r\n")
                counts.setdefault(mode,Counter()).update({"cases":1,"FreeSlate":inspect(name)==expected,
                                                         "MuPDF":view==expected,"pypdf":other==expected})
    return counts


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--external",type=Path)
    args = parser.parse_args()
    report = {"pypdf":pypdf.__version__,"MuPDF":pymupdf.__version__,"external":{}}
    with tempfile.TemporaryDirectory() as work:
        report["fixtures"] = probes(Path(work)/"sample.pdf")
    if args.external:
        for case in ("libreoffice/extras-uiwriter/tdf104649","powertools/HC012-Test-07"):
            report["external"][case] = independent(args.external/case/"ours.pdf")
    args.out.write_text(json.dumps(report,indent=2)+"\n",encoding="utf-8")
    print(json.dumps(report))
    return int(any(c["FreeSlate"]!=c["cases"] for c in report["fixtures"].values()) or
               any(c["mismatches"] or c["disagreements"] for c in report["external"].values()))


if __name__=="__main__":
    raise SystemExit(main())
