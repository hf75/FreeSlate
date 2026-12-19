"""Cross-check selected Annex Q witnesses on unencrypted local PDFs.

MuPDF's drawing list covers only some graphical elements. pypdf independently
tracks nonstroking alpha for top-level text. An unmatched page is a review
candidate. This is not a general transparency oracle.
"""
import argparse
from collections import Counter
import json
from pathlib import Path
import subprocess

import pymupdf
import pypdf

from test_pdf import CHECK


def transparent_text(page):
    state = 1
    stack = []
    resources = page["/Resources"]
    settings = resources["/ExtGState"] if "/ExtGState" in resources else {}
    content = page.get_contents()
    if content is None:
        return False
    for operands, operator in content.operations:
        if operator == b"q":
            stack.append(state)
        elif operator == b"Q" and stack:
            state = stack.pop()
        elif operator == b"gs" and operands and operands[0] in settings:
            values = settings[operands[0]]
            if "/ca" in values:
                state = float(values["/ca"])
        elif operator in (b"Tj", b"TJ", b"'", b'"') and state < 1:
            return True
    return False


def witness(page, original):
    for drawing in page.get_drawings(extended=True):
        if (any(drawing.get(k) is not None and drawing[k] < 1
                for k in ("fill_opacity", "stroke_opacity", "opacity"))
                or drawing.get("blendmode") not in (None, "Normal")):
            return "drawing"
    images = {im.get("xref") for im in page.get_image_info(xrefs=True)}
    if any(im[0] in images and im[1] > 0 for im in page.get_images()):
        return "image"
    if transparent_text(original):
        return "text"
    return None


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folders", type=Path, nargs="+")
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    files = sorted({p for folder in args.folders for p in folder.rglob("*.pdf")})
    if not files:
        parser.error("No PDF inputs found")
    rows = []
    for path in files:
        with pymupdf.open(path) as document, path.open("rb") as stream:
            source = pypdf.PdfReader(stream)
            if len(document) != len(source.pages):
                raise ValueError(f"Different page counts for {path}")
            for i, page in enumerate(document):
                proc = subprocess.run([*CHECK, "transparency", path, str(i + 1)],
                                      capture_output=True, timeout=30)
                answer = json.loads(proc.stdout) if proc.returncode == 0 else None
                reason = witness(page, source.pages[i])
                rows.append(dict(file=path.as_posix(), page=i + 1, detected=answer, witness=reason,
                                 review=answer is None or answer != (reason is not None)))
    summary = dict(inputs=len(files), pages=len(rows), detected=sum(r["detected"] is True for r in rows),
                   witnesses=Counter(r["witness"] or "none" for r in rows),
                   review=sum(r["review"] for r in rows))
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(dict(summary=summary, pages=rows), indent=2) + "\n", encoding="utf-8")
    print(json.dumps(summary))
    return int(summary["review"] != 0)


if __name__ == "__main__":
    raise SystemExit(main())
