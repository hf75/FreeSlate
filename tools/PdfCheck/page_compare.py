"""Compare text and pictures of pages with MuPDF and pypdf, which only measure.

From the command line: page_compare.py results.jsonl directory [--pages n] [--workers n]
reads what "PdfCheck full-copy-each" or "edit-each" printed and compares every result with its source.
"""
import argparse
from concurrent.futures import ProcessPoolExecutor
from io import BytesIO
import json
import logging
from pathlib import Path

from PIL import Image, ImageChops
import pymupdf as mu
import pypdf

mu.TOOLS.mupdf_display_errors(False)
mu.TOOLS.mupdf_display_warnings(False)
logging.getLogger("pypdf").setLevel(logging.CRITICAL)


def opened(data, password=""):
    out = mu.open(stream=data, filetype="pdf")
    if out.needs_pass and not out.authenticate(password):
        raise ValueError("Wrong password")
    return out


def words(page):
    return [(*(round(x, 2) for x in w[:4]), w[4]) for w in page.get_text("words", sort=False)]


def bared(page):
    """Take comments and the boxes of a form off a page, whose words MuPDF counts among those of the page."""
    while (note := page.first_annot) is not None:
        page.delete_annot(note)
    while (box := page.first_widget) is not None:
        page.delete_widget(box)
    return page


def alike(first, second, tolerance):
    """Whether two pictures are the same or, with a tolerance, differ by so many of 255 levels at most."""
    if first.samples == second.samples:
        return True
    if not tolerance:
        return False
    a, b = (Image.frombytes("RGB", (p.width, p.height), p.samples) for p in (first, second))
    return max(high for _, high in ImageChops.difference(a, b).getextrema()) <= tolerance


def differences(before, after, pages=None, passwords=("", ""), dpi=50, limit=None, readers=True, annotations=True):
    """Pages is a list of (number in the source, number in the result), both from zero. Without annotations the page
    itself is compared. Comments that blend with it make MuPDF draw it as a group, which rounds colors otherwise."""
    found = []
    a, b = opened(before, passwords[0]), opened(after, passwords[1])
    with a, b:
        if pages is None:
            if len(a) != len(b):
                return [f"{len(a)} pages became {len(b)}"]
            pages = [(i, i) for i in range(len(a))]
        if b.is_repaired:
            found.append("MuPDF repaired the result")
        for i, j in pages[:limit]:
            p, q = a[i], b[j]
            if not annotations:
                p, q = bared(p), bared(q)
            if p.rect != q.rect or p.rotation != q.rotation:
                found.append(f"page {i}: size or rotation")
                continue
            if words(p) != words(q):
                found.append(f"page {i}: MuPDF text")
            if not alike(p.get_pixmap(dpi=dpi, annots=annotations), q.get_pixmap(dpi=dpi, annots=annotations), 0 if annotations else 8):
                found.append(f"page {i}: MuPDF picture")
    if readers:
        second = pypdf.PdfReader(BytesIO(after), password=passwords[1] or None)
        try:
            first = pypdf.PdfReader(BytesIO(before), password=passwords[0] or None)
        except Exception:  # A damaged source cannot serve as a reference.
            pages = []
        for i, j in pages[:limit]:
            try:
                expected = first.pages[i].extract_text()
            except Exception:
                continue
            if expected != second.pages[j].extract_text():
                found.append(f"page {i}: pypdf text")
    return found


def measure(job):
    source, result, limit, passwords, order, base, bare = job
    # The source page each page of the result came from. A new one has none, a negative one is of the base.
    pages = None if order is None else [(n - 1, i) for i, n in enumerate(order) if n > 0]
    try:
        data = Path(result).read_bytes()
        if order is not None:
            with opened(data, passwords[1]) as made:
                if len(made) != len(order):
                    return source, [f"{len(order)} pages expected, {len(made)} found"]
        found = differences(Path(source).read_bytes(), data, pages, passwords=passwords, limit=limit, annotations=not bare)
        if base:
            own = [(-n - 1, i) for i, n in enumerate(order) if n < 0]
            found += ["base " + d for d in differences(Path(base).read_bytes(), data, own, passwords=passwords, limit=limit)]
        return source, found
    except Exception as ex:
        return source, [f"{type(ex).__name__}: {ex}"]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("results", type=Path)
    parser.add_argument("directory", type=Path)
    parser.add_argument("--pages", type=int, default=6)
    parser.add_argument("--workers", type=int, default=12)
    parser.add_argument("--password", default="")
    args = parser.parse_args()
    rows = [json.loads(line) for line in args.results.read_text("utf-8").splitlines() if line.startswith("{")]
    done = [r for r in rows if not r["error"]]
    jobs = [(r["Source"], str(args.directory / r["Name"]), args.pages, ("", args.password), r.get("order"), r.get("Base"), r.get("bare", False))
            for r in done]
    with ProcessPoolExecutor(args.workers) as pool:
        bad = [(s, d) for s, d in pool.map(measure, jobs, chunksize=4) if d]
    refused = {}
    for r in rows:
        if r["error"]:
            refused.setdefault(r["error"], []).append(r["Source"])
    for message, files in sorted(refused.items(), key=lambda x: -len(x[1])):
        print(f"{len(files)} refused: {message}\n    {files[0]}")
    for source, items in bad:
        print(source, items[:4])
    print(f"{len(rows)} files, {len(done)} written, {len(bad)} differ, "
          f"{sum(r['before'] for r in done)} -> {sum(r['after'] for r in done)} bytes, slowest {max((r['ms'] for r in rows), default=0)} ms")


if __name__ == "__main__":
    main()
