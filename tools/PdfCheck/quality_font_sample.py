"""Independent checks for the four previously unresolved local font cases.

Requires the original local manifest, the explicit resource recheck and the
same font inventory. Only aggregate measurements are written to stdout.
"""
import argparse
from collections import defaultdict
import json
from math import hypot
from pathlib import Path
import subprocess
import tempfile

from PIL import Image
import pymupdf as mu

from quality_resources import CHECK, digest


def run(source, page, options, view_only):
    with tempfile.TemporaryDirectory() as temp:
        command = [*CHECK, "render", source, temp, "72" if view_only else "288", str(page), *options]
        if view_only:
            command.append("--check-view")
        result = subprocess.run(command, capture_output=True, timeout=180)
        if result.returncode:
            raise RuntimeError(f"Page {page} returned {result.returncode}")
        root = Path(temp)
        if view_only:
            view = json.loads(result.stdout)
            if view["AccessRights"]["CanCopy"] or len(view["DisplaySample"]) != 3 or any(root.iterdir()):
                raise ValueError("Expected protected display without extracting a page")
            return
        data = json.loads((root / f"page-{page}.json").read_bytes())
        with Image.open(root / f"page-{page}.png") as image:
            return data["Glyphs"], image.convert("L")


def references(document, cases):
    # All selected pages have an unrotated crop rectangle. Use the independent
    # reader's character origins, never infer them from the recheck results.
    points = defaultdict(list)
    for page in document:
        for span in page.get_texttrace():
            name = span["font"].split("+")[-1]
            if name not in cases:
                continue
            for code, _, (x, y), _ in span["chars"]:
                if cases[name] and code not in cases[name]:
                    continue
                if page.rotation or abs(1 - span["dir"][0]) > 1e-5 or abs(span["dir"][1]) > 1e-5:
                    raise ValueError("Unexpected orientation of a reference run")
                points[page.number + 1].append((code, x, y, span["size"]))
    return points


def check_page(expected, glyphs, image, check_boxes):
    seen = defaultdict(list)
    for glyph in glyphs:
        seen[glyph["Text"]].append((glyph["X"], glyph["Y"]))
    worst = 0
    for code, x, y, size in expected:
        remaining = seen[chr(code)]
        if not remaining:
            raise ValueError("Missing or repeated reference glyph")
        actual = min(remaining, key=lambda a: hypot(a[0] - x, a[1] - y))
        remaining.remove(actual)
        worst = max(worst, hypot(actual[0] - x, actual[1] - y))
        if check_boxes:
            # Adobe Helvetica AFM, in thousandths of the em. Allow a pixel of
            # rounding around the expected rectangle at four pixels per point.
            l, b, r, t = {183: (77, 190, 202, 315), 175: (10, 627, 323, 684)}[code]
            box = (round(4*(x+size*l/1000))-1, round(4*(y-size*t/1000))-1,
                   round(4*(x+size*r/1000))+1, round(4*(y-size*b/1000))+1)
            if (box[0] < 0 or box[1] < 0 or box[2] > image.width or box[3] > image.height or
                    image.crop(box).getextrema()[0] > 220):
                raise ValueError("Missing ink at a reference mark")
    if worst > .01:
        raise ValueError(f"Origin disagreement of {worst:.5f} pt")
    return worst


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest", type=Path)
    parser.add_argument("recheck", type=Path)
    parser.add_argument("--root", type=Path, default=Path("spec"))
    parser.add_argument("--fonts", type=Path, nargs="+", required=True)
    parser.add_argument("--profile", type=Path, required=True)
    args = parser.parse_args()
    base = args.root.resolve(strict=True)
    evidence = json.loads(args.recheck.read_bytes())
    if evidence["summary"]["proof"] != digest(args.profile):
        raise ValueError("Use the profile from the recorded recheck")
    with args.manifest.open(encoding="utf-8-sig") as src:
        files = {r["hash"].upper(): r["relative"] for r in map(json.loads, src)}
    options = [item for path in args.fonts for item in ("--font-directory", path)]
    measured = set()
    worst = 0
    pages = glyphs = views = boxes = 0
    for row in evidence["results"]:
        fonts = row["fonts"]
        fitted = sum(f["FittedToStandardBox"] for f in fonts)
        recovered = sum(f["Checked"] for f in fonts if f["Reference"] == "StandardRecovery")
        vendor = {f["Name"]: f["Checked"] for f in fonts if f["Name"] in ("MyriadPro-Bold", "MyriadPro-Semibold")}
        if not (fitted or recovered or vendor):
            continue
        key = row["hash"].upper()
        source = (base / files[key]).resolve(strict=True)
        if (not row["completed"] or key in measured or not source.is_relative_to(base) or digest(source) != key):
            raise ValueError("Missing, changed or unexpected source")
        measured.add(key)
        selected = options + (["--proof", args.profile] if row["proofApplied"] else [])
        with mu.open(source) as document:
            if not document.permissions & mu.PDF_PERM_COPY:
                if document.page_count != 756 or fitted != 3:
                    raise ValueError("Unexpected protected case")
                for page in (105, 665, 670):
                    run(source, page, selected, True)
                    views += 1
            else:
                cases = {name: set() for name in vendor} if vendor else {"Helvetica": {175, 183} if fitted else set()}
                points = references(document, cases)
                count = sum(map(len, points.values()))
                if not count or count != fitted + recovered + sum(vendor.values()):
                    raise ValueError("Reference and local counts differ")
                for page, expected in points.items():
                    actual, image = run(source, page, selected, False)
                    worst = max(worst, check_page(expected, actual, image, bool(fitted)))
                    pages += 1
                glyphs += count
                boxes += fitted
        if digest(source) != key:
            raise ValueError("Source changed during comparison")
    if (len(measured), views, pages, glyphs, boxes) != (4, 3, 10, 917, 56):
        raise ValueError("Incomplete coverage of the original four cases")
    print(json.dumps(dict(files=len(measured), protectedViews=views, pagesCompared=pages, glyphsCompared=glyphs,
                          inkChecks=boxes, maximumOriginDeltaPt=round(worst, 6))))


if __name__ == "__main__":
    main()
