"""Repeatable, local differential rendering audit of original pages and static copies.

No source paths, metadata, pixels or document text enter the report. An input
is selected by edition and corpus membership before looking at any scores.
"""
import argparse
from collections import defaultdict
import hashlib
import json
from pathlib import Path
import re
import statistics
import subprocess
import tempfile

import numpy as np
from PIL import Image
import pymupdf as mu
import pypdf

import compare
import static_compare
from test_pdf import CHECK, ROOT


def samples(prefix):
    buckets = defaultdict(list)
    for group, edition in (("spec", "2.0"), ("generated", "1.7"), ("external", "1.7")):
        folder = ROOT / "spec" if group == "spec" else ROOT / "artifacts/fidelity/docx" / group
        index = prefix.with_name(f"{prefix.name}-{group}.jsonl")
        with index.open(encoding="utf-8-sig") as src:
            for i, line in enumerate(src):
                row = json.loads(line)
                report = row["report"]
                if report["EffectiveVersion"] != edition:
                    continue
                relative = Path(row["relative"].replace("\\", "/"))
                path = (folder / relative).resolve(strict=True)
                if not path.is_relative_to(folder.resolve()):
                    raise ValueError("Source outside its collection")
                sample = (group, i, path, row["hash"].lower(), report["PageCount"], edition)
                if group == "external":
                    if 1 <= report["PageCount"] <= 3:
                        buckets[relative.parts[0]].append(sample)
                else:
                    yield sample
    for name in sorted(buckets):
        yield from sorted(buckets[name], key=lambda item: item[3])[:2]


def image(path):
    with Image.open(path) as bitmap:
        return np.asarray(bitmap.convert("RGB"))


def poppler(path, prefix, dpi, pages):
    proc = subprocess.run(["pdftoppm", "-r", str(dpi), "-cropbox", path, prefix],
                          capture_output=True, timeout=120)
    images = sorted(prefix.parent.glob(prefix.name + "-*.ppm"))
    if proc.returncode or len(images) != pages:
        raise ValueError("Poppler rendering failed")
    return images, bool(proc.stderr.strip())


def pixmap(page, dpi):
    pix = page.get_pixmap(dpi=dpi, colorspace=mu.csRGB, alpha=False)
    return np.frombuffer(pix.samples, dtype=np.uint8).reshape((pix.height, pix.width, 3))


def expand(mask):
    """Allow one pixel in any direction when comparing nonwhite marks."""
    out = mask.copy()
    out[:, 1:] |= mask[:, :-1]
    out[:, :-1] |= mask[:, 1:]
    horizontal = out.copy()
    out[1:] |= horizontal[:-1]
    out[:-1] |= horizontal[1:]
    return out


def scores(before, after):
    h, w = max(len(before), len(after)), max(before.shape[1], after.shape[1])

    def pad(pixels):
        dy, dx = h - pixels.shape[0], w - pixels.shape[1]
        if max(dy, dx) > 1:
            raise ValueError("Excessive page size deviation")
        return np.pad(pixels, ((0, dy), (0, dx), (0, 0)), constant_values=255) if dx or dy else pixels

    def marks(arr):
        return (arr[:, :, 0] < 215) | (arr[:, :, 1] < 215) | (arr[:, :, 2] < 215)

    a, b = pad(before), pad(after)
    delta = np.abs(a.astype(np.int16) - b)
    left, right = marks(a), marks(b)
    changed = (delta[:, :, 0] > 32) | (delta[:, :, 1] > 32) | (delta[:, :, 2] > 32)
    return dict(pixels=h*w, delta=int(delta.sum()), changed=int(np.count_nonzero(changed)),
                initial=int(np.count_nonzero(left)), final=int(np.count_nonzero(right)),
                missing=int(np.count_nonzero(left & ~expand(right))),
                extra=int(np.count_nonzero(right & ~expand(left))))


def extract(page):
    raw = page.get_text("rawdict", flags=mu.TEXTFLAGS_RAWDICT & ~mu.TEXT_PRESERVE_IMAGES)
    for block in raw["blocks"]:
        for line in block.get("lines", []):
            for span in line["spans"]:
                for char in span["chars"]:
                    pos = mu.Point(char["origin"]) * page.rotation_matrix
                    yield char["c"], pos.x, pos.y


def inspect(sample, work, dpi):
    group, index, path, digest, count, edition = sample
    if hashlib.sha256(path.read_bytes()).hexdigest() != digest:
        raise ValueError("Changed source")
    row = dict(group=group, index=index, edition=edition, pages=[], outputs=[])
    with mu.open(path) as doc:
        if len(doc) != count or doc.needs_pass or not (doc.permissions & mu.PDF_PERM_COPY):
            raise ValueError("Unexpected count or permissions")
        if any(page.rect.width * page.rect.height * (dpi / 72) ** 2 > 6_000_000 for page in doc):
            raise ValueError("Page too large for this comparison")
        row["sourceRepaired"] = doc.is_repaired
        native = subprocess.run([*CHECK, "render", path, work, str(dpi)], capture_output=True, timeout=120)
        if native.returncode:
            raise ValueError("FreeSlate rendering failed")
        info = json.loads(native.stdout)
        if (info["PageCount"], info["Version"]) != (count, edition):
            raise ValueError("Unexpected native count or edition")
        row["fontSubstitution"] = any(w.startswith("Substituted font") for w in info["Warnings"])
        source, row["sourcePopplerMessage"] = poppler(path, work / "original", dpi, count)
        request = dict(Path=str(path), First=1, Last=count, Hash=digest)
        proc = subprocess.run([*CHECK, "static-check", work], input=(json.dumps(request)+"\n").encode(),
                              capture_output=True, timeout=120)
        if proc.returncode:
            raise ValueError("Static writer failed")
        exported = json.loads(proc.stdout)
        if "error" in exported or [x["version"] for x in exported["copies"]] != ["1.7", "2.0"]:
            raise ValueError("Unexpected static export")
        sizes = [(page.rect.width, page.rect.height) for page in doc]
        for n, page in enumerate(doc):
            actual = image(work / f"page-{n+1}.png")
            description = json.loads((work / f"page-{n+1}.json").read_bytes())
            text = compare.text_metrics(description, list(extract(page)))
            text["hasText"] = bool(compare.normalized(description["Text"])) or not text["textExact"]
            before_mu = pixmap(page, dpi)
            before_pop = image(source[n])
            row["pages"].append(dict(text=text, metrics={
                "mu-native": scores(before_mu, actual), "pop-native": scores(before_pop, actual),
                "mu-pop": scores(before_mu, before_pop)}))
        previous = None
        pop_hashes = []
        for item in exported["copies"]:
            version = item["version"]
            if not re.fullmatch(r"[a-f0-9]{32}\.pdf", item["name"]):
                raise ValueError("Unexpected scratch file name")
            record, previous = static_compare.inspect(work, item, sizes, previous, dpi, False)
            if not record["complete"] or record["outcome"] != "NoViolationsDetected" or record["omitted"]:
                record["failures"].append("validation")
            target = work / item["name"]
            pages, warning = poppler(target, work / ("copy" + version), dpi, count)
            with mu.open(target) as copy:
                for n, page in enumerate(copy):
                    output = image(pages[n])
                    signature = output.shape, hashlib.sha256(output.tobytes()).digest()
                    if version == "1.7":
                        pop_hashes.append(signature)
                    elif signature != pop_hashes[n]:
                        record["failures"].append("poppler-edition-pixels")
                    metrics = row["pages"][n]["metrics"]
                    metrics["mu-" + version] = scores(pixmap(doc[n], dpi), pixmap(page, dpi))
                    metrics["pop-" + version] = scores(image(source[n]), output)
            row["outputs"].append(dict(version=version, problems=record["failures"], popplerMessage=warning,
                                       mupdfMessage=bool(record.get("mupdf")), sizeError=record["maxDeviation"]))
    return row


def summary(rows):
    pages = [page for row in rows for page in row["pages"]]
    copies = [copy for row in rows for copy in row["outputs"]]
    metrics = {}
    for kind in pages[0]["metrics"]:
        values = [page["metrics"][kind] for page in pages]
        pixels = sum(v["pixels"] for v in values)
        errors = [v["delta"] / (3*v["pixels"]) for v in values]
        metrics[kind] = dict(mean=sum(v["delta"] for v in values)/(3*pixels),
                             median=statistics.median(errors), maximum=max(errors),
                             above32=sum(v["changed"] for v in values)/pixels,
                             blankMismatch=sum((v["initial"] == 0) != (v["final"] == 0) for v in values),
                             missing=sum(v["missing"] for v in values)/max(1,sum(v["initial"] for v in values)),
                             extra=sum(v["extra"] for v in values)/max(1,sum(v["final"] for v in values)))
    text = [p["text"] for p in pages if p["text"]["hasText"]]
    glyphs = sum(t["matchedGlyphs"] for t in text)
    return dict(sources=len(rows), pages=len(pages), copies=len(copies),
                sourceRepairs=sum(r["sourceRepaired"] for r in rows),
                sourcePopplerMessages=sum(r["sourcePopplerMessage"] for r in rows),
                fontSubstitutions=sum(r["fontSubstitution"] for r in rows),
                failedCopies=sum(bool(c["problems"]) for c in copies),
                copyMessages=sum(c["popplerMessage"] or c["mupdfMessage"] for c in copies),
                maxSizeError=max(c["sizeError"] for c in copies),
                textPages=len(text), textExact=sum(t["textExact"] for t in text),
                glyphs=glyphs, originError=sum((t["meanOriginErrorPt"] or 0)*t["matchedGlyphs"] for t in text)/glyphs
                if glyphs else None, metrics=metrics)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--prefix", type=Path, required=True, help="Common prefix of the three source manifest files")
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--dpi", type=int, default=96, choices=(72, 96, 144))
    args = parser.parse_args()
    mu.TOOLS.mupdf_display_warnings(False)
    mu.TOOLS.mupdf_display_errors(False)
    pop = subprocess.run(["pdftoppm", "-v"], capture_output=True, check=True)
    version = re.search(rb"version ([0-9.]+)", pop.stderr + pop.stdout)
    rows = []
    selected = list(samples(args.prefix))
    if len({s[3] for s in selected}) != len(selected) or {s[0] for s in selected} != {"generated", "external", "spec"}:
        raise ValueError("Expected distinct originals covering all three collections")
    for group, i, *rest in selected:
        with tempfile.TemporaryDirectory() as folder:
            rows.append(inspect((group, i, *rest), Path(folder), args.dpi))
        print(f"{group} {i} ({len(rows)}/{len(selected)})", flush=True)
    result = summary(rows)
    print(json.dumps(result, indent=2))
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(dict(dpi=args.dpi, mu=mu.VersionBind, poppler=version[1].decode(),
                                         pypdf=pypdf.__version__, summary=result, rows=rows), indent=2)+"\n",
                        encoding="utf-8")
    return int(bool(result["failedCopies"] or any(m["blankMismatch"] for m in result["metrics"].values())))


if __name__ == "__main__":
    raise SystemExit(main())
