"""Verify range reads against full rendering and MuPDF page object identities.

Only aggregate measurements are retained. The source documents, page text
and rendered images stay local to the comparison.
"""
import argparse
import json
from pathlib import Path
import re
import subprocess
import tempfile

from PIL import Image
import pymupdf

from test_pdf import CHECK


def run(op, path, *args, status=0):
    p = subprocess.run([*CHECK, op, path, *args], capture_output=True, timeout=180)
    if p.returncode != status:
        raise RuntimeError(f"{op} exited with code {p.returncode}, expected {status}")
    return json.loads(p.stdout) if p.stdout else {}


def compare(path):
    with path.open("rb") as source:
        header = source.read(1024)
    if b"/Linearized" not in header:
        return None
    size = path.stat().st_size
    declared = re.search(rb"/L\s+([0-9]+)\b", header)
    if declared is None:
        raise ValueError("Missing length in linearization dictionary")
    if int(declared[1]) != size:
        run("hints", path, status=3)
        return {"stale": True}
    pages = run("hints", path)["Pages"]
    counts = []
    differences = []
    with pymupdf.open(path) as reference, tempfile.TemporaryDirectory() as tmp:
        if len(pages) != len(reference):
            raise ValueError("Page count differs from MuPDF")
        run("render", path, tmp, "72")
        for i, item in enumerate(pages, 1):
            if item["Page"] != i or reference.page_xref(i - 1) != item["Group"]["FirstObject"]:
                raise ValueError(f"Page {i} identity differs from MuPDF")
            output = Path(tmp) / f"part-{i}.png"
            info = run("preview", path, output, str(i))
            counts.append(info["BytesRead"])
            full = Path(tmp) / f"page-{i}"
            with Image.open(output) as actual, Image.open(full.with_suffix(".png")) as expected:
                if (info["Number"] != i or actual.size != expected.size or
                        actual.convert("RGBA").tobytes() != expected.convert("RGBA").tobytes() or
                        json.loads(full.with_suffix(".json").read_bytes())["Text"] != info["Text"]):
                    differences.append(i)
    return dict(pages=len(pages), bytes=size, minimumRead=min(counts), maximumRead=max(counts),
                partialReads=sum(n < size for n in counts), differences=differences)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    records = []
    for path in sorted(args.folder.rglob("*.pdf")):
        try:
            item = compare(path)
        except (ValueError, RuntimeError, subprocess.TimeoutExpired) as exc:
            item = {"failure": type(exc).__name__ if isinstance(exc, subprocess.TimeoutExpired) else str(exc)}
        if item:
            records.append(item)
            print(item, flush=True)
    args.out.write_text(json.dumps(records, indent=2) + "\n", encoding="utf-8")
    if not any(r.get("pages") for r in records) or any(r.get("failure") or r.get("differences") for r in records):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
