"""Verify viewer print copies against an explicit Print event and a PDF renderer."""
import argparse
import hashlib
import json
from pathlib import Path
import subprocess
import tempfile

import pymupdf

from test_pdf import CHECK


def run(*args):
    return subprocess.run([*CHECK, *args], check=True, capture_output=True, timeout=180).stdout


def compare(source, folder):
    target = folder / "paper.pdf"
    run("print-copy", source, target)
    report = json.loads(run("validate", target))
    if not report["Completed"] or report["Issues"]:
        raise ValueError("Incomplete or invalid print PDF")
    run("render", source, folder, "72", "--usage", "Print", "--export")
    with (pymupdf.open(source) as original, pymupdf.open(folder / "export.pdf") as expected,
          pymupdf.open(target) as copy):
        if copy.is_repaired or not (len(original) == len(copy) == len(expected) == report["PagesExamined"]):
            raise ValueError("Output requires repair or changed page count")
        for i, page in enumerate(copy):
            if max(abs(x - y) for x, y in zip(original[i].rect, page.rect)) > 0.02:
                raise ValueError(f"Page {i + 1} dimensions differ")
            if page.get_pixmap(dpi=72).digest != expected[i].get_pixmap(dpi=72).digest:
                raise ValueError(f"Page {i + 1} differs from explicit print event")
        return len(copy)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("paths", type=Path, nargs="+")
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    sources = {path.resolve() for root in args.paths for path in
               (root.rglob("*.pdf") if root.is_dir() else [root])}
    if not sources:
        parser.error("Provide PDF inputs with both copy and high quality print permission")
    rows = []
    for path in sorted(sources):
        row = dict(sha256=hashlib.sha256(path.read_bytes()).hexdigest())
        try:
            with tempfile.TemporaryDirectory() as work:
                row["pages"] = compare(path, Path(work))
        except (ValueError, RuntimeError, OSError, subprocess.SubprocessError) as error:
            row["error"] = str(error)[:240]
            print(path.name, row["error"], flush=True)
        rows.append(row)
    summary = dict(inputs=len(rows), pages=sum(row.get("pages", 0) for row in rows),
                   failures=sum("error" in row for row in rows))
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(dict(summary=summary, files=rows), indent=2) + "\n", encoding="utf-8")
    print(summary)
    return int(summary["failures"] > 0)


if __name__ == "__main__":
    raise SystemExit(main())
