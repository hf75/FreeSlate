"""Check incremental page updates with MuPDF, Poppler and the FreeSlate validator."""
import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path
import re
import subprocess
import tempfile

import pymupdf

from compare import CHECK


def validate(path):
    process = subprocess.run([*CHECK, "validate", path], capture_output=True, timeout=180)
    report = json.loads(process.stdout)
    if process.returncode not in (0, 1, 3) or report["Recovered"] or report["OmittedIssues"]:
        raise ValueError("Missing validation results or repaired input")
    issues = Counter((issue["Code"], issue["Severity"], issue["Page"], issue["ObjectNumber"])
                     for issue in report["Issues"])
    return report, issues


def pixels(page):
    pixmap = page.get_pixmap(dpi=72)
    return pixmap.width, pixmap.height, pixmap.digest


def check(source, destination, refuse):
    with pymupdf.open(source) as original:
        angle = (original[0].rotation + 90) % 360
        run = subprocess.run([*CHECK, "rotate", source, destination, "1", str(angle)],
                             timeout=180, capture_output=True)
        if refuse:
            if run.returncode != 2 or destination.exists():
                raise ValueError("Expected refusal without output")
            return dict(refused=True)
        if run.returncode:
            raise ValueError(run.stderr.decode("utf8", errors="replace")[:400])
        with destination.open("rb") as stream:
            if stream.read(source.stat().st_size) != source.read_bytes() or not stream.read(1):
                raise ValueError("Missing original byte prefix or appended data")
        # Some Windows builds write metadata using a local code page even with -enc.
        info = subprocess.run(["pdfinfo", "-f", "1", "-l", "1", destination],
                              check=True, capture_output=True, timeout=90).stdout
        if (not re.search(rb"(?m)^Pages:\s*%d\s*$" % len(original), info) or
                not re.search(rb"(?m)^Page\s+1 rot:\s*%d\s*$" % angle, info)):
            raise ValueError("Unexpected Poppler page count or rotation")
        with pymupdf.open(destination) as copy:
            if copy.is_repaired or len(copy) != len(original):
                raise ValueError("MuPDF needed repairs or page count changed")
            for number, page in enumerate(copy):
                reference = original[number]
                if number == 0:
                    reference.set_rotation(angle)
                if reference.rotation != page.rotation or pixels(reference) != pixels(page):
                    raise ValueError(f"Page {number+1} orientation or pixels differ")
    before, existing = validate(source)
    after, actual = validate(destination)
    if (after["RevisionCount"] != before["RevisionCount"] + 1 or
            after["Completed"] != before["Completed"] or
            after["EffectiveVersion"] != before["EffectiveVersion"] or
            after["PagesExamined"] != after["PageCount"] or after["PageCount"] != before["PageCount"]):
        raise ValueError("Revision count, effective version or page coverage changed unexpectedly")
    if actual - existing:
        raise ValueError(f"New findings: {(actual - existing).most_common(3)}")
    return dict(pages=after["PageCount"], angle=angle, previousIssues=existing.total(), issues=actual.total())


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("paths", type=Path, nargs="+")
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--expect-refusal", type=Path, action="append", default=[])
    args = parser.parse_args()
    inputs = {path.resolve() for root in args.paths
              for path in (root.rglob("*.pdf") if root.is_dir() else [root])}
    refusals = {path.resolve() for path in args.expect_refusal}
    if not inputs or not refusals <= inputs:
        parser.error("Provide PDF inputs including the specified refusal cases")
    records = []
    for source in sorted(inputs):
        row = dict(name=source.name, sha256=hashlib.sha256(source.read_bytes()).hexdigest())
        try:
            with tempfile.TemporaryDirectory() as temp:
                row.update(check(source, Path(temp) / "rotated.pdf", source in refusals))
        except (RuntimeError, ValueError, OSError, subprocess.SubprocessError) as error:
            row["error"] = str(error)
            print(source.name, str(error), flush=True)
        records.append(row)
    summary = dict(inputs=len(records), refused=sum(bool(r.get("refused")) for r in records),
                   pages=sum(r.get("pages", 0) for r in records), failures=sum("error" in r for r in records))
    print(summary)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(dict(summary=summary, files=records), indent=2) + "\n", encoding="utf-8")
    return int(summary["failures"] != 0)


if __name__ == "__main__":
    raise SystemExit(main())
