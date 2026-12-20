"""Recheck every previously incomplete local input using explicit resources.

Only opaque input hashes, aggregate counts and font evidence enter the output.
The original diagnostic reports and the PDFs stay local.
"""
import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path
import subprocess

from test_pdf import CHECK


def digest(path):
    with path.open('rb') as src:
        return hashlib.file_digest(src, 'sha256').hexdigest().upper()


def check(row, root, profile, fonts, limit):
    source = (root / row["relative"]).resolve(strict=True)
    if not source.is_relative_to(root) or digest(source) != row["hash"].upper():
        raise ValueError("Source outside its root or no longer matches the baseline")
    run = subprocess.run([*CHECK, "validate-with-options", source, str(limit), profile or "-", fonts],
                         capture_output=True, timeout=900)
    if run.returncode not in (0, 1, 3):
        raise RuntimeError(f"Validator failed on {row['hash']} with status {run.returncode}")
    now = json.loads(run.stdout)
    old = row["report"]
    if (now["PageCount"] != old["PageCount"] or now["PagesExamined"] != now["PageCount"] or
            now["OmittedIssues"] or digest(source) != row["hash"].upper()):
        raise RuntimeError(f"Page loss, changed input or report overflow for {row['hash']}")
    if profile and now["CmykProofProfileSha256"].upper() != digest(profile):
        raise RuntimeError("Proof profile mismatch")
    # Keep errors visible even when the processing limitation has gone.
    def errors(report):
        return Counter((i["Clause"], i["Code"], i["Page"], i["ObjectNumber"])
                       for i in report["Issues"] if i["Severity"] == "Error")
    lost = errors(old) - errors(now)
    if lost:
        raise RuntimeError(f"Lost {sum(lost.values())} previously reported errors for {row['hash']}")
    limits = Counter()
    for item in now["Issues"]:
        if item["Severity"] == "Limitation":
            what = item["Message"]
            limits[what if what.startswith("Substituted font ") else item["Code"]] += 1
    return dict(hash=row["hash"], pages=now["PageCount"], before=old["Outcome"], after=now["Outcome"],
                completed=now["Completed"], errors=sum(errors(now).values()), limitations=limits,
                retained=len(now["Issues"]), fonts=now["LocalFonts"])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("baseline", type=Path)
    parser.add_argument("--root", type=Path, default=Path("spec"))
    parser.add_argument("--profile", type=Path)
    parser.add_argument("--fonts", default="system")
    parser.add_argument("--limit", type=int, default=32768)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    root = args.root.resolve(strict=True)
    with args.baseline.open(encoding="utf-8-sig") as src:
        rows = [r for line in src if not (r := json.loads(line))["report"]["Completed"]]
    if not rows or len({r["hash"] for r in rows}) != len(rows):
        raise ValueError("Expected distinct incomplete inputs")
    results = []
    for row in rows:
        needs_proof = any(issue["Message"] == "DeviceCMYK converted without output profile"
                          for issue in row["report"]["Issues"])
        result = check(row, root, args.profile if needs_proof else None, args.fonts, args.limit)
        result["proofApplied"] = bool(needs_proof and args.profile)
        results.append(result)
        print(len(results), result["pages"], result["completed"], result["errors"],
              len(result["limitations"]), flush=True)
    summary = dict(inputs=len(results), pages=sum(r["pages"] for r in results),
                   completed=sum(r["completed"] for r in results),
                   outcomes=Counter(r["after"] for r in results),
                   proof=digest(args.profile) if args.profile else None, limit=args.limit)
    print(summary)
    args.out.write_text(json.dumps(dict(summary=summary, results=results), indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
