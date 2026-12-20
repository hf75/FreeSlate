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

import corpus
from test_pdf import CHECK


def digest(path):
    with path.open('rb') as src:
        return hashlib.file_digest(src, 'sha256').hexdigest().upper()


def errors(report):
    return Counter((i["Clause"], i["Code"], i["Page"], i["ObjectNumber"])
                   for i in report["Issues"] if i["Severity"] == "Error")


def current_evidence(paths, keys):
    # The per-file summary kept by corpus.load lacks object and page numbers.
    # Preserve these for the small set of interest, including repeated findings.
    evidence = {}
    for path in paths:
        with path.open(encoding="utf-8-sig") as src:
            for line in src:
                row = json.loads(line)
                key = row["hash"].upper()
                if key in keys:
                    counts = errors(row["report"])
                    if evidence.setdefault(key, counts) != counts:
                        raise ValueError("Conflicting current findings for the same document")
    if set(evidence) != keys:
        raise ValueError("Follow-up inputs are missing from the current corpus")
    return evidence


def check(row, root, profile, fonts, limit, current=None, registrations=None):
    source = (root / row["relative"]).resolve(strict=True)
    if not source.is_relative_to(root) or digest(source) != row["hash"].upper():
        raise ValueError("Source outside its root or no longer matches the baseline")
    dirs = [fonts] if isinstance(fonts, (str, Path)) else list(fonts)
    command = [*CHECK, "validate-with-options", source, str(limit), profile or "-", *dirs]
    if registrations:
        command.extend(["--registered-names", registrations])
    run = subprocess.run(command, capture_output=True, timeout=900)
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
    found = errors(now)
    lost = (errors(old) | (current or Counter())) - found
    if lost:
        raise RuntimeError(f"Lost {sum(lost.values())} previously reported errors for {row['hash']}")
    limits = Counter()
    for item in now["Issues"]:
        if item["Severity"] == "Limitation":
            what = item["Message"]
            limits[what if what.startswith("Substituted font ") else item["Code"]] += 1
    if any(f["Unverified"] for f in now["LocalFonts"]) and now["Completed"]:
        raise RuntimeError(f"Unverified local metrics for {row['hash']}")
    expected = "ViolationsFound" if found else "NoViolationsDetected" if now["Completed"] else "Incomplete"
    if (expected != now["Outcome"] or now["Completed"] and limits or
            run.returncode != {"ViolationsFound": 1, "NoViolationsDetected": 0, "Incomplete": 3}[expected]):
        raise RuntimeError(f"Inconsistent validator status for {row['hash']}")
    return dict(hash=row["hash"].upper(), pages=now["PageCount"], before=old["Outcome"], after=now["Outcome"],
                objects=now["ObjectsExamined"], omitted=now["OmittedIssues"],
                completed=now["Completed"], errors=sum(found.values()), limitations=limits,
                registrations=now["NameRegistrationChecks"], retained=len(now["Issues"]), fonts=now["LocalFonts"])


def combined(ordinary, followups):
    """Count each hash exactly once and keep failing files in the denominator."""
    if not ordinary:
        raise ValueError("No current corpus")
    pending = set(ordinary)
    complete = pages = objects_total = 0
    outcomes = Counter()
    for current in followups:
        key = current["hash"]
        if key not in pending:
            raise ValueError("Overlapping or unknown follow-up")
        pending.remove(key)
        outcome, done, count, examined, objects, _, _, codes = ordinary[key]
        previous = sum(n for (severity, _, _), n in codes.items() if severity == "Error")
        if (count != current["pages"] or examined > count or objects > current["objects"] or current["omitted"] or
                previous > current["errors"] or bool(current["errors"]) != (current["after"] == "ViolationsFound") or
                current["completed"] and current["after"] == "Incomplete" or
                outcome == "ViolationsFound" and current["after"] != "ViolationsFound" or
                done and not current["completed"] or current["completed"] and current["limitations"]):
            raise ValueError("Inconsistent or regressed follow-up")
        complete += int(current["completed"])
        outcomes[current["after"]] += 1
        pages += count
        objects_total += current["objects"]
    for key in pending:
        outcome, done, count, examined, objects, omitted, _, codes = ordinary[key]
        if done and (omitted or count != examined or outcome == "Incomplete" or
                     any(s == "Limitation" for s, _, _ in codes) or
                     any(s == "Error" for s, _, _ in codes) != (outcome == "ViolationsFound")):
            raise ValueError("Inconsistent ordinary completion")
        objects_total += objects
        complete += int(done)
        outcomes[outcome] += 1
        pages += examined
    return dict(uniqueFiles=len(ordinary), completed=complete, incomplete=len(ordinary)-complete,
                pagesExamined=pages, objectsExamined=objects_total, outcomes=outcomes)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("baseline", type=Path)
    parser.add_argument("--root", type=Path, default=Path("spec"))
    parser.add_argument("--profile", type=Path)
    parser.add_argument("--fonts", nargs="+", default=["system"], help="system or trusted font directories")
    parser.add_argument("--corpus", nargs="+", type=Path, help="reports from this build with the same name policy")
    parser.add_argument("--registered-names", type=Path, help="shared registration policy for every recheck")
    parser.add_argument("--require-complete", action="store_true", help="reject any unresolved file")
    parser.add_argument("--limit", type=int, default=32768)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    inputs = (args.corpus or []) + [args.baseline, args.profile, args.registered_names]
    if args.out.resolve() in {p.resolve() for p in inputs if p}:
        parser.error("Output must differ from all inputs")
    root = args.root.resolve(strict=True)
    with args.baseline.open(encoding="utf-8-sig") as src:
        rows = [r for line in src if not (r := json.loads(line))["report"]["Completed"]]
    keys = {r["hash"].upper() for r in rows}
    if not rows or len(keys) != len(rows):
        raise ValueError("Expected distinct incomplete inputs")
    policy = digest(args.registered_names) if args.registered_names else None
    ordinary = corpus.load(args.corpus) if args.corpus else {}
    current = current_evidence(args.corpus, keys) if args.corpus else {}
    results = []
    for row in rows:
        needs_proof = any(issue["Message"] == "DeviceCMYK converted without output profile"
                          for issue in row["report"]["Issues"])
        result = check(row, root, args.profile if needs_proof else None, args.fonts, args.limit,
                       current.get(row["hash"].upper()), args.registered_names)
        result["proofApplied"] = bool(needs_proof and args.profile)
        results.append(result)
        print(len(results), result["pages"], result["completed"], result["errors"],
              len(result["limitations"]), flush=True)
    if args.registered_names and digest(args.registered_names) != policy:
        raise ValueError("Registration policy changed during replay")
    summary = dict(inputs=len(results), pages=sum(r["pages"] for r in results), namePolicy=policy,
                   completed=sum(r["completed"] for r in results),
                   outcomes=Counter(r["after"] for r in results),
                   proof=digest(args.profile) if args.profile else None, limit=args.limit)
    if args.corpus:
        summary["combined"] = combined(ordinary, results)
    print(summary)
    args.out.write_text(json.dumps(dict(summary=summary, results=results), indent=2) + "\n", encoding="utf-8")

    if args.require_complete and (summary["completed"] != len(results) or summary.get("combined", {}).get("incomplete", 0)):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
