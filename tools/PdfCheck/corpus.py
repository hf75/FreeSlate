"""Summarize PdfCheck directory validation JSONL and compare by file content.

Each SHA-256 counts once across all inputs. Outcome and completion are distinct.
Only common documents participate in outcome changes. Exit 2 on unreadable or
conflicting evidence, 1 for configured regression failures, otherwise 0.
"""
import argparse
from collections import Counter, defaultdict
import json
from pathlib import Path
import re
import sys


def load(paths):
    reports = {}
    for path in paths:
        count = 0
        with path.open(encoding="utf-8-sig") as source:
            for number, line in enumerate(source, 1):
                try:
                    row = json.loads(line)
                    if "error" in row:
                        raise ValueError(f"unreadable PDF {row.get('relative', '')}")
                    key = row["hash"].upper()
                    report = row["report"]
                    if not re.fullmatch(r"[A-F0-9]{64}", key):
                        raise ValueError("invalid SHA-256")
                    if report["Outcome"] not in ("NoViolationsDetected", "ViolationsFound", "Incomplete"):
                        raise ValueError("unexpected outcome")
                    if not isinstance(report["Completed"], bool) or not isinstance(report["Issues"], list):
                        raise ValueError("incomplete report")
                    for name in ("PageCount", "PagesExamined", "OmittedIssues", "ObjectsExamined"):
                        if not isinstance(report[name], int) or report[name] < 0:
                            raise ValueError(f"invalid {name}")
                    codes = Counter((issue["Severity"], issue["Clause"], issue["Code"]) for issue in report["Issues"])
                    advice = report.get("PortabilityAdvice", [])
                    if (not isinstance(advice, list) or
                            any(entry["Severity"] != "Advice" or not isinstance(entry["Code"], str) or
                                not entry["Code"] for entry in advice)):
                        raise ValueError("invalid compatibility advice")
                    tips = frozenset(entry["Code"] for entry in advice)
                    if len(tips) != len(advice):
                        raise ValueError("expected one example per compatibility code")
                    stats = (report["Outcome"], report["Completed"], report["PageCount"], report["PagesExamined"],
                             report["ObjectsExamined"], report["OmittedIssues"], tips, codes)
                    if key in reports and reports[key] != stats:
                        raise ValueError("different results for the same document within one run")
                    reports[key] = stats
                    count += 1
                except (KeyError, TypeError, ValueError, AttributeError) as exc:
                    raise ValueError(f"{path} line {number}: {exc}") from exc
        if not count:
            raise ValueError(f"{path} contains no validation reports")
    return reports


def summarize(reports):
    outcomes, hits, documents = Counter(), Counter(), Counter()
    complete = pages = examined = objects = omitted = 0
    advised, advice = 0, Counter()
    for outcome, done, total, checked, indexed, dropped, tips, codes in reports.values():
        advised += bool(tips)
        advice.update(tips)
        outcomes[outcome] += 1
        complete += done
        pages += total
        examined += checked
        objects += indexed
        omitted += dropped
        hits.update(codes)
        documents.update(codes.keys())
    return dict(uniqueFiles=len(reports), outcomes=outcomes, completedFiles=complete, pages=pages,
                pagesExamined=examined, objectsExamined=objects, omittedIssues=omitted,
                filesWithPortabilityAdvice=advised, portabilityAdviceByFile=advice,
                findings=[dict(severity=s, clause=c, code=k, files=documents[s, c, k], occurrences=hits[s, c, k])
                          for s, c, k in sorted(hits, key=lambda x: (-documents[x], x))])


def compare(before, after):
    common = before.keys() & after.keys()
    if not common:
        raise ValueError("the two runs have no common SHA-256 values")
    transitions, gained, lost = Counter(), Counter(), Counter()
    incomplete, fewer = [], []
    examples = defaultdict(list)
    for key in sorted(common):
        old, new = before[key], after[key]
        transitions[old[0] + " -> " + new[0]] += 1
        if old[1] and not new[1]:
            incomplete.append(key)
        if old[3] > new[3]:
            fewer.append(key)
        for group, delta in [(gained, new[-1].keys() - old[-1].keys()), (lost, old[-1].keys() - new[-1].keys())]:
            for code in delta:
                group[code] += 1
                if group is gained and len(examples[code]) < 3:
                    examples[code].append(key)
    return dict(commonFiles=len(common), addedFiles=len(after) - len(common), removedFiles=len(before) - len(common),
                transitions=transitions, newlyIncomplete=incomplete, fewerPagesExamined=fewer,
                codes=[dict(severity=s, clause=c, code=k, addedIn=gained[s, c, k], removedIn=lost[s, c, k],
                            exampleHashes=examples[s, c, k]) for s, c, k in sorted(gained.keys() | lost.keys())])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, nargs="+")
    parser.add_argument("--baseline", type=Path, nargs="+")
    parser.add_argument("--out", type=Path)
    parser.add_argument("--require-progress", action="store_true",
                        help="Fail on removed PDFs, lost completion or fewer checked pages relative to baseline")
    args = parser.parse_args()
    if args.require_progress and not args.baseline:
        parser.error("--require-progress needs --baseline")
    try:
        if args.out and args.out.resolve() in {p.resolve() for p in args.input + (args.baseline or [])}:
            raise ValueError("output must differ from the input reports")
        current = load(args.input)
        result = summarize(current)
        result["scope"] = "Implemented checks only. Counts exclude omitted issues and do not establish ISO conformance."
        failed = False
        if args.baseline:
            delta = result["comparison"] = compare(load(args.baseline), current)
            failed = args.require_progress and bool(delta["newlyIncomplete"] or delta["fewerPagesExamined"] or delta["removedFiles"])
        data = json.dumps(result, indent=2, sort_keys=True) + "\n"
        if args.out:
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(data, encoding="utf-8")
        else:
            print(data, end="")
        return int(failed)
    except (OSError, ValueError) as exc:
        print(exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
