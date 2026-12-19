"""Cross-check the 210 overarching locations and 11 limits against one complete regression."""
import argparse
from collections import Counter, defaultdict
import json
from pathlib import Path

import iso_chapters
from iso_evidence import EDITIONS, rows
from iso_review import audit, indices


# Counts are for the reviewed baseline. A deleted row must not shrink the check.
BASE = Counter({("1.7","aggregate"):96, ("2.0","aggregate"):114,
                ("1.7","limit"):6, ("2.0","limit"):5})


def require_passes(report):
    if (not report["oraclesRequested"] or report["testsRun"] <= 0 or report["passed"] != report["testsRun"]
            or any(report[k] for k in ("invalidReferences","failures","expectedFailures",
                                       "unexpectedSuccesses","skipped"))):
        raise ValueError("A complete passing run with oracle checks enabled is required")


def evidence_index(requirements, results):
    """Match the actual implementation, test, role and edition before selecting a scope."""
    expected = {r["id"] for r in requirements}
    if set(results) != expected or len(expected) != len(requirements):
        raise ValueError("The evidence and implementation register differ")
    index = defaultdict(set)
    for r in requirements:
        key = r["id"]
        result = results[key]
        locations = {v: r[col] for v,col in EDITIONS.items() if r[col] != "-"}
        if (result["evidence"] != "examplePassed" or not locations or
                result["test"].rsplit(".",1)[-1] != r["test"] or
                any(result[k] != r[k] for k in ("source","role","feature")) or
                {v:loc["clause"] for v,loc in result["locations"].items()} != locations):
            raise ValueError(f"Missing, mismatched or unsuccessful test for {key}")
        for v,clause in locations.items():
            index[v,"all"].add(key)
            index[v,r["role"]].add(key)
            parts = clause.split(".")
            for end in range(1,len(parts)+1):
                index[v,".".join(parts[:end])].add(key)
    return index


def crosscheck(baseline, claims, index, results):
    checked = {}
    counts = Counter()
    for row in baseline:
        v,c = row["edition"],row["clause"]
        scope = set()
        for token in row["scope"].split(","):
            keys = index.get((v,token))
            if not keys:
                raise ValueError(f"Unknown or empty scope {v} / {token}")
            scope.update(keys)
        for n in indices(row["items"]):
            key = v,c,n
            if key in checked or key not in claims:
                raise ValueError(f"Duplicate or missing cross-check {key}")
            claim = claims[key]
            state = claim["disposition"]
            direct = set(claim["rules"].split(",")) - {"-"}
            if state == "context":
                if direct or row["baseline"] != "aggregate":
                    raise ValueError(f"Unexpected editorial disposition {key}")
                checked[key] = set()
            elif state in ("example","limit") and direct and direct <= index[v,"all"]:
                linked = direct | scope
                if len({results[x]["test"] for x in linked}) < 2:
                    raise ValueError(f"No independent companion case {key}")
                checked[key] = linked
            else:
                raise ValueError(f"Missing active tests or unresolved disposition {key}")
            counts[v,row["baseline"]] += 1
    if counts != BASE:
        raise ValueError(f"Incomplete baseline {counts}")
    return checked


def summary(report):
    require_passes(report)
    iso_chapters.review(report)  # includes the SHA-256 checks for both catalogs and all ISO tables
    requirements = rows("requirements")
    spots,claims = audit(rows("locations"),rows("review"),requirements)
    if len(claims) != len(spots):
        raise ValueError("Unreviewed locations")
    results = report["iso"]["obligations"]
    index = evidence_index(requirements,results)
    baseline = rows("crosschecks")
    checked = crosscheck(baseline,claims,index,results)
    prior_limits = {(r["edition"],r["clause"],i) for r in baseline if r["baseline"]=="limit"
                    for i in indices(r["items"])}
    groups = defaultdict(list)
    limits, scoped = {}, {}
    for key in checked:
        v,c,n = key
        groups[v,c.split(".")[0]].append(key)
        claim = claims[key]
        if claim["disposition"] == "limit":
            limits[v,c,claim["items"]] = claim["observation"]
        elif key in prior_limits:
            scoped[v,c,claim["items"]] = claim["observation"]
    lines = ["# Combined PDF checks", "",
             "The [baseline](../catalog/format/pdf/crosschecks.tsv) identifies 210 cross-cutting "
             "locations and 11 limitations by edition, clause and local item number. "
             "Every active item requires its [explicit examples](../catalog/format/pdf/review.tsv) "
             "and all registered examples in its additional scope. A scope selects a product role, "
             "a clause with its descendants, or the entire edition. Commas combine scopes. "
             "Editorial context carries no test credit.", "",
             f"The full run passed {report['passed']:,} tests with optional comparisons enabled. "
             f"All {len(results):,} registered rules have a passing example. "
             "The table counts distinct rules and test methods per row. Rows overlap. "
             "The tests cover selected inputs and product paths. Neither broad scopes nor passing "
             "examples establish full ISO or external format conformance.", "",
             "| PDF | Chapter | Items | Example | Context | Limit | Rules | Test methods |",
             "|---|---|---:|---:|---:|---:|---:|---:|"]
    for (v,c),keys in groups.items():
        stats = Counter(claims[k]["disposition"] for k in keys)
        rules = set().union(*(checked[k] for k in keys))
        tests = {results[r]["test"] for r in rules}
        lines.append(f"| {v} | {c} | {len(keys)} | {stats['example']} | {stats['context']} | "
                     f"{stats['limit']} | {len(rules)} | {len(tests)} |")
    counts = Counter(claims[k]["disposition"] for k in checked)
    lines += ["",f"The {len(checked)} locations comprise {counts['example']} with scoped examples, "
              f"{counts['context']} with editorial context and {counts['limit']} with remaining limitations."]
    if scoped:
        lines += ["", "## Previously limited locations with scoped examples", "",
                  "These examples apply to the stated processing paths. Preconditions and resource "
                  "limits continue to apply. The normal reader retains its input budget.", ""]
        for (v,c,items),note in scoped.items():
            lines.append(f"- **PDF {v} §{c} ({items})** {note}")
    lines += ["", "## Remaining boundaries", ""]
    for (v,c,items),note in limits.items():
        lines.append(f"- **PDF {v} §{c} ({items})** {note}")
    return "\n".join(lines)+"\n"


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("evidence",type=Path)
    parser.add_argument("--out",type=Path,required=True)
    args = parser.parse_args()
    args.out.write_text(summary(json.loads(args.evidence.read_bytes())),encoding="utf-8",newline="\n")
