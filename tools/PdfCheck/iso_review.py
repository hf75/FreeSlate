"""Manual crosswalk from precise ISO PDF locations to checked examples.

No inference from word counts or section names. Only explicit assignments
made during review contribute evidence. The report retains open locations.
"""
import argparse
from collections import Counter, defaultdict
import csv
from pathlib import Path
import re

from iso_evidence import CAT, EDITIONS, rows

REVIEW_FIELDS = "edition clause items disposition rules observation".split()
STATES = ("example","aggregate","context","replaced","limit","open")


def indices(value):
    """Expand explicit ascending one-based runs. New items need separate review."""
    if not re.fullmatch(r"[1-9]\d{0,5}(?:-[1-9]\d{0,5})?(?:,[1-9]\d{0,5}(?:-[1-9]\d{0,5})?)*",value):
        raise ValueError(f"Bad location range {value!r}")
    previous = 0
    for part in value.split(","):
        left,_,right = part.partition("-")
        a,b = int(left),int(right or left)
        if a<=previous or b<a or b-a>10000:
            raise ValueError(f"Out-of-order or excessive location range {value}")
        yield from range(a,b+1)
        previous = b


def load(path):
    with path.open(encoding="utf-8",newline="") as stream:
        return list(csv.DictReader(stream,delimiter="\t"))


def audit(locations,reviews,requirements):
    keys = {row["id"]:row for row in requirements}
    spots = {}
    counts = Counter()
    for item in locations:
        edition,clause = name = (item["edition"],item["clause"])
        counts[name] += 1
        identifier = (edition,clause,int(item["item"]))
        if edition not in EDITIONS or identifier[2]!=counts[name]:
            raise ValueError(f"Missing, duplicate or unrecognized location {identifier}")
        spots[identifier] = item
    if not spots:
        raise ValueError("Empty location inventory")
    claims = {}
    for number,record in enumerate(reviews,2):
        def error(message):
            raise ValueError(f"review.tsv line {number}: {message}")
        if list(record)!=REVIEW_FIELDS or not all(record.values()):
            error("malformed record")
        edition,clause = record["edition"],record["clause"]
        kind = record["disposition"]
        if kind not in STATES or edition not in EDITIONS:
            error("unknown disposition or edition")
        if record["observation"].strip() in ("","-"):
            error("explain the manual decision")
        rules = record["rules"].split(",") if record["rules"]!="-" else []
        if not rules and kind in ("example","aggregate"):
            error("missing rule ID")
        if len(set(rules))!=len(rules):
            error("repeated rule")
        for rule in rules:
            if rule not in keys:
                error(f"unknown rule {rule}")
            if keys[rule][EDITIONS[edition]]=="-":
                error(f"no corresponding edition for {rule}")
        for position in indices(record["items"]):
            key = (edition,clause,position)
            if key not in spots:
                error(f"unrecognized location {key}")
            if key in claims:
                error(f"repeated assignment {key}")
            source = spots[key]["source"]
            if source in ("deletion","struck") and kind not in ("replaced","open"):
                error("withdrawn text cannot be assigned as an active requirement")
            if kind=="replaced" and source not in ("deletion","struck"):
                error("replacement needs an explicit deletion marker")
            claims[key] = record
    return spots,claims


def chapter_data(items,claims):
    summary = defaultdict(Counter)
    for k,item in items.items():
        bucket = summary[k[0], k[1].split(".")[0]]
        bucket[claims[k]["disposition"] if k in claims else "unreviewed"] += 1
        bucket["total"] += 1
    return summary


def report(items,claims):
    counts = chapter_data(items,claims)
    out = ["# ISO 32000 individual review", "",
           "The [location index](../catalog/format/pdf/locations.tsv) records lexical leads, table captions, "
           "EC3 markup and addendum pages. The [manual review](../catalog/format/pdf/review.tsv) uses "
           "one-based item numbers within each edition and clause. Its rule IDs refer to the "
           "[implementation register](../catalog/format/pdf/requirements.tsv). "
           "The [chapter report](pdf-chapters.md) checks those rules against actual passing tests.", "",
           "A location can be a date, an editorial change or a cross-reference. A single sentence can also "
           "impose several independent conditions. Algorithms, figures and table rows can define behaviour "
           "without using a marker. These totals cannot measure the percentage of ISO requirements implemented.", "",
           "An **example** links an explicitly reviewed behaviour to a test. **Aggregate** identifies an "
           "overarching obligation whose verification depends on other clauses. **Context** identifies "
           "wording, definitions, examples or references without an additional implementation decision at "
           "that location. **Replaced** preserves a deletion annotation or a term inside a deletion. "
           "**Limit** describes an actual restriction. **Open** records a specific gap. **Unreviewed** "
           "has no manual assignment. An example demonstrates the cases checked by that test.", "",
           "## Review by chapter", "",
           "| PDF | Chapter | Locations | Example | Aggregate | Context | Replaced | Limit | Open | Unreviewed |",
           "|---|---|---:|---:|---:|---:|---:|---:|---:|---:|"]
    for edition in EDITIONS:
        total = Counter()
        for (v,c),bucket in counts.items():
            if v!=edition:
                continue
            total.update(bucket)
            out.append(f"| {v} | {c} | "+" | ".join(f"{bucket[s]:,}" for s in ("total",*STATES,"unreviewed"))+" |")
        out.append(f"| **{edition}** | **Total** | "+" | ".join(
            f"**{total[s]:,}**" for s in ("total",*STATES,"unreviewed"))+" |")
    out.extend(["","## Reproduction","",
        "Run `python -B tools/PdfCheck/iso_locations.py --check` with the local source PDFs. "
        "It compares the original six marker counts with the existing page and clause indexes, "
        "identifies words inside deletion quadrilaterals, and checks all table identifiers. "
        "The additional vocabulary includes mandatory, forbidden, prohibited, recommended and permitted. "
        "Markup and replacement pages are individual leads. Read them together with the surrounding base text. "
        "Some changes span a whole paragraph. A geometric overlap alone does not determine the revised meaning.","",
        "Run `python -B tools/PdfCheck/iso_review.py --check` to verify the crosswalk without either PDF. "
        "The checker rejects overlapping ranges, absent locations, unknown rule IDs, unsupported editions "
        "and assignments that treat deleted markers as active evidence. "
        "Use `--pending 2.0 7.3.3` to list outstanding coordinates for one clause.",""])
    return "\n".join(out)



def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--locations",type=Path,default=CAT/"locations.tsv")
    parser.add_argument("--reviews",type=Path,default=CAT/"review.tsv")
    parser.add_argument("--out",type=Path,default=CAT.parents[2]/"docs/pdf-requirements.md")
    parser.add_argument("--check",action="store_true")
    parser.add_argument("--pending",nargs=2,metavar=("EDITION","CLAUSE"))
    args = parser.parse_args()
    items,claims = audit(load(args.locations),load(args.reviews),rows("requirements"))
    if args.pending:
        target = tuple(args.pending)
        if not any(k[:2]==target for k in items):
            parser.error("Unrecognized edition or clause without locations")
        for key,row in items.items():
            if key[:2]==target and key not in claims:
                print("\t".join(row.values()))
        return
    content = report(items,claims)
    if args.check:
        if args.out.read_text(encoding="utf-8")!=content:
            raise ValueError(f"Stale review report {args.out}")
    else:
        args.out.write_bytes(content.encode("utf-8"))
    for v in EDITIONS:
        counts = Counter(claims[k]["disposition"] if k in claims else "unreviewed"
                         for k in items if k[0]==v)
        print(v,dict(counts))


if __name__ == "__main__":
    main()
