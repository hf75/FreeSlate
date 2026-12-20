"""Recheck PDF source locators, including headings outside the modal inventory.

Only identifiers, counts and coordinates leave the source PDFs. A hit is a
navigation aid, never a new assertion of coverage or a confirmed defect.
"""
import argparse
from bisect import bisect_right
from collections import Counter, defaultdict
import csv
from pathlib import Path
import re

import pymupdf as mu

from catalog import CAT, LOCAL, ROOT
import iso_index as index
import iso_locations as locations
from iso_review import audit, load

ALGORITHM = re.compile(r"^(?:(\d+(?:\.\d+)+)\s+)?Algorithm(?:\s+(\d+(?:\.[A-Z])?))?\s*[:—-]")
# Enrich the modal inventory with blocks containing conditions or defaults
# but none of its terms. Blocks may span several cells, or split a sentence.
CONDITIONS = re.compile(r"\b(if|unless|except|otherwise|default|only when)\b", re.I)
SIGNALS = {
    "refusal": re.compile(r"throw new (?:Platform)?NotSupportedException\b"),
    "limitation": re.compile(r'"Limitation"'),
    "warning": re.compile(r"\bWarnings\.Add\("),
    "resource": re.compile(r'"[^"\n]*\b(?:limit|budget|too many|excessive)\b[^"\n]*"', re.I),
}
# Reviewed exceptions in docs/pdf-quality-audit.md. A caption can legitimately
# point to a rule under another heading. Preserve the actual linked evidence.
CROSS_LINKS = {
    ("27", "27"): "recipient-write recipient-s3",
    ("129", "127"): "screen-numbers screen-threshold-data",
    ("242", "245"): "fdf-catalog-envelope fdf-header",
    ("273", "284"): "media-data media-section",
    ("360", "-"): "press-undefined press-explicit",
    ("361", "-"): "press-style press-guides",
}
CONTEXT_20 = {"35", "323a", "L.1", "O.1", "O.2"}


def check_captions(captions):
    exceptions = {(edition, tables[i]): set(ids.split())
                  for tables, ids in CROSS_LINKS.items()
                  for i, edition in enumerate(("1.7", "2.0")) if tables[i] != "-"}
    for ed, _, _, table, kind, links, _, direct in captions:
        if direct != "-":
            continue
        if kind == "context" and ed == "2.0" and table in CONTEXT_20:
            continue
        required = exceptions.get((ed, table))
        if kind != "example" or not required or not required.issubset(links.split(",")):
            raise ValueError(f"Review evidence for PDF {ed} table {table}")


def register(name):
    return load(CAT / (name + ".tsv"))


def reconcile(name, actual):
    expected = [tuple(row.values()) for row in register(name)]
    if expected != [tuple(map(str, row)) for row in actual]:
        raise ValueError(f"{name}.tsv disagrees with local sources")


def export(directory, name, columns, data):
    if directory:
        directory.mkdir(parents=True, exist_ok=True)
        with (directory / (name + ".tsv")).open("w", newline="", encoding="utf-8") as stream:
            out = csv.writer(stream, delimiter="\t", lineterminator="\n")
            out.writerow(columns.split())
            out.writerows(data)


def scan_source(pdf, edition, direct):
    old = edition == "1.7"
    offset, expected, end = (8, 777, 753) if old else (15, 958, 999)
    positions = {}
    sections, _, tables = index.outline(pdf, edition, offset, expected, end, positions=positions)
    starts = positions["starts"]
    algorithms, candidates = [], []
    for n in range(starts[0][0], len(pdf)+1):
        supplement = not old and n in locations.EXTRA
        if n >= end and not supplement:
            continue
        page = pdf[n-1]
        removed = locations.strikeouts(page) if not old else []
        for block in page.get_text("blocks", flags=0):
            x, y = block[:2]
            if y >= 810:
                continue
            at = bisect_right(starts, (n, y+1)) - 1
            if at < 0:
                continue
            clause = locations.EXTRA[n] if supplement else sections[at][1]
            text = " ".join(block[4].split())
            match = ALGORITHM.match(text)
            if match:
                clause = match[1] or clause
                ids = direct[edition, clause]
                algorithms.append((edition, clause, n, match[2] or "-", ",".join(ids) or "-"))
            if not CONDITIONS.search(text) or locations.terms(text):
                continue
            # A strikeout may affect the meaning of the whole condition.
            # Leave blocks touching a deletion to the EC3 change inventory.
            if any(rect.intersects(mu.Rect(block[:4])) for rect, _ in removed):
                continue
            kinds = sorted({m[0].lower() for m in CONDITIONS.finditer(text)})
            candidates.append((edition, clause, n, round(x, 1), round(y, 1),
                               ",".join(kinds), len(direct[edition, clause])))
    numbers = [str(i) for i in range(1, 8 if old else 14)]
    if not old:
        numbers[2:2] = ["2.A", "2.B"]
        numbers.insert(1, "1.A")
    if [a[3] for a in algorithms] != numbers + ["-"]*6:
        raise ValueError(f"Check the extracted {edition} algorithm headings")
    return sections, tables, algorithms, candidates


def limits(requirements, directory):
    roles = defaultdict(set)
    for rule in requirements:
        roles[rule["source"]].add(rule["role"])
    files = set((ROOT / "src/FreeSlate/Pdf").rglob("*.cs"))
    files.update((ROOT / "src/FreeSlate.Skia").glob("Pdf*.cs"))
    files.update(ROOT / "src" / name for name in roles)
    signals = []
    for path in sorted(files):
        name = path.relative_to(ROOT / "src").as_posix()
        for n, line in enumerate(path.read_text(encoding="utf-8-sig").splitlines(), 1):
            if line.lstrip().startswith("//"):
                continue
            for kind, pattern in SIGNALS.items():
                if pattern.search(line):
                    signals.append((name, n, kind, ",".join(sorted(roles[name])) or "-"))
    export(directory, "signals", "file line signal fileRoles", signals)
    print("Source signals in", len(files), "files surveyed:", dict(Counter(r[2] for r in signals)))
    print("Referenced specifications:", dict(Counter(r["review"] for r in register("references"))))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--one", type=Path, default=LOCAL / "PDF32000_2008.pdf")
    parser.add_argument("--two", type=Path, default=locations.DEFAULT_EC3)
    parser.add_argument("--out", type=Path, help="Local output directory for locator TSVs")
    parser.add_argument("--check-captions", action="store_true", help="Reject unexplained indirect caption links")
    args = parser.parse_args()
    rules = register("requirements")
    spots, claims = audit(register("locations"), register("review"), rules)
    if set(spots) != set(claims):
        raise ValueError("Unassigned source locations")
    direct = defaultdict(list)
    for rule in rules:
        for edition, key in (("1.7", "pdf17"), ("2.0", "pdf20")):
            if rule[key] != "-":
                direct[edition, rule[key]].append(rule["id"])
    reconcile("locations", locations.build(args.one, args.two))
    sections, tables, algorithms, candidates = [], [], [], []
    for edition, path in (("1.7", args.one), ("2.0", args.two)):
        with mu.open(path) as pdf:
            if edition == "2.0":
                reconcile("ec3", index.embedded_issues(pdf))
                reconcile("ec3-locations", index.correction_locations(pdf))
            entries, captions, headings, blocks = scan_source(pdf, edition, direct)
            sections.extend(entries)
            tables.extend(captions)
            algorithms.extend(headings)
            candidates.extend(blocks)
            print(edition, len(entries), "sections,", len(captions), "tables,",
                  len(headings), "algorithms,", len(blocks), "conditional/default blocks")
    reconcile("sections", sections)
    reconcile("tables", tables)
    reconcile("errata20", index.errata())
    ec3 = {r["issue"] for r in register("ec3")}
    online = {r["issue"] for r in register("errata20")}
    print("EC3 and public register:", len(ec3 & online), "shared,",
          len(ec3-online), "EC3 only,", len(online-ec3), "public only")
    captions = []
    for key, spot in spots.items():
        if spot["source"] != "caption":
            continue
        record = claims[key]
        ed, clause, item = key
        ids = direct[ed, clause]
        links = set(record["rules"].split(",")).intersection(ids)
        captions.append((ed, clause, item, spot["table"], record["disposition"],
                         record["rules"], len(ids), ",".join(sorted(links)) or "-"))
    if Counter((c[0], c[3], c[1]) for c in captions) != Counter(r[:3] for r in tables):
        raise ValueError("Caption and table indexes disagree")
    export(args.out, "captions", "edition clause item table disposition captionRules directCount directCaptionRules",
           captions)
    export(args.out, "algorithms", "edition clause pdfPage number directRules", algorithms)
    export(args.out, "conditions", "edition clause pdfPage x y triggers directCount", candidates)
    print(len(spots), "locations:", dict(Counter(r["disposition"] for r in claims.values())))
    print("Captions without a same-clause link:", dict(Counter(c[4] for c in captions if c[-1] == "-")))
    if args.check_captions:
        check_captions(captions)
    indexed = {key[:2] for key in spots}
    print("Algorithms in clauses without location markers:", sum(a[:2] not in indexed for a in algorithms))
    if any(a[-1] == "-" for a in algorithms):
        raise ValueError("An algorithm heading lost its direct clause evidence")
    if any(c[-2] == 0 for c in captions) or any(row[-1] == 0 for row in candidates):
        raise ValueError("A table or conditional block lost its direct clause evidence")
    limits(rules, args.out)


if __name__ == "__main__":
    main()
