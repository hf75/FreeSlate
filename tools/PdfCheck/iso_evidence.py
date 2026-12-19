"""Trace selected obligations to concrete tests. A pass never closes a clause."""
from collections import Counter, defaultdict
import csv
import hashlib
from pathlib import Path
import re

ROOT = Path(__file__).resolve().parents[2]
CAT = ROOT / "catalog/format/pdf"
INPUTS = ("requirements", "sections", "tables", "markers17", "markers20", "ec3", "ec3-locations", "errata20",
          "references", "locations", "review", "crosschecks")
EDITIONS = {"1.7": "pdf17", "2.0": "pdf20"}
ROLES = {"review", "reader", "writer", "file", "renderer", "viewer"}


def hashes():
    return {path.name: hashlib.sha256(path.read_bytes()).hexdigest()
            for name in INPUTS for path in [CAT / (name + ".tsv")]}


def rows(name):
    with (CAT / (name + ".tsv")).open(encoding="utf-8", newline="") as stream:
        return list(csv.DictReader(stream, delimiter="\t"))


def trace(rules, sections, features, ids, passed):
    lookup = defaultdict(list)
    for name in ids:
        lookup[name.rsplit(".", 1)[-1]].append(name)
    errors, mapped, items = [], set(), {}
    locators = {(r["edition"], r["clause"]): r for r in sections}
    if not sections or len(locators) != len(sections):
        errors.append("Missing or repeated ISO section locator")
    if not rules:
        errors.append("Empty ISO requirement register")
    for line, row in enumerate(rules, 2):
        def error(description):
            errors.append(f"requirements.tsv line {line}: {description}")

        if None in row or not all(row.get(k) for k in ("id", "role", "feature", "source", "test",
                                                        "obligation", *EDITIONS.values())):
            error("malformed row")
            continue
        key = row["id"]
        if key in items or not re.fullmatch(r"[a-z][a-z0-9-]*", key) or row["role"] not in ROLES:
            error("invalid ID, duplicate ID or unknown role")
            continue
        locations = {}
        for edition, column in EDITIONS.items():
            n = row[column]
            if n == "-":
                continue
            if (edition, n) not in locators:
                error(f"unknown clause {edition} / {n}")
                continue
            loc = locators[edition, n]
            locations[edition] = dict(clause=n, printedPage=int(loc["printedPage"]), kind=loc["kind"])
            mapped.add((edition, n))
        if not locations:
            error("no clause")
        item = items[key] = dict(role=row["role"], locations=locations, evidence="open")
        feature, path, method = row["feature"], row["source"], row["test"]
        if (feature, path, method) == ("-", "-", "-"):
            continue
        if feature not in features:
            error(f"unknown feature {feature}")
        if not re.fullmatch(r"FreeSlate(?:(?:\.Skia|/Pdf)/\w+|/Rendering/Vector\w+)\.cs", path) or not (ROOT / "src" / path).is_file():
            error(f"unknown implementation {path}")
        if len(lookup[method]) != 1:
            error(f"unknown or ambiguous test {method}")
            continue
        test, = lookup[method]
        item.update(feature=feature, source=path, test=test,
                    evidence="examplePassed" if test in passed else "exampleDidNotPass")
    missing = {v: [n for ver, n in locators if ver == v and (ver, n) not in mapped] for v in EDITIONS}
    return dict(obligations=items, evidenceCounts=Counter(r["evidence"] for r in items.values()),
                sectionsWithoutDirectMapping=missing), errors


def chapters(edition, sections, tables, obligations):
    """Keep clause links exact. A reference to a heading never covers its children."""
    groups, at, table_ids = {}, defaultdict(list), defaultdict(list)
    for key, rule in obligations.items():
        if edition in rule["locations"]:
            at[rule["locations"][edition]["clause"]].append(key)
    for table in tables:
        if table["edition"] == edition:
            table_ids[table["clause"]].append(table["table"])
    for section in sections:
        if section["edition"] != edition:
            continue
        clause = section["clause"]
        chapter = clause.split(".", 1)[0]
        if chapter not in groups:
            groups[chapter] = dict(kind=section["kind"], sections={}, tables=0,
                                   withoutMapping=0, withoutPassingExample=0, evidenceCounts=Counter())
        group = groups[chapter]
        links = at[clause]
        counts = Counter(obligations[key]["evidence"] for key in links)
        group["sections"][clause] = dict(printedPage=int(section["printedPage"]), tables=table_ids[clause],
                                          obligations=links)
        group["tables"] += len(table_ids[clause])
        group["withoutMapping"] += not links
        group["withoutPassingExample"] += not counts["examplePassed"]
        group["evidenceCounts"].update(counts)
    return groups


def corrections(changes, sections, tables, entries):
    known = {(r["kind"], r["issue"], r["pdfPage"]) for r in entries}
    valid = {"section": {s["clause"] for s in sections if s["edition"]=="2.0"},
             "table": {t["table"] for t in tables if t["edition"]=="2.0"}}
    errors, effective, base = [], set(), set()
    for line, item in enumerate(changes,2):
        def error(s):
            errors.append(f"ec3-locations.tsv line {line}: {s}")
        if None in item or not all(item.get(k) for k in ("kind","issue","pdfPage","base","effective","supplement")):
            error("malformed correction")
            continue
        kind, old, new = item["kind"], item["base"], item["effective"]
        if new not in valid.get(kind,set()) or (kind,new) in effective:
            error("missing or duplicate corrected location")
        if old!="-" and (kind,old) in base:
            error("duplicate printed location")
        effective.add((kind,new))
        base.add((kind,old))
        if ("markup",item["issue"],item["pdfPage"]) not in known:
            error("missing source markup")
        if item["supplement"]!="-" and ("supplement",item["issue"],item["supplement"]) not in known:
            error("missing supplement")
    if not changes:
        errors.append("No EC3 changes to numbered locations")
    return errors


def measure(features, ids, passed):
    sections = rows("sections")
    from iso_references import bindings
    result, errors = trace(rows("requirements"), sections, features, ids, passed)
    _, aliases, extra = bindings(rows("references"), result["obligations"])
    errors.extend(extra)
    result["notations20"] = aliases
    locators = {(r["edition"], r["clause"]) for r in sections}
    for edition, column in EDITIONS.items():
        tables = [r for r in rows("tables") if r["edition"] == edition]
        references = [r for r in rows("references") if r["edition"] == edition]
        markers = rows("markers" + column[-2:])
        if not tables or len(tables) != len({r["table"] for r in tables}):
            errors.append(f"Missing or duplicate PDF {edition} tables")
        if not references or len(references) != len({r["reference"] for r in references}):
            errors.append(f"Missing or duplicate PDF {edition} references")
        if any((edition, r["clause"]) not in locators for r in tables + markers):
            errors.append(f"Broken PDF {edition} table or marker location")
        result[edition] = dict(sectionCount=sum(v == edition for v, _ in locators), tableCount=len(tables),
                               chapters=chapters(edition, sections, tables, result["obligations"]),
                               referenceReview=Counter(r["review"] for r in references))
    result["correctedLocations"] = rows("ec3-locations")
    errors.extend(corrections(result["correctedLocations"], sections, rows("tables"), rows("ec3")))
    ec3 = {int(r["issue"]) for r in rows("ec3")}
    online = {int(r["issue"]) for r in rows("errata20")}
    result["errataIds"] = dict(shared=len(ec3 & online), onlyInMarkupIndex=sorted(ec3-online),
                               onlyInWebIndex=sorted(online-ec3))
    return result, errors
