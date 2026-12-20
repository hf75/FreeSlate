"""Check the Type selector inventory against the local editions and the reader.

Report only counts and page references. The public prefix evidence is checked
separately from ISO-defined selectors and private registration decisions.
"""
import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path
import re
import subprocess
import tempfile
import zlib

import pymupdf as mu

from catalog import LOCAL, ROOT, sources
from iso_locations import DEFAULT_EC3, strikeouts
import name_registry
from test_editions import example
from test_pdf import CHECK

MODEL = ROOT / "src/FreeSlate/Resources/PdfVersionMap.bin"
# Some Type names are specified in prose or in a nested user dictionary.
# These are source page numbers, separate from printed page numbers.
ADDITIONAL = {
    "1.7": {116: ("Extensions",), 241: ("Ind", "Ttl", "Org"), 464: ("Template",)},
    "2.0": {304: ("Ind", "Ttl", "Org")},
}


def type_names(edition):
    model = json.loads(zlib.decompress(MODEL.read_bytes()))
    names = {"Pagination", "Layout", "Background"}  # Tables 330 / 363
    for role in model.values():
        entry = role.get("Type")
        if entry and entry[0] and entry[0] <= edition:
            names.update(entry[5])
    return names


def check_source(path, edition):
    modern = edition == "2.0"
    if not modern and hashlib.sha256(path.read_bytes()).hexdigest().upper() != sources["pdf17Sha256"]:
        raise ValueError("Unexpected PDF 1.7 edition")
    names = type_names(edition)
    seen, changes = set(), set()
    rows = 0
    with mu.open(path) as pdf:
        if modern and (len(pdf) != 1023 or "Errata Collection 3" not in pdf[0].get_text()):
            raise ValueError("Expected PDF 2.0 with EC3")
        for page in pdf:
            removed = strikeouts(page) if modern else []
            for block in page.get_text("blocks", flags=0):
                text = " ".join(block[4].split())
                if not re.match(r"^Type\s+name\b", text, re.I):
                    continue
                ids = {i for rect, issues in removed if rect.intersects(mu.Rect(block[:4])) for i in issues}
                if ids:
                    changes.add((page.number+1, tuple(sorted(ids))))
                hits = names.intersection(re.findall(r"\b\w+\b", text))
                if not hits:
                    raise ValueError(f"Unmatched Type row on PDF page {page.number+1} in {edition}")
                seen.update(hits)
                rows += 1
        # EC3 #109 corrects wording on direct objects without changing the
        # Extensions identifier. A different overlap needs a fresh review.
        if changes != ({(157, (109,))} if modern else set()):
            raise ValueError(f"Review EC3 edits touching Type rows in {edition}")
        if rows != (126 if modern else 98):
            raise ValueError(f"Unexpected number of Type rows in {edition}")
        for page, extra in ADDITIONAL[edition].items():
            text = pdf[page-1].get_text()
            if not all(re.search(rf"\b{word}\b", text) for word in extra):
                raise ValueError(f"Revisit Type names on PDF page {page} in {edition}")
            seen.update(extra)
        if names != seen:
            raise ValueError(f"Unreconciled Type selectors in {edition}")
    print(f"{edition}: {rows} Type rows, {len(names)} distinct selector candidates including prose")
    return names


def check_reader(edition, names):
    # Synthetic payloads use ISO identifiers only. Caller denials cannot
    # revoke a standard name. Raw source text never enters the fixtures.
    entries = b" ".join(b"<< /Type /"+name.encode("ascii")+b" >>" for name in sorted(names))
    data = example(edition.encode(), b"/XXContainer ["+entries+b"]")
    with tempfile.TemporaryDirectory() as folder:
        source = Path(folder) / "selectors.pdf"
        decisions = Path(folder) / "decisions.json"
        source.write_bytes(data)
        decisions.write_text(json.dumps({"DeniedDictionaryTypes": sorted(names),
                                         "RequireExactNames": True, "InspectAllTypes": True}),
                             encoding="ascii")
        run = subprocess.run([*CHECK, "validate", source, "--registered-names", decisions],
                             timeout=60, capture_output=True)
        if run.returncode or source.read_bytes() != data:
            raise ValueError(f"Reader rejected a standard selector in {edition}")
        report = json.loads(run.stdout)
        if report["NameRegistrationChecks"] != [
            {"Context":"PrivateType", "Basis":"Standard", "Occurrences":len(names)}
        ] or not report["Completed"]:
            raise ValueError(f"Unexpected selector classification in {edition}")
    print(f"{edition}: {len(names)} standard selectors verified against caller denials")


def compare_examples():
    # Keep pre-existing file findings, including a deliberately separate
    # determination of whether the exact registration pass adds any.
    outcomes = Counter()
    with tempfile.TemporaryDirectory() as folder:
        decisions = Path(folder) / "decisions.json"
        for i, (name, expected) in enumerate(sources["exampleSha256"].items(), 1):
            source = LOCAL / "examples" / name
            data = source.read_bytes()
            digest = hashlib.sha256(data).hexdigest()
            if digest.lower() != expected.lower():
                raise ValueError(f"Unexpected example {i}")
            decisions.write_text(json.dumps({"SourceSha256": digest, "InspectAllTypes": True,
                                             "RequireExactNames": True}), encoding="ascii")
            def validate(*args):
                run = subprocess.run([*CHECK, "validate", source, *args], timeout=60, capture_output=True)
                if run.returncode not in (0, 1, 3) or source.read_bytes() != data:
                    raise ValueError(f"Unable to validate example {i} unchanged")
                report = json.loads(run.stdout)
                findings = Counter((r["Clause"], r["Code"], r["Severity"], r["Page"], r["ObjectNumber"])
                                   for r in report["Issues"])
                return report["Outcome"], report["Completed"], report["OmittedIssues"], findings

            baseline = validate()
            if baseline != validate("--registered-names", decisions):
                raise ValueError(f"Review registration findings in example {i}")
            outcomes[baseline[0]] += 1
    print("Pinned examples with unchanged outcomes and findings:", dict(outcomes))


def compare_legacy(manifest):
    """Recount a fixed set of public spellings independently in the local sample.

    The aggregate cross-check has no effect on the validation policy. Matching
    counts do not grant any tag a registration. No document text is exported.
    """
    from pypdf.generic import ContentStream, DecodedStreamObject, NameObject

    root = LOCAL.parents[1].resolve()
    candidates = ("PlacedGraphic", "PlacedPDF", "TouchUp_TextEdit")
    logical = ("Title", "Subtitle")
    labels = candidates + logical
    total, documents = Counter(), 0
    with manifest.open(encoding="utf-8-sig") as src:
        for i, line in enumerate(src, 1):
            entry = json.loads(line)
            report = entry["report"]
            if report["EffectiveVersion"] != "1.7":
                continue
            counts = {row["Basis"]: row["Occurrences"] for row in report["NameRegistrationChecks"]
                      if row["Context"] == "LegacyMarkedTag"}
            expected = (counts.get("Unverified", 0), counts.get("DocumentRole", 0))
            if not any(expected):
                continue
            path = (root / entry["relative"]).resolve()
            if not path.is_relative_to(root) or hashlib.sha256(path.read_bytes()).hexdigest() != entry["hash"].lower():
                raise ValueError(f"Unverified sample entry {i}")
            seen = Counter()
            with mu.open(path) as pdf:
                streams = set()
                for page in pdf:
                    streams.update(page.get_contents())
                    streams.update(row[0] for row in page.get_xobjects())
                for number in streams:
                    data = pdf.xref_stream(number)
                    if not data or not any(b"/"+tag.encode("ascii") in data for tag in labels):
                        continue
                    stream = DecodedStreamObject()
                    stream.set_data(data)
                    for args, op in ContentStream(stream, None).operations:
                        if op in (b"BMC", b"BDC", b"MP", b"DP") and args and isinstance(args[0], NameObject):
                            tag = str(args[0])[1:]
                            if tag in labels:
                                seen[tag] += 1
            if (sum(seen[t] for t in candidates), sum(seen[t] for t in logical)) != expected:
                raise ValueError(f"Review other legacy tags or stream reuse at sample entry {i}")
            total.update(seen)
            documents += 1
    if not documents:
        raise ValueError("No matching legacy observations in this sample")
    print(documents, "legacy documents with matching counts:", dict(sorted(total.items())))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--verify-reader", action="store_true")
    parser.add_argument("--verify-examples", action="store_true")
    parser.add_argument("--legacy-sample", type=Path, help="Local validation manifest of the spec collection")
    args = parser.parse_args()
    pinned = json.loads(name_registry.INDEX.read_bytes())
    if pinned != name_registry.snapshot() or pinned["source"] != name_registry.UPSTREAM:
        raise ValueError("Review local registry sources before using these results")
    print(len(pinned["prefixes"]), "public prefixes reconciled from CSV and XLSX")
    for edition, path in (("1.7", LOCAL / "PDF32000_2008.pdf"), ("2.0", DEFAULT_EC3)):
        names = check_source(path, edition)
        if args.verify_reader:
            check_reader(edition, names)
    if args.verify_examples:
        compare_examples()
    if args.legacy_sample:
        compare_legacy(args.legacy_sample)


if __name__ == "__main__":
    main()
