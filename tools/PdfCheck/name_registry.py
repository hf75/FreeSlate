"""Reconcile Adobe's public Annex E prefix list and check the reader offline.

Only the four-byte identifiers are retained. The source pair contains contact
information and belongs in the ignored downloads directory. Missing prefixes
can include older private listings. No outcome verifies use of an extension.
"""
import argparse
import csv
import hashlib
import io
import json
from pathlib import Path
import re
import subprocess
import tempfile
from xml.etree import ElementTree as ET
import zipfile

from test_editions import extensions
from test_pdf import CHECK, ROOT

INDEX = ROOT / "catalog/format/pdf/developer-prefixes.json"
SOURCE = ROOT / "spec/downloads/pdf/ISO-PDF-Registry"
UPSTREAM = "https://github.com/adobe/pdf-names-list"
LIMIT = 4 << 20


def column(values):
    result = set()
    for row, key in enumerate(values, 2):
        if not isinstance(key, str) or not re.fullmatch(r"[!-~]{4}", key):
            raise ValueError(f"Unexpected prefix format in record {row}")
        if key in result:
            raise ValueError(f"Duplicate prefix in record {row}")
        result.add(key)
    if not result:
        raise ValueError("Empty name list")
    return result


def workbook(payload):
    with zipfile.ZipFile(io.BytesIO(payload)) as archive:
        def xml(path):
            with archive.open(path) as source:
                data = source.read(LIMIT + 1)
            if len(data) > LIMIT or b"<!DOCTYPE" in data:
                raise ValueError("Unexpected registry XML")
            return ET.fromstring(data)

        strings = xml("xl/sharedStrings.xml")
        sheet = xml("xl/worksheets/sheet1.xml")
        values = []
        for cell in sheet.iterfind(".//{*}c"):
            if not re.fullmatch(r"A[1-9][0-9]*", cell.get("r", "")):
                continue
            value = cell.findtext("{*}v")
            if value is None:
                continue
            if cell.get("t") == "s":
                value = "".join(t.text or "" for t in strings[int(value)].iterfind(".//{*}t"))
            values.append(value)
        if not values or values[0] != "Prefix":
            raise ValueError("Missing workbook prefix column")
        return column(values[1:])


def snapshot():
    def read(ext):
        with SOURCE.with_suffix(ext).open("rb") as stream:
            data = stream.read(LIMIT + 1)
        if len(data) > LIMIT:
            raise ValueError("Unexpected registry size")
        return data

    sheet, text = read(".xlsx"), read(".csv")
    values = workbook(sheet)
    reader = csv.DictReader(io.StringIO(text.decode("utf-8-sig"), newline=""))
    if column(row["Prefix"] for row in reader) != values:
        raise ValueError("CSV and XLSX prefix lists disagree")
    return dict(source=UPSTREAM, xlsxSha256=hashlib.sha256(sheet).hexdigest(),
                csvSha256=hashlib.sha256(text).hexdigest(), prefixes=sorted(values))


def lookup(prefix, names):
    if len(prefix) != 4 or any(ord(c) > 255 for c in prefix):
        return "InvalidLengthOrEncoding"
    return "PublicListing" if prefix in names else "Unverified"


def verify(names):
    # Include two negative controls. Never case-fold the PDF name bytes.
    other = next(f"Q{i:03d}" for i in range(1000) if f"Q{i:03d}" not in names)
    expected = sorted(names) + [other, "ABCDE"]
    if lookup(other, names) != "Unverified" or lookup("ABCDE", names) != "InvalidLengthOrEncoding":
        raise ValueError("Incorrect missing prefix handling")
    for edition in ("1.7", "2.0"):
        with tempfile.TemporaryDirectory() as work:
            path = Path(work) / "prefixes.pdf"
            rows = []
            for prefix in expected:
                key = "".join(f"#{ord(c):02X}" for c in prefix)
                url = " /URL (https://example.invalid/extension)" if edition == "2.0" else ""
                rows.append(f"/{key} << /BaseVersion /{edition} /ExtensionLevel 1{url} >>")
            path.write_bytes(extensions(" ".join(rows).encode("ascii"), edition.encode("ascii")))
            inspection = subprocess.run([*CHECK, "inspect", path], capture_output=True, check=True, timeout=30)
            entries = json.loads(inspection.stdout)["DeveloperExtensions"]
            found = [e["Prefix"] for e in entries]
            if found != expected or sum(lookup(p, names) == "PublicListing" for p in found) != len(names):
                raise ValueError(f"Name identity or order changed in {edition}")
            registration = [lookup(p, names) for p in expected]
            if [e["Registration"] for e in entries] != registration:
                raise ValueError(f"Incorrect inspected registrations in {edition}")
            run = subprocess.run([*CHECK, "validate", path], capture_output=True, timeout=30)
            validation = json.loads(run.stdout)
            checks = validation["ExtensionChecks"]
            if ([e["Registration"] for e in checks] != registration or
                    [e["Prefix"] for e in checks] != [p if len(p) == 4 else "" for p in expected] or
                    any(e["Usage"] != "Unknown" or e["Ordinal"] != i for i, e in enumerate(checks, 1))):
                raise ValueError(f"Incorrect validation registrations in {edition}")
            errors = [e["Code"] for e in validation["Issues"] if e["Severity"] == "Error"]
            if run.returncode != 1 or errors != ["ExtensionPrefix"]:
                raise ValueError(f"Expected just the invalid length error in {edition}, got {errors}")
            print(f"{edition}   {len(names)} public prefixes and two controls verified")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--refresh", action="store_true", help="Update the index from local Adobe CSV and XLSX copies")
    mode.add_argument("--check-sources", action="store_true", help="Verify both local files against the saved index")
    parser.add_argument("--verify-reader", action="store_true")
    parser.add_argument("--lookup", action="append", default=[], metavar="PREFIX")
    args = parser.parse_args()
    data = snapshot() if args.refresh else json.loads(INDEX.read_bytes())
    if data["source"] != UPSTREAM or args.check_sources and data != snapshot():
        raise ValueError("Unrecognised or changed registry snapshot")
    names = column(data["prefixes"])
    if args.verify_reader:
        verify(names)
    if args.refresh:
        INDEX.write_bytes((json.dumps(data, indent=2) + "\n").encode())
    if args.lookup:
        print(json.dumps({prefix: lookup(prefix, names) for prefix in args.lookup}, ensure_ascii=True))
    else:
        print(f"{len(names)} distinct developer prefixes")


if __name__ == "__main__":
    main()
