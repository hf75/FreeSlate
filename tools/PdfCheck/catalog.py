"""Build the structural index from the Arlington data snapshot. Test and specification data only."""
import argparse
import csv
import hashlib
import json
from pathlib import Path
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[2]
CAT = ROOT / "catalog/format/pdf"
LOCAL = ROOT / "spec/downloads/pdf"
sources = json.loads((CAT / "sources.json").read_text(encoding="utf-8"))
ERRATA = ["00", "02", "03", "04", *(f"{i:02}" for i in range(7, 15)),
          *("Annex" + letter for letter in "ADEFHLOQ"), "Bibliography"]


def fetch(target, url, expected=None):
    raw = target.read_bytes() if target.exists() else urllib.request.urlopen(url, timeout=90).read()
    if expected and hashlib.sha256(raw).hexdigest().upper() != expected:
        raise ValueError(f"{target.name} changed upstream; review before updating sources.json")
    if target.suffix == ".pdf" and b"%PDF-" not in raw[:1024]:
        raise ValueError(f"Expected a PDF for {target.name}")
    if not target.exists():
        target.parent.mkdir(exist_ok=True, parents=True)
        target.write_bytes(raw)
    return raw


def extract(data):
    tree = ET.fromstring(data)
    if tree.get("iso_ref") != sources["standard"] or tree.get("pdf_version") != "2.0":
        raise ValueError("Arlington version mismatch")
    with (CAT / "objects.tsv").open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, delimiter="\t", lineterminator="\n")
        writer.writerow(["object", "key", "types", "introduced", "deprecated", "required", "inheritable", "indirectByType"])
        for obj in tree.findall("OBJECT"):
            for entry in obj.findall("ENTRY"):
                indirect = entry.findall("INDIRECT_REFERENCE/VALUE")
                writer.writerow([obj.get("id"), entry.findtext("NAME"),
                                "|".join(dict.fromkeys(v.get("type") for v in indirect)),
                                *(entry.findtext(k, "") for k in ("INTRODUCED", "DEPRECATED", "REQUIRED", "INHERITABLE")),
                                "|".join((v.text or "") for v in indirect)])
    print(len(tree.findall("OBJECT")), "objects,", len(tree.findall(".//ENTRY")), "key/array definitions")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--examples", action="store_true")
    parser.add_argument("--spec", action="store_true", help="Download Adobe's PDF 1.7 reference and the errata")
    args = parser.parse_args()
    extract(fetch(LOCAL / "arlington.xml", sources["arlington"], sources["arlingtonSha256"]))
    if args.examples:
        for name, sha in sources["exampleSha256"].items():
            fetch(LOCAL / "examples" / name, sources["exampleBase"] + urllib.parse.quote(name), sha)
    if args.spec:
        fetch(LOCAL / "PDF32000_2008.pdf", sources["pdf17"], sources["pdf17Sha256"])
        for number in ERRATA:
            file = f"clause{number}.html"
            fetch(LOCAL / "errata" / file, sources["errata"] + file)
