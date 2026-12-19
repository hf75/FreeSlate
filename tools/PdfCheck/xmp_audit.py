"""Recheck metadata findings on the local reference PDFs using MuPDF and ElementTree.
Output includes only reference identifiers, object numbers and decisions, never field data.
"""
import argparse
from datetime import datetime
import json
from pathlib import Path
import re
from xml.etree import ElementTree as ET

import pymupdf

DC = "{http://purl.org/dc/elements/1.1/}"
XMP = "{http://ns.adobe.com/xap/1.0/}"
MM = "{http://ns.adobe.com/xap/1.0/mm/}"
RDF = "{http://www.w3.org/1999/02/22-rdf-syntax-ns#}"


def has_finding(pdf, element, finding):
    def get(name):
        for d in element.iter(RDF + "Description"):
            if name in d.attrib:
                return d.attrib[name]
            if d.find(name) is not None:
                return d.findtext(name)
        return None

    def instant(key):
        raw = get(XMP + key)
        if not raw:
            return None
        parsed = datetime.fromisoformat(raw)
        return parsed if parsed.tzinfo else None

    key = finding["Code"]
    if key == "MetadataContainer":
        return next(element.iter(DC + "creator")).find(RDF + "Bag") is not None
    if key == "MetadataReference":
        return any(MM + "DerivedFrom" in d.attrib for d in element.iter(RDF + "Description"))
    if key == "MetadataMismatch":
        if "Author" in finding["Message"]:
            sequence = next(element.iter(DC + "creator"))
            return pdf.metadata["author"] != ", ".join(item.text or "" for item in sequence.iter(RDF + "li"))
        if "ModDate" not in finding["Message"]:
            return False
        raw = pdf.metadata["modDate"].replace("'", "")
        if re.fullmatch("D:[0-9]{14}", raw):
            raw += "Z"
        date = datetime.strptime(raw, "D:%Y%m%d%H%M%S%z")
        other = instant("ModifyDate")
        return other is not None and date != other
    if key == "MetadataOrder":
        return instant("ModifyDate") > instant("MetadataDate")
    return False


def audit(log):
    root = Path("spec").resolve()
    for line in log.read_text(encoding="utf-8-sig").splitlines():
        result = json.loads(line)
        path = (root / result["relative"]).resolve()
        if not path.is_relative_to(root):
            raise ValueError("Reference outside spec folder")
        findings = [i for i in result["report"]["Issues"] if i["Code"].startswith(("Metadata", "Piece"))]
        if findings:
            with pymupdf.open(path) as pdf:
                for finding in findings:
                    obj = (pdf.xref_xml_metadata() if finding["Code"] == "MetadataMismatch" else finding["ObjectNumber"])
                    if finding["Code"] == "PieceOwnerDate":
                        present = pdf.xref_get_key(obj, "PieceInfo")[0] in ("dict", "xref")
                        missing = pdf.xref_get_key(obj, "LastModified")[0] == "null"
                        yield dict(source=path.name, owner=obj, code=finding["Code"],
                                   confirmed=present and missing and pdf.page_xref(finding["Page"] - 1) == obj)
                        continue
                    try:
                        element = ET.fromstring(pdf.xref_stream(obj))
                        confirmed = has_finding(pdf, element, finding)
                    except ET.ParseError:
                        confirmed = finding["Code"] == "MetadataXml"
                    yield dict(source=path.name, stream=obj, code=finding["Code"], confirmed=confirmed)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("log", type=Path)
    cli.add_argument("--out", type=Path, required=True)
    opt = cli.parse_args()
    evidence = list(audit(opt.log))
    opt.out.write_text(json.dumps(evidence, indent=2), encoding="utf-8")
    print(f"{sum(i['confirmed'] for i in evidence)}/{len(evidence)} findings confirmed by PyMuPDF {pymupdf.VersionBind}")
    raise SystemExit(0 if evidence and all(i["confirmed"] for i in evidence) else 1)
