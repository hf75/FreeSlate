"""Compare synthetic XMP packets with independent RDFLib graphs and MuPDF.
No arbitrary input, file URLs or remote parsers. Only the RDF/XML serialization
of the generated rdf:RDF element is passed to the reference implementation.
"""
import argparse
import hashlib
from itertools import product
import json
from pathlib import Path
import subprocess
import tempfile
from xml.etree import ElementTree as ET

import pymupdf
from rdflib import BNode, Graph, Literal, RDF, URIRef, __version__
from rdflib.compare import isomorphic

import test_pdf as core
from test_pdf_metadata import packet, metadata
from test_xmp_resources import title, history, MM


BASE = "https://example.invalid/xmp/sample.pdf"


def project(data):
    graph = Graph()

    def add(owner, key, item):
        parent = owner
        if item["Qualifiers"]:
            subject = BNode()
            graph.add((owner, key, subject))
            fields(subject, item["Qualifiers"])
            parent, key = subject, RDF.value
        kind = item["Kind"]
        if kind == "Text":
            value = Literal(item["Value"], lang=item["Language"])
        elif kind == "URI":
            value = URIRef(item["Value"])
        else:
            value = BNode()
            if kind == "Struct":
                fields(value, item["Children"])
            else:
                graph.add((value, RDF.type, URIRef(str(RDF) + kind)))
                for i, member in enumerate(item["Children"], start=1):
                    add(value, URIRef(str(RDF) + "_" + str(i)), member)
        graph.add((parent, key, value))

    def fields(owner, nodes):
        for item in nodes:
            add(owner, URIRef(item["Namespace"] + item["Name"]), item)

    fields(URIRef(data["Subject"] or BASE), data["Properties"])
    return graph


def example(edition, named, nested, compact, prefix):
    own = (b'<custom:raw custom:name="a" custom:index="12"/>' if compact else
           b'<custom:raw><rdf:Description><custom:name>a</custom:name>'
           b'<custom:index>12</custom:index></rdf:Description></custom:raw>')
    body = b'<rdf:value><rdf:Bag><rdf:li>one</rdf:li><rdf:li rdf:resource="urn:item:2"/></rdf:Bag></rdf:value>'
    fields = body + b'<custom:data rdf:parseType="Resource">' + own + b'</custom:data>'
    qualified = ((b'<custom:q rdf:parseType="Resource">' + fields + b'</custom:q>') if nested else
                 (b'<custom:q><rdf:Description>' + fields + b'</rdf:Description></custom:q>'))
    src = packet(title("Spring &amp; 夏".encode()) + history() + qualified + own,
                 MM + b' custom:mode="local" xmp:CreateDate="2001-02-03"')
    if named:
        src = src.replace(b'rdf:about=""', b'rdf:about="urn:uuid:subject"')
    if prefix:
        src = src.replace(b"xmlns:custom=", b"xmlns:alt=").replace(b"custom:", b"alt:")
    return metadata(src, b"/Title (Start) /ModDate (D:2011)", modern=edition)


def exercise(root):
    edit = root / "edit.json"
    edit.write_text(json.dumps({"Authors": ["Ada", "Marie"], "Titles": {"de": "Frühling"},
                                "CreationTime": "2023-02-01T04:05:06+01:00", "Producer": "Suite"}), encoding="utf-8")
    rows = []
    for i, case in enumerate(product([False, True], repeat=5)):
        original, revised = root / f"source{i}.pdf", root / f"copy{i}.pdf"
        original.write_bytes(example(*case))
        subprocess.run([*core.CHECK, "edit-metadata", original, revised, edit], check=True, timeout=30)
        for file in (original, revised):
            with pymupdf.open(file) as pdf:
                n = pdf.xref_xml_metadata()
                payload = pdf.xref_stream(n)
                assert not pdf.is_repaired
            element = ET.fromstring(payload).find("{" + str(RDF) + "}RDF")
            reference = Graph().parse(data=ET.tostring(element, encoding="utf-8"), publicID=BASE, format="xml")
            result = json.loads(subprocess.check_output([*core.CHECK, "metadata", file, "0"], timeout=30))
            actual = project(result["Graph"])
            rows.append(dict(edition="2.0" if case[0] else "1.7", sample=i, saved=file == revised,
                             triples=len(reference), match=isomorphic(reference, actual),
                             digest=result["Digest"] == hashlib.sha256(payload).hexdigest().upper()))
    return rows


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as work:
        rows = exercise(Path(work))
    args.out.write_text(json.dumps(rows, indent=2), encoding="utf-8")
    ok = [r for r in rows if r["match"] and r["digest"]]
    print(f"RDFLib {__version__}, PyMuPDF {pymupdf.VersionBind}, {len(ok)}/{len(rows)} matching graphs, "
          f"{sum(row['triples'] for row in rows)} triples")
    raise SystemExit(0 if len(rows) == len(ok) else 1)
