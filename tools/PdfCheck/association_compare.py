"""Independent operator and byte-location checks with pypdf and PyMuPDF."""
import argparse
import base64
import io
import json
from itertools import product
from pathlib import Path
import subprocess
import tempfile
import zlib

import pymupdf
import pypdf
from pypdf.generic import ContentStream

from test_association_marks import FORM, RES, named
import test_document as doc
import test_pdf as core
from test_revisions import update


def run(cmd, path, *args):
    return json.loads(subprocess.check_output([*core.CHECK, cmd, path, *args], timeout=30))


def fixture(count, nested, packed, separate, newline):
    def stream(program, params=b""):
        if packed:
            program = zlib.compress(program)
            params += b" /Filter /FlateDecode"
        return core.stream(program, params)

    def wrap(program):
        body = b"/AF /MF" + newline + b"BDC" + newline + program + newline + b"EMC"
        return b"/Other BMC " + body + b" EMC" if nested else body

    instructions = newline.join([wrap(b"0 g 2 3 4 5 re f")] * 2)
    outer = wrap(newline.join([b"q /Draw Do Q"] * count))
    page = doc.page(b"/Resources << /XObject << /Draw 8 0 R >> /Properties << /MF 7 0 R >> >>")
    extra = {3: page, 8: stream(instructions, FORM + RES)}
    if separate:
        i = outer.rindex(b"EMC")
        extra[3] = page.replace(b"4 0 R", b"[4 0 R 9 0 R]")
        extra[9] = stream(outer[i:])
        outer = outer[:i]
    extra[4] = stream(outer)
    return named(b"", extra)


def expected(reader):
    output = []
    page = reader.pages[0]
    def walk(program, resources, called_at):
        stack = []
        ops = ContentStream(program, reader).operations
        for position, (operands, op) in enumerate(ops):
            if op in (b"BMC", b"BDC"):
                if op == b"BDC" and operands[0] == "/AF":
                    specs = resources["/Properties"][operands[1]]["/MCAF"]
                    ident = specs[0].get_object()["/F"].original_bytes
                    entry = dict(depth=len(stack), begin=position, end=None, index=ident, call=called_at)
                    output.append(entry)
                    stack.append(entry)
                else:
                    stack.append(None)
            elif op == b"EMC":
                item = stack.pop()
                if item is not None:
                    item["end"] = position
            elif op == b"Do":
                stream = resources["/XObject"][operands[0]]
                walk(stream, stream["/Resources"], position)
    walk(page["/Contents"], page["/Resources"], None)
    return output


def compare(path):
    reader = pypdf.PdfReader(path)
    observed = run("file-marks", path)
    actual = []
    byte_checks = 0
    with pymupdf.open(path) as mu:
        reference = expected(reader)
        for link in observed["AssociatedFiles"][0]["Sources"]:
            span = link["Range"]
            at = span["Program"]["CalledAt"]
            for key, token in (("Operands", b"/AF"), ("Operator", b"BDC"), ("End", b"EMC")):
                p = span[key]
                content = mu.xref_stream(p["StreamObject"])
                if content[p["Offset"]:p["Offset"] + len(token)] == token:
                    byte_checks += 1
            actual.append(dict(depth=span["Depth"], begin=span["Operator"]["OperatorIndex"],
                               end=span["End"]["OperatorIndex"], index=observed["AssociatedFiles"][0]["Name"].encode("latin-1"),
                               call=at and at["OperatorIndex"]))
    return dict(count=len(reference), positions=byte_checks,
                match=actual == reference and byte_checks == 3 * len(reference))


def historical(path):
    start = named(b"", {1: doc.catalog(b"/OpenAction << /S /GoToR /D [0 /Fit] /F 8 0 R >>"),
                        8: b"<< /Type /Filespec /F (earliest.pdf) >>"})
    originals = [start]
    for i in range(8):
        value = f"<< /F (revision-{i}.pdf) >>".encode()
        originals.append(update(originals[-1], 8, value, size=9))
    originals.append(update(originals[-1], 1, core.CATALOG, size=9))
    path.write_bytes(originals[-1])
    history = run("file-refs", path, "--history")
    data = []
    for save, source in zip(history, originals, strict=True):
        reader = pypdf.PdfReader(io.BytesIO(source))
        catalog = reader.root_object
        target = catalog.get("/OpenAction")
        name = target["/F"]["/F"].original_bytes if target else None
        values = [base64.b64decode(v["Specification"]["FileNameBytes"])
                  for v in save["References"] if v["Role"] == "GoToR"]
        data.append(dict(revision=save["Revision"], match=(values == ([] if name is None else [name]))))
    return data


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out", type=Path, required=True)
    opt = cli.parse_args()
    records = []
    with tempfile.TemporaryDirectory() as work:
        path = Path(work) / "document.pdf"
        for variant in product([1, 2, 4], [False, True], [False, True], [False, True], [b" ", b"\r\n"]):
            path.write_bytes(fixture(*variant))
            records.append(compare(path))
        prior = historical(path)
    opt.out.write_text(json.dumps(dict(programs=records, snapshots=prior), indent=2), encoding="utf-8")
    print(f"pypdf {pypdf.__version__}, MuPDF {pymupdf.VersionBind}, {len(records)} documents, "
          f"{sum(x['count'] for x in records)} ranges, {sum(x['positions'] for x in records)} positions, "
          f"{len(prior)} historical saves, {sum(not x['match'] for x in records + prior)} mismatches")
    raise SystemExit(0 if all(x["match"] for x in records + prior) else 1)
