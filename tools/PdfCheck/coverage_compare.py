"""Compare isolated painted ranges to independent, single-object PDF pages."""
import argparse
import base64
import json
from itertools import product
from pathlib import Path
import tempfile

import pymupdf

from test_association_coverage import covered
from test_association_marks import FORM, PROPERTIES, RES, named
import test_document as doc
import test_pdf as core


def fixture(kind, angle, unit):
    page = b"/Rotate %d /UserUnit %d " % (angle, unit)
    pad = b"q 0 0 120 90 re f Q "
    selected = b"1 g 12 23 62 47 re 37 31 16 24 re f*"
    before = b"1 0 0 1 4 2 cm 21 18 58 45 re W n "
    mark = b"/AF /MF BDC " + selected + b" EMC "
    objects = {3: doc.page(page + RES)}
    index = 0
    if kind == "form":
        objects = {3: doc.page(page + b"/Resources << /XObject << /F 8 0 R >> >>"),
                   8: core.stream(mark, FORM + RES + b"/Group << /S /Transparency >>")}
        target = b"/F Do"
        pad = b"q 2 0 0 2 -10 -10 cm /F Do Q "
        index = 1
    elif kind == "alpha":
        objects = {3: doc.page(page + b"/Resources << " + PROPERTIES +
                  b" /ExtGState << /M << /SMask << /S /Alpha /G 8 0 R >> >> >> >>"),
                  8: core.stream(b"30 18 30 55 re f", FORM + b"/Group << /S /Transparency >>")}
        before += b"/M gs "
        target = mark
    elif kind == "split":
        first, second = mark.split(b"BDC")
        objects = {3: doc.page(page + RES).replace(b"4 0 R", b"[4 0 R 8 0 R]"),
                   8: core.stream(b"BDC" + second + pad)}
        return named(pad + before + first, objects), named(before + selected, {3: doc.page(page + RES)}), index
    else:
        target = mark
    return named(pad + before + target + b" " + pad, objects), named(before + selected, objects), index


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path)
    args = parser.parse_args()
    checked = pixels = ink = 0
    failures = []
    with tempfile.TemporaryDirectory() as work:
        source = Path(work) / "marked.pdf"
        for kind, rotation, unit in product(["page", "form", "alpha", "split"], range(0, 360, 90), [1, 2]):
            data, expected, index = fixture(kind, rotation, unit)
            source.write_bytes(data)
            with pymupdf.open(stream=expected, filetype="pdf") as pdf:
                for dpi in [72, 144, 216]:
                    result = covered(source, index, dpi)
                    result.check_returncode()
                    assert source.read_bytes() == data
                    plane = json.loads(result.stdout)
                    samples = base64.b64decode(plane["Alpha"])
                    reference = pdf[0].get_pixmap(dpi=dpi, alpha=True)
                    assert (plane["Width"], plane["Height"]) == (reference.width, reference.height)
                    alpha = reference.samples[3::4]
                    assert len(samples) == len(alpha)
                    checked += 1
                    pixels += len(alpha)
                    ink += alpha.count(255)
                    if samples != alpha:
                        failures.append([kind, rotation, unit, dpi, sum(a != b for a,b in zip(samples, alpha))])
    summary = dict(pymupdf=pymupdf.VersionBind, checked=checked, pixels=pixels, opaque=ink, failures=failures)
    if args.out:
        args.out.write_text(json.dumps(summary, indent=2) + "\n", encoding="utf-8")
    print(summary)
    return int(bool(failures))


if __name__ == "__main__":
    raise SystemExit(main())
