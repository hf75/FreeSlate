"""Measure vector DeviceN alternate colours independently of any plate simulation.

Generate tiles from integer channel samples and select three inks through a
Type 4 transform. Compare the rendered centres with the selected bytes and
record MuPDF and Poppler separately. A reference reader can limit the number
of DeviceN components it accepts.
"""
import argparse
import json
from pathlib import Path
import subprocess
import tempfile

import pymupdf
from PIL import Image

import test_pdf as core
import test_document as doc
import test_validation as checks


def sample(count, modern):
    positions = [0, count // 2, count - 1]
    copies = b"".join(b"%d index " % (count - 1 + i - n) for i, n in enumerate(positions))
    program = b"{ " + copies + b"%d 3 roll " % (count + 3) + b"pop " * count + b"}"
    function = core.stream(program, b"/FunctionType 4 /Domain [" + b"0 1 " * count + b"] /Range [0 1 0 1 0 1]")
    names = b" ".join(b"/Ink%d" % n for n in range(count))
    space = b"/C [/DeviceN [" + names + b"] /DeviceRGB 5 0 R]"
    page = doc.page(b"/Resources << /ColorSpace << " + space + b" >> >>")
    program = bytearray(b"/C cs\n")
    centres = {}
    for i in range(72):
        row, col = divmod(i, 12)
        values = [(i * 37 + n * 79 + i * n * 3) % 256 for n in range(count)]
        centres[10 * col + 5, 89 - (15 * row + 7)] = tuple(values[n] for n in positions)
        program += b" ".join(b"%.8f" % (v / 255) for v in values)
        program += b" scn %d %d 10 15 re f\n" % (10 * col, 15 * row)
    return checks.base(bytes(program), extra={3: page, 5: function}, v20=modern), centres


def compare(count, modern, folder):
    pdf, centres = sample(count, modern)
    path = folder / "tiles.pdf"
    path.write_bytes(pdf)

    def errors(read):
        differences = [max(abs(a - b) for a, b in zip(read(*p), rgb)) for p, rgb in centres.items()]
        return dict(maxError=max(differences), outsideOne=sum(e > 1 for e in differences))

    def pixels(path):
        with Image.open(path) as image:
            if image.size != (120, 90):
                raise ValueError("Unexpected page dimensions")
            rgb = image.convert("RGB")
            return errors(lambda x, y: rgb.getpixel((x, y)))

    def run(*cmd):
        return subprocess.run(cmd, check=True, capture_output=True, timeout=60)

    report = json.loads(run(*core.CHECK, "validate", path).stdout)
    rendered = json.loads(run(*core.CHECK, "render", path, folder, "72").stdout)
    if not report["Completed"] or report["Issues"] or rendered["Warnings"]:
        raise ValueError("Unexpected validation result or rendering warning")
    slate = pixels(folder / "page-1.png")
    pymupdf.TOOLS.mupdf_warnings(reset=True)
    with pymupdf.open(path) as ref:
        if ref.is_repaired:
            raise ValueError("Repaired fixture")
        pixmap = ref[0].get_pixmap(dpi=72)
        mu = errors(pixmap.pixel)
        mu["warnings"] = bool(pymupdf.TOOLS.mupdf_warnings(reset=True))
    poppler = run("pdftoppm", "-r", "72", "-singlefile", "-png", path, folder / "pop")
    pop = pixels(folder / "pop.png")
    pop["warnings"] = bool(poppler.stderr.strip())
    return dict(edition="2.0" if modern else "1.7", inks=count, centres=len(centres),
                freeSlate=slate, muPDF=mu, poppler=pop)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    results = []
    for modern in (False, True):
        for count in (3, 8, 16, 32, 33, 64):
            with tempfile.TemporaryDirectory() as work:
                row = compare(count, modern, Path(work))
                print(row, flush=True)
                results.append(row)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(results, indent=2) + "\n", encoding="utf-8")
    return int(any(row["freeSlate"]["outsideOne"] for row in results))


if __name__ == "__main__":
    raise SystemExit(main())
