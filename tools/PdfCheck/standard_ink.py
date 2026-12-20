"""Reproduce the numeric advance and ink-box resource from the 14 core AFM files.

No outlines or font programs are included. See Adobe-AFM-NOTICE.txt.
"""
import argparse
from pathlib import Path
import re
import struct

import matplotlib

TARGET = Path(__file__).resolve().parents[2] / "src/FreeSlate/Resources/PdfCoreGlyphBoxes.bin"
RECORD = re.compile(r"^C -?\d+ ; WX (\d+) ; N (\S+) ; B (-?\d+) (-?\d+) (-?\d+) (-?\d+) ;", re.M)


def name_bytes(name):
    value = name.encode("ascii")
    if not 0 < len(value) < 128:
        raise ValueError("Invalid AFM name length")
    return bytes([len(value)]) + value


def generate():
    data = bytearray(b"FSB1")
    total = 0
    sources = sorted((Path(matplotlib.get_data_path()) / "fonts/pdfcorefonts").glob("*.afm"),
                     key=lambda path: path.name)
    if len(sources) != 14:
        raise ValueError("Missing core AFM files")
    for path in sources:
        text = path.read_text(encoding="latin-1")
        name = re.search(r"^FontName (\S+)", text, re.M)[1]
        rows = RECORD.findall(text)
        if (name != path.stem or int(re.search(r"^StartCharMetrics (\d+)", text, re.M)[1]) != len(rows)
                or len({r[1] for r in rows}) != len(rows)):
            raise ValueError(f"Check the AFM input for {name}")
        data.extend(name_bytes(name))
        data.extend(struct.pack("<H", len(rows)))
        for advance, glyph, *bounds in sorted(rows, key=lambda row: row[1]):
            data.extend(name_bytes(glyph))
            data.extend(struct.pack("<5h", int(advance), *map(int, bounds)))
        total += len(rows)
    print(f"{len(sources)} faces, {total} ink boxes")
    return bytes(data)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--write", action="store_true", help="Replace the generated resource")
    args = parser.parse_args()
    measured = generate()
    if args.write:
        TARGET.write_bytes(measured)
    if TARGET.read_bytes() != measured:
        raise SystemExit("Measurements differ from the shipped resource")
