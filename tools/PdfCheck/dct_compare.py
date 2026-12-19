"""Exercise libjpeg encoded scans with PDF colour transforms and masked paths."""
import argparse
import base64
from io import BytesIO
import json
from pathlib import Path
import re
import subprocess
from tempfile import TemporaryDirectory

from PIL import Image, ImageChops
from test_dct_lossless import image
from test_pdf import CHECK


def fixtures():
    for mode, subsampling in (("L", 0), ("RGB", 0), ("RGB", 1), ("RGB", 2)):
        for w, h in ((49, 37), (64, 47)):
            pixels = bytes((x*13 + y*7 + (x*y+5)*c*9 + 17*c) & 255
                           for y in range(h) for x in range(w) for c in range(len(mode)))
            source = Image.frombytes(mode, (w, h), pixels)
            for progressive in (False, True):
                for quality, restart in ((35, 0), (74, 3), (96, 7)):
                    encoded = BytesIO()
                    source.save(encoded, "JPEG", quality=quality, progressive=progressive,
                                subsampling=subsampling, restart_marker_blocks=restart)
                    payload = encoded.getvalue()
                    if restart and b"\xff\xd0" not in payload:
                        raise ValueError("Install a Pillow build that supports restart_marker_blocks")
                    space = b"/DeviceGray" if mode == "L" else b"/DeviceRGB"
                    tile = image(payload, source.size, space, b"/Decode [" + b"0 1 "*len(mode) + b"]")
                    with Image.open(BytesIO(payload)) as oracle:
                        yield tile, oracle.copy(), dict(mode=mode, sampling=subsampling, w=w, h=h,
                                                      progressive=progressive, quality=quality, restart=restart)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path)
    args = parser.parse_args()
    rows = []
    with TemporaryDirectory() as work:
        source = Path(work)/"test.pdf"
        for pdf, expected, row in fixtures():
            source.write_bytes(pdf)
            run = subprocess.run([*CHECK, "render", source, work, "72", "1"],
                                 check=True, capture_output=True, timeout=30)
            if json.loads(run.stdout)["Warnings"]:
                raise ValueError("Renderer warnings")
            markup = (Path(work)/"page-1.html").read_bytes()
            data = re.search(rb"data:image/png;base64,([^\"']+)", markup)
            with Image.open(BytesIO(base64.b64decode(data.group(1)))) as decoded:
                actual = decoded.convert(expected.mode)
                if actual.size != expected.size:
                    raise ValueError("Unexpected sample dimensions")
                delta = ImageChops.difference(actual, expected)
                values = delta.tobytes()
                row.update(peak=max(values), absolute=sum(values), samples=len(values))
                rows.append(row)
    if args.out:
        args.out.write_text(json.dumps(rows, indent=2) + "\n", encoding="utf-8")
    print(f"{len(rows)} scans, {sum(r['samples'] for r in rows)} samples")
    for mode, sampling in sorted({(r["mode"], r["sampling"]) for r in rows}):
        group = [r for r in rows if r["mode"] == mode and r["sampling"] == sampling]
        print(mode, sampling, max(r["peak"] for r in group),
              sum(r["absolute"] for r in group)/sum(r["samples"] for r in group))
    return int(any(r["peak"] > (1 if r["mode"] == "L" else 4) for r in rows))


if __name__ == "__main__":
    raise SystemExit(main())
