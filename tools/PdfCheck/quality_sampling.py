"""Independent check of ISO 32000 sampled image placement at reduced scale."""
import json
from pathlib import Path
import subprocess
import tempfile

import numpy as np
import pymupdf as mu

from quality_compare import image, pixmap, poppler
from test_graphics_rules import page
from test_pdf import CHECK, stream


def fixture(modern):
    # Odd dimensions avoid any destination centre mapping to a source pixel boundary.
    y, x = np.indices((47, 67))
    rgb = np.stack((37*x + 83*y, 57*x + 13*y, 43*x + 89*y), axis=2).astype(np.uint8)
    params = (b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB "
              b"/BitsPerComponent 8 /Width 67 /Height 47")
    data = page(b"q 21 0 0 13 10 30 cm /A Do Q q 21 0 0 13 64 30 cm /B Do Q", modern,
                b"/XObject << /A 5 0 R /B 6 0 R >>",
                {5: stream(rgb.tobytes(), params), 6: stream(rgb.tobytes(), params + b" /Interpolate false")})

    # For each 72 dpi destination pixel use floor((i + 1/2) * source / target).
    rows = (2*np.arange(13) + 1)*47 // (2*13)
    cols = (2*np.arange(21) + 1)*67 // (2*21)
    expected = np.full((90, 120, 3), 255, dtype=np.uint8)
    for left in (10, 64):
        expected[47:60, left:left+21] = rgb[rows[:, None], cols]
    return data, expected


def compare(modern, folder):
    data, expected = fixture(modern)
    path = folder / "test.pdf"
    path.write_bytes(data)
    rasters = {}
    for key, flags in (("display", []), ("scan", ["--scan"])):
        subprocess.run([*CHECK, "render", path, folder, "72", "1", *flags],
                       check=True, capture_output=True, timeout=30)
        rasters[key] = image(folder / "page-1.png")
    with mu.open(path) as doc:
        rasters["mupdf"] = pixmap(doc[0], 72)
    outputs, _ = poppler(path, folder / "pop", 72, 1)
    rasters["poppler"] = image(outputs[0])
    return {key: int(np.count_nonzero(np.any(rgb != expected, axis=2))) for key, rgb in rasters.items()}


def main():
    differences = {}
    for version in ("1.7", "2.0"):
        with tempfile.TemporaryDirectory() as work:
            differences[version] = compare(version == "2.0", Path(work))
    print(json.dumps(differences, indent=2))
    return int(any(d["scan"] or d["display"] for d in differences.values()))


if __name__ == "__main__":
    raise SystemExit(main())
