"""Independent raster checks of stored AP matrices in both editions."""
import argparse
from collections import Counter
import json
from pathlib import Path
import subprocess
import tempfile

import pymupdf
from PIL import Image, ImageChops, ImageFilter

from test_annotations import annotations
from test_appearance_iso import modern
from test_pdf import CHECK, stream


def fixture(matrix, rotation, v20):
    ap = stream(b"1 0 0 rg 3 2 50 30 re f 0 1 0 rg 3 2 18 12 re f 0 0 1 rg 38 18 15 14 re f",
                b"/Type /XObject /Subtype /Form /BBox [3 2 53 32] /Resources << >> /Matrix [" + matrix + b"]")
    data = annotations(b"/Subtype /Square /Rect [20 10 100 70] /F 4 /AP << /N 6 0 R >>", more={6:ap},
                       page=b"/Rotate %d /Resources << >>" % rotation)
    return modern(data) if v20 else data


def compare(image, other):
    if image.size != other.size:
        raise ValueError((image.size, other.size))
    # Compare solid interiors and the exterior. Reject a shift of more than
    # one pixel at any contour, independent of anti-aliasing along the edge.
    lo = other.filter(ImageFilter.MinFilter(3))
    hi = other.filter(ImageFilter.MaxFilter(3))
    edge = ImageChops.difference(lo, hi).convert("L").point(lambda x: 255 if x else 0)
    error = ImageChops.difference(image,other)
    error.paste((0,0,0),mask=edge)
    maximum = max(channel[1] for channel in error.getextrema())
    return edge.histogram()[0], maximum


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    args = parser.parse_args()
    totals = Counter()
    failures = []
    with tempfile.TemporaryDirectory() as work:
        source = Path(work)/"test.pdf"
        for matrix in (b"1 0 0 1 0 0",b"0 1 -1 0 77 19",b"-.5 0 0 1.5 100 -13",b"1 .25 .3 1 -4 5"):
            for rotation in range(0,360,90):
                for v20 in (False,True):
                    source.write_bytes(fixture(matrix,rotation,v20))
                    subprocess.run([*CHECK,"render",source,work,"144","1"],capture_output=True,check=True,timeout=60)
                    subprocess.run(["pdftoppm","-singlefile","-r","144","-png",source,Path(work)/"pop"],
                                   capture_output=True,check=True,timeout=30)
                    with pymupdf.open(source) as doc:
                        pix = doc[0].get_pixmap(dpi=144)
                        mu = Image.frombytes("RGB",(pix.width,pix.height),pix.samples)
                    with Image.open(Path(work)/"page-1.png") as im:
                        reader = im.convert("RGB")
                    with Image.open(Path(work)/"pop.png") as im:
                        pop = im.convert("RGB")
                    for name, reference in [("MuPDF",mu),("Poppler",pop)]:
                        pixels, maximum = compare(reader,reference)
                        totals[name+"Pixels"] += pixels
                        totals[name+"Max"] = max(totals[name+"Max"],maximum)
                        if maximum>1:
                            failures.append([name,matrix.decode(),rotation,v20,maximum])
                    totals["files"] += 1
    args.out.write_text(json.dumps(dict(results=totals,failures=failures),indent=2)+"\n")
    print(totals,failures[:4])
    return int(bool(failures))


if __name__ == "__main__":
    raise SystemExit(main())
