"""Full native pixel comparison between FreeSlate and independent OpenJPEG."""
import argparse
import io
import json
from pathlib import Path
import random

from PIL import Image, ImageChops, features
import test_jpx as jp


def compare():
    if not features.check("jpg_2000"):
        raise RuntimeError("Pillow requires JPEG 2000 support")
    decoder = jp.TestJpx()
    rng = random.Random(3899)
    rows = []
    for mode in ("L", "RGB", "LA", "RGBA"):
        for order in ("LRCP", "RLCP", "RPCL", "PCRL", "CPRL"):
            for irreversible in (False, True):
                channels = len(mode)
                size = (rng.randrange(76, 151), rng.randrange(65, 117))
                source = Image.frombytes(mode, size, rng.randbytes(size[0]*size[1]*channels))
                tile = (rng.randrange(43, 61), rng.randrange(42, 63))
                options = dict(tile_size=tile, progression=order, codeblock_size=(16, 8),
                               precinct_size=(32, 32), num_resolutions=4, mct=int(mode == "RGB"),
                               irreversible=irreversible, quality_layers=[7, 3, 2 if irreversible else 1])
                encoded = jp.encode(source, **options)
                reference = Image.open(io.BytesIO(encoded)).convert(mode)
                if not irreversible and reference.tobytes() != source.tobytes():
                    raise RuntimeError("Fixture did not round-trip losslessly")
                attrs = b"/SMaskInData 1" if "A" in mode else b""
                actual = decoder.decode(encoded, size, attrs, wrapped=order == "RPCL").convert(mode)
                delta = ImageChops.difference(actual, reference)
                maximum = max(max(ch.getextrema()) for ch in delta.split())
                rows.append(dict(mode=mode, dimensions=size, progression=order, tile=tile,
                                 irreversible=irreversible, maximum=maximum, total=sum(delta.tobytes()),
                                 samples=size[0]*size[1]*channels, allowed=int(irreversible)))
    return dict(openjpeg=features.version("jpg_2000"), images=len(rows),
                samples=sum(row["samples"] for row in rows),
                reversible_max=max(row["maximum"] for row in rows if not row["irreversible"]),
                irreversible_max=max(row["maximum"] for row in rows if row["irreversible"]),
                failures=sum(row["maximum"] > row["allowed"] for row in rows), cases=rows)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    result = compare()
    args.out.write_text(json.dumps(result, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({key: value for key, value in result.items() if key != "cases"}))
    raise SystemExit(1 if result["failures"] else 0)
