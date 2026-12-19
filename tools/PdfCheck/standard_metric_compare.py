"""Compare resolved standard metrics with Adobe's local core AFM measurements."""
from collections import Counter
import json
from pathlib import Path
import sys
import tempfile

import matplotlib
from matplotlib._afm import AFM

import test_text_dictionaries as fonts
from test_descriptor_lookup import descriptor


def compare():
    root = Path(matplotlib.get_data_path())/"fonts"/"pdfcorefonts"
    summary = Counter()
    failures = []
    with tempfile.TemporaryDirectory() as folder:
        for path in sorted(root.glob("*.afm")):
            with path.open("rb") as stream:
                afm = AFM(stream)
            face = afm.get_fontname()
            doc = fonts.font(fonts.SIMPLE.replace(b"Helvetica",face.encode("ascii")),False)
            metrics = descriptor(Path(folder)/"face.pdf",doc,"5")
            summary["faces"] += 1
            if not metrics["StandardMetrics"]:
                failures.append([face,"origin"])
            # These AFM fields have the same unit convention as the PDF
            # equivalents. Ignore absent Latin metrics in symbol faces.
            for key,source in (("FontName","FontName"),("FontBBox","FontBBox"),("ItalicAngle","ItalicAngle"),
                               ("Ascent","Ascender"),("Descent","Descender"),("CapHeight","CapHeight"),
                               ("XHeight","XHeight"),("StemV","StdVW"),("StemH","StdHW")):
                raw = afm._header.get(source,afm._header.get(source.encode()))
                if raw is None:
                    if face not in {"Symbol","ZapfDingbats"} or source not in {"Ascender","Descender","CapHeight","XHeight"}:
                        failures.append([face,source+" not measured"])
                    continue
                summary[key] += 1
                expected = raw.decode() if isinstance(raw,bytes) else raw
                if metrics[key] != expected:
                    failures.append([face,key])
    return {"matplotlib":matplotlib.__version__,"counts":dict(summary),"failures":failures}


if __name__=="__main__":
    data = compare()
    Path(sys.argv[1]).write_text(json.dumps(data,indent=2)+"\n",encoding="utf-8")
    print(data["counts"],data["failures"][:3])
    raise SystemExit(int(bool(data["failures"]) or data["counts"]["faces"]!=14 or sum(data["counts"].values())-14!=118))
