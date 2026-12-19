"""Independent PDF node identities, visibility and PRC geometry in Tetra4D samples.

Use only the two unmodified public samples listed in docs/pdf-media-results.md.
No PDF script, linked resource or media data is played.
"""
import argparse
import hashlib
import json
import os
from pathlib import Path
import subprocess
import tempfile

import pymupdf
from prc_compare import compare, export

SAMPLES = {
    "Carburetor": "48838135594ff06f29f4144925a1f662aaddf62adb64fec5a76bef5296d7e6d7",
    "GearBox": "fac589749f53df4c4ace435130280a5af7efd303b1323a3d4c39e5c3fc0bc973",
}


def run(*args):
    out = subprocess.run(["dotnet",os.environ["PDFCHECK_DLL"],*args],capture_output=True,timeout=120,check=True)
    return json.loads(out.stdout)


def measure(name, file, exporter):
    if hashlib.sha256(file.read_bytes()).hexdigest() != SAMPLES[name]:
        raise ValueError(f"Different {name} example")
    with pymupdf.open(file) as pdf:
        raw = pdf.xref_stream(48)
        expected = {}
        for i in range(1, pdf.xref_length()):
            if pdf.xref_get_key(i, "Type")[1] != "/3DNode":
                continue
            node = pdf.xref_get_key(i, "N")[1]
            # This comparison is for the geometry of the assembly. PRC
            # product views themselves are non-geometric markup records.
            if node.startswith("MechanicalTool."):
                if node in expected:
                    raise ValueError("Nonunique occurrence")
                expected[node] = pdf.xref_get_key(i, "V")[1] == "true"
    with tempfile.TemporaryDirectory() as temp:
        path = Path(temp)/(name+".prc")
        path.write_bytes(raw)
        actual = run("model-data",path)
        if actual["Warnings"]:
            raise ValueError(actual["Warnings"])
        result = compare(actual, export(exporter, path, temp))
        parts = actual["data"]["Parts"]
        total = len(expected)
        result["occurrence_count"] = total
        if name == "GearBox":
            states = run("artwork",file,"0","deny","activate","view:6","view:7")["log"]
            identified = 0
            for i, part in enumerate(parts):
                key = part["Identifier"]
                if key not in expected:
                    continue
                if not part["Meshes"] or states[2]["poses"][i]["Visible"] != expected.pop(key):
                    raise ValueError("Wrong occurrence visibility")
                if not states[3]["poses"][i]["Visible"]:
                    raise ValueError("Reset failed")
                identified += 1
            if expected or identified != 29:
                raise ValueError(f"Resolved {identified} of {total} occurrence overrides")
        return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ("carburetor","gearbox","exporter","output"):
        parser.add_argument(key, type=Path)
    args = parser.parse_args()
    rows = {name: measure(name, getattr(args, name.lower()), args.exporter) for name in SAMPLES}
    args.output.write_text(json.dumps(rows, indent=2, allow_nan=False)+"\n", encoding="utf-8")
    print(rows)
    return int(any(r["max_transform_error"]>1e-4 or r["mismatches"] or r["normal_differences"] or
                   r["uv_differences"] or r["unexported_transforms"] for r in rows.values()))


if __name__ == "__main__":
    raise SystemExit(main())
