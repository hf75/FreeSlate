"""Compare FreeSlate's TrueType name selection to independent FontTools ID 6 records."""
import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path
import subprocess

import fontTools
from fontTools.ttLib import TTFont
import test_pdf as core


def compare(roots):
    stats = Counter()
    mismatches = []
    hashes = set()
    for root in roots:
        for path in sorted(root.rglob("*")):
            if path.suffix.lower() not in (".ttf",".otf") or not path.is_file():
                continue
            digest = hashlib.sha256(path.read_bytes()).hexdigest()
            hashes.add(digest)
            stats["files"] += 1
            try:
                with TTFont(path,lazy=True) as face:
                    platform_names = set()
                    for row in face["name"].names if "name" in face else ():
                        if row.nameID == 6:
                            name = row.toUnicode()
                            if 0<len(name)<=63 and all("!"<=c<="~" and c not in "[](){}<>/%" for c in name):
                                platform_names.add(name)
                    stats["trueType" if "glyf" in face else "compact"] += 1
                proc = subprocess.run([*core.CHECK,"font-name",path,"Test Face"],capture_output=True,timeout=30)
                if proc.returncode:
                    raise RuntimeError("PdfCheck")
                if not platform_names:
                    stats["fallback"] += 1
                    platform_names.add("TestFace")
                if json.loads(proc.stdout) in platform_names:
                    stats["matches"] += 1
                else:
                    mismatches.append([digest,"name"])
            except Exception as exc:
                mismatches.append([digest,type(exc).__name__])
    return {"fontTools":fontTools.__version__, "counts":dict(stats), "distinct":len(hashes),
            "mismatches":len(mismatches), "examples":mismatches[:25]}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("out",type=Path)
    parser.add_argument("roots",nargs="+",type=Path)
    args = parser.parse_args()
    result = compare(args.roots)
    args.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    print(result["counts"],result["distinct"],result["mismatches"])
    raise SystemExit(1 if result["mismatches"] or not result["distinct"] else 0)
