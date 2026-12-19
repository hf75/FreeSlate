"""Check the compressed CMap lookup against Adobe's independently tabulated cid2code files."""
import json
from pathlib import Path
import subprocess
import sys

from test_pdf import CHECK
from generate_cmaps import FAMILIES


def tables(root):
    for family,prefixes in FAMILIES.items():
        lines = (root/("Adobe-"+family)/"cid2code.txt").read_text(encoding="utf-8").splitlines()
        records = [s.split("\t") for s in lines if s and not s.startswith("#")]
        for prefix in prefixes.split():
            if prefix=="V":
                continue
            column = records[0].index(prefix.removesuffix("-H"))
            horizontal = {}
            vertical = {}
            for row in records[1:]:
                for field in row[column].split(","):
                    field = field.strip()
                    if field=="*":
                        continue
                    target = vertical if field.endswith("v") else horizontal
                    code = field.removesuffix("v")
                    # Some recent GB1-6 additions in the UTF16 column are
                    # Unicode scalar notation, unlike earlier surrogate pairs.
                    if prefix.endswith("-UTF16") and len(code) in (5,6):
                        code = chr(int(code,16)).encode("utf-16-be").hex()
                    assert 2<=len(code)<=8 and len(code)%2==0 and code not in target, (prefix,code)
                    target[code] = int(row[0])
            if prefix.endswith("-H"):
                yield prefix,horizontal
            else:
                yield "H" if prefix=="H" else prefix+"-H",horizontal
                yield "V" if prefix=="H" else prefix+"-V",horizontal|vertical


def compare(root):
    checks = {}
    mismatches = []
    for name,cases in tables(root):
        result = subprocess.run([*CHECK,"cmap",name],input=("\n".join(cases)+"\n").encode("ascii"),
                                capture_output=True,check=True,timeout=60)
        actual = list(map(int,result.stdout.split()))
        checks[name] = len(cases)
        for (code,want),got in zip(cases.items(),actual,strict=True):
            if got!=want:
                mismatches.append((name,code,want,got))
    return dict(checks=checks,mismatches=mismatches)


if __name__=="__main__":
    result = compare(Path(sys.argv[1]))
    Path(sys.argv[2]).write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    print(len(result["checks"]),"CMaps",sum(result["checks"].values()),"codes",len(result["mismatches"]),"differences")
    sys.exit(bool(result["mismatches"]))
