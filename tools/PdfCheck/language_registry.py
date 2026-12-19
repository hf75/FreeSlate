"""Build the offline BCP 47 lookup from the public IANA subtag registry.

Fetch https://www.iana.org/assignments/language-subtag-registry/language-subtag-registry
separately. No document text, locale installation or network service is used.
"""
import argparse
from collections import defaultdict
import hashlib
from itertools import product
import json
from pathlib import Path
import re
import string


ROOT = Path(__file__).resolve().parents[2]
SOURCE = "https://www.iana.org/assignments/language-subtag-registry/language-subtag-registry"
OUTPUT = ROOT / "src/FreeSlate/Resources/PdfLanguageRegistry.json"


def expand(code):
    if ".." not in code:
        yield code
        return
    first,last = code.split("..")
    if len(first)!=len(last) or not re.fullmatch(r"[a-z]{2,4}",first) or not first<=last:
        raise ValueError(code)
    for chars in product(string.ascii_lowercase,repeat=len(first)):
        value="".join(chars)
        if value>last:
            break
        if value>=first:
            yield value


def generate(data):
    records=data.decode("utf-8").replace("\r\n","\n").split("\n%%\n")
    date=records[0].removeprefix("File-Date: ").strip()
    if not re.fullmatch(r"\d{4}-\d\d-\d\d",date):
        raise ValueError("Invalid registry date.")
    tables=defaultdict(set)
    for record in records[1:]:
        item=dict(re.findall(r"^([a-zA-Z-]+): (.*)$",record,re.M))
        kind=item["Type"]
        if kind in ("grandfathered","redundant"):
            tables[kind].add(item["Tag"].lower())
        elif kind=="extlang":
            tables[kind].add((item["Prefix"]+"-"+item["Subtag"]).lower())
        elif kind in ("language","region","variant","script"):
            tables[kind].update(expand(item["Subtag"].lower()))
        else:
            raise ValueError(kind)
    if len(tables)!=7 or len(tables["language"])<8000:
        raise ValueError("Registry data incomplete.")
    info=dict(date=date,source=SOURCE,sha256=hashlib.sha256(data).hexdigest(),
              terms="https://www.iana.org/help/licensing-terms")
    for kind in sorted(tables):
        info[kind]=sorted(tables[kind])
    return (json.dumps(info,indent=2,ensure_ascii=True)+"\n").encode()


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source",type=Path)
    parser.add_argument("--check",action="store_true")
    args=parser.parse_args()
    resource=generate(args.source.read_bytes())
    if args.check:
        if OUTPUT.read_bytes().replace(b"\r\n",b"\n")!=resource:
            raise SystemExit("Language registry differs from the generated data.")
    else:
        OUTPUT.write_bytes(resource)
    info=json.loads(resource)
    print(info["date"],{k:len(v) for k,v in info.items() if isinstance(v,list)})
