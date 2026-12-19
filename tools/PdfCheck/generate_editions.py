"""Build the edition graph from the pinned local Arlington grammar.

The output holds typed links, version bounds, safe discriminators, unconditional
required-entry flags and deprecation metadata. It contains neither document text nor executable
expressions. Re-running --check verifies the exact source and decoded content.
See catalog/format/pdf/Arlington-LICENSE.txt for the Apache 2.0 license.
"""
import argparse
from collections import Counter
import csv
import hashlib
import json
from pathlib import Path
import re
from xml.etree import ElementTree as ET
import zlib

ROOT = Path(__file__).resolve().parents[2]
CAT = ROOT / "catalog/format/pdf"
SOURCE = ROOT / "spec/downloads/pdf/arlington.xml"
OUTPUT = ROOT / "src/FreeSlate/Resources/PdfVersionMap.bin"
LINKS = ("dictionary","stream","array","name-tree","number-tree")
SELECT = ("Type","Subtype","S","FT","FunctionType","PatternType","ShadingType","HalftoneType",
          "TransformMethod","Filter","ImageMask","0","1","N","V","Name","O","IT","RT")
EDITION = r"(?:1\.[0-7]|2\.0)"
EXT = re.compile(r"fn:Extension\((\w+)(?:,("+EDITION+r"))?\)")
ALT = re.compile(r"fn:Eval\(fn:Extension\((\w+),("+EDITION+r")\) \|\| ("+EDITION+r")\)")
DEPRECATED = re.compile(r"fn:Deprecated\(("+EDITION+r"),(.+)\)")
SINCE = re.compile(r"fn:SinceVersion\(("+EDITION+r"),([^()]+)\)")

# EC3 corrections to the base model for the second edition.
DEPRECATIONS = {("Catalog","SpiderInfo"):"2.0", ("Name","IDS"):"2.0", ("Name","URLS"):"2.0",
                ("PageObject","ID"):"2.0"}
# The two graphical shapes share the markup entries in 32000-1, 12.5.6.2.
# The pinned XML assigns the later non-markup CA threshold to Square only.
INTRODUCTIONS = {("Catalog","NeedsRendering"):"1.7", ("AnnotSquare","CA"):"1.4"}


def require(condition,reason):
    if not condition:
        raise ValueError(reason)


def introduced(expr):
    if re.fullmatch(EDITION,expr):
        return expr,"",""
    if ext := EXT.fullmatch(expr):
        return "",ext[1],ext[2] or ""
    if alt := ALT.fullmatch(expr):
        return alt[3],alt[1],alt[2]
    raise ValueError(f"unhandled version syntax {expr}")


def build():
    source = SOURCE.read_bytes()
    origin = json.loads((CAT/"sources.json").read_bytes())
    require(hashlib.sha256(source).hexdigest().upper()==origin["arlingtonSha256"].upper(),"unexpected grammar version")
    require(b"<!DOCTYPE" not in source,"unexpected grammar prolog")
    nodes = {item.attrib["id"]:item for item in ET.fromstring(source).iter("OBJECT")}
    with (CAT/"objects.tsv").open(encoding="utf-8",newline="") as stream:
        index = {(entry["object"],entry["key"]):entry for entry in csv.DictReader(stream,delimiter="\t")}
    model, counts = {}, Counter()
    for role, node in nodes.items():
        fields = {}
        for entry in node.findall("ENTRY"):
            name = entry.findtext("NAME")
            item = role,name
            base = index.pop(item)
            raw = entry.findtext("INTRODUCED")
            deprecated = entry.findtext("DEPRECATED","")
            require(base["introduced"]==raw and base["deprecated"]==deprecated,item)
            since,profile,floor = introduced(INTRODUCTIONS.get(item,raw))
            deprecated = DEPRECATIONS.get(item,deprecated)
            if since: counts["core"]+=1
            if profile: counts["profile"]+=1
            if deprecated: counts["deprecated"]+=1
            counts["entries"]+=1
            edges = {}
            selectors = []
            old = {}
            for val in entry.iterfind("VALUES/VALUE"):
                kind = val.get("type")
                value = val.text or ""
                if not value or val.get("isDefaultValue")=="true":
                    continue
                if kind in LINKS and value in nodes:
                    edges.setdefault(kind,[]).append(value)
                if name in SELECT and kind in ("integer","name","boolean","number") and "fn:" not in value:
                    selectors.append(value)
                if match := DEPRECATED.fullmatch(value):
                    version,literal = match.groups()
                    additional = SINCE.fullmatch(literal)
                    if additional:
                        literal = additional[2]
                    if "fn:" not in literal:
                        old[literal] = version
            counts["links"]+=sum(map(len,edges.values()))
            counts["oldValues"]+=len(old)
            mandatory = entry.findtext('REQUIRED') == 'true'
            if mandatory: counts['mandatory']+=1
            fields[name] = [since,deprecated,profile,floor,edges,selectors,old,mandatory]
        model[role]=fields
    require(not index,"incomplete role extraction")
    counts["objects"]=len(model)
    raw = json.dumps(model,sort_keys=True,separators=(",",":"),ensure_ascii=True).encode("ascii")
    print(json.dumps(dict(counts,sha256=hashlib.sha256(raw).hexdigest()),sort_keys=True))
    return raw


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check",action="store_true")
    args = parser.parse_args()
    data = build()
    if args.check:
        require(zlib.decompress(OUTPUT.read_bytes())==data,"outdated edition model")
    else:
        OUTPUT.write_bytes(zlib.compress(data,9))


if __name__=="__main__":
    main()
