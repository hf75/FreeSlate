"""Rebuild numeric XFA symbol tables from pinned BSD-licensed reference headers.

Download code49.h, maxicode.h and rss.h from
https://github.com/zint/zint/tree/2.15.0/backend as zint-NAME.h into source.
No native binaries are needed at run time. See Pdf/Zint-NOTICE.txt.
"""
import argparse
import hashlib
from pathlib import Path
import re

SOURCES = {
    "code49": "f6362642138e2ddb8ca6a10edadd6f3029d46669ea03bba2c6b867b17e9b456e",
    "maxicode": "fe095a15eb914a4c90ad883e3d0c11e0df71ffed59f58b0508d727f1b86c0525",
    "rss": "2180a12bf9322ecc080c50c880a3737fc2d68be8734589626069bf29259110f4",
}


def tables(directory):
    for ref,expected in SOURCES.items():
        raw=(directory/f"zint-{ref}.h").read_bytes()
        if hashlib.sha256(raw).hexdigest()!=expected:
            raise ValueError(f"{ref} source mismatch")
        text=re.sub(r"/\*.*?\*/","",raw.decode(),flags=re.S)
        for name,body in re.findall(r"static const [a-z ]+ (\w+)\[.*?\]\s*=\s*\{(.*?)\};",text,re.S):
            if name.startswith("c49_table"):
                continue
            if re.sub(r"0x[0-9a-fA-F]+|[0-9]+|,|\s","",body):
                raise ValueError(f"Unrecognised table {name}")
            values=[int(number,0) for number in re.findall(r"0x[0-9a-fA-F]+|[0-9]+",body)]
            name=name[0].upper()+name[1:]
            name=re.sub("_([a-z])",lambda m:m[1].upper(),name)
            yield name,values


def generate(directory):
    lines=["// Generated with tools/PdfCheck/generate_barcodes.py, see Zint-NOTICE.txt.",
           "// ANSI/AIM BC6, ISO/IEC 16023 and ISO/IEC 24724 numeric tables.",
           "namespace FreeSlate.Pdf;","","static class BarcodeTables","{"]
    for name,values in tables(directory):
        t="ushort" if max(values)>255 else "byte"
        lines.append(f"    internal static ReadOnlySpan<{t}> {name} => [")
        width=16 if t=="ushort" else 24
        for i in range(0,len(values),width):
            lines.append("        "+",".join(map(str,values[i:i+width]))+",")
        lines.extend(["    ];",""])
    return "\n".join(lines+["}",""])


if __name__=="__main__":
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("source",type=Path)
    cli.add_argument("--check",action="store_true")
    args=cli.parse_args()
    output=Path(__file__).resolve().parents[2]/"src/FreeSlate/Pdf/BarcodeTables.cs"
    generated=generate(args.source)
    if args.check:
        if output.read_text(encoding="utf-8")!=generated:
            raise SystemExit("Barcode tables differ")
    else:
        output.write_bytes(generated.encode())
