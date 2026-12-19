"""Roundtrip rasterised XFA barcodes through a separate ZXing-C++ reader."""
import argparse
import json
from pathlib import Path
import subprocess
import tempfile
import zlib

from PIL import Image
import zxingcpp

from test_pdf import CHECK
from test_xfa_codes import label


def fixtures():
    for kind in ["QRCode","DataMatrix","Aztec","PDF417"]:
        for encoding,codec,value in [
            ("UTF-8","utf8","Invoice 61"),("UTF-8","utf8","Grüße 東京 2026"),
            ("Shift-JIS","cp932","送り状"),("ISO-8859-1","latin1","März"),
            ("GBK","gbk","合同文书"),("UTF-16","utf-16be","Δ 例")]:
            raw=value.encode(codec)
            if encoding=="UTF-16": raw=b"\xfe\xff"+raw
            yield kind,value,f'charEncoding="{encoding}"',raw
        yield kind,"Rows:"+"abc"*100,'dataPrep="flateCompress"',None
    yield "QRCode","Hello",'dataColumnCount="33" dataRowCount="33" errorCorrectionLevel="H"',b"Hello"
    yield "DataMatrix","Hello",'dataColumnCount="32" dataRowCount="32"',b"Hello"
    yield "PDF417","Invoice 2048",'errorCorrectionLevel="3"',b"Invoice 2048"
    yield "PDF417","Ticket",'dataColumnCount="4" dataRowCount="7"',b"Ticket"
    yield "PDF417Macro","ABC-24","",b"ABC-24"
    yield "codabar","12838",'startChar="B" endChar="D"',b"B12838D"
    yield "code93","ABC-93","",b"ABC-93"
    yield "code128","FreeSlate","",b"FreeSlate"
    yield "code3of9","FREESLATE","",b"FREESLATE"
    yield "code2of5interleaved","1234567890","",b"1234567890"
    yield "ean13","400638133393","",b"4006381333931"
    yield "ean8","9638507","",b"96385074"
    yield "upca","01234567890","",b"0012345678905"


def compare(work):
    results=[]
    source=work/"input.pdf"
    for i,(kind,word,options,raw) in enumerate(fixtures()):
        source.write_bytes(label(kind,word,options,modern=i%2==1))
        command=[*CHECK,"render",source,work,"216","1"]
        action=subprocess.run(command,capture_output=True,timeout=60)
        if action.returncode:
            raise RuntimeError(action.stderr[:500])
        report=json.loads(action.stdout)
        with Image.open(work/"page-1.png") as im:
            codes=zxingcpp.read_barcodes(im.convert("RGB"))
        actual=[c.bytes for c in codes]
        match=actual==[raw]
        if raw is None:
            match=(len(actual)==1 and actual[0].startswith(b"\x81\x01") and
                   zlib.decompress(actual[0][2:],-15)==word.encode())
        results.append(dict(kind=kind,options=options,modern=i%2==1,match=match,
                            read=[str(c.format) for c in codes],payload=[s.hex() for s in actual],
                            expected=raw.hex() if raw else "flateCompress",warnings=report["Warnings"]))
    return results


if __name__=="__main__":
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path,required=True)
    arg=cli.parse_args()
    with tempfile.TemporaryDirectory() as work:
        result=compare(Path(work))
    arg.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    differences=[c for c in result if not c["match"]]
    print(len(result),"readback checks,",len(differences),"differences",differences[:1])
    raise SystemExit(int(bool(differences)))
