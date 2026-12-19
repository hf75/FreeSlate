"""Independent CMS and PDF checks for static certificate copies, offline and synthetic."""
import argparse
from importlib.metadata import version
from io import BytesIO
import json
from pathlib import Path
import struct
import subprocess

from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.crypt.pubkey import SimpleEnvelopeKeyDecrypter
from test_recipient_output import TestRecipientOutput,recipient,word,envelopes,recover,decrypted_content,ALL


def compare(tool,fixture,modern,groups):
    data=fixture.write([recipient(pair,bits,full) for bits,full,pairs in groups for pair in pairs],modern)
    lists=envelopes(data)
    if len(lists)!=len(groups):raise AssertionError("grant grouping")
    rows=[]
    seeds=set()
    for entry,(bits,full,pairs) in zip(lists,groups):
        for identity in pairs:
            with fixture.credentials(identity):
                key=fixture.out/"key.pem"
                cert=fixture.out/"cert.pem"
                # OpenSSL operates only on the newly generated envelope and
                # temporary synthetic identities. Nothing comes from a user's PDF.
                process=subprocess.run([tool,"cms","-decrypt","-binary","-inform","DER",
                    "-recip",cert,"-inkey",key],input=entry,capture_output=True,timeout=45)
                if process.returncode:raise AssertionError(process.stderr[:256])
                plain=process.stdout
                if len(plain)!=24:raise AssertionError("envelope length")
                seeds.add(plain[:20])
                expected=word(bits,full)
                if plain[20:]!=struct.pack(">i" if modern else "<i",expected):
                    raise AssertionError("envelope permission order")
                result=decrypted_content(data,recover(plain[:20],lists,modern),modern)
                if b" cm" not in result:raise AssertionError("no page transformation")
                record=dict(edition="2.0" if modern else "1.7",serial=identity[0].serial_number,
                            expected=expected,openssl=True,bytes=len(result))
                try:
                    reader=PdfFileReader(BytesIO(data),strict=True)
                    user=SimpleEnvelopeKeyDecrypter.load(str(key),str(cert))
                    auth=reader.decrypt_pubkey(user)
                    record["auth"]=auth.status.name
                    page=reader.root["/Pages"]["/Kids"][0].get_object()
                    record["sameData"]=page["/Contents"].data==result
                    record["permissionBytes"]=auth.permission_flags.as_bytes().hex() if auth.permission_flags else None
                    # as_bytes() synthesizes unused bit 1. Compare only the
                    # operation flags from Table 24, including legacy bit 10.
                    # Independently check the exact stored bytes with OpenSSL above.
                    record["sameStoredBytes"]=record["permissionBytes"]==plain[20:].hex()
                    actual=auth.permission_flags.value if auth.permission_flags is not None else -1
                    mask=0xF3E
                    record["samePermissions"]=(actual & mask)==(expected & mask)
                    record["readAsBigEndian"]=(actual & mask)==(int.from_bytes(plain[20:],"big") & mask)
                    record["extraOperations"]=actual & mask & ~expected
                except Exception as error:
                    record.update(error=type(error).__name__,reason=str(error)[:156])
                rows.append(record)
    if len(seeds)!=1:raise AssertionError("file seed differed")
    return rows


def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("--openssl",required=True)
    parser.add_argument("--out",type=Path,required=True)
    args=parser.parse_args()
    tool=args.openssl
    result=dict(openssl=subprocess.check_output([tool,"version"],text=True).strip(),
                pyhanko=version("pyhanko"),rows=[])
    TestRecipientOutput.setUpClass()
    f=TestRecipientOutput()
    f.setUp()
    try:
        cases=[[(ALL,True,[f.a])],[(ALL,True,[f.a,*f.curves])],
               [(ALL,True,[f.a]),(16,False,[f.b,f.c]),(16|32,False,f.curves)]]
        for modern in (False,True):
            for i,groups in enumerate(cases,1):
                for record in compare(tool,f,modern,groups):
                    result["rows"].append(dict(case=i,**record))
    finally:f.doCleanups()
    rows=result["rows"]
    result["counts"]={k:sum(r.get(k) is True for r in rows) for k in ("openssl","sameData","samePermissions")}
    args.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    print(len(rows),result["counts"])
    for edition in ("1.7","2.0"):
        output=[r for r in rows if r["edition"]==edition]
        print(edition,"same grants",sum(r.get("samePermissions",False) for r in output),"/",len(output),
              "unexpected extra grants",sum(bool(r.get("extraOperations")) for r in output))
    if any(not (r["openssl"] and r.get("sameData") and r.get("samePermissions")) for r in rows):
        raise SystemExit(1)


if __name__=="__main__":main()
