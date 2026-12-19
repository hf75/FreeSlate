"""Independent offline seed decisions on local, ephemeral CMS signatures.

The oracle library is optional and isolated from the product. No trust
store, network endpoint, documents or user keys are required.
"""
import argparse
from collections import Counter
import io
from importlib.metadata import version
import json
import logging
from asn1crypto.cms import ContentInfo
from cryptography import x509
from pypdf import PdfReader
from pathlib import Path
import subprocess
import tempfile

from cryptography.hazmat.primitives.asymmetric import ec
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.sign.validation.pdf_embedded import report_seed_value_validation
import test_field_seeds as vectors
from test_pdf import CHECK


def tests(cert,other):
    methods=b"/DigestMethod [/SHA512 /SHA256]"
    for seed,accepted in [
            (b"/Ff 64 "+methods,True),(b"/Ff 64 /DigestMethod [/SHA384]",False),
            (b"/DigestMethod [/SHA384]",True),(b"/Ff 2 /SubFilter [/adbe.pkcs7.detached]",True),
            (b"/Ff 2 /SubFilter [/ETSI.CAdES.detached]",False),(b"/SubFilter [/ETSI.CAdES.detached]",True),
            (b"/Ff 8 /Reasons [(Approved)]",True),(b"/Ff 8 /Reasons [(Other)]",False),
            (b"/Ff 8 /Reasons [(.)]",False),(b"/Ff 8",False),(b"/Reasons [(Other)]",True),
            (b"/MDP << /P 0 >>",True),(b"/MDP << /P 2 >>",False),(b"/Ff 32 /AddRevInfo false",True),
            (b"/Ff 32 /AddRevInfo true",False),(b"/TimeStamp << /URL (https://example.invalid/) /Ff 1 >>",False),
            (b"/Cert << /Ff 1 /Subject ["+vectors.der(cert)+b"] >>",True),
            (b"/Cert << /Ff 1 /Subject ["+vectors.der(other)+b"] >>",False),
            (b"/Cert << /Ff 8 /SubjectDN [<< /CN (Synthetic Subject) >>] >>",True),
            (b"/Cert << /Ff 8 /SubjectDN [<< /CN (Other) >>] >>",False),
            (b"/Cert << /Ff 32 /KeyUsage [(1XXXXXXXX)] >>",True),
            (b"/Cert << /Ff 32 /KeyUsage [(0XXXXXXXX)] >>",False)]:
        yield seed,accepted,{}
    yield b"/Ff 8 /Reasons [(.)]",True,{"reason":b""}
    yield b"/Ff 8",True,{"reason":b""}
    yield b"/Ff 8 /Reasons [(Approved)]",False,{"reason":b""}


def inspect_disputed_fields(data):
    # Read the signed CMS algorithm and actual X.509 usage independently.
    reader=PdfReader(io.BytesIO(data))
    field=reader.trailer["/Root"]["/AcroForm"]["/Fields"][0].get_object()
    seed=field["/SV"]
    block=ContentInfo.load(bytes(field["/V"]["/Contents"]))["content"]
    if "/DigestMethod" in seed:
        digest=block["signer_infos"][0]["digest_algorithm"]["algorithm"].native
        return digest.upper() in [str(name).removeprefix("/") for name in seed["/DigestMethod"]]
    usage=x509.load_der_x509_certificate(block["certificates"][0].chosen.dump()
        ).extensions.get_extension_for_class(x509.KeyUsage).value
    mask=seed["/Cert"]["/KeyUsage"][0]
    return (mask[0]=="1")==usage.digital_signature


def compare():
    logging.getLogger("pyhanko").setLevel(logging.CRITICAL)
    key=ec.generate_private_key(ec.SECP256R1())
    cert=vectors.certificate(key)
    other=vectors.certificate(ec.generate_private_key(ec.SECP256R1()),"Other")
    decision=Counter()
    differences=[]
    errors=[]
    direct=0
    with tempfile.TemporaryDirectory() as work:
        path=Path(work)/"signed.pdf"
        for modern in (False,True):
            for i,(seed,ok,params) in enumerate(tests(cert,other)):
                data=vectors.seeded(key,cert,seed,modern=modern,**params)
                reader=PdfFileReader(io.BytesIO(data))
                sig,=reader.embedded_signatures
                external=report_seed_value_validation(sig,None,False)
                if not external["has_seed_values"]:raise ValueError((modern,i))
                expected=external["seed_value_constraint_error"] is None
                path.write_bytes(data)
                result=subprocess.run([*CHECK,"validate",path],capture_output=True,timeout=45)
                if result.returncode not in (0,1,3) or path.read_bytes()!=data:raise ValueError((modern,i))
                report=json.loads(result.stdout)
                if report["OmittedIssues"] or any(x["Code"] in ("ProcessingFailed","ProcessingLimit",
                        "SignatureMismatch","SignatureMalformed","SignatureInvalidByteRange") for x in report["Issues"]):
                    raise ValueError(report["Issues"])
                findings=[x["Code"] for x in report["Issues"] if x["Code"].startswith("form.seed")]
                actual=not findings
                if i in (0,1,20,21):
                    if inspect_disputed_fields(data)!=ok:raise ValueError((modern,i,"direct"))
                    direct+=1
                if expected!=actual:
                    differences.append(dict(edition="2.0" if modern else "1.7",case=i,allowed=ok,
                                            pyhanko=expected,native=actual,findings=findings))
                if actual!=ok or expected!=ok and i not in (0,21):
                    errors.append(dict(edition="2.0" if modern else "1.7",case=i,allowed=ok,pyhanko=expected,
                                       native=actual,findings=findings))
                decision[("2.0" if modern else "1.7")+(" allowed" if ok else " rejected")]+=1
    return dict(pyhanko=version("pyhanko"),decisions=dict(decision),independent=direct,readerDifferences=differences,disagreements=errors)


if __name__=="__main__":
    p=argparse.ArgumentParser()
    p.add_argument("--out",type=Path,required=True)
    args=p.parse_args()
    report=compare()
    args.out.write_text(json.dumps(report,indent=2)+"\n",encoding="utf-8")
    print(json.dumps(report))
    raise SystemExit(1 if report["disagreements"] else 0)
