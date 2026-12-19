"""Independent approval and raster checks for filled form revisions."""
import argparse
import io
import json
import logging
import subprocess
import tempfile
from importlib.metadata import version
from itertools import product
from pathlib import Path
from unittest.mock import patch

import pymupdf
from PIL import Image, ImageChops
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.pdf_utils.generic import NameObject
from pyhanko.sign import signers
from pyhanko.sign.signers import cms_embedder
from pyhanko.sign.fields import MDPPerm
from pyhanko.sign.diff_analysis import DEFAULT_DIFF_POLICY, SuspiciousModification
from pyhanko_certvalidator.registry import SimpleCertificateStore

from timestamp_compare import asn
import test_pdf_trust as pki
from test_form_save import BG, textbox
from test_pdf import CHECK

ORIGINAL = cms_embedder.docmdp_reference_dictionary


def reference(permission_level):
    # Include the 2.0 Table 256 digest declaration before computing the signature.
    ref = ORIGINAL(permission_level)
    ref[NameObject("/DigestMethod")] = NameObject("/SHA256")
    return ref


def approvals(work):
    root = pki.issue("Offline example root", 1, ca=True)
    author = pki.issue("Certification", 2, root, rsa_key=True, eku=pki.DOC)
    cert, key = asn(author)
    signer = signers.SimpleSigner(signing_cert=cert, signing_key=key, cert_registry=SimpleCertificateStore())
    source = work / "certification.pdf"
    results = []
    logging.getLogger("pyhanko").setLevel(logging.CRITICAL)
    for modern, old, permission in product([False, True], [None, BG+b"/Tx BMC EMC"], MDPPerm):
        pdf = textbox(old, b"/F 4 /P 3 0 R", modern=modern)
        writer = IncrementalPdfFileWriter(io.BytesIO(pdf))
        with patch.object(cms_embedder,"docmdp_reference_dictionary",reference):
            meta = signers.PdfSignatureMetadata("Author",md_algorithm="sha256",certify=True,
                                                docmdp_permissions=permission)
            data = signers.sign_pdf(writer,meta,signer,bytes_reserved=16384).getvalue()
        source.write_bytes(data)
        target = work / ("filled%d.pdf" % len(results))
        action = subprocess.run([*CHECK,"inspect",source,"--set","given","Change","--form-copy",target],
                                capture_output=True,timeout=60)
        allowed = permission != MDPPerm.NO_CHANGES
        case = dict(modern=modern,ap=old is not None,permission=permission.value)
        results.append(case)
        assert source.read_bytes() == data
        if not target.exists():
            case.update(accepted=False,match=not allowed and action.returncode != 0
                        and b"signat" in action.stderr.lower())
            if not case["match"]:
                case["error"]=action.stderr[:256].decode(errors="replace")
            continue
        revised = target.read_bytes()
        assert revised.startswith(data)
        reader = PdfFileReader(io.BytesIO(revised))
        signature = reader.embedded_signatures[0]
        diff = DEFAULT_DIFF_POLICY.review_file(reader,signature.signed_revision,doc_mdp=permission)
        level = str(diff) if isinstance(diff,SuspiciousModification) else diff.modification_level.name
        report = json.loads(subprocess.run([*CHECK,"changes",target],capture_output=True,timeout=30).stdout)
        outcome = report["Status"]
        with pymupdf.open(target) as doc:
            assert doc[0].first_widget.field_value == "Change"
        case.update(accepted=True,level=level,observed=outcome,issues=report["Findings"],
                    match=action.returncode == 0 and allowed and level == "FORM_FILLING" and outcome == "Permitted")
    return results


def ink(image):
    return image.convert("L").point(lambda x: 255 if x < 128 else 0)


def rasters(work):
    from PIL import ImageFilter
    source = work / "one.pdf"
    results = []
    for modern,rotation,word in product([False,True],range(0,360,90),["Renée", "Ωmega", "資料"]):
        source.write_bytes(textbox(more=b"/F 4 /P 3 0 R /MK << /R %d >>" % rotation,modern=modern))
        target=work/("ap%d.pdf" % len(results))
        subprocess.run([*CHECK,"inspect",source,"--set","given",word,"--form-copy",target],
                       capture_output=True,check=True,timeout=60)
        subprocess.run([*CHECK,"render",target,work,"288","1"],capture_output=True,check=True,timeout=60)
        subprocess.run(["pdftoppm","-singlefile","-r","288","-png",target,work/"pop"],
                       capture_output=True,check=True,timeout=30)
        with pymupdf.open(target) as doc:
            pix = doc[0].get_pixmap(dpi=288)
            mu = ink(Image.frombytes("RGB",(pix.width,pix.height),pix.samples))
            extracted = "".join(doc[0].get_text().split())
        with Image.open(work/"pop.png") as im:
            pop = ink(im)
        with Image.open(work/"page-1.png") as im:
            ours = ink(im)
        for engine,ref in [("MuPDF",mu),("Poppler",pop)]:
            if ours.size != ref.size:
                raise ValueError("Unexpected appearance dimensions.")
            # Device hinting differs. Compare ink coverage and count solid
            # pixels with no neighbour within one PDF point in the other mask.
            def outside(a,b):
                return ImageChops.subtract(a,b.filter(ImageFilter.MaxFilter(9))).histogram()[255]
            missed = outside(ref,ours)
            excess = outside(ours,ref)
            a,b = ours.histogram()[255],ref.histogram()[255]
            results.append(dict(modern=modern,rotation=rotation,word=word,engine=engine,extracted=extracted,
                                ink=a,expected=b,missed=missed,excess=excess,match=word==extracted and
                                min(a,b)>=100 and missed+excess==0 and abs(a-b)<=.25*b))
    return results


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path,required=True)
    cli.add_argument("--skip-signing",action="store_true")
    args = cli.parse_args()
    with tempfile.TemporaryDirectory() as work:
        checks = [] if args.skip_signing else approvals(Path(work))
        pixels = rasters(Path(work))
    results = dict(pyHanko=version("pyhanko"),pymupdf=version("pymupdf"),signatures=checks,rasters=pixels)
    args.out.write_text(json.dumps(results,indent=2,ensure_ascii=False)+"\n",encoding="utf-8")
    failures = [r for r in checks+pixels if not r["match"]]
    print(len(checks),"approvals,",len(pixels),"raster checks,",len(failures),"differences",failures[:2])
    raise SystemExit(int(bool(failures)))
