"""Independent checks for appending new annotations to certified files."""
import argparse
import io
import json
import logging
from pathlib import Path
import subprocess
import tempfile
from importlib.metadata import version
from itertools import product
from unittest.mock import patch

import pymupdf as mu
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import PdfFileWriter, PageObject
from pyhanko.pdf_utils.generic import StreamObject
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.sign import signers
from pyhanko.sign.fields import MDPPerm
from pyhanko.sign.signers import cms_embedder
from pyhanko.sign.diff_analysis import DEFAULT_DIFF_POLICY, SuspiciousModification
from pyhanko.sign.validation import validate_pdf_signature
from pyhanko_certvalidator import ValidationContext
from pyhanko_certvalidator.registry import SimpleCertificateStore

import test_pdf_trust as pki
from test_note_revision import note
from timestamp_compare import asn
from filled_compare import reference
from test_pdf import CHECK


def examine(work):
    root = pki.issue("Offline example root",1,ca=True)
    author = pki.issue("Certification",2,root,rsa_key=True,eku=pki.DOC)
    cert,key = asn(author)
    signer = signers.SimpleSigner(signing_cert=cert,signing_key=key,cert_registry=SimpleCertificateStore())
    path = work / "original.pdf"
    request = work / "edit.json"
    logs = []
    logging.getLogger("pyhanko").setLevel(logging.CRITICAL)
    for edition,stream,policy in product([(1,7),(2,0)],[False,True],MDPPerm):
        pdf = PdfFileWriter(stream_xrefs=stream)
        pdf.output_version = edition
        content = pdf.add_object(StreamObject(stream_data=b"q Q"))
        pdf.insert_page(PageObject(contents=content,media_box=(0,0,120,90)))
        original = io.BytesIO()
        pdf.write(original)
        writer = IncrementalPdfFileWriter(io.BytesIO(original.getvalue()))
        with patch.object(cms_embedder,"docmdp_reference_dictionary",reference):
            meta = signers.PdfSignatureMetadata("Author",md_algorithm="sha256",certify=True,
                                                docmdp_permissions=policy)
            data = signers.sign_pdf(writer,meta,signer,bytes_reserved=16384).getvalue()
        case = dict(edition="%s.%s"%edition,stream=stream,permission=policy.value)
        logs.append(case)
        path.write_bytes(data)
        target = work / ("notes-%d.pdf" % len(logs))
        request.write_text(json.dumps(dict(Notes=[note("Review needed")])),encoding="utf-8")
        run = subprocess.run([*CHECK,"amend",path,target,request],capture_output=True,timeout=60)
        if path.read_bytes()!=data:
            raise ValueError("Source changed")
        if policy!=MDPPerm.ANNOTATE:
            if target.exists() or run.returncode!=2 or run.stderr.strip()!=b"UnauthorizedAccessException":
                raise ValueError((case,run.returncode,run.stderr[:200]))
            case.update(accepted=False)
            continue
        if run.returncode:
            raise ValueError((case,run.returncode,run.stderr[:300]))
        updated = target.read_bytes()
        if not updated.startswith(data):
            raise ValueError("Prefix changed")
        reader = PdfFileReader(io.BytesIO(updated))
        sig, = reader.embedded_signatures
        ctx = ValidationContext(trust_roots=[asn(root)[0]],allow_fetching=False)
        status = validate_pdf_signature(sig,signer_validation_context=ctx,skip_diff=True)
        if not status.valid or not status.intact or status.coverage.name!="ENTIRE_REVISION":
            raise ValueError((case,status.summary()))
        # Keep the differential policy decision separate. A reader can
        # classify all annotation changes as suspicious even at level 3.
        diff = DEFAULT_DIFF_POLICY.review_file(reader,sig.signed_revision,doc_mdp=policy)
        if isinstance(diff,SuspiciousModification):
            case["readerReason"] = str(diff)[:350]
        classification = "Suspicious" if isinstance(diff,SuspiciousModification) else diff.modification_level.name
        changed = subprocess.run([*CHECK,"changes",target],capture_output=True,timeout=60,check=True)
        report = json.loads(changed.stdout)
        if report["Status"]!="Permitted" or [d["Kind"] for d in report["Changes"]]!=["Annots.Create"]:
            raise ValueError((case,report))
        with mu.open(target) as doc:
            page = doc[0]
            annot, = list(page.annots())
            if not (annot.info["content"]=="Review needed" and annot.info["title"]=="Ada" and
                    doc.version_count==3 and len(list(page.widgets()))==1):
                raise ValueError("Wrong note, revision count or signature widget")
        case.update(accepted=True,integrity=status.intact,cms=status.valid,coverage=status.coverage.name,
                    nativeChange=report["Changes"][0]["Kind"],readerDiff=classification)
    return dict(pyhanko=version("pyhanko"),pymupdf=version("pymupdf"),cases=logs)


if __name__=="__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path,required=True)
    args = cli.parse_args()
    with tempfile.TemporaryDirectory() as work:
        result = examine(Path(work))
    args.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    print(len(result["cases"]),"controls,",[r["readerDiff"] for r in result["cases"] if r["accepted"]])
