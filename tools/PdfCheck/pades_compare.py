"""Independent PAdES profiles, policy and timestamp checks using pyHanko as writer."""
import argparse
import datetime
import hashlib
import io
import json
from importlib.metadata import version
from itertools import product
from pathlib import Path
import subprocess
import tempfile

from pyhanko.pdf_utils.generic import StreamObject
from pyhanko.pdf_utils.writer import PdfFileWriter, PageObject
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.sign import signers
from pyhanko.sign.fields import SigSeedSubFilter
from pyhanko.sign.ades.api import CAdESSignedAttrSpec
from pyhanko.sign.ades import cades_asn1 as cades
from pyhanko.sign.timestamps import DummyTimeStamper
from pyhanko_certvalidator.registry import SimpleCertificateStore

from timestamp_compare import asn
import test_pdf_trust as pki
from test_pdf import CHECK


def compare():
    root = pki.issue("Offline signing root", 1, ca=True)
    issuer = pki.issue("Offline signing issuer", 2, root, ca=True)
    tsa = pki.issue("Clock", 3, issuer, rsa_key=True, eku=pki.TSA)
    author = pki.issue("Local signer", 4, issuer, eku=pki.DOC)
    cert, key = asn(author)
    signer = signers.SimpleSigner(signing_cert=cert, signing_key=key, cert_registry=SimpleCertificateStore())
    fingerprint = hashlib.sha256(cert.dump()).hexdigest()
    digest = hashlib.sha256(b"Local laboratory signature rules version 1\n").digest()
    policy = cades.SignaturePolicyIdentifier(name="signature_policy_id",value=dict(sig_policy_id="1.2.3.8",
        sig_policy_hash=dict(digest_algorithm=dict(algorithm="sha256"), digest=digest)))
    decision = cades.CommitmentTypeIndication(dict(commitment_type_id="1.2.3.10"))
    cases = []
    with tempfile.TemporaryDirectory() as work:
        source = Path(work)/"signed.pdf"
        local = Path(work)/"policy.json"
        arguments = ["--at", pki.AT.isoformat(), "--allow-legacy", "true"]
        for flag, encoded in [("--root", root[0].public_bytes(pki.DER)),
                              ("--intermediate", issuer[0].public_bytes(pki.DER)),
                              ("--crl", pki.crl(root)), ("--crl", pki.crl(issuer))]:
            target = Path(work)/str(len(arguments))
            target.write_bytes(encoded)
            arguments.extend([flag,target])

        def check(rc, *args):
            run = subprocess.run([*CHECK,"trust",source,*arguments,*args],capture_output=True,timeout=30)
            if not run.stdout:
                raise RuntimeError(run.stderr[:250])
            result, = json.loads(run.stdout)
            signature = result["Signature"]
            profile = signature["Pades"]
            if run.returncode != rc or signature["Integrity"] != "Match" or result["Chain"] != "Valid" or \
                    result["Revocation"] != "NotListed" or not signature["CoversCurrentFile"] or \
                    profile["Findings"] or profile["Limitations"]:
                raise ValueError(len(cases),run.returncode,signature["Integrity"],result["Findings"],profile)
            return result, profile

        for stream, md, explicit, stamp in product((False,True),("sha256","sha384","sha512"),(False,True),(False,True)):
            writer = PdfFileWriter(stream_xrefs=stream)
            writer.output_version = (2,0)
            content = writer.add_object(StreamObject(stream_data=b"0 g 0 0 20 20 re f"))
            writer.insert_page(PageObject(contents=content, media_box=(0,0,120,90)))
            original = io.BytesIO()
            writer.write(original)
            attrs = CAdESSignedAttrSpec(commitment_type=decision if explicit else None,timestamp_content=stamp,
                                        signature_policy_identifier=policy if explicit else None)
            meta = signers.PdfSignatureMetadata("Author",md_algorithm=md,subfilter=SigSeedSubFilter.PADES,
                                                  cades_signed_attr_spec=attrs)
            clock = DummyTimeStamper(*asn(tsa),fixed_dt=pki.AT-datetime.timedelta(minutes=12)) if stamp else None
            data = signers.sign_pdf(IncrementalPdfFileWriter(original),meta,signer,timestamper=clock,
                                    bytes_reserved=32768).getvalue()
            source.write_bytes(data)
            row, profile = check(3 if explicit else 0)
            if explicit:
                assert row["PolicyStatus"] == "NotChecked" and profile["CommitmentType"] == "1.2.3.10"
                assert profile["Policy"]["Id"] == "1.2.3.8" and profile["Policy"]["DigestHex"] == digest.hex().upper()
                local.write_text(json.dumps(dict(Id="1.2.3.8",DigestAlgorithm="SHA256",DigestHex=digest.hex(),
                    Signers=[fingerprint],Digests=[md.upper()],Commitments=["1.2.3.10"],
                    RequireContentTimestamp=stamp,RequireSignatureTimestamp=stamp)))
                row, profile = check(0,"--pades-policy",local)
            assert profile["Profile"] == ("PAdES-E-EPES" if explicit else "PAdES-E-BES")
            assert row["PolicyStatus"] == "Satisfied" and row["HasVerifiedTimestamp"] == stamp
            if stamp:
                assert row["ContentTimestamp"]["Chain"] == "Valid" and row["ContentTimestamp"]["Revocation"] == "NotListed"
                assert row["ContentTimestamp"]["Signature"]["ImprintMatches"]
            else:
                assert row["ContentTimestamp"] is None
            cases.append(dict(stream=stream,digest=md,profile=profile["Profile"],stamped=stamp,policy=row["PolicyStatus"]))
    return dict(pyhanko=version("pyhanko"),cases=cases)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path,required=True)
    output = cli.parse_args().out
    results = compare()
    output.write_text(json.dumps(results,indent=2)+"\n")
    print("Paired PAdES checks passed",len(results["cases"]))
