"""Independent CMS timestamps and document renewals with pyHanko's local test TSA."""
import argparse
import datetime
import io
import json
from importlib.metadata import version
from pathlib import Path
import subprocess
import tempfile

from asn1crypto import keys, x509
from cryptography.hazmat.primitives import serialization
from pyhanko.pdf_utils.writer import PdfFileWriter, PageObject
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.sign import signers
from pyhanko.sign.timestamps import DummyTimeStamper
from pyhanko_certvalidator.registry import SimpleCertificateStore

import test_pdf_trust as pki
from test_pdf import CHECK


def asn(pair):
    return (x509.Certificate.load(pair[0].public_bytes(pki.DER)),
            keys.PrivateKeyInfo.load(pair[1].private_bytes(pki.DER, serialization.PrivateFormat.PKCS8,
                                                          serialization.NoEncryption())))


def compare():
    root = pki.issue("Test root", 1, ca=True)
    issuer = pki.issue("Test issuer", 2, root, ca=True)
    tsa = pki.issue("Offline time", 3, issuer, rsa_key=True, eku=pki.TSA)
    author = pki.issue("Test signer", 4, issuer, eku=pki.DOC)
    cert, key = asn(author)
    signer = signers.SimpleSigner(signing_cert=cert, signing_key=key, cert_registry=SimpleCertificateStore())

    def clock(minutes):
        return DummyTimeStamper(*asn(tsa), fixed_dt=pki.AT - datetime.timedelta(minutes=minutes))

    cases = []
    with tempfile.TemporaryDirectory() as work:
        source = Path(work) / "renewed.pdf"
        arguments = ["--at", pki.AT.isoformat(), "--allow-legacy", "true", "--archive", "true"]
        for flag, encoded in [("--root", root[0].public_bytes(pki.DER)),
                              ("--intermediate", issuer[0].public_bytes(pki.DER)),
                              ("--crl", pki.crl(root)), ("--crl", pki.crl(issuer))]:
            target = Path(work) / str(len(arguments))
            target.write_bytes(encoded)
            arguments.extend([flag, target])
        for stream in (False, True):
            for digest in ("sha256", "sha384", "sha512"):
                writer = PdfFileWriter(stream_xrefs=stream)
                from pyhanko.pdf_utils.generic import StreamObject
                content = writer.add_object(StreamObject(stream_data=b"0 g 0 0 20 20 re f"))
                writer.insert_page(PageObject(contents=content, media_box=(0, 0, 120, 90)))
                initial = io.BytesIO()
                writer.write(initial)
                meta = signers.PdfSignatureMetadata("Author", md_algorithm="sha256")
                signed = signers.sign_pdf(IncrementalPdfFileWriter(initial), meta, signer, timestamper=clock(50),
                                          bytes_reserved=16384)
                for minutes in (40, 20):
                    signed.seek(0)
                    signed = signers.PdfTimeStamper(clock(minutes)).timestamp_pdf(IncrementalPdfFileWriter(signed),
                                                                                  digest, bytes_reserved=16384)
                source.write_bytes(signed.getvalue())
                result = subprocess.run([*CHECK, "trust", source, *arguments], capture_output=True, timeout=30)
                if not result.stdout:
                    raise RuntimeError(result.stderr[:220])
                report = json.loads(result.stdout)
                rows = report["Signatures"]
                observed = [r["Status"] for r in rows]
                if (result.returncode or observed != ["Verified"]*3 or not rows[0]["Verification"]["HasVerifiedTimestamp"]
                        or [r["TimestampRevision"] for r in rows] != [3, 4, None]):
                    raise ValueError(report["Status"], observed,
                                     [(r["Findings"], r["Verification"]["Findings"]) for r in rows])
                cases.append(dict(stream=stream, digest=digest, status=report["Status"], generations=len(rows),
                                  revisions=report["RevisionCount"]))
    return dict(pyhanko=version("pyhanko"), cases=cases)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out", type=Path, required=True)
    file = cli.parse_args().out
    results = compare()
    file.write_text(json.dumps(results, indent=2) + "\n", encoding="utf-8")
    print(results)
