"""Independent PDF MAC interoperability. Install pyHanko in a separate test environment."""
import argparse
import datetime
import io
import json
import os
from pathlib import Path
import subprocess
import tempfile
from importlib.metadata import version

from asn1crypto import keys, x509 as asnx509
from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import ec
from pyhanko.pdf_utils import generic
from pyhanko.pdf_utils.crypt import pdfmac
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import PdfFileWriter, PageObject
from pyhanko.sign import signers
from pyhanko_certvalidator.registry import SimpleCertificateStore

from test_pdf import CHECK


def source(stream, gcm):
    writer = PdfFileWriter(stream_xrefs=stream)
    content = writer.add_object(generic.StreamObject(stream_data=b"1 0 0 rg 0 0 120 90 re f"))
    writer.insert_page(PageObject(contents=content, media_box=(0, 0, 120, 90)))
    writer.encrypt("owner", "reader", pdf_mac=True, use_gcm=gcm)
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue()


def signed(data):
    key = ec.generate_private_key(ec.SECP256R1())
    name = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, "Test PDF signature")])
    now = datetime.datetime.now(datetime.timezone.utc)
    cert = (x509.CertificateBuilder().subject_name(name).issuer_name(name).public_key(key.public_key())
            .serial_number(8172).not_valid_before(now).not_valid_after(now + datetime.timedelta(hours=1))
            .sign(key, hashes.SHA256()))
    der = serialization.Encoding.DER
    signer = signers.SimpleSigner(
        signing_cert=asnx509.Certificate.load(cert.public_bytes(der)),
        signing_key=keys.PrivateKeyInfo.load(key.private_bytes(der, serialization.PrivateFormat.PKCS8,
                                                              serialization.NoEncryption())),
        cert_registry=SimpleCertificateStore())
    writer = IncrementalPdfFileWriter(io.BytesIO(data))
    writer.encrypt("owner")
    meta = signers.PdfSignatureMetadata("Signature", md_algorithm="sha256")
    return signers.sign_pdf(writer, meta, signer, bytes_reserved=8192).getvalue()


def run(command, path, *args):
    result = subprocess.run([*CHECK, command, path, *args], env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"),
                            capture_output=True, timeout=30)
    if result.returncode and command != "validate":
        raise RuntimeError(result.stderr[:240])
    return json.loads(result.stdout) if result.stdout else None


def verify(path, expected, angle=0):
    reader = PdfFileReader(io.BytesIO(path.read_bytes()))
    reader.decrypt("reader")
    pdfmac.validate_pdf_mac(reader)
    page = reader.root["/Pages"]["/Kids"][0].get_object()
    if reader.total_revisions != expected or page.get("/Rotate", 0) != angle:
        raise ValueError("Unexpected revision chain or page rotation")
    result = run("inspect", path)
    if result["DocumentIntegrity"]["RevisionsVerified"] != expected:
        raise ValueError("Incomplete PDF MAC verification")
    return result


def compare():
    cases = []
    with tempfile.TemporaryDirectory() as work:
        for stream in (False, True):
            for gcm in (False, True):
                data = source(stream, gcm)
                original = Path(work) / "original.pdf"
                original.write_bytes(data)
                if verify(original, 1)["DocumentIntegrity"]["Location"] != "Standalone":
                    raise ValueError("Expected standalone MAC")
                initial = run("validate", original)
                if not initial["Completed"] or initial["Outcome"] != "NoViolationsDetected":
                    raise ValueError("Unexpected source diagnostics")
                path = Path(work) / "signed.pdf"
                path.write_bytes(signed(data))
                report = verify(path, 2)
                if (report["DocumentIntegrity"]["Location"] != "AttachedToSig"
                        or report["Signatures"][0]["Integrity"] != "Match"):
                    raise ValueError("Attached MAC or independent signature mismatch")
                diagnostics = sorted(set(i["Code"] for i in run("validate", path)["Issues"]))
                path = original
                for index in (1, 2):
                    target = Path(work) / f"rotated-{stream}-{gcm}-{index}.pdf"
                    run("rotate", path, target, "1", str(90*index))
                    if not target.read_bytes().startswith(path.read_bytes()):
                        raise ValueError("Changed original prefix")
                    verify(target, index+1, 90*index)
                    path = target
                cases.append(dict(stream=stream, gcm=gcm, standalone=True, attached=True,
                                  signature=True, updates=2, separateSignedFileIssues=diagnostics))
    return dict(pyhanko=version("pyhanko"), cases=cases)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out", type=Path, required=True)
    file = cli.parse_args().out
    measurements = compare()
    file.write_text(json.dumps(measurements, indent=2) + "\n", encoding="utf-8")
    print(measurements)

