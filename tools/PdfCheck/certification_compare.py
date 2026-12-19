"""Independent certification, approval and modification analysis with pyHanko."""
import argparse
import io
import json
import logging
from importlib.metadata import version
from pathlib import Path
import subprocess
import tempfile
from itertools import product

from pyhanko.pdf_utils.writer import PdfFileWriter, PageObject
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.pdf_utils.generic import StreamObject, NameObject, NumberObject
from pyhanko.sign import signers
from pyhanko.sign.fields import MDPPerm, SigFieldSpec, append_signature_field
from pyhanko.sign.diff_analysis import DEFAULT_DIFF_POLICY, SuspiciousModification
from pyhanko_certvalidator.registry import SimpleCertificateStore

from timestamp_compare import asn
import test_pdf_trust as pki
from test_pdf import CHECK


def compare():
    root = pki.issue("Offline example root", 1, ca=True)
    author = pki.issue("Certification", 2, root, rsa_key=True, eku=pki.DOC)
    cert, key = asn(author)
    signer = signers.SimpleSigner(signing_cert=cert, signing_key=key, cert_registry=SimpleCertificateStore())
    cases = []
    logging.getLogger("pyhanko").setLevel(logging.CRITICAL)
    with tempfile.TemporaryDirectory() as work:
        source = Path(work) / "certification.pdf"
        for edition, stream in product(((1, 7), (2, 0)), (False, True)):
            writer = PdfFileWriter(stream_xrefs=stream)
            writer.output_version = edition
            content = writer.add_object(StreamObject(stream_data=b"0 g 0 0 20 20 re f"))
            writer.insert_page(PageObject(contents=content, media_box=(0, 0, 120, 90)))
            for name in ("Author", "Approval"):
                append_signature_field(writer, SigFieldSpec(name))
            original = io.BytesIO()
            writer.write(original)

            def write(data, meta):
                w = IncrementalPdfFileWriter(io.BytesIO(data))
                return signers.sign_pdf(w, meta, signer, existing_fields_only=True, bytes_reserved=16384).getvalue()

            for permission in MDPPerm:
                meta = signers.PdfSignatureMetadata("Author", md_algorithm="sha256", certify=True,
                                                    docmdp_permissions=permission)
                signed = write(original.getvalue(), meta)
                data = [("original", signed)]
                if permission != MDPPerm.NO_CHANGES:
                    data.append(("approve", write(signed, signers.PdfSignatureMetadata("Approval"))))
                modification = IncrementalPdfFileWriter(io.BytesIO(signed))
                page, _ = modification.find_page_for_modification(0)
                page.get_object()[NameObject("/Rotate")] = NumberObject(90)
                modification.mark_update(page)
                rotated = io.BytesIO()
                modification.write(rotated)
                data.append(("rotate", rotated.getvalue()))
                for operation, raw in data:
                    source.write_bytes(raw)
                    reader = PdfFileReader(io.BytesIO(raw))
                    if reader.input_version != edition:
                        raise AssertionError((reader.input_version, edition))
                    result = DEFAULT_DIFF_POLICY.review_file(reader, reader.embedded_signatures[0].signed_revision,
                                                             doc_mdp=permission)
                    denied = isinstance(result, SuspiciousModification)
                    level = "OTHER" if denied else result.modification_level.name
                    denied |= level == "FORM_FILLING" and permission == MDPPerm.NO_CHANGES
                    expected = "Forbidden" if denied else "Unchanged" if operation == "original" else "Permitted"
                    cli = subprocess.run([*CHECK, "changes", source], capture_output=True, timeout=30)
                    if not cli.stdout:
                        raise RuntimeError(cli.stderr[:180])
                    report = json.loads(cli.stdout)
                    # PDF 2.0 EC3 #117 permits the omitted SigRef digest.
                    # Compare the classification and the full history status.
                    observed = ("Forbidden" if any(not c["Permitted"] for c in report["Changes"])
                                else "Permitted" if report["Changes"] else "Unchanged")
                    cases.append(dict(edition="%d.%d" % edition, stream=stream, permission=permission.value,
                                      operation=operation, status=report["Status"], required=expected,
                                      expectedIssues=[],
                                      reference=level, expected=expected, observed=observed,
                                      differences=[c["Kind"] for c in report["Changes"]], issues=report["Findings"]))
    return dict(pyhanko=version("pyhanko"), cases=cases)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out", type=Path, required=True)
    path = cli.parse_args().out
    results = compare()
    path.write_text(json.dumps(results, indent=2) + "\n", encoding="utf-8")
    failures = [r for r in results["cases"] if r["observed"] != r["expected"] or
                r["issues"] != r["expectedIssues"] or r["status"] != r["required"]]
    print(len(results["cases"]), "checks,", len(failures), "differences", failures[:2])
    raise SystemExit(int(bool(failures)))
