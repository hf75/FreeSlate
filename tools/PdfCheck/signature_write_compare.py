"""Independently verify newly signed revisions in an offline pyHanko reader."""
import argparse
import io
import json
import logging
from importlib.metadata import version
from itertools import product
from pathlib import Path
import unittest

from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.sign.validation import validate_pdf_signature, validate_pdf_timestamp
from pyhanko_certvalidator import ValidationContext

from test_pdf_trust import AT
from test_signature_writing import ProviderFixtures, blank, packed_blank, DETACHED, CADES, TSA
from timestamp_compare import asn


class Oracle(ProviderFixtures, unittest.TestCase):
    def compare(self):
        cases = []
        logging.getLogger("pyhanko").setLevel(logging.CRITICAL)
        for modern, packed in product((False, True), repeat=2):
            data = packed_blank(modern) if packed else blank(modern)
            certified = self.sign(data, CertificationLevel=2)
            approved = self.sign(certified, "second", CADES if modern else DETACHED)
            for raw, step in [(certified, 1), (approved, 2)] + (
                    [(self.sign(approved, "clock", TSA), 3)] if modern else []):
                reader = PdfFileReader(io.BytesIO(raw))
                self.assertEqual(reader.input_version, (2, 0) if modern else (1, 7))
                self.assertEqual(len(reader.embedded_signatures), step)
                for number, sig in enumerate(reader.embedded_signatures, start=1):
                    context = ValidationContext(trust_roots=[asn(self.root)[0]], other_certs=[asn(self.issuer)[0]],
                                                moment=AT, allow_fetching=False)
                    if number == 3:
                        status = validate_pdf_timestamp(sig, validation_context=context, skip_diff=True)
                    else:
                        status = validate_pdf_signature(sig, signer_validation_context=context, skip_diff=True)
                    self.assertTrue(status.valid and status.intact, status.summary())
                    self.assertEqual(status.coverage.name, "ENTIRE_FILE" if number == step else "ENTIRE_REVISION")
                    cases.append(dict(edition="2.0" if modern else "1.7", stream=packed, save=step,
                                      index=number, valid=status.valid, intact=status.intact,
                                      coverage=status.coverage.name))
        return dict(pyhanko=version("pyhanko"), cases=cases)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    target = parser.parse_args().out
    Oracle.setUpClass()
    fixture = Oracle()
    fixture.setUp()
    try:
        result = fixture.compare()
    finally:
        fixture.doCleanups()
    target.write_text(json.dumps(result, indent=2) + "\n", encoding="utf-8")
    print(len(result["cases"]), "CMS and coverage checks passed")
