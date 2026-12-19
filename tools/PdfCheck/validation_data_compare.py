"""Cross-reader checks on newly written stores, references, approvals and timestamps."""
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
from pyhanko.sign.validation.dss import DocumentSecurityStore
from pyhanko.sign.validation.settings import KeyUsageConstraints

from test_pdf_trust import AT
from test_signature_writing import blank, packed_blank, CADES
from test_validation_data_writing import StoreFixtures
from timestamp_compare import asn


class Oracle(StoreFixtures, unittest.TestCase):
    def compare(self):
        cases = []
        logging.getLogger("pyhanko").setLevel(logging.CRITICAL)
        for packed, index in product((False, True), repeat=2):
            data = packed_blank(True) if packed else blank()
            signed = self.sign(data, kind=CADES, CertificationLevel=1)
            once = self.update(signed, stamp="clock", vri=index)
            twice = self.update(once, stamp="second", instant=b"20261217064000Z", vri=index)
            for raw, count in [(once, 2), (twice, 3)]:
                reader = PdfFileReader(io.BytesIO(raw))
                store = DocumentSecurityStore.read_dss(reader)
                self.assertEqual(len(store.certs), count)
                self.assertEqual(len(store.crls), 2)
                self.assertEqual(len(reader.embedded_signatures), count)
                expected = {store.sig_content_identifier(sig.pkcs7_content)
                            for sig in reader.embedded_signatures[:-1]} if index else set()
                self.assertEqual(set(store.vri_entries), expected)
                for pos, sig in enumerate(reader.embedded_signatures, start=1):
                    context = store.as_validation_context(dict(trust_roots=[asn(self.root)[0]],
                        moment=AT, allow_fetching=False, revocation_mode="require"))
                    if pos == 1:
                        status = validate_pdf_signature(sig, signer_validation_context=context,
                            key_usage_settings=KeyUsageConstraints(key_usage={"digital_signature"}), skip_diff=True)
                    else:
                        status = validate_pdf_timestamp(sig, validation_context=context, skip_diff=True)
                    self.assertTrue(status.valid and status.intact and status.trusted, status.summary())
                    self.assertEqual(status.coverage.name, "ENTIRE_FILE" if pos == count else "ENTIRE_REVISION")
                    cases.append(dict(stream=packed, vri=index, seals=count-1, position=pos,
                                      coverage=status.coverage.name, trusted=status.trusted))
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
    print(len(result["cases"]), "DSS, coverage and trust checks passed")
