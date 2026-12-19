"""DSS and VRI use independent object identities and incremental offsets."""
import hashlib
import re
import unittest

import test_pdf as core
import test_document as doc
import test_pdf_trust as pki
import test_validation as checks
import test_ocsp as responses
from test_timestamp import der, seq, oid
from test_timestamp_policy import OfflineTrust, ON_TIME
from test_signature_algorithms import wrapper, TSA

EMBEDDED = ("--embedded-evidence", "true")


def append(previous, entries, *, root=1):
    previous_xref = int(previous.rsplit(b"startxref", 1)[1].split()[0])
    size = max(int(re.findall(rb"/Size (\d+)", previous)[-1]), max(entries)+1)
    first_id = re.findall(rb"/ID\s*\[\s*(<[^>]+>)", previous)
    ids = b""
    if first_id:
        second = hashlib.sha256(previous).hexdigest()[:32].encode()
        ids = b" /ID [" + first_id[-1] + b"<" + second + b">]"
    body = bytearray(previous + b"\n% signed update\n")
    table = bytearray(b"xref\n")
    for number, item in sorted(entries.items()):
        table.extend(b"%d 1\n%010d 00000 n \n" % (number, len(body)))
        body.extend(b"%d 0 obj\n" % number + item + b"\nendobj\n")
    offset = len(body)
    body.extend(table)
    body.extend(b"trailer\n<< /Size %d /Prev %d /Root %d 0 R" % (size, previous_xref, root) + ids)
    body.extend(b" >>\nstartxref\n%d\n%%%%EOF\n" % offset)
    return bytes(body)


def reference_key(data):
    contents = re.findall(rb"/Contents <([a-fA-F0-9]+)>", data)[-1]
    return hashlib.sha1(bytes.fromhex(contents.decode())).hexdigest().upper().encode()


def store(data, issuer, root, crl, ocsp, *, key=None, timestamp=None, extra=b"", dss=b"", cert=None):
    key = reference_key(data) if key is None else key
    vri = (b"<< /Type /VRI /Cert [8 0 R] /CRL [10 0 R] /OCSP [11 0 R] /TU (D:20261217070000Z) " +
           (b"/TS 12 0 R " if timestamp else b"") + extra + b" >>")
    entries = {
        1: doc.catalog(b"/AcroForm << /Fields [5 0 R] >> /DSS 7 0 R"),
        7: (b"<< /Type /DSS /Certs [8 0 R 9 0 R] /CRLs [10 0 R] /OCSPs [11 0 R] /VRI << /" +
            key + b" " + vri + b" >> " + dss + b" >>"),
        8: core.stream(cert if cert is not None else issuer[0].public_bytes(pki.DER)),
        9: core.stream(root[0].public_bytes(pki.DER)),
        10: core.stream(crl), 11: core.stream(ocsp)}
    if timestamp:
        entries[12] = core.stream(timestamp)
    return append(data, entries)


class TestDocumentStore(OfflineTrust, unittest.TestCase):
    validate = checks.TestValidation.validate

    def add(self, data, **options):
        return store(data, self.issuer, self.root, self.lists[0],
                     responses.status(self.author, self.issuer), **options)

    def test_dss_inventory_and_explicit_evidence(self):
        original = self.document()
        data = self.add(original)
        self.validate(data)
        key = reference_key(original).decode()
        info = self.inspect(data)["DocumentSecurityStore"]
        self.assertEqual(info["Findings"], [])
        self.assertEqual([(i["Kind"], i["ObjectNumber"], i["Revision"]) for i in info["Items"]],
                         [("Certs", 8, 2), ("Certs", 9, 2), ("CRLs", 10, 2), ("OCSPs", 11, 2)])
        item, = info["References"]
        self.assertEqual((item["Key"], item["SignatureField"], item["Revision"]), (key, "approval", 2))
        self.assertEqual(item["Crls"], [10])
        self.assertEqual(item["Created"], "D:20261217070000Z")
        self.trust(data, code=1, intermediates=[])
        row = self.trust(data, *EMBEDDED, intermediates=[])
        self.assertEqual(row["ValidationReferenceKey"], key)
        self.assertEqual(row["Revocation"], "Good")
        self.assertEqual([x["Source"] for x in row["Path"]], ["Embedded", "DSS", "Anchor"])
        unrelated = pki.issue("Unrelated root", 1, ca=True)
        self.root = unrelated
        self.assertEqual(self.trust(data, *EMBEDDED, intermediates=[], code=1)["Chain"], "Invalid")

    def test_vri_key_membership_and_der_checks(self):
        data = self.document()
        bad = self.add(data, key=reference_key(data).lower())
        self.validate(bad, "VriKey", "VriUnmatched")
        self.assertEqual(self.trust(bad, *EMBEDDED, code=1)["PolicyStatus"], "Rejected")
        good = self.add(data)
        for old, new, code in [(b"/Cert [8 0 R]", b"/Cert [4 0 R]", "VriMembership"),
                               (b"/CRL [10 0 R]", b"/CRL [      ]", "VriArray"),
                               (b"/Certs [8 0 R", b"/Certs [8    ", "DssStream"),
                               (b"/TU (D:20261217", b"/TU (D:20261315", "VriDate"),
                               (b"/Type /DSS", b"/Type /DSX", "DssType"),
                               (b"/Type /VRI", b"/Type /VRX", "VriType")]:
            with self.subTest(code=code):
                self.validate(good.replace(old, new), code)
        self.validate(self.add(data, cert=b"\x30\x01\0"), "DssEvidence")
        changed = good.replace(core.RED, core.RED.replace(b"1 0 0", b"0 1 0"))
        self.validate(changed, "VriInvalidSignature", "SignatureMismatch")

    def test_validation_reference_timestamp_digest(self):
        values = []
        data = self.document(unsigned=lambda sig: values.append(sig) or b"")
        for good in (True, False):
            token = wrapper(self.tsa[1], self.tsa[0], values[0] if good else b"different",
                            "sha256", TSA, time=ON_TIME)
            updated = self.add(data, timestamp=token)
            if good:
                self.validate(updated)
                row = self.trust(updated, *EMBEDDED, crls=self.lists)
                stamp = row["VriTimestamp"]
                self.assertEqual((stamp["Chain"], stamp["Signature"]["Integrity"]), ("Valid", "Match"))
                self.assertFalse(row["HasVerifiedTimestamp"])
            else:
                self.validate(updated, "VriTimestamp")

    def test_cades_archived_revocation_values(self):
        def unsigned(sig):
            basic = responses.status(self.author, self.issuer, bare=True)
            values = seq(der(0xa0, seq(self.lists[0])), der(0xa1, seq(basic)))
            return der(0xa1, seq(oid("2a864886f70d0109100218"), der(0x31, values)))
        data = self.document(unsigned=unsigned)
        self.assertEqual(self.trust(data)["Revocation"], "NotChecked")
        self.assertEqual(self.trust(data, *EMBEDDED)["Revocation"], "Good")
