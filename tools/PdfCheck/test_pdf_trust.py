"""Offline certificate path, TSA and direct CRL fixtures. No persistent keys or store changes."""
import datetime
import hashlib
import json
import subprocess
import unittest

from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import ec, rsa
from cryptography.hazmat.primitives.serialization import pkcs7

import test_pdf as core
import test_document as doc
from test_timestamp import der, seq, oid, integer


AT = datetime.datetime(2026, 12, 17, 7, tzinfo=datetime.timezone.utc)
DAY = datetime.timedelta(days=1)
DER = serialization.Encoding.DER
PEM = serialization.Encoding.PEM
DOC = x509.ObjectIdentifier("1.3.6.1.5.5.7.3.36")
TSA = x509.ExtendedKeyUsageOID.TIME_STAMPING


def issue(name, serial, parent=None, *, ca=False, eku=None, signing=True, crl_sign=True, rsa_key=False):
    key = rsa.generate_private_key(65537, 2048) if rsa_key else ec.generate_private_key(ec.SECP256R1())
    subject = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, name)])
    issuer, signer = (parent[0].subject, parent[1]) if parent else (subject, key)
    builder = (x509.CertificateBuilder().subject_name(subject).issuer_name(issuer)
               .serial_number(serial).public_key(key.public_key())
               .not_valid_before(AT - 10 * DAY).not_valid_after(AT + (30 if ca else 1) * DAY)
               .add_extension(x509.BasicConstraints(ca=ca, path_length=None), True)
               .add_extension(x509.SubjectKeyIdentifier.from_public_key(key.public_key()), False)
               .add_extension(x509.AuthorityKeyIdentifier.from_issuer_public_key(signer.public_key()), False)
               .add_extension(x509.KeyUsage(signing and not ca, False, not signing, False, False,
                                             ca, ca and crl_sign, False, False), True))
    if eku:
        builder = builder.add_extension(x509.ExtendedKeyUsage([eku]), True)
    return builder.sign(signer, hashes.SHA256()), key


def crl(issuer, serial=None, *, number=1, shift=0, delta=False, key=None, expired=False):
    cert, signer = issuer
    builder = (x509.CertificateRevocationListBuilder().issuer_name(cert.subject)
               .last_update(AT - DAY + datetime.timedelta(hours=shift))
               .next_update(AT if expired else AT + DAY)
               .add_extension(x509.AuthorityKeyIdentifier.from_issuer_public_key(signer.public_key()), False)
               .add_extension(x509.CRLNumber(number), False))
    if serial:
        item = (x509.RevokedCertificateBuilder().serial_number(serial)
                .revocation_date(AT - 2 * DAY).add_extension(x509.CRLReason(x509.ReasonFlags.key_compromise), False)
                .build())
        builder = builder.add_revoked_certificate(item)
    if delta:
        builder = builder.add_extension(x509.DeltaCRLIndicator(0), True)
    return builder.sign(key or signer, hashes.SHA256()).public_bytes(DER)


def signed(signer, extras=(), timestamp=False, ids=(), policy=False):
    cert, key = signer
    gap = b"<" + b"0" * 16384 + b">"
    placeholder = b"0 0000000000 0000000000 0000000000"
    kind = b"/Type /DocTimeStamp /SubFilter /ETSI.RFC3161" if timestamp else b"/Type /Sig /SubFilter /adbe.pkcs7.detached"
    data = core.pdf(extra={1: doc.catalog(b"/AcroForm << /Fields [5 0 R] >>"),
                           5: b"<< /T (approval) /FT /Sig /V 6 0 R >>",
                           6: b"<< /Filter /Adobe.PPKLite " + kind + b" /ByteRange [" + placeholder + b"] /Contents " + gap + b" >>"})
    before, after = data.split(gap)
    before = before.replace(placeholder, b"0 %010d %010d %010d" % (len(before), len(before) + len(gap), len(after)))
    covered = before + after
    if not timestamp:
        builder = pkcs7.PKCS7SignatureBuilder().set_data(covered).add_signer(cert, key, hashes.SHA256())
        for extra in extras:
            builder = builder.add_certificate(extra[0])
        value = builder.sign(DER, [pkcs7.PKCS7Options.Binary, pkcs7.PKCS7Options.DetachedSignature])
    else:
        def digest(data):
            return der(4, hashlib.sha256(data).digest())
        content_type = oid("2a864886f70d0109100104")
        algorithm = seq(oid("608648016503040201"))
        token = seq(integer(1), oid("2a0304"), seq(algorithm, digest(covered)),
                    integer(12), der(24, b"20261217061000Z"))
        bindings = seq(*(seq(digest(c.public_bytes(DER))) for c, _ in (signer, *ids)))
        attrs = der(0x31, *sorted([
            seq(oid("2a864886f70d010904"), der(0x31, digest(token))),
            seq(oid("2a864886f70d010903"), der(0x31, content_type)),
            seq(oid("2a864886f70d010910022f"), der(0x31, seq(bindings, seq(seq(oid("2a0304"))) if policy else b"")))]))
        signature = key.sign(attrs, ec.ECDSA(hashes.SHA256()))
        ski = x509.SubjectKeyIdentifier.from_public_key(key.public_key()).digest
        info = seq(integer(3), der(0x80, ski), algorithm, b"\xa0" + attrs[1:], seq(oid("2a8648ce3d040302")), der(4, signature))
        certificates = sorted(c.public_bytes(DER) for c, _ in (signer, *extras))
        signed_data = seq(integer(3), der(0x31, algorithm), seq(content_type, der(0xa0, der(4, token))),
                          der(0xa0, *certificates), der(0x31, info))
        value = seq(oid("2a864886f70d010702"), der(0xa0, signed_data))
    assert 2 * len(value) <= 16384
    return before + b"<" + value.hex().encode().ljust(16384, b"0") + b">" + after


class TestPdfTrust(unittest.TestCase):
    setUp = core.TestImport.setUp

    @classmethod
    def setUpClass(cls):
        cls.root = issue("Test issuer", 1, ca=True, rsa_key=True)
        cls.issuer = issue("Intermediate", 0x80, cls.root, ca=True)
        cls.leaf = issue("Document signer", 0x81, cls.issuer, eku=DOC)
        cls.tsa = issue("Time stamper", 0x82, cls.issuer, eku=TSA)
        cls.document = signed(cls.leaf, [cls.issuer, cls.root])
        cls.root_crl, cls.issuer_crl = crl(cls.root), crl(cls.issuer)

    def verify(self, data, roots=None, intermediates=(), crls=(), at=AT.isoformat(), code=0):
        self.source.write_bytes(data)
        cmd = [*core.CHECK, "trust", self.source, "--at", at]
        for role, files in [("--root", [self.root] if roots is None else roots),
                            ("--intermediate", intermediates), ("--crl", crls)]:
            for index, value in enumerate(files):
                path = self.out / (role + str(index))
                path.write_bytes(value if role == "--crl" else value[0].public_bytes(PEM if role == "--root" else DER))
                cmd.extend([role, path])
        result = subprocess.run(cmd, capture_output=True, timeout=30)
        self.assertEqual(result.returncode, code, result.stderr or result.stdout)
        if code == 2:
            return
        records = json.loads(result.stdout)
        if records:
            self.assertEqual(len(records), 1)
            return records[0]

    def test_explicit_anchor_and_embedded_intermediate(self):
        record = self.verify(self.document)
        self.assertEqual(record["Signature"]["Integrity"], "Match")
        self.assertEqual((record["Chain"], record["Revocation"]), ("Valid", "NotChecked"))
        self.assertEqual([x["Source"] for x in record["Path"]], ["Embedded", "Embedded", "Anchor"])
        self.assertEqual(record["Path"][0]["Sha256"], record["Signature"]["CertificateSha256"])
        self.assertEqual(record["Path"][-1]["Sha256"], self.root[0].fingerprint(hashes.SHA256()).hex().upper())

    def test_caller_supplied_intermediate_and_multiple_roots(self):
        data = signed(self.leaf)
        self.assertEqual(self.verify(data, code=1)["Chain"], "Invalid")
        other = issue("Other", 7, ca=True)
        record = self.verify(data, [other, self.root], [self.issuer])
        self.assertEqual(record["Path"][1]["Source"], "Supplied")
        self.assertEqual(record["Chain"], "Valid")

    def test_embedded_root_does_not_confer_trust(self):
        other = issue("Test issuer", 1, ca=True)
        record = self.verify(self.document, [other], code=1)
        self.assertEqual(record["Signature"]["Integrity"], "Match")
        self.assertEqual(record["Chain"], "Invalid")
        self.assertTrue(record["Findings"])

    def test_invalid_inputs_and_unsigned_document(self):
        self.verify(self.document, [], code=2)
        self.verify(self.document, [self.leaf], code=2)
        self.verify(self.document, at="2026-12-17T07:00:00", code=2)
        self.assertIsNone(self.verify(core.pdf(), code=3))

    def test_integrity_failure_and_later_update(self):
        changed = self.document.replace(core.RED, core.RED.replace(b"1 0 0", b"0 1 0"))
        record = self.verify(changed, code=1)
        self.assertEqual((record["Signature"]["Integrity"], record["Chain"]), ("Mismatch", "NotChecked"))
        self.assertFalse(record["Path"])
        record = self.verify(self.document + b"\n% further update\n")
        self.assertFalse(record["Signature"]["CoversCurrentFile"])
        self.assertEqual(record["Chain"], "Valid")

    def test_verification_time_is_explicit_and_never_taken_from_tsa(self):
        data = signed(self.tsa, [self.issuer], timestamp=True)
        record = self.verify(data, at="2026-12-17T08:00:00+01:00")
        self.assertEqual(record["Chain"], "Valid")
        self.assertEqual(datetime.datetime.fromisoformat(record["VerificationTimeUtc"]), AT)
        self.assertNotEqual(record["Signature"]["TimestampUtc"], record["VerificationTimeUtc"])
        for instant in ["2026-12-01T10:00:00Z", "2026-12-19T10:00:00Z"]:
            record = self.verify(data, at=instant, code=1)
            self.assertEqual(record["Signature"]["Integrity"], "Match")
            self.assertIn("NotTimeValid", record["Findings"])

    def test_key_usage_and_extended_key_usage(self):
        for options, reason in [({"signing": False}, "NotValidForSigning"),
                                ({"eku": x509.ExtendedKeyUsageOID.SERVER_AUTH}, "ExtendedKeyUsageMismatch"),
                                ({"ca": True}, "SignerIsCA")]:
            leaf = issue("Wrong usage", 20, self.issuer, **options)
            record = self.verify(signed(leaf, [self.issuer]), code=1)
            self.assertEqual(record["Signature"]["Integrity"], "Match")
            self.assertIn(reason, record["Findings"])
        unrestricted = issue("No EKU", 21, self.issuer)
        self.assertEqual(self.verify(signed(unrestricted, [self.issuer]))["Chain"], "Valid")

    def test_ess_path_constraints_and_unsupported_policies(self):
        data = signed(self.tsa, [self.issuer], timestamp=True, ids=[self.issuer, self.root])
        self.assertEqual(self.verify(data)["Chain"], "Valid")
        data = signed(self.tsa, [self.issuer], timestamp=True, ids=[self.leaf, self.root])
        record = self.verify(data, code=1)
        self.assertEqual(record["Signature"]["Integrity"], "Match")
        self.assertIn("EssPathMismatch", record["Findings"])
        data = signed(self.tsa, [self.issuer], timestamp=True, policy=True)
        self.assertEqual(self.verify(data, code=3)["Chain"], "Unsupported")

    def test_direct_crls_cover_leaf_and_intermediate(self):
        record = self.verify(self.document, crls=[self.root_crl, self.issuer_crl])
        self.assertEqual(record["Revocation"], "NotListed")
        self.assertEqual([x["Revocation"] for x in record["Path"]], ["NotListed", "NotListed", "NotChecked"])
        self.assertEqual(record["Path"][0]["CrlSha256"], hashlib.sha256(self.issuer_crl).hexdigest().upper())
        for index, lists in [(0, [crl(self.issuer, 0x81)]), (1, [self.issuer_crl, crl(self.root, 0x80)])]:
            record = self.verify(self.document, crls=lists, code=1)
            self.assertEqual(record["Chain"], "Valid")
            self.assertEqual(record["Revocation"], "Revoked")
            self.assertEqual(record["Path"][index]["Revocation"], "Revoked")

    def test_crl_freshness_issuer_scope_signature_and_complete_coverage(self):
        for lists in [[self.root_crl], [self.issuer_crl], [self.root_crl, crl(self.issuer, expired=True)],
                      [self.root_crl, crl(self.issuer, key=self.leaf[1])], [self.root_crl, crl(self.issuer, delta=True)],
                      [self.root_crl, b"\x30\x01\x00"], [self.root_crl, self.issuer_crl, crl(self.issuer, 0x81)]]:
            record = self.verify(self.document, crls=lists, code=3)
            self.assertEqual(record["Chain"], "Valid")
            self.assertEqual(record["Revocation"], "Unknown")

    def test_newest_complete_crl_wins_independent_of_order(self):
        latest = crl(self.issuer, 0x81, number=2, shift=1)
        for lists in [[latest, self.issuer_crl], [self.issuer_crl, latest]]:
            record = self.verify(self.document, crls=[self.root_crl, *lists], code=1)
            self.assertEqual(record["Revocation"], "Revoked")
            self.assertEqual(record["Path"][0]["CrlSha256"], hashlib.sha256(latest).hexdigest().upper())


if __name__ == "__main__":
    unittest.main()
