"""Offline signature timestamp chains, explicit clock and TSA controls."""
import hashlib
import json
import subprocess
import unittest

from cryptography import x509

import test_pdf as core
import test_document as doc
import test_pdf_trust as pki
import test_validation as checks
from test_timestamp import der, seq, oid, integer
from test_signature_algorithms import signed, wrapper, TSA

ON_TIME = b"20261217061000Z"


def timestamp_attribute(tsa, *, damage="", **options):
    def create(signature):
        value = wrapper(tsa[1], tsa[0], signature + (b"!" if damage == "imprint" else b""), "sha256", TSA,
                        time=ON_TIME, **options)
        if damage == "signature":
            value = value[:-1] + bytes([value[-1] ^ 1])
        if damage == "structure":
            value = seq(integer(0))
        return der(0xa1, seq(oid("2a864886f70d010910020e"), der(0x31, value)))
    return create


class OfflineTrust:
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect

    @classmethod
    def setUpClass(cls):
        cls.root = pki.issue("Offline root", 1, ca=True)
        cls.issuer = pki.issue("Offline issuer", 2, cls.root, ca=True)
        cls.author = pki.issue("Document signer", 3, cls.issuer, eku=pki.DOC)
        cls.tsa = pki.issue("Time stamp service", 4, cls.issuer, eku=pki.TSA)
        cls.lists = [pki.crl(cls.root), pki.crl(cls.issuer)]

    def trust(self, data, *args, code=0, crls=(), intermediates=None, ocsp=(), at=pki.AT.isoformat()):
        self.source.write_bytes(data)
        cmd = [*core.CHECK, "trust", self.source, "--at", at, *args]
        if intermediates is None:
            intermediates = [self.issuer]
        for role, files in [("--root", [self.root]), ("--intermediate", intermediates),
                            ("--crl", crls), ("--ocsp", ocsp)]:
            for index, value in enumerate(files):
                path = self.out / (role + str(index))
                path.write_bytes(value if isinstance(value, bytes) else value[0].public_bytes(pki.DER))
                cmd.extend([role, path])
        result = subprocess.run(cmd, capture_output=True, timeout=30)
        self.assertEqual(result.returncode, code, result.stderr or result.stdout)
        if code == 2:
            return None
        row, = json.loads(result.stdout)
        return row

    def document(self, **args):
        return signed(self.author[1], cert=self.author[0], **args)

    def stamp(self, **args):
        args.setdefault("time", ON_TIME)
        return signed(self.tsa[1], cert=self.tsa[0], kind=TSA, **args)


class TestTimestampPolicy(OfflineTrust, unittest.TestCase):
    validate = checks.TestValidation.validate

    def test_signature_timestamp_validation_separates_parent_and_token(self):
        for what, error in (("imprint", "Mismatch"), ("signature", "Mismatch"), ("structure", "Malformed")):
            data = self.document(unsigned=timestamp_attribute(self.tsa, damage=what))
            codes = self.validate(data, "SignatureTimestamp" + error)
            self.assertNotIn("Signature" + error, codes)
        self.assertEqual(self.validate(self.document(unsigned=timestamp_attribute(self.tsa))), {})

    def test_signature_timestamp_binding_and_independent_path(self):
        data = self.document(unsigned=timestamp_attribute(self.tsa))
        row = self.trust(data, "--require-timestamp", "true", crls=self.lists)
        self.assertTrue(row["HasVerifiedTimestamp"])
        child, = row["SignatureTimestamps"]
        self.assertEqual((row["Chain"], child["Chain"], child["Revocation"]), ("Valid", "Valid", "NotListed"))
        tsa = child["Signature"]
        self.assertEqual(tsa["TimestampPolicy"], "1.2.3.4")
        self.assertTrue(tsa["ImprintMatches"])
        self.assertEqual(tsa["Coverage"], "Unavailable")
        self.assertIsNone(row["Signature"]["TimestampPolicy"])
        self.assertFalse(self.trust(data)["HasVerifiedTimestamp"])
        self.assertIn("SignatureTimestampRequired", self.trust(data, "--require-timestamp", "true", code=1)["Findings"])
        self.assertIn("SignatureTimestampRequired", self.trust(self.document(), "--require-timestamp", "true",
                                                             crls=self.lists, code=1)["Findings"])

    def test_unsigned_timestamp_corruption_does_not_change_parent_digest(self):
        for what, error in (("imprint", "Mismatch"), ("signature", "Mismatch"), ("structure", "Malformed")):
            data = self.document(unsigned=timestamp_attribute(self.tsa, damage=what))
            row = self.trust(data, code=1)
            self.assertEqual(row["Signature"]["Integrity"], "Match")
            self.assertEqual(row["SignatureTimestamps"][0]["Signature"]["Integrity"], error)
            self.assertFalse(row["HasVerifiedTimestamp"])
        wrong = pki.issue("Wrong TSA", 5, self.issuer, eku=x509.ExtendedKeyUsageOID.SERVER_AUTH)
        invalid = self.document(unsigned=timestamp_attribute(wrong))
        self.assertEqual(self.trust(invalid, code=3)["SignatureTimestamps"][0]["Chain"], "NotChecked")
        data = self.document(unsigned=timestamp_attribute(self.tsa))
        row = self.trust(data, code=1, crls=[self.lists[0], pki.crl(self.issuer, 4)])
        self.assertEqual(row["Revocation"], "NotListed")
        self.assertEqual(row["SignatureTimestamps"][0]["Revocation"], "Revoked")
        self.assertFalse(row["HasVerifiedTimestamp"])

    def test_tsa_policy_nonce_ordering_and_accuracy(self):
        fields = seq(integer(1), der(0x80, b"\x0a"), der(0x81, b"\x01")) + der(1, b"\xff") + integer(0x85)
        data = self.stamp(tsa_options=fields)
        row = self.trust(data, "--tsa-policy", "1.2.5.6", "--tsa-policy", "1.2.3.4",
                         "--accuracy-us", "1010001", "--nonce", "85", "--ordered", "true")
        stamp = row["Signature"]
        self.assertEqual(row["TimestampPolicyStatus"], "Satisfied")
        self.assertTrue(stamp["TimestampOrdering"])
        self.assertEqual(stamp["TimestampNonceHex"], "85")
        self.assertEqual(stamp["TimestampAccuracyMicroseconds"], 1010001)
        self.assertEqual(stamp["TimestampSerialHex"], "79")
        for opt, arg, issue in [("--tsa-policy", "1.2.3.5", "TimestampPolicyMismatch"),
                                ("--nonce", "86", "TimestampNonceMismatch"),
                                ("--accuracy-us", "1010000", "TimestampAccuracy")]:
            result = self.trust(data, opt, arg, code=1)
            self.assertEqual(result["Chain"], "Valid")
            self.assertEqual(result["TimestampPolicyStatus"], "Rejected")
            self.assertIn(issue, result["Findings"])
        row = self.trust(self.stamp(), "--ordered", "true", "--accuracy-us", "500", "--nonce", "01", code=1)
        self.assertEqual(set(row["Findings"]), {"TimestampNotOrdered", "TimestampAccuracy", "TimestampNonceMismatch"})

    def test_tsa_generation_time_and_verification_time(self):
        data = self.stamp(time=b"20261217070001Z")
        self.assertIn("TimestampInFuture", self.trust(data, code=1)["Findings"])
        self.assertEqual(self.trust(data, "--max-skew-seconds", "1")["TimestampPolicyStatus"], "Satisfied")
        early = self.stamp(time=b"20260101000000Z")
        self.assertIn("TimestampOutsideValidity", self.trust(early, code=1)["Findings"])
        data = self.stamp(time=b"20261217070000Z", tsa_options=seq(der(0x81, b"\x01")))
        self.assertIn("TimestampInFuture", self.trust(data, code=1)["Findings"])
        self.trust(data, "--max-skew-seconds", "86401", code=2)

    def test_tsa_expected_noncritical_extension(self):
        value = integer(17)
        data = self.stamp(tsa_options=der(0xa1, seq(oid("2a0304"), der(4, value))))
        expected = "1.2.3.4=" + hashlib.sha256(value).hexdigest()
        self.trust(data, "--tsa-extension", expected, "--strict-extensions", "true")
        self.assertIn("TimestampUnknownExtension", self.trust(data, "--strict-extensions", "true", code=1)["Findings"])
        row = self.trust(data, "--tsa-extension", "1.2.3.4="+"00"*32, code=1)
        self.assertIn("TimestampExtensionMismatch", row["Findings"])
        self.trust(data, "--tsa-extension", "1.2.3.4=00", code=2)

    def test_tsa_legacy_ess_and_dual_binding(self):
        data = self.stamp(binding="v1")
        self.assertIn("WeakDigest", self.trust(data, code=1)["Findings"])
        sig = self.trust(data, "--allow-legacy", "true")["Signature"]
        self.assertTrue(sig["HasLegacyCertificateBinding"])
        self.assertEqual(sig["SigningCertificateDigestAlgorithm"], "SHA1")
        dual = self.stamp(binding="both")
        sig = self.trust(dual)["Signature"]
        self.assertTrue(sig["HasLegacyCertificateBinding"])
        self.assertEqual(sig["SigningCertificateDigestAlgorithm"], "SHA256")
        self.assertEqual(sig["SigningCertificateIdCount"], 2)
        for binding in ("v1", "both"):
            data = self.stamp(binding=binding, invalid="v1")
            self.assertNotEqual(self.inspect(data)["Signatures"][0]["Integrity"], "Match")
