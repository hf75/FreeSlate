"""Independent offline clock and capture evidence for ISO 32000-2 12.8.3.4.8."""
import datetime
import hashlib
import unittest

from cryptography import x509
from cryptography.hazmat.primitives import hashes

import test_pdf_trust as pki
from test_timestamp_policy import OfflineTrust, timestamp_attribute
from test_signature_algorithms import CADES
from test_ocsp import status, REVOKED


MINUTE = datetime.timedelta(minutes=1)
SIGNING = pki.AT - 50 * MINUTE
LATER = pki.AT - 20 * MINUTE
CESSATION = x509.ReasonFlags.cessation_of_operation


def revocation_list(issuer, serial, *, reason=CESSATION, when=LATER):
    cert, key = issuer
    item = x509.RevokedCertificateBuilder().serial_number(serial).revocation_date(when)
    if reason is not None:
        item = item.add_extension(x509.CRLReason(reason), False)
    return (x509.CertificateRevocationListBuilder().issuer_name(cert.subject)
            .last_update(pki.AT - 10 * MINUTE).next_update(pki.AT + pki.DAY)
            .add_extension(x509.AuthorityKeyIdentifier.from_issuer_public_key(key.public_key()), False)
            .add_extension(x509.CRLNumber(2), False)
            .add_revoked_certificate(item.build()).sign(key, hashes.SHA256()).public_bytes(pki.DER))


def early_expiry(subject, signer):
    cert, key = subject
    builder = (x509.CertificateBuilder().subject_name(cert.subject).issuer_name(cert.issuer)
               .public_key(cert.public_key()).serial_number(8)
               .not_valid_before(cert.not_valid_before_utc).not_valid_after(LATER))
    for ext in cert.extensions:
        builder = builder.add_extension(ext.value, ext.critical)
    return builder.sign(signer[1], hashes.SHA256()), key


def captured(instant, *items):
    args = []
    for item in items:
        args += ["--capture", hashlib.sha256(item).hexdigest() + "=" + instant.isoformat()]
    return args


class TestPadesSigningTime(OfflineTrust, unittest.TestCase):
    def form(self):
        return self.document(kind=CADES, unsigned=timestamp_attribute(self.tsa))

    def test_pades_author_status_at_verified_signature_time(self):
        crls = [self.lists[0], revocation_list(self.issuer, 3)]
        row = self.trust(self.form(), "--require-timestamp", "true", crls=crls)
        self.assertEqual(row["VerificationTimeUtc"], SIGNING.isoformat())
        self.assertEqual(row["Revocation"], "NotListed")
        self.assertEqual(row["SigningTimestampIndex"], 0)
        self.assertEqual(row["SigningTimestampProof"]["VerificationTimeUtc"], SIGNING.isoformat())
        self.assertEqual(row["SignatureTimestamps"][0]["VerificationTimeUtc"], pki.AT.isoformat())
        # A claimed local time cannot substitute for the independently checked token.
        plain = self.document(kind=CADES, extra=b" /M (D:20261217061000Z)")
        row = self.trust(plain, crls=crls, code=1)
        self.assertIsNone(row["SigningTimestampProof"])
        self.assertEqual(row["Revocation"], "Revoked")
        self.assertEqual(row["Path"][0]["RevokedAtUtc"], LATER.isoformat())
        self.assertEqual(row["Path"][0]["RevocationReason"], 5)
        early = revocation_list(self.issuer, 3, when=SIGNING)
        row = self.trust(self.form(), crls=[self.lists[0], early], code=1)
        self.assertEqual(row["VerificationTimeUtc"], SIGNING.isoformat())
        self.assertEqual(row["Revocation"], "Revoked")

    def test_pades_tsa_current_status_reason_and_time(self):
        data = self.form()
        for issuer, serial, index in [(self.issuer, 4, 0), (self.root, 2, 1)]:
            lists = [self.lists[index], revocation_list(issuer, serial)]
            row = self.trust(data, "--require-timestamp", "true", crls=lists)
            self.assertTrue(row["HasVerifiedTimestamp"])
            node = row["SignatureTimestamps"][0]["Path"][index]
            self.assertEqual((node["Revocation"], node["RevocationReason"]), ("Revoked", 5))
            self.assertEqual(row["SigningTimestampProof"]["Path"][index]["Revocation"], "NotListed")
            for reason, instant in [(None, LATER), (x509.ReasonFlags.key_compromise, LATER),
                                    (x509.ReasonFlags.ca_compromise, LATER), (CESSATION, SIGNING)]:
                lists[1] = revocation_list(issuer, serial, reason=reason, when=instant)
                row = self.trust(data, crls=lists, code=1)
                self.assertEqual(row["VerificationTimeUtc"], pki.AT.isoformat())
                self.assertIsNone(row["SigningTimestampProof"])
                self.assertFalse(row["HasVerifiedTimestamp"])

    def test_pades_tsa_conflicting_status_and_timestamp_policy(self):
        lists = [self.lists[0], revocation_list(self.issuer, 4)]
        data = self.form()
        row = self.trust(data, crls=lists, ocsp=[status(self.tsa, self.issuer, REVOKED)], code=1)
        self.assertIsNone(row["SignatureTimestamps"][0]["Path"][0]["RevocationReason"])
        self.assertIsNone(row["SigningTimestampProof"])
        row = self.trust(data, "--tsa-policy", "1.2.3.5", crls=self.lists, code=1)
        self.assertIsNone(row["SigningTimestampProof"])
        self.assertEqual(row["VerificationTimeUtc"], pki.AT.isoformat())

    def test_pades_ocsp_production_after_proven_time(self):
        data = self.form()
        responses = [status(self.tsa, self.issuer), status(self.author, self.issuer),
                     status(self.issuer, self.root)]
        row = self.trust(data, ocsp=responses)
        self.assertEqual((row["VerificationTimeUtc"], row["Revocation"]), (SIGNING.isoformat(), "Good"))
        for instant in [SIGNING, SIGNING - MINUTE]:
            responses[1] = status(self.author, self.issuer, produced=instant)
            row = self.trust(data, ocsp=responses, code=3)
            self.assertEqual(row["Revocation"], "Unknown")
            self.assertIsNone(row["Path"][0]["OcspSha256"])
        responses[1] = status(self.author, self.issuer)
        responses[0] = status(self.tsa, self.issuer, produced=SIGNING)
        row = self.trust(data, ocsp=responses, code=3)
        self.assertIn("PadesTimestampStatusIncomplete", row["Findings"])
        self.assertIsNone(row["SigningTimestampProof"])

    def test_pades_crl_capture_before_certificate_expiry(self):
        self.author = early_expiry(self.author, self.issuer)
        data = self.form()
        row = self.trust(data, crls=self.lists, code=3)
        self.assertEqual((row["Chain"], row["Revocation"]), ("Valid", "Unknown"))
        self.assertEqual(row["VerificationTimeUtc"], SIGNING.isoformat())
        for wrong in [LATER, LATER + MINUTE]:
            row = self.trust(data, *captured(wrong, *self.lists), crls=self.lists, code=3)
            self.assertEqual(row["Revocation"], "Unknown")
        # A capture date earlier than issuance leaves the TSA without a historical path.
        row = self.trust(data, *captured(pki.AT - 2*pki.DAY, *self.lists), crls=self.lists, code=1)
        self.assertIn("PadesTimestampStatusIncomplete", row["Findings"])
        self.assertIsNone(row["SigningTimestampProof"])
        bound = captured(LATER - MINUTE, *self.lists)
        row = self.trust(data, *bound, crls=self.lists)
        self.assertEqual(row["Revocation"], "NotListed")
        self.trust(data, *bound, *bound, crls=self.lists, code=2)
        self.trust(data, "--capture", "X"*64 + "=" + SIGNING.isoformat(), code=2)

    def test_pades_ocsp_capture_and_production_bounds(self):
        self.author = early_expiry(self.author, self.issuer)
        data = self.form()
        t = LATER - 5 * MINUTE
        responses = [status(self.tsa, self.issuer, produced=t), status(self.author, self.issuer, produced=t),
                     status(self.issuer, self.root, produced=t)]
        row = self.trust(data, *captured(t, *responses), ocsp=responses)
        self.assertEqual(row["Revocation"], "Good")
        for incorrect in [t - MINUTE, LATER]:
            row = self.trust(data, *captured(t, responses[0], responses[2]),
                             *captured(incorrect, responses[1]), ocsp=responses, code=3)
            self.assertEqual(row["SignatureTimestamps"][0]["Revocation"], "Good")
            self.assertEqual(row["Revocation"], "Unknown")
