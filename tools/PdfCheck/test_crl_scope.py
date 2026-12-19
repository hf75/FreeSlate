"""RFC 5280 delta, distribution point, and indirect CRL controls."""
import datetime
import hashlib
import unittest

from cryptography import x509
from cryptography.hazmat.primitives import hashes

import test_pdf_trust as pki
from test_timestamp_policy import OfflineTrust
from test_signature_algorithms import signed

KEY = x509.ReasonFlags.key_compromise
HOLD = x509.ReasonFlags.certificate_hold
REMOVE = x509.ReasonFlags.remove_from_crl
REASONS = frozenset(x509.ReasonFlags) - {x509.ReasonFlags.unspecified, REMOVE}
NAME = [x509.UniformResourceIdentifier("https://ca.invalid/offline.crl")]


def certificate(pair, issuer, point=None, delegate=False):
    cert, key = pair
    builder = (x509.CertificateBuilder().subject_name(cert.subject).issuer_name(cert.issuer)
               .public_key(cert.public_key()).serial_number(cert.serial_number)
               .not_valid_before(cert.not_valid_before_utc).not_valid_after(cert.not_valid_after_utc))
    for ext in cert.extensions:
        if delegate and isinstance(ext.value, x509.KeyUsage):
            usage = x509.KeyUsage(False, False, False, False, False, False, True, False, False)
            builder = builder.add_extension(usage, True)
        else:
            builder = builder.add_extension(ext.value, ext.critical)
    if point:
        builder = builder.add_extension(x509.CRLDistributionPoints([point]), False)
    return builder.sign(issuer[1], hashes.SHA256()), key


def crl(issuer, number, *, base=None, reason=None, only_users=False, only_ca=False, indirect=False, critical=True,
        names=None, reasons=None, secondary=None, serial=3, expired=False, shift=None):
    cert, key = issuer
    current = pki.AT - pki.DAY + datetime.timedelta(hours=number if shift is None else shift)
    builder = (x509.CertificateRevocationListBuilder().issuer_name(cert.subject)
               .last_update(current).next_update(pki.AT if expired else pki.AT+pki.DAY)
               .add_extension(x509.AuthorityKeyIdentifier.from_issuer_public_key(key.public_key()), False)
               .add_extension(x509.CRLNumber(number), False))
    if base is not None:
        builder = builder.add_extension(x509.DeltaCRLIndicator(base), critical)
    if only_users or only_ca or indirect or names or reasons:
        builder = builder.add_extension(x509.IssuingDistributionPoint(names, None, only_users, only_ca,
                                                                      reasons, indirect, False), True)
    def item(num, code):
        return (x509.RevokedCertificateBuilder().serial_number(num).revocation_date(current-pki.DAY)
                .add_extension(x509.CRLReason(code), False))

    if secondary:
        entry = item(8, KEY).add_extension(x509.CertificateIssuer([x509.DirectoryName(secondary[0].subject)]), True)
        builder = builder.add_revoked_certificate(entry.build())
    if reason:
        builder = builder.add_revoked_certificate(item(serial, reason).build())
    return builder.sign(key, hashes.SHA256()).public_bytes(pki.DER)


class TestAdvancedCrl(OfflineTrust, unittest.TestCase):
    def evaluate(self, lists, expected, *, data=None, issuers=None):
        row = self.trust(data or self.document(), crls=[self.lists[0], *lists], intermediates=issuers,
                         code={"Revoked": 1, "NotListed": 0, "Unknown": 3}[expected])
        self.assertEqual(row["Revocation"], expected)
        return row["Path"][0]

    def test_delta_scope_age_sequence_and_base_digest(self):
        full = crl(self.issuer, 10)
        delta = crl(self.issuer, 11, base=8, reason=KEY)
        for lists in ([full, delta], [delta, full]):
            row = self.evaluate(lists, "Revoked")
            self.assertEqual(row["CrlSha256"], hashlib.sha256(delta).hexdigest().upper())
            self.assertEqual(row["BaseCrlSha256"], hashlib.sha256(full).hexdigest().upper())
        self.evaluate([crl(self.issuer, 10, expired=True), delta], "Revoked")
        self.evaluate([full, delta, crl(self.issuer, 12)], "NotListed")
        for bad in ([delta], [full, crl(self.issuer, 12, base=11)], [full, crl(self.issuer, 11, base=10, expired=True)],
                    [full, crl(self.issuer, 11, base=10, only_users=True)],
                    [full, crl(self.issuer, 11, base=10, shift=8)],
                    [full, crl(self.issuer, 11, base=10, critical=False)]):
            self.evaluate(bad, "Unknown")

    def test_delta_remove_hold_preserves_permanent_revocation(self):
        release = crl(self.issuer, 4, base=2, reason=REMOVE)
        self.evaluate([crl(self.issuer, 2, reason=HOLD), release], "NotListed")
        self.evaluate([crl(self.issuer, 2, reason=KEY), release], "Revoked")
        self.evaluate([crl(self.issuer, 2), release], "NotListed")
        self.evaluate([crl(self.issuer, 2, reason=REMOVE)], "Unknown")

    def test_crl_distribution_and_reason_coverage(self):
        self.evaluate([crl(self.issuer, 1, only_ca=True)], "Unknown")
        self.evaluate([crl(self.issuer, 1, only_users=True)], "NotListed")
        keys = crl(self.issuer, 1, reasons=frozenset({KEY}))
        rest = crl(self.issuer, 1, reasons=REASONS-{KEY})
        self.evaluate([keys], "Unknown")
        self.evaluate([rest], "Unknown")
        self.evaluate([keys, rest], "NotListed")
        self.evaluate([crl(self.issuer, 1, reasons=frozenset({KEY}), reason=KEY)], "Revoked")
        user, key = certificate(self.author, self.issuer, point=x509.DistributionPoint(NAME, None, None, None))
        data = signed(key, cert=user)
        self.evaluate([crl(self.issuer, 1, names=NAME)], "NotListed", data=data)
        self.evaluate([crl(self.issuer, 1, names=[x509.UniformResourceIdentifier("https://ca.invalid/other")])],
                      "Unknown", data=data)

    def test_indirect_crl_issuer_authority_and_inherited_entry_owner(self):
        original = pki.issue("Separate CRL signer", 9, self.issuer)
        delegate = certificate(original, self.issuer, delegate=True)
        distribution = x509.DistributionPoint(NAME, None, None, [x509.DirectoryName(delegate[0].subject)])
        user, key = certificate(self.author, self.issuer, point=distribution)
        data = signed(key, cert=user)
        indirect = crl(delegate, 1, indirect=True, names=NAME, reason=KEY, secondary=self.issuer)
        supplied = [self.issuer, delegate]
        self.evaluate([indirect, self.lists[1]], "Revoked", data=data, issuers=supplied)
        self.evaluate([indirect, self.lists[1]], "Unknown", data=data, issuers=[self.issuer, original])
        self.evaluate([indirect, pki.crl(self.issuer, 9)], "Unknown", data=data, issuers=supplied)
        self.evaluate([indirect], "Unknown", data=data, issuers=supplied)
        # Without certificateIssuer the identical serial belongs to the CRL
        # signer. Without an explicit CRL issuer the delegation is absent.
        other = crl(delegate, 1, indirect=True, names=NAME, reason=KEY)
        self.evaluate([other, self.lists[1]], "NotListed", data=data, issuers=supplied)
        self.evaluate([indirect, self.lists[1]], "NotListed", issuers=supplied)
