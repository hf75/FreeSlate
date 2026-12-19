"""Independent OCSP response fixtures with a deterministic production date."""
import datetime
import hashlib
import unittest

from cryptography import x509
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import padding, rsa
from cryptography.x509 import ocsp

from test_timestamp import seq, der, oid
from test_timestamp_policy import OfflineTrust
import test_pdf_trust as pki

HOUR = datetime.timedelta(hours=1)
GOOD, REVOKED, UNKNOWN = (ocsp.OCSPCertStatus.GOOD, ocsp.OCSPCertStatus.REVOKED, ocsp.OCSPCertStatus.UNKNOWN)


def status(subject, issuer, condition=GOOD, *, responder=None, digest=None, by_name=False, embedded=True,
           since=pki.AT-HOUR, until=pki.AT+HOUR, produced=pki.AT, critical=False, bare=False):
    signer, key = responder or issuer
    builder = (ocsp.OCSPResponseBuilder()
               .add_response(subject[0], issuer[0], digest or hashes.SHA256(), condition, since, until,
                             since-HOUR if condition == REVOKED else None,
                             x509.ReasonFlags.key_compromise if condition == REVOKED else None)
               .responder_id(ocsp.OCSPResponderEncoding.NAME if by_name else ocsp.OCSPResponderEncoding.HASH, signer))
    if critical:
        builder = builder.add_extension(x509.UnrecognizedExtension(x509.ObjectIdentifier("1.2.3.4"), b"\x05\0"), True)
    response = builder.sign(key, hashes.SHA256())
    # cryptography sets producedAt from the host clock. Sign the identical
    # TBS structure with the fixture time to keep the expectations repeatable.
    def time(t):
        return t.strftime("%Y%m%d%H%M%SZ").encode("ascii")
    tbs = response.tbs_response_bytes.replace(time(response.produced_at_utc), time(produced), 1)
    if isinstance(key, rsa.RSAPrivateKey):
        signature = key.sign(tbs, padding.PKCS1v15(), hashes.SHA256())
        alg = seq(oid("2a864886f70d01010b"), der(5))
    else:
        signature = key.sign(tbs, pki.ec.ECDSA(hashes.SHA256()))
        alg = seq(oid("2a8648ce3d040302"))
    certs = der(0xa0, seq(signer.public_bytes(pki.DER))) if responder and embedded else b""
    basic = seq(tbs, alg, der(3, b"\0", signature), certs)
    result = seq(der(10, b"\0"), der(0xa0, seq(oid("2b0601050507300101"), der(4, basic))))
    verified = ocsp.load_der_ocsp_response(result)
    assert verified.certificate_status == condition and verified.produced_at_utc == produced
    return basic if bare else result


def responder(parent, *, nocheck=True, eku=x509.ExtendedKeyUsageOID.OCSP_SIGNING, serial=9):
    cert, key = pki.issue("OCSP", serial, parent, eku=eku)
    if not nocheck:
        return cert, key
    builder = (x509.CertificateBuilder().subject_name(cert.subject).issuer_name(cert.issuer)
               .public_key(cert.public_key()).serial_number(serial)
               .not_valid_before(cert.not_valid_before_utc).not_valid_after(cert.not_valid_after_utc))
    for ext in cert.extensions:
        builder = builder.add_extension(ext.value, ext.critical)
    builder = builder.add_extension(x509.OCSPNoCheck(), critical=False)
    return builder.sign(parent[1], hashes.SHA256()), key


class TestOcsp(OfflineTrust, unittest.TestCase):
    def test_ocsp_direct_name_key_and_mixed_evidence(self):
        data = self.document()
        for by_name in (False, True):
            first = status(self.author, self.issuer, by_name=by_name, digest=hashes.SHA1(), bare=by_name)
            second = status(self.issuer, self.root, by_name=not by_name)
            row = self.trust(data, ocsp=[first, second])
            self.assertEqual(row["Revocation"], "Good")
            self.assertEqual([x["Revocation"] for x in row["Path"]], ["Good", "Good", "NotChecked"])
            self.assertEqual(row["Path"][0]["OcspSha256"], hashlib.sha256(first).hexdigest().upper())
            row = self.trust(data, ocsp=[first], crls=[self.lists[0]])
            self.assertEqual([x["Revocation"] for x in row["Path"]], ["Good", "NotListed", "NotChecked"])
        other = pki.issue("RSA issuer", 41, ca=True, rsa_key=True)
        leaf = pki.issue("RSA issued", 42, other, eku=pki.DOC)
        from test_signature_algorithms import signed
        previous = self.root
        self.root = other
        try:
            self.trust(signed(leaf[1], cert=leaf[0]), ocsp=[status(leaf, other)], intermediates=[])
        finally:
            self.root = previous

    def test_ocsp_failure_controls_and_uncovered_issuer(self):
        data = self.document()
        wrong = pki.issue("Offline issuer", 2, self.root, ca=True)
        first = status(self.author, self.issuer)
        failures = [
            status(self.author, self.issuer, UNKNOWN), status(self.tsa, self.issuer),
            status(self.author, wrong), status(self.author, self.issuer, until=pki.AT, produced=pki.AT-HOUR),
            status(self.author, self.issuer, produced=pki.AT+HOUR),
            status(self.author, self.issuer, since=pki.AT+HOUR/2),
            status(self.author, self.issuer, critical=True), first[:-1]+bytes([first[-1] ^ 1]),
            first+b"\0", seq(der(10, b"\x03"))]
        for index, blob in enumerate(failures):
            with self.subTest(case=index):
                row = self.trust(data, ocsp=[blob], crls=[self.lists[0]], code=3)
                self.assertEqual(row["Revocation"], "Unknown")
        self.assertEqual(self.trust(data, ocsp=[first], code=3)["Revocation"], "Unknown")
        current = status(self.author, self.issuer, until=None)
        self.trust(data, ocsp=[current], crls=[self.lists[0]])
        self.trust(data, "--max-ocsp-age-seconds", "3599", ocsp=[current], crls=[self.lists[0]], code=3)

    def test_ocsp_revocation_wins_independent_of_order(self):
        data = self.document()
        good = status(self.author, self.issuer)
        revoked = status(self.author, self.issuer, REVOKED)
        for responses in ([good, revoked], [revoked, good]):
            row = self.trust(data, ocsp=responses, crls=self.lists, code=1)
            self.assertEqual(row["Revocation"], "Revoked")
            self.assertEqual(row["Path"][0]["OcspSha256"], hashlib.sha256(revoked).hexdigest().upper())
        row = self.trust(data, ocsp=[good], crls=[pki.crl(self.issuer, 3)], code=1)
        self.assertEqual(row["Path"][0]["Revocation"], "Revoked")

    def test_ocsp_delegation_issuer_scope_and_responder_revocation(self):
        data = self.document()
        approved = responder(self.issuer)
        unlisted = responder(self.issuer, nocheck=False)
        root_crl = [self.lists[0]]
        for by_name in (False, True):
            info = status(self.author, self.issuer, responder=approved, by_name=by_name)
            self.assertEqual(self.trust(data, ocsp=[info], crls=root_crl)["Revocation"], "Good")
        for bad in (responder(self.root), responder(self.issuer, eku=pki.DOC), unlisted):
            self.trust(data, ocsp=[status(self.author, self.issuer, responder=bad)], crls=root_crl, code=3)
        info = status(self.author, self.issuer, responder=unlisted)
        self.assertEqual(self.trust(data, ocsp=[info], crls=self.lists)["Path"][0]["Revocation"], "Good")
        result = self.trust(data, ocsp=[info], crls=[*root_crl, pki.crl(self.issuer, 9)])
        self.assertEqual(result["Path"][0]["Revocation"], "NotListed")
        self.assertIsNone(result["Path"][0]["OcspSha256"])
