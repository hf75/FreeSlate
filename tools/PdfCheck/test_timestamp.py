"""Ephemeral certificates and DER test vectors. No network or certificate trust."""
import datetime
import hashlib
import unittest

from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import ec

import test_pdf as core
import test_document as doc
from test_validation import base


def der(tag, *parts):
    body = b"".join(parts)
    n = len(body)
    size = bytes([n]) if n < 128 else (b"\x81" + bytes([n]) if n < 256 else b"\x82" + n.to_bytes(2, "big"))
    return bytes([tag]) + size + body


def seq(*parts):
    return der(0x30, *parts)


def oid(encoded):
    return der(6, bytes.fromhex(encoded))


def integer(i):
    # Positive DER INTEGER needs a sign octet when the high bit is set.
    return der(2, i.to_bytes(1 + i.bit_length() // 8, "big"))


def stamp(timestamp=True, ski=True, invalid=None, options=b"", *, binding_hash=None, issuer_serial=False,
          additional_ids=(), policies=b"", authority=None, protection=False, serial=7, reserve=8192):
    key = ec.generate_private_key(ec.SECP256R1())
    name = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, "Local test")])
    identifier = x509.SubjectKeyIdentifier.from_public_key(key.public_key())
    now = datetime.datetime(2026, 12, 17, tzinfo=datetime.timezone.utc)
    certificate = (x509.CertificateBuilder().subject_name(name).issuer_name(name).public_key(key.public_key())
                   .serial_number(serial).not_valid_before(now).not_valid_after(now + datetime.timedelta(days=1))
                   .add_extension(identifier, critical=False)
                   .add_extension(x509.SubjectAlternativeName([x509.DNSName("clock.example"),
                                  x509.UniformResourceIdentifier("https://clock.example/test")]), critical=False)
                   .add_extension(x509.ExtendedKeyUsage([x509.ExtendedKeyUsageOID.TIME_STAMPING]), critical=invalid != "eku")
                   .sign(key, hashes.SHA256()).public_bytes(serialization.Encoding.DER))
    number = der(2, serial.to_bytes(serial.bit_length() // 8 + 1, "big"))
    other = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, "Other test")])
    placeholder = b"0 0000000000 0000000000 0000000000"
    gap = b"<" + b"0" * reserve + b">"
    kind = b"/Type /DocTimeStamp /SubFilter /ETSI.RFC3161" if timestamp else b"/Type /Sig /SubFilter /adbe.pkcs7.detached"
    data = base(extra={1: doc.catalog(b"/AcroForm << /Fields [5 0 R] >>"),
                       5: b"<< /T (approval) /FT /Sig /V 6 0 R >>",
                       6: b"<< /Filter /Adobe.PPKLite " + kind + b" /ByteRange [" + placeholder + b"] /Contents " + gap + b" >>"},
                v20=True)
    before, after = data.split(gap)
    ranges = b"0 %010d %010d %010d" % (len(before), len(before) + len(gap), len(after))
    before = before.replace(placeholder, ranges)
    covered = before + after
    digest = seq(oid("608648016503040201"))
    data_type = oid("2a864886f70d010701")
    content_type = oid("2a864886f70d0109100104") if timestamp else data_type
    if timestamp:
        if authority is not None:
            general_name = der(0xa4, name.public_bytes()) if authority == "subject" else authority
            options += der(0xa0, general_name)
        message = hashlib.sha384(covered).digest()
        if invalid == "length":
            message = message[:-1]
        info = seq(integer(1), oid("2a0304"), seq(seq(oid("608648016503040202")), der(4, message)), integer(12),
                   der(24, b"20261217061000Z"), options)
        encapsulated = seq(content_type, der(0xa0, der(4, info)))
    else:
        info = covered
        encapsulated = seq(content_type)
    value = hashlib.sha256(info + (b"!" if invalid == "digest" else b"")).digest()
    attributes = [seq(oid("2a864886f70d010904"), der(0x31, der(4, value))),
                  seq(oid("2a864886f70d010903"), der(0x31, data_type if invalid == "type" else content_type))]
    unsigned = b""
    if (timestamp or binding_hash) and invalid != "no-ess":
        binding = hashlib.new(binding_hash or "sha256", certificate + (b"!" if invalid == "ess" else b"")).digest()
        algorithm = b""
        if binding_hash:
            code = {"sha256": "01", "sha384": "02", "sha512": "03", "sha224": "04"}[binding_hash]
            algorithm = seq(oid("6086480165030402" + code), b"\x05\x00" if binding_hash == "sha256" else b"")
        pair = b""
        if issuer_serial:
            issuer_name = other if invalid == "issuer" else name
            pair = seq(seq(der(0xa4, issuer_name.public_bytes())), integer(8) if invalid == "serial" else number)
        first = seq(algorithm, der(4, binding[:-1] if invalid == "hash-length" else binding), pair)
        ids = seq(first, *additional_ids)
        if invalid == "order":
            ids = seq(*additional_ids, first)
        ess = seq(oid("2a864886f70d010910022f"), der(0x31, seq(ids, policies)))
        attributes.append(ess)
        if invalid == "duplicate":
            attributes.append(ess)
        if invalid == "unsigned-binding":
            unsigned = der(0xa1, ess)
    if protection:
        alg = seq(oid("608648016503040202" if invalid == "protect-digest" else "608648016503040201"), b"\x05\x00")
        sig = der(0xa1, oid("2a8648ce3d040303" if invalid == "protect-signature" else "2a8648ce3d040302"))
        protect = seq(oid("2a864886f70d010934"), der(0x31, seq(alg, sig)))
        if invalid == "unsigned-protection":
            unsigned = der(0xa1, protect)
        else:
            attributes.append(protect)
            if invalid == "duplicate-protection":
                attributes.append(protect)
    signed_attributes = der(0x31, *sorted(attributes))
    signature = key.sign(signed_attributes + (b"!" if invalid == "signature" else b""), ec.ECDSA(hashes.SHA256()))
    sid = der(0x80, bytes(20) if invalid == "ski" else identifier.digest) if ski else seq(name.public_bytes(), number)
    signer = seq(integer(3 if ski else 1), sid, digest,
                 b"" if invalid == "no-attrs" else b"\xa0" + signed_attributes[1:],
                 seq(oid("2a8648ce3d040302")), der(4, signature), unsigned)
    version = 3 if (timestamp or ski) and invalid != "version" else 1
    signed = seq(integer(version), der(0x31, digest), encapsulated, der(0xa0, certificate), der(0x31, signer))
    cms = seq(oid("2a864886f70d010702"), der(0xa0, signed))
    assert 2 * len(cms) <= reserve
    return before + b"<" + cms.hex().encode().ljust(reserve, b"0") + b">" + after, cms, covered


class TestTimestamp(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect

    def signature(self, data):
        result, = self.inspect(data)["Signatures"]
        return result

    def test_detached_subject_key_id(self):
        for invalid, expected in [(None, "Match"), ("ski", "Unsupported"), ("version", "Malformed")]:
            with self.subTest(case=invalid):
                pdf = stamp(timestamp=False, invalid=invalid)[0]
                result = self.signature(pdf)
                self.assertEqual(result["Integrity"], expected)
                self.assertIsNone(result.get("TimestampUtc"))

    def test_imprint_and_signed_content_have_distinct_hashes(self):
        for ski in (False, True):
            with self.subTest(ski=ski):
                options = seq(integer(1), der(0x80, b"\x0a"), der(0x81, b"\x01")) + der(1, b"\xff") + integer(9)
                data = stamp(ski=ski, options=options)[0]
                record = self.signature(data)
                self.assertEqual(record["Integrity"], "Match", record)
                self.assertEqual(record["DigestAlgorithm"], "SHA256")
                self.assertEqual(record["ImprintAlgorithm"], "SHA384")
                self.assertTrue(record["ImprintMatches"])
                self.assertEqual(record["TimestampPolicy"], "1.2.3.4")
                self.assertTrue(record["TimestampUtc"].startswith("2026-12-17T06:10:00"))
                self.assertEqual(record["CoveredRevision"], 1)
                self.assertEqual(len(record["CertificateSha256"]), 64)

    def test_changed_pdf_and_changed_cms_distinguished(self):
        data = stamp()[0]
        changed = data.replace(core.RED, core.RED.replace(b"1 0 0", b"0 1 0"))
        result = self.signature(changed)
        self.assertEqual(result["Integrity"], "Mismatch")
        self.assertFalse(result["ImprintMatches"])
        for invalid in ("signature", "digest"):
            result = self.signature(stamp(invalid=invalid)[0])
            self.assertEqual(result["Integrity"], "Mismatch")
            self.assertTrue(result["ImprintMatches"])

    def test_unbound_certificates_and_invalid_registration(self):
        for invalid in ("ski", "ess", "eku", "no-ess"):
            with self.subTest(case=invalid):
                self.assertEqual(self.signature(stamp(invalid=invalid)[0])["Integrity"], "Unsupported")

    def test_imprint_attributes_and_accuracy_are_checked(self):
        for invalid in ("version", "length", "type", "no-attrs"):
            with self.subTest(case=invalid):
                self.assertEqual(self.signature(stamp(invalid=invalid)[0])["Integrity"], "Malformed")
        data = stamp(options=seq(der(0x80, b"\0")))[0]
        self.assertEqual(self.signature(data)["Integrity"], "Malformed")
        data = stamp(options=der(0xa1, b""))[0]
        self.assertEqual(self.signature(data)["Integrity"], "Unsupported")

    def test_no_byte_range_type_coercion(self):
        data = stamp()[0].replace(b"/ByteRange [0 ", b"/ByteRange [/ ")
        self.assertEqual(self.signature(data)["Integrity"], "InvalidByteRange")

    def test_explicit_ess_hashes_with_issuer_and_large_serial(self):
        for digest in ("sha256", "sha384", "sha512"):
            for ski in (False, True):
                with self.subTest(digest=digest, ski=ski):
                    data = stamp(ski=ski, binding_hash=digest, issuer_serial=True, serial=0x80aabbcc)[0]
                    sig = self.signature(data)
                    self.assertEqual(sig["Integrity"], "Match", sig)
                    self.assertEqual(sig["SigningCertificateDigestAlgorithm"], digest.upper())
                    self.assertEqual(sig["SigningCertificateIdCount"], 1)

    def test_signed_issuer_and_serial_both_bind_the_signer(self):
        for invalid in ("issuer", "serial"):
            for ski in (False, True):
                with self.subTest(invalid=invalid, ski=ski):
                    sig = self.signature(stamp(invalid=invalid, ski=ski, issuer_serial=True)[0])
                    self.assertEqual(sig["Integrity"], "Unsupported")
                    self.assertFalse(sig["CertificateSha256"])

    def test_first_identifier_is_the_signer_and_policies_are_counted(self):
        ids = [seq(der(4, bytes(32))), seq(seq(oid("608648016503040203")), der(4, bytes(64)))]
        policies = seq(seq(oid("2a0304")), seq(oid("2a0305"), seq(seq(oid("2a0306"), der(22, b"example")))))
        sig = self.signature(stamp(additional_ids=ids, policies=policies)[0])
        self.assertEqual(sig["Integrity"], "Match", sig)
        self.assertEqual((sig["SigningCertificateIdCount"], sig["SigningCertificatePolicyCount"]), (3, 2))
        sig = self.signature(stamp(additional_ids=ids, invalid="order")[0])
        self.assertEqual(sig["Integrity"], "Unsupported")

    def test_malformed_and_unsupported_ess_values(self):
        for invalid in ("hash-length", "duplicate", "unsigned-binding"):
            self.assertEqual(self.signature(stamp(invalid=invalid)[0])["Integrity"], "Malformed", invalid)
        self.assertEqual(self.signature(stamp(binding_hash="sha224")[0])["Integrity"], "Unsupported")
        self.assertEqual(self.signature(stamp(additional_ids=[seq(der(4, bytes(31)))])[0])["Integrity"], "Malformed")
        self.assertEqual(self.signature(stamp(policies=seq(seq(oid("2a0304"), seq())))[0])["Integrity"], "Malformed")
        limit = [seq(der(4, bytes(32)))] * 128
        # Increase the reserved gap in a separate fixture for a full-size token.
        self.assertEqual(self.signature(stamp(additional_ids=limit, reserve=16384)[0])["Integrity"], "Limit")

    def test_authority_matches_subject_or_san(self):
        for name in ("subject", der(0x82, b"clock.example"), der(0x86, b"https://clock.example/test")):
            with self.subTest(name=name):
                sig = self.signature(stamp(authority=name)[0])
                self.assertEqual(sig["Integrity"], "Match", sig)
                self.assertTrue(sig["TimestampAuthorityNameMatched"])

    def test_nonmatching_and_unrecognized_authority(self):
        wrong_name = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, "Wrong TSA")])
        for name in (der(0xa4, wrong_name.public_bytes()), der(0x82, b"other.example"),
                     der(0x81, b"clock.example")):
            sig = self.signature(stamp(authority=name)[0])
            self.assertEqual(sig["Integrity"], "Unsupported")
            self.assertFalse(sig["TimestampAuthorityNameMatched"])
        self.assertEqual(self.signature(stamp(authority=der(0xa3, seq()))[0])["Integrity"], "Unsupported")

    def test_timestamp_extension_handling(self):
        first = seq(oid("2a0304"), der(4, integer(17)))
        second = seq(oid("2a0305"), der(4, b"opaque"))
        sig = self.signature(stamp(options=der(0xa1, first, second))[0])
        self.assertEqual(sig["Integrity"], "Match", sig)
        self.assertEqual(sig["UninterpretedTimestampExtensionCount"], 2)
        critical = seq(oid("2a0304"), der(1, b"\xff"), der(4, integer(17)))
        self.assertEqual(self.signature(stamp(options=der(0xa1, critical))[0])["Integrity"], "Unsupported")
        self.assertEqual(self.signature(stamp(options=der(0xa1, first, first))[0])["Integrity"], "Malformed")

    def test_algorithm_protection_binding_for_detached_and_timestamp(self):
        for timestamp in (True, False):
            sig = self.signature(stamp(timestamp=timestamp, protection=True)[0])
            self.assertEqual(sig["Integrity"], "Match", sig)
            for invalid in ("protect-digest", "protect-signature", "duplicate-protection", "unsigned-protection"):
                with self.subTest(timestamp=timestamp, invalid=invalid):
                    data = stamp(timestamp=timestamp, protection=True, invalid=invalid)[0]
                    self.assertEqual(self.signature(data)["Integrity"], "Malformed")

    def test_detached_ess_cannot_be_ignored(self):
        for invalid in (None, "issuer", "serial", "ess"):
            data = stamp(timestamp=False, invalid=invalid, binding_hash="sha512", issuer_serial=True)[0]
            self.assertEqual(self.signature(data)["Integrity"], "Match" if invalid is None else "Unsupported")
