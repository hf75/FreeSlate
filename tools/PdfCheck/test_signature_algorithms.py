"""Independent CMS, PKCS#1 and TS 32001 / 32002 vectors using cryptography."""
import datetime
import hashlib
import unittest

from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import dsa, ec, ed25519, ed448, padding, rsa

import test_pdf as core
import test_document as doc
import test_validation as checks
from test_timestamp import der, seq, oid, integer


HASHES = {
    "sha1": (hashes.SHA1(), "2b0e03021a", "", "2a864886f70d010105"),
    "sha256": (hashes.SHA256(), "608648016503040201", "2a8648ce3d040302", "2a864886f70d01010b"),
    "sha384": (hashes.SHA384(), "608648016503040202", "2a8648ce3d040303", "2a864886f70d01010c"),
    "sha512": (hashes.SHA512(), "608648016503040203", "2a8648ce3d040304", "2a864886f70d01010d"),
    "sha3_256": (hashes.SHA3_256(), "608648016503040208", "60864801650304030a", "60864801650304030e"),
    "sha3_384": (hashes.SHA3_384(), "608648016503040209", "60864801650304030b", "60864801650304030f"),
    "sha3_512": (hashes.SHA3_512(), "60864801650304020a", "60864801650304030c", "608648016503040310"),
    "shake_256": (hashes.SHAKE256(64), "60864801650304020c", "", "")
}
ED = (ed25519.Ed25519PrivateKey, ed448.Ed448PrivateKey)
DETACHED, PKCS1, SHA1, CADES = b"adbe.pkcs7.detached", b"adbe.x509.rsa_sha1", b"adbe.pkcs7.sha1", b"ETSI.CAdES.detached"
TSA = b"ETSI.RFC3161"


def extensions(levels):
    if not levels:
        return b""
    return b"/Extensions << /ISO_ [" + b" ".join(
        b"<< /Type /DeveloperExtensions /BaseVersion /2.0 /ExtensionLevel %d /ExtensionRevision (:2022) "
        b"/URL (https://www.iso.org/standard/%d.html) >>" % (level, level + 13873)
        for level in levels) + b"] >>"


def certificate(key, timestamp=False):
    subject = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, "Test PDF algorithms")])
    now = datetime.datetime(2026, 12, 17, tzinfo=datetime.timezone.utc)
    cert = (x509.CertificateBuilder().subject_name(subject).issuer_name(subject).public_key(key.public_key())
            .serial_number(883).not_valid_before(now).not_valid_after(now + datetime.timedelta(days=1)))
    if timestamp:
        cert = cert.add_extension(x509.ExtendedKeyUsage([x509.ExtendedKeyUsageOID.TIME_STAMPING]), critical=True)
    return cert.sign(key, None if isinstance(key, ED) else hashes.SHA256())


def hashbytes(name, value):
    h = hashlib.new(name, value)
    return h.digest(64) if name == "shake_256" else h.digest()


def wrapper(key, cert, data, name, kind, attributes=True, invalid="", unsigned=b"", *,
            tsa_options=b"", time=b"20261217120000Z", binding="v2", policy=b"", signed_extra=()):
    alg, hash_id, ec_id, rsa_id = HASHES[name]
    if kind == PKCS1:
        signature = key.sign(data, padding.PKCS1v15(), alg)
        return signature if invalid == "raw" else der(4, signature)
    content_type = oid("2a864886f70d010701")
    token = b""
    if kind == SHA1:
        data = hashlib.sha1(data).digest()
        if invalid == "imprint":
            data = bytes(20)
        token = der(0xa0, der(4, data))
    if kind == TSA:
        content_type = oid("2a864886f70d0109100104")
        data = seq(integer(1), oid("2a0304"), seq(seq(oid(hash_id)), der(4, hashbytes(name, data))),
                   integer(121), der(0x18, time), tsa_options)
        token = der(0xa0, der(4, data))
    if invalid == "content-type":
        content_type = oid("2a0304")
    if invalid == "encapsulated":
        token = der(0xa0, der(4, data))
    content = seq(content_type, token)
    cert_der = cert.public_bytes(serialization.Encoding.DER)
    attrs = b""
    digest_id = seq(oid("608648016503040212" if invalid == "length" else hash_id),
                    der(5) if invalid == "digest-params" else b"")
    if attributes:
        message = hashbytes(name, data)
        fields = [seq(oid("2a864886f70d010903"), der(0x31, content_type)),
                  seq(oid("2a864886f70d010904"), der(0x31, der(4, message)))]
        if kind in (CADES, TSA):
            if binding in ("v2", "both"):
                ref = seq(digest_id if name != "sha256" else b"", der(4, hashbytes(name, cert_der)))
                fields.append(seq(oid("2a864886f70d010910022f"), der(0x31, seq(seq(ref), policy))))
            if binding in ("v1", "both"):
                ref = seq(der(4, hashlib.sha1(cert_der + (b"!" if invalid == "v1" else b"")).digest()))
                fields.append(seq(oid("2a864886f70d010910020c"), der(0x31, seq(seq(ref)))))
        fields.extend(item(data) if callable(item) else item for item in signed_extra)
        data = der(0x31, *sorted(fields))
        attrs = b"\xa0" + data[1:]
    if isinstance(key, ED):
        sig_id = "2b6570" if isinstance(key, ED[0]) else "2b6571"
        signature = key.sign(data)
    elif isinstance(key, ec.EllipticCurvePrivateKey):
        sig_id = ec_id
        signature = key.sign(data, ec.ECDSA(alg))
    elif isinstance(key, dsa.DSAPrivateKey):
        sig_id = "608648016503040302"
        signature = key.sign(data, alg)
    else:
        sig_id = rsa_id
        signature = key.sign(data, padding.PKCS1v15(), alg)
    signer_id = seq(cert.issuer.public_bytes(), integer(cert.serial_number))
    algorithm = seq(oid("60864801650304030a" if invalid == "algorithm" else sig_id),
                    der(5) if invalid == "params" else b"")
    if callable(unsigned):
        unsigned = unsigned(signature)
    signer = seq(integer(1), signer_id, digest_id, attrs, algorithm, der(4, signature), unsigned)
    signed = seq(integer(3 if kind == TSA else 1), der(0x31, digest_id), content,
                 b"" if invalid == "no-cert" else der(0xa0, cert_der),
                 der(0x31, signer, signer if invalid == "two-signers" else b""))
    return seq(oid("2a864886f70d010702"), der(0xa0, signed))


def signed(key, name="sha256", kind=DETACHED, *, levels=(), modern=True, extra=b"", cert=None, **options):
    cert = cert or certificate(key, kind == TSA)
    gap = b"<" + b"0"*16384 + b">"
    slots = b"0 0000000000 0000000000 0000000000"
    if kind == PKCS1:
        field = b"<" + cert.public_bytes(serialization.Encoding.DER).hex().encode() + b">"
        extra += b" /Cert " + (field if name == "sha1" else b"[" + field + b"]")
    role = b"/DocTimeStamp" if kind == TSA else b"/Sig"
    data = checks.base(extra={
        1: doc.catalog(b"/AcroForm << /Fields [5 0 R] >> " + extensions(levels)),
        5: b"<< /T (approval) /FT /Sig /V 6 0 R >>",
        6: b"<< /Type " + role + b" /Filter /Adobe.PPKLite /SubFilter /" + kind + extra +
           b" /ByteRange [" + slots + b"] /Contents " + gap + b" >>"}, v20=modern)
    before, after = data.split(gap)
    ranges = b"0 %010d %010d %010d" % (len(before), len(before)+len(gap), len(after))
    before = before.replace(slots, ranges)
    block = wrapper(key, cert, before+after, name, kind, **options)
    assert len(block) <= 8192
    return before + b"<" + block.hex().encode().ljust(16384, b"0") + b">" + after


class TestExtendedSignatures(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate

    def signature(self, data, integrity="Match"):
        sig, = self.inspect(data)["Signatures"]
        self.assertEqual(sig["Integrity"], integrity, sig)
        return sig

    def tamper(self, data):
        damaged = data.replace(core.RED, core.RED.replace(b"1 0 0", b"0 1 0"))
        self.assertNotEqual(data, damaged)
        self.signature(damaged, "Mismatch")

    def test_pkcs1_certificate_or_chain_and_actual_digest(self):
        for size in (2048, 3072):
            key = rsa.generate_private_key(65537, size)
            for name in ("sha1", "sha256", "sha384", "sha512"):
                with self.subTest(digest=name, size=size):
                    data = signed(key, name, PKCS1, modern=False)
                    sig = self.signature(data)
                    self.assertEqual(sig["SignatureAlgorithm"], "RSA")
                    self.assertEqual(sig["DigestAlgorithm"], name.upper())
                    self.assertEqual(sig["LegacyDigest"], name == "sha1")
                    self.tamper(data)
        self.signature(data.replace(b"/Cert ", b"/Cext "), "Malformed")

    def test_cms_encapsulated_sha1_and_inner_digest(self):
        key = rsa.generate_private_key(65537, 2048)
        for name in ("sha1", "sha256", "sha512"):
            for attrs in (True, False):
                data = signed(key, name, SHA1, modern=False, attributes=attrs)
                sig = self.signature(data)
                self.assertEqual(sig["DigestAlgorithm"], name.upper())
                self.assertEqual(sig["ImprintAlgorithm"], "SHA1")
                self.assertTrue(sig["ImprintMatches"])
                self.tamper(data)
        self.signature(signed(key, "sha256", SHA1, invalid="imprint"), "Mismatch")

    def test_cms_dsa_signature(self):
        key = dsa.generate_private_key(2048)
        data = signed(key, "sha256", DETACHED, modern=False)
        self.assertEqual(self.signature(data)["SignatureAlgorithm"], "DSA")
        self.tamper(data)

    def test_cms_rsa_sha3_combined_identifiers(self):
        key = rsa.generate_private_key(65537, 2048)
        for name in ("sha3_256", "sha3_384", "sha3_512"):
            data = signed(key, name, levels=(32001,))
            sig = self.signature(data)
            self.assertEqual(sig["SignatureAlgorithm"], "RSA")
            self.assertEqual(sig["DigestAlgorithm"], name.upper().replace("_", "-"))
            self.tamper(data)

    def test_cms_named_curve_matrix(self):
        for curve, widths in [(ec.SECP256R1(), [256]), (ec.SECP384R1(), [384]), (ec.SECP521R1(), [512]),
                              (ec.BrainpoolP256R1(), [256, 384, 512]), (ec.BrainpoolP384R1(), [384, 512]),
                              (ec.BrainpoolP512R1(), [512])]:
            key = ec.generate_private_key(curve)
            for width in widths:
                for prefix in ("sha", "sha3_"):
                    with self.subTest(curve=curve.name, width=width, digest=prefix):
                        levels = (32001, 32002) if prefix == "sha3_" else (32002,)
                        data = signed(key, prefix+str(width), CADES, levels=levels)
                        sig = self.signature(data)
                        self.assertTrue(sig["CurveDigestAllowed"])
                        self.assertEqual(sig["SignatureAlgorithm"], "ECDSA")
                        self.assertEqual(sig["DigestAlgorithm"], sig["SigningCertificateDigestAlgorithm"])
                        self.tamper(data)

    def test_cms_eddsa_pure_and_timestamp(self):
        for cls, name in [(ED[0], "sha512"), (ED[1], "shake_256")]:
            key = cls.generate()
            levels = (32002,) if name == "sha512" else (32001, 32002)
            for kind, attrs in [(DETACHED, True), (DETACHED, False), (CADES, True), (TSA, True)]:
                with self.subTest(digest=name, kind=kind, attrs=attrs):
                    data = signed(key, name, kind, levels=levels, attributes=attrs)
                    sig = self.signature(data)
                    self.assertEqual(sig["SigningCurve"], "Ed25519" if cls == ED[0] else "Ed448")
                    if kind == TSA:
                        self.assertEqual(sig["ImprintAlgorithm"], sig["DigestAlgorithm"])
                    self.tamper(data)
            self.signature(signed(key, "sha256", levels=levels), "Unsupported")
            for mode in ("params", "digest-params"):
                self.signature(signed(key, name, levels=levels, invalid=mode), "Malformed")
        self.signature(signed(key, name, levels=levels, invalid="length"), "Unsupported")
        key = ec.generate_private_key(ec.SECP256R1())
        self.signature(signed(key, "sha256", invalid="algorithm"), "Unsupported")

    def test_signature_extension_usage_and_profile_mismatch(self):
        for key, name, levels in [
                (ED[0].generate(), "sha512", (32002,)),
                (ED[1].generate(), "shake_256", (32001, 32002)),
                (ec.generate_private_key(ec.BrainpoolP512R1()), "sha512", (32002,)),
                (ec.generate_private_key(ec.SECP384R1()), "sha3_384", (32001, 32002)),
                (rsa.generate_private_key(65537, 2048), "sha3_512", (32001,))]:
            data = signed(key, name, levels=levels)
            self.assertEqual(self.validate(data), {})
            self.validate(signed(key, name, levels=levels[:-1]), "SignatureExtension")
            self.validate(data.replace(core.RED, core.RED.replace(b"1 0 0", b"0 1 0")), "SignatureMismatch")
        # A true signature over an unlisted pairing is not a TS 32002 match.
        key = ec.generate_private_key(ec.SECP256R1())
        data = signed(key, "sha512", levels=(32002,))
        self.assertFalse(self.signature(data)["CurveDigestAllowed"])
        self.validate(data, "SignatureCurveDigest")

    def test_signature_deprecated_encodings_by_edition(self):
        key = rsa.generate_private_key(65537, 2048)
        for kind in (SHA1, PKCS1, DETACHED):
            self.assertEqual(self.validate(signed(key, "sha1", kind, modern=False)), {})
            findings = self.validate(signed(key, "sha1", kind, modern=True))
            self.assertEqual(findings["DeprecatedSignature"]["Severity"], "Warning")
        self.validate(signed(key, "sha256", extra=b" /Cert (stray)"), "SignatureCertificate")
        self.validate(signed(key, "sha256", extra=b" /Reason 5 0 R"), "SignatureDirect")

    def test_signature_digest_method_declarations(self):
        def seed(value, levels):
            return checks.base(extra={1: doc.catalog(b"/AcroForm << /Fields [5 0 R] >> " + extensions(levels)),
                5: b"<< /T (approval) /FT /Sig /SV 6 0 R >>",
                6: b"<< /Type /SV /DigestMethod [/" + value + b"] >>"}, v20=True)
        for value in (b"SHA3-256", b"SHA3-384", b"SHA3-512", b"SHAKE256"):
            self.validate(seed(value, (32001,)))
            self.validate(seed(value, ()), "SignatureExtension")
        self.validate(seed(b"SHAKE256-LEN", (32001,)), "SignatureDigestName")
        key = rsa.generate_private_key(65537, 2048)
        ref = b" /Reference [<< /TransformMethod /FieldMDP /DigestMethod /SHA3-256 /Data 1 0 R" \
              b" /TransformParams << /Type /TransformParams /Action /All /V /1.2 >> >>]"
        self.validate(signed(key, extra=ref, levels=(32001,)))
        self.validate(signed(key, extra=ref), "SignatureExtension")
