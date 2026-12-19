"""Self-signed test data exercises byte integrity only. No trust store is used."""
import datetime
import unittest
import test_document
import test_pdf as core
from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import ec, padding, rsa
from cryptography.hazmat.primitives.serialization import pkcs7


def signed(key, attributes=True, algorithm=None, rsa_padding=None):
    name = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, "FreeSlate test")])
    now = datetime.datetime.now(datetime.timezone.utc)
    cert = (x509.CertificateBuilder().subject_name(name).issuer_name(name).public_key(key.public_key())
            .serial_number(0xff).not_valid_before(now).not_valid_after(now + datetime.timedelta(hours=1))
            .sign(key, hashes.SHA256()))
    gap = b"<" + b"0" * 8192 + b">"
    placeholder = b"0 0000000000 0000000000 0000000000"
    pdf = core.pdf(extra={
        1: test_document.catalog(b"/AcroForm << /Fields [5 0 R] >>"),
        5: b"<< /T (approval) /FT /Sig /V 6 0 R >>",
        6: b"<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached "
           b"/ByteRange [" + placeholder + b"] /Contents " + gap + b" >>"})
    before, after = pdf.split(gap)
    end = len(before) + len(gap)
    ranges = b"0 %010d %010d %010d" % (len(before), end, len(after))
    before = before.replace(placeholder, ranges)
    options = [pkcs7.PKCS7Options.Binary, pkcs7.PKCS7Options.DetachedSignature]
    if not attributes:
        options.append(pkcs7.PKCS7Options.NoAttributes)
    signature = (pkcs7.PKCS7SignatureBuilder().set_data(before + after)
                 .add_signer(cert, key, algorithm or hashes.SHA256(), rsa_padding=rsa_padding)
                 .sign(serialization.Encoding.DER, options))
    return before + b"<" + signature.hex().encode().ljust(8192, b"0") + b">" + after, ranges


class TestSignatures(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = test_document.TestDocument.inspect

    def test_rsa_pss_integrity(self):
        key = rsa.generate_private_key(65537, 2048)
        for algorithm in [hashes.SHA256(), hashes.SHA384(), hashes.SHA512()]:
            pss = padding.PSS(mgf=padding.MGF1(algorithm), salt_length=algorithm.digest_size)
            for attributes in [True, False]:
                with self.subTest(hash=algorithm.name, attributes=attributes):
                    data, _ = signed(key, attributes, algorithm, pss)
                    sig = self.inspect(data)["Signatures"][0]
                    self.assertEqual((sig["Integrity"], sig["DigestAlgorithm"]), ("Match", algorithm.name.upper()))
                    self.assertTrue(sig["CoversCurrentFile"])
                    self.assertEqual(len(sig["CertificateSha256"]), 64)
                    changed = data.replace(core.RED, core.RED.replace(b"1 0 0", b"0 1 0"))
                    self.assertEqual(self.inspect(changed)["Signatures"][0]["Integrity"], "Mismatch")

    def test_rsa_pss_unsupported_parameters(self):
        key = rsa.generate_private_key(65537, 2048)
        for mask_hash, size in [(hashes.SHA256(), 20), (hashes.SHA256(), 31), (hashes.SHA384(), 32)]:
            with self.subTest(mgf=mask_hash.name, salt=size):
                pss = padding.PSS(mgf=padding.MGF1(mask_hash), salt_length=size)
                data, _ = signed(key, rsa_padding=pss)
                self.assertEqual(self.inspect(data)["Signatures"][0]["Integrity"], "Unsupported")

    def test_rsa_pss_requires_matching_identifiers(self):
        key = rsa.generate_private_key(65537, 2048)
        pss = padding.PSS(mgf=padding.MGF1(hashes.SHA256()), salt_length=32)
        data, _ = signed(key, rsa_padding=pss)
        # Only mutate SignerInfo.signatureAlgorithm, outside the signed bytes.
        # The signature would still verify if the declared parameters were ignored.
        prefix, pss_oid, params = data.partition(b"06092a864886f70d01010a")
        self.assertTrue(pss_oid)
        for old, new in [(b"0609608648016503040201", b"0609608648016503040202"),  # SHA-384
                         (b"06092a864886f70d010108", b"06092a864886f70d010109"),  # not MGF1
                         (b"a203020120", b"a20302011f"),  # different salt length
                         (b"a203020120", b"a303020102")]:  # no salt, unknown trailer
            with self.subTest(field=old, replacement=new):
                self.assertIn(old, params)
                changed = prefix + pss_oid + params.replace(old, new, 1)
                self.assertEqual(self.inspect(changed)["Signatures"][0]["Integrity"], "Unsupported")

    def test_detached_integrity(self):
        for key in [rsa.generate_private_key(65537, 2048), ec.generate_private_key(ec.SECP256R1())]:
            for attributes in [True, False]:
                with self.subTest(key=type(key), attributes=attributes):
                    data, ranges = signed(key, attributes)
                    sig = self.inspect(data)["Signatures"][0]
                    self.assertEqual((sig["Integrity"], sig["Field"]), ("Match", "approval"))
                    self.assertTrue(sig["CoversCurrentFile"])
                    self.assertEqual(sig["SignedLength"], len(data))
                    self.assertEqual(len(sig["CertificateSha256"]), 64)
                    tampered = data.replace(core.RED, core.RED.replace(b"1 0 0", b"0 1 0"))
                    self.assertEqual(self.inspect(tampered)["Signatures"][0]["Integrity"], "Mismatch")
                    changed = self.inspect(data + b"\n% further update\n")["Signatures"][0]
                    self.assertEqual(changed["Integrity"], "Match")
                    self.assertFalse(changed["CoversCurrentFile"])
                    invalid = data.replace(ranges, b"1" + ranges[1:])
                    self.assertEqual(self.inspect(invalid)["Signatures"][0]["Integrity"], "InvalidByteRange")


if __name__ == "__main__":
    unittest.main()
