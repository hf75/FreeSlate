"""Independently generated recipient envelopes and PDF crypt filter declarations."""
import hashlib
import json
import os
import struct
import subprocess
import unittest
from unittest.mock import patch

from cryptography.hazmat.decrepit.ciphers.algorithms import RC2
from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.primitives.ciphers import Cipher, modes
from cryptography.hazmat.primitives.serialization import pkcs7

import test_pdf as core
from test_recipient import identity
from test_security_iso import secure, standard, aes_stream, string
from test_timestamp import der, seq, oid, integer


PERMISSIONS = -3388  # 0xfffff2c4, deliberately asymmetric


def rc2_envelope(cert, plain, version):
    key, iv = os.urandom(16), os.urandom(8)
    wrapped = cert.public_key().encrypt(key, padding.PKCS1v15())
    sid = seq(cert.issuer.public_bytes(), integer(cert.serial_number))
    transport = seq(integer(0), sid, seq(oid("2a864886f70d010101"), b"\x05\x00"), der(4, wrapped))
    enc = Cipher(RC2(key), modes.CBC(iv)).encryptor()
    ciphertext = enc.update(plain + b"\x08" * 8) + enc.finalize()
    algorithm = seq(oid("2a864886f70d0302"), seq(integer(version), der(4, iv)))
    content = seq(oid("2a864886f70d010701"), algorithm, der(0x80, ciphertext))
    return seq(oid("2a864886f70d010703"), der(0xa0, seq(integer(0), der(0x31, transport), content)))


def protected(cert, edition="2.0", *, rc2_version=None, declared_length=128, permissions=PERMISSIONS,
              trailing=False, name=b"DefaultCryptFilter"):
    # PDF 1.7 §7.6.4.3 vs. the PDF 2.0 correction to §7.6.5.4.
    seed = os.urandom(20)
    content = seed + struct.pack("<i" if edition == "1.7" else ">i", permissions)
    if rc2_version is None:
        envelope = (pkcs7.PKCS7EnvelopeBuilder().set_data(content).add_recipient(cert)
                    .encrypt(serialization.Encoding.DER, [pkcs7.PKCS7Options.Binary]))
    else:
        envelope = rc2_envelope(cert, content, rc2_version)
    if trailing:
        envelope += b"\x05\x00"
    file_key = hashlib.sha1(seed + envelope).digest()[:16]
    key = hashlib.md5(file_key + b"\x04\x00\x00\x00\x00sAlT").digest()
    d = (b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s5 /V 4 /Length 128 "
         b"/StmF /%s /StrF /%s /CF << /%s << /Type /CryptFilter /CFM /AESV2 /Length %d "
         b"/Recipients [%s] >> >> >>" % (name, name, name, declared_length, string(envelope)))
    if edition == "1.7":
        d = d[:-2] + b" /P %d >>" % permissions
    extra = {5: d}
    if edition == "promoted":
        extra[1] = core.CATALOG[:-2] + b"/Version /2.0 >>"
    return secure(aes_stream(key, core.RED), extra, rev=6 if edition == "2.0" else 4)


class TestCryptoFilters(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    @classmethod
    def setUpClass(cls):
        cls.cert, cls.key = identity(12)

    def recipient(self):
        pub, private = self.out / "cert.pem", self.out / "key.pem"
        pub.write_bytes(self.cert.public_bytes(serialization.Encoding.PEM))
        private.write_bytes(self.key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                                   serialization.NoEncryption()))
        return patch.dict(os.environ, FREESLATE_PDF_CERT_PEM=str(pub), FREESLATE_PDF_KEY_PEM=str(private))

    def findings(self, data):
        self.source.write_bytes(data)
        result = subprocess.run([*core.CHECK, "validate", self.source], capture_output=True, timeout=30,
                                env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"))
        report = json.loads(result.stdout)
        self.assertEqual(report["PagesExamined"], 1, report)
        return {issue["Code"] for issue in report["Issues"] if issue["Clause"] in ("7.6", "7.4.10")}

    def test_public_key_permission_byte_order_follows_effective_version(self):
        with self.recipient():
            for edition in ("1.7", "2.0", "promoted"):
                with self.subTest(edition=edition):
                    data = protected(self.cert, edition)
                    self.assertEqual(self.render(data), (255, 0, 0))
                    self.assertEqual(self.info["Permissions"], PERMISSIONS)
                    self.assertEqual(self.info["Version"], "1.7" if edition == "1.7" else "2.0")
                    self.assertFalse(self.findings(data))

    def test_legacy_rc2_cbc_recipient_and_parameter_length(self):
        with self.recipient():
            self.assertEqual(self.render(protected(self.cert, "1.7", rc2_version=58)), (255, 0, 0))
            self.assertEqual(self.info["Permissions"], PERMISSIONS)
            self.render(protected(self.cert, "1.7", rc2_version=120), fail="RC2 effective key length")

    def test_recipient_envelope_rejects_trailing_data(self):
        with self.recipient():
            self.render(protected(self.cert, trailing=True), fail="Malformed PDF recipient envelope")

    def test_public_key_reserved_bits_filter_name_and_length(self):
        with self.recipient():
            data = protected(self.cert, permissions=4, declared_length=16, name=b"Other")
            self.assertEqual(self.findings(data), {"RecipientPermissions", "CryptFilterLength", "RecipientCryptFilter"})

    def test_crypt_filter_and_decode_parameter_types(self):
        d, key = standard("reader")
        entries = b"/Filter /Crypt /DecodeParms << /Name /StdCF /Type /CryptFilterDecodeParms >>"
        data = aes_stream(key, core.RED)
        self.assertFalse(self.findings(secure(data, {5: d}, entries)))
        changed = d.replace(b"/CFM /AESV3", b"/Type /Other /CFM /AESV3")
        self.assertEqual(self.findings(secure(data, {5: changed}, entries.replace(b"/CryptFilterDecodeParms", b"/Other"))),
                         {"CryptFilterType", "CryptParameterType"})

    def test_standard_filter_name_length_and_authorization_event(self):
        d, key = standard("reader")
        changes = [(b"/Length 32", b"", "CryptFilterLength"),
                   (b"/Length 32", b"/Length /No", "CryptFilterLength"),
                   (b"/Length 256", b"/Length 128", "EncryptionKeyLength"),
                   (b"/DocOpen", b"/EFOpen", "CryptAuthEvent"),
                   (b"/StdCF", b"/Other", "StandardCryptFilter")]
        for old, new, code in changes:
            with self.subTest(code=code):
                self.assertEqual(self.findings(secure(aes_stream(key, core.RED), {5: d.replace(old, new)})), {code})


if __name__ == "__main__":
    unittest.main()
