"""CMS recipients and content keys made independently with cryptography, without external stores."""
import datetime
import hashlib
import os
import struct
import unittest
from unittest.mock import patch
from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization, padding
from cryptography.hazmat.primitives.asymmetric import rsa
from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes
from cryptography.hazmat.primitives.serialization import pkcs7
import test_pdf as core


def identity(number):
    key = rsa.generate_private_key(65537, 2048)
    name = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, "Ephemeral test")])
    now = datetime.datetime.now(datetime.timezone.utc)
    cert = (x509.CertificateBuilder().subject_name(name).issuer_name(name).public_key(key.public_key())
            .serial_number(number).not_valid_before(now).not_valid_after(now + datetime.timedelta(hours=1))
            .sign(key, hashes.SHA256()))
    return cert, key


def encrypted(cert, version, metadata, explicit=False):
    seed = os.urandom(20)
    envelope = (pkcs7.PKCS7EnvelopeBuilder().set_data(seed + struct.pack("<i", -4)).add_recipient(cert)
                .encrypt(serialization.Encoding.DER, [pkcs7.PKCS7Options.Binary]))
    material = seed + envelope + (b"" if metadata else b"\xff" * 4)
    if version == 4:
        document_key = hashlib.sha1(material).digest()[:16]
        key = hashlib.md5(document_key + b"\x04\x00\x00\x00\x00sAlT").digest()
    else:
        key = hashlib.sha256(material).digest()
    iv = os.urandom(16)
    pad = padding.PKCS7(128).padder()
    encryptor = Cipher(algorithms.AES(key), modes.CBC(iv)).encryptor()
    data = iv + encryptor.update(pad.update(core.RED) + pad.finalize()) + encryptor.finalize()
    cf = (b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s5 /V %d /Length %d /StmF /CF1 /StrF /CF1 "
          b"/CF << /CF1 << /CFM /AESV%d /EncryptMetadata %s /Recipients [<%s>] >> >> >>" %
          (version, 8 * len(key), version - 2, b"true" if metadata else b"false", envelope.hex().encode()))
    filters = b"/Filter [/Crypt] /DecodeParms [<< /Name /CF1 >>]" if explicit else b""
    return core.pdf(data, {5: cf}, filters).replace(b"/Root 1 0 R", b"/Root 1 0 R /Encrypt 5 0 R")


class TestRecipient(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def test_recipient(self):
        cert, key = identity(128)
        other, _ = identity(129)
        pub, private = self.out / "cert.pem", self.out / "key.pem"
        pub.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
        private.write_bytes(key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                              serialization.NoEncryption()))
        self.render(encrypted(cert, 4, True), fail="UnauthorizedAccessException")
        with patch.dict(os.environ, FREESLATE_PDF_CERT_PEM=str(pub), FREESLATE_PDF_KEY_PEM=str(private)):
            for version in (4, 5):
                for metadata in (True, False):
                    with self.subTest(version=version, metadata=metadata):
                        self.assertEqual(self.render(encrypted(cert, version, metadata, not metadata)), (255, 0, 0))
                        self.assertEqual(self.info["Permissions"], -4)
            self.render(encrypted(other, 4, True), fail="UnauthorizedAccessException")


if __name__ == "__main__":
    unittest.main()
