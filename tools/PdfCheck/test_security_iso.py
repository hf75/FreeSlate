"""Standards-based test vectors for our own password- and certificate-protected PDFs."""
import hashlib
import json
import os
import struct
import subprocess
import unittest
import zlib
from unittest.mock import patch

from cryptography import x509
from cryptography.hazmat.primitives import hashes, padding, serialization
from cryptography.hazmat.primitives.asymmetric import padding as rsa_padding
from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes
from cryptography.hazmat.decrepit.ciphers.algorithms import ARC4
from cryptography.hazmat.primitives.serialization import pkcs7

import test_pdf as core
from test_recipient import identity


def string(data):
    return b"<" + data.hex().encode() + b">"


def secure(contents, extra, entries=b"", rev=6):
    file_id = string(b"test-security-id")
    extra = {3: core.PAGE[:-2] + b"/Resources << >> >>", **extra}
    return core.pdf(contents, extra, entries).replace(
        b"/Root 1 0 R", b"/Root 1 0 R /Encrypt 5 0 R /ID [%s %s]" % (file_id, file_id)
    ).replace(b"%PDF-1.7", b"%PDF-2.0" if rev >= 6 else b"%PDF-1.7")


def cipher(key, data, mode):
    enc = Cipher(algorithms.AES(key), mode).encryptor()
    return enc.update(data) + enc.finalize()


def aes_stream(key, data):
    iv = os.urandom(16)
    pad = padding.PKCS7(128).padder()
    return iv + cipher(key, pad.update(data) + pad.finalize(), modes.CBC(iv))


def legacy(user, owner, entries=b"", identifier=b"test-security-id"):
    # Standard handler revision 4 with AESV2. The supplied bytes are PDFDocEncoding.
    pad = bytes.fromhex("28bf4e5e4e758a4164004e56fffa01082e2e00b6d0683e802f0ca9fe6453697a")
    md5 = lambda data: hashlib.md5(data).digest()

    def digest(data):
        for _ in range(51):
            data = md5(data)
        return data

    def transform(key, data):
        for i in range(20):
            rc = Cipher(ARC4(bytes(byte ^ i for byte in key)), None).encryptor()
            data = rc.update(data) + rc.finalize()
        return data

    padded = (user + pad)[:32]
    o = transform(digest((owner + pad)[:32]), padded)
    file_key = digest(padded + o + struct.pack("<i", -4) + identifier)
    u = transform(file_key, md5(pad + identifier)) + bytes(16)
    d = (b"<< /Filter /Standard /V 4 /R 4 /Length 128 /P -4 /U %s /O %s /StmF /StdCF /StrF /StdCF "
         b"/CF << /StdCF << /CFM /AESV2 /Length 16 /AuthEvent /DocOpen >> >> >>" % (string(u), string(o)))
    key = md5(file_key + b"\x04\x00\x00\x00\x00sAlT")
    return secure(aes_stream(key, core.RED), {5: d}, entries, rev=4)


def standard(user, owner="owner", rev=6, metadata=True, fields=b"/StmF /StdCF /StrF /StdCF", bad_perms=False, permissions=-4):
    # Build exactly the UTF-8 bytes expected after preprocessing. The test
    # supplies the original, unprocessed Unicode spelling to the C# importer.
    file_key = os.urandom(32)

    def derive(password, salt, u):
        h = hashlib.sha256(password + salt + u).digest()
        if rev == 5:
            return h
        n = 0
        while n < 64 or data[-1] > n - 32:
            data = cipher(h[:16], (password + h + u) * 64, modes.CBC(h[16:32]))
            f = [hashlib.sha256, hashlib.sha384, hashlib.sha512][int.from_bytes(data[:16], "big") % 3]
            h = f(data).digest()
            n += 1
        return h[:32]

    def entry(text, u=b""):
        password = text.encode("utf8")[:127]
        salts = os.urandom(16)
        verifier = derive(password, salts[:8], u) + salts
        wrapped = cipher(derive(password, salts[8:], u), file_key, modes.CBC(bytes(16)))
        return verifier, string(wrapped)

    user, ue = entry(user)
    owner, oe = entry(owner, user)
    flag = b"?" if bad_perms else b"T" if metadata else b"F"
    perms = cipher(file_key, struct.pack("<ii", permissions, -1) + flag + b"adb" + os.urandom(4), modes.ECB())
    cfg = (b"<< /Filter /Standard /R %d /V 5 /Length 256 /P %d /U %s /O %s /UE %s /OE %s /Perms %s "
           b"/EncryptMetadata %s %s /CF << /StdCF << /CFM /AESV3 /Length 32 /AuthEvent /DocOpen >> >> >>" %
           (rev, permissions, string(user), string(owner), ue, oe, string(perms), b"true" if metadata else b"false", fields))
    return cfg, file_key


def recipient(cert, seed_only=False, metadata=True):
    seed = os.urandom(20)
    content = seed if seed_only else seed + struct.pack("<i", -4)
    envelope = (pkcs7.PKCS7EnvelopeBuilder().set_data(content).add_recipient(cert)
                .encrypt(serialization.Encoding.DER, [pkcs7.PKCS7Options.Binary]))
    material = seed + envelope + (b"" if metadata else b"\xff" * 4)
    encoded = string(envelope) if seed_only else b"[" + string(envelope) + b"]"
    return (b"<< /CFM /AESV3 /Length 256 /Recipients %s /EncryptMetadata %s >>" %
            (encoded, b"true" if metadata else b"false"), hashlib.sha256(material).digest())


def recipient_filters(cert, stream_cert, explicit):
    stmf, main = recipient(cert)
    other, sub = recipient(stream_cert, seed_only=True)
    strings, info = recipient(cert)
    d = (b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s5 /V 5 /Length 256 /StmF /Main /StrF /Title "
         b"/CF << /Main %s /Other %s /Title %s >> >>" % (stmf, other, strings))
    entries = b"/Filter /Crypt /DecodeParms << /Name /Other >>" if explicit else b""
    extra = {5: d, 6: b"<< /Title %s >>" % string(aes_stream(info, b"Distinct keys"))}
    return secure(aes_stream(sub if explicit else main, core.RED), extra, entries).replace(
        b"/Encrypt 5 0 R", b"/Encrypt 5 0 R /Info 6 0 R")


def oaep_fixture(cert, algorithm, different_mask=False, nonempty_label=False):
    # Encode a single CMS recipient with a subject key identifier. The CMS
    # builder used in the other tests emits an issuer and serial instead.
    def der(tag, data):
        length = len(data)
        n = max(1, (length.bit_length() + 7) // 8)
        size = bytes([length]) if length < 128 else bytes([0x80 | n]) + length.to_bytes(n, "big")
        return bytes([tag]) + size + data

    def seq(data):
        return der(0x30, data)

    def pkcs1(number):
        return der(6, bytes.fromhex("2a864886f70d0101") + bytes([number]))

    def sha2(number):
        return seq(der(6, bytes.fromhex("6086480165030402") + bytes([number])) + b"\x05\x00")

    identifier = cert.extensions.get_extension_for_class(x509.SubjectKeyIdentifier).value.digest
    cek, iv, seed = os.urandom(16), os.urandom(16), os.urandom(20)
    padding_mode = rsa_padding.OAEP(mgf=rsa_padding.MGF1(algorithm), algorithm=algorithm, label=None)
    wrapped = cert.public_key().encrypt(cek, padding_mode)
    params = b""
    if algorithm.digest_size != 20:
        number = {32: 1, 48: 2, 64: 3}[algorithm.digest_size]
        params = der(0xa0, sha2(number))
        params += der(0xa1, seq(pkcs1(8) + sha2(2 if different_mask else number)))
    if nonempty_label:
        params += der(0xa2, seq(pkcs1(9) + der(4, b"unsupported")))
    version_two = b"\x02\x01\x02"
    recipient_id = der(0x80, identifier)
    trans = seq(version_two + recipient_id + seq(pkcs1(7) + seq(params)) + der(4, wrapped))
    aes = seq(der(6, bytes.fromhex("608648016503040102")) + der(4, iv))
    content = cipher(cek, seed + struct.pack("<i", -4) + b"\x08" * 8, modes.CBC(iv))
    encrypted = seq(der(6, bytes.fromhex("2a864886f70d010701")) + aes + der(0x80, content))
    envelope = seq(der(6, bytes.fromhex("2a864886f70d010703")) +
                   der(0xa0, seq(version_two + der(0x31, trans) + encrypted)))
    key = hashlib.sha256(seed + envelope).digest()
    d = (b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s5 /V 5 /Length 256 "
         b"/StmF /DefaultCryptFilter /StrF /DefaultCryptFilter "
         b"/CF << /DefaultCryptFilter << /CFM /AESV3 /Length 256 /Recipients [%s] >> >> >>" % string(envelope))
    return secure(aes_stream(key, core.RED), {5: d})


class TestSecurityIso(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def test_password_pdfdocencoding(self):
        data = legacy(b"\xa0\xa3\x80\x94\xe9", b"\x1a?\x93")
        for password in ("\u20ac\u00a3\u2022\ufb02\u00e9", "\u02c6?\ufb01"):
            self.assertEqual(self.render(data, password=password), (255, 0, 0))
        self.render(data, password="\u02c6\u2603\ufb01", fail="PdfPasswordException")

    def test_password_saslprep_mapping(self):
        for original, normalized in [
            ("I\u00ADX", "IX"), ("\u00aa\u2168", "aIX"),
            ("a\u00a0b\u2007c\u202fd", "a b c d"), ("a\u200b\u200c\u200d\ufeff\ufe0fZ", "aZ"),
            ("e\u0301", "\u00e9"), ("\u0627\u0031\u0628", "\u0627\u0031\u0628"),
            ("\U0002f868", "\U0002136a"), ("\U0001f600", "\U0001f600"),
            ("x" * 126 + "\u00e9abc", "x" * 126 + "\u00e9abc")
        ]:
            with self.subTest(original=ascii(original)):
                d, key = standard(normalized)
                data = secure(aes_stream(key, core.RED), {5: d})
                self.assertEqual(self.render(data, password=original), (255, 0, 0))

    def test_password_prohibited_and_bidi(self):
        for invalid in ("x\007", "a\ue004", "\u06271", "a\u0627", "\u0627a\u0628", "\ufffd", "\u200f", "\U000e0001"):
            with self.subTest(invalid=ascii(invalid)):
                d, key = standard(invalid)
                self.render(secure(aes_stream(key, core.RED), {5: d}), password=invalid, fail="PdfPasswordException")

    def test_owner_password_and_revision_5(self):
        d, key = standard("reader", "IX")
        self.assertEqual(self.render(secure(aes_stream(key, core.RED), {5: d}), password="I\u00adX"), (255, 0, 0))
        d, key = standard("\u2168", rev=5)
        self.assertEqual(self.render(secure(aes_stream(key, core.RED), {5: d}, rev=5), password="\u2168"), (255, 0, 0))

    def test_indirect_crypt_chain_and_identity(self):
        d, key = standard("reader", fields=b"/StmF /Identity /StrF /Identity")
        extra = {5: d, 6: b"[7 0 R /FlateDecode]", 7: b"/Crypt", 8: b"[9 0 R null]",
                 9: b"<< /Type /CryptFilterDecodeParms /Name 10 0 R >>", 10: b"/StdCF"}
        data = secure(aes_stream(key, zlib.compress(core.RED)), extra, b"/Filter 6 0 R /DecodeParms 8 0 R")
        self.assertEqual(self.render(data, password="reader"), (255, 0, 0))
        d, key = standard("reader")
        data = secure(core.RED, {5: d, 6: b"<< >>"}, b"/Filter /Crypt /DecodeParms 6 0 R")
        self.assertEqual(self.render(data, password="reader"), (255, 0, 0))

    def test_crypt_position_and_permission_flag(self):
        d, key = standard("reader")
        for chain in (b"[/FlateDecode /Crypt]", b"[/Crypt /Crypt]"):
            self.render(secure(core.RED, {5: d}, b"/Filter " + chain), password="reader",
                        fail="Crypt must be the first")
        d, key = standard("reader", metadata=False, bad_perms=True)
        self.render(secure(aes_stream(key, core.RED), {5: d}), password="reader", fail="Invalid PDF permissions")

    def test_validate_standard_security_fields(self):
        d, key = standard("reader")
        for invalid in (False, True):
            fields = d
            if invalid:
                # The reader uses /UE here, but the malformed /OE is still reportable.
                fields = fields.replace(b"/OE <", b"/OE <AA").replace(b"/Length 32", b"/Length 256")
                fields = fields.replace(b"/AuthEvent /DocOpen", b"/AuthEvent /Never")
            self.source.write_bytes(secure(aes_stream(key, core.RED), {5: fields}))
            proc = subprocess.run([*core.CHECK, "validate", self.source], capture_output=True, timeout=30,
                                  env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"))
            report = json.loads(proc.stdout)
            errors = {i["Code"] for i in report["Issues"] if i["Clause"] == "7.6"}
            self.assertEqual(errors, {"EncryptionEntrySize", "CryptFilterLength", "CryptAuthEvent"} if invalid else set())
            self.assertEqual(report["Outcome"], "ViolationsFound" if invalid else "NoViolationsDetected")
            self.assertEqual(report["PagesExamined"], 1)

    def test_clear_metadata_and_encrypted_attachments(self):
        attachment = b"attachment \x00 raw"
        xml = (b'<root xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Clear XMP</dc:title></root>')
        d, key = standard("reader", metadata=False, fields=b"/StmF /Identity /StrF /Identity /EFF /StdCF")
        extra = {
            1: core.CATALOG[:-2] + b"/Metadata 6 0 R /Names << /EmbeddedFiles << /Names [(sample.txt) 7 0 R] >> >> >>",
            5: d, 6: core.stream(xml, b"/Type /Metadata /Subtype /XML"),
            7: b"<< /Type /Filespec /F (sample.txt) /EF << /F 8 0 R >> >>",
            8: core.stream(aes_stream(key, attachment), b"/Type 9 0 R"), 9: b"/EmbeddedFile"}
        self.source.write_bytes(secure(core.RED, extra))
        raw = subprocess.check_output([*core.CHECK, "inspect", self.source], timeout=30,
                                      env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"))
        result = json.loads(raw)
        self.assertEqual(result["Title"], "Clear XMP")
        self.assertEqual(result["Attachments"][0]["Hash"], hashlib.sha256(attachment).hexdigest().upper())
        d, key = standard("reader", metadata=False)
        extra = {1: core.CATALOG[:-2] + b"/Metadata 6 0 R >>", 5: d, 6: core.stream(xml, b"/Type 7 0 R /Subtype /XML"),
                 7: b"/Metadata"}
        self.render(secure(aes_stream(key, core.RED), extra), password="reader")
        self.assertEqual(self.info["Title"], "Clear XMP")

    def test_distinct_recipient_filters(self):
        cert, key = identity(128)
        other, _ = identity(129)
        pub, private = self.out / "cert.pem", self.out / "key.pem"
        pub.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
        private.write_bytes(key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                              serialization.NoEncryption()))
        with patch.dict(os.environ, FREESLATE_PDF_CERT_PEM=str(pub), FREESLATE_PDF_KEY_PEM=str(private)):
            for explicit in (True, False):
                self.assertEqual(self.render(recipient_filters(cert, cert, explicit)), (255, 0, 0))
                self.assertEqual(self.info["Title"], "Distinct keys")
            self.render(recipient_filters(cert, other, True), fail="UnauthorizedAccessException")
            self.assertEqual(self.render(recipient_filters(cert, other, False)), (255, 0, 0))

    def test_recipient_key_identifier_and_oaep(self):
        original, key = identity(128)
        cert = (x509.CertificateBuilder().subject_name(original.subject).issuer_name(original.issuer)
                .public_key(key.public_key()).serial_number(128).not_valid_before(original.not_valid_before_utc)
                .not_valid_after(original.not_valid_after_utc)
                .add_extension(x509.SubjectKeyIdentifier.from_public_key(key.public_key()), critical=False)
                .sign(key, hashes.SHA256()))
        pub, private = self.out / "cert.pem", self.out / "key.pem"
        pub.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
        private.write_bytes(key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                              serialization.NoEncryption()))
        with patch.dict(os.environ, FREESLATE_PDF_CERT_PEM=str(pub), FREESLATE_PDF_KEY_PEM=str(private)):
            for algorithm in (hashes.SHA1(), hashes.SHA256(), hashes.SHA384(), hashes.SHA512()):
                with self.subTest(digest=algorithm.name):
                    self.assertEqual(self.render(oaep_fixture(cert, algorithm)), (255, 0, 0))
            self.render(oaep_fixture(cert, hashes.SHA256(), different_mask=True), fail="mask digest")
            self.render(oaep_fixture(cert, hashes.SHA256(), nonempty_label=True), fail="OAEP label")
