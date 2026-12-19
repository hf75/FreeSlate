"""Independent CMS recipient lists and effective permissions for PDF crypt filters."""
import datetime
import hashlib
import json
import os
import struct
import subprocess
import unittest

from cryptography import x509
from cryptography.hazmat.primitives import hashes, keywrap, serialization
from cryptography.hazmat.primitives.asymmetric import ec, rsa
from cryptography.hazmat.primitives.kdf.x963kdf import X963KDF
from cryptography.hazmat.primitives.serialization import pkcs7

import test_pdf as core
from test_timestamp import der, seq, oid, integer
from test_recipient import identity
import test_deferred_crypt as dc
from test_security_iso import aes_stream, secure, string


def make_cert(curve, serial=51, allowed=True):
    key = ec.generate_private_key(curve) if curve else rsa.generate_private_key(65537, 2048)
    name = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, "CMS recipient fixture")])
    now = datetime.datetime.now(datetime.timezone.utc)
    usage = x509.KeyUsage(not allowed, False, allowed and not curve, False, bool(curve and allowed),
                          False, False, False, False)
    cert = (x509.CertificateBuilder().subject_name(name).issuer_name(name).public_key(key.public_key())
            .serial_number(serial).not_valid_before(now).not_valid_after(now + datetime.timedelta(hours=1))
            .add_extension(x509.SubjectKeyIdentifier.from_public_key(key.public_key()), critical=False)
            .add_extension(usage, critical=True).sign(key, hashes.SHA256()))
    return cert, key


def ecdh(cert, plain, *, digest=None, length=16, ski=False, ukm=b"context", cofactor=False,
         padded=False, parameter="absent", damaged=None):
    private = ec.generate_private_key(cert.public_key().curve)
    secret = private.exchange(ec.ECDH(), cert.public_key())
    digest = digest or hashes.SHA256()
    wrap = (length - 16) // 8 * 20 + (8 if padded else 5)
    wrap_info = seq(oid("6086480165030401%02x" % wrap))
    context = der(0xa0, der(4, ukm)) if ukm is not None else b""
    shared = seq(wrap_info, context, der(0xa2, der(4, struct.pack(">I", length*8))))
    kek = X963KDF(algorithm=digest, length=length, sharedinfo=shared).derive(secret)
    cek = os.urandom(32)
    wrapped = (keywrap.aes_key_wrap_with_padding if padded else keywrap.aes_key_wrap)(kek, cek)
    if damaged == "integrity":
        wrapped = wrapped[:-1] + bytes([wrapped[-1] ^ 1])
    if damaged == "length":
        wrapped = wrapped[1:]
    if digest.name == "sha1":
        agreement = oid("2b81051086483f0003" if cofactor else "2b81051086483f0002")
    else:
        suffix = {"sha256": 1, "sha384": 2, "sha512": 3}[digest.name]
        agreement = oid(("2b8104010e" if cofactor else "2b8104010b") + "%02x" % suffix)
    point = private.public_key().public_bytes(serialization.Encoding.X962, serialization.PublicFormat.UncompressedPoint)
    if damaged == "point":
        point = b"\x04" + bytes(len(point)-1)
    curve = {"secp256r1": "2a8648ce3d030107", "secp384r1": "2b81040022", "secp521r1": "2b81040023"}[private.curve.name]
    parameters = {"absent": b"", "null": b"\x05\x00", "named": oid(curve), "wrong": oid("2b81040023")}[parameter]
    origin = der(0xa0, der(0xa1, seq(oid("2a8648ce3d0201"), parameters), der(3, b"\x00" + point)))
    sid = (der(0xa0, der(4, cert.extensions.get_extension_for_class(x509.SubjectKeyIdentifier).value.digest))
           if ski else seq(cert.issuer.public_bytes(), integer(cert.serial_number)))
    unknown = seq(seq(cert.issuer.public_bytes(), integer(17)), der(4, os.urandom(len(wrapped))))
    target = seq(sid, der(4, wrapped))
    records = seq(unknown, target, target if damaged == "duplicate" else b"")
    ukm_info = der(0xa1, der(4, ukm)) if ukm is not None else b""
    kari = der(0xa1, integer(3), origin, ukm_info, seq(agreement, wrap_info), records)
    cipher = aes_stream(cek, plain)
    body = seq(oid("2a864886f70d010701"), seq(oid("60864801650304012a"), der(4, cipher[:16])), der(0x80, cipher[16:]))
    return seq(oid("2a864886f70d010703"), der(0xa0, seq(integer(2), der(0x31, kari), body)))


def cms(cert, plain):
    return (pkcs7.PKCS7EnvelopeBuilder().set_data(plain).add_recipient(cert)
            .encrypt(serialization.Encoding.DER, [pkcs7.PKCS7Options.Binary]))


def group(cert, words, wrap=cms, modern=True, deferred=False):
    seed = os.urandom(20)
    blocks = [wrap(cert, seed + struct.pack(">i" if modern else "<i", word)) for word in words]
    envelopes = b"[" + b" ".join(string(b) for b in blocks) + b"]"
    trigger = b"/AuthEvent /EFOpen " if deferred else b""
    return (b"<< /CFM /AESV3 /Length 256 " + trigger + b"/Recipients " + envelopes + b" >>",
            hashlib.sha256(seed + b"".join(blocks)).digest())


def public(cert, wrap=cms, words=(-4,)):
    main, key = group(cert, words, wrap)
    cfg = (b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s5 /Length 256 /V 5 "
           b"/StmF /DefaultCryptFilter /StrF /DefaultCryptFilter /CF << /DefaultCryptFilter " + main + b" >> >>")
    return secure(aes_stream(key, core.RED), {5: cfg})


def mixed(cert, stream, strings, payload, modern=True, reverse=False, deferred=False):
    st, st_key = group(cert, [stream], modern=modern)
    text, str_key = group(cert, [strings], modern=modern)
    file, file_key = group(cert, [payload], modern=modern, deferred=deferred)
    controls = [b"/Stm " + st, b"/Str " + text, b"/Payload " + file]
    cfg = (b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s5 /Length 256 /V 5 "
           b"/StmF /Stm /StrF /Str /EFF /Payload /CF << " + b" ".join(controls[::-1] if reverse else controls) + b" >> >>")
    title = string(aes_stream(str_key, b"Test attachment"))
    name = string(aes_stream(str_key, b"payload.bin"))
    return secure(aes_stream(st_key, core.RED), {
        1: core.CATALOG[:-2] + b"/Names << /EmbeddedFiles << /Names [" + title + b" 6 0 R] >> >> >>",
        5: cfg, 6: b"<< /Type /Filespec /F " + name + b" /EF << /F 7 0 R >> >>",
        7: core.stream(aes_stream(file_key, b"attachment"), b"/Type /EmbeddedFile")
    }, rev=6 if modern else 4)


class TestKeyAgreement(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    credentials = dc.TestDeferredCrypt.credentials

    def test_recipient_ecdh_curves_wrap_modes_and_identifiers(self):
        for curve in (ec.SECP256R1(), ec.SECP384R1(), ec.SECP521R1()):
            cert, key = make_cert(curve)
            with self.credentials((cert, key)):
                for options in [dict(ukm=None, length=16), dict(ski=True, length=24, digest=hashes.SHA384(), parameter="named"),
                                dict(cofactor=True, digest=hashes.SHA512(), length=32, parameter="null"),
                                dict(digest=hashes.SHA1(), length=32, padded=True)]:
                    with self.subTest(curve=curve.name, options=options):
                        data = public(cert, lambda c, p: ecdh(c, p, **options))
                        self.assertEqual(self.render(data), (255, 0, 0))
                        self.assertEqual(self.info["Permissions"], -4)
                        self.assertTrue(self.info["AccessRights"]["CanCopy"])

    def test_recipient_ecdh_identity_and_integrity_controls(self):
        cert, key = make_cert(ec.SECP256R1())
        with self.credentials((cert, key)):
            for mode, failure in [("point", "recipient"), ("integrity", "recipient"), ("length", "wrapped"),
                                  ("duplicate", "Duplicate matching")]:
                with self.subTest(mode=mode):
                    self.render(public(cert, lambda c, p: ecdh(c, p, damaged=mode)), fail=failure)
            self.render(public(cert, lambda c, p: ecdh(c, p, parameter="wrong")), fail="Mismatched")
        with self.credentials(make_cert(ec.SECP256R1(), 18)):
            self.render(public(cert, ecdh), fail="not a PDF recipient")
            self.render(public(cert, lambda c, p: ecdh(c, p, ski=True)), fail="not a PDF recipient")

    def test_recipient_negative_serial_cannot_alias_positive(self):
        from test_crypto_filters import rc2_envelope
        cert, key = identity(134)
        with self.credentials((cert, key)):
            def wrap(c, p):
                envelope = rc2_envelope(c, p, 58)
                tag = integer(c.serial_number)
                self.assertEqual(tag, b"\x02\x02\x00\x86")
                return envelope.replace(tag, b"\x02\x02\xff\x76", 1)
            self.render(public(cert, wrap), fail="serial number")

    def test_recipient_key_usage(self):
        for curve in (None, ec.SECP256R1()):
            cert, key = make_cert(curve, allowed=False)
            with self.credentials((cert, key)):
                self.render(public(cert, ecdh if curve else cms), fail="key usage")

    def test_recipient_first_matching_permission_list(self):
        pair = identity(73)
        with self.credentials(pair):
            for words in ((-3388, -4), (-4, -3388), (-4094, -3388)):
                self.assertEqual(self.render(public(pair[0], words=words)), (255, 0, 0))
                self.assertEqual(self.info["Permissions"], words[0])
                self.assertEqual(self.info["AccessRights"]["CanCopy"], words[0] != -3388)

    def test_recipient_stream_string_and_payload_grant_intersections(self):
        pair = identity(76)
        with self.credentials(pair):
            for modern in (False, True):
                for stream, strings, payload in ((-4094, -3388, -4), (-3388, -4094, -4), (-4, -4, -3388),
                                                 (-4094, -4, -4), (-4, -4, -4094)):
                    with self.subTest(modern=modern, grants=(stream, strings, payload)):
                        data = mixed(pair[0], stream, strings, payload, modern, reverse=modern)
                        self.source.write_bytes(data)
                        result = json.loads(subprocess.check_output([*core.CHECK, "access", self.source], timeout=30))
                        allow = -3388 not in (stream, strings)
                        self.assertEqual(result["AccessRights"]["CanCopy"], allow)
                        self.assertFalse(result["AccessRights"]["CanChangeEncryption"])
                        self.assertEqual(result["Operations"]["text"], allow)
                        for name in ("attachment0", "fork0"):
                            self.assertEqual(result["Operations"][name], allow and payload != -3388)
