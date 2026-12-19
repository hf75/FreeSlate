"""ISO/TS 32003 authenticated PDF objects. Python cryptography supplies the independent AEAD."""
import json
import os
import re
import subprocess
import unittest
import zlib

from cryptography.hazmat.primitives.ciphers.aead import AESGCM

import test_pdf as core
from test_security_iso import aes_stream, secure, standard, string
from test_protected_access import XMP


def packet(key, data, nonce=None):
    nonce = nonce or os.urandom(12)
    return nonce + AESGCM(key).encrypt(nonce, data, None)


def declaration(key, revision=b":2023"):
    return (b"/Extensions << /ISO_ [<< /Type /DeveloperExtensions /BaseVersion /2.0 "
            b"/ExtensionLevel 32003 /ExtensionRevision " + string(packet(key, revision)) +
            b" /URL " + string(packet(key, b"https://www.iso.org/standard/45876.html")) + b" >>] >>")


def protected(*, declared=True, reuse=False, bad=0, clear=False, cbc=False, revision=b":2023", user="reader"):
    cfg, key = standard(user, rev=7, metadata=not clear)
    cfg = cfg.replace(b"/V 5", b"/V 6")
    if not cbc:
        cfg = cfg.replace(b"/AESV3", b"/AESV4")
    def protect(value):
        return aes_stream(key, value) if cbc else packet(key, value)
    extension = declaration(key, revision) if declared and not cbc else b""
    catalog = core.CATALOG[:-2] + extension + b" /Metadata 6 0 R >>"
    stream = protect(zlib.compress(core.RED))
    original = stream
    if bad == 1:
        stream = stream[:-1] + bytes([stream[-1] ^ 1])
    elif bad == 2:
        stream = stream[:13] + bytes([stream[13] ^ 1]) + stream[14:]
    elif bad == 3:
        stream = stream[:27]
    elif bad == 4:
        stream = bytes([stream[0] ^ 1]) + stream[1:]
    value = protect(b"confidential note")
    page = (core.PAGE[:-2] + b"/Resources << >> /LastModified " + string(protect(b"D:20170101120000Z")) +
            b" /Private [" + string(value) + b" " + string(protect(b"")) + b"] >>")
    metadata = XMP if clear else packet(key, XMP, original[:12]) if reuse else protect(XMP)
    extra = {1: catalog, 3: page, 5: cfg, 6: core.stream(metadata, b"/Type /Metadata /Subtype /XML")}
    return secure(stream, extra, b"/Filter /FlateDecode", 7), key, value


class TestGcm(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def issues(self, data):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "validate", self.source], capture_output=True,
                              env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"), timeout=30)
        report = json.loads(proc.stdout)
        return {issue["Code"]: issue for issue in report["Issues"]}

    def test_gcm_ciphertext_strings_streams_and_password_preparation(self):
        for clear in (False, True):
            data, _, _ = protected(clear=clear, user="IX")
            self.assertEqual(self.render(data, password="I\u00adX"), (255, 0, 0))
            self.assertEqual(self.info["Title"], "riverbank")
            self.assertEqual(self.info["AccessRights"]["Principal"], "User")
            self.assertEqual(self.render(data, password="owner"), (255, 0, 0))
            self.assertEqual(self.info["AccessRights"]["Principal"], "Owner")
            self.render(data, password="other", fail="PdfPasswordException")

    def test_gcm_tampered_tag_ciphertext_and_nonce(self):
        for bad in (1, 2, 3, 4):
            with self.subTest(bad=bad):
                data, _, _ = protected(bad=bad)
                self.render(data, password="reader", fail="AES-GCM")
                findings = self.issues(data)
                self.assertTrue(any("AES-GCM" in i["Message"] and i["Severity"] == "Error"
                                    for i in findings.values()), findings)

    def test_gcm_extension_revision_filter_and_nonce_validation(self):
        data, _, _ = protected()
        self.assertFalse([i for i in self.issues(data).values() if i["Severity"] == "Error"])
        for options, code in [({"reuse": True}, "GcmNonceReuse"), ({"declared": False}, "GcmExtension"),
                              ({"revision": b":2022"}, "GcmExtension"), ({"cbc": True}, "GcmFilter")]:
            with self.subTest(options=options):
                issues = self.issues(protected(**options)[0])
                self.assertIn(code, issues)
                self.assertEqual(issues[code]["Severity"], "Error")
        self.assertIn("EncryptionRevision", self.issues(data.replace(b"/R 7", b"/R 6")))

    def test_gcm_rotation_uses_new_nonces_and_authenticated_metadata(self):
        for clear in (True, False):
            data, key, old = protected(clear=clear)
            self.source.write_bytes(data)
            target = self.out / f"rotated-{clear}.pdf"
            proc = subprocess.run([*core.CHECK, "rotate", self.source, target, "1", "90"], capture_output=True,
                                  env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"), timeout=30)
            self.assertEqual(proc.returncode, 0, proc.stderr)
            copy = target.read_bytes()
            self.assertTrue(copy.startswith(data))
            suffix = copy[len(data):]
            self.assertNotIn(old[:12].hex().encode(), suffix.lower())
            self.assertNotIn(b"confidential note", suffix)
            page = suffix.split(b"endobj")[0]
            values = [bytes.fromhex(m.decode()) for m in re.findall(rb"<([a-fA-F0-9]+)>", page)]
            self.assertEqual(len(values), 3)
            def decrypt(buf):
                return AESGCM(key).decrypt(buf[:12], buf[12:], None)
            self.assertEqual([decrypt(b) for b in values[:2]], [b"confidential note", b""])
            self.assertTrue(decrypt(values[-1]).startswith(b"D:"))
            meta = suffix.split(b"stream\n", 1)[1].split(b"\nendstream")[0]
            if not clear:
                self.assertNotIn(b"riverbank", meta)
                values.append(meta)
                meta = decrypt(meta)
            self.assertEqual(len(set(b[:12] for b in values)), len(values))
            self.assertIn(b"riverbank", meta)
            self.assertNotIn("GcmNonceReuse", self.issues(copy))
            self.assertEqual(self.render(copy, password="reader"), (255, 0, 0))

    def test_gcm_public_key_with_encrypted_extension_properties(self):
        from test_recipient import identity
        from cryptography.hazmat.primitives import serialization
        from cryptography.hazmat.primitives.serialization import pkcs7
        import hashlib
        from test_deferred_crypt import TestDeferredCrypt
        cert, key = identity(224)
        seed = os.urandom(20)
        cms = (pkcs7.PKCS7EnvelopeBuilder().set_data(seed + b"\xff\xff\xff\xfc").add_recipient(cert)
               .encrypt(serialization.Encoding.DER, [pkcs7.PKCS7Options.Binary]))
        group = b"<< /CFM /AESV4 /Length 256 /Recipients [" + string(cms) + b"] >>"
        file_key = hashlib.sha256(seed + cms).digest()
        cfg = (b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s5 /Length 256 /V 6 "
               b"/StmF /DefaultCryptFilter /StrF /DefaultCryptFilter /CF << /DefaultCryptFilter " +
               group + b" >> >>")
        catalog = core.CATALOG[:-2] + declaration(file_key) + b" >>"
        data = secure(packet(file_key, core.RED), {1: catalog, 5: cfg})
        with TestDeferredCrypt.credentials(self, (cert, key)):
            self.assertEqual(self.render(data), (255, 0, 0))
            self.assertEqual(self.info["AccessRights"]["Principal"], "Recipient")
            self.assertEqual(self.issues(data), {})
        with TestDeferredCrypt.credentials(self, identity(225)):
            self.render(data, fail="recipient")
