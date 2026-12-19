"""Public pages, independent payload recipients and per-request authorization."""
import hashlib
import json
import os
import subprocess
import unittest
import zlib
from unittest.mock import patch

from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.serialization import pkcs7

import test_pdf as core
from test_recipient import identity, encrypted
from test_security_iso import aes_stream, secure, standard, string

PAYLOADS = [b"default attachment", b"second recipient", b"public document"]


def fixture(a, b, version):
    def group(cert, number):
        seed = os.urandom(20)
        cms = (pkcs7.PKCS7EnvelopeBuilder().set_data(seed).add_recipient(cert)
               .encrypt(serialization.Encoding.DER, [pkcs7.PKCS7Options.Binary]))
        cfg = (b"<< /AuthEvent /EFOpen /CFM /AESV%d /Length %d /Recipients %s >>" %
               (version - 2, 128 if version == 4 else 256, string(cms)))
        if version == 5:
            return cfg, hashlib.sha256(seed + cms).digest()
        key = hashlib.sha1(seed + cms).digest()[:16]
        return cfg, hashlib.md5(key + number.to_bytes(3, "little") + b"\x00\x00sAlT").digest()

    first, key = group(a, 6)
    second, other = group(b, 7)
    d = (b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s5 /V %d /Length %d "
         b"/StmF /Identity /StrF /Identity /EFF /DefEmbeddedFile "
         b"/CF << /DefEmbeddedFile %s /Second %s >> >>" %
         (version, 128 if version == 4 else 256, first, second))
    return attachments(d, key, other)


def attachments(d, key, other):
    entries = b"/Type /EmbeddedFile /Subtype /text#2Fplain "
    files = b" ".join(b"(%d) << /Type /Filespec /F (%d.txt) /EF << /F %d 0 R >> >>" % (i, i, 6+i) for i in range(3))
    extra = {1: core.CATALOG[:-2] + b"/Names << /EmbeddedFiles << /Names [" + files + b"] >> >> >>", 5: d,
             6: core.stream(aes_stream(key, PAYLOADS[0]), entries),
             7: core.stream(aes_stream(other, zlib.compress(PAYLOADS[1])), entries +
                            b"/Filter [/Crypt /FlateDecode] /DecodeParms [<< /Name /Second >> null]"),
             8: core.stream(PAYLOADS[2], entries + b"/Filter /Crypt /DecodeParms << /Name /Identity >>")}
    return secure(core.RED, extra, rev=6 if b"/V 5" in d else 4)


class TestDeferredCrypt(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    @classmethod
    def setUpClass(cls):
        cls.a, cls.b, cls.c = (identity(i) for i in (121, 122, 123))

    def credentials(self, pair):
        cert, key = pair
        pub, private = self.out / "cert.pem", self.out / "key.pem"
        pub.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
        private.write_bytes(key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                              serialization.NoEncryption()))
        return patch.dict(os.environ, FREESLATE_PDF_CERT_PEM=str(pub), FREESLATE_PDF_KEY_PEM=str(private))

    def access(self):
        return json.loads(subprocess.check_output([*core.CHECK, "attachment-access", self.source], timeout=30))

    def test_deferred_recipient_is_scoped_to_filter_and_one_read(self):
        hashes = [hashlib.sha256(data).hexdigest().upper() for data in PAYLOADS]
        for version in (4, 5):
            data = fixture(self.a[0], self.b[0], version)
            self.assertEqual(self.render(data), (255, 0, 0))
            self.assertEqual([x["RequiresRecipient"] for x in self.access()], [True, True, False])
            for i, pair in enumerate((self.a, self.b, self.c)):
                with self.credentials(pair):
                    rows = self.access()
                    for j, row in enumerate(rows):
                        self.assertEqual(row["Requested"], hashes[j] if j in (i, 2) else None)
                        self.assertEqual(row["Initial"], hashes[2] if j == 2 else None)
                        self.assertEqual(row["After"], row["Initial"])

    def test_deferred_validation_reports_only_unavailable_payloads(self):
        self.source.write_bytes(fixture(self.a[0], self.b[0], 5))
        with self.credentials(self.a):
            proc = core.probe("validate", self.source, timeout=30)
        report = json.loads(proc.stdout)
        self.assertFalse(report["Completed"])
        self.assertEqual(report["PagesExamined"], 1)
        unavailable = [i for i in report["Issues"] if i["Code"] == "CredentialsRequired"]
        self.assertIn(7, {i["ObjectNumber"] for i in unavailable})
        self.assertNotIn(6, {i["ObjectNumber"] for i in unavailable})
        self.assertTrue(all(i["Severity"] == "Limitation" for i in unavailable))

    def test_document_filter_overrides_efopen_trigger(self):
        for version in (4, 5):
            data = encrypted(self.a[0], version, True).replace(b"/CFM /AES", b"/AuthEvent /EFOpen /CFM /AES")
            # Rebuild offsets after lengthening the encryption dictionary.
            data = data.rsplit(b"startxref\n", 1)[0] + b"startxref\n%d\n%%%%EOF\n" % data.index(b"xref\n")
            self.render(data, fail="UnauthorizedAccessException")
            with self.credentials(self.b):
                self.render(data, fail="UnauthorizedAccessException")
            with self.credentials(self.a):
                self.assertEqual(self.render(data), (255, 0, 0))
                self.assertFalse(self.info["Warnings"])

    def test_standard_identity_and_eff_combinations(self):
        for revision in (5, 6):
            cfg, key = standard("reader", rev=revision, fields=b"/StmF /Identity /StrF /Identity /EFF /StdCF")
            data = attachments(cfg, key, key).replace(b"/Name /Second", b"/Name /StdCF ")
            self.source.write_bytes(data)
            with patch.dict(os.environ, FREESLATE_PDF_PASSWORD="reader"):
                records = self.access()
            self.assertEqual([row["Requested"] for row in records],
                             [hashlib.sha256(data).hexdigest().upper() for data in PAYLOADS])
