"""Independent MuPDF permissions and operation-level checks."""
import hashlib
from itertools import product
import json
import os
import struct
import subprocess
import unittest

import pymupdf as mu
from cryptography.hazmat.decrepit.ciphers.algorithms import ARC4
from cryptography.hazmat.primitives.ciphers import Cipher

import test_pdf as core
from test_security_iso import aes_stream, secure, standard, string
from test_more import widgets
import test_crypto_filters as recipients


def encrypted(method, permissions, source=None):
    with mu.open(stream=source or core.pdf(), filetype="pdf") as doc:
        return doc.tobytes(encryption=method, permissions=permissions, owner_pw="owner", user_pw="reader")


class TestAccessRights(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    findings = recipients.TestCryptoFilters.findings

    def test_password_roles_and_revision_two_reserved_bits(self):
        for method in (mu.PDF_ENCRYPT_RC4_40, mu.PDF_ENCRYPT_RC4_128, mu.PDF_ENCRYPT_AES_128, mu.PDF_ENCRYPT_AES_256):
            data = encrypted(method, mu.PDF_PERM_PRINT)
            with mu.open(stream=data, filetype="pdf") as ref:
                self.assertTrue(ref.authenticate("reader"))
                word = ref.permissions
            for role in ("reader", "owner"):
                with self.subTest(method=method, role=role):
                    self.assertEqual(self.render(data, password=role), (255, 0, 0))
                    self.assertEqual(self.info["Permissions"], word)
                    r = self.info["AccessRights"]
                    self.assertEqual(r["Principal"], "User" if role == "reader" else "Owner")
                    self.assertEqual(r["CanPrintHighQuality"], role == "owner" or method == mu.PDF_ENCRYPT_RC4_40)
                    self.assertTrue(r["CanPrint"])
                    for key in ("CanCopy", "CanFillForms", "CanModify", "CanChangeEncryption", "CanAssemble"):
                        self.assertEqual(r[key], role == "owner", key)

    def test_handler_roles_gate_print_and_copy_across_revisions(self):
        for method in (mu.PDF_ENCRYPT_RC4_40, mu.PDF_ENCRYPT_RC4_128, mu.PDF_ENCRYPT_AES_128, mu.PDF_ENCRYPT_AES_256):
            data = encrypted(method, mu.PDF_PERM_COPY)
            self.source.write_bytes(data)
            for role in ("reader","owner"):
                with self.subTest(method=method,role=role):
                    env = dict(os.environ, FREESLATE_PDF_PASSWORD=role)
                    proc = subprocess.run([*core.CHECK,"render",self.source,self.out,"72","1","--export"],
                                          capture_output=True,timeout=30,env=env)
                    self.assertEqual(proc.returncode,0,proc.stderr)
                    rights = json.loads(proc.stdout)["AccessRights"]
                    self.assertTrue(rights["CanCopy"])
                    self.assertEqual(rights["CanPrint"],role=="owner")
                    target = self.out / f"proof-{method}-{role}.pdf"
                    proc = subprocess.run([*core.CHECK,"print-copy",self.source,target],
                                          capture_output=True,timeout=30,env=env)
                    self.assertEqual(proc.returncode,0 if role=="owner" else 3,proc.stderr)
                    self.assertEqual(target.exists(),role=="owner")
                    if target.exists():
                        with mu.open(target) as copy:
                            self.assertEqual(len(copy),1)
                            self.assertFalse(copy.is_repaired)
                    self.assertEqual(self.source.read_bytes(),data)

    def test_independent_form_fill_and_copy_permissions(self):
        for bits in (mu.PDF_PERM_FORM, mu.PDF_PERM_COPY, mu.PDF_PERM_ANNOTATE, mu.PDF_PERM_ASSEMBLE):
            data = encrypted(mu.PDF_ENCRYPT_AES_256, bits, widgets())
            self.source.write_bytes(data)
            env = dict(os.environ, FREESLATE_PDF_PASSWORD="reader")
            for opts, expected in [(["--check-view", "--set", "order.name", "NEW"], bits in (mu.PDF_PERM_FORM, mu.PDF_PERM_ANNOTATE)),
                                   (["--export"], bits == mu.PDF_PERM_COPY)]:
                proc = subprocess.run([*core.CHECK, "render", self.source, self.out, "72", "1", *opts],
                                      capture_output=True, timeout=30, env=env)
                if expected:
                    self.assertEqual(proc.returncode, 0, proc.stderr)
                    self.assertFalse(json.loads(proc.stdout)["AccessRights"]["CanEditForms"])
                else:
                    self.assertIn(b"PDF permissions prohibit", proc.stderr)

    def test_limited_print_is_raster_only_and_disabled_print_creates_nothing(self):
        for level, flag in enumerate([0, mu.PDF_PERM_PRINT, mu.PDF_PERM_PRINT | mu.PDF_PERM_PRINT_HQ]):
            data = encrypted(mu.PDF_ENCRYPT_AES_128, flag)
            self.source.write_bytes(data)
            target = self.out / f"print-{level}.pdf"
            result = subprocess.run([*core.CHECK, "print-copy", self.source, target], capture_output=True, timeout=30,
                                    env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"))
            self.assertEqual(result.returncode, 0 if flag else 3, result.stderr)
            if not flag:
                self.assertFalse(target.exists())
                continue
            with mu.open(target) as copy:
                self.assertFalse(copy.is_repaired)
                self.assertEqual(len(copy), 1)
                page = copy[0]
                self.assertEqual(page.rect, mu.Rect(0, 0, 120, 90))
                self.assertEqual(page.get_pixmap().pixel(60, 45), (255, 0, 0))
                if level == 1:
                    image, = page.get_images()
                    self.assertEqual(image[2:4], (240, 180))
                    self.assertFalse(page.get_text())
                    for drawing in page.get_drawings():
                        # The print surface may include an opaque white paper background.
                        self.assertEqual(drawing["rect"], page.rect)
                        self.assertEqual(drawing["fill"], (1, 1, 1))
                        self.assertEqual(drawing["type"], "f")
                        self.assertEqual(drawing["fill_opacity"], 1)
                else:
                    self.assertTrue(any(d["fill"] == (1, 0, 0) for d in page.get_drawings()))

    def test_recipient_all_permissions_and_modern_accessibility(self):
        from test_recipient import identity
        self.cert, self.key = identity(133)
        with recipients.TestCryptoFilters.recipient(self):
            for edition, word in [("1.7", -4096), ("2.0", -4096), ("2.0", -4094)]:
                self.render(recipients.protected(self.cert, edition, permissions=word))
                rights = self.info["AccessRights"]
                self.assertEqual(rights["CanExtractForAccessibility"], edition == "2.0")
                self.assertEqual(rights["CanCopy"], word == -4094)
                self.assertEqual(rights["CanChangeEncryption"], word == -4094)

    def test_s3_and_s4_recipient_revision_rights(self):
        from test_recipient import identity
        self.cert, self.key = identity(134)
        with recipients.TestCryptoFilters.recipient(self):
            for sub, bits in [(3, 40), (4, 128)]:
                # The upper ones in this R2 print-only word become effective
                # fill, assembly and accessibility permissions with R3.
                for word in (-60, -3900):
                    seed = os.urandom(20)
                    cms = recipients.rc2_envelope(self.cert, seed + struct.pack("<i", word), 58)
                    key = hashlib.sha1(seed + cms).digest()[:bits // 8]
                    object_key = hashlib.md5(key + (4).to_bytes(5, "little")).digest()[:len(key) + 5]
                    cipher = Cipher(ARC4(object_key), None).encryptor()
                    content = cipher.update(core.RED) + cipher.finalize()
                    crypto = (b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s%d /V %d "
                              b"/Length %d /Recipients [%s] >>" % (sub, sub - 2, bits, string(cms)))
                    data = secure(content, {5: crypto}, rev=4)
                    self.assertEqual(self.render(data), (255, 0, 0))
                    rights = self.info["AccessRights"]
                    self.assertEqual(self.info["Permissions"], word)
                    self.assertTrue(rights["CanPrint"])
                    self.assertEqual(rights["CanPrintHighQuality"], sub == 3 or word == -60)
                    for key in ("CanFillForms", "CanAssemble", "CanExtractForAccessibility"):
                        self.assertEqual(rights[key], sub == 4 and word == -60, key)

    def test_password_accessibility_reader_and_writer_by_edition(self):
        for word in (-3900, -3388):
            cfg, key = standard("reader", permissions=word)
            for edition in ("1.7", "2.0", "promoted"):
                extra = {5: cfg}
                if edition == "promoted":
                    extra[1] = core.CATALOG[:-2] + b"/Version /2.0 >>"
                data = secure(aes_stream(key, core.RED), extra, rev=6 if edition == "2.0" else 4)
                self.assertEqual(self.render(data, password="reader"), (255, 0, 0))
                self.assertFalse(self.info["AccessRights"]["CanCopy"])
                self.assertEqual(self.info["AccessRights"]["CanExtractForAccessibility"],
                                 edition != "1.7" or word == -3388)
                self.assertEqual("EncryptionPermissions" in self.findings(data),
                                 edition != "1.7" and word == -3900)

    def test_recipient_accessibility_writer_by_edition(self):
        from test_recipient import identity
        self.cert, self.key = identity(135)
        with recipients.TestCryptoFilters.recipient(self):
            for edition in ("1.7", "2.0", "promoted"):
                for word in (-3900, -3388):
                    data = recipients.protected(self.cert, edition, permissions=word)
                    self.assertEqual("RecipientPermissions" in self.findings(data),
                                     edition != "1.7" and word == -3900)

    def test_security_integers_reject_integral_reals(self):
        cfg, key = standard("reader")
        content = aes_stream(key, core.RED)
        self.assertFalse(self.findings(secure(content, {5: cfg})))
        for entry, code in [(b"/P -4", "EncryptionPermissions"), (b"/R 6", "EncryptionRevision"),
                            (b"/V 5", "EncryptionVersion"), (b"/Length 256", "EncryptionKeyLength"),
                            (b"/Length 32", "CryptFilterLength")]:
            with self.subTest(entry=entry):
                data = secure(content, {5: cfg.replace(entry, entry + b".0")})
                self.assertEqual(self.findings(data), {code})

    def check_print_usage(self, source, view, expected):
        for edition, quality in product(("1.7", "2.0"), (0, mu.PDF_PERM_PRINT_HQ)):
            with self.subTest(edition=edition, high_quality=bool(quality)):
                data = encrypted(mu.PDF_ENCRYPT_AES_128, mu.PDF_PERM_PRINT | quality, source)
                # Exercise the same annotation and layer logic in both editions.
                data = b"%PDF-" + edition.encode("ascii") + data[8:]
                self.assertEqual(self.render(data, password="reader"), view)
                self.assertEqual(self.info["Version"], edition)
                target = self.out / f"usage-{edition}-{quality}.pdf"
                result = subprocess.run([*core.CHECK, "print-copy", self.source, target], capture_output=True, timeout=30,
                                        env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"))
                self.assertEqual(result.returncode, 0, result.stderr)
                with mu.open(target) as copy:
                    self.assertFalse(copy.is_repaired)
                    self.assertEqual(copy[0].get_pixmap().pixel(60, 45), expected)

    def test_print_file_uses_print_annotation_flags(self):
        from test_appearance_iso import annotations, SQUARE, paint, RED, BLUE
        # The red annotation is print-only. The blue one is view-only.
        # The final green one is hidden even though its print flag is set.
        source = annotations(SQUARE + b"/F 36 /AP << /N 8 0 R >>", SQUARE + b"/F 0 /AP << /N 9 0 R >>",
                             SQUARE + b"/F 6 /AP << /N 10 0 R >>",
                             more={8: paint(b"1 0 0"), 9: paint(b"0 0 1"), 10: paint(b"0 1 0")})
        self.check_print_usage(source, BLUE, RED)

    def test_print_file_respects_optional_content_usage(self):
        from test_document import catalog, page
        groups = b"/OCProperties << /OCGs [5 0 R 6 0 R] /D << /AS [" + (
            b"<< /Event /View /Category [/View] /OCGs [5 0 R 6 0 R] >> "
            b"<< /Event /Print /Category [/Print] /OCGs [5 0 R 6 0 R] >>] >> >>")
        drawing = (b"/OC /P BDC 1 0 0 rg 0 0 120 90 re f EMC "
                   b"/OC /V BDC 0 0 1 rg 0 0 120 90 re f EMC")
        source = core.pdf(drawing, {
            1: catalog(groups),
            3: page(b"/Resources << /Properties << /P 5 0 R /V 6 0 R >> >>"),
            5: b"<< /Type /OCG /Name (Paper) /Usage << /View << /ViewState /OFF >> /Print << /PrintState /ON >> >> >>",
            6: b"<< /Type /OCG /Name (View) /Usage << /View << /ViewState /ON >> /Print << /PrintState /OFF >> >> >>"})
        self.check_print_usage(source, (0, 0, 255), (255, 0, 0))
