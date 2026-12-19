"""Public access policy and encrypted incremental changes across security revisions."""
import hashlib
import json
import os
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
from test_access_rights import encrypted
from test_security_iso import aes_stream, secure, standard

METHODS = (mu.PDF_ENCRYPT_RC4_40, mu.PDF_ENCRYPT_RC4_128, mu.PDF_ENCRYPT_AES_128, mu.PDF_ENCRYPT_AES_256)
XMP = (b'<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
       b'<rdf:Description xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmp="http://ns.adobe.com/xap/1.0/" '
       b'rdf:about="" xmp:ModifyDate="2017-02-04T12:55:01Z"><dc:title><rdf:Alt><rdf:li xml:lang="x-default">riverbank</rdf:li></rdf:Alt></dc:title>'
       b'</rdf:Description></rdf:RDF></x:xmpmeta>')
TEXT = core.RED + b" BT /F1 10 Tf 10 5 Td (find the needle here) Tj ET"


def source():
    image = core.stream(b"\x33", b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /Width 1 /Height 1 /BitsPerComponent 8")
    page = (core.PAGE[:-2] + b"/Annots [7 0 R] /Thumb 9 0 R /Resources << /Font << /F1 10 0 R >> >> "
            b"/LastModified (D:20170204125501Z) /Private [(first secret) << /Second <5365636F6E6420736563726574> >>] >>")
    catalog = core.CATALOG[:-2] + (b"/Metadata 11 0 R /Names << /EmbeddedFiles << /Names [(local) 5 0 R] >> >> >>")
    return core.pdf(TEXT, {
        1: catalog, 3: page,
        5: b"<< /Type /Filespec /F (local.bin) /Thumb 9 0 R /EF << /F 6 0 R >> >>",
        6: core.stream(b"payload", b"/Type /EmbeddedFile /Params << /Size 7 /Mac << /ResFork 12 0 R >> >>"),
        7: b"<< /Type /Annot /Subtype /Sound /Sound 8 0 R /Rect [1 1 4 4] >>",
        8: core.stream(b"\x01\x05\xff", b"/Type /Sound /R 8000"),
        9: image, 10: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        11: core.stream(XMP, b"/Type /Metadata /Subtype /XML"),
        12: core.stream(b"resource-fork"),
        13: b"<< /Author (Sensitive Author) /ModDate (D:20170204125501Z) >>",
    }).replace(b"/Root 1 0 R >>", b"/Root 1 0 R /Info 13 0 R >>")


def modern(rev, clear, *, identity=False, permissions=-3904, explicit=False):
    cfg, key = standard("reader", rev=rev, metadata=not clear, permissions=permissions,
                        fields=b"/StmF /StdCF /StrF /StdCF /EFF /StdCF")
    filters = (b"/Filter /Crypt /DecodeParms << /Name /Identity >>" if identity else
               b"/Filter /Crypt /DecodeParms << /Name /StdCF >>" if explicit else b"")
    meta = XMP if identity or clear and not explicit else aes_stream(key, XMP)
    cat = core.CATALOG[:-2] + b"/Metadata 6 0 R /Names << /EmbeddedFiles << /Names [<" + aes_stream(key, b"a").hex().encode() + b"> 7 0 R] >> >> >>"
    return secure(aes_stream(key, TEXT), {
        1: cat, 3: core.PAGE[:-2] + b"/Resources << /Font << /F1 9 0 R >> >> >>", 5: cfg,
        6: core.stream(meta, b"/Type /Metadata /Subtype /XML " + filters),
        7: b"<< /Type /Filespec /F <" + aes_stream(key, b"local.bin").hex().encode() + b"> /EF << /F 8 0 R >> >>",
        8: core.stream(aes_stream(key, b"payload"), b"/Type /EmbeddedFile"),
        9: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
    }, rev=rev)


class TestProtectedAccess(unittest.TestCase):
    setUp = core.TestImport.setUp

    def command(self, data, command, *args, role="reader", success=True):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, command, self.source, *args], env=dict(os.environ, FREESLATE_PDF_PASSWORD=role),
                              capture_output=True, timeout=30)
        self.assertEqual(proc.returncode == 0, success, proc.stderr)
        return proc

    def access(self, data, role="reader"):
        info = json.loads(self.command(data, "access", role=role).stdout)
        self.assertEqual(info["Hits"], 1)
        self.assertEqual(info["Previews"], int(info["AccessRights"]["CanCopy"]))
        return info

    def test_password_public_extraction_operations(self):
        for method in METHODS:
            for grant, role in [(0, "reader"), (0, "owner"), (mu.PDF_PERM_COPY, "reader")]:
                with self.subTest(method=method, grant=grant, role=role):
                    data = encrypted(method, grant, source())
                    info = self.access(data, role)
                    allow = role == "owner" or grant != 0
                    self.assertEqual(info["AccessRights"]["CanCopy"], allow)
                    ops = info["Operations"]
                    self.assertTrue({"text", "logical", "html", "structure", "media0", "wave0", "attachment0",
                                     "fork0", "thumbnail", "attachmentThumbnail0", "printScene"} <= ops.keys())
                    for op, value in ops.items():
                        self.assertEqual(value, info["AccessRights"]["CanExtractForAccessibility"]
                                         if op == "assistive" else allow, op)

    def test_password_explicit_and_default_metadata_exclusions(self):
        for rev in (5, 6):
            for clear, identity, explicit in [(False, False, False), (True, False, False),
                                               (False, True, False), (True, False, True)]:
                with self.subTest(rev=rev, clear=clear, identity=identity, explicit=explicit):
                    data = modern(rev, clear, identity=identity, explicit=explicit)
                    info = self.access(data)
                    self.assertEqual(info["Title"], "riverbank")
                    ops = info["Operations"]
                    self.assertFalse(ops["text"])
                    self.assertFalse(ops["attachment0"])
                    self.assertEqual(ops["metadata"], identity or clear and not explicit)
                    self.assertEqual(ops["assistive"], rev == 6)
                    self.assertTrue(all(self.access(data, "owner")["Operations"].values()))

    def test_password_refusal_precedes_output_creation(self):
        data = encrypted(mu.PDF_ENCRYPT_AES_128, mu.PDF_PERM_FORM, source())
        folder = self.out / "products"
        dest = self.out / "private"
        for command, args in [("render", [folder]), ("render", [folder, "--export"]),
                              ("extract-media", ["0", "0", dest]), ("extract-media", ["0", "0", dest, "--wave"]),
                              ("render", [folder, "--xfdf-out", dest])]:
            self.command(data, command, *args, success=False)
            self.assertFalse(folder.exists())
            self.assertFalse(dest.exists())
        state = self.command(data, "render", folder, "72", "1", "--check-view")
        self.assertEqual(json.loads(state.stdout)["DisplaySample"], [255, 0, 0])
        self.assertFalse(folder.exists())

    def rotation(self, data, role="reader", allow=True, angle=90):
        target = self.out / (hashlib.sha256(data).hexdigest() + role + str(angle) + ".pdf")
        result = self.command(data, "rotate", target, "1", str(angle), role=role, success=allow)
        self.assertEqual(self.source.read_bytes(), data)
        if not allow:
            self.assertFalse(target.exists())
            self.assertIn(b"prohibit page assembly", result.stderr)
            return
        saved = target.read_bytes()
        self.assertTrue(saved.startswith(data))
        suffix = saved[len(data):]
        self.assertIn(b"/Prev ", suffix)
        self.assertIn(b"/Encrypt", suffix)
        self.assertIn(b"/Rotate " + str(angle).encode(), suffix)
        self.assertNotIn(b"(D:", suffix)
        self.assertNotIn(b"first secret", suffix)
        self.assertNotIn(b"Sensitive Author", suffix)
        self.assertNotIn(b"Second secret".hex().encode().upper(), suffix.upper())
        with mu.open(stream=saved, filetype="pdf") as doc:
            self.assertTrue(doc.needs_pass)
            self.assertFalse(doc.authenticate("unrelated"))
            self.assertTrue(doc.authenticate(role))
            self.assertFalse(doc.is_repaired)
            self.assertEqual(doc.version_count, 2)
            self.assertEqual(doc[0].rotation, angle)
            self.assertIn("needle", doc[0].get_text())
        self.assertEqual(self.access(saved, role)["Title"], "riverbank")
        return saved

    def test_password_rotation_preserves_history_and_protection(self):
        for method in METHODS:
            for packed in (False, True):
                with self.subTest(method=method, packed=packed):
                    with mu.open(stream=source(), filetype="pdf") as doc:
                        data = doc.tobytes(encryption=method, permissions=mu.PDF_PERM_MODIFY | mu.PDF_PERM_ASSEMBLE,
                                           owner_pw="owner", user_pw="reader", use_objstms=int(packed))
                    saved = self.rotation(data)
                    suffix = saved[len(data):]
                    self.assertNotIn(b"riverbank", suffix)
                    self.assertIn(b"/ModDate", suffix)
                    self.assertIn(b"/LastModified", suffix)
                    self.assertIn(b"/Metadata", suffix)
                    with mu.open(stream=saved, filetype="pdf") as doc:
                        doc.authenticate("owner")
                        self.assertEqual(doc.metadata["author"], "Sensitive Author")
                        self.assertEqual(doc.embfile_get(0), b"payload")
                        self.assertIn("riverbank", doc.get_xml_metadata())
                        self.assertNotIn("2017-02-04", doc.get_xml_metadata())
                        entries = doc.xref_get_key(doc[0].xref, "Private")[1]
                        self.assertIn("first secret", entries)
                        self.assertIn("Second secret", entries)

    def test_password_rotation_grants_independent_of_extraction(self):
        for method in METHODS:
            data = encrypted(method, mu.PDF_PERM_COPY, source())
            self.rotation(data, allow=False)
            self.rotation(data, "owner")
        for rev in (5, 6):
            for clear, identity in ((False, False), (True, False), (False, True)):
                with self.subTest(rev=rev, clear=clear, identity=identity):
                    data = modern(rev, clear, identity=identity, permissions=-2368)
                    saved = self.rotation(data)
                    suffix = saved[len(data):]
                    self.assertEqual(b"riverbank" in suffix, clear or identity)
                    self.assertEqual(b"/Name /Identity" in suffix, clear or identity)
                    ops = self.access(saved)["Operations"]
                    self.assertFalse(ops["text"])
                    self.assertTrue(ops["assistive"])
                    self.assertEqual(ops["metadata"], clear or identity)

    def test_password_recovery_does_not_drop_access_controls(self):
        data = modern(6, False)
        # Discard only the trailer. The security handler dictionary and
        # encrypted streams are still present and must not be used as plaintext.
        broken = data.split(b"trailer\n")[0]
        bad = self.command(broken, "render", self.out / "refused", success=False)
        self.assertIn(b"missing encryption parameters", bad.stderr)
        self.assertFalse((self.out / "refused").exists())
        issues = self.command(broken, "validate", success=False)
        self.assertIn("RecoveredEncryption", {i["Code"] for i in json.loads(issues.stdout)["Issues"]})
        # Same spelling in an unrelated page string has no bearing on the recovery.
        ordinary = core.pdf(core.RED, {3: core.PAGE[:-2] + b"/Private (/AuthCode /Encrypt) >>"})
        self.command(ordinary.split(b"xref")[0], "render", self.out / "plain")
        self.assertTrue((self.out / "plain" / "page-1.png").is_file())
