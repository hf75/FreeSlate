"""Complete copies: the same pages in a new file, without what earlier saves left behind."""
import base64
from io import BytesIO
import json
import os
import re
import subprocess
import unittest
import zlib

from cryptography.hazmat.primitives import serialization
import pymupdf as mu
import pypdf

import check_session
from page_compare import differences
import test_pdf as core
import test_document as doc
import test_deferred_crypt as deferred
import test_private_filter as private
from test_access_rights import encrypted
from test_form_save import FONT, textbox
from test_pdf_mac import case as sealed
from test_recipient import encrypted as for_recipient, identity
from test_revisions import update
from test_security_iso import aes_stream, legacy, secure, standard
from test_signature_algorithms import certificate
from test_signature_changes import initial
from test_validation import base

TEXT = b"BT /F 14 Tf 8 60 Td (Some words) Tj ET 0 0 1 rg 10 10 40 20 re f"


def written(content=TEXT, extra=None, **options):
    return base(content, {3: doc.page(b"/Resources << /Font << /F 5 0 R >> >>"), 5: FONT, **(extra or {})}, **options)


class TestFullCopy(unittest.TestCase):
    setUp = core.TestImport.setUp

    def copy(self, data, fail=None, passwords=("", ""), compare=True, **options):
        """The complete copy as bytes. Every page has to look and read as before."""
        self.source.write_bytes(data)
        if passwords[0]:
            options["Password"] = passwords[0]
        request = self.out / "copy.json"
        request.write_text(json.dumps(options), encoding="utf-8")
        target = self.out / f"copy-{len(list(self.out.glob('copy-*.pdf')))}.pdf"
        p = None if fail else check_session.revision(core.CHECK, self.source, request, timeout=60, verb="check-full-copy")
        if p is None:
            p = subprocess.run([*core.CHECK, "full-copy", self.source, target, request], capture_output=True, timeout=60)
        else:
            target.write_bytes(p.revision)
        self.assertEqual(self.source.read_bytes(), data)
        if fail:
            self.assertEqual(p.returncode, 2, p.stderr)
            self.assertIn(fail, p.stderr.decode("utf-8"))
            self.assertFalse(target.exists())
            return None
        self.assertEqual(p.returncode, 0, p.stderr)
        result = target.read_bytes()
        self.assertEqual(result.count(b"startxref\n"), 1)
        if compare:
            self.assertEqual(differences(data, result, passwords=passwords, dpi=72), [])
        return result

    def read(self, data, password=None, strict=True):
        reader = pypdf.PdfReader(BytesIO(data), strict=strict)
        if reader.is_encrypted and password is not None:
            self.assertTrue(reader.decrypt(password))
        return reader

    def findings(self, data):
        self.source.write_bytes(data)
        report = json.loads(core.probe("validate", self.source, timeout=30).stdout)
        self.assertTrue(report["Completed"])
        return {(i["Clause"], i["Code"], i["Severity"]) for i in report["Issues"]}

    def test_pages_are_the_same_and_the_file_is_sound(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                result = self.copy(written(v20=modern))
                self.assertTrue(result.startswith(b"%PDF-2.0" if modern else b"%PDF-1.7"))
                self.assertLessEqual(self.findings(result), self.findings(written(v20=modern)))
                self.assertEqual(self.read(result).pages[0].extract_text(), "Some words")
        # The packed form of a source is kept, and so is its table.
        self.assertIn(b"/Type/XRef", self.copy(core.compressed()))
        self.assertNotIn(b"/Type/XRef", self.copy(core.pdf()))

    def test_earlier_revisions_and_deleted_objects_stay_behind(self):
        first = written(b"BT /F 14 Tf 8 60 Td (Secret draft) Tj ET")
        data = update(first, 4, core.stream(TEXT), size=6)
        self.assertIn(b"Secret draft", data)
        result = self.copy(data)
        self.assertNotIn(b"Secret", result)
        self.assertNotIn(b"/Prev", result)
        self.assertLess(len(result), len(data))
        # Objects that nobody names any more are not a part of the document.
        result = self.copy(written(extra={6: core.stream(b"% Orphan", b"/Type /EmbeddedFile"), 7: b"(Loose text)"}))
        self.assertNotIn(b"Orphan", result)
        self.assertNotIn(b"Loose", result)

    def test_a_deleted_page_does_not_come_back(self):
        note = b"/Annots [6 0 R] "
        data = written(extra={
            3: doc.page(b"/Resources << /Font << /F 5 0 R >> >> " + note),
            6: b"<< /Type /Annot /Subtype /Link /Rect [0 0 20 20] /Dest [7 0 R /Fit] >>",
            7: b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 120 90] /Contents 8 0 R /Resources << /Font << /F 5 0 R >> >> >>",
            8: core.stream(b"BT /F 14 Tf 8 60 Td (Deleted page) Tj ET")})
        result = self.copy(data)
        self.assertNotIn(b"Deleted page", result)
        self.assertEqual(len(re.findall(rb"/Type/Page\b", result)), 1)
        self.assertIn(b"/Dest[null /Fit]", result)

    def test_damaged_files_get_a_correct_directory(self):
        good = written()
        start = good.index(b"xref\n0")
        damaged = {
            "missing": good[:start],
            "shifted": re.sub(rb"startxref\n\d+", b"startxref\n17", good),
            "table": good.replace(b" 00000 n \n", b" 00000 x \n"),
            "length": good.replace(b"/Length %d" % len(TEXT), b"/Length %d" % (len(TEXT)+400)),
        }
        for name, data in damaged.items():
            with self.subTest(name=name):
                result = self.copy(data)
                with mu.open(stream=result, filetype="pdf") as out:
                    self.assertFalse(out.is_repaired)
                    self.assertEqual(out[0].get_text().strip(), "Some words")
                self.assertEqual(self.read(result).pages[0].extract_text(), "Some words")
                self.assertLessEqual(self.findings(result), self.findings(good))

    def test_page_tree_is_put_in_order(self):
        # Direct nodes and annotations, a missing type, a wrong parent and count.
        leaf = b"<< /MediaBox [0 0 120 90] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> "
        data = written(extra={
            2: b"<< /Type /Pages /Count 9 /Kids [3 0 R << /Type /Pages /Count 1 /Kids [ " + leaf + b"/Type /Page >> ] >>] "
               b"/MediaBox [0 0 120 90] >>",
            3: leaf + b"/Parent 4 0 R /Type /Page /Annots [null << /Type /Annot /Subtype /Square /Rect [5 5 20 20] /C [1 0 0] >>] >>"})
        # Neither of the two other readers follows such a tree in the source.
        result = self.copy(data, compare=False)
        reader = self.read(result)
        self.assertEqual(len(reader.pages), 2)
        root = reader.trailer["/Root"]["/Pages"]
        self.assertEqual(root["/Count"], 2)
        self.assertEqual(root["/Kids"][1].get_object()["/Count"], 1)
        for page in reader.pages:
            self.assertEqual(page.extract_text(), "Some words")
            self.assertIsInstance(page.raw_get("/Parent"), pypdf.generic.IndirectObject)
        self.assertEqual(reader.pages[0].raw_get("/Parent").idnum, reader.trailer["/Root"].raw_get("/Pages").idnum)
        self.assertEqual(len(reader.pages[0]["/Annots"]), 1)
        self.assertIsInstance(reader.pages[0]["/Annots"][0], pypdf.generic.IndirectObject)
        with mu.open(stream=result, filetype="pdf") as out:
            self.assertEqual([p.get_text().strip() for p in out], ["Some words"]*2)

    def test_values_keep_their_notation(self):
        entry = (b"/Exact [1.0 0.10 -.5 12345678901234567890 (a\\(b\\)\\\\ \\r\\n\\000\\377) <> <0a0d> /A#20B#2F /C#23 true null] "
                 b"/Loose 6 0 R /Chain 7 0 R /Gone 99 0 R ")
        result = self.copy(written(extra={
            1: doc.catalog(entry), 6: b"[8 0 R 1.0 null]", 7: b"6 0 R", 8: b"/Name"}))
        flat = re.sub(rb"\s+", b" ", result)
        self.assertIn(b"1.0 0.1 -0.5 12345678901234567890", flat)
        self.assertNotIn(b"/Gone", flat)
        self.assertIn(b"/A#20B#2F /C#23 true null]", flat)
        values = self.read(result).trailer["/Root"]["/Exact"]
        self.assertEqual([bytes(values[i].original_bytes) for i in (4, 5, 6)], [b"a(b)\\ \r\n\0\xff", b"", b"\n\r"])
        root = self.read(result).trailer["/Root"]
        self.assertEqual([x.get_object() for x in root["/Loose"]], ["/Name", 1.0, pypdf.generic.NullObject()])
        self.assertEqual(root.raw_get("/Chain"), root.raw_get("/Loose"))

    def test_passwords_stay_as_they_are(self):
        for method in (mu.PDF_ENCRYPT_RC4_40, mu.PDF_ENCRYPT_RC4_128, mu.PDF_ENCRYPT_AES_128, mu.PDF_ENCRYPT_AES_256):
            data = encrypted(method, mu.PDF_PERM_PRINT | mu.PDF_PERM_MODIFY, written())
            for password in ("owner", "reader"):
                with self.subTest(method=method, password=password):
                    result = self.copy(data, passwords=(password, "reader"))
                    self.assertNotIn(b"Some words", result)
                    with mu.open(stream=result, filetype="pdf") as out:
                        self.assertTrue(out.needs_pass)
                        self.assertFalse(out.authenticate("wrong"))
                        self.assertEqual(out.authenticate("owner"), 4)
                    for role in ("reader", "owner"):
                        self.assertEqual(self.read(result, role).pages[0].extract_text(), "Some words")
                    with mu.open(stream=data, filetype="pdf") as a, mu.open(stream=result, filetype="pdf") as b:
                        a.authenticate("reader")
                        b.authenticate("reader")
                        self.assertEqual(a.permissions, b.permissions)

    def test_passwords_can_be_removed(self):
        for method in (mu.PDF_ENCRYPT_RC4_40, mu.PDF_ENCRYPT_AES_128, mu.PDF_ENCRYPT_AES_256):
            data = encrypted(method, 0, written())
            with self.subTest(method=method):
                result = self.copy(data, passwords=("owner", ""), Unprotected=True)
                self.assertNotIn(b"/Encrypt", result)
                self.assertEqual(self.read(result).pages[0].extract_text(), "Some words")
                self.copy(data, "owner password", passwords=("reader", ""), Unprotected=True)
                self.copy(data, "owner password", passwords=("reader", ""), Single="new")
                self.copy(data, "permissions prohibit", passwords=("reader", ""))
                self.copy(data, "PdfPasswordException", passwords=("wrong", ""), Unprotected=True)

    def test_new_passwords_and_permissions(self):
        for modern in (False, True):
            for legacy_key in (False, True):
                with self.subTest(modern=modern, aes128=legacy_key):
                    result = self.copy(written(v20=modern), passwords=("", "open"), Owner="master", Open="open",
                                       Permissions=["Print", "FillForms"], Aes128=legacy_key)
                    self.assertNotIn(b"Some words", result)
                    with mu.open(stream=result, filetype="pdf") as out:
                        self.assertEqual(out.authenticate("open"), 2)
                        self.assertTrue(out.permissions & mu.PDF_PERM_PRINT)
                        self.assertFalse(out.permissions & (mu.PDF_PERM_COPY | mu.PDF_PERM_MODIFY))
                        self.assertEqual(out.authenticate("master"), 4)
                        self.assertIn("128" if legacy_key else "256", out.metadata["encryption"])
                    reader = self.read(result, "open")
                    self.assertEqual(reader.pages[0].extract_text(), "Some words")
                    # The stronger key is an extension before PDF 2.0.
                    self.assertEqual("/Extensions" in reader.trailer["/Root"], not modern and not legacy_key)
                    # The engine itself can take the protection off again.
                    self.copy(result, passwords=("master", ""), Unprotected=True)

    def test_one_password_gives_all_rights(self):
        for legacy_key in (False, True):
            with self.subTest(aes128=legacy_key):
                result = self.copy(written(), passwords=("", "only one"), Single="only one", Aes128=legacy_key)
                self.copy(result, passwords=("only one", ""), Unprotected=True)
        # An empty opening password lets everybody read, the owner still decides.
        result = self.copy(written(), Owner="master", Open="", Permissions=["Print"])
        self.copy(result, "owner password", Unprotected=True)
        self.copy(result, passwords=("master", ""), Unprotected=True)
        for wrong in (dict(Owner="same", Open="same"), dict(Owner="x"*40, Aes128=True)):
            self.copy(written(), "ArgumentException", **wrong)

    def test_metadata_in_clear_and_filters_of_the_old_key(self):
        entry = b"/Metadata 6 0 R /Names << /EmbeddedFiles << /Names [(a) << /Type /Filespec /F (a.txt) /EF << /F 7 0 R >> >>] >> >>"
        packet = b"<?xpacket begin='' id='W5M0MpCehiHzreSzNTczkc9d'?><x:xmpmeta xmlns:x='adobe:ns:meta/'/><?xpacket end='w'?>"
        settings, key = standard("reader", metadata=False)
        data = secure(aes_stream(key, core.RED), {
            1: doc.catalog(entry), 5: settings, 6: core.stream(packet, b"/Type /Metadata /Subtype /XML"),
            7: core.stream(b"public attachment", b"/Type /EmbeddedFile /Filter /Crypt /DecodeParms << /Name /Identity >>")})
        # The strings of this fixture are not encrypted. Leave them out.
        data = data.replace(b"(a) <<", b"<61> <<").replace(b"/F (a.txt) ", b"")
        kept = self.copy(data.replace(b"<61>", b"<" + aes_stream(key, b"a").hex().encode() + b">"), passwords=("reader", "reader"))
        self.assertIn(packet, kept)
        self.assertIn(b"public attachment", kept)
        plain = self.copy(data.replace(b"<61>", b"<" + aes_stream(key, b"a").hex().encode() + b">"),
                          passwords=("owner", ""), Unprotected=True)
        self.assertIn(packet, plain)
        self.assertIn(b"public attachment", plain)
        self.assertNotIn(b"/Crypt", plain)

    def test_certificates(self):
        cert, key = identity(201)
        public, secret = self.out / "cert.pem", self.out / "key.pem"
        public.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
        secret.write_bytes(key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                             serialization.NoEncryption()))
        env = dict(os.environ, FREESLATE_PDF_CERT_PEM=str(public), FREESLATE_PDF_KEY_PEM=str(secret))

        def draw(data):
            self.source.write_bytes(data)
            p = subprocess.run([*core.CHECK, "render", self.source, self.out, "72", "1", "--check-view"],
                               capture_output=True, timeout=30, env=env)
            self.assertEqual(p.returncode, 0, p.stderr)
            return json.loads(p.stdout)

        for modern in (False, True):
            with self.subTest(modern=modern):
                result = self.copy(written(v20=modern), compare=False, Recipients=[str(public)])
                self.assertNotIn(b"Some words", result)
                info = draw(result)
                self.assertTrue(info["AccessRights"]["CanChangeEncryption"])
                self.copy(result, "UnauthorizedAccessException", Unprotected=True)
        for version in (4, 5):
            data = for_recipient(cert, version, True)
            self.source.write_bytes(data)
            target = self.out / f"kept-{version}.pdf"
            p = subprocess.run([*core.CHECK, "full-copy", self.source, target], capture_output=True, timeout=30, env=env)
            self.assertEqual(p.returncode, 0, p.stderr)
            draw(target.read_bytes())

    def test_a_key_that_was_made_without_an_identifier(self):
        data = re.sub(rb" /ID \[[^\]]*\]", b"", legacy(b"reader", b"owner", identifier=b""))
        self.assertNotIn(b"/ID", data)
        kept = self.copy(data, passwords=("reader", "reader"))
        # The identifier is required now, and the key has to stay the same.
        self.assertRegex(kept, rb"/ID\[<> ?<[0-9A-F]{32}>\]|/ID\[\(\)")
        self.assertEqual(self.copy(kept, passwords=("owner", ""), Unprotected=True).count(b"/Encrypt"), 0)

    def test_integrity_codes_and_foreign_protection(self):
        data, key, salt = sealed()
        result = self.copy(data, passwords=("reader", "reader"))
        self.assertIn(b"/AuthCode", result)
        # Reading verifies the code. One changed byte has to be noticed.
        self.copy(result, passwords=("reader", "reader"))
        at = result.index(b"%%EOF")
        self.copy(result[:at] + b"%%EOG" + result[at+5:], "MAC", passwords=("reader", ""))
        self.copy(private.fixture(), "NotSupportedException")
        first, second = identity(202)[0], identity(203)[0]
        self.copy(deferred.fixture(first, second, 5), "UnauthorizedAccessException", Unprotected=True)

    def test_signed_documents(self):
        author = certificate_pair()
        data = initial(author)
        self.copy(data, "signatures")
        result = self.copy(data, compare=False, DiscardSignatures=True)
        self.assertEqual(differences(data, result), [])
        root = self.read(result).trailer["/Root"]
        self.assertNotIn("/Perms", root)
        fields = {f.get_object()["/T"]: f.get_object() for f in root["/AcroForm"]["/Fields"]}
        self.assertNotIn("/V", fields["author"])
        self.assertEqual(fields["cost"]["/V"], "two")
        self.assertNotIn(b"/ByteRange", result)

    def test_versions_and_object_streams(self):
        old = written().replace(b"%PDF-1.7", b"%PDF-1.4")
        packed = self.copy(old, CompressObjects=True)
        self.assertTrue(packed.startswith(b"%PDF-1.5"))
        self.assertIn(b"/Type/ObjStm", packed)
        loose = self.copy(packed, CompressObjects=False)
        self.assertNotIn(b"ObjStm", loose)
        self.assertTrue(self.copy(old, Version="2.0").startswith(b"%PDF-2.0"))
        self.assertTrue(self.copy(old, Single="x", Aes128=True, passwords=("", "x")).startswith(b"%PDF-1.6"))
        self.assertTrue(self.copy(old, Single="x", passwords=("", "x")).startswith(b"%PDF-1.7"))
        raised = written(extra={1: doc.catalog(b"/Version /2.0")})
        result = self.copy(raised)
        self.assertTrue(result.startswith(b"%PDF-2.0"))
        self.assertNotIn(b"/Version", result)
        for version in ("1.3", "1.6", "3.0", "x"):
            self.copy(raised, "ArgumentException", Version=version)
        self.copy(written().replace(b"%PDF-1.7", b"%PDF-2.7"), "unsupported PDF version")

    def test_smaller_without_a_loss(self):
        picture = bytes(range(256))*12
        entries = b"/Type /XObject /Subtype /Image /Width 32 /Height 32 /ColorSpace /DeviceRGB /BitsPerComponent 8 "
        rows = b"".join(b"\2" + picture[i:i+96] for i in range(0, len(picture), 96))
        bits = "".join(f"{c:09b}" for c in [256, *rows[:200], 257])
        lzw = int(bits + "0"*(-len(bits) % 8), 2).to_bytes((len(bits)+7)//8, "big")
        content = b"q 50 0 0 50 0 0 cm /A Do Q q 50 0 0 50 60 0 cm /B Do Q " + TEXT
        data = written(base64.a85encode(content) + b"~>", {
            3: doc.page(b"/Resources << /Font << /F 5 0 R /G 9 0 R >> /XObject << /A 6 0 R /B 7 0 R >> >>"),
            4: core.stream(base64.a85encode(content) + b"~>", b"/Filter /ASCII85Decode"),
            6: core.stream(base64.a85encode(zlib.compress(picture)) + b"~>", entries + b"/Filter [/ASCII85Decode /FlateDecode]"),
            7: core.stream(picture, entries), 8: core.stream(picture, entries), 9: FONT,
            10: core.stream(lzw, b"/Filter /LZWDecode /DecodeParms << /Predictor 12 /Columns 96 >>"),
            1: doc.catalog(b"/Extra [8 0 R 9 0 R 10 0 R] /Metadata 11 0 R"),
            11: core.stream(b"<x:xmpmeta xmlns:x='adobe:ns:meta/'>" + b" "*300 + b"</x:xmpmeta>", b"/Type /Metadata /Subtype /XML")})
        result = self.copy(data, Smallest=True)
        self.assertLess(len(result), len(data)//2)
        self.assertNotIn(b"ASCII85", result)
        self.assertIn(b"<x:xmpmeta", result)
        reader = self.read(result)
        resources = reader.pages[0]["/Resources"]
        self.assertEqual(resources["/Font"].raw_get("/F").idnum, resources["/Font"].raw_get("/G").idnum)
        pictures = resources["/XObject"]
        self.assertEqual(pictures["/B"]["/Filter"], "/FlateDecode")
        extra = reader.trailer["/Root"]["/Extra"]
        self.assertEqual(extra[0].idnum, pictures.raw_get("/B").idnum)
        self.assertEqual(extra[1].idnum, resources["/Font"].raw_get("/F").idnum)
        self.assertEqual({k: pictures[k].get_data() for k in ("/A", "/B")}, {"/A": picture, "/B": picture})
        # Only merging finds equal objects, and things of their own stay apart.
        notes = b"/Annots [6 0 R 7 0 R] "
        square = b"<< /Type /Annot /Subtype /Square /Rect [5 5 20 20] /C [1 0 0] >>"
        result = self.copy(written(extra={3: doc.page(b"/Resources << /Font << /F 5 0 R >> >> " + notes), 6: square, 7: square}), Smallest=True)
        kinds = self.read(result).pages[0]["/Annots"]
        self.assertNotEqual(kinds[0].idnum, kinds[1].idnum)

    def test_forms_layers_and_bookmarks_survive(self):
        data = textbox()
        result = self.copy(data)
        with mu.open(stream=data, filetype="pdf") as a, mu.open(stream=result, filetype="pdf") as b:
            self.assertEqual([(w.field_name, w.field_value, w.rect) for w in a[0].widgets()],
                             [(w.field_name, w.field_value, w.rect) for w in b[0].widgets()])
        extra = b"/Outlines 6 0 R /PageMode /UseOutlines /PageLabels << /Nums [0 << /S /r >>] >> "
        layers = b"/OCProperties << /OCGs [8 0 R] /D << /OFF [8 0 R] >> >>"
        data = written(b"/OC /L BDC 1 0 0 rg 0 0 120 90 re f EMC " + TEXT, {
            1: doc.catalog(extra+layers), 6: b"<< /First 7 0 R /Last 7 0 R /Count 1 >>",
            7: b"<< /Title (Start) /Parent 6 0 R /Dest [3 0 R /Fit] >>", 8: b"<< /Type /OCG /Name (Hidden) >>",
            3: doc.page(b"/Resources << /Font << /F 5 0 R >> /Properties << /L 8 0 R >> >>")})
        for options in ({}, dict(Smallest=True)):
            result = self.copy(data, **options)
            with mu.open(stream=result, filetype="pdf") as out:
                self.assertEqual(out.get_toc(), [[1, "Start", 1]])
                self.assertEqual(out[0].get_label(), "i")
                self.assertEqual(out.get_layer()["off"], list(out.get_ocgs()))

    def test_output_contract(self):
        self.source.write_bytes(written())
        p = subprocess.run([*core.CHECK, "full-copy-contract", self.source], capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual({k for k, v in json.loads(p.stdout).items() if not v}, set())


def certificate_pair():
    from cryptography.hazmat.primitives.asymmetric import ec
    key = ec.generate_private_key(ec.SECP256R1())
    return certificate(key), key


if __name__ == "__main__":
    unittest.main()
