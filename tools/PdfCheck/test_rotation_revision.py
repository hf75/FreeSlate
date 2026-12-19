"""Independent, byte-level checks for incremental page rotation updates."""
import os
import re
import struct
import subprocess
import unittest
import zlib

import pymupdf
from cryptography.hazmat.primitives.asymmetric import ec

import test_pdf as core
import test_document as doc
import test_validation as checks
from test_pdf_metadata import metadata, packet
from test_more import linearized
from test_revisions import update
from test_signatures import signed


def packed_page():
    items = [core.CATALOG, core.PAGES, doc.page(b"/Resources << >> /Private (unchanged)")]
    header = b"1 0 2 %d 3 %d " % (len(items[0])+1, len(items[0])+len(items[1])+2)
    packed = zlib.compress(header + b" ".join(items))
    body, at = core.objects({4: core.stream(core.RED), 5: core.stream(packed,
        b"/Filter /FlateDecode /Type /ObjStm /N 3 /First %d" % len(header))})
    at[6] = len(body)
    rows = [(0, 0, 65535), (2, 5, 0), (2, 5, 1), (2, 5, 2)] + [(1, at[n], 0) for n in (4, 5, 6)]
    entries = b"".join(struct.pack(">BIH", *row) for row in rows)
    body += b"6 0 obj\n" + core.stream(zlib.compress(entries),
        b"/Type /XRef /Size 7 /Root 1 0 R /W [1 4 2] /Filter /FlateDecode /Vendor (keep me)")
    return bytes(body + b"\nendobj\nstartxref\n%d\n%%%%EOF\n" % at[6])


def startxref(data):
    return int(data.rsplit(b"startxref", 1)[1].split()[0])


class TestRotationRevision(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate

    def rotate(self, data, *edits, fail=False, password=""):
        self.source.write_bytes(data)
        target = self.out / ("revision-%d.pdf" % len(list(self.out.iterdir())))
        proc = subprocess.run([*core.CHECK, "rotate", self.source, target, *map(str, edits)],
                              env=dict(os.environ, FREESLATE_PDF_PASSWORD=password), capture_output=True, timeout=30)
        self.assertEqual(self.source.read_bytes(), data)
        if fail:
            self.assertEqual(proc.returncode, 2, proc.stderr)
            self.assertFalse(target.exists())
            return
        self.assertEqual(proc.returncode, 0, proc.stderr)
        result = target.read_bytes()
        self.assertTrue(result.startswith(data))
        return result

    def verify(self, source, copy, angles):
        self.validate(copy)
        self.assertEqual(self.report["RevisionCount"], 1 + self.inspect(source)["Revisions"][-1]["Number"])
        self.assertIn(b"/Prev %d " % startxref(source), copy[len(source):])
        with pymupdf.open(stream=copy, filetype="pdf") as document:
            self.assertFalse(document.is_repaired)
            self.assertEqual([p.rotation for p in document], angles)
            for page in document:
                self.assertEqual(page.get_pixmap().pixel(20, 20), (255, 0, 0))

    def test_revision_rotation_preserves_history_and_identifiers(self):
        for modern in (False, True):
            original = checks.base(v20=modern)
            middle = self.rotate(original, 1, -90)
            self.verify(original, middle, [270])
            final = self.rotate(middle, 1, 180)
            self.verify(middle, final, [180])
            self.assertEqual(self.inspect(final)["Page"]["Rotation"], 180)
            ids = re.findall(rb"/ID\s*\[\s*<(\w+)>\s*<(\w+)>\s*\]", final)
            self.assertEqual(len(ids), 3 if modern else 2)
            self.assertEqual(len({first.lower() for first, _ in ids}), 1)
            self.assertEqual(len({current.lower() for _, current in ids}), len(ids))
            self.source.write_bytes(final)
            for n, data in enumerate([original, middle], 1):
                target = self.out / f"snapshot-{modern}-{n}.pdf"
                subprocess.run([*core.CHECK, "extract-revision", self.source, str(n), target], check=True, timeout=30)
                self.assertEqual(target.read_bytes(), data)

    def test_revision_rotation_preserves_dictionary_tokens(self):
        private = b"/Private << /Rotate -180 /String (>> endobj /Rotate 360) /N 00000000000000000000123 >>"
        data = checks.base(extra={3: doc.page(b"/Resources << >> /R#6Ftate 5 0 R " + private), 5: b"0"})
        data = data.replace(b"trailer\n<<", b"trailer\n<< /Custom << /Size 7 /Prev (not an offset) >>")
        copy = self.rotate(data, 1, 90)
        self.verify(data, copy, [90])
        suffix = copy[len(data):]
        self.assertIn(private, suffix)
        self.assertIn(b"/Custom << /Size 7 /Prev (not an offset) >>", suffix)
        self.assertNotIn(b"/R#6Ftate", suffix)
        self.assertNotIn(b"4 0 obj", suffix)
        self.assertTrue(copy[startxref(copy):].startswith(b"xref\n3 1\n"))
        self.assertEqual(self.rotate(copy, 1, 450), copy)

    def test_revision_rotation_compact_table_and_inherited_values(self):
        data = checks.base(extra={2: b"<< /Type /Pages /Kids [3 0 R 5 0 R 6 0 R 7 0 R] /Count 4 "
                                     b"/MediaBox [0 0 120 90] /Rotate 90 /Resources << >> >>",
                                  5: core.PAGE, 6: core.PAGE, 7: core.PAGE})
        copy = self.rotate(data, 4, 0, 1, 180, 3, 270, 2, 90)
        self.verify(data, copy, [180, 90, 270, 0])
        table = copy[startxref(copy):].split(b"trailer")[0].splitlines(keepends=True)
        self.assertEqual((table[1], table[3]), (b"3 1\n", b"6 2\n"))
        for n, row in zip([3, 6, 7], [table[2], table[4], table[5]]):
            self.assertEqual(len(row), 20)
            self.assertTrue(copy[int(row[:10]):].startswith(b"%d 0 obj" % n))

    def test_revision_rotation_object_stream_and_xref_stream(self):
        original = packed_page()
        self.validate(original)
        copy = self.rotate(original, 1, 90)
        self.verify(original, copy, [90])
        body = copy[startxref(copy):]
        self.assertTrue(body.startswith(b"7 0 obj"))
        self.assertIn(b"/Type /XRef", body)
        self.assertIn(b"/Vendor (keep me)", body)
        self.assertNotIn(b"/Filter", body)
        self.assertIn(b"/Private (unchanged)", copy[len(original):])
        self.assertIn(b"/Size 8 ", body)
        self.assertEqual(self.inspect(copy)["Revisions"][-1]["CrossReferenceKind"], "Stream")
        again = self.rotate(copy, 1, 0)
        self.verify(copy, again, [0])

    def test_revision_rotation_hybrid_and_linearized(self):
        original = update(checks.base(), value=core.stream(core.RED), hybrid=True)
        copy = self.rotate(original, 1, 180)
        self.verify(original, copy, [180])
        self.assertNotIn(b"/XRefStm", copy[len(original):])
        original, _ = linearized()
        copy = self.rotate(original, 2, 90)
        info = self.inspect(copy, "2")
        self.assertEqual(info["Page"]["Rotation"], 90)
        self.assertEqual(len(info["Revisions"]), 2)

    def test_revision_rotation_updates_info_and_xmp(self):
        xml = packet(b"<xmp:ModifyDate>2010-03-08T10:20:30Z</xmp:ModifyDate>",
                     b'xmp:MetadataDate="2010-03-08T10:20:30Z" custom:other="keep"')
        for modern in (False, True):
            original = metadata(xml, b"/Title (A) /ModDate (D:20100308102030Z) /CreationDate (D:1999)", modern)
            copy = self.rotate(original, 1, 90)
            self.verify(original, copy, [90])
            info = self.inspect(copy)
            self.assertEqual(info["Title"], "A")
            self.assertEqual(info["Created"]["Year"], 1999)
            props = {p["Name"]: p["Value"] for p in info["MetadataProperties"]}
            self.assertEqual(props["other"], "keep")
            self.assertEqual(props["ModifyDate"], props["MetadataDate"])
            self.assertNotEqual(props["ModifyDate"], "2010-03-08T10:20:30Z")
            self.assertEqual(info["DocumentInfo"]["ModDate"], "D:" + re.sub(r"[-:T]", "", props["ModifyDate"]))

    def test_revision_rotation_nonzero_generation(self):
        source = checks.base().replace(b"3 0 R", b"3 7 R").replace(b"3 0 obj", b"3 7 obj")
        before, table = source.split(b"\nxref\n", 1)
        rows = table.splitlines(keepends=True)
        rows[4] = rows[4].replace(b"00000 n", b"00007 n")
        source = before + b"\nxref\n" + b"".join(rows)
        copy = self.rotate(source, 1, 90)
        self.verify(source, copy, [90])
        self.assertIn(b"3 7 obj", copy[len(source):])
        self.assertIn(b"00007 n ", copy[startxref(copy):])

    def test_revision_rotation_rejects_invalid_requests(self):
        data = checks.base()
        for args in [(0, 90), (1, 44), (2, 180), (1, 90, 1, 270)]:
            self.rotate(data, *args, fail=True)
        for damaged in [data.split(b"xref")[0], data + b"garbage", data.replace(b"/Size 5", b"/Size 6")]:
            self.rotate(damaged, 1, 90, fail=True)
        self.source.write_bytes(data)
        status = subprocess.run([*core.CHECK, "rotate", self.source, self.source, "1", "90"],
                                capture_output=True, timeout=30)
        self.assertEqual(status.returncode, 2)
        self.assertEqual(self.source.read_bytes(), data)

    def test_revision_rotation_declines_protected_inputs(self):
        with pymupdf.open(stream=checks.base(), filetype="pdf") as pdf:
            private = pdf.tobytes(encryption=pymupdf.PDF_ENCRYPT_AES_256, permissions=0, owner_pw="owner", user_pw="reader")
        self.rotate(private, 1, 90, password="reader", fail=True)
        document, _ = signed(ec.generate_private_key(ec.SECP256R1()))
        self.rotate(document, 1, 90, fail=True)

    def test_revision_rotation_rejects_incomplete_trailer_history(self):
        for damaged in [update(checks.base(), trailer=b""), update(checks.base(v20=True)),
                        update(checks.base().replace(b"/Size 5", b"/Size 9"))]:
            self.rotate(damaged, 1, 90, fail=True)
