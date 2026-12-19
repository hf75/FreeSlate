"""Compare recovery to intact inputs and isolate proven historical prefixes."""
import os
import struct
import unittest
from unittest.mock import patch

import pymupdf
from cryptography.hazmat.primitives.asymmetric import ec

import test_pdf as core
import test_document as doc
import test_revisions as history
import test_validation as validation
from test_security_iso import standard, secure, aes_stream
from test_signatures import signed


class TestRecoveryHistory(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    history = history.TestRevisions.history
    validate = validation.TestValidation.validate

    def compare(self, intact, damaged):
        with pymupdf.open(stream=intact, filetype="pdf") as reference:
            self.assertFalse(reference.is_repaired)
            expected = reference[0].get_pixmap().samples
        self.render(intact)
        self.assertEqual(self.rgb.tobytes(), expected)
        self.render(damaged)
        self.assertEqual(self.rgb.tobytes(), expected)
        self.assertIn("Rebuilt damaged cross-reference index", self.info["Warnings"])
        self.assertEqual(self.history(damaged, status=3)["Revisions"], [])
        self.validate(damaged, "RecoveredIndex")
        self.assertTrue(self.report["Recovered"])
        self.assertEqual(self.report["PagesExamined"], 1)

    def test_recover_stream_with_false_end_and_length(self):
        # The false marker lies inside a comment, right at the damaged Length.
        payload = b"% endstream\n" + core.RED
        for modern in (False, True):
            intact = validation.base(payload, v20=modern)
            for length in (1, 2, 99999):
                damaged = intact.split(b"xref")[0].replace(b"/Length %d" % len(payload), b"/Length %d" % length)
                self.compare(intact, damaged)
                self.assertIn("StreamLength", {i["Code"] for i in self.report["Issues"]})

    def test_recover_duplicate_generations_and_partial_tail(self):
        intact = validation.base()
        page = core.PAGE.replace(b"4 0 R", b"4 2 R")
        body = (intact.split(b"xref")[0] + b"4 1 obj\n" + core.stream(b"") + b"\nendobj\n"
                b"3 0 obj\n" + page + b"\nendobj\n4 2 obj\n" + core.stream(core.RED) + b"\nendobj\n")
        for tail in (b"4 3 obj\n<< /Length 34 >>\nstream\ncut", b"4 2 obj\nnull", b"3 0 obj\n<< /Contents ["):
            self.compare(intact, body + tail)

    def test_recover_latest_direct_or_compressed_replacement(self):
        green = b"0 1 0 rg 0 0 120 90 re f"
        intact = validation.base(green)
        packed = core.compressed().split(b"6 0 obj")[0]
        changed = core.PAGE.replace(b"4 0 R", b"7 0 R")
        prefix = packed + b"7 0 obj\n" + core.stream(green) + b"\nendobj\n"
        replacement = core.stream(b"3 0 " + changed, b"/Type /ObjStm /N 1 /First 4")
        a = prefix + b"8 0 obj\n" + replacement + b"\nendobj\n"
        self.compare(intact, a)
        self.compare(core.pdf(), a + b"3 0 obj\n" + core.PAGE + b"\nendobj\n")

    def test_prevent_historical_xref_into_next_revision(self):
        old = validation.base()
        newer = history.update(old)
        actual = newer.index(b"4 0 obj", len(old))
        bad = newer.replace(b"%010d 00000 n" % old.index(b"4 0 obj"), b"%010d 00000 n" % actual, 1)
        evidence = self.history(bad, "--validate", status=1)
        self.assertEqual([x["ByteLength"] for x in evidence["Revisions"]], [None, len(bad)])
        self.assertIsNone(evidence["Validations"][0])
        self.assertIn("RevisionBoundary", {i["Code"] for i in evidence["Validations"][1]["Issues"]})

    def test_identify_detached_signed_prefix(self):
        original, _ = signed(ec.generate_private_key(ec.SECP256R1()))
        current = history.update(original, size=7)
        # Re-emit a full table without Prev. The older bytes still match the CMS
        # but their table no longer belongs to the active chain.
        detached = original + b"xref\n" + original.split(b"\nxref\n", 1)[1].split(b"startxref")[0]
        detached += b"startxref\n%d\n%%%%EOF\n" % len(original)
        for data, tag, number in [(original, "CurrentRevision", 1), (current, "EarlierRevision", 1),
                                  (detached, "UnverifiedPrefix", None)]:
            sig, = self.inspect(data)["Signatures"]
            self.assertEqual((sig["Integrity"], sig["Coverage"], sig["CoveredRevision"]), ("Match", tag, number))

    def test_encrypted_hybrid_update_with_independent_snapshot(self):
        for rev in (5, 6):
            cfg, key = standard("reader", rev=rev)
            old = secure(aes_stream(key, core.RED), {5: cfg}, rev=rev)
            trailer = b"/Root " + old.rsplit(b"/Root ", 1)[1].split(b" >>")[0]
            current = history.update(old, value=core.stream(aes_stream(key, b"0 1 0 rg 0 0 120 90 re f")),
                                     hybrid=True, trailer=trailer)
            # The hybrid helper uses object 5. Move the supplement to 6 so that
            # the encryption dictionary remains live across both revisions.
            current = old + current[len(old):].replace(b"5 0 obj", b"6 0 obj").replace(
                b"/Index [5 1]", b"/Index [6 1]").replace(b"/Size 6", b"/Size 7")
            with patch.dict(os.environ, FREESLATE_PDF_PASSWORD="reader"):
                records = self.history(current)["Revisions"]
                self.assertEqual([(r["CrossReferenceKind"], r["ByteLength"]) for r in records],
                                 [("Table", len(old)), ("Hybrid", len(current))])
            for data in (old, current):
                self.render(data, password="reader")
                with pymupdf.open(stream=data, filetype="pdf") as check:
                    self.assertTrue(check.authenticate("reader"))
                    self.assertEqual(self.rgb.tobytes(), check[0].get_pixmap().samples)

    def test_linearized_encrypted_base_and_hybrid_save(self):
        from test_linearization_hints import linear
        cfg, key = standard("reader", fields=b"/StmF /Identity /StrF /Identity /EFF /StdCF")
        original = linear(encryption=cfg)
        before = int(original.rsplit(b"startxref", 1)[1].split()[0])
        sec = original.split(b"/Encrypt ", 1)[1].split(b" /Prev", 1)[0]
        content = core.stream(aes_stream(key, b"0 0 1 rg 0 0 120 90 re f"),
                              b"/Filter /Crypt /DecodeParms << /Name /StdCF >>")
        body = original + b"10 0 obj\n" + content + b"\nendobj\n"
        supplement = len(body)
        body += b"14 0 obj\n" + core.stream(struct.pack(">BIH", 1, supplement, 0),
                    b"/Type /XRef /Size 15 /W [1 4 2] /Index [14 1]") + b"\nendobj\n"
        current = body + (b"xref\n10 1\n%010d 00000 n \ntrailer\n<< /Root 8 0 R /Size 15 /Encrypt %s "
                          b"/Prev %d /XRefStm %d >>\nstartxref\n%d\n%%%%EOF\n" %
                          (len(original), sec, before, supplement, len(body)))
        with patch.dict(os.environ, FREESLATE_PDF_PASSWORD="reader"):
            records = self.history(current)["Revisions"]
            self.assertEqual([(r["CrossReferenceKind"], r["ByteLength"]) for r in records],
                             [("Linearized", len(original)), ("Hybrid", len(current))])
        self.assertEqual(self.render(original, password="reader", page=2), (255, 0, 0))
        self.assertEqual(self.render(current, password="reader", page=2), (0, 0, 255))
        self.assertFalse(self.info["Warnings"])
