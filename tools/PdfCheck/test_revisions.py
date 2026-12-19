"""Independent, byte-level revisions. Includes old signatures and a split linearized index."""
import json
import struct
import subprocess
import unittest

from cryptography.hazmat.primitives.asymmetric import ec

import test_pdf as core
import test_document as doc
from test_more import linearized
from test_signatures import signed
import test_validation
from test_validation import base


def update(previous, item=4, value=None, size=5, trailer=b"/Root 1 0 R", hybrid=False):
    offset = int(previous.rsplit(b"startxref", 1)[1].split()[0])
    body = previous + b"\n% appended update\n"
    start = len(body)
    if value is None:
        value = core.stream(b"0 1 0 rg 0 0 120 90 re f")
    body += b"%d 0 obj\n" % item + value + b"\nendobj\n"
    if hybrid:
        here = len(body)
        body += (b"5 0 obj\n" + core.stream(struct.pack(">BIH", 1, here, 0),
                 b"/Type /XRef /Index [5 1] /Size 6 /W [1 4 2]") + b"\nendobj\n")
        trailer += b" /XRefStm %d" % here
        size = 6
    return body + (b"xref\n%d 1\n%010d 00000 n \ntrailer\n<< /Size %d /Prev %d %s >>\n"
                   b"startxref\n%d\n%%%%EOF\r\n" % (item, start, size, offset, trailer, len(body)))


class TestRevisions(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect

    def history(self, data, *params, status=0):
        self.source.write_bytes(data)
        proc = core.probe("history", self.source, *params, timeout=30)
        self.assertEqual(proc.returncode, status, proc.stderr or proc.stdout[:1600])
        return json.loads(proc.stdout)

    def test_extract_exact_prefix_and_read_effective_stream(self):
        older = base()
        newer = update(older)
        current = update(newer, value=core.stream(b"0 0 1 rg 0 0 120 90 re f"))
        report = self.history(current, "--validate")
        self.assertEqual([x["RevisionCount"] for x in report["Validations"]], [1, 2, 3])
        self.assertEqual([x["ByteLength"] for x in report["Revisions"]], list(map(len, [older, newer, current])))
        colors = [(255, 0, 0), (0, 255, 0), (0, 0, 255)]
        for n, data in enumerate([older, newer, current], 1):
            target = self.out / f"part{n}.pdf"
            cmd = [*core.CHECK, "extract-revision", self.source, str(n), target]
            self.assertEqual(subprocess.run(cmd, capture_output=True, timeout=20).returncode, 0)
            self.assertEqual(subprocess.run(cmd, capture_output=True, timeout=20).returncode, 2)
            self.assertEqual(target.read_bytes(), data)
            self.assertEqual(self.render(target.read_bytes()), colors[n - 1])
            self.source.write_bytes(current)

    def test_ignore_fake_markers_in_stream(self):
        first = base(extra={5: core.stream(b"startxref\n0\n%%EOF\nxref\nfake")})
        last = update(first, size=6)
        result = self.history(last, "--validate")
        self.assertEqual(len(result["Revisions"]), 2)
        self.assertEqual(result["Revisions"][0]["ByteLength"], len(first))

    def test_linearized_and_hybrid_sections_are_not_extra_updates(self):
        linear, _ = linearized()
        for data, kinds in [(linear, ["Linearized"]), (update(linear, 8, size=9, trailer=b"/Root 5 0 R"),
                ["Linearized", "Table"]), (update(base(), hybrid=True), ["Table", "Hybrid"]),
                (core.compressed(), ["Stream"]), (update(core.compressed(), size=7), ["Stream", "Table"])]:
            with self.subTest(types=kinds):
                recs = self.history(data)["Revisions"]
                self.assertEqual([r["CrossReferenceKind"] for r in recs], kinds)
                self.assertEqual(recs[-1]["ByteLength"], len(data))

    def test_signed_revision_separate_from_unsigned_update(self):
        data, _ = signed(ec.generate_private_key(ec.SECP256R1()))
        after = self.inspect(update(data, size=7))
        signature, = after["Signatures"]
        self.assertEqual(signature["Integrity"], "Match")
        self.assertEqual(signature["CoveredRevision"], 1)
        self.assertFalse(signature["CoversCurrentFile"])
        self.assertEqual(after["Revisions"][0]["ByteLength"], signature["SignedLength"])

    def test_adjacent_hybrid_compatibility_trailers_share_one_end(self):
        # A classic table and a separate empty table with XRefStm, in the
        # arrangement found in the ECMA-376 Part 3 specification.
        original = base()
        data = update(original, hybrid=True)
        head, position = data.rsplit(b"startxref\n", 1)
        table = int(position.split()[0])
        prefix, stream = head.rsplit(b" /XRefStm ", 1)
        body = prefix + b" >>\r\n"
        merged = (body + b"xref\r\n0 0\r\ntrailer\r\n<< /Size 6 /Root 1 0 R /Prev %d /XRefStm " % table
                  + stream + b"startxref\n%d\n%%%%EOF\n" % len(body))
        result = self.history(merged, "--validate")
        self.assertEqual([r["ByteLength"] for r in result["Revisions"]], [len(original), len(merged)])
        self.assertEqual(result["Revisions"][1]["CrossReferenceKind"], "Hybrid")
        self.assertEqual([r["RevisionCount"] for r in result["Validations"]], [1, 2])

    def test_repair_does_not_invent_save_boundaries(self):
        self.assertEqual(self.history(base().split(b"xref")[0], status=3)["Revisions"], [])
        broken = update(base().replace(b"%%EOF", b"%gone"))
        history = self.history(broken, "--validate", status=1)
        self.assertIsNone(history["Revisions"][0]["ByteLength"])
        self.assertIsNone(history["Validations"][0])
        self.assertIn("RevisionBoundary", {i["Code"] for i in history["Validations"][1]["Issues"]})
        target = self.out / "no-copy.pdf"
        p = subprocess.run([*core.CHECK, "extract-revision", self.source, "1", target], capture_output=True, timeout=20)
        self.assertEqual(p.returncode, 3)
        self.assertFalse(target.exists())

    def test_older_errors_and_version_downgrade(self):
        invalid = base(b"Q")
        report = self.history(update(invalid), "--validate", status=1)
        self.assertEqual([x["Outcome"] for x in report["Validations"]], ["ViolationsFound", "NoViolationsDetected"])
        upgraded = base(extra={1: doc.catalog(b"/Version /2.0")}, v20=True).replace(b"%PDF-2.0", b"%PDF-1.7")
        ids = upgraded.split(b"/ID ")[1].split(b" >>")[0]
        lower = update(upgraded, 1, core.CATALOG, trailer=b"/Root 1 0 R /ID " + ids)
        result = self.history(lower, "--validate", status=1)
        self.assertEqual(result["VersionDowngrades"], [2])
        self.assertIn("RevisionVersion", {x["Code"] for x in result["Validations"][-1]["Issues"]})
        test_validation.TestValidation.validate(self, lower, "RevisionVersion")
        restored = update(lower, 1, doc.catalog(b"/Version /2.0"), trailer=b"/Root 1 0 R /ID " + ids)
        test_validation.TestValidation.validate(self, restored, "RevisionVersion")

    def test_trailing_data_not_hidden_by_cutoff(self):
        data = update(base()) + b"% extra bytes"
        result = self.history(data, "--validate", status=1)
        self.assertIn("EndOfFile", {i["Code"] for i in result["Validations"][-1]["Issues"]})

    def test_cyclic_prev_never_exposes_unverified_saves(self):
        data = update(base())
        last = data.rsplit(b"startxref", 1)[1].split()[0]
        previous = data.rsplit(b"/Prev ", 1)[1].split()[0]
        loop = data.replace(b"/Prev " + previous, b"/Prev " + last)
        test_validation.TestValidation.validate(self, loop, "CyclicPrevious")
        self.assertEqual(self.history(loop, status=3)["Revisions"], [])

    def test_trailer_inheritance_is_only_a_reader_fallback(self):
        result = self.history(update(base(v20=True), size=4, trailer=b""), "--validate", status=1)
        errors = {i["Code"] for i in result["Validations"][-1]["Issues"]}
        self.assertTrue({"RevisionFileId", "RevisionRoot", "RevisionSize"} <= errors)
