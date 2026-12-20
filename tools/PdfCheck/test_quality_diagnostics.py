"""Paired reader diagnostics for truncation, explicit proof devices and bad XMP."""
import hashlib
import json
import unittest

import test_document as doc
import test_icc as icc
import test_pdf as core
import test_validation as checks
from test_diagnostic_capacity import broken_streams
from test_graphics_iso import inverse_cmyk
from test_icc_destination import ink_destination
from test_output_intents import example
from test_pattern_transparency import pattern, tile
from test_pdf_metadata import metadata, packet
from test_xmp_resources import title


class TestQualityDiagnostics(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate
    inspect = checks.TestValidation.inspect

    def options(self, data, capacity, *extra, exit_code=1):
        self.source.write_bytes(data)
        proc = core.probe("validate-with-options", self.source, str(capacity), *extra, timeout=30)
        self.assertEqual(self.source.read_bytes(), data)
        self.assertEqual(proc.returncode, exit_code, proc.stderr)
        if exit_code == 2:
            self.assertFalse(proc.stdout)
            return
        return json.loads(proc.stdout)

    def test_retention_and_overflow_categories(self):
        for modern in (False, True):
            data = broken_streams(8195, modern)
            self.validate(data, "StreamDecodedLength")
            self.assertEqual(self.report["IssueCapacity"], 8192)
            group, = self.report["OmittedIssueGroups"]
            self.assertEqual((group["Code"], group["Severity"], group["Count"]),
                             ("StreamDecodedLength", "Error", 3))
            expanded = self.options(data, 16384)
            self.assertEqual(expanded["Issues"][:8192], self.report["Issues"])
            self.assertEqual(group["FirstObjectNumber"], expanded["Issues"][8192]["ObjectNumber"])
            self.assertEqual(len(expanded["Issues"]), 8195)
            self.assertEqual(expanded["OmittedIssueGroups"], [])
            self.assertEqual(expanded["OmittedIssues"], 0)
            self.assertTrue(expanded["Completed"])
            self.assertEqual(expanded["Outcome"], "ViolationsFound")

    def test_omitted_error_still_controls_outcome(self):
        # A metadata warning precedes a page-level graphics stack underflow.
        data = metadata(packet(title(b"Packet")), b"/Title (Info)", False)
        data = data.replace(core.RED, b"Q".ljust(len(core.RED)))
        report = self.options(data, 1)
        warning, = report["Issues"]
        self.assertEqual((warning["Code"], warning["Severity"]), ("MetadataMismatch", "Warning"))
        self.assertEqual(report["Outcome"], "ViolationsFound")
        self.assertFalse(report["Completed"])
        groups = report["OmittedIssueGroups"]
        self.assertEqual(sum(g["Count"] for g in groups), report["OmittedIssues"])
        self.assertTrue(any(g["Severity"] == "Error" and g["FirstPage"] == 1 for g in groups))

    def device(self):
        proof = self.out / "device.icc"
        profile = icc.profile(b"CMYK", b"Lab ", {
            b"A2B0": icc.legacy_lut(16, lambda c, m, y, k: 1-k),
            b"B2A0": inverse_cmyk("mBA")})
        proof.write_bytes(profile)
        return proof

    def test_explicit_cmyk_proof_device(self):
        proof = self.device()
        for modern in (False, True):
            data = example(modern=modern, content=b".4 .3 .7 .4 k 0 0 120 90 re f")
            default = self.options(data, 8192, "-", exit_code=3)
            self.assertIsNone(default["CmykProofProfileSha256"])
            self.assertFalse(default["Completed"])
            self.assertIn("DeviceCMYK converted without output profile",
                          [e["Message"] for e in default["Issues"] if e["Severity"] == "Limitation"])
            configured = self.options(data, 8192, proof, exit_code=0)
            self.assertEqual(configured["CmykProofProfileSha256"], hashlib.sha256(proof.read_bytes()).hexdigest().upper())
            self.assertTrue(configured["Completed"])
            self.assertEqual(configured["PagesExamined"], 1)
            self.assertEqual(configured["Issues"], [])
            self.assertEqual(json.loads(core.probe("validate", self.source, timeout=20).stdout), default)

        # A down appearance has a separate interpreter. No visible page
        # content uses the device in this fixture.
        form = b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources << >>"
        alternate = checks.base(extra={
            3: doc.page(b"/Resources << >> /Annots [5 0 R]"),
            5: b"<< /Type /Annot /Subtype /Square /Rect [0 0 120 90] /AP << /N 6 0 R /D 7 0 R >> >>",
            6: core.stream(core.RED, form),
            7: core.stream(b".4 .3 .7 .4 k 0 0 120 90 re f", form)})
        self.assertFalse(self.options(alternate, 8192, exit_code=3)["Completed"])
        self.assertTrue(self.options(alternate, 8192, proof, exit_code=0)["Completed"])

    def test_stencil_initializes_underlying_proof_samples(self):
        proof = self.device()
        source = core.stream(icc.swapped_rgb(), b"/N 3")
        space = b"/ColorSpace << /PC [/Pattern [/ICCBased 6 0 R]] >>"
        cell = tile(b"0 0 30 30 re f", uncolored=True)
        for modern in (False, True):
            drawing = b"/PC cs 1 0 0 /P scn 0 0 120 90 re f"
            data = pattern(drawing, cell, space, objects={6: source}, modern=modern)
            self.validate(data)
            report = self.options(data, 8192, proof, exit_code=0)
            self.assertTrue(report["Completed"])
            self.assertEqual(report["PagesExamined"], 1)
            self.assertEqual(report["Issues"], [])

    def test_invalid_options_cannot_produce_a_verdict(self):
        data = example()
        for capacity in (0, 65537):
            self.options(data, capacity, exit_code=2)
        self.options(data, 1, "-", self.out / "absent", exit_code=2)
        proof = self.out / "bad.icc"
        for raw in (b"bad", icc.swapped_rgb(), ink_destination(.5),
                    icc.profile(b"CMYK", b"Lab ", {b"A2B0": icc.legacy_lut(16, lambda *ink: .25)})):
            proof.write_bytes(raw)
            self.options(data, 1, proof, exit_code=2)

    def test_broken_catalog_xml_keeps_error_and_fallback_warning(self):
        for modern in (False, True):
            self.validate(metadata(packet(), modern=modern))
            data = metadata(b"<frag>\n</sensitive-value>", b"/Title (Safe)", modern)
            issues = self.validate(data, "MetadataXml")
            self.assertEqual(issues["MetadataXml"]["ObjectNumber"], 5)
            self.assertIn("Line 2", issues["MetadataXml"]["Message"])
            self.assertNotIn("sensitive-value", json.dumps(self.report))
            warning = issues["ReaderWarning"]
            self.assertEqual((warning["ObjectNumber"], warning["Severity"], warning["Message"]),
                             (5, "Warning", "Unreadable XMP metadata"))
            self.assertTrue(self.report["Completed"])
            self.assertEqual(self.report["Outcome"], "ViolationsFound")
            info = self.inspect(data)
            self.assertEqual(info["Title"], "Safe")
            self.assertIn("Unreadable XMP metadata", info["Warnings"])

    def test_xmp_budget_remains_a_limitation(self):
        data = metadata(b"<n>" * 80 + b"</n>" * 80)
        report = self.options(data, 8192, exit_code=3)
        self.assertFalse(report["Completed"])
        self.assertIn("ProcessingLimit", [issue["Code"] for issue in report["Issues"]])
        self.assertNotIn("MetadataXml", [issue["Code"] for issue in report["Issues"]])
