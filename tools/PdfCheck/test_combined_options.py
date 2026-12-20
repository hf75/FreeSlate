"""One pass over an explicit external stream with local fonts and registration data."""
import hashlib
import json
import subprocess
import unittest

import test_document as doc
import test_external_streams as external
import test_pdf as core
import test_pdf_local_fonts as local
import test_validation as diag


class TestCombinedOptions(unittest.TestCase):
    setUp = core.TestImport.setUp
    shelf = local.TestPdfLocalFonts.shelf
    probe = local.TestPdfLocalFonts.probe

    def test_scoped_evidence_external_streams_and_fonts(self):
        data = diag.base(extra={
            3: doc.page(b"/Resources << /Font << /A 5 0 R >> >>"),
            4: core.stream(core.RED, external.FILE + external.CHAIN),
            5: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"})
        encoded = self.out / "stream.bin"
        encoded.write_bytes(external.encode(b"/Custom MP BT /A 14 Tf 10 40 Td <41B7> Tj ET"))
        registry = self.out / "evidence.json"
        options = dict(RequireExactNames=True, InspectAllTypes=True, SourceSha256=hashlib.sha256(data).hexdigest())
        supplied = ("--external", "4", "0", encoded)

        def run(extra, streams=supplied):
            registry.write_text(json.dumps({**options, **extra}), encoding="ascii")
            report = self.probe(data, "validate-with-options", "8192", "-", self.shelf,
                                "--registered-names", registry, *streams)
            self.assertNotIn("private-resource", json.dumps(report))
            self.assertNotIn("Custom", json.dumps(report))
            return report, {i["Code"] for i in report["Issues"]}

        approval = dict(LegacyMarkedTags=["Custom"])
        report, issues = run(approval)
        self.assertEqual(report["Outcome"], "NoViolationsDetected", issues)
        self.assertTrue(report["Completed"])
        font, = report["LocalFonts"]
        self.assertEqual((font["Source"], font["Checked"], font["FittedToStandardBox"],
                          font["Unverified"]), ("MetricTwin", 1, 1, 0))
        self.assertIn(dict(Context="LegacyMarkedTag", Basis="CallerName", Occurrences=1),
                      report["NameRegistrationChecks"])
        unknown, issues = run({})
        self.assertFalse(unknown["Completed"])
        self.assertIn("MarkedTagRegistrationUnknown", issues)
        refused, issues = run(dict(DeniedLegacyMarkedTags=["Custom"]))
        self.assertTrue(refused["Completed"])
        self.assertEqual(refused["Outcome"], "ViolationsFound")
        self.assertIn("MarkedTagRegistrationDenied", issues)
        stale, issues = run(dict(**approval, SourceSha256="AB" * 32))
        self.assertFalse(stale["Completed"])
        self.assertEqual(issues, {"RegistrationSourceMismatch", "MarkedTagRegistrationUnknown"})
        missing, issues = run(approval, ())
        self.assertFalse(missing["Completed"])
        self.assertIn("ExternalStream", issues)
        self.assertFalse(missing["LocalFonts"])

        # Read the same external bytes with the same explicit inventory.
        directories = ("--font-directory", self.out, "--font-directory", self.shelf)
        view = self.probe(data, "inspect", "1", *directories, *supplied)
        self.assertIn("Substituted font Helvetica (Arimo CF)", view["Warnings"])
        proc = subprocess.run([*core.CHECK, "render", self.source, self.out, "144", "1",
                               *directories, *supplied], capture_output=True, timeout=40)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        page = json.loads((self.out / "page-1.json").read_bytes())
        self.assertEqual(page["Text"], "A\u00b7")
        self.assertEqual([g["CharacterCode"] for g in page["Glyphs"]], [65, 183])
        self.assertEqual(self.source.read_bytes(), data)
        for args in (("--font-directory",), ("--font-directory", encoded), directories * 9):
            proc = core.probe("render", self.source, self.out, "144", "1", *args, timeout=40)
            self.assertEqual(proc.returncode, 2)
