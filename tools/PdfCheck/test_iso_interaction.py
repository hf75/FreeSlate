"""Cross-entry controls for deprecation checks, annotation handlers and local exports."""
import os
import subprocess
import sys
import unittest
from unittest import mock

import test_pdf as core
import test_deprecation_profile as policies
import test_document as doc
import test_fdf as fdf
import test_name_registrations as registry
import test_output_security as output
from test_editions import example
from test_form_save import textbox
from test_validation import base


def grid(modern, hidden):
    # Same normal appearance and flags across handlers. Dedicated subtype
    # fixtures exercise each action and its required payload separately.
    names = ("Text Link FreeText Line Square Circle Polygon PolyLine Highlight Underline Squiggly "
             "StrikeOut Stamp Caret Ink Popup FileAttachment Sound Movie Widget Screen PrinterMark "
             "TrapNet Watermark 3D Redact").split()
    if modern:
        names += ["RichMedia", "Projection"]
    objects = {5: core.stream(b"0 1 0 rg 0 0 4 4 re f",
        b"/Type /XObject /Subtype /Form /BBox [0 0 4 4] /Resources << >>")}
    labels = names + ["XXOther"]
    for i, name in enumerate(labels):
        objects[6+i] = (b"<< /Type /Annot /Subtype /" + name.encode() +
            b" /Rect [%d 43 %d 47] /F %d /AP << /N 5 0 R >> >>" % (4*i, 4*i+4, 7 if hidden else 5))
    refs = b" ".join(b"%d 0 R" % (6+i) for i in range(len(labels)))
    objects[3] = doc.page(b"/Resources << >> /Annots [" + refs + b"]")
    return base(b"", objects, modern), names


def cert(version, name):
    return example(version, b"/AcroForm << /Fields [5 0 R] >> /XXData << /URLType /XXPrivate >>",
        extra={5: b"<< /FT /Sig /T (approval) /SV 6 0 R >>",
               6: b"<< /Cert << /Type /SVCert "
                  b"/URL (https://example.invalid/new) /URLType /" + name + b" >> >>"})


class TestIsoInteraction(unittest.TestCase):
    setUp = core.TestImport.setUp
    request = policies.TestDeprecationProfile.request
    compare = policies.TestDeprecationProfile.compare
    audit = registry.TestNameRegistration.audit
    write = output.TestProtectedOutput.write
    read = fdf.TestFdf.read

    def test_handler_dispatch_by_edition(self):
        for modern in (False, True):
            raw, labels = grid(modern, False)
            answer = self.request(raw, "handlers")
            self.assertEqual(len(labels), 28 if modern else 26)
            # A projection needs an active parent view to display or receive input.
            self.assertEqual(answer["view"], [i for i, n in enumerate(labels) if n not in ("Popup", "Projection")])
            self.assertEqual(answer["print"], [i for i, n in enumerate(labels) if n not in ("Popup", "Projection")])
            self.assertEqual(answer["hits"], [n for n in labels if n not in
                ("Popup", "Projection", "PrinterMark", "TrapNet", "Watermark")])
            self.assertEqual(self.request(grid(modern, True)[0], "handlers"),
                             {"view": [], "print": [], "hits": []})

    def test_certificate_url_selector_evidence(self):
        for version in (b"1.7", b"2.0"):
            def selectors():
                return [item for item in self.report["DeveloperNames"] if item["Position"] == "URLType"]
            self.audit(cert(version, b""), status=1)
            problem, = self.report["Issues"]
            self.assertEqual((problem["Code"], problem["ObjectNumber"]), ("InvalidCertificateUrlType", 6))
            self.audit(cert(version, b"Browser"))
            self.assertEqual(selectors(), [])
            for name, prefix, basis in [(b"XXConfidential", "XX", "Private"),
                                        (b"pdfa_Confidential", "pdfa", "PublicListing")]:
                self.assertNotIn("CertificateUrlTypeUnknown", self.audit(cert(version, name)))
                item, = selectors()
                self.assertEqual((item["Role"], item["Prefix"], item["Registration"], item["Occurrences"]),
                                 ("CertSeedValue", prefix, basis, 1))
            source = cert(version, b"Jx#E91_Confidential")
            self.assertIn("CertificateUrlTypeUnknown", self.audit(source))
            self.assertEqual(selectors()[0]["Registration"], "Unverified")
            self.audit(source, {"RequireEvidence": True}, 3, ["CertificateUrlTypeUnknown"])
            self.audit(source, {"DeveloperPrefixes": ["Jx\u00e91"], "RequireEvidence": True})
            self.assertEqual(selectors()[0]["Registration"], "CallerPrefix")
            self.assertIn("CertificateUrlTypeUnknown", self.audit(cert(version, b"ordinary")))
            self.assertEqual(selectors(), [])

    def test_fdf_exclusive_local_type_and_data(self):
        for modern in (False, True):
            data = textbox(modern=modern)
            self.assertEqual(self.request(data, "fdf-code"), "46444620")
            target = self.out / ("two.FDF" if modern else "one.fdf")

            def export(file):
                return subprocess.run([*core.CHECK, "inspect", self.source, "--fdf-out", file],
                                      capture_output=True, timeout=30)
            result = export(target)
            self.assertEqual(result.returncode, 0, result.stderr)
            encoded = target.read_bytes()
            self.assertEqual(self.read(encoded)["Fields"][0]["Values"], ["OLD"])
            if sys.platform == "darwin":
                self.assertEqual(os.getxattr(target, "com.apple.FinderInfo")[:4], b"FDF ")
            self.assertNotEqual(export(target).returncode, 0)
            self.assertEqual(target.read_bytes(), encoded)
            other = target.with_suffix(".txt")
            self.assertNotEqual(export(other).returncode, 0)
            self.assertFalse(other.exists())
            self.assertEqual(self.source.read_bytes(), data)

    def test_fragment_after_initial_destination_and_goto(self):
        for action, page in [(b"", 1), (b"/OpenAction [5 0 R /Fit]", 2),
                             (b"/OpenAction << /S /GoTo /D [5 0 R /Fit] >>", 2)]:
            data = example(b"2.0", action, extra={
                2: b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 120 90] >>",
                5: doc.page(b"/Resources << >> /Annots [6 0 R]"),
                6: b"<< /Subtype /Text /Rect [5 5 15 15] /NM (note) >>"})
            result = self.request(data, "opening")
            self.assertEqual(result["page"], page)
            self.assertEqual([(x["Parameter"], x["page"], x["Resolved"], x["zoom"]) for x in result["steps"]],
                [("zoom", page, True, 1.75), ("comment", None, False, None), ("page", 1, True, None),
                 ("zoom", 1, True, 1.25), ("fdf", None, False, None)])
            self.assertEqual([(x["Parameter"], x["page"], x["Resolved"]) for x in result["applied"]],
                [("view", page, True), ("fdf", None, True), ("zoom", page, True)])
            self.assertTrue(result["invalid"] and result["missing"] and result["cancelled"])

    def test_deprecation_provider_before_and_after_policy(self):
        for modern in (False, True):
            for portable in (b"", b"/UF (portable) /F (fallback)"):
                data = base(extra={4: core.stream(core.RED,
                    b"/F << /Type /Filespec /Unix (offline) " + portable + b" >>")}, v20=modern)
                ordinary, strict = self.compare(data, "file-external")
                self.assertEqual((ordinary["calls"], ordinary["pixels"]["Green"], ordinary["pixels"]["Red"]),
                                 (1, 255, 0))
                if modern and not portable:
                    self.assertEqual((strict["calls"], strict["pixels"]["ink"]), (0, 0))
                else:
                    self.assertEqual(strict, ordinary)

    def test_deprecation_complete_output_preflight(self):
        for version in ("1.7", "2.0"):
            generated = self.write(version)
            old = example(version.encode(), page=b"/Resources << /ProcSet [/PDF] >>")
            for raw in (generated, old):
                with mock.patch.dict(os.environ, FREESLATE_PDF_PASSWORD="ExampleOwner" if raw == generated else ""):
                    result = self.request(raw, "output")
                self.assertEqual(result["ordinary"], {"status": "NoViolationsDetected", "Length": len(raw), "same": True})
                self.assertEqual(result["cancelled"], {"status": "OperationCanceledException", "Length": 0})
                if raw == old and version == "2.0":
                    self.assertEqual(result["strict"], {"status": "InvalidDataException", "Length": 0})
                else:
                    self.assertEqual(result["strict"], result["ordinary"])
        for bad in (b"invalid", example(b"2.0", page=b"/Resources 17")):
            result = self.request(bad, "output")
            for outcome in result.values():
                self.assertEqual(outcome["Length"], 0)
