"""Version thresholds and developer extension declarations, ISO 32000 7.5, 7.7 and 7.12."""
import json
from check_session import probe
import subprocess
import unittest
import zlib

import test_pdf as core
import test_document as doc
from test_validation import base


def example(version=b"1.7", catalog=b"", page=b"/Resources << >>", extra=None, content=core.RED):
    items = {1: doc.catalog(catalog), 3: doc.page(page)}
    items.update(extra or {})
    data = base(content, extra=items, v20=version == b"2.0")
    return data.replace(b"%PDF-1.7", b"%PDF-" + version, 1)


def extensions(entries, version=b"1.7", extra=None):
    return example(version, b"/Extensions << " + entries + b" >>", extra=extra)


class TestEditions(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def audit(self, source, status=0):
        self.source.write_bytes(source)
        proc = probe(core.CHECK, "validate", self.source, timeout=30)
        self.assertTrue(proc.stdout, proc.stderr)
        self.report = json.loads(proc.stdout)
        self.assertEqual(proc.returncode, status, self.report)
        self.assertEqual(self.report["Outcome"], {0: "NoViolationsDetected", 1: "ViolationsFound",
                                                 3: "Incomplete"}[status])
        self.assertEqual(self.source.read_bytes(), source)
        return {issue["Code"] for issue in self.report["Issues"]}

    def test_square_and_circle_share_the_markup_opacity_threshold(self):
        def sample(version,kind,key=b"CA"):
            return example(version,page=b"/Resources << >> /Annots [5 0 R]",
                extra={5:b"<< /Type /Annot /Subtype /"+kind+b" /Rect [2 3 50 55] /"+key+b" 0.5 >>"})
        for kind in (b"Square",b"Circle"):
            self.assertEqual(self.audit(sample(b"1.3",kind),1),{"FeatureVersion"})
            self.assertFalse(self.audit(sample(b"1.4",kind)))
            self.assertFalse(self.audit(sample(b"1.7",kind)))
            self.assertEqual(self.audit(sample(b"1.7",kind,b"ca"),1),{"FeatureVersion"})

    def test_catalog_page_thresholds_and_upgrade(self):
        old = example(b"1.3", b"/Collection << >> /ViewerPreferences << /Duplex /DuplexFlipLongEdge >>",
                      b"/Resources << >> /UserUnit 1.5 /Tabs /R")
        self.assertEqual(self.audit(old, 1), {"FeatureVersion"})
        self.assertEqual({(i["ObjectNumber"], i["Page"]) for i in self.report["Issues"]}, {(1, None), (3, 1)})
        self.assertEqual(len(self.report["Issues"]), 4)
        self.assertEqual(self.render(old), (255, 0, 0))
        data = example(b"1.4", b"/Version /1.6", b"/Resources << >> /UserUnit 1.5")
        self.assertFalse(self.audit(data))
        self.assertEqual((self.report["HeaderVersion"], self.report["EffectiveVersion"]), ("1.4", "1.6"))
        self.assertFalse(self.audit(example(b"1.7", b"/Version /1.4", b"/Resources << >> /UserUnit 1.5")))
        self.assertEqual(self.report["EffectiveVersion"], "1.7")

    def test_private_data_and_unreachable_objects_do_not_set_version(self):
        from PIL import Image
        from test_jpx import encode
        def detached(stream):
            return example(b"1.0", b"/Private << /UserUnit 1 /OCProperties << >> >>",
                           extra={5:doc.page(b"/UserUnit 2 /Tabs /C"),
                                  6:b"<< /Type /ExtGState /ca .5 >>", 7:stream})
        attrs = (b"/Type /XObject /Subtype /Image /Name /Detached /Width 1 /Height 1 "
                 b"/ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /JPXDecode")
        self.assertFalse(self.audit(detached(core.stream(encode(Image.new("L",(1,1),127)), attrs))))
        # A detached declaration does not raise the document version. Its
        # own syntax and encoded bytes are still subject to local checks.
        issues = self.audit(detached(core.stream(b"",b"/Filter /JPXDecode")),1)
        self.assertNotIn("FeatureVersion",issues)
        self.assertLessEqual({"JpxFilterOwner","ImageFilterData"},issues)

    def test_action_chain_and_viewer_modes(self):
        opts = b"/PageMode /UseAttachments /PageLayout /TwoPageLeft /OpenAction 5 0 R"
        actions = {5: b"<< /S /Named /N /LastPage /Next [6 0 R 7 0 R] >>",
                   6: b"<< /S /JavaScript /JS (never execute) >>",
                   7: b"<< /S /SetOCGState /State [] >>"}
        self.assertIn("FeatureVersion", self.audit(example(b"1.4", opts, extra=actions), 1))
        issues = self.report["Issues"]
        self.assertEqual(len([i for i in issues if i["Code"] == "FeatureVersion"]), 3)
        self.assertNotIn("never execute", json.dumps(self.report))
        self.assertFalse(self.audit(example(b"1.6", opts, extra=actions)))

    def test_filter_thresholds_and_xref_stream(self):
        item = core.stream(zlib.compress(core.RED), b"/Filter [/FlateDecode]")
        self.assertEqual(self.audit(example(b"1.1", extra={4: item}), 1), {"FeatureVersion"})
        self.assertEqual(self.report["Issues"][0]["ObjectNumber"], 4)
        self.assertFalse(self.audit(example(b"1.2", extra={4: item})))
        self.assertIn("FeatureVersion", self.audit(core.compressed().replace(b"1.7", b"1.4", 1), 1))
        self.assertTrue(any(i["Clause"] == "7.5.8" for i in self.report["Issues"]))

    def test_nested_resource_threshold_and_shared_cycle(self):
        page = b"/Resources << /XObject << /F 5 0 R >> >>"
        form = core.stream(b"/T gs", b"/Type /XObject /Subtype /Form /BBox [0 0 60 60] "
                           b"/Resources << /ExtGState << /T 6 0 R >> /XObject << /Back 5 0 R >> >>")
        extra = {5: form, 6: b"<< /Type /ExtGState /ca 0.6 >>"}
        self.assertEqual(self.audit(example(b"1.3", page=page, extra=extra, content=b"/F Do"), 1), {"FeatureVersion"})
        self.assertEqual(self.report["Issues"][0]["ObjectNumber"], 6)
        self.assertFalse(self.audit(example(b"1.4", page=page, extra=extra, content=b"/F Do")))

    def test_page_output_intents_and_annotation_subtype(self):
        page = b"/Resources << >> /OutputIntents [] /Annots [5 0 R]"
        extra = {5: b"<< /Subtype /Redact /Rect [10 10 20 20] >>"}
        # A pending redaction independently triggers a safety warning.
        self.assertEqual(self.audit(example(b"1.6", page=page, extra=extra), 1), {"FeatureVersion", "ReaderWarning"})
        self.assertEqual({i["ObjectNumber"] for i in self.report["Issues"]}, {3, 5})
        self.assertFalse(self.audit(example(b"2.0", page=b"/Resources << >> /OutputIntents []")))

    def test_adobe_single_extension_does_not_require_a_20_url(self):
        declaration = b"/Type /Extensions /ADBE << /Type /DeveloperExtensions /BaseVersion /1.7 /ExtensionLevel 3 >>"
        self.assertEqual(self.audit(extensions(declaration), 3), {"UnverifiedExtension"})
        self.assertFalse(self.report["Completed"])
        self.assertEqual(self.report["Issues"][0]["ObjectNumber"], 1)
        # PDF 1.7 products can implement Enforce using the Adobe extension.
        data = example(catalog=b"/ViewerPreferences << /PrintScaling /None /Enforce [/PrintScaling] >> "
                        b"/Extensions << " + declaration + b" >>")
        self.assertEqual(self.audit(data, 3), {"UnverifiedExtension", "VersionExtension"})
        self.assertTrue(all(i["Severity"] == "Limitation" for i in self.report["Issues"]))

    def test_multiple_extension_dictionaries_and_20_upgrade(self):
        entries = (b"/ISO_ [<< /BaseVersion /2.0 /ExtensionLevel 32001 /ExtensionRevision (:2022) "
                   b"/URL (https://www.iso.org/standard/45874.html) >> "
                   b"<< /BaseVersion /2.0 /ExtensionLevel 32002 /ExtensionRevision (:2022) "
                   b"/URL (https://www.iso.org/standard/45875.html) >>]")
        data = example(b"2.0", b"/Version /2.0 /Extensions << " + entries + b" >>")
        self.assertEqual(self.audit(data.replace(b"%PDF-2.0", b"%PDF-1.7"), 3), {"UnverifiedExtension"})
        self.assertEqual(self.report["EffectiveVersion"], "2.0")
        self.assertIn("ExtensionArrayVersion", self.audit(extensions(entries), 1))
        for value in (b"", b"/URL /Bad", b"/URL ()"):
            data = extensions(b"/TEST << /BaseVersion /2.0 /ExtensionLevel 3 " + value + b" >>", b"2.0")
            self.assertIn("ExtensionUrl", self.audit(data, 1))

    def test_extension_schema_errors(self):
        for data, code in [
            (example(catalog=b"/Extensions 7"), "ExtensionDictionary"),
            (extensions(b"/Type /Extensions"), "EmptyExtensions"),
            (extensions(b"/Type /Wrong /TEST << >>"), "ExtensionType"),
            (extensions(b"/ABCDE << /BaseVersion /1.7 /ExtensionLevel 1 >>"), "ExtensionPrefix"),
            (extensions(b"/TEST 4"), "DeveloperDictionary"),
            (extensions(b"/TEST []", b"2.0"), "EmptyExtensionArray"),
            (extensions(b"/TEST << /Type /Wrong >>"), "DeveloperType"),
            (extensions(b"/TEST << /BaseVersion /2.0 /ExtensionLevel 8 >>"), "ExtensionBaseVersion"),
            (extensions(b"/TEST << /BaseVersion 1.7 /ExtensionLevel 8 >>"), "ExtensionBaseVersion"),
            (extensions(b"/TEST << /BaseVersion /1.7 /ExtensionLevel 1.5 >>"), "ExtensionLevel"),
            (extensions(b"/TEST << /ExtensionRevision /Bad >>", b"2.0"), "ExtensionRevision")
        ]:
            with self.subTest(code=code):
                self.assertIn(code, self.audit(data, 1))

    def test_direct_objects_required_at_all_levels(self):
        for data in [
            example(catalog=b"/Extensions 5 0 R", extra={5: b"<< /TEST << >> >>"}),
            extensions(b"/TEST 5 0 R", extra={5: b"<< /BaseVersion /1.7 /ExtensionLevel 3 >>"}),
            extensions(b"/TEST << /BaseVersion /1.7 /ExtensionLevel 5 0 R >>", extra={5: b"3"}),
            extensions(b"/TEST << /BaseVersion /1.7 /ExtensionLevel 3 /Private [<< /X 5 0 R >>] >>",
                       extra={5: b"(value)"})
        ]:
            self.assertIn("IndirectExtension", self.audit(data, 1))
