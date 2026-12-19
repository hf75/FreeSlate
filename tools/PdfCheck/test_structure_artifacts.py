"""ISO 32000 chapter 14.8.2, artifact tagging and Unicode guidance."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_tagged_reading import cid_text, simple


class TestStructureArtifacts(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def advice(self, data):
        self.validate(data)
        return {row["Code"] for row in self.report["PortabilityAdvice"]}

    def test_tagging_claim_requires_structure_and_boolean(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                self.validate(diag.base(v20=modern))
                for flag in (b"", b"/MarkInfo << /Marked false >>", b"/MarkInfo << /Marked null >>"):
                    self.validate(diag.base(extra={1: doc.catalog(flag)}, v20=modern))
                for flag, code in ((b"/MarkInfo << /Marked true >>", "structure.root"),
                                   (b"/MarkInfo << /Marked 1 >>", "structure.markInfo")):
                    self.validate(diag.base(extra={1: doc.catalog(flag)}, v20=modern), code)
                self.validate(simple(modern=modern))

    def test_artifact_subtypes_and_reflow(self):
        def codes(props, modern):
            stream = b"/Artifact " + (b"<< " + props + b" >> BDC" if props else b"BMC") + b" EMC"
            return self.advice(diag.base(stream, v20=modern))

        for modern in (False, True):
            with self.subTest(modern=modern):
                self.assertEqual("ArtifactProperties" in codes(None, modern), not modern)
                self.assertIn("ArtifactPagination", codes(b"/Type /Layout /Subtype /Header", modern))
                self.assertIn("ArtifactSubtypeName", codes(b"/Type /Pagination /Subtype /Custom", modern))
                for name in (b"Header", b"Footer", b"Watermark", b"ADBE_Sheet", b"XXPage"):
                    warnings = codes(b"/Type /Pagination /Subtype /" + name, modern)
                    self.assertFalse({"ArtifactPagination", "ArtifactSubtypeName"} & warnings)
                for name in (b"PageNum", b"LineNum", b"Redaction", b"Bates"):
                    warnings = codes(b"/Type /Pagination /Subtype /" + name, modern)
                    self.assertEqual("ArtifactSubtypeName" in warnings, not modern)

    def test_marked_artifacts_in_structure_tree(self):
        artifact = b"/Artifact << /MCID 0 /ActualText (folio) >> BDC 1 1 2 2 re f EMC"
        self.validate(simple(artifact), "structure.artifactRole")
        self.validate(simple(b"/Artifact BMC /P << /MCID 0 >> BDC EMC EMC"), "structure.artifactRole")
        self.validate(simple(b"/Artifact BMC EMC /P << /MCID 0 >> BDC EMC"))
        self.validate(simple(b"/Artifact << /MCID 0 >> BDC EMC", modern=False))
        for role, extra in [(b"Artifact", b""), (b"Folio", b"/RoleMapNS << /Folio [/Artifact 8 0 R] >>")]:
            with self.subTest(role=role):
                ns = b"<< /NS (http://iso.org/pdf2/ssn) " + extra + b" >>"
                data = simple(artifact, role=role, root=b"/Namespaces [8 0 R]", leaf=b"/NS 8 0 R", more={8: ns})
                self.validate(data)
                info = self.inspect(data, "--assistive")
                self.assertEqual(info["Text"], "folio")
                self.assertEqual(info["LogicalText"], "")
                self.assertEqual(info["AssistiveContent"]["Text"], "")

    def test_unicode_private_use_and_optional_mappings(self):
        for scalar in ("a", "\ue000", "\uf8ff", "\U000f0000", "\U0010fffd", "\U0001f575", "a\ue010"):
            with self.subTest(value=scalar):
                value = scalar.encode("utf-16-be").hex().encode()
                table = (b"1 begincodespacerange <0000> <ffff> endcodespacerange "
                         b"1 beginbfchar <0001> <" + value + b"> endbfchar")
                self.assertEqual("TaggedPrivateUse" in self.advice(cid_text(True, uni=table)),
                                 scalar not in ("a", "\U0001f575"))
                self.assertNotIn("TaggedPrivateUse", self.advice(cid_text(False, uni=table)))
        self.assertIn("TaggedUnicode", self.advice(cid_text(True, outside=True)))
        self.assertIn("TaggedUnicode", self.advice(cid_text(True, props=b"/ActualText (X)")))
        self.validate(cid_text(True), "structure.unicode")
