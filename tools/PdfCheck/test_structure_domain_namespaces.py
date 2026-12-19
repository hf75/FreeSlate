"""Same-spelling roles, explicit namespaces and alternate MathML mappings."""
import unittest

import test_pdf as core
import test_document as doc
import test_tagged as tags
from test_tagged_reading import simple


def mapped_formula(parent=b"Formula", root=b"math", child_attribute=b""):
    return simple(more={
        5: b"<< /Type /StructTreeRoot /K 6 0 R /Namespaces [8 0 R] /ParentTree << /Nums [0 [10 0 R]] >> >>",
        7: b"<< /S /" + parent + b" /P 6 0 R /K 9 0 R >>",
        8: b"<< /NS (http://www.w3.org/1998/Math/MathML) /RoleMapNS << /math /Span /mrow /Span /mi /Span >> >>",
        9: b"<< /S /" + root + b" /NS 8 0 R /K 10 0 R /P 7 0 R >>",
        10: b"<< /S /mi /NS 8 0 R /P 9 0 R /Pg 3 0 R /K 0 " + child_attribute + b" >>",
    })


class TestStructureDomainNamespaces(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    diagnostics = tags.TestTagged.diagnostics

    def test_scoped_mapping_is_distinct_from_undefined_namespace(self):
        for target, expected, space in [(None, "P", "pdf"), (8, "H1", "pdf2"), (9, "Span", "pdf")]:
            with self.subTest(target=target):
                data = simple(role=b"Topic", leaf=b"/NS %d 0 R" % target if target else b"",
                              root=b"/Namespaces [8 0 R 9 0 R 10 0 R] /RoleMap << /Topic /Subheading /Subheading /P >>",
                              more={8: b"<< /NS (urn:example:headings) /RoleMapNS << /Topic [/H1 10 0 R] >> >>",
                                    9: b"<< /NS (urn:example:spans) /RoleMapNS << /Topic /Span >> >>",
                                    10: b"<< /NS (http://iso.org/pdf2/ssn) >>"})
                self.assertEqual(self.diagnostics(data), set())
                child = self.inspect(data)["Structure"][0]["Children"][0]
                self.assertEqual((child["SourceRole"], child["Role"]), ("Topic", expected))
                self.assertEqual(child["Namespace"], f"http://iso.org/{space}/ssn")
                self.assertEqual(child["SourceNamespace"] is None, target is None)
        missing = simple(role=b"Topic", leaf=b"/NS 8 0 R",
                         more={8: b"<< /NS (urn:unlisted) /RoleMapNS << /Topic /Span >> >>"})
        self.assertIn("structure.namespace", self.diagnostics(missing))

    def test_alternate_role_keeps_mathml_source_requirements(self):
        field = b"/A << /O /NSO /NS 8 0 R /mathvariant (normal) >>"
        data = mapped_formula(child_attribute=field)
        self.assertEqual(self.diagnostics(data), set())
        math = self.inspect(data)["Structure"][0]["Children"][0]["Children"][0]
        self.assertEqual((math["SourceRole"], math["Role"]), ("math", "Span"))
        self.assertEqual(math["Children"][0]["Attributes"][0]["Namespace"], "http://www.w3.org/1998/Math/MathML")
        for invalid in [mapped_formula(parent=b"P"), mapped_formula(root=b"mrow")]:
            self.assertIn("structure.math", self.diagnostics(invalid))
        self.assertIn("structure.mathAttribute", self.diagnostics(mapped_formula(
            child_attribute=b"/A << /O /Layout /Color [1 0 0] >>")))
