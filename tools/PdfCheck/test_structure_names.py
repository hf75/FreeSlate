"""ISO 32000-2, 14.7.4.2, namespace identities and attribute owners."""
import unittest
import test_document as doc
import test_pdf as core
import test_validation as diag
from test_structure_layout import layout
from test_tagged_reading import simple


def owned(name=b"Layout", mode=b"TbRl", outer=b"", via_class=False):
    selected = b"<< /O /NSO /NS 8 0 R /WritingMode /" + mode + b" >>"
    direct = b"<< /O /Layout /WritingMode /RlTb >>"
    root = b"/Namespaces [8 0 R]"
    if via_class:
        root += b" /ClassMap << /Main " + selected + b" >>"
        leaf = b"/C /Main /A " + direct
    else:
        leaf = b"/A [" + direct + b" " + selected + b"]"
    return simple(root=root, leaf=leaf, more={8: b"<< /NS (" + name + b") " + outer + b" >>"})


class TestStructureNames(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    inspect = doc.TestDocument.inspect

    def writing(self, data, target=None):
        row = layout(self, data, Objects=[7], Format=target, Attributes=["WritingMode"])["Elements"][0]
        return row["Values"]["WritingMode"]

    def test_namespace_qualified_standard_owner(self):
        data = owned()
        self.validate(data)
        attrs = self.inspect(data)["Structure"][0]["Children"][0]["Attributes"]
        self.assertEqual(len(attrs), 1)
        self.assertEqual((attrs[0]["Owner"], attrs[0]["Namespace"], attrs[0]["SourceOwner"],
                          attrs[0]["SourceNamespace"]), ("Layout", None, "NSO", "Layout"))
        self.assertEqual(self.writing(data), "TbRl")
        self.assertEqual(self.writing(owned(via_class=True)), "RlTb")
        self.validate(owned(mode=b"Other"), "structure.attributeValue")
        self.validate(owned(name=b"Table"), "structure.attributeOwner")
        for name in (b"urn:sample:layout", b"CSS-3"):
            custom = owned(name=name)
            self.validate(custom)
            self.assertEqual(self.writing(custom), "RlTb")
            self.assertEqual(self.writing(custom, name.decode()), "TbRl")

    def test_namespace_name_schema_and_role_membership(self):
        local = owned(name=b"Private", outer=b"/Schema (relative-schema.dtd)")
        self.validate(local)
        self.assertIn("StructureNamespaceUri", {row["Code"] for row in self.report["PortabilityAdvice"]})
        self.assertEqual(self.inspect(local)["StructureNamespaces"],
                         [dict(ObjectNumber=8, Name="Private", Schema="relative-schema.dtd")])
        self.validate(owned(name=b"urn:sample:local"))
        self.assertNotIn("StructureNamespaceUri", {row["Code"] for row in self.report["PortabilityAdvice"]})
        self.validate(owned(outer=b"/Schema false"), "structure.schema")
        self.validate(simple(role=b"Topic", root=b"/Namespaces [8 0 R]", leaf=b"/NS 8 0 R",
                      more={8: b"<< /NS (urn:custom) /RoleMapNS << /Topic [/P 9 0 R] >> >>",
                            9: b"<< /NS (http://iso.org/pdf/ssn) >>"}), "structure.roleMap")

    def test_untagged_custom_names_can_retain_their_local_role(self):
        catalog = doc.catalog(b"/StructTreeRoot 5 0 R")
        for modern in (False, True):
            data = simple(modern=modern, role=b"Customer", more={1: catalog})
            self.validate(data)
            self.assertEqual("StructureRoleMap" in {row["Code"] for row in self.report["PortabilityAdvice"]},
                             modern)
            element = self.inspect(data)["Structure"][0]["Children"][0]
            self.assertEqual((element["Role"], element["SourceRole"]), ("Customer", "Customer"))
