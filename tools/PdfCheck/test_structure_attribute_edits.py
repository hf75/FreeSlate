"""ISO 32000-1, 14.7.5 and ISO 32000-2, 14.7.6. Structural attribute edits."""
import unittest
from pypdf.generic import DictionaryObject

from test_attribute_values import document, USER, LAYOUT
import test_document as doc
import test_incremental_copy as incremental
import test_pdf as core
import test_validation as diag


class TestStructureAttributeEdits(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend
    read = incremental.TestIncrementalCopy.read
    validate = diag.TestValidation.validate
    inspect = doc.TestDocument.inspect

    def change(self, data, values):
        result = self.amend(data, dict(Structure=[dict(Element=7, UserProperties=values)]))
        self.validate(result)
        root = self.read(result).root_object
        return result, root, root["/StructTreeRoot"]["/K"]["/K"][0].get_object()

    def test_append_replace_remove_user_properties(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = document(b"/A " + LAYOUT, modern=modern, flag=b"")
                first, root, element = self.change(data, [dict(Name="label", Text="A")])
                self.assertEqual(root["/MarkInfo"]["/UserProperties"].value, True)
                self.assertEqual([x["/O"] for x in element["/A"]], ["/Layout", "/UserProperties"])
                self.assertNotIn("/R", element)
                second, _, element = self.change(first, [dict(Name="label", Text="B")])
                self.assertEqual(len(element["/A"]), 2)
                self.assertEqual(element["/A"][1]["/P"][0]["/V"], "B")
                third, root, element = self.change(second, [])
                self.assertIsInstance(element["/A"], DictionaryObject)
                self.assertEqual(element["/A"]["/SpaceBefore"], 4)
                self.assertEqual(root["/MarkInfo"]["/UserProperties"].value, False)
                self.assertEqual(self.inspect(third)["Structure"][0]["Children"][0]["UserProperties"], [])

    def test_property_removal_preserves_other_owner_revision_and_class_override(self):
        data = document(b"/A [" + LAYOUT + b" 4 " + USER + b" 3] /R 4", modern=False)
        _, _, element = self.change(data, [])
        self.assertEqual(element["/A"], [{"/O": "/Layout", "/SpaceBefore": 4}, 4])
        self.assertEqual(element["/R"], 4)
        _, _, element = self.change(document(), [])
        self.assertNotIn("/A", element)
        inherited = document(b"/C /Details", root=b"/ClassMap << /Details " + USER + b" >>")
        result, root, element = self.change(inherited, [])
        self.assertTrue(root["/MarkInfo"]["/UserProperties"].value)
        self.assertEqual(element["/C"], "/Details")
        self.assertEqual(element["/A"]["/P"], [])
        self.assertEqual(self.inspect(result)["Structure"][0]["Children"][0]["UserProperties"], [])

    def test_stream_attributes_and_legacy_ns_key(self):
        for modern in (False, True):
            entries = b"/O /ABCD_Tool /Value 17 /DL 3" + (b"" if modern else b" /NS (legacy)")
            data = document(b"/A 8 0 R", modern=modern, extra={8: core.stream(b"raw", entries)})
            self.validate(data)
            attributes = self.inspect(data)["Structure"][0]["Children"][0]["Attributes"]
            values = {row["Name"]: row["Value"] for row in attributes}
            self.assertEqual(values, {"Value": 17} if modern else {"Value": 17, "NS": "legacy"})

    def test_revision_creation_and_retention_of_unknown_attributes(self):
        for modern in (False, True):
            for original in (None, 5):
                source = b"/A << /O /ABCD_Tool /Item (keep) >>" + (
                    b" /R 5" if original is not None else b"")
                data = document(source, modern=modern, flag=b"")
                result = self.amend(data, dict(Structure=[dict(Element=7, Title="changed")]))
                self.validate(result)
                node = self.read(result).root_object["/StructTreeRoot"]["/K"]["/K"][0].get_object()
                self.assertEqual(node["/A"]["/Item"], "keep")
                self.assertEqual(node["/T"], "changed")
                self.assertEqual(node.get("/R"), 6 if original is not None else None if modern else 1)
