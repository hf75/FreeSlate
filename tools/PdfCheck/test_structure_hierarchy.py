"""ISO 32000, 14.7.1 to 14.7.4. Root, element and role hierarchy."""
import unittest
import test_document as doc
import test_pdf as core
import test_validation as diag
from test_tagged_reading import simple


class TestStructureHierarchy(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    inspect = doc.TestDocument.inspect

    def test_dictionary_types_and_required_edges(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                for key in (b"Marked", b"UserProperties", b"Suspects"):
                    cat = doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /" + key + b" /true >>")
                    self.validate(simple(modern=modern, more={1: cat}), "structure.markInfo")
                root = core.stream(b"", b"/Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R]] >>")
                self.validate(simple(modern=modern, more={5: root}), "structure.root")
                leaf = core.stream(b"", b"/Type /StructElem /S /P /Pg 3 0 R /P 6 0 R /K 0")
                self.validate(simple(modern=modern, more={7: leaf}), "structure.kid")
                self.validate(simple(modern=modern, leaf=b"/Type (StructElem)"), "structure.kid")
                self.validate(simple(modern=modern, more={6: b"<< /P << >> /S /Document /K 7 0 R >>"}),
                              "structure.parent")
                self.validate(simple(modern=modern, more={7: b"<< /S /P /P 6 0 R /K [0] >>"}),
                              "structure.page")

    def test_roles_chains_and_self_mapping(self):
        for modern in (False, True):
            for source, mapping, result in (
                (b"P", b"/P /Span", "Span"),
                (b"P", b"/P /P", "P"),
                (b"Local", b"/Local /Middle /Middle /P /P /Local", "P"),
                (b"Local", b"/Local /P /P /Span", "Span" if modern else "P"),
            ):
                with self.subTest(modern=modern, mapping=mapping):
                    data = simple(modern=modern, role=source, root=b"/RoleMap << " + mapping + b" >>")
                    self.validate(data)
                    item = self.inspect(data)["Structure"][0]["Children"][0]
                    self.assertEqual((item["SourceRole"], item["Role"]), (source.decode(), result))
            self.validate(simple(modern=modern, root=b"/RoleMap << /Missing [/P] >>"), "structure.roleMap")
            self.validate(simple(modern=modern, root=b"/RoleMap << /Old 8 0 R >> /ClassMap << /Unused 8 0 R >>",
                                 more={8: b"null"}))

    def test_null_inside_arrays_and_parent_slots(self):
        # EC3 issue 308 distinguishes a missing key from an array with a null slot.
        for value in (b"null", b"8 0 R"):
            extra = {8: b"null"}
            self.validate(simple(more={**extra, 5: b"<< /Type /StructTreeRoot /K [6 0 R " + value +
                                           b"] /ParentTree << /Nums [0 [7 0 R]] >> >>"}), "structure.kid")
            self.validate(simple(more={**extra, 6: b"<< /S /Document /P 5 0 R /K [7 0 R " + value + b"] >>"}),
                          "structure.kid")
            for key, code in ((b"Ref", "ref"), (b"A", "owner"), (b"C", "class")):
                data = simple(leaf=b"/" + key + b" [" + value + b"]", more=extra)
                self.validate(data, "structure." + code)
            root = b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R " + value + b"]] >> >>"
            valid = simple(more={**extra, 5: root})
            self.validate(valid)
            self.assertEqual([x["MarkedContentId"] for x in self.inspect(valid)["StructureParents"]], [0])
