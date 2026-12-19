"""PDF 2.0 Table 370 inline lists and the earlier block-only L."""
import unittest

import test_pdf as core
import test_validation as diag
from test_structure_layout import attrs, layout, structure
from test_structure_semantics import roles


class TestStructureListContext(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def test_list_defaults_follow_enclosing_block_and_namespace(self):
        tree = {6: (5, b"Document", b""), 7: (6, b"Sect", b""), 8: (7, b"L", b""),
                9: (8, b"LI", b""), 10: (7, b"P", b""), 11: (10, b"NonStruct", b""),
                12: (11, b"L", b""), 13: (12, b"LI", b""), 14: (13, b"LBody", b"")}
        for source, inner in ((roles(tree), "Inline"), (structure(tree), "Block"), (structure(tree, False), "Block")):
            self.validate(source)
            result = layout(self, source, Objects=[8, 12])
            self.assertEqual([(r["Category"], r["Placement"]) for r in result["Elements"]],
                             [("Block", "Block"), (inner, inner)])
            self.assertEqual(result["Lists"][1]["Items"][0]["Bodies"], [14])

    def test_mapped_list_placement_and_block_spacing(self):
        mapped = b" /NS 9 0 R"
        objects = {9: b"<< /NS (urn:letters) /RoleMapNS << /Letters [/L 10 0 R] >> >>",
                   10: b"<< /NS (http://iso.org/pdf2/ssn) >>"}
        for placement, expected in ((None, "Inline"), (b"Inline", "Inline"), (b"Block", "Block")):
            options = b"/SpaceBefore 4" + (b" /Placement /" + placement if placement else b"")
            raw = structure({6: (5, b"Document", b"/NS 10 0 R"), 7: (6, b"P", b"/NS 10 0 R"),
                             8: (7, b"Letters", attrs(options) + mapped)}, root=b"/Namespaces [9 0 R 10 0 R]",
                            extra=objects)
            row, = layout(self, raw, Objects=[8])["Elements"]
            self.assertEqual((row["Role"], row["Category"], row["Placement"]), ("L", expected, expected))
            self.validate(raw, *(["structure.attributeElement"] if expected == "Inline" else []))
