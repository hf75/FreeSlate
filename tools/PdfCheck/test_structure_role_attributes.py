"""Inherited versus local attributes on lists, printed forms, tables and artifacts."""
import unittest

import test_pdf as core
import test_validation as diag
import test_tagged as tags
from test_structure_layout import attrs, layout, structure
from test_structure_lists import numbering
from test_structure_semantics import roles
from test_structure_tables import grid, td, th


class TestStructureRoleAttributes(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    diagnostics = tags.TestTagged.diagnostics

    def advice(self, data):
        self.validate(data)
        return {r["Code"] for r in self.report["PortabilityAdvice"]}

    def test_legacy_numbered_list_recommends_explicit_labels(self):
        for modern in (False, True):
            nodes = {6: (5, b"Document", b""), 7: (6, b"L", numbering()),
                     8: (7, b"LI", b""), 9: (8, b"LBody", b"")}
            self.assertEqual("StructureListLabels" in self.advice(roles(nodes, modern)), not modern)
            nodes[9] = (8, b"Lbl", b"")
            nodes[10] = (8, b"LBody", b"")
            source = roles(nodes, modern)
            self.assertNotIn("StructureListLabels", self.advice(source))
            item = layout(self, source)["Lists"][0]["Items"][0]
            self.assertIsNone(item["FallbackLabel"])
            self.assertEqual(item["Labels"], [9])

    def test_case_insensitive_list_language_and_unknown_numbering(self):
        for modern in (False, True):
            for lang in (b"TR-tr", b"tr-TR", b"Tr-Latn-TR", b"AZ-latn"):
                nodes = {6: (5, b"Document", b"/Lang (" + lang + b")"), 7: (6, b"L", numbering(b"LowerAlpha"))}
                for n in range(8, 24):
                    nodes[n] = (7, b"LI", b"")
                nodes.update({24: (6, b"L", numbering(b"Unrecognised")), 25: (24, b"LI", b"")})
                local, unknown = layout(self, structure(nodes, modern))["Lists"]
                values = [i["FallbackLabel"] for i in local["Items"]]
                self.assertEqual(values[values.index("ı") + 1], "i")
                self.assertEqual(unknown["Numbering"], "None")
                self.assertIsNone(unknown["Items"][0]["FallbackLabel"])

    def test_continuation_id_is_not_inherited_and_is_lossless(self):
        root = b"/IDTree << /Names [<8000> 7 0 R] >>"
        nodes = {6: (5, b"Document", b""), 7: (6, b"L", numbering() + b" /ID <8000>"),
                 8: (7, b"LI", b""), 9: (6, b"L", numbering(extra=b"/ContinuedFrom <8000>")),
                 10: (9, b"LI", b""), 11: (9, b"L", b""), 12: (11, b"LI", b"")}
        result = layout(self, structure(nodes, root=root))
        self.assertEqual([x["FirstNumber"] for x in result["Lists"]], [1, 2, 1])
        values = {e["ObjectNumber"]: e["Values"] for e in result["Elements"]}
        self.assertEqual(values[9]["ContinuedFrom"], "8000")
        self.assertIsNone(values[11]["ContinuedFrom"])
        self.assertFalse(values[11]["ContinuedList"])

    def test_recommend_part_for_printed_radio_controls(self):
        nodes = {6: (5, b"Document", b""), 7: (6, b"Div", b""), 8: (7, b"P", b""),
                 9: (7, b"Form", attrs(b"/Role /rb /Desc (North)", b"PrintField")),
                 10: (7, b"Form", attrs(b"/Role /rb /Desc (South)", b"PrintField"))}
        self.assertIn("PrintFieldPart", self.advice(roles(nodes)))
        self.assertNotIn("PrintFieldPart", self.advice(roles(nodes, False)))
        nodes[7] = (6, b"Part", b"")
        self.assertNotIn("PrintFieldPart", self.advice(roles(nodes)))

    def test_table_specificity_uses_explicit_transitive_ancestry(self):
        for modern in (False, True):
            for scope in (b"Column", b"Row"):
                header = b"/Scope /" + scope
                row = [th(8, b"A", header), th(9, b"B", header + b" /Headers [(A)]"),
                       th(10, b"C", header + b" /Headers [(B)]")]
                with self.subTest(modern=modern, scope=scope):
                    bad = grid([row, [td(11, b"/Headers [(A) (C)]")]], modern=modern)
                    self.assertEqual("structure.tableHeaderOrder" in self.diagnostics(bad), modern)
                    good = grid([row, [td(11, b"/Headers [(C) (A)]")]], modern=modern)
                    self.assertEqual(self.diagnostics(good), set())
                    cells = layout(self, good, Objects=[7])["Elements"][0]["Table"]["Cells"]
                    self.assertEqual([x["ObjectNumber"] for x in cells[-1]["Headers"]], [10, 9, 8])

    def test_scope_by_logical_axes_and_invalid_span_fallback(self):
        for mode in (b"LrTb", b"RlTb", b"TbRl", b"BtLr"):
            rows = [[th(8), th(9)], [th(10), th(11, value=b"/Short (FY)")]]
            data = grid(rows, mode, table=attrs(b"/Summary (Balance)", b"Table"))
            table = layout(self, data, Objects=[7])["Elements"][0]["Table"]
            self.assertEqual([x["Scope"] for x in table["Cells"]], ["Both", "Column", "Row", "Both"])
            self.assertEqual((table["Summary"], table["Cells"][-1]["Short"]), ("Balance", "FY"))
        data = grid([[td(8, b"/ColSpan -2 /RowSpan (two)")]], modern=False)
        self.assertIn("structure.attributeValue", self.diagnostics(data))
        cell = layout(self, data, Objects=[7])["Elements"][0]["Table"]["Cells"][0]
        self.assertEqual((cell["RowSpan"], cell["ColSpan"]), (1, 1))

    def test_artifact_type_subtype_and_noninheritance(self):
        def sample(kind, subtype):
            return roles({6: (5, b"Document", b""),
                          7: (6, b"Artifact", attrs(b"/Type /" + kind + b" /Subtype /" + subtype +
                                                    b" /BBox [10 10 18 17]", b"Artifact")),
                          8: (7, b"Span", b"")})
        for name in (b"Header", b"Footer", b"Watermark", b"PageNum", b"Bates",
                     b"LineNum", b"Redaction", b"ADBE_Sheet", b"XXPage"):
            data = sample(b"Inline" if name in (b"LineNum", b"Redaction") else b"Pagination", name)
            self.assertFalse({"StructureArtifactType", "StructureArtifactSubtype"} & self.advice(data))
        data = sample(b"Page", b"Custom")
        self.assertTrue({"StructureArtifactType", "StructureArtifactSubtype"} <= self.advice(data))
        node, child = layout(self, data, Objects=[7, 8])["Elements"]
        self.assertEqual(node["Size"], dict(Inline=8, Block=7))
        for key in ("Type", "Subtype", "BBox"):
            self.assertIsNotNone(node["Values"][key])
            self.assertIsNone(child["Values"][key])

    def test_format_owners_select_list_table_and_artifact_attributes(self):
        owner = b"ADBE_Export"
        data = structure({6: (5, b"Document", b""), 7: (6, b"L", attrs(b"/ListNumbering /Square", owner)),
                          8: (7, b"LI", b""), 9: (6, b"Table", attrs(b"/Summary (Example)", owner)),
                          10: (9, b"TR", b""), 11: (10, b"TH", attrs(b"/Short (Kg)", owner)),
                          12: (6, b"Artifact", attrs(b"/Type /Inline /Subtype /LineNum", owner) + b" /NS 13 0 R")},
                         root=b"/Namespaces [13 0 R]", extra={13: b"<< /NS (http://iso.org/pdf2/ssn) >>"})
        for selected in (None, owner.decode()):
            report = layout(self, data, Format=selected)
            nodes = {e["ObjectNumber"]: e for e in report["Elements"]}
            self.assertEqual(report["Lists"][0]["Numbering"], "Square" if selected else "None")
            self.assertEqual(nodes[9]["Table"]["Summary"], "Example" if selected else None)
            self.assertEqual(nodes[9]["Table"]["Cells"][0]["Short"], "Kg" if selected else None)
            self.assertEqual(nodes[12]["Values"]["Subtype"], "LineNum" if selected else None)
