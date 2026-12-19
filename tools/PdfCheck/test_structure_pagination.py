"""ISO 32000 chapter 14.8.4, logical row groups and table fragments."""
import unittest

import test_pdf as core
import test_validation as diag
from test_structure_layout import box, layout, run
from test_structure_semantics import roles
from test_structure_tables import grid, td, th


class TestStructurePagination(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def advice(self, data):
        self.validate(data)
        return {r["Code"] for r in self.report["PortabilityAdvice"]}

    def pages(self, rows, runs, areas, modern=True, mode=b"LrTb"):
        data = grid(rows, mode=mode, modern=modern)
        result = layout(self, data, Runs=runs, Areas=areas, Reflow=True, Objects=[7])["Elements"][0]
        return result["Table"], result["Fragments"]

    def test_fragment_repetition_preserves_cell_identities(self):
        rows = [(b"THead", [th(8, b"H")]), (b"TBody", [td(9)]),
                (b"TBody", [td(10)]), (b"TFoot", [td(11)])]
        runs = [run(8, 18, 4), run(9, 13, 8), run(10, 10, 8), run(11, 12, 3)]
        for modern in (False, True):
            with self.subTest(modern=modern):
                table, pieces = self.pages(rows, runs, [box(0, 0, 20, 19), box(40, 6, 20, 19)], modern)
                groups = table["RowInfo"]
                self.assertEqual([g["GroupRole"] for g in groups], ["THead", "TBody", "TBody", "TFoot"])
                self.assertNotEqual(groups[1]["GroupObjectNumber"], groups[2]["GroupObjectNumber"])
                self.assertEqual([part["Rows"] for part in pieces], [[1, 2, 4], [1, 3, 4]])
                self.assertEqual([part["BlockSize"] for part in pieces], [15, 15])
                self.assertEqual([s["Index"] for p in pieces for s in p["Cells"]], [0, 1, 3, 0, 2, 3])
                self.assertFalse(any(p["Overset"] for p in pieces))
                self.assertEqual([s["Rectangle"] for s in pieces[1]["Cells"]], [
                    box(40, 6, 18, 4), box(40, 10, 18, 8), box(40, 18, 18, 3)])
                self.assertEqual([cell["ObjectNumber"] for cell in table["Cells"]], [8, 9, 10, 11])

    def test_row_spans_and_vertical_fragments(self):
        rows = [[td(8, b"/RowSpan 2"), td(9)], [td(10)], [td(11), td(12)]]
        runs = [run(8, 9, 12)] + [run(i, 9, 6) for i in range(9, 13)]
        table, pieces = self.pages(rows, runs, [box(0, 0, 10, 20), box(25, 0, 10, 20)], mode=b"TbRl")
        self.assertEqual([p["Rows"] for p in pieces], [[1, 2], [3]])
        self.assertEqual([p["Overset"] for p in pieces], [True, False])
        self.assertEqual([p["BlockSize"] for p in pieces], [12, 6])
        self.assertEqual(pieces[0]["Cells"][0]["Rectangle"], box(-2, 0, 12, 9))
        self.assertEqual(pieces[1]["Cells"][1]["Rectangle"], box(29, 9, 6, 9))
        self.assertTrue(all(g["GroupRole"] is None for g in table["RowInfo"]))

    def test_cross_group_span_and_last_area_overflow(self):
        rows = [(b"THead", [th(8, value=b"/RowSpan 2")]), (b"TBody", [td(9)]), (b"TBody", [td(10)])]
        runs = [run(8, 7, 12), run(9, 7, 6), run(10, 7, 10)]
        areas = [box(0, 0, 18, 12), box(40, 0, 18, 12)]
        _, pieces = self.pages(rows, runs, areas)
        self.assertEqual([part["Rows"] for part in pieces], [[1, 2], [3]])
        self.assertFalse(any(part["Overset"] for part in pieces))
        _, pieces = self.pages(rows, runs, areas[:1])
        self.assertTrue(pieces[0]["Overset"])
        self.assertEqual(pieces[0]["Rows"], [1, 2, 3])

    def test_legacy_list_table_and_contents_recipes(self):
        nodes = {6: (5, b"Document", b""), 7: (6, b"L", b""), 8: (7, b"Caption", b""),
                 9: (7, b"LI", b""), 10: (9, b"Lbl", b""), 11: (9, b"LBody", b""),
                 12: (6, b"Table", b""), 13: (12, b"THead", b""), 14: (12, b"TBody", b""),
                 15: (12, b"TFoot", b""), 16: (12, b"Caption", b""), 17: (6, b"TOC", b""),
                 18: (17, b"TOCI", b""), 19: (18, b"Reference", b""), 20: (18, b"TOC", b"")}
        hints = {"LegacyList", "LegacyListItem", "LegacyTable", "LegacyContents"}
        self.assertFalse(self.advice(roles(nodes, False)) & hints)
        for obj, parent in ((8, 7), (10, 9), (14, 12), (19, 18)):
            nodes[obj] = (parent, b"Span", b"")
        self.assertTrue(hints <= self.advice(roles(nodes, False)))
