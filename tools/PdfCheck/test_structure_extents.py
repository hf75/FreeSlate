"""Graphic bounds, application of explicit dimensions and block allocation."""
import unittest

import test_pdf as core
import test_validation as diag
from test_attribute_values import document
from test_structure_layout import attrs, box, layout, run, structure


def graphics():
    return [dict(Bounds=box(-3, -8, 24, 22), Clip=box(0, 0, 40, 40)),
            dict(Bounds=box(15, 3, 12, 14)),
            dict(Bounds=box(90, 90, 5, 5), Clip=box(0, 0, 40, 40))]


class TestStructureExtents(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def test_graphic_bounds_clipping_and_overrides(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = structure({6: (5, b"Document", b""), 7: (6, b"P", b""),
                                  8: (7, b"Figure", b""),
                                  9: (7, b"Formula", attrs(b"/Width 20 /Height /Auto")),
                                  10: (7, b"Form", attrs(b"/BBox [5 5 35 17] /Height 14"))}, modern=modern)
                result = layout(self, data, Parent=7, Runs=[run(i, Graphics=graphics()) for i in [8, 9, 10]])
                line = result["Line"]
                self.assertEqual([x["Content"] for x in line["Boxes"]],
                                 [box(0, 0, 27, 17), box(27, 0, 20, 17), box(47, 3, 30, 14)])
                self.assertEqual(line["BlockSize"], 17)
                for item in line["Boxes"]:
                    self.assertEqual(item["Allocation"], item["Content"])

    def test_grid_size_vertical_axes_and_explicit_width(self):
        data = structure({6: (5, b"Document", b""), 7: (6, b"Table", attrs(b"/WritingMode /TbRl /Width 50")),
                          8: (7, b"TR", b""), 9: (8, b"TH", b""), 10: (8, b"TH", b""),
                          11: (7, b"TR", b""), 12: (11, b"TD", attrs(b"/Width 15 /Height 9")),
                          13: (11, b"TD", attrs(b"/Width 18"))})
        result = layout(self, data, Area=box(0, 0, 60, 60), Objects=[7],
                        Runs=[run(9, Graphics=graphics()), run(10, 4, 3),
                              run(12, Graphics=graphics()), run(13, 5, 12)])
        table, = result["Elements"]
        self.assertEqual(table["GridSize"], dict(Inline=35, Block=39))
        self.assertEqual(table["Size"], dict(Inline=50, Block=39))
        self.assertEqual(table["Grid"], [box(33, 0, 27, 17), box(33, 17, 27, 18),
                                         box(21, 0, 12, 17), box(21, 17, 12, 18)])

    def test_bounding_box_on_rectangular_content(self):
        for modern in (False, True):
            self.validate(document(attrs(b"/BBox [2 3 39 40]"), role=b"P", modern=modern))
            self.validate(document(attrs(b"/BBox [2 3 39 40]"), role=b"Annot", modern=modern))

    def test_end_of_flow_ignores_trailing_space_even_for_floats(self):
        for placement in [b"Before", b"Start", b"End"]:
            with self.subTest(placement=placement):
                data = structure({6: (5, b"Document", b""),
                                  7: (6, b"Figure", attrs(b"/Placement /" + placement +
                                                          b" /SpaceBefore 4 /SpaceAfter 8"))})
                result = layout(self, data, Parent=6, Runs=[run(7, 9, 12)],
                                Area=box(0, 0, 40, 30), Reflow=True)
                self.assertEqual(result["Stack"]["BlockSize"], 12)
                self.assertEqual(result["Flow"]["BlockSizes"], [12])
                for item in (result["Stack"]["Boxes"][0], result["Flow"]["Items"][0]["Box"]):
                    self.assertEqual(item["Allocation"], item["Content"])

    def test_float_after_edge_relative_to_text_baseline(self):
        for placement, left, top, width in [(b"Start", 0, -5, 6), (b"End", 34, -5, 6),
                                            (b"Before", 0, 0, 40), (b"Block", 0, 0, 6)]:
            with self.subTest(placement=placement):
                data = structure({6: (5, b"Document", b""),
                                  7: (6, b"Figure", attrs(b"/Placement /" + placement +
                                                          b" /Width 6 /Height 12 /BaselineShift 2"))})
                result = layout(self, data, Parent=6, Runs=[run(7, 9, 18, FloatBaseline=9)],
                                Area=box(0, 0, 40, 30), Reflow=True)
                for item in (result["Stack"]["Boxes"][0], result["Flow"]["Items"][0]["Box"]):
                    self.assertEqual(item["Content"], box(left, top, width, 12))

    def test_cell_inline_and_block_alignment_options(self):
        for block, top, inline, left in [(b"Before", 0, b"Start", 0), (b"Middle", 9, b"Center", 17),
                                         (b"After", 18, b"End", 34), (b"Justify", 0, b"Start", 0)]:
            with self.subTest(block=block, inline=inline):
                data = structure({6: (5, b"Document", b""),
                                  7: (6, b"TD", attrs(b"/InlineAlign /" + inline + b" /BlockAlign /" + block)),
                                  8: (7, b"P", b"")})
                result = layout(self, data, Parent=7, Runs=[run(8, 6, 12)], Area=box(0, 0, 40, 30))
                self.assertEqual(result["Stack"]["Boxes"][0]["Content"], box(left, top, 6, 12))

    def test_text_position_line_height_and_inheritance_boundary(self):
        for height, expected in [(b"Normal", 15), (b"Auto", 12), (b"14", 14)]:
            with self.subTest(height=height):
                data = structure({6: (5, b"Document", b""), 7: (6, b"P", attrs(b"/LineHeight /Normal")),
                                  8: (7, b"Span", attrs(b"/TextPosition /Sup /BaselineShift 3 /LineHeight " +
                                                       (b"/" + height if height != b"14" else height))),
                                  9: (8, b"Span", b""), 10: (8, b"P", attrs(b"/TextPosition /Sub"))})
                result = layout(self, data, Parent=7, Runs=[run(9, 8, FontSize=10), run(7, 3, FontSize=10)])
                _, root, _, nested, inner = result["Elements"]
                self.assertEqual([x["Values"]["TextPosition"] for x in (root, nested, inner)], ["Normal", "Sup", "Sub"])
                self.assertEqual(inner["Values"]["LineHeight"], "Normal")
                self.assertEqual(nested["BaselineShift"], 3)
                self.assertAlmostEqual(result["Line"]["BlockSize"], expected)

    def test_raise_or_lower_a_single_text_run(self):
        for shift, expected in [(b"3", 0), (b"-3", 3)]:
            data = structure({6: (5, b"Document", b""), 7: (6, b"P", b""),
                              8: (7, b"Span", attrs(b"/BaselineShift " + shift))})
            line = layout(self, data, Parent=7, Runs=[run(8, 8, FontSize=10)])["Line"]
            self.assertAlmostEqual(line["BlockSize"], 15)
            self.assertAlmostEqual(line["Boxes"][0]["Content"]["Top"], expected)
