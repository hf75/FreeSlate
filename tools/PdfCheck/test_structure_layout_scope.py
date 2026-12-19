"""Layout attribute precedence, placement applicability and legacy bounds."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_attribute_values import document
from test_structure_layout import attrs, box, layout, run, structure
from test_tagged_reading import simple


def marked_table(modern, bounded=False, second=False, paint=True):
    bbox = b"/A << /O /Layout /BBox [0 0 20 20] >>" if bounded else b""
    body = b"/TD << /MCID 0 >> BDC " + (b"1 1 4 4 re f" if paint else b"q Q") + b" EMC"
    owners = b"0 [9 0 R]" + (b" 1 [9 0 R]" if second else b"")
    items = {
        5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [" + owners + b"] >> >>",
        7: b"<< /P 6 0 R /S /Table /K 8 0 R " + bbox + b" >>",
        8: b"<< /P 7 0 R /S /TR /K 9 0 R >>",
        9: b"<< /P 8 0 R /S /TD /Pg 3 0 R /K [0 " +
           (b"<< /Type /MCR /MCID 0 /Pg 10 0 R >>" if second else b"") + b"] >>",
    }
    if second:
        items.update({
            2: b"<< /Type /Pages /Count 2 /MediaBox [0 0 120 90] /Kids [3 0 R 10 0 R] >>",
            10: b"<< /Type /Page /Parent 2 0 R /Contents 11 0 R /StructParents 1 /Resources << >> >>",
            11: core.stream(body),
        })
    return simple(body, modern=modern, more=items)


class TestStructureLayoutScope(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def test_format_owner_overrides_standard_across_classes(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = document(b"/C /Export /A << /O /Layout /StartIndent 3 >>",
                                b"/ClassMap << /Export << /O /HTML-4.01 /StartIndent 9 >> >>", modern=modern)
                for fmt, expected in ((None, 3), ("HTML-4.01", 9), ("XML-1.00", 3)):
                    row, = layout(self, data, Format=fmt, Objects=[7])["Elements"]
                    self.assertEqual(row["Values"]["StartIndent"], expected)
                    self.assertEqual(row["Sources"]["StartIndent"]["ClassName"], "Export" if expected == 9 else None)

    def test_legacy_single_page_figure_and_table_require_bounds(self):
        for modern in (False, True):
            self.validate(marked_table(modern), *([] if modern else ["structure.singlePageBounds"]))
            self.validate(marked_table(modern, True))
            self.assertIn("StructureCellWidth", {r["Code"] for r in self.report["PortabilityAdvice"]})
            self.validate(marked_table(modern, second=True))
            self.validate(marked_table(modern, paint=False))
            self.validate(simple(role=b"Figure", modern=modern), *([] if modern else ["structure.singlePageBounds"]))
            self.validate(simple(role=b"Figure", modern=modern, leaf=attrs(b"/BBox [1 1 3 3]")))
            self.validate(simple(b"/Figure << /MCID 0 >> BDC BT ET EMC", role=b"Figure", modern=modern))

    def test_before_ignores_indents_and_block_allows_negative_offsets(self):
        data = structure({
            6: (5, b"Document", b""),
            7: (6, b"Figure", attrs(b"/Placement /Before /Height 7 /StartIndent 5 /EndIndent 4")),
            8: (6, b"P", attrs(b"/StartIndent -4 /EndIndent 3")),
        })
        result = layout(self, data, Parent=6, Runs=[run(7), run(8)], Reflow=True, Area=box(0, 0, 40, 40))
        expected = [box(0, 0, 40, 7), box(-4, 7, 41, 10)]
        self.assertEqual([x["Content"] for x in result["Stack"]["Boxes"]], expected)
        self.assertEqual([x["Box"]["Content"] for x in result["Flow"]["Items"]], expected)

    def test_hanging_indent_is_inherited_but_applied_to_text_blocks(self):
        data = structure({
            6: (5, b"Document", b""), 7: (6, b"Sect", attrs(b"/TextIndent -4")),
            8: (7, b"P", b""), 9: (8, b"Span", b""),
        })
        for parent, first, expected in ((7, True, 0), (8, True, -4), (8, False, 0)):
            result = layout(self, data, Parent=parent, Runs=[run(9, 12)], First=first, Area=box(0, 0, 20, 20))
            self.assertEqual(result["Line"]["Boxes"][0]["Content"]["Left"], expected)

    def test_local_attribute_scope_and_inheritable_exceptions(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                for entries in (b"/Width 20", b"/Height 19", b"/ColumnCount 2 /ColumnGap 1"):
                    self.validate(document(attrs(entries), modern=modern), "structure.attributeElement")
                self.validate(document(attrs(b"/StartIndent 3 /GlyphOrientationVertical 90 "
                                             b"/RubyPosition /After /TextIndent 1"), role=b"Sect", modern=modern))
                self.validate(document(attrs(b"/ColumnCount 2 /ColumnWidths [30 20]"),
                                       role=b"Sect", modern=modern))
                self.validate(document(attrs(b"/SpaceBefore 4"), role=b"Sect", modern=modern),
                              "structure.attributeElement")
                self.validate(document(b"", parent=attrs(b"/ColumnCount 2"), modern=modern),
                              *([] if modern else ["structure.attributeElement"]))

    def test_nested_flexible_and_explicit_placement_scope(self):
        figure = b"<< /P 7 0 R /S /Figure /A << /O /Layout /SpaceAfter 3 /BBox [0 0 8 10] %s >> >>"
        for placement, expected in ((b"", ["structure.attributeElement"]),
                                    (b"/Placement /Block /Height 10", [])):
            with self.subTest(placement=placement):
                self.validate(document(b"/K 8 0 R", extra={8: figure % placement}), *expected)
        self.validate(document(attrs(b"/SpaceAfter 3 /BBox [0 0 8 10]"), role=b"Figure"))

    def test_published_format_owner_names_and_private_keys(self):
        for modern in (False, True):
            owners = ["XML-1.00", "HTML-3.20", "HTML-4.01", "OEB-1.00", "RTF-1.05"]
            owners.extend(["CSS-1", "CSS-2", "CSS-3", "HTML-5.00", "RDFa-1.10", "ARIA-1.1"]
                          if modern else ["CSS-1.00", "CSS-2.00"])
            entries = [b"<< /O /%s /TextIndent %d /Extra /%s >>" % (name.encode(), i, name.encode())
                       for i, name in enumerate(owners, 1)]
            data = document(b"/A [<< /O /Layout /TextIndent 17 >> " + b" ".join(entries) + b"]", modern=modern)
            for i, owner in enumerate([None] + owners):
                with self.subTest(modern=modern, owner=owner):
                    result = layout(self, data, Format=owner, Objects=[7], Attributes=["TextIndent", "Extra"])
                    row, = result["Elements"]
                    self.assertEqual(row["Values"], dict(TextIndent=i or 17, Extra=owner))
                    self.assertEqual(row["Sources"]["TextIndent"]["Owner"], owner or "Layout")
