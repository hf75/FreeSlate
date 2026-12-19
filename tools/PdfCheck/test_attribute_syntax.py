"""Attribute object types before decoding and standard owner restrictions."""
import unittest

import test_pdf as core
import test_tagged as tags
from test_attribute_values import document


def attr(values,owner=b"Layout",role=b"P",modern=True):
    return document(b"/A << /O /"+owner+b" "+values+b" >>",role=role,modern=modern)


class TestAttributeSyntax(unittest.TestCase):
    setUp=core.TestImport.setUp
    diagnostics=tags.TestTagged.diagnostics

    def test_logical_edges_colours_and_border_suppression(self):
        for modern in False,True:
            good=attr(b"/Color [0 .5 1] /BackgroundColor [.2 .2 .2] /Padding [1 2 -2 0] "
                      b"/BorderColor [[0 .5 1] [1 1 1] null [0 0 0]] /BorderThickness [0 .5 2 null] "
                      b"/BorderStyle [/Double /Solid /Groove null]",modern=modern)
            self.assertEqual(self.diagnostics(good),set())
        for entry in [b"/BorderColor [0 1 2]",b"/BackgroundColor [0 1]",b"/BorderThickness -1",
                      b"/Padding [1 2 null 0]",b"/BorderStyle [/Solid /Solid null /Unknown]",b"/Color (red)"]:
            with self.subTest(entry=entry):
                self.assertIn("structure.attributeValue",self.diagnostics(attr(entry)))

    def test_writing_modes_and_integer_orientation_by_edition(self):
        for modern in False,True:
            for entry in (b"/WritingMode /BtLr",b"/TextPosition /Sub"):
                self.assertEqual(bool(self.diagnostics(attr(entry,modern=modern))),not modern)
            for value in (b"/Auto",b"-180",b"360",b"90.0",b"0",b"-270",b"45",b"(Auto)"):
                ok=value in (b"/Auto",b"-180",b"360",b"0") or value==b"90.0" and not modern
                self.assertEqual("structure.attributeValue" not in self.diagnostics(
                    attr(b"/GlyphOrientationVertical "+value,modern=modern)),ok,value)

    def test_block_inline_and_column_parameter_types(self):
        for entry in (b"/ColumnCount 0",b"/ColumnCount 2.0",b"/ColumnGap []",b"/ColumnWidths [15 /Auto]",
                      b"/TextAlign /Left",b"/TextIndent (3)",b"/BlockAlign /End",b"/BBox [1 2 3]",
                      b"/LineHeight /Large",b"/TextDecorationThickness -1",b"/TextDecorationType (Underline)",
                      b"/RubyAlign /Left",b"/RubyPosition /Top",b"/TPadding 2.0"):
            with self.subTest(entry=entry):
                self.assertIn("structure.attributeValue",self.diagnostics(attr(entry)))
        for modern in False,True:
            self.assertEqual(self.diagnostics(attr(b"/ColumnCount 4 /ColumnGap [1 2] /ColumnWidths [4.5] "
                b"/WritingMode /TbRl /TextAlign /Justify /TextIndent -4 /LineHeight /Normal "
                b"/RubyAlign /Distribute /RubyPosition /Before /TPadding [-2 .5 1 0]",role=b"Sect",modern=modern)),set())

    def test_illustration_with_explicit_placement_requires_a_numeric_extent(self):
        for modern in False,True:
            for placement,size in ((b"Block",b"Height"),(b"Inline",b"Width")):
                args=b"/Placement /"+placement+b" /"+size
                self.assertIn("structure.illustrationExtent",self.diagnostics(
                    attr(args+b" /Auto",role=b"Formula",modern=modern)))
                self.assertEqual(self.diagnostics(attr(args+b" 12",role=b"Figure",modern=modern)),set())
            data=document(b"/C /Art /A << /O /Layout /Width 80 >>",
                b"/ClassMap << /Art << /O /Layout /Placement /Inline >> >>",role=b"Figure",modern=modern)
            self.assertEqual(self.diagnostics(data),set())

    def test_standard_owners_class_values_and_element_restrictions(self):
        self.assertIn("structure.attributeValue",self.diagnostics(document(
            b"",b"/ClassMap << /Unused << /O /Layout /LineHeight true >> >>")))
        for key,owner in ((b"/ListNumbering /Disc",b"Layout"),(b"/Width 20",b"Table"),
                          (b"/ColSpan 1",b"List"),(b"/Subtype /LineNum",b"Layout")):
            self.assertIn("structure.attributeOwner",self.diagnostics(attr(key,owner)))
        self.assertEqual(self.diagnostics(attr(b"/Color /Sepia",b"HTML-5.00")),set())
        for key,owner in ((b"/Summary (Info)",b"Table"),(b"/ContinuedList true",b"List")):
            self.assertIn("structure.attributeElement",self.diagnostics(attr(key,owner)))
        for entry in (b"/RowSpan 1.0",b"/ColSpan 0",b"/Scope /BothWays",b"/Headers [1]"):
            self.assertIn("structure.attributeValue",self.diagnostics(attr(entry,b"Table",b"TH")))

    def test_list_numbering_and_artifact_edition_limits(self):
        for modern in False,True:
            for item in (b"Description",b"Ordered",b"Unordered"):
                data=attr(b"/ListNumbering /"+item,b"List",b"L",modern)
                self.assertEqual("structure.attributeValue" in self.diagnostics(data),not modern)
            data=attr(b"/Type /Inline /Subtype /LineNum /BBox [0 0 10 5]",b"Artifact",b"Artifact",modern)
            self.assertEqual("structure.attributeValue" in self.diagnostics(data),not modern)
        for entry in (b"/Type /Background",b"/Subtype (Header)",b"/BBox [1 2 3]"):
            self.assertIn("structure.attributeValue",self.diagnostics(attr(entry,b"Artifact",b"Artifact")))
