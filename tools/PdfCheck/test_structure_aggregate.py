"""Integrated tagged revisions, Annex L root cells and logical layout boundaries."""
import unittest

import test_document as doc
import test_incremental_copy as incremental
import test_pdf as core
import test_tagged as tags
import test_validation as diag
from test_extraction import show
from test_structure_layout import attrs, box, layout, run, structure
from test_structure_revision import mark
from test_structure_vocabulary import COMMON, MODERN
from test_tagged_flow import lines


class TestStructureAggregate(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend
    read = incremental.TestIncrementalCopy.read
    validate = diag.TestValidation.validate
    inspect = doc.TestDocument.inspect
    tree = tags.TestTagged.tree
    diagnostics = tags.TestTagged.diagnostics

    def test_published_paragraph_binds_content_and_layout(self):
        for modern in False, True:
            with self.subTest(modern=modern):
                source = lines(b"45 0 Td (B) Tj", "North ", "South", modern, more={
                    9: (b"<< /Type /StructTreeRoot /K 10 0 R /ParentTree << /Nums [0 [null 11 0 R]] >> "
                        b"/RoleMap << /Intro /P >> >>"),
                    11: (b"<< /Type /StructElem /S /Intro /P 10 0 R /Pg 3 0 R /K 1 "
                         b"/A << /O /Layout /StartIndent 3 /TextIndent 2 >> >>")},
                    opening=(b"/Artifact << /Type /Pagination /Subtype /Footer /BBox [0 0 100 15] "
                             b"/Attached [/Bottom] >> BDC "+show(b"0 -70 Td (B) Tj")+b" EMC "
                             b"/P << /MCID 1 >> BDC "+show(b"(A) Tj")+b" EMC "))
                patch = dict(Element=11, PageMarks=[mark(1, 0)], UserProperties=[dict(Name="edition", Text="first")])
                # EC3 issue 308 allows an unused parent slot for a real MCID.
                self.assertEqual("structure.unlinked" in self.diagnostics(source), not modern)
                saved = self.amend(source, dict(Structure=[patch]))
                self.validate(saved)
                reader = self.read(saved)
                self.assertEqual(self.read(source).pages[0].get_contents().get_data(),
                                 reader.pages[0].get_contents().get_data())
                flags = reader.root_object["/MarkInfo"]
                self.assertTrue(flags["/Marked"] and flags["/UserProperties"])
                root = reader.root_object["/StructTreeRoot"]
                self.assertEqual(root["/RoleMap"]["/Intro"], "/P")
                self.assertEqual([obj.idnum for obj in root["/ParentTree"]["/Nums"][1].get_object()], [11,11])
                first, second = root["/K"]["/K"]["/K"]
                self.assertEqual((first, second["/MCID"], second.raw_get("/Pg").idnum), (1,0,3))
                info = self.inspect(saved, "--assistive")
                self.assertEqual(info["LogicalText"], "North South")
                self.assertEqual(info["AssistiveContent"]["Text"], "North South")
                self.assertEqual(info["Structure"][0]["Children"][0]["UserProperties"],
                                 [dict(Name="edition", DisplayValue="first")])
                paragraph = layout(self, saved, Objects=[11], Attributes=["StartIndent","TextIndent"])["Elements"][0]
                self.assertEqual((paragraph["Role"], paragraph["Category"], paragraph["Values"]),
                                 ("P", "Block", dict(StartIndent=3, TextIndent=2)))

    def test_annex_l_every_root_slot(self):
        roles = {"H1" if r.startswith("H") and r[1:].isdigit() else r for r in COMMON+MODERN}
        self.assertEqual(len(roles), 41)
        for role in sorted(roles):
            with self.subTest(role=role):
                self.assertEqual("structure.documentRoot" in self.tree(root=role), role!="Document")
        direct = diag.base(b"", {1:doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >>"),
                                 5:b"<< /Type /StructTreeRoot /K 0 >>"}, True)
        self.assertIn("structure.rootItem", self.diagnostics(direct))

    def test_layout_attribute_groups_and_inheritance_boundary(self):
        # EC3 issues 223 and 226. Cross the group, block and inline levels in one walk.
        data = structure({6:(5,b"Document",attrs(b"/WritingMode /TbRl /ColumnCount 3 /ColumnGap [2] "
                              b"/ColumnWidths [30 32] /BorderColor [0 .5 1] /BorderThickness 2 /Padding 4")),
                          7:(6,b"P",attrs(b"/StartIndent 3 /SpaceAfter 8 /TextPosition /Sup /LineHeight 12 "
                              b"/TextDecorationType /Underline /TextDecorationColor [1 0 0] "
                              b"/TextDecorationThickness 2 /GlyphOrientationVertical 90")),
                          8:(7,b"Span",attrs(b"/BaselineShift 2")),
                          9:(8,b"Span",b""),
                          10:(7,b"Figure",attrs(b"/Placement /Block /Width 5 /Height 3")),
                          11:(10,b"Span",b"")})
        inherited = dict(WritingMode="TbRl", BorderColor=[0,.5,1], BorderThickness=2, StartIndent=3,
                         TextPosition="Sup", TextDecorationColor=[1,0,0], TextDecorationThickness=2,
                         GlyphOrientationVertical=90)
        local = dict(ColumnCount=1, ColumnGap=None, ColumnWidths=None, Padding=0, SpaceAfter=0,
                     Width="Auto", Height="Auto", BaselineShift=0)
        direct = dict(TextDecorationType="Underline", LineHeight=12)
        elements = layout(self, data, Area=box(0,0,60,98), Attributes=list(inherited | local | direct))["Elements"]
        self.assertEqual(elements[0]["Columns"], [box(0,0,60,30),box(0,32,60,32),box(0,66,60,32)])
        self.assertEqual(elements[3]["Values"], inherited | local | direct)
        self.assertEqual(elements[5]["Values"], inherited | local | dict(TextDecorationType="None", LineHeight="Normal"))
        self.assertEqual(set(elements[5]["Sources"]), set(inherited))

    def test_mixed_line_auto_keeps_strut_and_includes_shifted_bounds(self):
        for modern in False, True:
            for rise in (6, -6):
                with self.subTest(modern=modern, rise=rise):
                    data = structure({6:(5,b"Document",b""), 7:(6,b"P",b""),
                                      8:(7,b"Span",attrs(b"/LineHeight /Auto /BaselineShift %d"%rise)),
                                      9:(7,b"Figure",attrs(b"/Placement /Inline /Width 7 /Height 8"))}, modern)
                    text = run(8, 20, FontSize=10, Baseline=8)
                    area = box(0,0,100,60)
                    placed = layout(self, data, Parent=7, Area=area, Runs=[text, run(9)], Reflow=True)
                    line = placed["Line"]
                    self.assertEqual(placed["Flow"]["BlockSizes"], [line["BlockSize"]])
                    self.assertEqual([item["Box"] for item in placed["Flow"]["Items"]], line["Boxes"])
                    baseline = max(8,8+rise)
                    self.assertEqual((line["Baseline"],line["BlockSize"]), (baseline,baseline+max(0,4-rise)))
                    self.assertEqual([b["Content"] for b in line["Boxes"]],
                                     [box(0,baseline-8-rise,20,12),box(20,baseline-8,7,8)])
                    self.assertTrue(all(b["Content"]==b["Allocation"] for b in line["Boxes"]))
                    alone = layout(self, data, Parent=7, Area=area, Runs=[text])["Line"]
                    self.assertEqual((alone["BlockSize"], alone["Boxes"][0]["Content"]["Height"]), (12,12))
