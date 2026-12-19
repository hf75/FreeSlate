"""Standard-role advice, local note destinations and interlinear layout."""
import json
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_structure_layout import box, layout, run
from test_tagged_flow import lines


def roles(nodes, modern=True, additions=None, root=b"", catalog=b""):
    ns = b" /NS 20 0 R" if modern else b""
    objects = {
        1: doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >> " + catalog),
        5: b"<< /Type /StructTreeRoot /K 6 0 R " + (b"/Namespaces [20 0 R]" if ns else b"") + root + b" >>",
        **(additions or {}),
    }
    if modern:
        objects[20] = b"<< /Type /Namespace /NS (http://iso.org/pdf2/ssn) >>"
    for index, (parent, role, extra) in nodes.items():
        children = b" ".join(b"%d 0 R" % n for n, (p, _, _) in nodes.items() if p == index)
        kids = b" /K [" + children + b"]" if children else b""
        objects[index] = b"<< /S /" + role + b" /P %d 0 R" % parent + ns + kids + b" " + extra + b" >>"
    for index in range(5, max(objects)):
        objects.setdefault(index, b"null")
    return diag.base(b"", objects, modern)


def note_link(target, named=None):
    nodes = {
        6: (5, b"Document", b""),
        7: (6, b"P", b""),
        8: (6, b"FENote", b""),
        11: (7, b"Link", b"/K << /Type /OBJR /Pg 3 0 R /Obj 12 0 R >>"),
    }
    additions = {
        3: doc.page(b"/Resources << >> /Annots [12 0 R]"),
        12: b"<< /Type /Annot /Subtype /Link /P 3 0 R /Rect [2 2 3 3] /StructParent 1 " + target + b" >>",
    }
    catalog = b"" if named is None else b"/Names << /Dests << /Names [(note) " + named + b"] >> >>"
    return roles(nodes, additions=additions, root=b"/ParentTree << /Nums [1 11 0 R] >>", catalog=catalog)


class TestStructureSemantics(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def advice(self, data):
        self.validate(data)
        return {r["Code"] for r in self.report["PortabilityAdvice"]}

    def test_grouping_fragments_articles_and_heading_order(self):
        for role in (b"Document", b"Part", b"Art", b"Sect", b"Div", b"P"):
            data = roles({6: (5, role, b"")}, modern=False)
            self.assertEqual("StructureDocument" in self.advice(data), role == b"P")
        nodes = {6: (5, b"Document", b""), 7: (6, b"Art", b""), 8: (7, b"Sect", b""),
                 9: (8, b"Art", b"")}
        self.assertIn("StructureArticle", self.advice(roles(nodes, False)))
        nodes[9] = (6, b"Art", b"")
        self.assertNotIn("StructureArticle", self.advice(roles(nodes, False)))
        for modern in (False, True):
            nodes = {6: (5, b"Document", b""), 7: (6, b"P", b""), 8: (6, b"H", b"")}
            self.assertIn("StructureHeadingPosition", self.advice(roles(nodes, modern)))
            self.assertNotIn("StructureHeadingPosition", self.advice(roles(dict(reversed(nodes.items())), modern)))

    def test_title_and_subdivision_consistency(self):
        nodes = {6: (5, b"Document", b""), 7: (6, b"Title", b""), 8: (6, b"P", b""),
                 9: (8, b"Sub", b""), 10: (8, b"Sub", b"")}
        hints = self.advice(roles(nodes))
        self.assertFalse({"StructureTitle", "StructureSubCoverage"} & hints)
        nodes[11] = (6, b"Title", b"")
        nodes[12] = (8, b"Span", b"")
        self.assertTrue({"StructureTitle", "StructureSubCoverage"} <= self.advice(roles(nodes)))
        del nodes[7]
        self.assertIn("StructureTitle", self.advice(roles(nodes)))

    def test_footnote_reference_and_contextual_placement(self):
        nodes = {6: (5, b"Document", b""), 7: (6, b"P", b""), 8: (6, b"FENote", b"")}
        self.assertIn("StructureNoteReference", self.advice(roles(nodes)))
        nodes[7] = (6, b"P", b"/Ref [8 0 R]")
        self.assertNotIn("StructureNoteReference", self.advice(roles(nodes)))
        nodes[9] = (7, b"FENote", b"")
        elements = layout(self, roles(nodes))["Elements"]
        self.assertEqual({e["ObjectNumber"]: e["Category"] for e in elements if e["Role"] == "FENote"},
                         {8: "Block", 9: "Inline"})

    def test_linked_note_uses_local_structure_destination(self):
        for data in (note_link(b"/A << /S /GoTo /D [3 0 R /Fit] /SD [8 0 R /Fit] >>"),
                     note_link(b"/Dest (note)", b"<< /D [3 0 R /Fit] /SD [8 0 R /Fit] >>")):
            self.assertNotIn("StructureNoteReference", self.advice(data))
        self.assertIn("StructureNoteReference", self.advice(note_link(b"/Dest [3 0 R /Fit]")))

    def test_ruby_is_atomic_and_legacy_warichu_sequence_optional(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = roles({6: (5, b"Document", b""), 7: (6, b"P", b""), 8: (7, b"Warichu", b"")}, modern)
                self.validate(data, *(["structure.warichuSequence"] if modern else []))
                data = roles({
                    6: (5, b"Document", b""), 7: (6, b"P", b""), 8: (7, b"Span", b""),
                    9: (7, b"Ruby", b""), 10: (9, b"RB", b""), 11: (9, b"RT", b""),
                }, modern)
                self.validate(data)
                options = dict(Parent=7, Runs=[run(8, 10), run(10, 7), run(11, 6)], Reflow=True, Area=box(0, 0, 20, 20))
                flow = layout(self, data, **options)["Flow"]
                self.assertEqual([entry["Line"] for entry in flow["Items"]], [0, 1, 1])
                options["Runs"][1]["BreakOffsets"] = [5]
                path = self.out / "ruby.json"
                path.write_text(json.dumps(options), encoding="utf-8")
                bad = core.probe("structure-layout", self.source, path, timeout=60)
                self.assertNotEqual(bad.returncode, 0)

    def test_detect_possible_line_changes_within_ruby_components(self):
        more = {
            10: b"<< /Type /StructElem /S /Document /P 9 0 R /K 12 0 R >>",
            11: b"<< /Type /StructElem /S /RB /P 13 0 R /Pg 3 0 R /K 0 >>",
            12: b"<< /Type /StructElem /S /P /P 10 0 R /K 13 0 R >>",
            13: b"<< /Type /StructElem /S /Ruby /P 12 0 R /K [11 0 R 14 0 R] >>",
            14: b"<< /Type /StructElem /S /RT /P 13 0 R >>",
        }
        for modern in (False, True):
            self.validate(lines(b"(A) Tj T* (B) Tj", modern=modern, more=more), "structure.rubyLines")
            self.assertIn("RubyLine", self.advice(lines(b"(A) Tj 0 -12 Td (B) Tj", modern=modern, more=more)))
            self.assertNotIn("RubyLine", self.advice(lines(b"(A) Tj (B) Tj", modern=modern, more=more)))
