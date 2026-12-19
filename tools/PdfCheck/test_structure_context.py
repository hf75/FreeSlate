"""Nested documents, grouping choices and inline content in ISO 32000 chapter 14.8."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
import test_xmp_resources as resources
from test_pdf_metadata import packet
from test_structure_layout import box, layout, run
from test_structure_semantics import roles


class TestStructureContext(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate
    graph = resources.TestXmpResources.graph

    def test_fragment_metadata_and_independent_heading_sequences(self):
        elements = {
            6: (5, b"Document", b"/Type /StructElem /Metadata 10 0 R"),
            7: (6, b"H1", b""),
            8: (6, b"DocumentFragment", b"/Type /StructElem /Metadata 11 0 R"),
            9: (8, b"H", b""),
        }
        additions = {n: core.stream(packet(), resources.TYPE) for n in (10, 11)}
        data = roles(elements, additions=additions)
        self.validate(data)
        sources = self.graph(data, -1)["Sources"]
        self.assertEqual({(s["OwnerObject"], s["StreamObject"], s["Scope"]) for s in sources},
                         {(6, 10, "StructElem"), (8, 11, "StructElem")})
        elements[12] = (8, b"H2", b"")
        self.validate(roles(elements, additions=additions), "structure.headings")

    def test_label_emphasis_and_strong_content_keep_their_order(self):
        nodes = {
            6: (5, b"Document", b"/Pg 3 0 R"), 7: (6, b"H1", b""), 8: (7, b"Lbl", b"/ActualText (1 )"),
            9: (7, b"Span", b"/ActualText (Heading)"), 10: (6, b"P", b""),
            11: (10, b"Em", b"/ActualText (first )"), 12: (10, b"Strong", b"/ActualText (second)"),
            13: (10, b"Em", b"/ActualText ( last)"), 14: (6, b"L", b""), 15: (14, b"LI", b""),
            16: (15, b"Lbl", b"/ActualText (a)"), 17: (15, b"LBody", b"/ActualText (entry)"),
            18: (15, b"Lbl", b"/ActualText (b)"),
        }
        data = roles(nodes)
        self.validate(data)
        result = self.inspect(data, "--assistive")
        first, second, _ = result["Structure"][0]["Children"]
        self.assertEqual([x["Role"] for x in first["Children"]], ["Lbl", "Span"])
        self.assertEqual([x["Role"] for x in second["Children"]], ["Em", "Strong", "Em"])
        self.assertIn("first second last", result["LogicalText"])
        self.assertEqual(layout(self, data)["Lists"][0]["Items"][0]["Labels"], [16, 18])

    def test_legacy_inline_block_is_atomic(self):
        nodes = {
            6: (5, b"Document", b"/Pg 3 0 R"), 7: (6, b"P", b""), 8: (7, b"Span", b""),
            9: (8, b"P", b""), 10: (7, b"Span", b""),
        }
        data = roles(nodes, False)
        result = layout(self, data, Parent=7, Runs=[run(8, 15), run(9, 8), run(10, 6)],
                        Area=box(0, 0, 20, 20), Reflow=True)["Flow"]
        self.assertEqual([entry["Line"] for entry in result["Items"]], [0, 1, 1])
        self.assertEqual(result["Items"][2]["Box"]["Content"], box(8, 10, 6, 10))

    def test_legacy_inline_roles_and_quote_scope(self):
        nodes = {
            6: (5, b"Document", b"/Pg 3 0 R"), 7: (6, b"P", b""), 8: (7, b"Quote", b""),
            9: (7, b"Note", b""), 10: (9, b"Lbl", b""), 11: (7, b"Reference", b""),
            12: (7, b"BibEntry", b""), 13: (12, b"Lbl", b""), 14: (7, b"Code", b""),
        }
        data = roles(nodes, False)
        self.validate(data)
        self.assertNotIn("LegacyQuote", {w["Code"] for w in self.report["PortabilityAdvice"]})
        by_id = {e["ObjectNumber"]: e["Category"] for e in layout(self, data)["Elements"]}
        self.assertEqual([by_id[k] for k in (8, 9, 11, 12, 14)], ["Inline"] * 5)
        nodes[15] = (8, b"P", b"")
        self.validate(roles(nodes, False))
        self.assertIn("LegacyQuote", {w["Code"] for w in self.report["PortabilityAdvice"]})

    def test_subdivision_label_and_caption_artifact(self):
        data = roles({
            6: (5, b"Document", b"/Pg 3 0 R"), 7: (6, b"P", b""), 8: (7, b"Sub", b""),
            9: (8, b"Lbl", b"/ActualText (2)"), 10: (8, b"Span", b"/ActualText (verse)"),
            11: (6, b"Figure", b""), 12: (11, b"Caption", b""),
            13: (12, b"Span", b"/ActualText (description)"),
            14: (12, b"Artifact", b"/ActualText (ignore)"),
        })
        self.validate(data)
        result = self.inspect(data, "--assistive")
        paragraph, figure = result["Structure"][0]["Children"]
        self.assertEqual(paragraph["Children"][0]["Children"][0]["Role"], "Lbl")
        caption, = figure["Children"]
        self.assertEqual([x["Role"] for x in caption["Children"]], ["Span", "Artifact"])
        self.assertIn("description", result["LogicalText"])
        self.assertNotIn("ignore", result["LogicalText"])
        self.assertNotIn("ignore", result["AssistiveContent"]["Text"])
