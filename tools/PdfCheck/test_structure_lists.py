"""Hierarchical and continued lists, labelled items and non-semantic content."""
import unittest
import test_pdf as core
import test_tagged as tags
import test_document as doc
from test_structure_layout import attrs,layout,structure
from test_tagged_flow import lines


def numbering(style=b"Decimal",extra=b""):
    return attrs(b"/ListNumbering /"+style+b" "+extra,b"List")


class TestStructureLists(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    diagnostics=tags.TestTagged.diagnostics

    def test_list_hierarchy_and_lists_in_body_have_different_parents(self):
        for modern in False,True:
            nodes={6:(5,b"Document",b""),7:(6,b"L",numbering()),8:(7,b"Caption",b""),
                9:(7,b"LI",b""),10:(9,b"Lbl",b""),11:(9,b"LBody",b""),
                12:(11,b"L",b""),13:(12,b"LI",b""),
                14:(7,b"L",b""),15:(14,b"LI",b""),
                16:(7,b"LI",b""),17:(7,b"Div",b""),18:(17,b"L",b""),19:(18,b"LI",b"")}
            data=structure(nodes,modern)
            root,inside,direct,wrapped=layout(self,data)["Lists"]
            self.assertEqual([(i["ObjectNumber"],i["Number"],i["FallbackLabel"]) for i in root["Items"]],
                             [(9,1,None),(16,2,"2")])
            self.assertEqual(root["Items"][0]["Labels"],[10])
            self.assertEqual(root["Items"][0]["Bodies"],[11])
            self.assertEqual((inside["ParentList"],inside["Level"]),(None,1))
            for sub in direct,wrapped:
                self.assertEqual((sub["ParentList"],sub["Level"],sub["Numbering"]),(7,2,"Decimal"))
                self.assertEqual(sub["Items"][0]["FallbackLabel"],"1")

    def test_explicit_and_implicit_continuation_across_other_content(self):
        data=structure({6:(5,b"Document",b""),7:(6,b"L",numbering(b"UpperRoman")+b" /ID <00ff>"),
            8:(7,b"LI",b""),9:(7,b"LI",b""),10:(6,b"P",b""),
            11:(6,b"L",numbering(b"UpperRoman",b"/ContinuedList true")),12:(11,b"LI",b""),
            13:(6,b"L",numbering(b"Decimal")),14:(13,b"LI",b""),
            15:(6,b"L",numbering(b"LowerRoman",b"/ContinuedList true /ContinuedFrom <00ff>")),16:(15,b"LI",b"")},
            root=b"/IDTree << /Names [<00ff> 7 0 R] >>")
        self.assertEqual(self.diagnostics(data),set())
        lists=layout(self,data)["Lists"]
        self.assertEqual([(l["ContinuedFrom"],l["FirstNumber"]) for l in lists],
                         [(None,1),(7,3),(None,1),(7,3)])
        self.assertEqual([item["FallbackLabel"] for l in lists for item in l["Items"]],["I","II","III","1","iii"])

    def test_continuations_do_not_leak_into_children_or_other_fragments(self):
        data=structure({6:(5,b"Document",b""),7:(6,b"L",numbering()),8:(7,b"LI",b""),
             9:(6,b"L",numbering(extra=b"/ContinuedList true")),10:(9,b"LI",b""),11:(9,b"L",b""),12:(11,b"LI",b"")})
        self.assertEqual([l["FirstNumber"] for l in layout(self,data)["Lists"]],[1,2,1])
        for bad in (b"/ContinuedList true",b"/ContinuedList true /ContinuedFrom (absent)"):
            data=structure({6:(5,b"Document",b""),7:(6,b"L",numbering(extra=bad))})
            self.assertIn("structure.listReference",self.diagnostics(data))
        ns=b"/NS 11 0 R"
        data=structure({6:(5,b"Document",ns),7:(6,b"L",ns),8:(7,b"LI",ns),9:(6,b"DocumentFragment",ns),
             10:(9,b"L",numbering(extra=b"/ContinuedList true")+b" "+ns)},
             root=b"/Namespaces [11 0 R]",extra={11:b"<< /NS (http://iso.org/pdf2/ssn) >>"})
        self.assertIn("structure.listReference",self.diagnostics(data))

    def test_alphabet_follows_language_and_rolls_over(self):
        nodes={6:(5,b"Document",b"/Lang (el-GR)"),7:(6,b"L",numbering(b"LowerAlpha"))}
        for n in range(8,33): nodes[n]=(7,b"LI",b"")
        nodes[33]=(6,b"L",numbering(b"UpperAlpha")+b" /Lang (es)")
        for n in range(34,49): nodes[n]=(33,b"LI",b"")
        greek,spanish=layout(self,structure(nodes))["Lists"]
        self.assertTrue(greek["Ordered"])
        self.assertEqual([i["FallbackLabel"] for i in greek["Items"]][-3:],["ψ","ω","αα"])
        self.assertEqual(spanish["Items"][-1]["FallbackLabel"],"Ñ")

    def test_list_numbering_defaults_and_bullets(self):
        for modern in False,True:
            nodes={6:(5,b"Document",b"")}
            for i,kind in enumerate((b"None",b"Disc",b"Circle",b"Square",b"Unknown",b"Ordered",b"Description")):
                nodes[7+2*i]=(6,b"L",numbering(kind))
                nodes[8+2*i]=(7+2*i,b"LI",b"")
            lists=layout(self,structure(nodes,modern))["Lists"]
            self.assertEqual([l["Items"][0]["FallbackLabel"] for l in lists],[None,"•","○","■",None,None,None])
            self.assertEqual(lists[4]["Numbering"],"None")
            self.assertEqual([l["Ordered"] for l in lists],[False]*5+[modern,False])

    def test_private_omits_subtree_nonstruct_keeps_descendants(self):
        for modern in False,True:
            for role,expected in ((b"Private",""),(b"NonStruct","ab")):
                data=lines(b"(AB) Tj",modern=modern,more={
                    10:b"<< /S /Document /P 9 0 R /K 12 0 R >>",
                    11:b"<< /S /P /Pg 3 0 R /P 12 0 R /K 0 >>",
                    12:b"<< /S /"+role+b" /Pg 3 0 R /P 10 0 R /K 11 0 R /ActualText (wrapper) >>"})
                info=self.inspect(data,"--assistive")
                self.assertEqual(info["Text"],"ab")
                self.assertEqual(info["LogicalText"],expected)
                self.assertEqual(info["AssistiveContent"]["Text"],expected)
