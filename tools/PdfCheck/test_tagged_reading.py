"""Tagged PDF, reverse associations, namespaces and assistive reading."""
import json
import subprocess
import unittest

import test_pdf as core
import test_fonts as fonts
import test_document as doc
import test_validation as diag
import test_tagged as old
import test_cid_maps as cid
import test_extraction as text
from inclusion_compare import DECLARATION


def simple(body=None,leaf=b"",modern=True,more=None,root=b"",properties=b"",role=b"P",catalog=b""):
    items = {
        1:doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >> /Lang (en) "+catalog),
        3:doc.page(b"/Resources << >> /StructParents 0 "+properties),
        5:b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R]] >> "+root+b" >>",
        6:b"<< /P 5 0 R /S /Document /K 7 0 R >>",
        7:b"<< /S /"+role+b" /Pg 3 0 R /P 6 0 R /K 0 "+leaf+b" >>"}
    items.update(more or {})
    return diag.base(body if body is not None else b"/P << /MCID 0 >> BDC 1 1 2 2 re f EMC",items,modern)


def cid_text(modern,leaf=b"",props=b"",uni=None,outside=False):
    items = {
        1:doc.catalog(b"/StructTreeRoot 9 0 R /MarkInfo << /Marked true >>"),
        3:doc.page(b"/Resources << /Font << /F 5 0 R >> >> /StructParents 0"),
        9:b"<< /Type /StructTreeRoot /K 10 0 R /ParentTree << /Nums [0 [11 0 R]] >> >>",
        10:b"<< /P 9 0 R /S /Document /K 11 0 R >>",
        11:b"<< /S /P /Pg 3 0 R /P 10 0 R /K 0 "+leaf+b" >>"}
    show=b"BT /F 10 Tf 5 40 Td <0001> Tj ET"
    body=b"/Span << /MCID 0 "+props+b" >> BDC "+(b"EMC "+show if outside else show+b" EMC")
    return cid.doc(enc=b"/Identity-H",order=b"Identity",program=fonts.truetype(False),gids=b"/Identity",
                   extra=items,modern=modern,data=body,uni=uni)


class TestTaggedReading(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    diagnostics=old.TestTagged.diagnostics
    validate=diag.TestValidation.validate
    tree=old.TestTagged.tree

    def test_namespace_dictionary_and_unused_mappings(self):
        for entry,code in [(b"/Type /List","namespace"),(b"/Schema 4","schema"),
                           (b"/RoleMapNS [1]","roleMap"),(b"/RoleMapNS << /xxx [/P << >>] >>","roleMap"),
                           (b"/RoleMapNS << /xxx [/P 9 0 R] >>","roleMap")]:
            data=simple(root=b"/Namespaces [8 0 R]",more={8:b"<< /NS (urn:test) "+entry+b" >>",
                                              9:b"<< /NS (http://iso.org/pdf2/ssn) >>"})
            self.assertIn("structure."+code,self.diagnostics(data))
        self.assertIn("structure.type",self.diagnostics(simple(role=b"NotMapped")))
        self.assertIn("structure.namespace",self.diagnostics(simple(root=b"/Namespaces 17")))
        self.assertIn("structure.lexicon",self.diagnostics(simple(root=b"/PronunciationLexicon []")))

    def test_legacy_and_domain_specific_namespaces(self):
        for role in (b"H7",b"Em",b"Title",b"Artifact",b"FENote"):
            self.assertIn("structure.type",self.diagnostics(simple(role=role,modern=False)))
        def math(role):
            return simple(role=role,root=b"/Namespaces [8 0 R]",leaf=b"/NS 8 0 R",
                     more={6:b"<< /S /Document /P 5 0 R /K 9 0 R >>",
                           7:b"<< /S /"+role+b" /NS 8 0 R /P 9 0 R /Pg 3 0 R /K 0 >>",
                           8:b"<< /Type /Namespace /NS (http://www.w3.org/1998/Math/MathML) >>",
                           9:b"<< /S /Formula /P 6 0 R /K 7 0 R >>"})
        self.assertEqual(self.diagnostics(math(b"math")),set())
        self.assertIn("structure.math",self.diagnostics(math(b"Math")))
        self.assertIn("structure.version",self.diagnostics(simple(leaf=b"/Phoneme (sound)",modern=False)))

    def test_role_cycles_that_reach_accepted_type(self):
        data=simple(role=b"Introduction",root=b"/RoleMap << /Introduction /P /P /Introduction >>")
        self.assertEqual(self.diagnostics(data),set())
        self.assertEqual(self.inspect(data)["Structure"][0]["Children"][0]["Role"],"P")
        fail=simple(role=b"Introduction",root=b"/RoleMap << /Introduction /Other /Other /Introduction >>")
        self.assertIn("structure.roleCycle",self.diagnostics(fail))

    def test_profile_only_when_claimed_and_not_all_legacy(self):
        claim=core.stream(DECLARATION,b"/Type /Metadata /Subtype /XML")
        def profile(declare,modern_role):
            ns=b" /NS 8 0 R" if modern_role else b""
            return simple(catalog=b"/Metadata 9 0 R" if declare else b"",root=b"/Namespaces [8 0 R]",
                    more={6:b"<< /S /Document /P 5 0 R /K 7 0 R"+ns+b" >>",
                          8:b"<< /NS (http://iso.org/pdf2/ssn) >>",9:claim})
        self.assertEqual(self.diagnostics(profile(False,True)),set())
        self.assertEqual(self.diagnostics(profile(True,False)),set())
        self.assertIn("structure.inclusionNamespace",self.diagnostics(profile(True,True)))
        data=simple(catalog=b"/Metadata 8 0 R",more={8:claim},modern=False)
        self.assertIn("structure.inclusionVersion",self.diagnostics(data))

    def test_wrappers_inherit_context_through_multiple_levels(self):
        self.assertEqual(self.tree(("Div",("NonStruct",("Part","P")))),set())
        self.assertIn("structure.relationship",self.tree(("Div",("NonStruct","Span"))))
        self.assertIn("structure.relationship",self.tree(("Table",("NonStruct","P"))))
        self.assertIn("structure.multiplicity",self.tree(("Div",("Part","H","H"))))
        self.assertIn("structure.groupContent",self.diagnostics(simple(role=b"Sect",modern=False)))
        self.assertIn("structure.warichuSequence",self.tree(("P","Warichu")))

    def test_heading_convention_scoped_to_logical_document(self):
        self.assertIn("structure.headings",self.tree(("Sect","H"),("Sect","H1")))
        self.assertEqual(self.tree(("Sect","H"),("DocumentFragment","H2")),set())
        self.assertIn("structure.type",self.tree("Hn"))
        self.assertIn("structure.type",self.tree("H01"))

    def test_parent_tree_reverse_coverage_and_no_duplicate_leaves(self):
        for new,code in [(b"/K [0 0]","duplicateItem"),(b"/K [0 [0]]","kid"),(b"/K 2","parentMismatch")]:
            data=simple(more={7:b"<< /S /P /Pg 3 0 R /P 6 0 R "+new+b" >>"})
            self.assertIn("structure."+code,self.diagnostics(data))
        orphan=simple(more={5:b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R 7 0 R]] >> >>"})
        self.assertIn("structure.parentOrphan",self.diagnostics(orphan))
        for leaf,code in [(b"/ID /A","id"),(b"/R 1.0","revision"),(b"/Ref 6 0 R","ref"),
                          (b"/Lang (zh_XX)","language"),(b"/PhoneticAlphabet (ipa)","alphabet")]:
            self.assertIn("structure."+code,self.diagnostics(simple(leaf=leaf)))

    def test_distinguish_assigned_key_and_real_invocation(self):
        self.assertEqual(self.diagnostics(simple()),set())
        self.assertIn("structure.itemMissing",self.diagnostics(simple(body=b"q Q")))
        self.assertIn("structure.unlinked",self.diagnostics(simple(body=b"/P << /MCID 2 >> BDC EMC")))
        self.assertEqual(self.diagnostics(simple(body=b"/P << /MCID 0 >> BDC /Span BMC EMC EMC")),set())
        nested=simple(body=b"/P << /MCID 0 >> BDC /P << /MCID 1 >> BDC EMC EMC",
                  more={5:b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R 7 0 R]] >> >>",
                        7:b"<< /S /P /Pg 3 0 R /P 6 0 R /K [0 1] >>"})
        self.assertIn("structure.itemNested",self.diagnostics(nested))

    def test_stream_owner_and_objr_target_types(self):
        for owner,ok in [(b"3 0 R",True),(b"6 0 R",False),(b"<<>>",False)]:
            data=old.tagged([(15,b"/Stm 16 0 R",b"/Stm 16 0 R /StmOwn "+owner)])
            self.assertEqual("structure.streamOwner" not in self.diagnostics(data),ok)
        for obj in [b"Widget",b"Link"]:
            self.assertIn("structure.annotationType",self.diagnostics(old.tagged([(13,b"/Subtype /Text",b"/Subtype /"+obj)])))
        self.assertIn("structure.itemMissing",self.diagnostics(old.tagged([(3,b"/Annots [13 0 R]",b"")])))

    def test_character_mapping_required_by_edition_and_scope(self):
        uni=b"1 begincodespacerange <0000> <ffff> endcodespacerange 1 beginbfchar <0001> <0041> endbfchar"
        for modern in False,True:
            self.assertEqual(self.diagnostics(cid_text(modern,uni=uni)),set())
            self.assertIn("structure.unicode",self.diagnostics(cid_text(modern)))
            self.assertEqual("structure.unicode" in self.diagnostics(cid_text(modern,outside=True)),not modern)
            for k in (b"/ActualText (X)",b"/Alt (X)"):
                self.assertEqual("structure.unicode" in self.diagnostics(cid_text(modern,leaf=k)),not modern)
                self.assertEqual("structure.unicode" in self.diagnostics(cid_text(modern,props=k)),not modern)
            self.assertIn("structure.unicode",self.diagnostics(cid_text(modern,leaf=b"/E (X)")))

    def test_artifact_properties_and_edition_exceptions(self):
        def data(props,modern=True):
            return diag.base(b"/Artifact << "+props+b" >> BDC EMC",v20=modern)
        self.validate(data(b"/Type /Background /Attached [/Top /Left]"))
        self.validate(data(b"/Type /Background /Attached [/Top /Left]",False),"content.artifact.bounds")
        self.validate(data(b"/Type /Background /BBox [10 10 20 20]",False))
        self.validate(data(b"/Type /Pagination /Subtype /Bates /ActualText (42) /Lang (de)"))
        self.validate(data(b"/Type /Pagination /Subtype /Header /ActualText (X)",False),"content.marked.span")
        for prop,code in [(b"/Type /Other","type"),(b"/Subtype 3","subtype"),(b"/BBox [1 2]","bounds"),
                          (b"/Type /Page /Attached [/Top]","edges"),(b"/Type /Pagination /Attached [/Left /Back]","edges")]:
            self.validate(data(prop),"content.artifact."+code)

    def test_assistive_language_hierarchy_and_pronunciation(self):
        body = (b"/Span << /Lang (fr) >> BDC /P << /MCID 0 >> BDC "
                b"/Span << /ActualText (A) >> BDC EMC "
                b"/Span << /Lang (es-MX) /ActualText (BC) >> BDC EMC "
                b"/Span << /ActualText <efbbbf441b6a611b45> >> BDC EMC EMC EMC")
        source=simple(body,leaf=b"/Phoneme (xyz) /Lang (en-GB) /PhoneticAlphabet /x-sampa")
        result=self.inspect(source,"--assistive")["AssistiveContent"]
        self.assertEqual(result["Text"],"ABCDE")
        self.assertEqual([(r["Start"],r["Length"],r["Language"]) for r in result["Languages"]],
                         [(0,1,"en-GB"),(1,2,"es-MX"),(3,1,"en-GB"),(4,1,"ja")])
        self.assertEqual(result["Pronunciations"],[dict(Start=0,Length=5,Alphabet="x-sampa",Phoneme="xyz")])
        self.validate(diag.base(b"/Span << /Lang (en_US) >> BDC EMC"),"content.marked.language")
        data=simple(body.replace(b"/MCID 0",b"/MCID 0 /Lang (it)"),leaf=b"/Lang (en-GB)")
        self.validate(data)
        self.assertEqual(self.inspect(data,"--assistive")["AssistiveContent"]["Languages"][0]["Language"],"en-GB")

    def test_assistive_alternate_and_expansion_text_strings(self):
        data=simple(b"/Span << /MCID 0 /ActualText (X) >> BDC EMC",leaf=b"/Alt (word) /E <efbbbf411b66721b42>")
        raw=self.inspect(data,"--assistive")
        self.assertEqual(raw["LogicalText"],"X")
        self.assertEqual(raw["AssistiveContent"]["Text"],"word")
        expanded=self.inspect(data,"--assistive","--expand")["AssistiveContent"]
        self.assertEqual(expanded["Text"],"AB")
        self.assertEqual([(i["Start"],i["Language"]) for i in expanded["Languages"]],[(0,"en"),(1,"fr")])
        data=diag.base(b"/Span << /Lang (de) /ActualText (H) >> BDC EMC /Span << /ActualText (i) >> BDC EMC",
                       {1:doc.catalog(b"/Lang (nl)")},True)
        a=self.inspect(data,"--assistive")["AssistiveContent"]
        self.assertEqual([x["Language"] for x in a["Languages"]],["de","nl"])

    def test_unreferenced_20_page_content_is_an_artifact(self):
        data=simple(body=b"/Span << /ActualText (head) >> BDC EMC")
        info=self.inspect(data,"--assistive")
        self.assertEqual((info["Text"],info["LogicalText"],info["AssistiveContent"]["Text"]),("head","",""))


if __name__=="__main__":
    unittest.main()
