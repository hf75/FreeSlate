"""Combined controls for the chapter 14.6–14.7 operator and dictionary tables."""
import io
import unittest

import pypdf

import test_pdf as core
import test_document as doc
import test_validation as diag
import test_program_marks as marks
from test_structure_lexicons import lexicon


def collection(modern, *changes, body=b"1 1 1 1 re f EMC /F Do"):
    extension = (b"/Namespaces [10 0 R] /PronunciationLexicon [11 0 R] /AF [13 0 R]" if modern else b"")
    details = (b"/NS 10 0 R /Ref [8 0 R] /Phoneme (reed) /PhoneticAlphabet /ipa /AF [13 0 R]"
               if modern else b"")
    private = (b"<< /O /NSO /NS 10 0 R /Category /Independent >> 2" if modern else b"")
    nodes = {
        1: doc.catalog(b"/StructTreeRoot 5 0 R /Lang (en) "
                       b"/MarkInfo << /Marked true /Suspects false /UserProperties true >>"),
        3: doc.page(b"/Resources << /XObject << /F 9 0 R >> >> /StructParents 4"),
        5: b"<< /Type /StructTreeRoot /K 6 0 R /IDTree << /Names [<6100> 7 0 R] >> "
           b"/ParentTree << /Nums [4 [7 0 R] 6 8 0 R] >> /ParentTreeNextKey 7 "
           b"/RoleMap << /Intro /P >> /ClassMap << /IntroStyle << /O /Layout /SpaceBefore 4 >> >> "
           + extension + b" >>",
        6: b"<< /Type /StructElem /S /Document /P 5 0 R /K [7 0 R 8 0 R] >>",
        7: b"<< /Type /StructElem /S /Intro /P 6 0 R /ID <6100> /Pg 3 0 R "
           b"/K << /Type /MCR /Pg 3 0 R /Stm 4 0 R /StmOwn 3 0 R /MCID 0 >> "
           b"/C [/IntroStyle 2] /R 2 /A [<< /O /UserProperties /P [<< /N (Count) /V 3 /F (Three) /H true >> "
           b"<< /N (Visible) /V true >>] >> 2 " + private + b"] /T (Title) /Alt (Description) /ActualText (Word) "
           b"/Lang (en-US) /E (Expanded) " + details + b" >>",
        8: b"<< /Type /StructElem /S /Figure /P 6 0 R /Alt (Square) /A << /O /Layout /BBox [1 1 11 11] >> "
           b"/K << /Type /OBJR /Pg 3 0 R /Obj 9 0 R >> >>",
        9: core.stream(b"1 1 10 10 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 12 12] "
                       b"/StructParent 6 /Resources << >>"),
    }
    if modern:
        nodes.update({
            10: b"<< /Type /Namespace /NS (urn:test) /Schema (schema.xml) /RoleMapNS << /Intro /P >> >>",
            11: b"<< /Type /Filespec /F (word.pls) /EF << /F 12 0 R >> >>",
            12: core.stream(lexicon("<lexeme><grapheme>Word</grapheme><phoneme>w</phoneme></lexeme>"),
                            b"/Type /EmbeddedFile /Subtype /application#2Fpls+xml"),
            13: b"<< /Type /Filespec /F (data.xml) /UF (data.xml) /AFRelationship /Supplement >>",
        })
    for obj, old, new in changes:
        assert old in nodes[obj], old
        nodes[obj] = nodes[obj].replace(old, new, 1)
    return diag.base(b"/Intro << /MCID 0 >> BDC " + body, nodes, modern)


class TestStructureKeySets(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate
    trace = marks.TestProgramMarks.trace

    def test_operator_table_points_sequences_and_property_sources(self):
        for modern in (False, True):
            program = (b"/Div BMC /Span MP /P /Resource DP /Span << /Name (inline) >> BDC "
                       b"/P /Resource BDC 1 1 4 4 re f EMC /Span << /Name (inline) >> DP EMC EMC")
            pdf = marks.sample(program, b"/Properties << /Resource 5 0 R >>", {5: b"<< /Name (resource) >>"}, modern)
            self.validate(pdf)
            rows = self.trace(pdf)
            self.assertEqual([r["Tag"] for r in rows], ["Div", "Span", "P", "Span", "P", "Span"])
            self.assertEqual([r["Point"] for r in rows], [False, True, True, False, False, True])
            self.assertTrue(all((r["End"] is None) == r["Point"] for r in rows))
            root, _, _, local, child, _ = rows
            self.assertEqual((root["Visible"], local["Visible"], child["Visible"]), (1, 1, 1))
            self.assertLess(child["End"]["OperatorIndex"], local["End"]["OperatorIndex"])
            self.assertLess(local["End"]["OperatorIndex"], root["End"]["OperatorIndex"])
            self.assertEqual([r["ParentIndex"] for r in rows[1:]], [root["Start"]["OperatorIndex"]] * 3 +
                             [local["Start"]["OperatorIndex"]] * 2)

    def test_combined_structure_tree_and_element_entries(self):
        for modern in (False, True):
            raw = collection(modern)
            self.validate(raw)
            original = pypdf.PdfReader(io.BytesIO(raw), strict=True).root_object
            self.assertEqual({name: flag.value for name, flag in original["/MarkInfo"].items()},
                             {"/Marked": True, "/Suspects": False, "/UserProperties": True})
            tree = original["/StructTreeRoot"]
            self.assertEqual(tree["/IDTree"]["/Names"][1].idnum, 7)
            self.assertEqual(tree["/ParentTreeNextKey"], 7)
            info = self.inspect(raw)
            self.assertTrue(info["IsTagged"])
            first, second = info["Structure"][0]["Children"]
            self.assertEqual((first["ObjectNumber"], second["ObjectNumber"]), (7, 8))
            self.assertEqual((first["Role"], first["SourceRole"], first["IdHex"]), ("P", "Intro", "6100"))
            self.assertEqual((first["Title"], first["Language"], first["Expansion"]), ("Title", "en-US", "Expanded"))
            self.assertEqual((first["ActualText"], first["AlternateText"]), ("Word", "Description"))
            self.assertEqual(first["Classes"], ["IntroStyle"])
            if modern:
                self.assertEqual((first["Phoneme"], first["PhoneticAlphabet"], first["References"]), ("reed", "ipa", [8]))
                self.assertEqual(info["StructureNamespaces"], [dict(ObjectNumber=10, Name="urn:test", Schema="schema.xml")])
                self.assertEqual((first["SourceNamespace"], first["Namespace"]), ("urn:test", "http://iso.org/pdf/ssn"))
                self.assertEqual(tree["/PronunciationLexicon"][0].idnum, 11)
                linked, = info["AssociatedFiles"]
                self.assertEqual({r["Scope"] for r in linked["Sources"]}, {"StructureTree", "StructureElement"})
            else:
                self.assertEqual((first["References"], info["StructureNamespaces"], info["AssociatedFiles"]), ([], [], []))

    def test_parent_tree_distinguishes_object_and_marked_owners(self):
        for modern in (False, True):
            data = collection(modern)
            result = self.inspect(data)
            first, second = result["Structure"][0]["Children"]
            mark, = first["Children"]
            obj, = second["Children"]
            self.assertEqual((mark["Page"], mark["MarkedContentId"], mark["ParentTreeKey"]), (1, 0, 4))
            self.assertEqual((mark["StreamObjectNumber"], mark["StreamOwnerNumber"]), (4, 3))
            self.assertEqual((obj["Page"], obj["ObjectReference"]["ObjectNumber"], obj["ParentTreeKey"]), (1, 9, 6))
            self.assertEqual({(p["Key"], p["MarkedContentId"]): p["ParentObjectNumber"]
                              for p in result["StructureParents"]}, {(4, 0): 7, (6, None): 8})
            self.validate(collection(modern, (5, b"/ParentTreeNextKey 7", b"/ParentTreeNextKey 6")),
                          "structure.parentNext")

    def test_owner_identity_and_ordered_user_properties(self):
        for modern in (False, True):
            item = self.inspect(collection(modern))["Structure"][0]["Children"][0]
            attrs = {(a["Owner"], a["Name"]): a for a in item["Attributes"]}
            space = attrs["Layout", "SpaceBefore"]
            self.assertEqual((space["Value"], space["ClassName"], space["Revision"]), (4, "IntroStyle", 2))
            properties = attrs["UserProperties", "P"]
            self.assertEqual(properties["Value"], [{"N": "Count", "V": 3, "F": "Three", "H": True},
                                                   {"N": "Visible", "V": True}])
            self.assertTrue(properties["Current"])
            if modern:
                self.assertEqual(attrs["NSO", "Category"]["Namespace"], "urn:test")

    def test_nested_logical_sequences_and_independent_object_invocation(self):
        for modern in (False, True):
            self.validate(collection(modern, body=b"/Span BMC 1 1 1 1 re f EMC EMC /F Do"))
            self.validate(collection(modern, body=b"/F Do EMC"), "structure.itemNested")
            nested = collection(modern, (5, b"[7 0 R]", b"[7 0 R 7 0 R]"),
                                (7, b"/K <<", b"/K [<<"), (7, b"/MCID 0 >>", b"/MCID 0 >> 1]"),
                                body=b"/Intro << /MCID 1 >> BDC 1 1 1 1 re f EMC EMC /F Do")
            self.validate(nested, "structure.itemNested")

    def test_authored_mark_information_defaults_and_versioned_flags(self):
        for modern in (False, True):
            for value, present, explicit in [
                (b"", False, (None, None, None)),
                (b"/MarkInfo null", False, (None, None, None)),
                (b"/MarkInfo << >>", True, (None, None, None)),
                (b"/MarkInfo << /Marked false /UserProperties false /Suspects false >>", True, (False, False, False)),
                (b"/MarkInfo 5 0 R", True, (False, None, True)),
            ]:
                raw = diag.base(b"", {1: doc.catalog(value), 5: b"<< /Marked 6 0 R /Suspects true >>", 6: b"false"}, modern)
                self.validate(raw)
                info = self.inspect(raw)
                fields = info["MarkInformation"]
                self.assertEqual(fields["Present"], present)
                flags = ["Marked", "UserProperties", "Suspects"]
                self.assertEqual(tuple(fields["Declared" + name] for name in flags), explicit)
                self.assertEqual(tuple(fields[name] for name in flags), tuple(bool(item) for item in explicit))
                self.assertEqual(fields["Marked"], info["IsTagged"])
                deprecated = {item["Key"] for item in self.report["DeprecatedFeatures"]}
                self.assertEqual("Suspects" in deprecated, modern and explicit[2] is not None)
            raw = collection(modern)
            fields = self.inspect(raw)["MarkInformation"]
            self.assertTrue(fields["Marked"] and fields["UserProperties"])
            self.assertIs(fields["DeclaredSuspects"], False)
            invalid = collection(modern, (1, b"/Marked true", b"/Marked 1"))
            self.validate(invalid, "structure.markInfo")
            self.assertIsNone(self.inspect(invalid)["MarkInformation"]["DeclaredMarked"])
        for flag in (b"UserProperties", b"Suspects"):
            raw = diag.base(b"", {1: doc.catalog(b"/MarkInfo << /" + flag + b" false >>")})
            self.validate(raw.replace(b"PDF-1.7", b"PDF-1.5"), "FeatureVersion")
            self.validate(raw.replace(b"PDF-1.7", b"PDF-1.6"))
