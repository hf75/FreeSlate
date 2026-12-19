"""Original fixtures for ISO 32000-2, 14.7 to 14.9 and PDF Association errata."""
import json
import unittest
from itertools import count

import test_pdf as core
import test_document as doc


def tagged(changes=None):
    """Object numbers double as identifiers for the reverse-link checks."""
    items = {
        1: doc.catalog(b"/Lang (en) /MarkInfo << /Marked true /UserProperties true >> /StructTreeRoot 5 0 R"),
        3: doc.page(b"/StructParents 2 /Annots [13 0 R] /Resources << /XObject << /F 16 0 R >> >>"),
        5: b"""<< /Type /StructTreeRoot /K 6 0 R
                /RoleMap << /Intro /First /First /P >>
                /Namespaces [10 0 R 11 0 R] /ParentTree 12 0 R /ParentTreeNextKey 9
                /IDTree << /Names [<0041> 7 0 R <8041> 8 0 R] >>
                /ClassMap << /A << /O /Layout /SpaceBefore 4 /SpaceAfter 8 >>
                  /B [<< /O /Layout /SpaceAfter 12 /Color [1 0 0] >> << /O /Table /RowSpan 3 >>] >> >>""",
        6: b"<< /Type /StructElem /S /Document /P 5 0 R /K [7 0 R 8 0 R 9 0 R 15 0 R] >>",
        7: b"""<< /Type /StructElem /S /Intro /P 6 0 R /Pg 3 0 R /K 0 /ID <0041>
                /E (Full name) /Ref [8 0 R] /R 3 /C [/A 1 /Missing /B 2]
                /A [<< /O /Layout /SpaceBefore 1 >> 1 << /O /Layout /SpaceBefore 9 >> 3
                    << /O /NSO /NS 10 0 R /Color /Sepia >>
                    << /O /UserProperties /P [<< /N (Date) /V 42 /F (May) /H false >>] >>] >>""",
        8: b"""<< /Type /StructElem /S /chapter /NS 10 0 R /P 6 0 R /Lang (de)
                /Phoneme (test) /PhoneticAlphabet /ipa /ID <8041> /Ref [7 0 R]
                /K << /Type /MCR /MCID 2 /Pg 3 0 R >> >>""",
        9: b"<< /Type /StructElem /S /Annot /P 6 0 R /K << /Type /OBJR /Pg 3 0 R /Obj 13 0 R >> >>",
        10: b"""<< /Type /Namespace /NS (urn:test) /Schema (https://invalid.test/skip)
                 /RoleMapNS << /chapter [/H7 11 0 R] /custom /Intro >> >>""",
        11: b"<< /Type /Namespace /NS (http://iso.org/pdf2/ssn) >>",
        12: b"<< /Kids [14 0 R] >>",
        13: b"""<< /Type /Annot /Subtype /Text /Rect [0 0 10 10] /StructParent 6
                 /P 3 0 R /Contents (Comment) >>""",
        14: b"<< /Limits [2 8] /Nums [2 [7 0 R null 8 0 R] 6 9 0 R 8 [15 0 R]] >>",
        15: b"""<< /Type /StructElem /S /custom /NS 10 0 R /P 6 0 R /Pg 3 0 R
                 /K << /Type /MCR /Stm 16 0 R /MCID 0 >> >>""",
        16: core.stream(b"/Span << /ActualText (From form) /MCID 0 >> BDC EMC",
                        b"/Type /XObject /Subtype /Form /BBox [0 0 20 20] /StructParents 8")
    }
    for key, old, new in changes or []:
        assert old in items[key]
        items[key] = items[key].replace(old, new)
    content = b"""/Span << /MCID 2 /ActualText (Second) >> BDC EMC
                  /Span << /MCID 0 /ActualText (Abbr) >> BDC EMC /F Do"""
    return core.pdf(content, items).replace(b"%PDF-1.7", b"%PDF-2.0")


class TestTagged(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect

    def diagnostics(self, data):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertTrue(proc.stdout, proc.stderr)
        return {issue["Code"] for issue in json.loads(proc.stdout)["Issues"] if issue["Code"].startswith("structure.")}

    def tree(self, *children, root="Document", pdf2=True):
        """Validate a small hierarchy given as nested (role, *children) tuples."""
        items = {
            1: doc.catalog(b"/MarkInfo << /Marked true >> /StructTreeRoot 5 0 R"),
            5: b"<< /Type /StructTreeRoot /K 6 0 R " + (b"/Namespaces [7 0 R]" if pdf2 else b"") + b" >>"
        }
        if pdf2:
            items[7] = b"<< /Type /Namespace /NS (http://iso.org/pdf2/ssn) >>"
        numbers = count(8 if pdf2 else 7)

        def append(node, parent):
            number = 6 if parent == 5 else next(numbers)
            name, *descendants = (node,) if isinstance(node, str) else node
            refs = b" ".join(append(child, number) for child in descendants)
            items[number] = (b"<< /Type /StructElem /S /%s /P %d 0 R" % (name.encode(), parent)
                             + (b" /NS 7 0 R" if pdf2 else b"")
                             + (b" /K [" + refs + b"]" if refs else b"") + b" >>")
            return b"%d 0 R" % number

        append((root, *children), 5)
        data = core.pdf(b"", items)
        return self.diagnostics(data.replace(b"%PDF-1.7", b"%PDF-2.0") if pdf2 else data)

    def test_distinct_empty_k_arrays_are_not_cycles(self):
        issues = self.diagnostics(tagged([(7, b"/K 0", b"/K []"),
                                          (8, b"/K << /Type /MCR /MCID 2 /Pg 3 0 R >>", b"/K []")]))
        self.assertIn("structure.empty", issues)
        self.assertNotIn("structure.cycle", issues)

    def test_namespace_and_cross_reference_order(self):
        info = self.inspect(tagged(), "--expand")
        first, second, obj, form = info["Structure"][0]["Children"]
        self.assertEqual((first["SourceRole"], first["Role"]), ("Intro", "P"))
        self.assertEqual(first["Namespace"], "http://iso.org/pdf/ssn")
        self.assertEqual((second["SourceNamespace"], second["Namespace"], second["Role"]),
                         ("urn:test", "http://iso.org/pdf2/ssn", "H7"))
        self.assertEqual(form["Role"], "P")
        self.assertEqual([ns["ObjectNumber"] for ns in info["StructureNamespaces"]], [10, 11])
        self.assertEqual((first["IdHex"], first["References"]), ("0041", [8]))
        self.assertEqual((second["IdHex"], second["References"]), ("8041", [7]))
        self.assertEqual((second["Language"], second["Phoneme"], second["PhoneticAlphabet"]), ("de", "test", "ipa"))
        self.assertEqual(first["Expansion"], "Full name")
        self.assertEqual(obj["Children"][0]["ObjectReference"]["ObjectNumber"], 13)
        self.assertEqual(form["Children"][0]["StreamObjectNumber"], 16)
        self.assertEqual(info["LogicalText"].splitlines(), ["Abbr", "Second", "CommentFrom form"])
        self.assertEqual(info["ExpandedLogicalText"].splitlines(), ["Full name", "Second", "CommentFrom form"])

    def test_parent_tree_sparse_mcid_form_and_object(self):
        info = self.inspect(tagged())
        parents = {(e["Key"], e["MarkedContentId"]): e["ParentObjectNumber"] for e in info["StructureParents"]}
        self.assertEqual(parents, {(2, 0): 7, (2, 2): 8, (6, None): 9, (8, 0): 15})
        self.assertEqual(self.diagnostics(tagged()), set())

    def test_attribute_class_order_owner_namespace_and_revision(self):
        element = self.inspect(tagged())["Structure"][0]["Children"][0]
        self.assertEqual(element["Classes"], ["A", "Missing", "B"])
        attrs = {(a["Owner"], a["Name"]): a for a in element["Attributes"]}
        self.assertEqual(attrs["Layout", "SpaceBefore"]["Value"], 9)
        self.assertEqual(attrs["Layout", "SpaceBefore"]["Revision"], 3)
        self.assertEqual(attrs["Layout", "SpaceAfter"]["ClassName"], "B")
        self.assertEqual(attrs["Layout", "SpaceAfter"]["Value"], 12)
        self.assertEqual(attrs["Layout", "Color"]["Value"], [1, 0, 0])
        self.assertEqual(attrs["NSO", "Color"]["Namespace"], "urn:test")
        self.assertEqual(attrs["UserProperties", "P"]["Value"][0], {"N": "Date", "V": 42, "F": "May", "H": False})

    def test_replacement_at_ancestor_without_page(self):
        changed = tagged([(8, b"/Lang (de)", b"/ActualText (Ancestor)")])
        self.assertEqual(self.inspect(changed)["LogicalText"].splitlines()[1], "Ancestor")
        empty = tagged([(6, b"/S /Document", b"/S /Document /ActualText () /Alt (not a fallback)")])
        self.assertEqual(self.inspect(empty)["LogicalText"], "")
        artifact = tagged([(6, b"/S /Document", b"/S /Artifact")])
        self.assertEqual(self.inspect(artifact)["LogicalText"], "")

    def test_object_reference_is_only_a_fallback_label(self):
        merged = tagged([(7, b"/K 0", b"/K [0 << /Type /OBJR /Obj 13 0 R >>]"),
                         (6, b"8 0 R 9 0 R 15", b"8 0 R 15"),
                         (14, b"6 9 0 R", b"6 7 0 R"), (8, b"/PhoneticAlphabet /ipa", b"")])
        info = self.inspect(merged)
        self.assertNotIn("Comment", info["LogicalText"])
        self.assertEqual(info["Structure"][0]["Children"][1]["PhoneticAlphabet"], "ipa")
        alternate = tagged([(9, b"/S /Annot", b"/S /Annot /Alt (Alternative)")])
        self.assertIn("Alternative", self.inspect(alternate)["LogicalText"])
        self.assertNotIn("Comment", self.inspect(alternate)["LogicalText"])

    def test_empty_marked_span_does_not_restore_artifacts(self):
        data = core.pdf(b"/Artifact << /ActualText (ignored) >> BDC EMC /Span << /MCID 0 >> BDC EMC", {
            1: doc.catalog(b"/StructTreeRoot 5 0 R"),
            3: doc.page(b"/StructParents 0"),
            5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [6 0 R]] >> >>",
            6: b"<< /Type /StructElem /P 5 0 R /Pg 3 0 R /S /P /K 0 >>"})
        info = self.inspect(data)
        self.assertEqual(info["Text"], "ignored")
        self.assertEqual(info["LogicalText"], "")

    def test_structure_diagnostics_and_bounded_cycles(self):
        cases = [
            (5, b"/First /P", b"/First /Intro", "structure.roleCycle"),
            (5, b"[10 0 R 11 0 R]", b"[11 0 R]", "structure.namespace"),
            (5, b"NextKey 9", b"NextKey 8", "structure.parentNext"),
            (6, b"/K [7", b"/K [6 0 R 7", "structure.cycle"),
            (7, b"/P 6 0 R", b"/P 8 0 R", "structure.parent"),
            (7, b"/Ref [8 0 R]", b"/Ref [null]", "structure.ref"),
            (7, b"/O /NSO /NS 10 0 R", b"/O /NSO", "structure.ownerNamespace"),
            (8, b"/ID <8041>", b"/ID <0041>", "structure.duplicateId"),
            (8, b"/MCID 2", b"/MCID -1", "structure.mcid"),
            (9, b"/Obj 13 0 R", b"/Obj null", "structure.objr"),
            (13, b"/StructParent 6", b"/StructParent 6 /StructParents 3", "structure.parentConflict"),
            (14, b"/Nums [2 [7", b"/Nums [2 [8", "structure.parentMismatch")
        ]
        for number, old, new, code in cases:
            with self.subTest(case=code):
                data = tagged([(number, old, new)])
                self.assertIn(code, self.diagnostics(data))
        cycle = tagged([(5, b"/First /P", b"/First /Intro"), (6, b"/K [7", b"/K [6 0 R 7")])
        self.assertEqual(self.inspect(cycle)["PageCount"], 1)

    def test_annex_l_parent_child_constraints(self):
        self.assertEqual(self.tree(("P", "Table", "Span", "Strong")), set())
        self.assertEqual(self.tree(("Table", "THead", "TBody", "TFoot")), set())
        self.assertEqual(self.tree(("H22", "Span")), set())
        self.assertIn("structure.relationship", self.tree(("Table", "TD")))
        self.assertIn("structure.relationship", self.tree(("Link", "Link")))
        self.assertIn("structure.multiplicity", self.tree(("Table", "THead", "THead")))
        self.assertIn("structure.documentRoot", self.tree(("P", "Span"), root="Sect"))

    def test_interlinear_sequences(self):
        for pdf2 in (False, True):
            with self.subTest(pdf2=pdf2):
                self.assertEqual(self.tree(("P", ("Ruby", "RB", "RT"), ("Ruby", "RB", "RP", "RT", "RP"),
                                            ("Warichu", "WP", "WT", "WP")), pdf2=pdf2), set())
                for bad in [("RT", "RB"), ("RB",), ("RB", "RP", "RT"), ("RB", "RT", "RT")]:
                    self.assertIn("structure.rubySequence", self.tree(("P", ("Ruby", *bad)), pdf2=pdf2))
                for bad in [("WT", "WP", "WP"), ("WP", "WT")]:
                    self.assertIn("structure.warichuSequence", self.tree(("P", ("Warichu", *bad)), pdf2=pdf2))

    def test_grouping_and_nested_part(self):
        self.assertEqual(self.tree(("Link", "P"), ("Annot", "Table"), ("Form", "Figure"),
                                   ("P", ("Link", "Span")), ("Part", ("Part", "P"))), set())
        for invalid in [("P", ("Link", "P")), ("P", ("Span", ("Annot", "Table"))),
                        ("H12", ("Form", "Figure")), ("Part", ("Part", "Lbl"))]:
            with self.subTest(invalid=invalid):
                self.assertIn("structure.relationship", self.tree(invalid))
        self.assertIn("structure.multiplicity", self.tree(("Part", ("Part", "H", "H"))))

    def test_caption_position_and_count(self):
        self.assertEqual(self.tree(("Sect", "Caption", "P"), ("Figure", "P", "Caption")), set())
        self.assertIn("structure.captionPosition", self.tree(("Sect", "P", "Caption", "P")))
        self.assertIn("structure.multiplicity", self.tree(("Sect", "Caption", "P", "Caption")))
