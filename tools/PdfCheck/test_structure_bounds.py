"""Isolated geometric proposals and explicit layout BBox updates in 14.8.5.4.3."""
import unittest
import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_incremental_copy as incremental
import test_validation as diag
from test_access_rights import encrypted
from test_structure_layout import layout
from test_structure_layout_scope import marked_table
from test_tagged_reading import simple


def marked(index, content):
    return b"/Figure << /MCID %d >> BDC " % index + content + b" EMC\n"


def illustration(modern=False, angle=0, attrs=b"", root_extra=b"", changes=None, program=None):
    nodes = {
        1: doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >>"),
        3: doc.page(b"/Resources << >> /StructParents 0 /CropBox [10 20 110 80] /Rotate %d /UserUnit 2" % angle),
        5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R 8 0 R 7 0 R]] >> " + root_extra + b" >>",
        6: b"<< /S /Document /P 5 0 R /K [7 0 R 8 0 R] >>",
        7: b"<< /S /Figure /P 6 0 R /Pg 3 0 R /K [2 0] " + attrs + b" >>",
        8: b"<< /S /P /P 6 0 R /Pg 3 0 R /K 1 >>",
    }
    nodes.update(changes or {})
    body = (marked(0, b"q 15 25 25 14 re W n 0 0 120 90 re f Q") +
            marked(1, b"1 0 0 rg 10 20 100 60 re f") +
            marked(2, b"0 1 0 rg 90 60 40 40 re f"))
    return diag.base(body if program is None else program, nodes, modern)


def bounds(box, element=7, **kw):
    return dict(Structure=[dict(Element=element, LayoutBounds=box, **kw)])


class TestStructureBounds(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend
    read = incremental.TestIncrementalCopy.read
    validate = diag.TestValidation.validate

    def measure(self, source, dpi=144):
        result = layout(self, source, Objects=[7], MeasureBoundsDpi=dpi)
        self.assertEqual(self.source.read_bytes(), source)
        return result["Elements"][0]["MeasuredBounds"]

    def test_isolated_bounds_use_page_transform_and_operator_order(self):
        for angle in (0, 90, 180, 270):
            proof = self.measure(illustration(angle=angle))
            self.assertEqual(proof, dict(Element=7, Page=1, MarkedSequences=2, Dpi=144,
                                         Bounds=incremental.rect(15, 25, 110, 80)))

    def test_proposal_and_explicit_repair_are_separate(self):
        for modern in (False, True):
            source = illustration(modern)
            proposal = self.measure(source, 72)
            self.validate(source, *([] if modern else ["structure.singlePageBounds"]))
            saved = self.amend(source, bounds(proposal["Bounds"]))
            self.validate(saved)
            with mu.open(stream=source, filetype="pdf") as before, mu.open(stream=saved, filetype="pdf") as after:
                self.assertEqual(before[0].get_contents(), after[0].get_contents())
                self.assertEqual(before[0].get_pixmap().samples, after[0].get_pixmap().samples)
                self.assertEqual(before.xref_get_key(7, "A")[0], "null")
                self.assertEqual(after.xref_get_key(7, "A/BBox"), ("array", "[15 25 110 80]"))
            row, = layout(self, saved, Objects=[7])["Elements"]
            self.assertEqual(row["Values"]["BBox"], [15, 25, 110, 80])
            self.assertEqual(row["Sources"]["BBox"]["Owner"], "Layout")

    def test_nested_table_requires_complete_single_page_paint(self):
        for modern in (False, True):
            data = marked_table(modern)
            proposal = self.measure(data)
            self.assertEqual(proposal["Bounds"], incremental.rect(1, 1, 5, 5))
            self.validate(self.amend(data, bounds(proposal["Bounds"])))
            split = marked_table(modern, second=True)
            self.assertIsNone(self.measure(split))
            self.amend(split, bounds(proposal["Bounds"]), fail=True)
            self.assertIsNone(self.measure(marked_table(modern, paint=False)))

    def test_class_defaults_shared_attributes_and_revisions(self):
        data = illustration(attrs=b"/C /Old /R 3 /A [9 0 R 1]",
                            root_extra=b"/ClassMap << /Old << /O /Layout /BBox [2 2 4 4] >> >>",
                            changes={9: b"<< /O /Layout /Color [1 0 0] /BBox [3 3 4 4] /Private /Keep >>"})
        saved = self.amend(data, bounds(incremental.rect(15, 25, 110, 80),
                                        UserProperties=[dict(Name="Review", Flag=True)]))
        self.validate(saved)
        tree = self.read(saved).root_object["/StructTreeRoot"]
        target = tree["/K"]["/K"][0].get_object()
        self.assertEqual(target["/R"], 3)
        self.assertEqual(tree["/ClassMap"]["/Old"]["/BBox"], [2, 2, 4, 4])
        attrs = target["/A"]
        self.assertEqual(attrs[0]["/Private"], "/Keep")
        self.assertNotIn("/BBox", attrs[0])
        self.assertEqual(attrs[1::2], [1, 3, 3])
        self.assertEqual(attrs[-2]["/BBox"], [15, 25, 110, 80])
        row, = layout(self, saved, Objects=[7])["Elements"]
        self.assertEqual(row["Sources"]["Color"]["Revision"], 1)
        self.assertEqual(row["Sources"]["BBox"]["Revision"], 3)
        self.assertIsNone(row["Sources"]["BBox"]["ClassName"])
        with mu.open(stream=saved, filetype="pdf") as parsed:
            self.assertEqual(parsed.xref_get_key(9, "BBox"), ("array", "[3 3 4 4]"))

    def test_unresolved_duplicated_and_foreign_marks_have_no_proposal(self):
        wrong = illustration(changes={5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R 8 0 R 8 0 R]] >> >>"})
        self.assertIsNone(self.measure(wrong))
        self.amend(wrong, bounds(incremental.rect()), fail=True)
        for data in (illustration(program=marked(0, b"15 25 10 10 re f")),
                     illustration(program=marked(0, b"10 20 10 10 re f") * 2 + marked(2, b"40 50 20 10 re f")),
                     illustration(changes={7: b"<< /S /Figure /P 6 0 R /Pg 3 0 R >>"}),
                     illustration(changes={8: b"<< /S /P /P 6 0 R /Pg 3 0 R /K [1 2] >>"}),
                     simple(role=b"Figure", modern=False, catalog=b"/OCProperties << >>"),
                     simple(role=b"Figure", modern=False, body=marked(0, b"150 130 10 20 re f"))):
            self.assertIsNone(self.measure(data))

    def test_bad_rectangles_competing_edits_and_protection(self):
        source = illustration()
        for rect in (incremental.rect(0, 0, 0, 10), incremental.rect(20, 10, 15, 12)):
            self.amend(source, bounds(rect), fail=True)
        self.amend(source, bounds(incremental.rect(), PageMarks=[dict(Page=1, MarkedContentId=3)]), fail=True)
        protected = encrypted(mu.PDF_ENCRYPT_AES_128, 0, source)
        request = bounds(incremental.rect(15, 25, 110, 80))
        self.amend(protected, request, password="reader", fail=True)
        saved = self.amend(protected, request, password="owner")
        root = self.read(saved, "owner").root_object["/StructTreeRoot"]
        self.assertEqual(root["/K"]["/K"][0].get_object()["/A"]["/BBox"], [15, 25, 110, 80])


    def test_only_visible_normal_link_appearance_contributes_bounds(self):
        from test_appearance_iso import paint
        for normal, flags in ((False, 4), (True, 2), (True, 4)):
            ap = b"/AP << /N 10 0 R >> " if normal else b""
            source = diag.base(b"", {
                1: doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >>"),
                3: doc.page(b"/Resources << >> /Annots [9 0 R]"),
                5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [1 8 0 R] >> >>",
                6: b"<< /S /Document /P 5 0 R /K 7 0 R >>",
                7: b"<< /S /Figure /P 6 0 R /K 8 0 R >>",
                8: b"<< /S /Link /P 7 0 R /Pg 3 0 R /K << /Type /OBJR /Obj 9 0 R >> >>",
                9: b"<< /Type /Annot /Subtype /Link /P 3 0 R /StructParent 1 /Rect [10 10 35 40] "
                   b"/Border [0 0 0] /Dest [3 0 R /Fit] /F %d " % flags + ap + b" >>",
                10: paint(b"0 1 0"),
            })
            self.validate(source, *(["structure.singlePageBounds"] if normal and flags == 4 else []))
            self.assertIsNone(self.measure(source))

    def test_fractional_extents_round_out_and_duplicate_parents_decline(self):
        source = simple(role=b"Figure", modern=False, body=marked(0, b"1.15 2.26 6.7 5.2 re f"))
        self.assertEqual(self.measure(source)["Bounds"], incremental.rect(1, 2, 8, 7.5))
        bad_tree = (b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums "
                    b"[0 [7 0 R 8 0 R 7 0 R] 0 [7 0 R 8 0 R 7 0 R]] >> >>")
        self.assertIsNone(self.measure(illustration(changes={5: bad_tree})))
