"""Legacy NonStruct mark repair, ISO 32000-1 14.7.4 and 14.8.4.2."""
import unittest
import pymupdf as mu

import test_pdf as core
import test_fonts as fonts
from test_text_dictionaries import details
import test_document as doc
import test_signature_changes as signatures
import test_validation as diag
import test_incremental_copy as incremental
from test_access_rights import encrypted
from test_tagged_reading import simple


def text(mark, value):
    return b"/NonStruct << /MCID %d >> BDC BT /F 10 Tf %d 30 Td (%s) Tj ET EMC" % (mark, mark * 38 + 2, value)


def group(*, overrides=None, extra=b"", role=b"NonStruct", version=b"1.7", body=None):
    nodes = {
        1: doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >> /Lang (en) " + extra),
        3: doc.page(b"/StructParents 3 /Resources << /Font << /F 12 0 R >> >>"),
        5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree 8 0 R /ParentTreeNextKey 4 >>",
        6: b"<< /S /Document /P 5 0 R /K 7 0 R >>",
        7: b"<< /S /" + role + b" /P 6 0 R /K 9 0 R /Pg 3 0 R /R 2 /T (Source) >>",
        8: b"<< /Nums [3 13 0 R] /Custom /Keep >>",
        9: b"[0 10 0 R 11 0 R]",
        10: b"<< /S /Span /P 7 0 R /Pg 3 0 R /K 1 >>",
        11: b"<< /Type /MCR /Pg 3 0 R /MCID 2 /Private /Unchanged >>",
        12: b"<< /Type /Font /Subtype /Type1 /BaseFont /Shapes /FirstChar 65 /LastChar 66 "
            b"/Widths [800 800] /FontDescriptor 14 0 R >>",
        13: b"[7 0 R 10 0 R 7 0 R null]",
        14: details(b"Shapes")[:-2] + b"/FontFile3 15 0 R >>",
        15: core.stream(fonts.cff(), b"/Subtype /Type1C"),
    }
    nodes.update(overrides or {})
    if body is None:
        body = b" ".join((text(0, b"A"), text(2, b"B"), text(1, b"AB")))
    data = diag.base(body, nodes, version == b"2.0")
    return data.replace(b"%PDF-1.7", b"%PDF-" + version, 1)


def wrapper(mcid, role="Span", page=1, **kw):
    return dict(Page=page, MarkedContentId=mcid, Role=role, **kw)


def edit(*marks, element=7, **kw):
    return dict(Structure=[dict(Element=element, WrapMarks=list(marks), **kw)])


class TestStructureWrappers(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend
    read = incremental.TestIncrementalCopy.read
    validate = diag.TestValidation.validate

    def test_repair_uses_k_order_with_indirect_array_and_mcr(self):
        for version in (b"1.4", b"1.7"):
            source = group(version=version)
            self.validate(source, "structure.groupContent")
            saved = self.amend(source, edit(wrapper(2), wrapper(0)))
            self.validate(saved)
            with mu.open(stream=source, filetype="pdf") as before, mu.open(stream=saved, filetype="pdf") as after:
                self.assertEqual(before[0].read_contents(), after[0].read_contents())
                self.assertEqual(before[0].get_pixmap().samples, after[0].get_pixmap().samples)
                self.assertEqual(before[0].get_text(), after[0].get_text())
            root = self.read(saved).root_object["/StructTreeRoot"]
            parent = root["/K"]["/K"]
            self.assertEqual((parent["/S"], parent["/R"], parent["/T"]), ("/NonStruct", 3, "Source"))
            children = parent["/K"]
            slots = root["/ParentTree"]["/Nums"][1].get_object()
            self.assertEqual(root["/ParentTree"]["/Custom"], "/Keep")
            self.assertEqual(root["/ParentTreeNextKey"], 4)
            self.assertEqual(len(slots), 4)
            self.assertEqual([link.idnum for link in children], [ref.idnum for ref in slots[:3]])
            self.assertEqual(children[1].idnum, 10)
            self.assertEqual(children[2].get_object().raw_get("/K").idnum, 11)
            self.assertEqual(children[2].get_object()["/K"]["/Private"], "/Unchanged")
            order = []
            for ref in children:
                child = ref.get_object()
                self.assertEqual(child["/S"], "/Span")
                self.assertEqual((child.raw_get("/P").idnum, child.raw_get("/Pg").idnum), (7, 3))
                mark = child["/K"]
                order.append(mark if isinstance(mark, int) else mark["/MCID"])
            self.assertEqual(order, [0, 1, 2])

    def test_figure_has_supplied_bounds_and_unchanged_program(self):
        source = simple(role=b"NonStruct", modern=False,
                        body=b"/NonStruct << /MCID 0 >> BDC 1 1 2 2 re f EMC")
        bounds = incremental.rect(1, 1, 3, 3)
        mark = wrapper(0, "Figure", Bounds=bounds, AlternateText="Square")
        saved = self.amend(source, dict(**edit(mark), CompressObjects=True))
        self.validate(saved)
        root = self.read(saved).root_object["/StructTreeRoot"]
        child = root["/K"]["/K"]["/K"]
        self.assertEqual((child["/S"], child["/K"], child["/Alt"]), ("/Figure", 0, "Square"))
        self.assertEqual((child["/A"]["/O"], child["/A"]["/BBox"]), ("/Layout", [1, 1, 3, 3]))
        self.assertEqual(root["/ParentTree"]["/Nums"][1].get_object()[0].idnum, child.indirect_reference.idnum)
        self.amend(saved, edit(mark), fail=True)

    def test_conflicting_parents_and_ambiguous_children_are_rejected(self):
        mark = edit(wrapper(0))
        for override in ({13: b"[10 0 R 10 0 R 7 0 R]"}, {13: b"[null 10 0 R 7 0 R]"},
                         {6: b"<< /S /Document /P 5 0 R /K [7 0 R 7 0 R] >>"},
                         {7: b"<< /S /NonStruct /P 5 0 R /Pg 3 0 R /K 0 >>"},
                         {9: b"[0 10 0 R 11 0 R 0]"},
                         {9: b"[[0] 10 0 R 11 0 R]"},
                         {9: b"[<< /Type /MCR /MCID 0 /Stm 4 0 R >> 10 0 R 11 0 R]"},
                         {2: b"<< /Type /Pages /Count 2 /MediaBox [0 0 120 90] /Kids [3 0 R 16 0 R] >>",
                          16: b"<< /Type /Page /Parent 2 0 R /Resources << >> /StructParents 3 >>"}):
            self.amend(group(overrides=override), mark, fail=True)
        for body in (text(1, b"AB"), text(0, b"A") + b" " + text(0, b"BB")):
            self.amend(group(body=body), mark, fail=True)

    def test_scope_and_explicit_author_choices(self):
        for version in (b"1.3", b"2.0"):
            self.amend(group(version=version), edit(wrapper(0)), fail=True)
        for role in (b"Private", b"Div", b"P"):
            self.amend(group(role=role), edit(wrapper(0)), fail=True)
        self.amend(group(), dict(**edit(wrapper(0)), TargetVersion="2.0"), fail=True)
        for key in (b"Span", b"NonStruct"):
            root = b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree 8 0 R /RoleMap << /" + key + b" /P >> >>"
            self.amend(group(overrides={5: root}), edit(wrapper(0)), fail=True)
        for change in (edit(wrapper(0, "H1")), edit(wrapper(1)), edit(wrapper(0), wrapper(0)),
                       edit(wrapper(0, page=2)), edit(wrapper(0, "Figure")),
                       edit(wrapper(0, "Figure", Bounds=incremental.rect(3, 0, 2, 1))),
                       edit(wrapper(0, Bounds=incremental.rect())),
                       edit(wrapper(0), PageMarks=[dict(Page=1, MarkedContentId=7)])):
            self.amend(group(), change, fail=True)

    def test_owner_access_and_empty_edit(self):
        data = encrypted(mu.PDF_ENCRYPT_AES_128, 0, group())
        request = edit(wrapper(0, AlternateText="Protected text"), wrapper(2))
        self.assertEqual(self.amend(data, edit(), password="reader"), data)
        self.amend(data, request, password="reader", fail=True)
        saved = self.amend(data, request, password="owner")
        self.assertNotIn(b"Protected text", saved[len(data):])
        tree = self.read(saved, "owner").root_object["/StructTreeRoot"]
        self.assertEqual(tree["/K"]["/K"]["/K"][0].get_object()["/Alt"], "Protected text")


class TestSignedWrappers(signatures.OfflineTrust, unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend

    def test_approval_certification_and_usage_rights_keep_original_hierarchy(self):
        nodes = {3: doc.page(b"/Resources << >> /StructParents 0"),
                 4: core.stream(b"/NonStruct << /MCID 0 >> BDC 2 2 3 4 re f EMC"),
                 10: b"<< /Type /StructTreeRoot /K 11 0 R /ParentTree << /Nums [0 [12 0 R]] >> >>",
                 11: b"<< /P 10 0 R /S /Document /K 12 0 R >>",
                 12: b"<< /P 11 0 R /S /NonStruct /Pg 3 0 R /K 0 >>"}
        extra = b"/StructTreeRoot 10 0 R /MarkInfo << /Marked true >>"
        for policy in (dict(p=0), dict(p=3), dict(usage=b"/Form [/FillIn] /P true")):
            data = signatures.initial(self.author, modern=False, extra=extra, objects=nodes, **policy)
            change = edit(wrapper(0, "Figure", Bounds=incremental.rect(2, 2, 5, 6)), element=12)
            self.amend(data, change, fail=True)
            self.assertEqual(self.amend(data, edit(element=12)), data)
