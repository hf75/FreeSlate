"""Publisher-selected artifacts, legacy structure ownership and page streams."""
import unittest
import zlib

import pymupdf as mu
from pypdf.generic import ContentStream, NullObject

import test_pdf as core
import test_document as doc
import test_incremental_copy as incremental
import test_validation as diag
from test_access_rights import encrypted
from test_structure_wrappers import group, text, wrapper
from test_tagged_reading import simple

OLD = b"/NonStruct<</MCID 0>> "
PAINT = b"BDC 1 1 1 rg 0 0 120 90 re f EMC\n"
START = b"% untouched comment\nq\n"
REST = b"Q\n" + text(2, b"B") + b"\n" + text(1, b"AB")
BODY = START + OLD + PAINT + REST


def artifact(index=0, kind="Background", box=True):
    mark = dict(Page=1, MarkedContentId=index, Type=kind)
    if box:
        mark["Bounds"] = incremental.rect(0, 0, 120, 90)
    return mark


def change(*marks, wrap=(), **kw):
    return dict(Structure=[dict(Element=7, ArtifactMarks=marks, WrapMarks=list(wrap))], **kw)


def fixture(*, program=BODY, extra=None, **kw):
    original = {4: core.stream(zlib.compress(program), b"/Filter /FlateDecode")}
    original.update(extra or {})
    return group(overrides=original, **kw)


class TestStructureArtifactEdit(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend
    read = incremental.TestIncrementalCopy.read
    validate = diag.TestValidation.validate

    def test_artifact_replaces_only_the_opening_operands(self):
        for version in (b"1.4", b"1.7"):
            original = fixture(version=version)
            self.validate(original, "structure.groupContent")
            saved = self.amend(original, change(artifact(), wrap=[wrapper(2)], TargetVersion="1.7"))
            self.validate(saved)
            with mu.open(stream=original, filetype="pdf") as before, mu.open(stream=saved, filetype="pdf") as after:
                self.assertEqual(before[0].read_contents(), BODY)
                replacement = b"/Artifact << /Type /Background /BBox [0 0 120 90] >> "
                self.assertEqual(after[0].read_contents(), START + replacement + PAINT + REST)
                self.assertEqual(before[0].get_pixmap().samples, after[0].get_pixmap().samples)
                self.assertEqual(before[0].get_text(), after[0].get_text())
                self.assertNotEqual(before[0].get_contents(), after[0].get_contents())
                self.assertEqual(after.xref_stream(4), BODY)
            reader = self.read(saved)
            operators = ContentStream(reader.pages[0].get_contents(), reader).operations
            opens = [args for args, op in operators if op == b"BDC"]
            self.assertEqual([name for name, _ in opens], ["/Artifact", "/NonStruct", "/NonStruct"])
            self.assertNotIn("/MCID", opens[0][1])
            root = reader.root_object["/StructTreeRoot"]
            parent = root["/K"]["/K"]
            slots = root["/ParentTree"]["/Nums"][1].get_object()
            self.assertIsInstance(slots[0], NullObject)
            self.assertEqual([ref.idnum for ref in slots[1:3]], [ref.idnum for ref in parent["/K"]])
            self.assertEqual(parent["/K"][0].idnum, 10)
            self.assertEqual(parent["/K"][1].get_object()["/S"], "/Span")
            self.assertEqual(parent["/R"], 3)

    def test_removing_last_mark_omits_k_and_keeps_sparse_parent_slot(self):
        source = simple(body=OLD + PAINT, modern=False, role=b"NonStruct")
        saved = self.amend(source, change(artifact(kind="Layout", box=False)))
        self.validate(saved)
        reader = self.read(saved)
        tree = reader.root_object["/StructTreeRoot"]
        self.assertNotIn("/K", tree["/K"]["/K"])
        self.assertIsInstance(tree["/ParentTree"]["/Nums"][1].get_object()[0], NullObject)
        self.assertEqual(reader.pages[0].get_contents().get_data(), b"/Artifact << /Type /Layout >> " + PAINT)

    def test_properties_and_target_version_control_eligibility(self):
        self.amend(fixture(version=b"1.4"), change(artifact()), fail=True)
        for marks in ([artifact(kind="Unknown")], [artifact(box=False)], [artifact(), artifact()],
                      [artifact(index=2)], [dict(artifact(), Bounds=incremental.rect(120, 0, 0, 90))]):
            self.amend(fixture(), change(*marks), fail=True)
        self.amend(fixture(), change(artifact(), wrap=[wrapper(0)]), fail=True)
        self.amend(fixture(version=b"2.0"), change(artifact()), fail=True)
        self.assertEqual(self.amend(fixture(), change()), fixture())

    def test_single_stream_scope_and_metadata_guards(self):
        page = b"/StructParents 3 /Resources << /Font << /F 12 0 R >> >> "
        for override in [
            {3: doc.page(page).replace(b"/Contents 4 0 R", b"/Contents [4 0 R]")},
            {3: doc.page(page + b"/Annots [16 0 R]"),
             16: b"<< /Type /Annot /Subtype /TrapNet /Rect [0 0 120 90] >>"},
            {4: core.stream(BODY, b"/Private /Keep")},
            {11: b"<< /Type /MCR /MCID 2 /Pg 3 0 R /Stm 4 0 R >>"},
            {2: b"<< /Type /Pages /Count 2 /MediaBox [0 0 120 90] /Kids [3 0 R 16 0 R] >>",
             16: b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents [4 0 R] >>"},
            {3: doc.page(page.replace(b"/Font", b"/Properties << /Named << /MCID 0 >> >> /Font")),
             4: core.stream(BODY.replace(OLD, b"/NonStruct /Named "))},
        ]:
            self.amend(fixture(extra=override), change(artifact()), fail=True)
        for content in [BODY.replace(OLD, b"/NonStruct << /MCID 0 /Private 2 >> "),
                        BODY.replace(OLD, b"/P << /MCID 0 >> "),
                        b"/Part BMC " + BODY + b" EMC",
                        BODY.replace(b"BDC 1", b"BDC /P << /MCID 5 >> BDC EMC 1")]:
            self.amend(fixture(program=content), change(artifact()), fail=True)

    def test_legacy_background_and_subtype_version_guards(self):
        for props in (b"/Type /Background /BBox [0 0 120 90]", b"/Type /Pagination /Subtype /Header"):
            content = b"/Artifact << " + props + b" >> " + PAINT
            self.validate(diag.base(content).replace(b"%PDF-1.7", b"%PDF-1.6"), "content.artifact.version")
            self.validate(diag.base(content))
            self.validate(diag.base(content, v20=True))
        self.validate(diag.base(b"/Artifact << /Type /Background >> " + PAINT), "content.artifact.bounds")
        self.validate(diag.base(b"/Artifact << /Type /Background >> " + PAINT, v20=True))

    def test_artifact_edit_respects_document_protection(self):
        request = change(artifact(), wrap=[wrapper(2)])
        for extra in (b"/AcroForm << /SigFlags 1 /Fields [] >>", b"/Perms << /UR3 << /Type /Sig >> >>"):
            self.amend(fixture(extra={1: doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >> " + extra)}),
                       request, fail=True)
        data = encrypted(mu.PDF_ENCRYPT_AES_128, 0, fixture())
        self.amend(data, request, password="reader", fail=True)
        saved = self.amend(data, request, password="owner")
        with mu.open(stream=saved, filetype="pdf") as after:
            self.assertTrue(after.authenticate("owner"))
            self.assertIn(b"/Type /Background", after[0].read_contents())
