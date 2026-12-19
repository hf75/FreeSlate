"""ISO 32000-1, 14.7.4 and ISO 32000-2, 14.7.5. Physical associations."""
import unittest
import test_document as doc
import test_pdf as core
import test_tagged_reading as tagged
import test_validation as diag


FORM = b"/Type /XObject /Subtype /Form /BBox [0 0 10 10] /Resources << >> "
RESOURCE = b"/Resources << /XObject << /F 10 0 R >> >>"
PAGES = b"<< /Type /Pages /Count 2 /MediaBox [0 0 120 90] /Kids [3 0 R 8 0 R] >>"


def shared_object(modern, second=b"/Pg 8 0 R"):
    refs = b"<< /Type /OBJR /Obj 10 0 R >>"
    if second is not None:
        refs += b" << /Type /OBJR /Obj 10 0 R " + second + b" >>"
    return tagged.simple(b"/F Do /F Do", modern=modern, more={
        2: PAGES, 3: doc.page(RESOURCE),
        5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [6 7 0 R] >> >>",
        7: b"<< /S /Figure /P 6 0 R /Pg 3 0 R /Alt (shape) /K [" + refs + b"] >>",
        8: b"<< /Type /Page /Parent 2 0 R /Contents 9 0 R " + RESOURCE + b" >>",
        9: core.stream(b"/F Do"),
        10: core.stream(b"1 1 5 5 re f", FORM + b"/StructParent 6")})


def form_content(modern, body, internal=True):
    form = b"1 1 5 5 re f"
    if internal:
        form = b"/P << /MCID 0 >> BDC " + form + b" EMC"
    entries = b"/Resources << /XObject << /F 8 0 R >> >>"
    return tagged.simple(body, modern=modern, more={
        3: doc.page(entries + (b"" if internal else b" /StructParents 0")),
        5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R" +
           (b"" if internal else b" 7 0 R") + b"]] >> >>",
        7: b"<< /P 6 0 R /S /P /Pg 3 0 R /K " +
           (b"<< /Type /MCR /Stm 8 0 R /StmOwn 3 0 R /MCID 0 >>" if internal else b"[0 1]") + b" >>",
        8: core.stream(form, FORM + (b"/StructParents 0" if internal else b""))})


class TestStructureContentItems(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    inspect = doc.TestDocument.inspect

    def advice(self, data):
        self.validate(data)
        return {row["Code"] for row in self.report["PortabilityAdvice"]}

    def test_whole_object_on_multiple_pages(self):
        for modern in (False, True):
            data = shared_object(modern)
            self.validate(data)
            info = self.inspect(data)
            kids = info["Structure"][0]["Children"][0]["Children"]
            self.assertEqual([(k["Page"], k["ObjectReference"]["ObjectNumber"]) for k in kids],
                             [(1, 10), (2, 10)])
            self.assertEqual([(p["Key"], p["ParentObjectNumber"]) for p in info["StructureParents"]], [(6, 7)])
            self.validate(shared_object(modern, None), "structure.itemPage")
            self.validate(shared_object(modern, b"/Pg 3 0 R"), "structure.duplicateItem")

    def test_structure_inside_reused_forms(self):
        for modern in (False, True):
            self.validate(form_content(modern, b"/F Do"))
            self.validate(form_content(modern, b"/F Do /F Do"), "structure.reusedForm")
            body = b"/P << /MCID 0 >> BDC /F Do EMC /P << /MCID 1 >> BDC /F Do EMC"
            self.validate(form_content(modern, body, internal=False))

    def test_page_precedence_and_stream_location(self):
        for modern in (False, True):
            for pg in (b"/Pg 3 0 R", b""):
                leaf = b"<< /S /P /P 6 0 R " + pg + b" /K << /Type /MCR /Pg 8 0 R /MCID 0 >> >>"
                second = b"<< /Type /Page /Parent 2 0 R /Contents 9 0 R /StructParents 0 /Resources << >> >>"
                items = {2: PAGES, 3: doc.page(b"/Resources << >>"), 7: leaf, 8: second,
                         9: core.stream(b"/P << /MCID 0 >> BDC 1 1 5 5 re f EMC")}
                data = tagged.simple(b"", modern=modern, more=items)
                self.validate(data)
                child = self.inspect(data)["Structure"][0]["Children"][0]["Children"][0]
                self.assertEqual(child["Page"], 2)
                if not pg:
                    items[7] = leaf.replace(b"/Pg 8 0 R", b"")
                    self.validate(tagged.simple(b"", modern=modern, more=items), "structure.page")

            entries = b"<< /Type /MCR /Stm 4 0 R /StmOwn 3 0 R /MCID 0 >>"
            leaf = b"<< /P 6 0 R /S /P /Pg 3 0 R /K " + entries + b" >>"
            source = tagged.simple(b"/Span << /MCID 0 /ActualText (Hello) >> BDC EMC",
                                   modern=modern, more={7: leaf})
            self.assertTrue({"RedundantStructureStream", "StructureMarkRole"} <= self.advice(source))
            self.assertEqual(self.inspect(source)["LogicalText"], "Hello")
            self.validate(tagged.simple(modern=modern, more={7: leaf.replace(b"/Type /MCR", b"")}), "structure.mcr")
            # An extension key cannot turn an ordinary untyped element into a marked reference.
            self.validate(tagged.simple(modern=modern, leaf=b"/MCID 12"))

    def test_explicit_null_slot_can_have_a_nonstructural_mcid(self):
        body = b"/P << /MCID 0 >> BDC /Span << /MCID 1 >> BDC 1 1 5 5 re f EMC EMC"
        root = b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R null]] >> >>"
        data = tagged.simple(body, more={5: root})
        self.assertNotIn("SparseMarkedIds", self.advice(data))
        self.assertEqual([x["MarkedContentId"] for x in self.inspect(data)["StructureParents"]], [0])
        self.validate(tagged.simple(body), "structure.unlinked")
        sparse = tagged.simple(b"/P << /MCID 1 >> BDC EMC", more={5: root.replace(b"7 0 R null", b"null 7 0 R"),
                              7: b"<< /S /P /Pg 3 0 R /P 6 0 R /K 1 >>"})
        self.assertIn("SparseMarkedIds", self.advice(sparse))
