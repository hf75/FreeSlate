"""ISO 32000 chapter 14.8.4, illustrations and wrapped links."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_structure_layout import box, layout, run
from test_tagged_reading import simple
from test_tagged_flow import lines
from test_standard_types import paired


def wrapped(commands, regions=False, modern=False):
    points = b"/QuadPoints [4 76 12 76 12 88 4 88 4 64 12 64 12 75 4 75] " if regions else b""
    return lines(commands, modern=modern, more={
        3: doc.page(b"/Resources << /Font << /F 5 0 R >> >> /StructParents 0 /Annots [12 0 R]"),
        9: b"<< /Type /StructTreeRoot /K 10 0 R /ParentTree << /Nums [0 [11 0 R] 1 11 0 R] >> >>",
        11: b"<< /Type /StructElem /S /Link /Pg 3 0 R /P 10 0 R /K [0 << /Type /OBJR /Obj 12 0 R >>] >>",
        12: b"<< /Type /Annot /Subtype /Link /Rect [2 60 15 90] /P 3 0 R /StructParent 1 " + points
            + b"/Dest [3 0 R /Fit] >>",
    })


def diagram(body, modern=False, role=b"Figure"):
    return simple(b"/Diagram << /MCID 0 >> BDC " + body + b" EMC", role=b"Diagram", modern=modern,
                  leaf=b"/A << /O /Layout /BBox [1 1 4 4] >>", root=b"/RoleMap << /Diagram /" + role + b" >>")


class TestStructureIllustrations(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def advice(self, data):
        self.validate(data)
        return {r["Code"] for r in self.report["PortabilityAdvice"]}

    def test_artwork_bounds_description_and_inline_default(self):
        for modern in (False, True):
            for role in (b"Figure", b"Formula"):
                with self.subTest(modern=modern, role=role):
                    data = simple(role=role, modern=modern)
                    if role == b"Figure" and not modern:
                        self.validate(data, "structure.singlePageBounds")
                        data = simple(b"/Figure << /MCID 0 >> BDC EMC", role=role, modern=False)
                    hints = self.advice(data)
                    self.assertTrue({"IllustrationBounds", "IllustrationDescription"} <= hints)
                    for replacement in (b"/Alt (chart)", b"/ActualText (ABC)"):
                        leaf = b"/A << /O /Layout /BBox [10 10 22 17] >> " + replacement
                        data = simple(role=role, modern=modern, leaf=leaf)
                        self.assertFalse({"IllustrationBounds", "IllustrationDescription"} & self.advice(data))
                    report = layout(self, data, Parent=6, Runs=[run(7)], Area=box(0, 0, 30, 30), Reflow=True)
                    item = next(e for e in report["Elements"] if e["ObjectNumber"] == 7)
                    self.assertEqual(item["Placement"], "Block" if modern else "Inline")
                    self.assertEqual(report["Flow"]["Items"][0]["Box"]["Content"], box(0, 0, 12, 7))

    def test_legacy_illustration_clipping_sequences(self):
        for role in (b"Figure", b"Formula"):
            for operator in (b"W", b"W*"):
                with self.subTest(role=role, operator=operator):
                    clip = b"1 1 2 2 re " + operator + b" n "
                    fill = b"1 1 2 2 re f"
                    good = b"/Clip BMC " + clip + b"EMC " + fill
                    self.assertNotIn("MarkedTagName", self.advice(diagram(good, role=role)))
                    # A pure clip belongs to a marked sequence only after
                    # the complete sequence proves free of visible objects.
                    for mixed in (clip + fill, b"/Span BMC " + clip + fill + b" EMC",
                                  b"/Clip BMC " + clip + fill + b" EMC", fill + b" " + clip):
                        self.validate(diagram(mixed, role=role))
                    for bad in (clip, b"/Span BMC " + clip + b"EMC " + fill,
                                b"1 1 2 2 re " + operator + b" f"):
                        self.validate(diagram(bad, role=role), "content.illustrationClip")
                    self.validate(diagram(clip + fill, modern=True, role=role))
                    self.validate(diagram(clip + fill, role=b"P"))

    def test_legacy_illustration_text_clipping(self):
        for enclosed in (False, True):
            more = {11: b"<< /Type /StructElem /S /Figure /Pg 3 0 R /P 10 0 R /K 0 >>"}
            body = b"7 Tr (A) Tj"
            if enclosed:
                body = b"/Clip BMC " + body + b" EMC"
            data = lines(body, modern=False, more=more)
            self.validate(data, *([] if enclosed else ["content.illustrationClip"]))

    def test_legacy_mixed_image_clip_and_class_bounds(self):
        # A word processor can put a page-wide clip and the image it
        # encloses in the same logical figure. The clip has no own tag.
        body = b"/P << /MCID 0 >> BDC q 0 0 120 90 re W* n 30 0 0 22 2 8 cm /Photo Do Q EMC"
        page = doc.page(b"/Resources << /XObject << /Photo 8 0 R >> >> /StructParents 0")
        photo = core.stream(b"\x80", b"/Subtype /Image /ColorSpace /DeviceGray /Width 1 /Height 1 /BitsPerComponent 8")
        classes = b"/ClassMap << /Frame << /O /Layout /BBox [2 8 32 30] >> >>"
        options = dict(modern=False, role=b"Figure", more={3:page,8:photo},root=classes)
        self.validate(simple(body, leaf=b"/C /Frame", **options))
        self.validate(simple(body, **options), "structure.singlePageBounds")
        self.assertNotIn("content.illustrationClip", {issue["Code"] for issue in self.report["Issues"]})
        child = body.replace(b"0 0 120 90 re W* n", b"/Bad BMC 0 0 120 90 re W* n EMC")
        self.validate(simple(child, leaf=b"/C /Frame", **options), "content.illustrationClip")
        self.validate(simple(child.replace(b"/Bad", b"/Clip"), leaf=b"/C /Frame", **options))

    def test_wrapped_label_and_active_link_regions(self):
        body = b"(A) Tj T* (B) Tj"
        self.validate(wrapped(body), "structure.wrappedLink")
        self.validate(wrapped(b"(A) Tj (B) '"), "structure.wrappedLink")
        self.assertIn("WrappedLink", self.advice(wrapped(b"(A) Tj 0 -12 Td (B) Tj")))
        self.assertNotIn("WrappedLink", self.advice(wrapped(body, regions=True)))
        self.assertNotIn("WrappedLink", self.advice(wrapped(b"(A) Tj (B) Tj")))
        self.validate(wrapped(body, modern=True), "structure.wrappedLink")
        self.assertNotIn("WrappedLink", self.advice(wrapped(body, regions=True, modern=True)))
        for modern in (False, True):
            self.assertIn("GroupedLinks", self.advice(paired(modern, b"Link", b"Link")))
