"""Annex Q, EC3 issue 51 and the distinction between state and stored resources."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_page_transparency as q


class TestTransparencyDecisions(unittest.TestCase):
    setUp = core.TestImport.setUp
    check = q.TestPageTransparency.check

    def test_annex_q_annotation_blend_without_dependence_on_appearance(self):
        for appearance in (b"",b"/AP << /N 6 0 R >>",b"/AP << /N << /Off 6 0 R /On 6 0 R >> >> /AS /Off"):
            for mode,expected in [(b"",False),(b"/BM null",False),(b"/BM /Normal",False),
                                  (b"/BM /Multiply",True),(b"/BM 7 0 R",True)]:
                with self.subTest(appearance=appearance,mode=mode):
                    owner = b"<< /Subtype /Link /Rect [10 10 70 40] /F 2 "+appearance+b" "+mode+b" >>"
                    self.check(q.program(q.BOX,objects={5:owner,6:q.form(q.BOX),7:b"/Screen"},
                                         extra=b"/Annots [5 0 R]"),expected)

    def test_annotation_blend_uses_effective_version_and_actual_annots_array(self):
        entry = b"<< /Type /Annot /Subtype /Square /Rect [0 0 5 5] /BM /Darken /AP << /N 6 0 R >> >>"
        objects = {3:doc.page(b"/Resources << >> /Annots [5 0 R]"),5:entry,6:q.form(q.BOX)}
        self.check(checks.base(q.BOX,objects),False)
        self.check(checks.base(q.BOX,objects,True),True)
        objects[1] = doc.catalog(b"/Version /2.0")
        upgraded = checks.base(q.BOX,objects,True).replace(b"%PDF-2.0",b"%PDF-1.7")
        self.check(upgraded,True)
        del objects[3]
        self.check(checks.base(q.BOX,objects,True),False)

    def test_page_has_transparency_only_from_the_second_annotation(self):
        page = doc.page(b"/Resources << >> /Annots [5 0 R 6 0 R]")
        items = {3:page,5:b"<< /Subtype /Text /Rect [1 2 3 4] /BM /Normal >>",
                 6:b"<< /Subtype /Stamp /Rect [4 8 10 13] /AP << /N 7 0 R >> /BM /Normal >>",
                 7:q.form(q.BOX)}
        self.check(checks.base(q.BOX,items,True),False)
        items[6] = items[6].replace(b"/Normal",b"/SoftLight")
        self.check(checks.base(q.BOX,items,True),True)
        items[6] = items[6].replace(b"/SoftLight",b"/Normal")
        items[7] = q.form(q.BOX,q.GROUP)
        self.check(checks.base(q.BOX,items,True),True)
