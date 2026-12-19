"""Independent annotation common keys, print flags and display text. 12.5.2-12.5.5."""
import json
import subprocess
import unittest

from PIL import Image
import test_pdf as core
import test_document as doc
import test_validation as checks
import test_navigation_validation as nav
from test_appearance_iso import RED,BLUE,WHITE,paint,modern
from test_annotations import annotations


def modified_sample(v20):
    return nav.pdf(page=b"/Annots [5 0 R 6 0 R 7 0 R]",extra={
        5:b"<< /Type 8 0 R /P 8 0 R /Subtype /Link /Rect [5 5 30 35] /M (Gestern nach der Sitzung) "
          b"/Dest 8 0 R /A << /S /GoTo /D [3 0 R /Fit] >> >>",
        6:b"<< /Subtype /Text /Rect [0 0 0 0] /M 9 0 R /F 2 /Contents (Note) >>",
        7:b"<< /Subtype /Link /Rect [1 1 4 5] /A 8 0 R /Dest [3 0 R /Fit] /M 8 0 R >>",
        8:b"null",9:b"(D:20240102)"},v20=v20)


class TestAnnotationContracts(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate

    def test_modification_display_and_absent_references(self):
        for v20 in (False,True):
            source=modified_sample(v20)
            self.validate(source)
            rows=self.inspect(source)["AnnotationModifications"]
            self.assertEqual(rows,[dict(Index=0,Subtype="Link",Modified="Gestern nach der Sitzung"),
                                   dict(Index=1,Subtype="Text",Modified="D:20240102")])
            self.validate(source.replace(b"/M (Gestern nach der Sitzung)",b"/M /Gestern".ljust(len(b"/M (Gestern nach der Sitzung)"))), "annotation.text")

    def test_point_exemption_distinguishes_rounded_coordinates(self):
        base=b"/Subtype /Text /Rect [9007199254740992 13.5 "
        self.validate(modern(annotations(base+b"9007199254740992 13.500]",page=b"/Resources << >>")))
        for value in (b"9007199254740993 13.5", b"9007199254740992 13.5000000000000001", b"9007199254740992 14"):
            self.validate(modern(annotations(base+value+b"]",page=b"/Resources << >>")),"MissingAppearance")
            self.validate(annotations(base+value+b"]",page=b"/Resources << >>"))

    def test_no_synthetic_print_border_for_modern_link(self):
        link=b"/Subtype /Link /Rect [10 10 110 80] /F 4 /C [1 0 0] /Border [0 0 8] /Dest [3 0 R /Fit] "
        for v20 in (False,True):
            for stored in (False,True):
                data=annotations(link+(b"/AP << /N 6 0 R >>" if stored else b""),page=b"/Resources << >>",more={6:paint(b"0 0 1")} if stored else {})
                if v20: data=modern(data)
                self.validate(data)
                for mode in ("View","Print"):
                    self.source.write_bytes(data)
                    p=subprocess.run([*core.CHECK,"render",self.source,self.out,"72","1","--usage",mode],capture_output=True,timeout=60)
                    self.assertEqual(p.returncode,0,p.stderr[:139])
                    with Image.open(self.out/"page-1.png") as im:
                        got=im.convert("RGB").getpixel((13,45))
                    with self.subTest(v20=v20,stored=stored,mode=mode):
                        self.assertEqual(got,BLUE if stored else WHITE if v20 and mode=="Print" else RED)
