"""Text field capacity, resource selection and saved text graphics."""
import unittest
import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_form_save as revision
from test_form_validation import form, FONT
from test_appearance_iso import paint

FIXED=1<<23
MULTI=1<<12


def entry(modern,*,w=52,h=17,flags=FIXED,da=b"/F0 12 Tf",extra=b"",dr=FONT,also=None):
    appearance=paint(b"0 1 0")
    def widget(width,tag=b""):
        return (b"<< /Type /Annot /Subtype /Widget /P 3 0 R /Rect [0 0 %d %d] /Parent 5 0 R "%(width,h)+
                b"/AP << /N 7 0 R >> "+tag+b" >>")
    children={6:widget(w,extra),7:appearance}
    if also is not None:children[8]=widget(also)
    kids=b"[6 0 R]" if also is None else b"[6 0 R 8 0 R]"
    field=b"/T (label) /FT /Tx /Ff %d /V (OK) /Kids "%flags+kids
    return form(field,children,defaults=dr+b"/DA <"+da.hex().encode()+b"> ",annots=kids,modern=modern)


class TestFieldFit(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate
    save=revision.TestFormSave.save

    def change(self,data,text):
        copy=self.save(data,"--set","label",text)
        self.assertEqual(self.inspect(copy)["Fields"][0]["Values"],[text])
        return copy

    def reject(self,data,text):
        self.save(data,"--set","label",text,error=b"DoNotScroll")
        self.assertEqual(self.inspect(data)["Fields"][0]["Values"],["OK"])

    def test_limit_with_fixed_or_auto_sized_text(self):
        for modern in (False,True):
            source=entry(modern)
            self.validate(source)
            self.change(source,"iiiWW")
            self.reject(source,"WWWWWWWWWWWW")
            self.change(entry(modern,flags=0),"WWWWWWWWWWWW")
            copy=self.change(entry(modern,da=b"/F0 0 Tf"),"WWWWWWWWWWWW")
            with mu.open(stream=copy,filetype="pdf") as out:
                obj,stream=revision.appearance(out,6)
                self.assertIn(b"/Tx BMC",stream)
                self.assertIn("WWWWWWWWWWWW",out[0].get_text().replace("\n",""))

    def test_multiline_scroll_and_trailing_line(self):
        for modern in (False,True):
            source=entry(modern,flags=FIXED|MULTI,w=70,h=30)
            self.validate(source)
            self.change(source,"one\ntwo")
            self.reject(source,"one\ntwo\nthree")
            self.reject(source,"one\ntwo\n")
            self.reject(source,"Wide "*12)

    def test_each_representation_and_rotation_limits_editing(self):
        for modern in (False,True):
            other=entry(modern,w=100,also=19)
            self.validate(other)
            self.change(other,"ii")
            self.reject(other,"WWWW")
            self.change(entry(modern,w=100),"WWWW")
            rotated=entry(modern,w=100,extra=b"/MK << /R 90 >>")
            self.validate(rotated)
            self.change(rotated,"ii")
            self.reject(rotated,"WWWW")
