"""Paired field-tree controls for ISO 32000-1 §12.7.3 and -2 §12.7.4."""
import json
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_form_save as revision
from test_form_validation import form, DEFAULTS
from test_appearance_iso import paint


def chain(modern,depth=2049,*,flags=2,part=b"row",leaf=b"value",parent=False,cycle=False,
          raw=b"/V (alpha) /DV (reset)",terminal=b"/V null",defaults=DEFAULTS,extra=None):
    """FT, V and DV at root. Intervening Ff and MaxLen. Separate widget with optional Parent."""
    last=5+depth
    widget=last+1
    fields={i:b"<< /T (x) /Parent %d 0 R /Kids [%d 0 R] >>"%(i-1,i+1)
            for i in range(6,last)}
    fields[6]=b"<< /T (x) /Ff %d /Parent 5 0 R /Kids [7 0 R] >>"%flags
    fields[7]=b"<< /T (x) /MaxLen 8 /Parent 6 0 R /Kids [8 0 R] >>"
    fields[last]=b"<< /T ("+leaf+b") /Parent %d 0 R /Kids [%d 0 R] "%(last-1,5 if cycle else widget)+terminal+b" >>"
    if not cycle:
        link=b"/Parent %d 0 R "%last if parent else b""
        fields[widget]=b"<< /Type /Annot /Subtype /Widget /Rect [10 10 110 80] /P 3 0 R "+link+(
            b"/AP << /N %d 0 R >> >>"%(widget+1))
        fields[widget+1]=paint(b"0 1 0")
    root=b"/T ("+part+b") /FT /Tx /Kids [6 0 R] "+raw
    annots=b"[]" if cycle else b"[%d 0 R]"%widget
    return form(root,{**fields,**(extra or {})},defaults=defaults,annots=annots,modern=modern),(
        part.decode()+".x"*(depth-1)+"."+leaf.decode())


class TestFieldTree(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate
    save=revision.TestFormSave.save

    def test_long_form_inheritance_without_recursion(self):
        for modern in (False,True):
            data,name=chain(modern)
            self.validate(data)
            field,=self.inspect(data)["Fields"]
            self.assertEqual((field["Name"],field["Type"],field["Flags"],field["MaxLength"],field["Pages"],field["Values"]),
                             (name,"Tx",2,8,[1],["alpha"]))
            self.assertEqual(self.render(data),(0,255,0))
            widget,=self.page["Annotations"]
            self.assertEqual((widget["Field"],widget["Value"]),(name,"alpha"))
            copy=self.save(data,"--set",name,"updated")
            self.assertEqual(self.inspect(copy)["Fields"][0]["Values"],["updated"])
            self.render(copy)
            item,=self.page["Annotations"]
            self.assertEqual((item["Field"],item["Value"]),(name,"updated"))
            self.save(data,"--set",name,"123456789",error=b"MaxLen")

    def test_field_cycle_stops_after_shared_prefix(self):
        for modern in (False,True):
            data,_=chain(modern,cycle=True)
            self.validate(data,"form.repeated")
            self.assertEqual(self.inspect(data)["Fields"],[])

    def test_inherited_password_never_leaves_widget(self):
        for modern in (False,True):
            data,name=chain(modern,flags=8192,raw=b"/V (PRIVATE) /DV (SECRET)")
            info=self.inspect(data)
            field,=info["Fields"]
            self.assertEqual((field["Name"],field["Values"],field["Flags"]),(name,[],8192))
            self.render(data)
            widget,=self.page["Annotations"]
            self.assertEqual((widget["Field"],widget["Value"]),(name,None))
            self.assertEqual(self.page["Text"],"*******")
            for secret in ("PRIVATE","SECRET"):
                self.assertNotIn(secret,json.dumps([info,self.page]))

    def test_qualified_names_keep_explicit_empty_segment(self):
        for modern in (False,True):
            data,name=chain(modern,depth=4,part=b"",parent=True)
            self.validate(data)
            self.assertEqual(name,".x.x.x.value")
            self.assertEqual(self.inspect(data)["Fields"][0]["Name"],name)
            self.render(data)
            self.assertEqual(self.page["Annotations"][0]["Field"],name)

    def test_signature_declarations_are_hints_not_proof(self):
        for modern in (False,True):
            example=form(b"/FT /Sig /T (approval)",defaults=b"/SigFlags 1",modern=modern)
            self.validate(example)
            info=self.inspect(example)
            self.assertEqual(info["FormSignatureFlags"],1)
            self.assertEqual(info["Signatures"],[])
            absent=form(b"/FT /Tx /T (text)",defaults=DEFAULTS+b"/SigFlags 1",modern=modern)
            self.validate(absent,"form.signaturesExist")
            self.validate(form(b"/FT /Sig /T (approval)",defaults=b"/SigFlags 4",modern=modern),"form.sigFlags")
            nested=form(b"/FT /Sig /T (signatures) /Kids [6 0 R]",{6:b"<< /T (a) /Parent 5 0 R >>"},
                        defaults=b"/SigFlags 1",modern=modern)
            self.validate(nested)
            omitted=form(b"/FT /Sig /T (a)",defaults=b"/XFA null",modern=modern)
            self.validate(omitted)
            info=self.inspect(omitted)
            self.assertEqual(info["FormSignatureFlags"],0)
            self.assertFalse(info["HasXfa"])

    def test_alternate_names_and_mapping_do_not_change_identity(self):
        import test_fdf
        for modern in (False,True):
            data,name=chain(modern,depth=6,terminal=b"/TU (Caption) /TM (unique)")
            self.validate(data)
            field,=self.inspect(data)["Fields"]
            self.assertEqual((field["DisplayName"],field["MappingName"],field["Name"]),("Caption","unique",name))
            self.assertEqual(test_fdf.TestFdf.send(self,data,4,"--set",name,"new"),b"unique=new")
            data,name=chain(modern,depth=6,terminal=b"/TU null /TM null")
            field,=self.inspect(data)["Fields"]
            self.assertEqual((field["DisplayName"],field["MappingName"]),(name,None))
            self.assertEqual(test_fdf.TestFdf.send(self,data,4),name.encode()+b"=alpha")

    def test_inherited_read_only_uses_the_field_not_annotation_flags(self):
        import test_pointer
        import test_fdf
        for modern in (False,True):
            data,name=chain(modern,flags=1,depth=170)
            self.validate(data)
            test_pointer.TestPointer.simulate(self,data,[("Move","60,45"),("Press","60,45"),("Release","60,45")])
            self.assertEqual(self.areas,[])
            self.assertTrue(all(not row["Events"] and row["Activated"] is None for row in self.events))
            self.assertNotIn(name,self.inspect(data)["EditableFields"])
            data,name=chain(modern,depth=170,flags=4)
            self.validate(data)
            test_pointer.TestPointer.simulate(self,data,test_pointer.CLICK)
            self.assertEqual(self.events[-1]["Activated"]["Index"],0)
            self.assertEqual(test_fdf.TestFdf.send(self,data,4),b"")
