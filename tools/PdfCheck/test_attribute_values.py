"""ISO 32000-1 14.7.5 and ISO 32000-2 14.7.6. Structural attributes."""
import unittest
import test_pdf as core
import test_document as doc
import test_validation as checks
from test_associated import version2

VALUES = (b"[<< /N (Part number) /V 2498 /F (002498) >> "
          b"<< /N (Supplier) /V (undisclosed) /H true >> "
          b"<< /N (Cost) /V -3.25 /H false >> << /N (Ready) /V true >> "
          b"<< /N (Weight) /V (12 kg) >> << /N (Options) /V [/A /B] >> "
          b"<< /N (Code) /V /Alt /F (Other) >>]")
USER = b"<< /O /UserProperties /P "+VALUES+b" >>"
LAYOUT = b"<< /O /Layout /SpaceBefore 4 >>"
DECLARED = b"/UserProperties true"


def document(element=b"/A "+USER, root=b"", flag=DECLARED, modern=True, extra=None, role=b"P",
             parent=b"", body=b""):
    data = {
        1:doc.catalog(b"/MarkInfo << "+flag+b" >> /StructTreeRoot 5 0 R"),
        3:doc.page(b"/Resources << >>"),
        5:b"<< /Type /StructTreeRoot /K 6 0 R "+root+b" >>",
        6:b"<< /Type /StructElem /S /Document /P 5 0 R /K [7 0 R] "+parent+b" >>",
        7:b"<< /Type /StructElem /S /"+role+b" /P 6 0 R /Pg 3 0 R /T (Item) "+element+b" >>",
        **(extra or {})}
    return version2(data,body) if modern else core.pdf(body,data)


class TestAttributeValues(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate

    def element(self,data):
        return self.inspect(data)["Structure"][0]["Children"][0]

    def test_user_property_display_filters_and_formats_before_exposure(self):
        for modern in (False,True):
            data=document(modern=modern)
            self.validate(data)
            element=self.element(data)
            exposed=element["UserProperties"]
            self.assertEqual([(p["Name"],p["DisplayValue"]) for p in exposed],[
                ("Part number","002498"),("Cost","-3.25"),("Ready","true"),("Weight","12 kg"),("Code","Other")])
            self.assertEqual(len(element["Attributes"][0]["Value"]),7)
            self.assertNotIn("undisclosed",repr(exposed))

    def test_user_properties_marker_on_direct_and_class_attributes(self):
        for modern in (False,True):
            for flag in (b"",b"/UserProperties false"):
                self.validate(document(flag=flag,modern=modern),"structure.userMarker")
                self.validate(document(b"/C /Details",b"/ClassMap << /Details "+USER+b" >>",
                                       flag,modern),"structure.userMarker")
            self.validate(document(b"/C /Details /A << /O /UserProperties /P [] >>",
                                   b"/ClassMap << /Details "+USER+b" >>",modern=modern))
            self.assertEqual(self.element(self.source.read_bytes())["UserProperties"],[])

    def test_user_property_required_names_values_and_types(self):
        for p in [b"null",b"33",b"[null]",b"[<< /V true >>]",b"[<< /N (name) >>]",
                  b"[<< /N /Name /V 1 >>]",b"[<< /N (A) /V 4 /F 42 >>]",b"[<< /N (A) /V 2 /H /Yes >>]"]:
            with self.subTest(p=p):
                self.validate(document(b"/A << /O /UserProperties /P "+p+b" >>"),"structure.userProperty")
        self.assertEqual(self.element(document(b"/A "+USER.replace(b"/H true",b"/H /true")))["UserProperties"],
                         self.element(document())["UserProperties"])

    def test_structure_attribute_class_revisions_missing_and_precedence(self):
        root = (b"/ClassMap << /Base ["+LAYOUT+b" << /O /Layout /SpaceBefore 5 /SpaceAfter 9 >>] "
                b"/More << /O /Layout /SpaceBefore 7 >> >>")
        for modern in (False,True):
            data=document(b"/R 5 /C [/Absent /Base 1 /More 2] /A [<< /O /Layout /SpaceAfter 3 >> 5]",
                          root,modern=modern)
            self.validate(data)
            element=self.element(data)
            self.assertEqual(element["Revision"],5)
            self.assertEqual([(p["Name"],p["Revision"]) for p in element["AttributeClasses"]],
                             [("Absent",0),("Base",1),("More",2)])
            self.assertEqual([(a["Name"],a["Value"],a["Revision"],a["Current"]) for a in element["Attributes"]],
                             [("SpaceBefore",7,2,False),("SpaceAfter",3,5,True)])
        self.assertEqual(self.element(document())["Revision"],0)

    def test_structure_attribute_objects_and_class_map_must_be_well_formed(self):
        self.validate(document(b"/A []"),"structure.emptyAttributes")
        self.validate(document(b"/A ["+LAYOUT+b" null]"),"structure.owner")
        self.validate(document(b"/C [/Class null]"),"structure.class")
        self.validate(document(b"/C /Class",b"/ClassMap << /Unused [null] >>"),"structure.classMap")
        self.validate(document(b"/C /Class",b"/ClassMap << /Unused << /Hint 2 >> >>"),"structure.classMap")
        for entry in (b"/A ["+LAYOUT+b" -1]",b"/C [/Base 0.1]",b"/C [/Class 1.0]"):
            self.validate(document(entry),"structure.revision")

    def test_namespace_qualified_attribute_owners_and_class_order(self):
        ns=b"/Namespaces [8 0 R 9 0 R]"
        extra={8:b"<< /Type /Namespace /NS (urn:test:a) >>",9:b"<< /Type /Namespace /NS (urn:test:b) >>"}
        a=b"<< /O /NSO /NS 8 0 R /Code /A >>"
        b=b"<< /O /NSO /NS 9 0 R /Code /B >>"
        root=ns+b" /ClassMap << /Both ["+a+b" "+b+b"] >>"
        data=document(b"/C /Both /A "+a.replace(b"/Code /A",b"/Code /New"),root,extra=extra)
        self.validate(data)
        self.assertEqual([(p["Namespace"],p["Value"]) for p in self.element(data)["Attributes"]],
                         [("urn:test:a","New"),("urn:test:b","B")])
        for owner in (b"/O /NSO",b"/O /NSO /NS << /NS (urn:x) >>",b"/O /Layout /NS 8 0 R"):
            self.validate(document(b"/A << "+owner+b" >>",ns,extra=extra),"structure.ownerNamespace")
