"""Standard structure types after mapping, including ISO 32000-2 EC3."""
import unittest

import test_pdf as core
import test_document as doc
import test_tagged as tags
import test_tagged_reading as reading
import test_validation as checks


MATH = b"<< /NS (http://www.w3.org/1998/Math/MathML) >>"


def formula(root=b"Formula", role=b"math", child=b"/S /mi /NS 8 0 R", attr=b""):
    return reading.simple(root=b"/Namespaces [8 0 R 11 0 R]",more={
        7:b"<< /S /"+root+b" /P 6 0 R /K 9 0 R >>",
        8:MATH,
        9:b"<< /S /"+role+b" /NS 8 0 R /K 10 0 R /P 7 0 R >>",
        10:b"<< "+child+b" /P 9 0 R /Pg 3 0 R /K 0 "+attr+b" >>",
        11:b"<< /NS (urn:custom) /RoleMapNS << /Symbol [/mi 8 0 R] >> >>",
        5:b"<< /Type /StructTreeRoot /K 6 0 R /Namespaces [8 0 R 11 0 R] /ParentTree << /Nums [0 [10 0 R]] >> >>"})


def paired(modern, role=b"Annot", kind=b"Text", other=None, contents=b"(A)"):
    def annot(subtype,n,rect,detail):
        return (b"<< /Type /Annot /Subtype /"+subtype+b" /Rect ["+rect+b"] /P 3 0 R /Contents "+detail+
                b" /C [0 0 1] /StructParent %d "%n+(b"/Dest [3 0 R /Fit]" if subtype==b"Link" and n==2
                   else b"/Dest [3 0 R /FitB]" if subtype==b"Link" else b"")+b" >>")
    return checks.base(b"",{
        1:doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >>"),
        3:doc.page(b"/Resources << >> /Annots [8 0 R 9 0 R]"),
        5:b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [1 7 0 R 2 7 0 R] >> >>",
        6:b"<< /S /Document /P 5 0 R /K 7 0 R >>",
        7:b"<< /S /"+role+b" /P 6 0 R /Pg 3 0 R /K [<< /Type /OBJR /Obj 8 0 R >> << /Type /OBJR /Obj 9 0 R >>] >>",
        8:annot(kind,1,b"0 0 7 7",b"(A)"),
        9:annot(other or kind,2,b"9 0 15 7",contents)
    },v20=modern)


class TestStandardTypes(unittest.TestCase):
    setUp = core.TestImport.setUp
    diagnostics = tags.TestTagged.diagnostics
    tree = tags.TestTagged.tree
    inspect = doc.TestDocument.inspect

    def test_mathml_needs_formula_and_explicit_namespaces(self):
        self.assertEqual(self.diagnostics(formula()),set())
        for data in [formula(root=b"P"),formula(role=b"Math"),formula(child=b"/S /Symbol /NS 11 0 R")]:
            self.assertIn("structure.math",self.diagnostics(data))
        self.assertEqual(self.diagnostics(formula(attr=b"/A << /O /NSO /NS 8 0 R /mathcolor (red) >>")),set())
        self.assertIn("structure.mathAttribute",self.diagnostics(formula(attr=b"/A << /O /NSO /NS 11 0 R /x 1 >>")))

    def test_illustration_boundary_tracks_roles_not_mark_names(self):
        for modern in False,True:
            def data(role,inner=True,tag=b"Span"):
                m=b"/"+tag+b" << /MCID 0 >> BDC"
                return reading.simple(b"BT "+m+b" EMC ET" if inner else m+b" BT ET EMC",
                    role=b"Diagram",root=b"/RoleMap << /Diagram /Item /Item /"+role+b" >>",modern=modern)
            self.assertEqual(self.diagnostics(data(b"Figure",False)),set())
            self.assertIn("structure.illustrationText",self.diagnostics(data(b"Figure")))
            self.assertEqual(self.diagnostics(data(b"Span",tag=b"Figure")),set())
            expected=set() if modern else {"structure.illustrationText"}
            self.assertEqual(self.diagnostics(data(b"Formula")),expected)

    def test_annotation_identity_except_geometry_depends_on_edition(self):
        for modern in False,True:
            self.assertEqual(self.diagnostics(paired(modern)),set())
            code="structure.annotationType" if modern else "structure.annotationMismatch"
            self.assertIn(code,self.diagnostics(paired(modern,other=b"Square")))
            changed=self.diagnostics(paired(modern,contents=b"(B)"))
            self.assertEqual(changed,set() if modern else {"structure.annotationMismatch"})

    def test_distinct_link_destinations_and_missing_associations(self):
        for modern in False,True:
            self.assertEqual(self.diagnostics(paired(modern,b"Link",b"Link")),set())
            for role in b"Link",b"Annot":
                self.assertIn("structure.annotationRequired",self.diagnostics(reading.simple(role=role,modern=modern)))
            self.assertIn("structure.annotationType",self.diagnostics(paired(modern,b"Link",b"Text")))

    def test_printed_or_interactive_form(self):
        for modern in False,True:
            self.assertIn("structure.widgetRequired",self.diagnostics(reading.simple(role=b"Form",modern=modern)))
            data=reading.simple(role=b"Form",modern=modern,leaf=b"/A << /O /PrintField /Role /cb >>")
            self.assertEqual(self.diagnostics(data),set())
            self.assertIn("structure.annotationType",self.diagnostics(paired(modern,b"P",b"Widget")))

    def test_default_namespace_after_transitive_mapping(self):
        data=reading.simple(role=b"Foo",root=b"/RoleMap << /Foo /Bar /Bar /P >>")
        self.assertEqual(self.diagnostics(data),set())
        child=self.inspect(data)["Structure"][0]["Children"][0]
        self.assertEqual((child["SourceRole"],child["SourceNamespace"],child["Role"],child["Namespace"]),
                         ("Foo",None,"P","http://iso.org/pdf/ssn"))
        bad=reading.simple(role=b"Foo",root=b"/RoleMap << /Foo /Bar /Bar /Strong >>")
        self.assertIn("structure.type",self.diagnostics(bad))
