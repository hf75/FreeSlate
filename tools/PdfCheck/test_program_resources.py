"""Caller resources, independent dictionaries and Type 3 procedure precedence."""
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_glyph_programs import FONT, B
from test_type_extra import WHITE, GREEN, RED, BLUE


def form(data, resources=b"<< >>", more=b""):
    return core.stream(data,b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] "+more+
                       (b" /Resources "+resources if resources is not None else b""))


def block(color):
    return form(color+b" rg 0 0 120 90 re f")


def inherited_form(missing=False,empty=False,v=b"1.7",legacy=False):
    first=b"<< /XObject << /Tile 8 0 R /Sub 6 0 R >> >>"
    return diag.base(b"/Outer Do",extra={
        2:core.PAGES[:-2]+b"/Resources << /XObject << /Outer 5 0 R "+(b"" if missing else b"/Tile 7 0 R")+b" >> >> >>",
        3:doc.page(b""),
        5:form(b"/Sub Do", first),
        6:form(b"/Tile Do", first if legacy else b"<< >>" if empty else None),
        7:block(b"1 0 0"),8:block(b"0 1 0")},v20=v==b"2.0").replace(b"%PDF-1.7",b"%PDF-"+v,1)


def procedure(modern=True,stream=b"<< /XObject << /Tile 10 0 R >> >>",font=b"<< /XObject << /Tile 9 0 R >> >>",
              content=b"BT /F 50 Tf 10 12 Td (A) Tj ET", glyph=b"80 0 d0 /Tile Do", more=None):
    face=FONT if font is None else FONT[:-2]+b"/Resources "+font+b" >>"
    return diag.base(content,extra={
        2:core.PAGES[:-2]+b"/Resources << /XObject << /Tile 8 0 R >> /Font << /F 5 0 R >> >> >>",
        3:doc.page(b""),
        5:face,6:core.stream(glyph,b"" if stream is None else b"/Resources "+stream),7:core.stream(B),
        8:block(b"1 0 0"),9:block(b"0 1 0"),10:block(b"0 0 1"),**(more or {})},v20=modern)


class TestProgramResources(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=doc.TestDocument.inspect

    def audit(self, source):
        self.source.write_bytes(source)
        proc=core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode,(0,1,3),proc.stderr)
        self.report=json.loads(proc.stdout)
        self.assertEqual(self.source.read_bytes(),source)
        return {(e["Page"],e["ObjectNumber"],e["Code"]) for e in self.report["Issues"]}

    def test_inheritance_uses_page_not_immediate_caller(self):
        data=inherited_form()
        self.assertEqual(self.render(data),RED)
        self.assertFalse(self.audit(data))
        for args in (dict(missing=True),dict(empty=True)):
            data=inherited_form(**args)
            self.assertEqual(self.render(data),WHITE)
            self.assertIn((1,6,"content.resource"),self.audit(data))
        self.assertIn((None,6,"content.form.resources"),self.audit(inherited_form(v=b"2.0")))

    def test_glyph_stream_font_page_precedence(self):
        for args,color in [(dict(),BLUE),(dict(modern=False),GREEN),(dict(stream=None),GREEN),
                           (dict(stream=None,font=None),RED),(dict(font=None),BLUE),
                           (dict(modern=False,font=None),RED)]:
            data=procedure(**args)
            self.render(data)
            self.assertEqual(self.rgb.getpixel((22,60)),color,args)
            self.assertFalse(self.audit(data),args)
        for args in (dict(stream=b"<< >>"),dict(stream=None,font=b"<< >>")):
            data=procedure(**args)
            self.render(data)
            self.assertEqual(self.rgb.getpixel((22,60)),WHITE)
            self.assertIn((1,6,"content.resource"),self.audit(data))
        self.assertTrue(any(code=="font.glyphResources" and obj==6
                            for _,obj,code in self.audit(procedure(stream=b"false"))))

    def test_legacy_form_names_on_page(self):
        for version in (b"1.0",b"1.1"):
            # Earlier forms share the page's lookup scope even if a nested
            # dictionary would otherwise hide the missing Sub resource.
            data=inherited_form(v=version,legacy=True)
            self.assertIn((1,5,"content.resource"),self.audit(data))
            self.assertEqual(self.render(data),WHITE)
        self.assertEqual(self.render(inherited_form(v=b"1.2",legacy=True)),GREEN)

    def test_procedure_properties_and_annex_q_use_same_scope(self):
        from test_layer_usage import catalog, group
        for modern in (False,True):
            def resource(group_id,alpha):
                return b"<< /Properties << /Layer %d 0 R >> /ExtGState << /Ink << /ca %s >> >> >>"%(group_id,alpha)
            doc_source=procedure(modern,stream=resource(11,b".5"),font=resource(12,b"1"),
                                 glyph=b"80 0 d0 /OC /Layer BDC /Ink gs 0 0 40 40 re f EMC",
                                 more={1:catalog(b"11 0 R 12 0 R"),11:group(b"procedure"),12:group(b"font")})
            entries=self.inspect(doc_source)["LayerPanel"]
            self.assertEqual([x["Label"] for x in entries],["procedure" if modern else "font"])
            proc=subprocess.run([*core.CHECK,"transparency",self.source,"1"],capture_output=True,timeout=30)
            self.assertEqual(proc.returncode,0,proc.stderr)
            self.assertEqual(json.loads(proc.stdout),modern)

    def test_unpainted_procedure_resources_are_checked(self):
        resources=b"<< /ExtGState << /G << /LW -3 >> >> /Pattern << /P << /PatternType 1 >> >> >>"
        data=procedure(stream=resources,content=b"q Q",glyph=b"80 0 d0")
        issues=self.audit(data)
        self.assertIn((None,6,"pattern.stream"),issues)
        self.assertTrue(any("width" in code.lower() or code.endswith("LW") for _,_,code in issues),issues)

    def test_legacy_appearance_does_not_inherit_default_form_resources(self):
        for in_page in (False,True):
            data=diag.base(extra={
                1:doc.catalog(b"/AcroForm << /Fields [] /DR << /ExtGState << /OnlyDefault << /LW 3 >> >> >> >>"),
                3:doc.page(b"/Annots [5 0 R] /Resources << "+
                           (b"/ExtGState << /OnlyDefault << /LW 2 >> >>" if in_page else b"")+b" >>"),
                5:b"<< /Type /Annot /Subtype /Square /Rect [0 0 40 40] /AP << /N 6 0 R /R 7 0 R >> >>",
                6:form(b"/OnlyDefault gs",None),7:form(b"/OnlyDefault gs",None)})
            issues=self.audit(data)
            self.assertEqual({obj for page,obj,code in issues if page==1 and code=="content.resource"},
                             set() if in_page else {6,7})
