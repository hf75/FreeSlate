"""Alternative appearances, suspended painting and detached resources."""

import json
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_glyph_programs import FONT
from test_program_resources import form, procedure, block


def pattern(data,resources=b"<< >>",stencil=False,typed=True):
    return core.stream(data,(b"/Type /Pattern " if typed else b"")+
        b"/PatternType 1 /PaintType %d /TilingType 1 /BBox [0 0 8 8] /XStep 8 /YStep 8 /Resources "%(2 if stencil else 1)+resources)


def layers(program,content=b""):
    return b"/OC /H BDC "+program+b" EMC "+content


def environment(program,resources=b"",extra=None,modern=False):
    return diag.base(program,extra={
        1:doc.catalog(b"/OCProperties << /OCGs [5 0 R] /D << /OFF [5 0 R] >> >>"),
        3:doc.page(b"/Resources << /Properties << /H 5 0 R >> "+resources+b" >>"),
        5:b"<< /Type /OCG /Name (hidden) >>",**(extra or {})},v20=modern)


def appearance_states(modern=False,flags=0):
    return diag.base(extra={
        3:doc.page(b"/Resources << /ExtGState << /OnPage << /LW 3 >> >> >> /Annots [5 0 R]"),
        5:b"<< /Type /Annot /Subtype /Square /Rect [10 10 60 60] /F %d /AS /On "%flags+
          b"/AP << /N << /On 6 0 R /Off 7 0 R >> /R 8 0 R /D << /On 9 0 R /Off 10 0 R >> >> >>",
        6:form(b"q Q"),7:form(b"q"),8:form(b"/Bad gs"),9:form(b"BT"),10:form(b"/OnPage gs",None)},
        v20=modern)


def shared_resource(modern=False,link=True):
    return diag.base(b"/X Do",extra={
        2:core.PAGES.replace(b"[3 0 R]",b"[3 0 R 5 0 R]").replace(b"/Count 1",b"/Count 2"),
        3:doc.page(b"/Resources << /XObject << /X 6 0 R >> /ExtGState << /Valid << /LW 1 >> >> >>"),
        5:doc.page(b"/Resources << /XObject << /X 6 0 R >> >>"),
        6:form(b"/Valid gs",None) if link else form(b"/Valid gs",b"<< >>")},v20=modern)


class TestProgramCalls(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render

    def audit(self, source):
        self.source.write_bytes(source)
        proc=core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode,(0,1,3),proc.stderr)
        self.report=json.loads(proc.stdout)
        self.stats={e["Kind"]:e for e in self.report["ContentPrograms"]}
        self.assertEqual(self.source.read_bytes(),source)
        return {(e["Page"],e["ObjectNumber"],e["Code"]) for e in self.report["Issues"]}

    def test_multiple_pages_same_program_different_resources(self):
        for modern in (False,True):
            for inherited in (False,True):
                issues=self.audit(shared_resource(modern,inherited))
                self.assertIn((2,6,"content.resource"),issues)
                self.assertEqual((1,6,"content.resource") in issues,not inherited)
                self.assertEqual((None,6,"content.form.resources") in issues,inherited and modern)
                self.assertNotIn("UnboundFormResource",{code for _,_,code in issues})
                self.assertEqual(self.stats["Form"],dict(Kind="Form",Started=2,Finished=2,Suppressed=0,
                                                       Additional=0,Detached=0,DistinctStreams=1))

    def test_inherited_state_per_invocation(self):
        # The second invocation has the wrong number of colour components.
        data=diag.base(b"q /DeviceRGB cs /X Do Q /X Do",extra={
            3:doc.page(b"/Resources << /XObject << /X 5 0 R >> >>"),
            5:form(b"1 0 0 sc")})
        self.assertIn((1,5,"content.color.count"),self.audit(data))
        self.assertEqual(self.stats["Form"]["Finished"],2)

    def test_normal_appearance_all_states_and_print_only(self):
        for modern in (False,True):
            for flags in (0,2,36):
                issues=self.audit(appearance_states(modern,flags))
                self.assertTrue({(1,7,"content.graphics.open"),(1,8,"content.resource"),
                                 (1,9,"content.text.open")}<=issues,issues)
                self.assertNotIn((1,10,"content.resource"),issues)
                self.assertEqual((None,10,"content.form.resources") in issues,modern)
                self.assertNotIn("UnboundFormResource",{c for _,_,c in issues})
                stats=self.stats["Appearance"]
                self.assertEqual((stats["Started"],stats["Finished"],stats["Additional"],
                                  stats["DistinctStreams"]),(5,5,5 if flags else 4,5))

    def test_icons_and_active_appearance_share_stream(self):
        data=diag.base(extra={
            3:doc.page(b"/Resources << >> /Annots [5 0 R]"),
            5:b"<< /Subtype /Widget /FT /Btn /Ff 65536 /T (a) /Rect [0 0 10 10] /F 2 "
              b"/AP << /N 6 0 R >> /MK << /I 6 0 R /RI 7 0 R /IX 8 0 R >> >>",
            6:form(b"q Q"),7:form(b"BT"),8:form(b"1 0 0 rg /Missing Do")})
        issues=self.audit(data)
        self.assertIn((1,7,"content.text.open"),issues)
        self.assertIn((1,8,"content.resource"),issues)
        self.assertEqual(self.stats["Appearance"]["Additional"],1)
        self.assertEqual(self.stats["Icon"]["Additional"],3)

    def test_hidden_nested_fill_and_stroke_pattern(self):
        for stroke in (False,True):
            paint=b"/Pattern CS /Cell SCN 0 0 9 9 re S" if stroke else b"/Pattern cs /Cell scn 0 0 9 9 re f"
            data=environment(layers(paint),b"/Pattern << /Cell 6 0 R >>",{
                6:pattern(b"/Child Do",b"<< /XObject << /Child 7 0 R >> >>"),
                7:form(b"/Absent gs")})
            self.assertIn((1,7,"content.resource"),self.audit(data))
            for kind in ("Pattern","Form"):
                self.assertEqual(self.stats[kind]["Suppressed"],1)
                self.assertEqual(self.stats[kind]["Detached"],0)
            self.assertEqual(self.render(data),(255,255,255))

    def test_hidden_glyph_and_nonpainting_modes(self):
        for modern,op in [(False,b"3 Tr"),(True,b"3 Tr"),(True,b"7 Tr"),(False,b"")]:
            content=b"BT /F 50 Tf "+op+b" 10 12 Td (A) Tj ET"
            if not op: content=layers(content)
            data=environment(content,b"/Font << /F 6 0 R >>",{
                6:FONT.replace(b"/A 6 0 R /B 7 0 R",b"/A 7 0 R /B 8 0 R"),
                7:core.stream(b"80 0 d0 /Bad Do"),8:core.stream(b"80 0 d0")},modern)
            self.assertIn((1,7,"content.resource"),self.audit(data))
            self.assertEqual(self.stats["Type3"]["Suppressed"],1)
            self.assertEqual(self.render(data),(255,255,255))

    def test_unused_glyph_uses_font_page_inheritance(self):
        for missing in (False,True):
            data=procedure(font=None,stream=None,content=b"BT /F 20 Tf (B) Tj ET",
                           glyph=b"80 0 d0 /Unknown Do" if missing else b"80 0 d0 /Tile Do")
            issues=self.audit(data)
            self.assertEqual((1,6,"content.resource") in issues,missing)
            self.assertNotIn("UnboundGlyphResource",{code for _,_,code in issues})
            self.assertEqual(self.stats["Type3"]["Detached"],1)

    def test_uninvoked_glyph_has_no_assumed_page(self):
        data=procedure(font=None,stream=None,content=b"q Q")
        self.assertIn((None,6,"UnboundGlyphResource"),self.audit(data))
        self.assertFalse(self.report["Completed"])

    def test_detached_glyph_does_not_reset_pattern_stencil(self):
        for stencil in (False,True):
            data=diag.base(extra={
                5:pattern(b"BT /A 16 Tf (A) Tj ET",b"<< /Font << /A 8 0 R >> >>",stencil=stencil),
                6:core.stream(b"80 0 0 0 80 80 d1 1 0 1 rg 0 0 20 20 re f"),
                7:core.stream(b"80 0 d0"),8:FONT},v20=True)
            self.assertEqual((None,6,"content.stencil.color") in self.audit(data),stencil)
            self.assertGreaterEqual(self.stats["Type3"]["Detached"],1)

    def test_original_contents_under_xfa_layout(self):
        from test_xfa import form as acro, compressed
        from test_xfa_layout import xdp
        xml=xdp(b'<subform name="form" layout="tb"><draw w="70pt" h="10pt">'
                b'<value><text>Visual</text></value></draw></subform>')
        for content,broken in [(b"q Q",False),(b"q",True)]:
            data=core.pdf(content,{1:acro(b"5 0 R"),5:compressed(xml)})
            issues=self.audit(data)
            self.assertEqual(any(page==1 and code=="content.graphics.open" for page,_,code in issues),broken)
            self.assertEqual(self.stats["Page"]["Started"],1)
            self.assertEqual(self.stats["Page"]["Finished"],1)

    def test_unpainted_pattern_grammar_and_stencil(self):
        for modern in (False,True):
            for typed in (False,True):
                data=diag.base(extra={5:pattern(b"0 1 1 rg /Sub Do BT",b"<< /XObject << /Sub 6 0 R >> >>",
                                                        stencil=True,typed=typed),
                                      6:form(b"0 g")},v20=modern)
                self.assertTrue({(None,5,"content.stencil.color"),(None,5,"content.text.open"),
                                 (None,6,"content.stencil.color")}<=self.audit(data))
                self.assertEqual(self.stats["Pattern"]["Detached"],1)
                self.assertEqual(self.stats["Form"]["Detached"],1)

    def test_unpainted_mask_and_nested_color_state(self):
        data=diag.base(extra={
            5:form(b"/DeviceGray cs /G gs /F Do",
                   b"<< /ExtGState << /G << /SMask << /S /Alpha /G 6 0 R >> >> >> /XObject << /F 7 0 R >> >>"),
            6:form(b"BT",more=b"/Group << /S /Transparency >>"),7:form(b"1 0 0 sc")})
        self.assertTrue({(None,6,"content.text.open"),(None,7,"content.color.count")}<=self.audit(data))
        self.assertEqual(self.stats["SoftMask"]["Finished"],1)

    def test_unused_resource_cycle_differs_from_recursive_program(self):
        for link in (False,True):
            for invoke in (False,True):
                data=diag.base(b"/X Do" if invoke else b"q Q",extra={
                    3:doc.page(b"/Resources << /XObject << /X 5 0 R >> >>"),
                    5:form(b"/X Do" if link else b"q Q",b"<< /XObject << /X 5 0 R >> >>")})
                issues=self.audit(data)
                self.assertEqual((1 if invoke else None,5,"content.form.recursion") in issues,link)
                self.assertEqual(self.report["PagesExamined"],1)
                self.assertTrue(self.report["Completed"],self.report)

    def test_appearance_failure_does_not_hide_sibling(self):
        data=diag.base(extra={
            3:doc.page(b"/Resources << >> /Annots [5 0 R]"),
            5:b"<< /Subtype /Square /F 2 /Rect [0 0 20 20] /AP << /N 6 0 R /D 7 0 R >> >>",
            6:form(b"(unterminated"),7:form(b"q")})
        issues=self.audit(data)
        self.assertTrue(any(obj==6 for _,obj,_ in issues))
        self.assertIn((1,7,"content.graphics.open"),issues)
        self.assertEqual((self.stats["Appearance"]["Started"],self.stats["Appearance"]["Finished"]),(2,1))
