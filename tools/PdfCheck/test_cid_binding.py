"""A selectable resource and a Type 0 descendant have different roles."""
import unittest

import test_pdf as core
import test_document as doc
import test_cid_maps as cid
import test_validation as checks
import test_programs as programs


def binding(modern, cff, extra=b"", state=b"", defaults=b"", content=b"q Q"):
    objects = {1:doc.catalog(defaults),
               3:doc.page(b"/Resources << /Font << /F 5 0 R "+extra+b" >> "+state+b" >>")}
    if cff:
        return programs.cid(programs.fonts.cff(True), modern=modern, other=objects, content=content)
    return cid.embedded((634,1),extra=objects,data=content,modern=modern)


class TestCidBinding(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def test_selectable_font_and_descendant_have_distinct_roles(self):
        for modern in (False,True):
            for cff in (False,True):
                for program in (b"q Q",b"BT /Other 12 Tf ET"):
                    with self.subTest(modern=modern,cff=cff,program=program):
                        self.validate(binding(modern,cff,extra=b"/Other 5 0 R",content=program))
                        self.validate(binding(modern,cff,extra=b"/Other 6 0 R",content=program),
                                      "font.directCid")

    def test_graphics_state_cannot_select_a_cidfont(self):
        for modern in (False,True):
            for cff in (False,True):
                state = b"/ExtGState << /G << /Font [%d 0 R 11] >> >>"
                self.validate(binding(modern,cff,state=state%5,content=b"/G gs"))
                self.validate(binding(modern,cff,state=state%6,content=b"/G gs"),"font.directCid")

    def test_default_form_resources_cannot_select_a_cidfont(self):
        for modern in (False,True):
            for cff in (False,True):
                default = b"/AcroForm << /Fields [] /DR << /Font << /Other %d 0 R >> >> >>"
                self.validate(binding(modern,cff,defaults=default%5))
                self.validate(binding(modern,cff,defaults=default%6),"font.directCid")

    render = core.TestImport.render

    def test_spacing_on_code_32_and_not_an_encoded_byte(self):
        codes = (b"3 begincodespacerange <10> <7f> <8100> <81ff> <900000> <90ffff> endcodespacerange "
                 b"4 begincidchar <20> 1 <8120> 1 <902020> 1 <21> 2 endcidchar")
        for modern in (False,True):
            for show in (b"<20812090202021> Tj", b"[<20><8120><902020><21>] TJ"):
                data = cid.embedded((1,1),(2,2),enc=b"10 0 R",modern=modern,
                                    extra={10:cid.cmap(codes)},
                                    data=b"BT /F 10 Tf 4 Tw 2 Tc 50 Tz 10 40 Td "+show+b" ET")
                self.render(data)
                self.assertEqual([g["X"] for g in self.page["Glyphs"]], [10,17,22,27])
                self.validate(data)

    def test_equivalent_groups_and_empty_show_strings(self):
        for modern in (False,True):
            samples = []
            for group in (b"(BBBB) Tj",b"() Tj (B) Tj (B) Tj <> Tj (B) Tj (B) Tj",
                          b"[() (B) (BB) 0 <> (B) ()] TJ"):
                data = programs.cid(programs.fonts.cff(True), modern=modern,
                                    content=b"BT /F 10 Tf 2 Tc 10 40 Td "+
                                    group.replace(b"B",b"\x00\x2a")+b" ET")
                self.render(data)
                self.assertEqual(len(self.page["Glyphs"]),4)
                self.assertEqual(self.rgb.getextrema()[0][0],0)
                samples.append((self.rgb.tobytes(), [g["X"] for g in self.page["Glyphs"]]))
                self.validate(data)
            self.assertTrue(all(item==samples[0] for item in samples))
