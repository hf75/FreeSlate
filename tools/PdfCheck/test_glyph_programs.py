"""Versioned Type 3 glyphs, resource scope, device-dependent shape and validation."""
from pathlib import Path
import sys
import unittest

import test_pdf as core
from test_type_extra import WHITE, GREEN, RED, BLUE, COLOR, STENCIL, TYPE3
import test_validation as diag


ENCODING = b"<< /Differences [65 /A /B] >>"
FONT = TYPE3.replace(b"/Encoding /MacRomanEncoding",b"/Encoding "+ENCODING)
B = STENCIL + b" 10 0 60 70 re f"
SHOW = b"0 1 0 rg BT /F 50 Tf 10 12 Td (AB) Tj ET"


def source(content=SHOW,a=COLOR,b=B,font=FONT,modern=False,res=b"",extra=None):
    page = core.PAGE[:-2] + b" /Resources << /Font << /F 5 0 R >> "+res+b" >> >>"
    return diag.base(content,{3:page,5:font,6:core.stream(a),7:core.stream(b),**(extra or {})},modern)


def modes(modern):
    # All eight modes on separate text objects. Additional blue marks
    # after ET check that no Type 3 text clipping escaped into the page.
    content = bytearray(b"0 1 0 rg\n")
    for mode in range(8):
        x,y = 2+mode%4*30,8+mode//4*42
        content.extend(b"BT /F 16 Tf %d %d Td %d Tr (AB) Tj ET\n"%(x,y,mode))
    content.extend(b"0 0 1 rg 0 0 120 4 re f")
    return source(bytes(content),modern=modern)


def stencil_pair(rule=b"f",extra=b""):
    path = b" 2 2 76 66 re 20 20 40 30 re "
    a = STENCIL+extra+path+rule
    b = STENCIL+extra+path+b"f*"
    return source(b"0 1 0 rg BT /F 50 Tf 10 12 Td (A) Tj 1 0 0 rg (B) Tj ET",a=a,b=b)


def inherited(modern,local):
    top = b"/XObject << /Tile 8 0 R /Sub 9 0 R >>"
    sub = (b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources "
           b"<< /Font << /F 5 0 R >> /XObject << /Tile 10 0 R >> >>")
    def tile(rgb):
        return core.stream(rgb+b" rg 0 0 80 70 re f",
                           b"/Type /XObject /Subtype /Form /BBox [0 0 80 70] /Resources << >>")
    font = FONT
    if local:
        font = font[:-2]+b"/Resources << /XObject << /Tile 11 0 R >> >> >>"
    return source(b"/Sub Do",a=b"80 0 d0 /Tile Do",font=font,modern=modern,res=top,
                  extra={8:tile(b"1 0 0"),9:core.stream(SHOW,sub),10:tile(b"0 0 1"),11:tile(b"0 1 0")})


def repeat():
    data = b""
    for j in range(4):
        for i in range(6):
            color = [b"0 1 0",b"1 0 0",b"0 0 1"][(i+j)%3]
            data += (b"q %s rg %s %s %s %s %s %s cm BT /F 18 Tf (B) Tj ET Q\n"%
                      (color,b"1",b".12" if i%2 else b"0",b".08" if j%2 else b"0",b"1",
                       str(2.25+i*20).encode(),str(3.125+j*21).encode()))
    return source(data,b=STENCIL+b" 6 6 m 15 71 60 66 74 6 c h f")


class TestGlyphPrograms(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = diag.TestValidation.validate

    def test_paint_and_clipping_modes_per_edition(self):
        for modern in False,True:
            self.render(modes(modern))
            for i in range(8):
                visible = i != 3 and not (i==7 and modern)
                x,y = 2+i%4*30,90-(8+i//4*42+6)
                with self.subTest(pdf2=modern,mode=i):
                    self.assertEqual(self.rgb.getpixel((x+6,y)),RED if visible else WHITE)
                    self.assertEqual(self.rgb.getpixel((x+19,y)),GREEN if visible else WHITE)
                    self.assertEqual(self.rgb.getpixel((x+10,88)),BLUE)
                    g,h = self.page["Glyphs"][2*i:2*i+2]
                    self.assertAlmostEqual(h["X"]-g["X"],12.8)
            self.assertEqual(len(self.page["Glyphs"]),16)

    def test_font_resource_then_page_not_invoking_form(self):
        for modern in False,True:
            for local in False,True:
                data = inherited(modern,local)
                self.render(data)
                self.assertEqual(self.rgb.getpixel((22,60)),GREEN if local else RED)
                self.assertEqual(self.page["Text"],"AB")
                self.validate(data)

    def test_width_rotation_code_holes_and_undefined_procedure(self):
        font = (FONT.replace(b".01 0 0 .01",b".006 .008 -.008 .006")
                .replace(b"65 /A /B",b"66 /B").replace(b"/A 6 0 R",b"/A 6 0 R /.notdef 6 0 R"))
        self.render(source(b"BT /F 40 Tf 50 12 Td (ACB) Tj ET",font=font,modern=True))
        self.assertEqual(self.page["Text"],"B")
        self.assertEqual([round(x["X"],3) for x in self.page["Glyphs"]],[50,69.2,69.2])
        self.assertEqual(self.rgb.getpixel((42,65)),WHITE)
        self.assertNotIn("#ff0000",self.html.lower())

    def test_d1_ignores_colour_and_transparency_without_error(self):
        local = FONT[:-2]+b"/Resources << /ExtGState << /G << /ca 0 /CA 0 /BM /Multiply >> >> >> >>"
        data = source(font=local,b=STENCIL+b" /G gs 0 0 1 rg 10 0 60 70 re f",modern=True)
        self.render(data)
        self.assertEqual(self.rgb.getpixel((70,60)),GREEN)
        self.assertFalse(self.validate(data))

    def test_cache_distinguishes_fill_rule_and_caller_paint(self):
        self.render(stencil_pair())
        for pt,color in [((30,60),GREEN),((70,60),WHITE),((55,60),RED)]:
            self.assertEqual(self.rgb.getpixel(pt),color)

    def test_repeated_stencil_under_distinct_device_transforms(self):
        self.render(repeat())
        for j in range(4):
            for i in range(6):
                color = (GREEN,RED,BLUE)[(i+j)%3]
                self.assertEqual(self.rgb.getpixel((9+20*i,90-9-21*j)),color)
        self.assertEqual(len(self.page["Glyphs"]),24)

    def test_knockout_keeps_multi_mark_glyph_intact(self):
        a = b"80 0 d0 1 0 0 rg 5 5 60 60 re f 0 0 1 rg 25 25 40 40 re f"
        data = source(b"/Fade gs BT /F 50 Tf 10 12 Td (A) Tj ET",a=a,
                      res=b"/ExtGState << /Fade << /ca .5 /TK true >> >>")
        self.render(data)
        for actual,expected in zip(self.rgb.getpixel((32,56)),(127,63,191)):
            self.assertAlmostEqual(actual,expected,delta=1)

    def test_self_and_mutual_recursion_do_not_discard_next_glyph(self):
        for nested in b"A",b"B":
            a = b"80 0 d0 BT /F 10 Tf ("+nested+b") Tj ET 0 0 40 40 re f"
            b = b"80 0 d0 BT /F 10 Tf (A) Tj ET 0 0 1 rg 20 20 40 40 re f" if nested==b"B" else B
            data = source(a=a,b=b,modern=True)
            self.render(data)
            self.assertEqual(self.page["Text"],"AB")
            self.assertEqual(self.rgb.getpixel((17,70)),GREEN)
            self.assertEqual(self.rgb.getpixel((70,58)),BLUE if nested==b"B" else GREEN)
            self.assertTrue(any("Recursive Type 3" in w for w in self.info["Warnings"]))
            self.validate(data,"content.glyph.recursion")

    def test_each_code_checked_even_for_shared_and_unpainted_programs(self):
        for modern in False,True:
            font = FONT.replace(b"65 /A /B",b"65 /A /A").replace(b"[80 80]",b"[80 82]")
            issues = self.validate(source(b"q Q",font=font,modern=modern),"font.glyphMetric")
            self.assertIn("66",issues["font.glyphMetric"]["Message"])
            self.assertEqual(issues["font.glyphMetric"]["Clause"],"9.6.4" if modern else "9.6.5")
            self.validate(source(b"q Q",b=b"q Q",modern=modern),"content.glyph.declaration")
            self.validate(source(b"q Q",b=b"80 10 d0",modern=modern),"content.glyph.width")
            self.validate(source(b"q Q",b=b"80 0 d0 80 0 d0",modern=modern),"content.glyph.context")

    def test_encoding_dictionary_and_stream_discrimination(self):
        self.validate(source(font=TYPE3,modern=True),"font.glyphEncoding")
        self.validate(source(font=FONT.replace(b"65 /A /B",b"255 /A /B")),"font.glyphEncoding")
        self.validate(source(font=FONT.replace(b"/B 7 0 R",b"/B 5 0 R")),"font.glyphProgram")
        self.validate(source(font=FONT.replace(b"/B 7 0 R",b"/B 5 0 R").replace(b"/CharProcs",b"/Resources false /CharProcs")),
                      "font.glyphResources")

    def test_bounds_use_curve_extrema_and_glyph_space_clip(self):
        for modern in False,True:
            def fixture(body):
                return source(b"q Q",b=STENCIL+body,modern=modern)
            # The y maximum of this symmetric cubic is 3/4 of its high controls.
            self.validate(fixture(b" 0 0 m 0 92 80 92 80 0 c f"))
            self.validate(fixture(b" 0 0 m 0 96 80 96 80 0 c f"),"content.glyph.bounds","content.glyph.fontBox")
            self.validate(fixture(b" 0 0 60 60 re W n 0 0 120 90 re f"))
            self.validate(fixture(b" 2 0 0 1 0 0 cm 5 5 40 40 re f"),"content.glyph.bounds")
            self.validate(source(b"q Q",b=b"80 0 50 0 10 20 d1",modern=modern),"content.glyph.bounds")
            self.validate(source(b"q Q",font=FONT.replace(b"0 0 80 70",b"0 0 0 0"),modern=modern))

    def test_stroke_initialization_and_restoration(self):
        for modern in False,True:
            def fixture(body):
                return source(b"q Q",b=STENCIL+body,modern=modern)
            self.validate(fixture(b" 2 w 0 J 0 j [] 0 d 10 10 m 30 30 l S"))
            self.validate(fixture(b" q 2 w 0 J 0 j [] 0 d Q 10 10 m 30 30 l S"),"content.glyph.stroke")
            self.validate(fixture(b" 4 w 0 J 0 j [] 0 d 1 10 m 1 50 l S"),"content.glyph.bounds")
            self.validate(fixture(b" 5 5 30 30 re B"),*(["content.glyph.stroke"] if modern else []))

    def test_form_glyph_form_cycle_keeps_later_marks_and_text(self):
        for modern in False,True:
            form = (b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] "
                    b"/Resources << /Font << /F 5 0 R >> >>")
            data = source(b"/Sub Do",a=b"80 0 d0 /Sub Do 1 0 0 rg 10 0 60 70 re f",
                          modern=modern,res=b"/XObject << /Sub 8 0 R >>",extra={8:core.stream(SHOW,form)})
            self.render(data)
            self.assertEqual(self.page["Text"],"AB")
            self.assertEqual(self.rgb.getpixel((20,65)),RED)
            self.assertEqual(self.rgb.getpixel((70,65)),GREEN)
            self.validate(data,"content.glyph.recursion")

    def test_one_pixel_points_resolve_at_each_origin_and_scale(self):
        program = STENCIL+b" 20 20 m 20 20 l f"
        text = b"BT /F 50 Tf 1 0 0 1 10.25 20.25 Tm (B) Tj 1 0 0 1 32.7 21.7 Tm (B) Tj /F 21 Tf 1 0 0 1 68.2 36.2 Tm (B) Tj ET"
        self.render(source(text,b=program))
        ink = [(x,y) for y in range(90) for x in range(120) if self.rgb.getpixel((x,y))[0] < 128]
        self.assertCountEqual(ink,[(20,59),(42,58),(72,49)])

    def test_named_glyph_aliases_use_one_finding_per_glyph(self):
        mapped = FONT.replace(b"65 /A /B",b"65 /A /A").replace(b"[80 80]",b"[0 0]")
        self.validate(source(b"q Q",font=mapped),"font.glyphMetric")
        rows = [i for i in self.report["Issues"] if i["Code"]=="font.glyphMetric"]
        self.assertEqual(len(rows),1)
        self.assertIn("2 affected codes",rows[0]["Message"])

    def test_d1_images_in_unused_code(self):
        for modern in False,True:
            prefix = STENCIL+b" 30 0 0 30 5 0 cm BI /W 1 /H 1 "
            one=prefix+(b"/L 1 " if modern else b"")
            rgb=prefix+(b"/L 3 " if modern else b"")
            self.validate(source(b"q Q",b=one+b"/IM true /BPC 1 ID \0 EI",modern=modern))
            self.validate(source(b"q Q",b=rgb+b"/BPC 8 /CS /RGB ID \xff\0\0 EI",modern=modern),"content.stencil.image")
            if modern:
                self.validate(source(b"q Q",b=prefix+b"/IM true /BPC 1 ID \0 EI",modern=True),"content.inline.missingLength")


if __name__=="__main__":
    if len(sys.argv)>1 and sys.argv[1]=="--examples":
        root = Path(sys.argv[2])
        root.mkdir(exist_ok=True,parents=True)
        for label,data in (("repeat",repeat()),("rules",stencil_pair()),("modes-17",modes(False)),
                           ("modes-20",modes(True)),("page",inherited(False,False)),("font",inherited(True,True))):
            (root/(label+".pdf")).write_bytes(data)
    else:
        unittest.main()
