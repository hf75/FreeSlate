"""Text state and string boundaries in clauses 9.3 and 9.4."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_text_effects as effects
from test_type_extra import BLACK, WHITE, RED


def text(content,modern,sets=b"",more=None):
    names = (b"parenleft",b"parenright",b"a",b"b",b"c",b"x",b"y",b"o",b"k")
    procs = b" ".join(b"/"+name+b" 7 0 R" for name in names)
    font = (b"<< /Type /Font /Subtype /Type3 /FirstChar 40 /LastChar 121 "
            b"/FontBBox [0 0 500 700] /FontMatrix [.001 0 0 .001 0 0] "
            b"/Encoding << /Type /Encoding /Differences [40 /parenleft /parenright 97 /a /b /c 107 /k 111 /o 120 /x /y] >> "
            b"/Widths ["+b"500 "*82+b"] /Resources << >> /CharProcs << "+procs+b" >> >>")
    return checks.base(content,{3:doc.page(b"/Resources << /Font << /F 5 0 R >> "+sets+b" >>"),
                                5:font,6:b"/Text",7:core.stream(b"500 0 d0"),**(more or {})},modern)


class TestTextContracts(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def test_pdf20_zero_size_never_paints_or_clips(self):
        for mode in range(8):
            with self.subTest(mode=mode):
                drawing = (b"10 w 1 J BT /F 0 Tf %d Tr 40 30 Td (B) Tj ET "%mode+
                           b"1 0 0 rg 0 0 20 90 re f")
                data = effects.shape_program(drawing,True)
                self.validate(data)
                self.render(data)
                self.assertEqual(self.rgb.getpixel((40,60)),WHITE)
                self.assertEqual(self.rgb.getpixel((10,60)),RED)

    def test_size_zero_retains_character_and_word_spacing(self):
        content = b"BT /F 0 Tf 4 Tc 7 Tw 50 Tz 10 20 Td [(B ) -500] TJ /F 20 Tf 100 Tz (B) Tj ET"
        self.render(effects.shape_program(content,True))
        self.assertAlmostEqual(self.page["Glyphs"][-1]["X"],17.5)
        self.assertEqual(self.rgb.getpixel((26,62)),BLACK)

    def test_negative_size_reverses_axes_and_advance(self):
        data = effects.shape_program(b"BT /F -20 Tf 50 40 Td (BB) Tj ET",True)
        self.validate(data)
        self.render(data)
        self.assertEqual([x["X"] for x in self.page["Glyphs"]],[50,34])
        self.assertEqual(self.rgb.getpixel((40,57)),BLACK)
        self.assertEqual(self.rgb.getpixel((60,44)),WHITE)

    def test_restoring_a_nonclipping_mode_inside_text(self):
        prefix = b"BT /F 10 Tf "
        self.validate(effects.shape_program(prefix+b"q 7 Tr (B) Tj Q ET",True),"content.text.clip")
        self.validate(effects.shape_program(prefix+b"5 Tr q 7 Tr (B) Tj Q (B) Tj ET",True))
        self.validate(effects.shape_program(b"q "+prefix+b"7 Tr (B) Tj ET Q",True))

    def test_show_string_parentheses_by_edition(self):
        for modern in (False,True):
            def body(operator):
                return text(b"BT /F 12 Tf 12 TL 15 50 Td "+operator+b" ET",modern)
            for op in (b"(a(x)b) Tj",b"[(ab) -3 (a(y)c)] TJ",b"(a(x)b) '",b'0 0 (a(x)b) "'):
                self.validate(body(op),*(() if modern else ("content.text.literal",)))
            for op in (br"(a\(x\)b) Tj", br"[(a\050x\051b)] TJ", b"<6128782962> Tj",
                       b"/Span << /ActualText (a(x)b) >> BDC (ok) Tj EMC"):
                self.validate(body(op))
            raw = body(b"(a(x)b) Tj")
            self.render(raw)
            self.assertEqual(self.page["Text"],"a(x)b")

    def test_explicit_procedure_sets_for_text_state(self):
        for modern in (False,True):
            for content in (b"12 Tc",b"BT /F 12 Tf 20 20 Td (abc) Tj ET"):
                self.validate(text(content,modern,b"/ProcSet [/PDF]"),"content.procSet.text")
                self.validate(text(content,modern,b"/ProcSet [6 0 R]",{6:b"/Text"}))
                self.validate(text(content,modern))
