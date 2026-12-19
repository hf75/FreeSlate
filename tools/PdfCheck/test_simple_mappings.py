"""Separate the PDF glyph selection, extraction map and advance rules."""
import struct
import unittest

import test_fonts as fonts
from test_font_iso import bmp, remap_font, post2, tt
from test_type_extra import truetype_map
from test_mask_sources import version
from test_pdf import stream


def simple(binary,code=b"4142",flags=32,encoding=b"/WinAnsiEncoding",unicode=None):
    font = (b"<< /Type /Font /Subtype /TrueType /BaseFont /Fixture /FirstChar 65 /LastChar 66 /Widths [275 625] "
            b"/FontDescriptor 6 0 R "+(b"/Encoding "+encoding if encoding else b"")+
            (b" /ToUnicode 8 0 R" if unicode else b"")+b">>")
    extra = {6:b"<< /Type /FontDescriptor /Flags %d /FontFile2 7 0 R /MissingWidth 333 >>"%flags,
             7:stream(binary)}
    if unicode:
        extra[8] = stream(unicode)
    return fonts.document(font,b"<"+code+b">",extra,size=10)


def high_bytes(lead=0xF1):
    keys = [0]*256
    keys[lead] = 8
    # A and B have GIDs 1 and 2, the double byte counterparts 2 and 0.
    s = struct.pack(">256H",*keys)
    s += struct.pack(">4H",65,2,65535,10)
    s += struct.pack(">4H",65,2,1,6)
    s += struct.pack(">4H",2,3,1,65536-1)
    # The raw entry 65535 wraps to zero when the delta is +1.
    return struct.pack(">3H",2,len(s)+6,0)+s


def mixed_words():
    bits = bytearray(8192)
    bits[0] |= 0x40
    groups = struct.pack(">7I",2,65,65,2,0x1f642,0x1f642,1)
    return struct.pack(">HHII",8,0,len(bits)+len(groups)+12,0)+bits+groups


class TestSimpleMappings(unittest.TestCase):
    render = fonts.FontTests.render

    def ids(self,data):
        self.render(data)
        return [g["Id"] for g in self.page["Glyphs"]]

    def test_symbolic_ignores_differences_even_when_notdef(self):
        for high in (0,0xf0,0xf1,0xf2):
            symbol = bmp((high<<8)+65,2,1)
            font = truetype_map((3,0,symbol),(3,1,bmp(65,1,2)))
            data = simple(font,flags=4,encoding=b"<< /BaseEncoding /WinAnsiEncoding /Differences [65 /.notdef /A] >>")
            for modern in (False,True):
                self.assertEqual(self.ids(version(data,modern)),[2,1])
                self.assertEqual(self.page["Text"],"BA")

    def test_no_encoding_direct_macintosh_roman_and_unicode_override(self):
        data = truetype_map((1,0,bmp(65,2,1)),(3,1,bmp(65,1,2)))
        code = b"2 beginbfchar <41> <03A9> <42> <00780079> endbfchar"
        for flags in (4,32):
            self.assertEqual(self.ids(simple(data,encoding=None,flags=flags,unicode=code)),[2,1])
            self.assertEqual(self.page["Text"],"\u03a9xy")

    def test_standard_encoding_fills_missing_dictionary_slots(self):
        font = truetype_map((3,1,bmp(0x2020,2,1)))
        encoding = b"<< /BaseEncoding /MacRomanEncoding /Differences [179 /.notdef] >>"
        source = simple(font,b"B2B3",encoding=encoding)
        self.assertEqual(self.ids(source),[2,0])
        self.assertEqual(self.page["Text"],"\u2020")
        self.assertAlmostEqual(self.page["Glyphs"][1]["X"],13.33)

    def test_mac_roman_additions_and_currency_swap(self):
        roman = [173,176,178,179,182,183,184,185,186,189,195,197,198,215,219,240]
        names = b"/notequal /infinity /lessequal /greaterequal /partialdiff /summation /product /pi /integral /Omega /radical /approxequal /Delta /lozenge /Euro /apple"
        slot = bytearray(256)
        for i,k in enumerate(roman):
            slot[k] = 1+i%2
        font = truetype_map((1,0,struct.pack(">3H",0,262,0)+slot))
        self.assertEqual(self.ids(tt(font,b"65 "+names,b"<"+bytes(range(65,81)).hex().encode()+b">")),[1,2]*8)

    def test_mixed_high_byte_subheader_delta_and_lead_byte(self):
        high = high_bytes()
        font = truetype_map((3,1,high))
        self.assertEqual(self.ids(simple(font)),[1,2])
        font = truetype_map((3,0,high))
        self.assertEqual(self.ids(simple(font,flags=4)),[2,0])

    def test_mixed_word_map_and_supplementary_scalar(self):
        binary = truetype_map((0,4,mixed_words()),(3,0,bmp(0xF041,1,2)))
        self.assertEqual(self.ids(simple(binary,flags=4)),[1,2])
        self.assertEqual(self.page["Text"],"\U0001f642A")

    def test_extraction_does_not_replace_missing_embedded_glyph(self):
        binary = remap_font(truetype_map((3,1,bmp(65,1,2))),post=post2(0,36,37))
        data = simple(binary,b"414241",encoding=b"<< /BaseEncoding /WinAnsiEncoding /Differences [65 /NoSuchGlyph /B] >>",
                      unicode=b"2 beginbfchar <41> <0042> <42> <0041> endbfchar")
        self.assertEqual(self.ids(data),[0,2,0])
        self.assertEqual(self.page["Text"],"BAB")
        self.assertEqual([g["X"] for g in self.page["Glyphs"]],[10,12.75,19])

    def test_descriptor_selects_family_and_style_but_pdf_widths_win(self):
        def draw(name,flags,detail):
            font = (b"<< /Type /Font /Subtype /TrueType /BaseFont /"+name+
                    b" /Encoding /WinAnsiEncoding /FirstChar 65 /LastChar 66 /Widths [331 545] /FontDescriptor 6 0 R >>")
            desc = b"<< /Type /FontDescriptor /Flags %d "%flags+detail+b" >>"
            self.assertEqual(self.render(fonts.document(font,b"<414241>",{6:desc},size=32)),"ABA")
            glyphs = self.page["Glyphs"]
            self.assertAlmostEqual(glyphs[1]["X"],10+32*.331)
            self.assertAlmostEqual(glyphs[2]["X"],10+32*.876)
            return [g["Id"] for g in glyphs],self.pixels.tobytes()

        for alias,flags,options in [(b"Times-BoldItalic",34,b"/FontFamily (Times New Roman) /FontWeight 700 /ItalicAngle -12"),
                                    (b"Times-Italic",98,b""),(b"Courier-Bold",33,b"/FontWeight 700")]:
            expected = draw(alias,32,b"")
            self.assertEqual(draw(b"ABCDEF+UnreadableName",flags,options),expected,alias)

    def test_only_six_capital_letters_are_a_subset_prefix(self):
        data = fonts.document(b"<< /Type /Font /Subtype /Type1 /BaseFont /abc123+Unknown >>")
        self.render(data)
        self.assertTrue(any("abc123+Unknown" in w for w in self.info["Warnings"]))

    def test_production_names_and_invalid_surrogate_parts(self):
        mapping = (b"/Encoding << /Differences [65 /u1F642 /u1f642 /uniD800 /uni004103A9 /A_uniD800_B.alt "
                   b"/uni0041DC00 /uni00e1 /uni00E1 /u110000 /u10FFFF] >>")
        data = fonts.document(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica "+mapping+b" >>",
                              b"<4142434445464748494a>",size=10)
        self.render(data)
        self.assertEqual([g["Text"] for g in self.page["Glyphs"]],
            ["\U0001f642","","","A\u03a9","AB","","","\u00e1","","\U0010ffff"])


if __name__=="__main__":
    unittest.main()
