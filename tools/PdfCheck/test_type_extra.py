"""Font programs, text-space transforms, clipping and undefined codes, ISO 32000-1, §9."""
import struct
import unittest

import test_fonts as fonts
from test_pdf import PAGE, pdf, stream


WHITE, BLACK = (255, 255, 255), (0, 0, 0)
RED, GREEN, BLUE = (255, 0, 0), (0, 255, 0), (0, 0, 255)
TYPE3 = (b"<< /Type /Font /Subtype /Type3 /Name /Shapes /FirstChar 65 /LastChar 66 /Widths [80 80] "
         b"/FontMatrix [.01 0 0 .01 0 0] /FontBBox [0 0 80 70] /Encoding /MacRomanEncoding "
         b"/CharProcs << /A 6 0 R /B 7 0 R >> >>")
COLOR = b"80 0 d0 1 0 0 rg 10 0 60 70 re f"
STENCIL = b"80 0 0 0 80 70 d1"


def fixture(content, font, extra):
    page = PAGE[:-2] + b" /Resources << /Font << /F 5 0 R >> >> >>"
    return pdf(content, {3: page, 5: font, **extra})


def type3(content, a=COLOR, b=STENCIL + b" 10 0 60 70 re f", font=TYPE3, extra=None):
    return fixture(content, font, {6: stream(a), 7: stream(b), **(extra or {})})


def boxes(content):
    # B is a rectangle at x=0.1..0.7, y=0..0.7 in em, with an advance of 0.8.
    font = (b"<< /Type /Font /Subtype /Type1 /BaseFont /Shapes /FirstChar 65 /LastChar 66 "
            b"/Widths [800 800] /FontDescriptor 6 0 R >>")
    return fixture(content, font, {6: b"<< /Type /FontDescriptor /FontFile3 7 0 R >>",
                                   7: stream(fonts.cff(), b"/Subtype /Type1C")})


def truetype_map(*entries):
    """Repoint the first table directory entry of the three-glyph test font."""
    data = bytearray(fonts.truetype())
    directory = struct.pack(">HH", 0, len(entries))
    payload = b""
    for platform, encoding, block in entries:
        directory += struct.pack(">HHI", platform, encoding, 4 + 8 * len(entries) + len(payload))
        payload += block
    table = directory + payload
    assert data[12:16] == b"cmap"
    struct.pack_into(">II", data, 20, len(data), len(table))
    return bytes(data) + table


class ExtraTypeTests(unittest.TestCase):
    render = fonts.FontTests.render

    def test_invisible_glyph_advances_and_stencil_inherits_color(self):
        data = type3(b"0 1 0 rg BT /F 40 Tf 5 20 Td 3 Tr (A) Tj 0 Tr (BA) Tj ET 1 1 8 8 re f",
                     b=STENCIL + b" 0 0 1 rg /Fade gs 10 0 60 70 re f",
                     font=TYPE3[:-2] + b" /Resources << /ExtGState << /Fade << /ca 0 >> >> >> >>")
        self.assertEqual(self.render(data), "ABA")
        self.assertEqual([g["X"] for g in self.page["Glyphs"]], [5, 37, 69])
        for x, color in [(20, WHITE), (50, GREEN), (80, RED)]:
            self.assertEqual(self.pixels.getpixel((x, 55)), color)
        self.assertEqual(self.pixels.getpixel((5, 85)), GREEN)
        self.assertFalse(self.info["Warnings"])

    def test_type3_ignores_path_modes(self):
        # 9.3.6. Type 3 CharProcs define their own painting operators and
        # contribute no outlines to the text clipping path.
        data = type3(b"BT /F 40 Tf 5 20 Td 1 Tr (A) Tj 7 Tr (A) Tj ET 0 0 1 rg 0 0 10 10 re f")
        self.assertEqual(self.render(data), "AA")
        self.assertEqual(self.pixels.getpixel((20, 55)), RED)
        self.assertEqual(self.pixels.getpixel((50, 55)), RED)
        self.assertEqual(self.pixels.getpixel((5, 85)), BLUE)

    def test_type3_widths_and_program_fallback(self):
        font = TYPE3.replace(b"[80 80]", b"[60]")
        data = type3(b"BT /F 40 Tf 5 20 Td (ABCA) Tj ET", font=font)
        self.assertEqual(self.render(data), "ABCA")
        self.assertEqual([g["X"] for g in self.page["Glyphs"]], [5, 29, 61, 61])
        self.render(type3(b"BT /F 40 Tf 5 20 Td (AA) Tj ET", font=TYPE3.replace(b"[80 80]", b"[]")))
        self.assertEqual(self.page["Glyphs"][1]["X"], 37)

    def test_type3_nested_text_is_artwork(self):
        data = type3(b"BT /F 50 Tf 10 12 Td (AA) Tj ET",
                     a=b"80 0 d0 BT /Inner 75 Tf 10 0 Td (B) Tj ET",
                     font=TYPE3[:-2] + b" /Resources << /Font << /Inner 8 0 R >> >> >>",
                     extra={8: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"})
        self.assertEqual(self.render(data), "AA")
        self.assertEqual(len(self.page["Glyphs"]), 2)
        self.assertLess(self.pixels.getextrema()[0][0], 10)

    def test_type3_stencil_rejects_color_images_but_accepts_masks(self):
        data = type3(b"0 1 0 rg BT /F 50 Tf 10 12 Td (B) Tj ET",
                     b=STENCIL + b" 30 0 0 30 5 0 cm BI /W 1 /H 1 /BPC 8 /CS /RGB ID \xff\x00\x00 EI "
                     b"1 0 0 1 1 0 cm BI /W 1 /H 1 /IM true /BPC 1 ID \x00 EI")
        self.render(data)
        self.assertEqual(self.pixels.getpixel((20, 70)), WHITE)
        self.assertEqual(self.pixels.getpixel((35, 70)), GREEN)

    def test_rotated_line_extraction_ignores_rise(self):
        data = boxes(b"BT /F 20 Tf 0 1 -1 0 40 10 Tm 80 Tz (A) Tj 24 Ts (B) Tj "
                     b"0 Ts 25 TL (A) ' (B) Tj ET")
        self.assertEqual(self.render(data).splitlines(), ["\u03a9B", "\u03a9B"])
        glyphs = self.page["Glyphs"]
        self.assertEqual([g["X"] for g in glyphs], [40, 16, 65, 65])
        self.assertAlmostEqual(glyphs[1]["Y"], 67.2)

    def test_vertical_metrics_and_tj(self):
        font = (b"<< /Type /Font /Subtype /Type0 /BaseFont /Shapes /Encoding /Identity-V "
                b"/DescendantFonts [6 0 R] /ToUnicode 9 0 R >>")
        descendant = (b"<< /Type /Font /Subtype /CIDFontType0 /BaseFont /Shapes /DW 800 /FontDescriptor 7 0 R "
                      b"/W2 [42 [-900 400 880] 300 300 -1000 500 800] >>")
        data = fixture(b"BT /F 20 Tf 80 Tz 2 Tc 50 80 Td [<002a> 100 <012c>] TJ "
                       b"-30 0 Td <002a012c> Tj ET", font, {
                           6: descendant, 7: b"<< /Type /FontDescriptor /FontFile3 8 0 R >>",
                           8: stream(fonts.cff(True), b"/Subtype /CIDFontType0C"),
                           9: stream(b"2 beginbfchar <002a> <0041> <012c> <0042> endbfchar")})
        self.assertEqual(self.render(data).splitlines(), ["AB", "AB"])
        for g, x, y in zip(self.page["Glyphs"], [43.6, 42, 13.6, 12], [27.6, 44, 27.6, 42]):
            self.assertAlmostEqual(g["X"], x)
            self.assertAlmostEqual(g["Y"], y)

    def test_clip_accumulates_until_et_and_restores_at_q(self):
        data = boxes(b"q BT /F 40 Tf 5 20 Td 7 Tr (B) Tj (B) Tj ET "
                     b"0 0 1 rg 0 0 120 90 re f Q 1 0 0 rg 95 5 10 10 re f")
        self.assertEqual(self.render(data), "BB")
        for x, color in [(4, WHITE), (20, BLUE), (37, WHITE), (50, BLUE), (75, WHITE)]:
            self.assertEqual(self.pixels.getpixel((x, 55)), color)
        self.assertEqual(self.pixels.getpixel((100, 80)), RED)

    def test_only_spaces_clip_to_empty(self):
        font = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
        data = fixture(b"BT /F 40 Tf 5 20 Td 7 Tr ( ) Tj ET 0 0 120 90 re f", font, {})
        self.assertEqual(self.render(data), " ")
        self.assertEqual(self.pixels.getpixel((50, 50)), WHITE)

    def test_fill_clip_preserves_the_hole_between_glyphs(self):
        data = boxes(b"1 0 0 rg BT /F 40 Tf 5 20 Td 4 Tr (BB) Tj ET "
                     b"0 1 0 rg 0 40 120 50 re f")
        self.assertEqual(self.render(data), "BB")
        for x, y, color in [(20, 45, GREEN), (20, 55, RED), (37, 45, WHITE), (50, 45, GREEN)]:
            self.assertEqual(self.pixels.getpixel((x, y)), color)

    def test_stroke_width_in_user_space(self):
        for mode, fill in [(1, WHITE), (2, RED), (5, WHITE), (6, RED)]:
            with self.subTest(mode=mode):
                data = boxes(b"4 w 1 0 0 rg BT /F 40 Tf 150 Tz 2 0 0 1 10 10 Tm %d Tr (B) Tj ET" % mode)
                self.assertEqual(self.render(data), "B")
                for x, y, color in [(18, 62, WHITE), (21, 62, BLACK), (25, 62, fill),
                                    (50, 51, BLACK), (50, 55, fill), (97, 60, WHITE)]:
                    self.assertEqual(self.pixels.getpixel((x, y)), color, (x, y))

    def test_uniform_text_matrix_does_not_scale_the_pen(self):
        self.render(boxes(b"4 w BT /F 20 Tf 2 0 0 2 10 10 Tm 1 Tr (B) Tj ET"))
        for x, color in [(11, WHITE), (13, BLACK), (15, BLACK), (17, WHITE)]:
            self.assertEqual(self.pixels.getpixel((x, 65)), color)

    def test_undefined_cid_substitution_and_invalid_prefix(self):
        codes = (b"3 begincodespacerange <00> <7f> <8100> <817f> <820000> <827f7f> endcodespacerange "
                 b"3 begincidchar <41> 42 <42> 207 <8101> 300 endcidchar "
                 b"1 beginnotdefrange <42> <44> 300 endnotdefrange 1 beginnotdefchar <45> 42 endnotdefchar")
        data = fonts.composite(b"10 0 R", b"<4142434445ff4181ff418101>", {10: stream(codes)})
        self.render(data)
        self.assertEqual([g["Id"] for g in self.page["Glyphs"]], [1, 2, 2, 2, 1, 0, 1, 0, 1, 2])

    def test_symbolic_truetype_chooses_symbol_over_unicode(self):
        font = (b"<< /Type /Font /Subtype /TrueType /BaseFont /Shapes "
                b"/FontDescriptor 6 0 R /Encoding /WinAnsiEncoding >>")
        for high in [0x00, 0xf0, 0xf1, 0xf2]:
            with self.subTest(high=high):
                symbol = struct.pack(">7H", 6, 14, 0, (high << 8) | 65, 2, 2, 1)
                unicode = struct.pack(">7H", 6, 14, 0, 65, 2, 1, 2)
                sfnt = truetype_map((3, 0, symbol), (3, 1, unicode))
                data = fixture(b"BT /F 20 Tf (AB) Tj ET", font, {
                    6: b"<< /Type /FontDescriptor /Flags 4 /FontFile2 7 0 R >>", 7: stream(sfnt)})
                self.render(data)
                self.assertEqual([g["Id"] for g in self.page["Glyphs"]], [2, 1])

    def test_macintosh_truetype_uses_roman_glyph_names(self):
        font = (b"<< /Type /Font /Subtype /TrueType /BaseFont /Shapes "
                b"/FontDescriptor 6 0 R /Encoding /WinAnsiEncoding >>")
        glyphs = bytearray(256)
        glyphs[219], glyphs[128] = 2, 1  # Euro, Adieresis
        sfnt = truetype_map((1, 0, struct.pack(">3H", 0, 262, 0) + glyphs))
        data = fixture(b"BT /F 20 Tf <80c4> Tj ET", font, {
            6: b"<< /Type /FontDescriptor /Flags 32 /FontFile2 7 0 R >>", 7: stream(sfnt)})
        self.assertEqual(self.render(data), "\u20ac\u00c4")
        self.assertEqual([g["Id"] for g in self.page["Glyphs"]], [2, 1])

    def test_reverse_mapping_trimmed_and_constant_maps(self):
        font = (b"<< /Type /Font /Subtype /Type0 /BaseFont /Shapes /Encoding /Identity-H "
                b"/DescendantFonts [6 0 R] >>")
        for table, expected in [(struct.pack(">7H", 6, 14, 0, 65, 2, 1, 2), "AB"),
                                (struct.pack(">HHIIIIHH", 10, 0, 24, 0, 0x1f642, 2, 1, 2), "\U0001f642\U0001f643"),
                                (struct.pack(">HH9I", 13, 0, 40, 0, 2, 65, 66, 1, 67, 68, 2), "AC")]:
            with self.subTest(expected=expected):
                data = fixture(b"BT /F 20 Tf <00010002> Tj ET", font, {
                    6: b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Shapes /FontDescriptor 7 0 R >>",
                    7: b"<< /Type /FontDescriptor /FontFile2 8 0 R >>", 8: stream(truetype_map((0, 4, table)))})
                self.assertEqual(self.render(data), expected)


if __name__ == "__main__":
    unittest.main()
