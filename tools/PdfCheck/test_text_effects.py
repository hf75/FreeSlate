"""Text matrices and rendering effects, ISO 32000-1/-2 sections 9.2 to 9.4."""
import unittest

import test_pdf as core
import test_validation as checks
import test_document as doc
import test_cid_maps as cid
import test_fonts as fonts
from test_text_dictionaries import details


def shape_program(body, modern):
    # The sample Type 1C maps B to a box 0.6 em wide, 0.7 em high, with
    # a left side bearing of 0.1 em and a horizontal advance of 0.8 em.
    return checks.base(body,{
        3:doc.page(b"/Resources << /Font << /F 5 0 R >> >>"),
        5:b"<< /Type /Font /Subtype /Type1 /BaseFont /Shapes /FirstChar 65 "
          b"/LastChar 66 /Widths [800 800] /FontDescriptor 6 0 R >>",
        6:details(b"Shapes")[:-2]+b"/FontFile3 7 0 R >>",
        7:core.stream(fonts.cff(),b"/Subtype /Type1C")
    },modern)


class TestTextEffects(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def test_fill_stroke_and_combined_text_use_their_own_colors(self):
        drawings = (b"4 w BT /F 40 Tf 10 5 Td (B) Tj "
                    b"1 0 0 rg 0 0 1 RG 30 0 Td 1 Tr (B) Tj "
                    b"30 0 Td 2 Tr (B) Tj ET "
                    b"BT 0 Tr .4 g 10 47 Td (B) Tj ET")
        for modern in (False,True):
            data = shape_program(drawings,modern)
            self.validate(data)
            self.render(data)
            pixels = self.rgb.getpixel
            self.assertEqual(pixels((20,70)),(0,0,0))
            self.assertEqual(pixels((43,70)),(0,0,255))
            self.assertEqual(pixels((55,70)),(255,255,255))
            self.assertEqual(pixels((73,70)),(0,0,255))
            self.assertEqual(pixels((80,70)),(255,0,0))
            self.assertEqual(pixels((20,30)),(102,102,102))

    def test_saved_text_matrices_and_line_origin_are_independent(self):
        # The first show advances Tm alone. An inner Td moves both
        # matrices, which must be restored independently by Q.
        content = (b"BT /F 10 Tf 12 TL 1 0 0 1 16 70 Tm (B) Tj "
                   b"q 50 Tz 40 -10 Td [(B) 200 (B)] TJ Q "
                   b"(B) Tj T* (B) Tj ET")
        for modern in (False,True):
            pdf = shape_program(content,modern)
            # Table 51 of PDF 1.7 classifies q and Q as special graphics
            # state. Only Table 50 of PDF 2.0 admits them inside BT/ET.
            if modern:
                self.validate(pdf)
            else:
                self.validate(pdf,"content.text.specialState")
            self.render(pdf)
            coords = [(g["X"],g["Y"]) for g in self.page["Glyphs"]]
            self.assertEqual(coords,[(16,20),(56,30),(59,30),(24,20),(16,32)])

    def test_text_transform_applies_percentage_once_including_tj(self):
        for modern in (False,True):
            for percent in (25,100,150,-50):
                content = b"BT /F 10 Tf 1.5 Tc %d Tz 50 40 Td [(B) 250 (B) -50 (B)] TJ ET" % percent
                data = shape_program(content,modern)
                self.render(data)
                actual = [g["X"] for g in self.page["Glyphs"]]
                self.assertEqual(actual,[50,50+7*percent/100,50+17*percent/100])
                self.validate(data)

    def test_literal_escaping_precedes_multibyte_decode(self):
        mapping = (b"1 begincodespacerange <8100> <81ff> endcodespacerange "
                   b"5 begincidchar <8128> 1 <8129> 2 <815c> 1 <810d> 2 <810a> 1 endcidchar")
        unescaped = b"<81288129815c810d810a>"
        escaped = b"(\\201\\(\\201\\)\\201\\\\\\201\\r\\201\\n)"
        continued = b"(\x81\\\r\n\\050\x81\\051\x81\\134\x81\\015\x81\r\n)"
        for modern in (False,True):
            for sequence in (unescaped,escaped,continued):
                body = b"BT /F 10 Tf 10 40 Td " + sequence + b" Tj ET"
                data = cid.embedded((1,1),(2,2),enc=b"10 0 R",data=body,extra={10:cid.cmap(mapping)},modern=modern)
                self.assertEqual(cid.TestCidMaps.ids(self,data),[1,2,1,2,1],sequence)
                self.validate(data)

    def test_text_clip_combines_glyphs_only_when_the_text_object_ends(self):
        content = (b"q BT /F 40 Tf 7 Tr 10 20 Td (B) Tj 60 0 Td (B) Tj ET "
                   +core.RED+b" Q 0 0 1 rg 50 10 10 60 re f")
        for modern in (False,True):
            data = shape_program(content,modern)
            self.validate(data)
            self.render(data)
            self.assertEqual([self.rgb.getpixel((x,55)) for x in (4,20,45,54,67,86,109)],
                             [(255,255,255),(255,0,0),(255,255,255),(0,0,255),
                              (255,255,255),(255,0,0),(255,255,255)])
