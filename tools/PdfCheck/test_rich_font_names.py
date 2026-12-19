"""CSS2 family lists and face selection for 1.7 rich text and the 2.0 compatibility reader."""
import unittest

import test_pdf as core
from test_field_rich import BODY
from test_form_validation import WIDGET, form


def face(key, name, width, family, weight=400, flags=32):
    return (b"/" + key + b" << /Type /Font /Subtype /Type1 /BaseFont /" + name +
            b" /Encoding /WinAnsiEncoding /FirstChar 87 /LastChar 87 /Widths [%d]" % width +
            b" /FontDescriptor << /Type /FontDescriptor /FontName /" + name +
            b" /FontFamily (" + family + b") /Flags %d /FontWeight %d" % (flags, weight) +
            b" /Ascent 750 /Descent -250 /FontBBox [0 -250 1000 750] /ItalicAngle 0"
            b" /CapHeight 700 /StemV 90 >> >> ")


FAMILY = b"Body, Text; X"
RESOURCES = (b"/DR << /Font << /F0 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> "
             + face(b"R1", b"Courier", 600, FAMILY, 700)
             + face(b"R2", b"Helvetica", 944, FAMILY)
             + face(b"R3", b"Courier-Oblique", 610, FAMILY, 400, 96)
             + face(b"R4", b"ABCDEZ+NarrowTest", 430, b"Other")
             + face(b"R5", b"Courier-Bold", 650, FAMILY, 400, 32 | (1 << 17))
             + b">> >> /DA (/F0 9 Tf 0 g) /NeedAppearances true")


def field(style, modern):
    body = BODY.replace("<p>A</p>", "<p>WW</p>")
    visible = WIDGET.replace(b"0 0 0 0", b"5 5 115 85")
    return form(b"/FT /Tx /Ff 33558528 /T (given) /V (WW) /RV 6 0 R /Kids [7 0 R] /DS <"
                + style.encode().hex().encode() + b">",
                {6: core.stream(body.encode()), 7: b"<< " + visible + b"/Parent 5 0 R >>"},
                defaults=RESOURCES, annots=b"[7 0 R]", modern=modern)


class TestRichFontNames(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def advance(self, style, expected, modern=False):
        self.render(field(style, modern))
        self.assertEqual(self.page["Text"], "WW")
        a, b = self.page["Glyphs"]
        self.assertAlmostEqual(b["X"] - a["X"], expected, places=3, msg=style)

    def test_rich_font_name_lists_and_escapes(self):
        for modern in (False, True):
            for value in ['"Body, Text; X"', "'body, TEXT; x'", r"Body\2c\20Text\3b\20X",
                          "MissingFace, /* family */ 'Body, Text; X'"]:
                self.advance("font-size:10pt;font-weight:bold;font-family:" + value + ",F0", 6, modern)
            self.advance("font:10pt MissingFace, NarrowTest, F0", 4.3, modern)
            self.advance("font:10pt 'monospace',F0", 9.44, modern)
            self.advance("font:10pt monospace,F0", 6, modern)

    def test_rich_font_descriptor_variant_selection(self):
        for options, advance in [("400", 9.44), ("500", 9.44), ("600", 6), ("900", 6),
                                 ("italic", 6.1), ("small-caps", 6.5)]:
            self.advance("font:" + options + " 10pt 'Body, Text; X'", advance)
        self.advance("font-size:10pt;font-family:R2; font-weight:bolder", 9.44)
        self.advance("font-size:10pt;font-family:'Body, Text; X';font-style:oblique;font-weight:700", 6.1)
