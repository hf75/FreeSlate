"""Annex Q. Follow actual text state and alternative annotation appearances."""
import unittest

import test_pdf as core
import test_page_transparency as q


class TestAnnexPrograms(unittest.TestCase):
    setUp = core.TestImport.setUp
    check = q.TestPageTransparency.check

    def test_annex_q_extgstate_type3_font_across_form_invocations(self):
        # The form uses the font inherited at each call. Only one caller
        # selects a Type 3 font. Only the unused glyph B contains transparency.
        fonts = (b"/ExtGState << /Ink << /Font [5 0 R 11] >> /Plain << /Font [8 0 R 11] >> >> "
                 b"/XObject << /Word 9 0 R >>")
        ink = (b"<< /Type /Font /Subtype /Type3 /CharProcs << /A 6 0 R /B 7 0 R >> "
               b"/FontBBox [0 0 500 500] /FontMatrix [.001 0 0 .001 0 0] "
               b"/FirstChar 65 /LastChar 66 /Widths [500 500] /Encoding << /Differences [65 /A /B] >> "
               b"/Resources << " + q.GS + b" >> >>")
        items = {5: ink, 6: core.stream(b"500 0 d0" + q.BOX), 7: core.stream(b"500 0 d0 /A gs" + q.BOX),
                 8: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
                 9: q.form(b"BT [(A)] TJ ET", b"/Resources << >>")}
        for content, expected in ((b"/Plain gs /Word Do /Ink gs /Word Do", True),
                                  (b"/Ink gs q /Plain gs /Word Do Q /Word Do", True),
                                  (b"/Plain gs q /Ink gs Q /Word Do", False),
                                  (b"/Plain gs /Word Do /Ink gs", False)):
            with self.subTest(content=content):
                self.check(q.program(content, fonts, items), expected)
        items[7] = items[6]
        self.check(q.program(b"/Plain gs /Word Do /Ink gs /Word Do", fonts, items), False)

    def test_annex_q_down_state_nested_image_soft_mask(self):
        stamp = (b"<< /Subtype /Stamp /Rect [0 0 90 60] /AS /Off "
                 b"/AP << /N << /Off 6 0 R >> /D << /Off 6 0 R /On 7 0 R >> >> >>")
        image = b"/Subtype /Image /Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceGray"
        items = {5: stamp, 6: q.form(q.BOX), 7: q.form(b"/I Do", b"/Resources << /XObject << /I 8 0 R >> >>"),
                 9: core.stream(b"\x80", image)}
        for mask, expected in ((b"", False), (b"/SMask /None", False), (b"/SMask 9 0 R", True)):
            with self.subTest(mask=mask):
                items[8] = core.stream(b"\xff", image + b" " + mask)
                self.check(q.program(q.BOX, objects=items, extra=b"/Annots [5 0 R]"), expected)
