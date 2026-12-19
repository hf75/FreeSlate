"""ISO 32000, chapter 9. Text state and unused font dictionaries."""
import unittest

import test_pdf as core
import test_document as doc
import test_type_extra as shapes
import test_validation as checks


def font(body, modern, extra=None):
    page = doc.page(b"/Resources << /Font << /F 5 0 R >> >>")
    return checks.base(b"q Q", {3: page, 5: b"<< /Type /Font " + body + b" >>", **(extra or {})}, modern)


SIMPLE = b"/Subtype /Type1 /BaseFont /Helvetica "
CID = b"/Subtype /Type0 /BaseFont /Sample /Encoding /Identity-V /DescendantFonts [6 0 R]"
CHILD = (b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Sample /CIDToGIDMap /Identity "
         b"/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> ")


def details(name=b"Helvetica"):
    return (b"<< /Type /FontDescriptor /FontName /"+name+b" /Flags 32 /ItalicAngle 0 "
            b"/FontBBox [0 -200 800 720] /Ascent 720 /Descent -200 /CapHeight 700 /StemV 70 >>")


class TestTextDictionaries(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def test_text_knockout_scope_and_other_state(self):
        for modern in (False, True):
            page = doc.page(b"/Resources << /ExtGState << /G << /ca .5 /TK false >> >> "
                            b"/Font << /F << /Type /Font /Subtype /Type1 /BaseFont /Helvetica "
                            b"/FirstChar 72 /LastChar 72 /Widths [722] /FontDescriptor 5 0 R >> >> >>")
            def drawing(prefix):
                return checks.base(prefix + b" /F 70 Tf 1 0 0 rg 1 0 0 1 45 20 Tm (H) Tj "
                                   b"0 0 1 rg 1 0 0 1 45 20 Tm (H) Tj ET", {3:page,5:details()}, modern)
            # Other state (/ca) is effective in both positions. A late /TK
            # must leave the entire object at its initial knockout setting.
            for prefix, expected in ((b"BT /G gs", (127.5, 127.5, 255)), (b"/G gs BT", (127.5, 63.75, 191.25))):
                actual = self.render(drawing(prefix))
                for channel, reference in zip(actual, expected):
                    self.assertAlmostEqual(channel, reference, delta=1)
            data = checks.base(b"BT /G gs ET", {3:page,5:details()}, modern)
            self.validate(data, *([] if modern else ["content.text.knockout"]))
            self.validate(checks.base(b"/G gs BT ET", {3:page,5:details()}, modern))

    def test_text_spacing_scale_leading_rise_and_quotes(self):
        self.render(shapes.boxes(b"BT /F 10 Tf 50 Tz 2 Tc 9 TL 4 Ts 10 70 Td "
                                 b"[(B) 100 (B)] TJ (B) ' 3 4 (B) \" (B) Tj ET"))
        positions = [(g["X"], g["Y"]) for g in self.page["Glyphs"]]
        self.assertEqual(positions, [(10, 16), (14.5, 16), (10, 25), (10, 34), (16, 34)])

    def test_text_state_persists_but_position_resets(self):
        self.render(shapes.boxes(b"BT /F 10 Tf 2 Tc 3 Ts 2 0 0 1 25 40 Tm (BB) Tj ET BT (BB) Tj ET"))
        self.assertEqual([(g["X"], g["Y"]) for g in self.page["Glyphs"]],
                         [(25, 47), (45, 47), (0, 87), (10, 87)])

    def test_word_spacing_applies_to_single_byte_space(self):
        for tw in (0, 10):
            self.render(shapes.boxes(b"BT /F 10 Tf 50 Tz %d Tw 10 40 Td (B B) Tj ET" % tw))
            end = self.page["Glyphs"][-1]["X"]
            if tw == 0:
                baseline = end
            else:
                self.assertEqual(end - baseline, 5)

    def test_font_subtype_and_simple_width_intervals(self):
        for modern in (False, True):
            self.validate(font(SIMPLE + b"/FirstChar 65 /LastChar 66 /Widths [500 500.5] /FontDescriptor 6 0 R",
                               modern, {6:details()}))
            self.validate(font(b"/Subtype /Other", modern), "font.definition")
            for bad in (b"/FirstChar 1.0 /LastChar 1 /Widths [1]", b"/FirstChar 20 /LastChar 19 /Widths []",
                        b"/FirstChar 255 /LastChar 256 /Widths [1 2]", b"/FirstChar 1 /LastChar 2 /Widths [1]"):
                self.validate(font(SIMPLE + bad, modern), "font.widths")

    def test_type_three_dictionary_shapes(self):
        for modern in (False, True):
            body = shapes.TYPE3.removeprefix(b"<< /Type /Font ").removesuffix(b" >>")
            if modern:
                body = body.replace(b"/Encoding /MacRomanEncoding", b"/Encoding << /Differences [65 /A /B] >>")
            procs = {6: core.stream(shapes.COLOR), 7: core.stream(shapes.COLOR)}
            self.validate(font(body, modern, procs))
            self.validate(font(body.replace(b"/FontMatrix", b"/Other"), modern, procs), "font.type3")

    def test_cid_metrics_compact_and_explicit_runs(self):
        for modern in (False, True):
            def face(metrics):
                # Exercise W/W2 independently on a permitted external
                # TrueType collection. An identity CMap requires embedding.
                encoding = CID.replace(b"/Identity-V", b"/UniJIS-UTF16-V")
                child = CHILD.replace(b"/CIDToGIDMap /Identity ", b"").replace(b"(Identity)", b"(Japan1)")
                return font(encoding, modern, {6: child + metrics + b" /FontDescriptor 7 0 R >>",7:details(b"Sample")})
            self.validate(face(b"/DW2 [880 -1000] /W [1 [240 320] 10 16 450] "
                               b"/W2 [1 [-500 1 2 -600 1 2] 10 16 -720 320 880]"))
            self.validate(face(b"/DW2 [-1000] /DW (500)"), "font.defaults")
            for bad in (b"/W [65535 [1 2]]", b"/W [6 5 7]", b"/W [6.0 7 8]", b"/W2 [1 [2 3]]",
                        b"/W2 [1 2 -500 30]", b"/W2 [1 2 -500 30 /X]"):
                self.validate(face(bad), "font.metrics")

    def test_composite_font_descendant_and_maps(self):
        for modern in (False, True):
            self.validate(font(CID.replace(b"[6 0 R]", b"[]"), modern), "font.descendant")
            self.validate(font(CID.replace(b"/Identity-V", b"42"), modern,
                               {6: CHILD.replace(b"/Identity ", b"/Other ") + b">>"}), "font.cmap", "font.gid")
            self.validate(font(SIMPLE + b"/ToUnicode (text)", modern), "font.unicode")

    def test_descriptor_program_exclusivity_and_integer_flags(self):
        for modern in (False, True):
            descriptor = b"<< /Type /FontDescriptor /Flags 4.0 /FontFile 7 0 R /FontFile2 42 >>"
            self.validate(font(SIMPLE + b"/FontDescriptor 6 0 R", modern,
                               {6: descriptor, 7: core.stream(b"")}), "font.flags", "font.programs", "font.program")
