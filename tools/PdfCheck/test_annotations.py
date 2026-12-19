"""Static annotation, form and soft mask rendering. Run after building PdfCheck."""

import unittest

import test_pdf as fixtures
from test_pdf import CATALOG, PAGE, pdf, stream


def annotations(*items, more=None, acro=b"", page=b"", content=b""):
    refs = b" ".join(b"%d 0 R" % n for n in range(5, 5 + len(items)))
    objects = {3: PAGE[:-2] + b"/Annots [" + refs + b"] " + page + b" >>"}
    if acro:
        objects[1] = CATALOG[:-2] + b"/AcroForm << " + acro + b" >> >>"
    objects.update({i: b"<< /Type /Annot " + item + b" >>" for i, item in enumerate(items, 5)})
    objects.update(more or {})
    return pdf(content, objects)


def soft_mask(subtype, mask, extra=b"", content=b"/M gs 1 0 0 rg 0 0 120 90 re f"):
    page = PAGE[:-2] + (b"/Resources << /ExtGState << /M << /SMask << /S /" + subtype +
                       b" /G 5 0 R " + extra + b" >> >> /Clear << /SMask /None >> >> >> >>")
    form = stream(mask, b"/Subtype /Form /BBox [0 0 100 90] /Group << /S /Transparency /CS /DeviceRGB >>")
    return pdf(content, {3: page, 5: form})


class TestAnnotations(unittest.TestCase):
    setUp = fixtures.TestImport.setUp
    render = fixtures.TestImport.render

    def near(self, point, expected, tolerance=2):
        actual = self.rgb.getpixel(point)
        self.assertLessEqual(max(abs(a - b) for a, b in zip(actual, expected)), tolerance, (point, actual, expected))

    def test_mask_luminosity_backdrop_transfer_and_clear(self):
        data = soft_mask(b"Luminosity", b"0.5 g 30 0 30 90 re f",
                         b"/BC [0.75 0.75 0.75] /TR << /FunctionType 2 /Domain [0 1] /N 2 >>",
                         b"/M gs 1 0 0 rg 0 0 120 90 re f /Clear gs 0 0 1 rg 0 0 10 90 re f")
        self.render(data, export=True)
        self.near((5, 40), (0, 0, 255))
        self.near((20, 40), (255, 112, 112))
        self.near((40, 40), (255, 191, 191))
        self.near((115, 40), (255, 112, 112))
        self.assertIn("<feFuncA", self.html)
        self.assertIn("<feColorMatrix", self.html)
        self.assertNotIn("Mask transfer/backdrop approximated", self.info["Warnings"])

    def test_mask_alpha_ignores_backdrop_inverts_empty_area(self):
        data = soft_mask(b"Alpha", b"0 g 0 0 50 90 re f",
                         b"/BC [1 1 1] /TR << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1] /C1 [0] >>")
        self.render(data)
        self.near((20, 40), (255, 255, 255))
        self.near((110, 40), (255, 0, 0))
        self.assertNotIn("<feColorMatrix", self.html)

    def test_mask_rgb_weights_and_reused_definition(self):
        data = soft_mask(b"Luminosity", b"1 0 0 rg 0 0 35 90 re f 0 1 0 rg 35 0 35 90 re f",
                         b"/BC [0 0 1] /TR /Identity",
                         b"/M gs 0 g 0 0 120 45 re f 0 45 120 45 re f")
        self.render(data)
        self.near((15, 20), (178, 178, 178))
        self.near((50, 60), (105, 105, 105))
        self.near((85, 20), (227, 227, 227))
        self.assertEqual(self.html.count("<mask "), 1)
        self.assertEqual(self.html.count(' mask="url('), 2)

    def test_button_appearance_state_and_form_matrix(self):
        data = annotations(b"/Subtype /Widget /Rect [20 10 100 80] /Parent 6 0 R /AS /Yes /AP << /N << /Yes 7 0 R /Off 8 0 R >> >>",
                           acro=b"/Fields [6 0 R]",
                           more={6: b"<< /T (accept) /FT /Btn /V /Yes /Kids [5 0 R] >>",
                                 7: stream(b"0 1 0 rg 1 2 5 10 re f",
                                           b"/Subtype /Form /BBox [1 2 11 12] /Matrix [0 1 -1 0 15 -3]"),
                                 8: stream(b"1 0 0 rg 0 0 1 1 re f", b"/Subtype /Form /BBox [0 0 1 1]")})
        self.render(data)
        self.near((70, 60), (0, 255, 0))
        self.near((70, 30), (255, 255, 255))
        self.assertEqual(self.page["Annotations"][0]["Value"], "Yes")

    def test_inheritance_unicode_alignment_and_stale_appearance(self):
        data = annotations(b"/Subtype /Widget /Rect [5 20 115 70] /Parent 6 0 R /AP << /N 8 0 R >> "
                           b"/MK << /BG [1 1 0] /BC [0 0 1] >> /BS << /W 4 >>",
                           acro=b"/Fields [7 0 R] /NeedAppearances true /Q 2 /DA (/F 12 Tf 1 0 0 rg) "
                                b"/DR << /Font << /F 9 0 R >> >>",
                           more={6: b"<< /Parent 7 0 R /T (name) /V <feff004103a9> /Kids [5 0 R] >>",
                                 7: b"<< /T (person) /FT /Tx /Kids [6 0 R] >>",
                                 8: stream(b"0 g 0 0 1 1 re f", b"/Subtype /Form /BBox [0 0 1 1]"),
                                 9: b"<< /Subtype /Type1 /BaseFont /Courier >>"})
        self.render(data)
        self.assertEqual(self.page["Text"], "A\u03a9")
        self.assertEqual(self.page["Annotations"][0]["Field"], "person.name")
        self.assertGreater(self.page["Glyphs"][0]["X"], 80)
        self.assertGreater(self.page["Glyphs"][1]["Id"], 0)
        self.assertIn('fill="#FF0000"', self.html)
        self.near((10, 50), (255, 255, 0))
        self.near((7, 50), (0, 0, 255))

    def test_password_has_no_value_or_plaintext(self):
        self.render(annotations(b"/Subtype /Widget /Rect [0 0 110 30] /FT /Tx /T (pin) /V (secret) /Ff 8192 "
                                b"/RV (<body><p>secret</p></body>)"))
        self.assertIsNone(self.page["Annotations"][0]["Value"])
        self.assertEqual(self.page["Text"], "******")
        self.assertNotIn("secret", self.html)

    def test_rotated_widget_and_bounded_default_appearance(self):
        self.render(annotations(b"/Subtype /Widget /Rect [20 10 50 80] /FT /Tx /V (ABC) /MK << /R 90 >> "
                                b"/DA (/Helv 12 Tf 0 g 1 0 0 rg 0 0 120 90 re f)"))
        self.assertEqual(self.page["Text"], "ABC")
        a, b, c = self.page["Glyphs"]
        self.assertAlmostEqual(a["X"], c["X"])
        self.assertGreater(a["Y"], b["Y"])
        self.assertGreater(b["Y"], c["Y"])
        self.near((30, 20), (255, 255, 255))
        self.near((60, 70), (255, 255, 255))

    def test_comb_and_multiline(self):
        self.render(annotations(b"/Subtype /Widget /Rect [10 50 110 85] /FT /Tx /V (AAAA) /Ff 16777216 /MaxLen 4 "
                                b"/DA (/Helv 14 Tf 0 g) /MK << /BC [0] >>",
                                b"/Subtype /Widget /Rect [10 5 110 45] /FT /Tx /V (Top\\rBottom) /Ff 4096 /DA (/Helv 10 Tf 0 g)"))
        glyphs = self.page["Glyphs"]
        for i in range(3):
            self.assertAlmostEqual(glyphs[i + 1]["X"] - glyphs[i]["X"], 25)
        self.assertGreater(glyphs[7]["Y"], glyphs[4]["Y"] + 8)
        self.assertEqual(self.page["Text"].splitlines(), ["AAAA", "Top", "Bottom"])

    def test_choice_display_export_pairs_and_list_selection(self):
        self.render(annotations(b"/Subtype /Widget /Rect [0 60 120 85] /FT /Ch /Ff 131072 /V (F) /Opt [[(F)(France)] (UK)]",
                                b"/Subtype /Widget /Rect [0 10 120 55] /FT /Ch /Ff 2097152 /V [(B) (D)] /I [1 3] "
                                b"/TI 1 /Opt [(A) (B) (C) (D)] /DA (/Helv 10 Tf 0 g)"))
        self.assertEqual(self.page["Text"].splitlines(), ["France", "B", "C", "D"])
        self.near((90, 40), (0, 51, 153))
        self.near((90, 53), (255, 255, 255))
        self.near((90, 65), (0, 51, 153))

    def test_button_mark_radio_and_pushbutton(self):
        self.render(annotations(b"/Subtype /Widget /Rect [5 55 35 85] /FT /Btn /V /Yes /MK << /CA (8) /BC [0] >>",
                                b"/Subtype /Widget /Rect [45 55 75 85] /FT /Btn /Ff 32768 /AS /On /MK << /BC [0] >>",
                                b"/Subtype /Widget /Rect [85 55 115 85] /FT /Btn /Ff 32768 /AS /Off /MK << /BC [0] >>",
                                b"/Subtype /Widget /Rect [20 5 100 40] /FT /Btn /Ff 65536 /MK << /CA (OK) /BG [0 1 0] >>"))
        self.near((20, 20), (0, 0, 0))
        self.near((60, 20), (0, 0, 0))
        self.near((100, 20), (255, 255, 255))
        self.near((22, 60), (0, 255, 0))
        self.assertEqual(self.page["Text"], "OK")

    def test_rich_text_markup_and_safe_failure(self):
        self.render(annotations(b"/Subtype /FreeText /Rect [5 45 115 85] /Contents (fallback) /RC 7 0 R "
                                b"/DA (/Helv 10 Tf 0 g) /BS << /W 0 >>",
                                b"/Subtype /Widget /FT /Tx /Ff 33554432 /Rect [5 5 115 40] /V (safe) "
                                b"/RV (<!DOCTYPE a [<!ENTITY x SYSTEM 'file:///bad'>]><body>&x;</body>)",
                                more={7: stream(b'<body><p><span style="color:#123456;font-size:10pt">Rich</span></p>'
                                                b'<p><b>Text</b></p></body>')}))
        self.assertEqual(self.page["Text"].splitlines(), ["Rich", "Text", "safe"])
        self.assertIn('fill="#123456"', self.html)
        self.assertNotIn("file:", self.html)
        self.assertIn("Malformed rich text; using plain text", self.info["Warnings"])

    def test_rich_text_unicode_stream_ignores_script(self):
        rich = '<body><script>hidden</script><p style="color:#203040">Hello \u03a9</p></body>'
        self.render(annotations(b"/Subtype /Widget /Rect [0 10 120 70] /FT /Tx /Ff 33554432 /V (fallback) "
                                b"/DA (/Helv 12 Tf) /RV 6 0 R",
                                more={6: stream(b"\xfe\xff" + rich.encode("utf-16be"))}))
        self.assertEqual(self.page["Text"], "Hello \u03a9")
        self.assertIn('fill="#203040"', self.html)

    def test_oriented_quad_orders_and_opacity(self):
        self.render(annotations(b"/Subtype /Highlight /Rect [10 5 110 85] /C [1 0 0] /CA 0.5 "
                                b"/QuadPoints [10 85 60 60 10 65 60 40 65 30 110 5 110 25 65 50]"))
        self.near((20, 20), (255, 127, 127))
        self.near((55, 10), (255, 255, 255))
        self.near((95, 65), (255, 127, 127))
        self.near((106, 45), (255, 255, 255))
        self.assertIn("mix-blend-mode:multiply", self.html)

    def test_shapes_line_width_and_hidden_annotation(self):
        self.render(annotations(b"/Subtype /Circle /Rect [5 45 45 85] /IC [1 0 0] /C [0] /BS << /W 2 >>",
                                b"/Subtype /Polygon /Rect [55 45 105 85] /Vertices [55 45 80 85 105 45] /IC [0 1 0] /CA .5",
                                b"/Subtype /Line /Rect [5 5 115 35] /L [15 20 105 20] /LE [/Circle /ClosedArrow] "
                                b"/C [0 0 1] /IC [0 0 1] /BS << /W 3 >>",
                                b"/Subtype /Square /Rect [0 0 120 90] /F 32 /IC [0]"))
        self.near((25, 25), (255, 0, 0))
        self.near((6, 6), (255, 255, 255))
        self.near((80, 35), (127, 255, 127))
        self.near((60, 70), (0, 0, 255))
        self.near((15, 75), (0, 0, 255))
        self.near((94, 73), (0, 0, 255))

    def test_no_rotate_appearance_and_safe_link_quad(self):
        self.render(annotations(b"/Subtype /Link /Rect [10 10 50 30] /F 16 /AP << /N 6 0 R >> "
                                b"/QuadPoints [10 10 30 10 30 30 10 30] /A << /S /URI /URI (https://example.org/) >>",
                                more={6: stream(b"0 1 0 rg 0 0 1 1 re f", b"/Subtype /Form /BBox [0 0 1 1]")},
                                page=b"/Rotate 90"))
        self.near((61, 20), (0, 255, 0))
        self.near((20, 45), (255, 255, 255))
        self.assertIn('href="https://example.org/"', self.html)
        self.assertIn("M10 10L30 10L30 30L10 30Z", self.html)


if __name__ == "__main__":
    unittest.main()
