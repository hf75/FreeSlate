"""Rich annotation and variable-field text, icon fit, popup and print geometry."""
import unittest

from PIL import Image
import test_pdf as core
from test_annotations import annotations
from test_appearance_iso import TestStoredAppearance as _Appearance, RED, BLUE, GREEN, WHITE


def rich(body, style=b"", widget=False):
    a = (b"/Subtype /Widget /FT /Tx /Ff 33558528 /V (fallback) /RV 6 0 R" if widget else
         b"/Subtype /FreeText /Contents (fallback) /RC 6 0 R")
    return annotations(a + b" /Rect [5 5 115 85] /DA (/Cour 10 Tf 0 g) /BS << /W 0 >> " + style,
                       more={6: core.stream(b'<body>' + body + b'</body>')})


def button(fit=b"", tp=1, box=b"0 0 20 10", matrix=b"", border=0):
    def icon(color):
        return core.stream(color + b" rg -2 -2 212 92 re f",
                           b"/Type /XObject /Subtype /Form /BBox [" + box + b"] " + matrix)
    return annotations(b"/Subtype /Widget /FT /Btn /Ff 65536 /T (button) /Rect [10 10 110 80] "
                       b"/DA (/Cour 10 Tf 0 g) /BS << /W %d >> /MK << /BC [0] /TP %d " % (border, tp) +
                       b"/CA (OK) /I 6 0 R /RI 7 0 R /IX 8 0 R /IF << " + fit + b" >> >>",
                       more={6: icon(b"1 0 0"), 7: icon(b"0 0 1"), 8: icon(b"0 1 0")})


def colorbox(im, color=RED):
    mask = Image.new("1", im.size)
    mask.putdata([int(im.getpixel((x, y)) == color) for y in range(im.height) for x in range(im.width)])
    return mask.getbbox()


class TestRichAppearance(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    mode = _Appearance.mode

    def positions(self):
        return [(round(g["X"], 2), round(g["Y"], 2)) for g in self.page["Glyphs"]]

    def test_rich_super_subscripts_restore_parent(self):
        for widget in [False, True]:
            self.render(rich(b'<p>A<sup>2</sup><sub>B</sub>C</p>', widget=widget))
            self.assertEqual(self.page["Text"], "A2BC")
            inset = 2 if widget else 0
            self.assertEqual(self.positions(), [(round(x+inset, 2), y) for x, y in
                [(5, 14), (11, 10.9), (14.96, 15.5), (18.92, 14)]])

    def test_rich_font_shorthand_margins_and_line_height(self):
        self.render(rich(b'<p style="font:italic 700 10pt/16pt Courier; margin:4pt 10pt 8pt;'
                         b'text-indent:6pt; color:rgb(24,56,120)">Hi<br/>Hi</p><p>C</p>'))
        self.assertEqual(self.positions(), [(21, 18), (27, 18), (15, 34), (21, 34), (5, 58)])
        self.assertEqual(self.html.count('fill="#183878"'), 4)
        self.assertIn('fill="#000000"', self.html)

    def test_rich_spacing_stretch_and_decoration(self):
        self.render(rich(b'<p style="font-family:Courier;letter-spacing:1pt;font-stretch:expanded;'
                         b'text-decoration:underline line-through;color:#334488">abc</p>'))
        self.assertEqual(self.positions(), [(5, 14), (13.75, 14), (22.5, 14)])
        self.assertEqual(self.html.count('fill="#334488"'), 9)

    def test_rich_tab_alignment_in_points(self):
        tab = b'<span style="xfa-tab-count:1"/>'
        self.render(rich(b'<p style="tab-stops:left 0.5in right 1in">' + tab + b'AA' + tab + b'B</p>'))
        self.assertEqual(self.positions(), [(41, 14), (47, 14), (71, 14)])
        self.render(rich(b'<p style="tab-stops:decimal 0.75in">' + tab + b'23.6</p>'))
        self.assertEqual(self.positions(), [(47, 14), (53, 14), (59, 14), (65, 14)])

    def test_rich_paragraphs_and_list_numbering(self):
        self.render(rich(b'<ol><li>A</li><li>B</li></ol>'))
        self.assertEqual(self.page["Text"].splitlines(), ["1. A", "2. B"])
        self.render(rich(b'<p>A <b>B</b> C</p><p>V</p>'))
        self.assertEqual(self.page["Text"].splitlines(), ["A B C", "V"])

    def test_rich_rejects_active_or_unrecognised_elements(self):
        self.render(rich(b'<p><a href="javascript:BAD()">X</a><script>NO</script>'
                         b'<img src="file:BAD"/><unknown><span>BAD</span></unknown>'
                         b'<a href="https://example.invalid/rich">B</a></p>'))
        self.assertEqual(self.page["Text"], "XB")
        self.assertNotIn("BAD", self.html)
        self.assertIn("https://example.invalid/rich", self.html)
        self.render(rich(b'<p>&external;</p>'))
        self.assertEqual(self.page["Text"], "fallback")

    def test_button_when_and_anamorphic_placement(self):
        for fit, expected in [(b"/SW /N", (50, 40, 70, 50)), (b"/SW /B", (50, 40, 70, 50)),
                              (b"/SW /S", (10, 20, 110, 70)), (b"/SW /A", (10, 20, 110, 70)),
                              (b"/S /A", (10, 10, 110, 80)), (b"/A [1 1]", (10, 10, 110, 60)),
                              (b"/A [0 0]", (10, 30, 110, 80))]:
            with self.subTest(fit):
                self.render(button(fit))
                self.assertEqual(colorbox(self.rgb), expected)

    def test_button_mixed_size_crop_and_fit(self):
        for sw, expected in [(b"N", (10, 25, 110, 65)), (b"S", (10, 25, 110, 65)),
                             (b"B", (10, 35, 110, 55)), (b"A", (10, 35, 110, 55))]:
            self.render(button(b"/SW /" + sw, box=b"0 0 200 40"))
            self.assertEqual(colorbox(self.rgb), expected)

    def test_button_matrix_border_and_appearance_states(self):
        self.render(button(b"/A [0 1]", matrix=b"/Matrix [0 1 -1 0 11 -7]"))
        self.assertEqual(colorbox(self.rgb), (10, 10, 45, 80))
        for full in [False, True]:
            self.render(button(b"/S /A /FB " + (b"true" if full else b"false"), border=4))
            self.assertEqual(colorbox(self.rgb), (10, 10, 110, 80) if full else (14, 14, 106, 76))
        for mode, color in [("Normal", RED), ("Down", GREEN), ("Rollover", BLUE)]:
            self.assertEqual(self.mode(button(), mode), color)

    def test_all_button_text_positions(self):
        for tp in range(7):
            self.render(button(b"/S /A", tp=tp))
            bb = colorbox(self.rgb)
            self.assertEqual(self.page["Text"], "" if tp == 1 else "OK")
            if tp == 0:
                self.assertIsNone(bb)
            elif tp in (1, 6):
                self.assertEqual(bb, (10, 10, 110, 80))
            else:
                x, y = self.positions()[0]
                self.assertTrue({2: y > bb[3], 3: y < bb[1], 4: x > bb[2], 5: x < bb[0]}[tp])


# Avoid importing a second test suite into discovery.
del _Appearance


def supplied(subtype, rectangle=b"10 10 30 20", extras=b"", page=b""):
    return annotations(b"/Subtype /" + subtype + b" /F 4 /Rect [" + rectangle + b"] /AP << /N 6 0 R >> " +
                       extras, page=page, more={6: core.stream(b"1 0 0 rg 0 0 20 10 re f",
                       b"/Subtype /Form /BBox [0 0 20 10]")})


class TestAnnotationDevice(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    mode = TestRichAppearance.mode

    def test_text_pins_upper_left_at_every_rotation_and_zoom(self):
        for rotation, expected in [(0, (10, 70)), (90, (20, 10)), (180, (110, 20)), (270, (70, 110))]:
            data = supplied(b"Text", page=b"/Rotate %d" % rotation)
            self.mode(data, "Normal", "--zoom", "2")
            x, y = expected
            self.assertEqual(colorbox(self.rgb), (x, y, x + 10, y + 5))
        self.mode(data, "Normal", "--zoom", "2", "--usage", "Print")
        self.assertEqual(colorbox(self.rgb), (70, 110, 90, 120))

    def test_fixed_print_matrix_media_box_crop_and_rotation(self):
        fp = b"/FixedPrint << /Type /FixedPrint /Matrix [0 1 -1 0 16 -26] /H .25 /V 1 >>"
        for page, expected in [(b"", (36, 6, 46, 26)), (b"/CropBox [12 8 103 86]", (24, 2, 34, 22)),
                               (b"/Rotate 90", None), (b"/Rotate 180", (36, 6, 46, 26)),
                               (b"/UserUnit 2", (66, 6, 76, 26))]:
            self.mode(supplied(b"Watermark", extras=fp, page=page), "Normal", "--usage", "Print")
            if expected:
                self.assertEqual(colorbox(self.rgb), expected)
            else:
                x, y, r, b = colorbox(self.rgb)
                self.assertIn(x, (28, 29))
                self.assertIn(r, (38, 39))
                self.assertEqual((y, b), (6, 26))
        self.render(supplied(b"Watermark"))
        self.assertEqual(colorbox(self.rgb), (10, 70, 30, 80))
        self.render(supplied(b"Watermark", extras=b"/FixedPrint << /Type /FixedPrint >>"))
        self.assertEqual(colorbox(self.rgb), (0, 80, 20, 90))

    def test_all_standard_icon_silhouettes_and_defaults(self):
        observed = set()
        for kind, choices in [(b"Text", b"Note Comment Key Help NewParagraph Paragraph Insert"),
                              (b"Sound", b"Speaker Mic"), (b"FileAttachment", b"PushPin Graph Paperclip Tag")]:
            def icon(name):
                self.render(annotations(b"/Subtype /" + kind + b" /Rect [45 30 75 60] " + name))
                self.assertNotEqual(len(self.rgb.getcolors(1000)), 1)
                return self.rgb.tobytes()
            default = icon(b"")
            self.assertEqual(default, icon(b"/Name /" + choices.split()[0]))
            for name in choices.split():
                observed.add(icon(b"/Name /" + name))
        self.assertEqual(len(observed), 13)

    def test_cloudy_rectangle_ellipse_polygon_and_path(self):
        for shape in [b"Square", b"Circle", b"FreeText /DA (0 G)",
                      b"Polygon /Vertices [20 20 90 20 90 75 20 75]",
                      b"Polygon /Path [[20 20][20 35 40 56 50 70][90 20]]"]:
            a = b"/Subtype /" + shape + b" /Rect [10 10 110 80] /BS << /W 2 /S /D /D [3 2] >> "
            for i in [1, 2]:
                self.render(annotations(a + b"/BE << /S /C /I %d >>" % i))
                self.assertIn('stroke-dasharray="3 2"', self.html)
                self.assertGreater(self.html.count("C"), 5)
                if i == 1:
                    first = self.rgb.tobytes()
                else:
                    self.assertNotEqual(first, self.rgb.tobytes())

    def test_rounded_border_and_caret_symbol(self):
        self.render(annotations(b"/Subtype /Square /Rect [10 10 110 80] /Border [12 8 2] /IC [1 0 0]"))
        self.assertEqual(self.rgb.getpixel((12, 12)), WHITE)
        self.assertEqual(self.rgb.getpixel((30, 12)), RED)
        self.render(annotations(b"/Subtype /Caret /Rect [10 10 50 70] /C [1 0 0] /RD [0 24 0 0] /Sy /P"))
        self.assertLess(colorbox(self.rgb)[1], 42)
        self.render(annotations(b"/Subtype /Caret /Rect [10 10 50 70] /C [1 0 0] /RD [0 24 0 0]"))
        self.assertGreaterEqual(colorbox(self.rgb)[1], 44)

    def test_stamp_multiword_and_default(self):
        for name, text in [(b"", "DRAFT"), (b"/Name /NotApproved", "NOT APPROVED"),
                           (b"/Name /ForPublicRelease", "FOR PUBLIC RELEASE")]:
            self.render(annotations(b"/Subtype /Stamp /Rect [1 10 119 80] " + name))
            self.assertEqual(self.page["Text"], text)

    def test_popup_parent_visibility_and_device(self):
        parent = b"/Subtype /Text /Rect [2 30 20 60] /T (Ada) /Contents (OK) /Popup 6 0 R"
        popup = b"/Subtype /Popup /Parent 5 0 R /Rect [23 10 110 80] /Contents (PRIVATE) /Open true"
        self.render(annotations(parent, popup))
        self.assertIn("Ada", self.page["Text"])
        self.assertIn("OK", self.page["Text"])
        self.assertNotIn("PRIVATE", self.page["Text"])
        self.mode(annotations(parent + b" /F 4", popup + b" /F 4"), "Normal", "--usage", "Print")
        self.assertEqual(self.page["Text"], "")
        self.render(annotations(parent + b" /F 2", popup))
        self.assertEqual(self.page["Text"], "")
        self.render(annotations(parent.split(b"/Popup")[0] + b" /Open true"))
        self.assertIn("OK", self.page["Text"])
