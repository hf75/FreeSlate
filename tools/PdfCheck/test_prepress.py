"""Channel replacement, knockout, named inks and calibrated colour spaces."""
import unittest
import test_pdf as core
import test_document


def sheet(content, resources, extra=None):
    return core.pdf(content, {3: test_document.page(b"/Resources << " + resources + b" >>"), **(extra or {})})


CYAN = b"1 0 0 0 k 0 0 120 90 re f "
PROCESS = b"/ExtGState << /Over << /OP true /OPM 1 >> /Zero << /OPM 0 >> >>"
SPOTS = b"""/ExtGState << /Over << /op true >> /Off << /op false >> >>
    /ColorSpace <<
      /Rose [/Separation /Rose /DeviceRGB << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 1 1] /C1 [1 0 1] >>]
      /Lemon [/Separation /Lemon /DeviceRGB << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 1 1] /C1 [1 1 0] >>]
    >>"""


class TestPrepress(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def row(self):
        return [self.rgb.getpixel((x, 45)) for x in range(10, 120, 20)]

    def test_nonzero_overprint_replaces_active_channels(self):
        # Also checked with a MuPDF CMYK pixmap with separations enabled.
        data = sheet(CYAN + b"q /Over gs 0 1 0 0 k 20 0 20 90 re f "
                     b".25 1 0 0 k 40 0 20 90 re f 0 0 0 0 k 60 0 20 90 re f "
                     b"/Zero gs 0 1 0 0 k 80 0 20 90 re f Q 0 1 0 0 k 100 0 20 90 re f", PROCESS)
        self.render(data)
        self.assertEqual(self.row(), [(0, 255, 255), (0, 0, 255), (191, 0, 255),
                                      (0, 255, 255), (255, 0, 255), (255, 0, 255)])
        self.assertIn("mix-blend-mode:multiply", self.html)
        self.assertFalse(any("Overprint" in w for w in self.info["Warnings"]))

    def test_distinct_fill_stroke_and_saved_state(self):
        self.render(sheet(CYAN + b"0 1 0 0 k 0 1 0 0 K 12 w "
                          b"q /Pen gs 10 5 40 80 re B Q /Paint gs 70 5 40 80 re B",
                          b"/ExtGState << /Pen << /OP true /op false /OPM 1 >> "
                          b"/Paint << /op true /OPM 1 >> >>"))
        blue, magenta = (0, 0, 255), (255, 0, 255)
        self.assertEqual(self.row(), [magenta, magenta, blue, magenta, blue, magenta])

    def test_spot_ink_overprint_and_zero_tint(self):
        self.render(sheet(b"/Rose cs 0 0 120 90 re f /Over gs /Lemon cs 20 0 100 90 re f "
                          b"/Rose cs .25 scn 40 0 20 90 re f 0 scn 60 0 20 90 re f "
                          b"1 0 0 0 k 80 0 20 90 re f /Off gs 100 0 20 90 re f", SPOTS))
        self.assertEqual(self.row(), [(255, 0, 255), (255, 0, 0), (255, 191, 0),
                                      (255, 255, 0), (0, 0, 0), (0, 255, 255)])

    def test_images_and_shadings_replace_zero_process_components(self):
        # An image and a computed gradient still remove cyan in OPM 1.
        # The final yellow path leaves the other process components intact.
        self.render(sheet(CYAN + b"/Over gs q 40 0 0 90 20 0 cm /Plate Do Q /Shade sh "
                          b"0 0 1 0 k 40 0 40 90 re f",
                          PROCESS + b""" /XObject << /Plate 5 0 R >> /Shading << /Shade <<
                          /ShadingType 2 /ColorSpace /DeviceRGB /Coords [60 0 100 0] /BBox [60 0 100 90]
                          /Function << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 .5 1] /C1 [1 .5 1] >>
                          >> >>""", {5: core.stream(bytes([255, 0, 255]), b"/Type /XObject /Subtype /Image "
                                                    b"/Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceRGB")}))
        self.assertEqual(self.row(), [(0, 255, 255), (255, 0, 255), (255, 0, 0),
                                      (255, 128, 0), (255, 128, 255), (0, 255, 255)])
        self.assertIn("<feComponentTransfer>", self.html)
        self.assertFalse(any("Overprint" in w for w in self.info["Warnings"]))

    def test_image_preserves_spot_with_overprint(self):
        self.render(sheet(b"/Rose cs 0 0 120 90 re f /Over gs "
                          b"q 60 0 0 90 0 0 cm /Image Do Q /Off gs 60 0 0 90 60 0 cm /Image Do",
                          SPOTS + b" /XObject << /Image 5 0 R >>", {
                              5: core.stream(bytes([255, 255, 0]), b"/Type /XObject /Subtype /Image "
                                             b"/Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceRGB")}))
        self.assertEqual(self.row(), [(255, 0, 0)] * 3 + [(255, 255, 0)] * 3)

    def test_initial_black_and_clipped_form(self):
        data = sheet(b"0 0 60 90 re f /Over gs /Form Do", PROCESS + b" /XObject << /Form 5 0 R >>", {
            5: core.stream(b".25 0 0 0 k 0 0 120 90 re f", b"/Type /XObject /Subtype /Form /BBox [20 0 100 90]")})
        self.render(data)
        self.assertEqual(self.row(), [(0, 0, 0)] * 3 + [(191, 255, 255)] * 2 + [(255, 255, 255)])

    def test_device_n_spot_uses_colorants(self):
        # A combined tint transform describes the preview of the entire mix.
        # The Colorants entry supplies the swatch of just the named spot.
        data = sheet(CYAN + b"/Over gs /Mix cs 1 1 scn 40 0 40 90 re f",
                     PROCESS + b""" /ColorSpace << /Mix [/DeviceN [/Yellow /Pink] /DeviceRGB 5 0 R
                        << /Colorants << /Pink [/Separation /Pink /DeviceRGB <<
                        /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 1 1] /C1 [1 .5 1] >>] >> >>] >>""", {
                         5: core.stream(b"{ pop pop 1 1 1 }",
                                        b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1]")})
        self.assertEqual(self.render(data), (0, 128, 0))

    def test_transparency_fallback_is_reported(self):
        data = sheet(b"q /Blend gs 1 0 0 rg 0 0 10 10 re f Q " + CYAN +
                     b"/Over gs 0 1 0 0 k 0 0 120 90 re f",
                     b"/ExtGState << /Blend << /BM /Screen >> /Over << /OP true /OPM 1 >> >>")
        self.assertEqual(self.render(data), (0, 0, 255))
        self.assertIn("Overprint approximated on complex page", self.info["Warnings"])

    def test_named_process_components_and_none(self):
        # In a DeviceN space the zero tint of a *named* process channel
        # replaces the previous ink even in nonzero overprint mode.
        self.render(sheet(CYAN + b"/Over gs /D cs 0 1 scn 20 0 20 90 re f "
                          b".5 1 scn 40 0 20 90 re f /Nothing cs 60 0 20 90 re f "
                          b"/AllInks cs 80 0 20 90 re f /M cs 100 0 20 90 re f",
                          PROCESS + b""" /ColorSpace <<
                          /D [/DeviceN [/Cyan /Yellow] /DeviceCMYK 5 0 R]
                          /Nothing [/DeviceN [/None /None] /DeviceCMYK 5 0 R]
                          /AllInks [/Separation /All /DeviceGray 6 0 R]
                          /M [/Separation /Magenta /DeviceGray 6 0 R] >>""", {
                              5: core.stream(b"{ 0 exch 0 }",
                                             b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1 0 1]"),
                              6: b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [1] /C1 [0] >>"}))
        self.assertEqual(self.row(), [(0, 255, 255), (255, 255, 0), (128, 255, 0),
                                      (0, 255, 255), (0, 0, 0), (0, 0, 255)])

    def test_indexed_defaults_native_lab_ranges_and_high_index(self):
        self.render(sheet(b"/P cs 0 0 40 90 re f .5 sc 40 0 40 90 re f 3 sc 80 0 40 90 re f",
                          b"/ColorSpace << /P [/Indexed [/Lab << /WhitePoint [.9642 1 .8249] "
                          b"/Range [-128 127 -128 127] >>] 1 <808080ff8080008080>] >>"))
        self.assertEqual(self.row(), [(119, 119, 119)] * 2 + [(255, 255, 255)] * 4)

    def test_white_adaptation_black_point_and_gamma(self):
        self.render(sheet(b"/Gray cs .1 sc 0 0 20 90 re f .325 sc 20 0 20 90 re f "
                          b"1 sc 40 0 20 90 re f /RGB cs .5 .5 .5 sc 60 0 20 90 re f "
                          b"/L cs 50 0 0 sc 80 0 20 90 re f 110 0 0 sc 100 0 20 90 re f",
                          b"""/ColorSpace <<
                          /Gray [/CalGray << /WhitePoint [.94972 1 1.22638] /BlackPoint [.094972 .1 .122638] >>]
                          /RGB [/CalRGB << /WhitePoint [.94972 1 1.22638] /Gamma [2 2 2]
                              /Matrix [.94972 0 0 0 1 0 0 0 1.22638] >>]
                          /L [/Lab << /WhitePoint [.94972 1 1.22638] >>] >>"""))
        self.assertEqual(self.row(), [(g, g, g) for g in [0, 137, 255, 137, 119, 255]])

    def test_ordinary_rgb_page_uses_no_extra_layers(self):
        self.assertEqual(self.render(sheet(b"/Over gs 1 0 0 rg 0 0 120 90 re f", PROCESS)), (255, 0, 0))
        self.assertNotIn("mix-blend-mode:multiply", self.html)


if __name__ == "__main__":
    unittest.main()
