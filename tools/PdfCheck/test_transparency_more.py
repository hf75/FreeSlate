"""PDF 11.4–11.6. Source RGB-to-gray policy is device specific. Check
the declared conversion algebra as well as both renderers of the exported view."""
import unittest

import test_groups as groups
import test_pdf as core
import test_validation as validation

GRAY = b"[/CalGray << /WhitePoint [.95047 1 1.08883] /Gamma 2 >>]"
RGB = (b"[/CalRGB << /WhitePoint [.95047 1 1.08883] /Gamma [2 1 1] "
       b"/Matrix [.4 .3 .01 .4 .6 .10 .15047 .1 .97883] >>]")
BLACK = b"0 g 0 0 120 90 re f"


def mask(group, program, resources=b"", extra=b"", subtype=b"Luminosity", more=None):
    state = b"/SMask << /S /" + subtype + b" /G 5 0 R " + extra + b" >>"
    return core.pdf(b"/M gs " + BLACK, {
        3: core.PAGE[:-2] + b"/Resources << /ExtGState << /M << " + state + b" >> >> >> >>",
        5: groups.form(program, group, resources, box=b"0 0 80 90"),
        **(more or {})})


def gray(n):
    return (n, n, n)


class TestBlendingSpaces(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = validation.TestValidation.validate
    check = groups.TestGroups.check
    assertNear = groups.TestGroups.assertNear

    def test_devicegray_blend_before_multiply(self):
        data = groups.grouped(groups.FILL + b"/M gs " + groups.BLUE, b"/CS /DeviceGray /I true")
        # A gray Multiply is .30 x .11. Multiplying in RGB first would give 0.
        self.check(data, [gray(77), gray(8), gray(28)], source_renderers=())

    def test_devicegray_page_and_color_inheritance(self):
        data = core.pdf(b"1 0 0 rg /Inner Do 0 0 1 rg 80 0 40 90 re f", {
            3: core.PAGE[:-2] + b"/Group << /S /Transparency /CS /DeviceGray /I false >> "
               b"/Resources << /XObject << /Inner 5 0 R >> >> >>",
            5: groups.form(b"0 0 80 90 re f /M gs " + groups.BLUE, b"/I true", groups.STATES)})
        self.check(data, [gray(77), gray(8), gray(28)], source_renderers=())
        self.validate(data)

    def test_gray_parent_explicit_rgb_isolate(self):
        # The child has a separate RGB blend; only its composite becomes gray.
        data = groups.grouped(b"/Child Do", b"/I true /CS /DeviceGray",
                              resources=b"/XObject << /Child 6 0 R >>",
                              extra={6: groups.form(groups.FILL + b"/M gs " + groups.BLUE,
                                                    b"/I true /CS /DeviceRGB", groups.STATES)})
        self.check(data, [gray(77), gray(0), gray(28)], source_renderers=())
        self.assertIn("<feColorMatrix", self.html)

    def test_same_image_in_rgb_and_gray_groups(self):
        draw = b"40 0 0 90 0 0 cm /Pic Do"
        data = core.pdf(b"q " + draw + b" Q /Layer Do q 1 0 0 1 80 0 cm " + draw + b" Q", {
            3: core.PAGE[:-2] + b"/Resources << /XObject << /Layer 5 0 R /Pic 6 0 R >> >> >>",
            5: groups.form(b"1 0 0 1 40 0 cm " + draw, b"/I true /CS /DeviceGray",
                           b"/XObject << /Pic 6 0 R >>"),
            6: core.stream(b"\x00\xff\x00", b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB "
                           b"/BitsPerComponent 8 /Width 1 /Height 1")})
        self.check(data, [(0, 255, 0), gray(150), (0, 255, 0)], source_renderers=())

    def test_group_entry_color_and_exit_restore(self):
        data = groups.grouped(b"0 0 40 90 re f", b"/I true /CS /DeviceGray",
                              before=b"1 0 0 rg 0 0 120 90 re f ")
        self.check(data, [gray(77), (255, 0, 0), (255, 0, 0)], source_renderers=())

    def test_calgray_composite_then_display(self):
        # The two samples composite to .5, whose Y is .25 and sRGB is .537.
        data = groups.grouped(b"/Cal cs 0 sc 0 0 80 90 re f /H gs 1 sc 40 0 80 90 re f",
                              b"/I true /CS " + GRAY, resources=groups.STATES +
                              b" /ColorSpace << /Cal " + GRAY + b" >>")
        self.check(data, [gray(0), gray(137), gray(255)], source_renderers=())
        self.validate(data)

    def test_luminosity_calgray_gamma_on_backdrop_composite(self):
        # BC is .25. The first object has coverage .5 and component .75,
        # yielding (.25*.5 + .75*.5)^2=.25. The untouched BC gives .0625.
        data = mask(b"/CS " + GRAY,
                    b"/H gs /Cal cs .75 sc 0 0 40 90 re f .25 sc 40 0 40 90 re f",
                    groups.STATES + b" /ColorSpace << /Cal " + GRAY + b" >>", b"/BC [.25]")
        self.check(data, [gray(191), gray(239), gray(239)], source_renderers=())
        self.validate(data)

    def test_luminosity_calrgb_uses_declared_y_before_transfer(self):
        data = mask(b"/I true /CS " + RGB,
                    b"/Cal cs .5 0 0 sc 0 0 40 90 re f 0 .75 0 sc 40 0 40 90 re f",
                    b"/ColorSpace << /Cal " + RGB + b" >>",
                    b"/BC [0 0 .5] /TR << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1] /C1 [0] >>")
        self.check(data, [gray(19), gray(115), gray(13)], source_renderers=())
        self.validate(data)

    def test_group_uses_local_default_color_space(self):
        data = mask(b"/I true /CS /DeviceGray", b".5 g 0 0 40 90 re f 1 g 40 0 40 90 re f",
                    b"/ColorSpace << /DefaultGray " + GRAY + b" >>", b"/BC [.25]")
        self.check(data, [gray(191), gray(0), gray(239)], source_renderers=())

    def test_soft_mask_content_is_not_page_text(self):
        data = mask(b"/I true", b"/Span << /ActualText (mask) /MCID 0 >> BDC "
                    b"BT /F 52 Tf 5 26 Td (A) Tj ET EMC",
                    b"/Font << /F << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>",
                    subtype=b"Alpha")
        self.render(data)
        self.assertEqual(self.page["Text"], "")
        self.assertEqual(self.page["Glyphs"], [])
        self.assertEqual(self.rgb.getextrema()[0], (0, 255))

    def test_soft_mask_required_entries_and_types(self):
        self.validate(mask(b"/I true", BLACK), "smask.space")
        self.validate(mask(b"/CS /DeviceRGB", BLACK, extra=b"/BC [0]"), "smask.backdrop")
        self.validate(mask(b"/CS /DeviceRGB", BLACK, extra=b"/Type /Bad /TR /Bad"), "smask.type", "smask.transfer")
        self.validate(mask(b"/CS /DeviceRGB", BLACK, subtype=b"Foo"), "smask.subtype")
        self.validate(mask(b"/CS /DeviceGray", BLACK, extra=b"/BC [1 0 0]", subtype=b"Alpha"))

    def test_group_blending_space_restrictions(self):
        self.validate(groups.grouped(BLACK, b"/I false /CS /DeviceGray"), "group.inherit")
        self.validate(groups.grouped(BLACK, b"/I true /K /True"), "group.flags")
        self.validate(groups.grouped(BLACK, b"/I true /CS [/Lab << /WhitePoint [1 1 1] >>]"), "group.space")
        self.validate(groups.grouped(BLACK, b"/I true /CS [/Indexed /DeviceRGB 0 <000000>]"), "group.space")


if __name__ == "__main__":
    unittest.main()
