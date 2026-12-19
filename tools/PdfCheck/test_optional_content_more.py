"""Alternate images, visibility expressions and configuration resources."""
import unittest

import test_document as doc
import test_interaction_iso as interaction
import test_navigation as navigation
import test_pdf as core
import test_validation as validation


RED, BLUE, GREEN, WHITE = (255, 0, 0), (0, 0, 255), (0, 255, 0), (255, 255, 255)


def images(base=b"", first=b"/OC 6 0 R", second=b"/DefaultForPrinting true",
           modern=False, other=b"", hidden=b"5 0 R"):
    def image(color, entries):
        return core.stream(bytes(color), b"/Subtype /Image /ColorSpace /DeviceRGB /Width 1 /Height 1 "
                           b"/BitsPerComponent 8 " + entries)
    source = core.pdf(b"120 0 0 90 0 0 cm /I Do /I Do", {
        1: doc.catalog(b"/OCProperties << /OCGs [5 0 R 6 0 R] /D << /OFF [" + hidden +
                       b"] /Order [6 0 R 5 0 R] /ListMode /VisiblePages >> >>"),
        3: doc.page(b"/Resources << /XObject << /I 7 0 R >> >>"),
        5: b"<< /Type /OCG /Name (Hidden) >>", 6: b"<< /Type /OCG /Name (Visible) >>",
        7: image(RED, base + b" /Alternates [<< /Image 8 0 R " + first + b" >> << /Image 9 0 R " + second + b" >>]"),
        8: image(BLUE, other), 9: image(GREEN, b"")
    })
    if modern:
        source = source.replace(b"%PDF-1.7", b"%PDF-2.0").replace(
            b"trailer\n<<", b"trailer\n<< /ID [<00112233445566778899aabbccddeeff><00112233445566778899aabbccddeeff>]")
    return source


class TestOptionalContent(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    custom = interaction.TestLayerInteraction.custom
    inspect = doc.TestDocument.inspect
    validate = validation.TestValidation.validate

    def test_pdf17_optional_image_replaces_hidden_base(self):
        self.assertEqual(self.render(images(b"/OC 5 0 R")), BLUE)
        self.assertEqual(self.render(images(b"/OC 5 0 R", first=b"")), WHITE)
        self.assertEqual(self.render(images(b"/OC 6 0 R")), RED)
        self.assertEqual(self.render(images()), RED)

    def test_pdf20_base_membership_precedes_alternates(self):
        self.assertEqual(self.render(images(b"/OC 5 0 R", modern=True)), WHITE)
        for group, expected in [(b"/OC 5 0 R", WHITE), (b"/OC 6 0 R", RED)]:
            self.custom(images(group, modern=True), "--usage", "Print")
            self.assertEqual(self.rgb.getpixel((60, 45)), expected)

    def test_pdf20_first_visible_variant_and_fallback(self):
        # The selected image stream isn't evaluated again as a separate Do.
        self.assertEqual(self.render(images(modern=True, other=b"/OC 5 0 R", second=b"/OC 6 0 R")), BLUE)
        self.assertEqual(self.render(images(modern=True, first=b"", second=b"/OC 6 0 R")), GREEN)
        self.assertEqual(self.render(images(modern=True, first=b"/OC 5 0 R")), RED)
        self.custom(images(modern=True), "--layer", "1", "off")
        self.assertEqual(self.rgb.getpixel((60, 45)), RED)

    def test_alternate_print_priority_and_export(self):
        for modern in (False, True):
            self.custom(images(modern=modern), "--usage", "Print")
            self.assertEqual(self.rgb.getpixel((60, 45)), GREEN)
            self.custom(images(modern=modern), "--usage", "Export")
            self.assertEqual(self.rgb.getpixel((60, 45)), BLUE if modern else RED)

    def test_visible_pages_finds_alternate_and_appearance_resources(self):
        self.assertEqual([x["Label"] for x in self.inspect(images())["LayerPanel"]], ["Visible"])
        data = core.pdf(b"", {
            1: doc.catalog(b"/OCProperties << /OCGs [5 0 R] /D << /Order [5 0 R] /ListMode /VisiblePages >> >>"),
            3: doc.page(b"/Resources << >> /Annots [6 0 R]"),
            5: b"<< /Type /OCG /Name (State) >>",
            6: b"<< /Subtype /Stamp /Rect [0 0 120 90] /AP << /N << /Enabled 7 0 R >> >> /AS /Enabled >>",
            7: core.stream(core.RED, b"/Subtype /Form /BBox [0 0 120 90] /OC 5 0 R /Resources << >>")
        })
        self.assertEqual([x["Label"] for x in self.inspect(data)["LayerPanel"]], ["State"])

    def test_alternate_default_and_membership_validation(self):
        self.validate(images())
        self.validate(images(first=b"/DefaultForPrinting true /OC 3 0 R"), "image.alternatePrint", "image.alternateOc")

    def test_all_configuration_dictionaries_checked(self):
        data = navigation.layers([b"/Usage << /Language << /Preferred true >> >>"], b"/BaseState /Unchanged /Intent /Design",
                                 b"<< /ListMode /Wrong /RBGroups [[]] /Locked [3 0 R] /Order [1 0 R] "
                                 b"/AS [<< /Event /Invalid /Category [/View] >>] >>")
        self.validate(data, "oc.usage", "oc.base", "oc.intent", "oc.radio", "oc.members", "oc.order",
                      "oc.listMode", "oc.application")

    def test_optional_membership_validation_checks_short_circuit_branches(self):
        data = navigation.layers([b"", b""], b"/OFF [6 0 R]", properties=b"""
            /A << /Type /OCMD /VE [/Or 5 0 R [/Not 5 0 R 6 0 R]] /P /No /OCGs [1 0 R] >>""",
            marked=b"/OC /A BDC 1 1 20 20 re f EMC")
        self.validate(data, "oc.expression", "oc.policy", "oc.membership")

    def test_valid_language_zoom_radio_and_expression(self):
        data = navigation.layers([b"/Usage << /Zoom << /min 1 >> >>", b""],
            b"/OFF [6 0 R] /RBGroups [[5 0 R 6 0 R]] /Order [[(Choose) 5 0 R 6 0 R]] "
            b"/AS [<< /Event /View /Category [/Zoom] /OCGs [5 0 R] >>]",
            b"<< /Name (Alternate) /Intent /All /BaseState /Unchanged >>",
            properties=b"/Any << /Type /OCMD /P /AnyOff /OCGs 5 0 R /VE [/And 5 0 R [/Not 6 0 R]] >>")
        self.validate(data)
