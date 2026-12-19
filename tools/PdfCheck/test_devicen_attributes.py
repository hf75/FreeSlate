"""ISO 32000, 8.6.5.5 and 8.6.6.5. DeviceN attributes and function arity."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
from test_graphics_iso import GRAY


GRAY_FN = b"<< /FunctionType 2 /Domain [0 1] /N 1 >>"
RGB_FN = b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 1 1] /C1 [1 0 0] >>"
INK = b"[/Separation /Ink /DeviceRGB " + RGB_FN + b"]"


def paint(space, modern, objects=None):
    page = doc.page(b"/Resources << /ColorSpace << /C " + space + b" >> >>")
    return checks.base(b"/C cs 0 0 100 80 re f", {3: page, **(objects or {})}, modern)


def device(entries, modern=False):
    return paint(b"[/DeviceN [/Ink] /DeviceRGB " + RGB_FN + b" << " + entries + b" >>]", modern)


class TestDeviceNAttributes(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def test_device_n_shared_definitions_and_subtypes(self):
        for modern in (False, True):
            self.validate(device(b"/Subtype /NChannel /Colorants << /Ink " + INK +
                                 b" /Spare [/Separation /Spare /DeviceGray " + GRAY_FN + b"] >>", modern))
            self.validate(device(b"/Subtype /DeviceN /Colorants << /Other " + INK + b" >>", modern),
                          "color.devicen.spot")
            self.validate(device(b"/Subtype /Other /Process [] /MixingHints 4", modern),
                          "color.devicen.subtype", "color.devicen.dictionary")

    def test_device_n_solidity_and_printing_order(self):
        for modern in (False, True):
            self.validate(device(b"/MixingHints << /Solidities << /Default 0 /Ink 1 /Unused .3 >> "
                                 b"/PrintingOrder [/Unused /Ink] >>", modern))
            self.validate(device(b"/MixingHints << /Solidities << /Ink 1.01 >> >>", modern),
                          "color.devicen.solidity", "color.devicen.printingOrder")
            for invalid in (b"[/Unused]", b"[/Ink (Unused)]", b"42"):
                self.validate(device(b"/MixingHints << /PrintingOrder " + invalid + b" >>", modern),
                              "color.devicen.printingOrder")

    def test_device_n_dot_gain_function_shape(self):
        for modern in (False, True):
            self.validate(device(b"/MixingHints << /DotGain << /Default " + GRAY_FN + b" >> >>", modern))
            self.validate(device(b"/MixingHints << /DotGain << /Ink " + RGB_FN + b" >> >>", modern),
                          "color.devicen.dotGain")

    def test_device_n_process_lab_by_edition(self):
        tint = core.stream(b"{ pop pop }", b"/FunctionType 4 /Domain [0 1 0 1 0 1] /Range [0 1]")
        space = (b"[/DeviceN [/A /B /C] /DeviceGray 5 0 R << /Subtype /NChannel /Process << "
                 b"/ColorSpace [/Lab << /WhitePoint [.95 1 1.09] >>] /Components [/A /B /C] >> >>]")
        self.validate(paint(space, False, {5: tint}))
        self.validate(paint(space, True, {5: tint}), "color.devicen.process")

    def test_tint_function_alternate_output_count(self):
        for modern in (False, True):
            self.validate(paint(INK, modern))
            self.validate(paint(INK.replace(RGB_FN, GRAY_FN), modern), "color.tint.outputs")
            self.validate(paint(b"[/DeviceN [/Ink] /DeviceRGB " + GRAY_FN + b"]", modern), "color.tint.outputs")

    def test_icc_component_count_integer_type(self):
        for modern in (False, True):
            self.validate(paint(b"[/ICCBased 5 0 R]", modern, {5: core.stream(GRAY, b"/N 1")}))
            self.validate(paint(b"[/ICCBased 5 0 R]", modern, {5: core.stream(GRAY, b"/N 1.0")}),
                          "color.icc.channels")
