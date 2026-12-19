"""Independent ICC.1:2022 section 10.16 fixtures embedded in PDF image and colour resources."""
import io
import itertools
import json
import math
import os
import struct
import unittest

import test_pdf as core
from test_icc import TILE, curve, fixed, legacy_lut, paint, profile, swatch
from test_graphics_iso import icc_swatch, inverse_cmyk


def floats(*items):
    return struct.pack(">%df" % len(items), *items)


def element(sig, n, m):
    return sig + bytes(4) + struct.pack(">HH", n, m)


def positions(header, parts):
    """Deduplicate identical curves or stages in the position table."""
    positions = {}
    data = b""
    table = b""
    for part in parts:
        if part not in positions:
            positions[part] = len(header) + 8 * len(parts) + len(data)
            data += part
        table += struct.pack(">II", positions[part], len(part))
    return header + table + data


def mpe(n, m, *steps):
    return positions(element(b"mpet", n, m) + struct.pack(">I", len(steps)), steps)


def matrix(n, m, *values):
    assert len(values) == m * (n + 1)
    return element(b"matf", n, m) + floats(*values)


def formula(kind, *coeff):
    return element(b"parf", kind, 0) + floats(*coeff)


def sampled(*points):
    return b"samf" + bytes(4) + struct.pack(">I", len(points)) + floats(*points)


def segmented(breaks, *pieces):
    assert len(breaks) + 1 == len(pieces)
    return element(b"curf", len(pieces), 0) + floats(*breaks) + b"".join(pieces)


def curves(*items):
    return positions(element(b"cvst", len(items), len(items)), items)


def clut(sizes, outputs, fn):
    # The last input channel varies fastest in the stored table.
    values = b"".join(floats(*fn(*point)) for point in itertools.product(*(range(s) for s in sizes)))
    return element(b"clut", len(sizes), outputs) + bytes(sizes) + bytes(16 - len(sizes)) + values


def neutral(value):
    return .9642 * value, value, .8249 * value


def xyz_gray():
    return matrix(1, 3, *neutral(1), 0, 0, 0)


def gray(value):
    return round(255 * (12.92 * value if value <= .0031308 else 1.055 * value ** (1 / 2.4) - .055))


def gray_profile(*steps, fallback=None):
    tags = {b"D2B1": mpe(1, 3, *steps)}
    if fallback:
        tags[b"kTRC"] = fallback
    return profile(b"GRAY", b"XYZ ", tags)


class TestMultiProcess(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def close(self, rgb, expected):
        self.assertLessEqual(max(abs(x - y) for x, y in zip(rgb, expected)), 1, (rgb, expected))
        self.assertFalse(self.info["Warnings"])

    def check_gray(self, icc, source, value):
        actual = self.render(paint(icc, 1, swatch(source)))
        self.close(actual, (gray(value),) * 3)

    def test_float_xyz_matrix_for_shapes_and_images(self):
        # Linear sRGB columns in D50 XYZ. This is a true float XYZ encoding.
        xyz = matrix(3, 3, .436041, .385113, .143046, .222485, .716905, .06061,
                     .013920, .097067, .713913, 0, 0, 0)
        icc = profile(b"RGB ", b"XYZ ", {b"D2B1": mpe(3, 3, xyz)})
        self.close(self.render(paint(icc, 3, swatch(b".5 .25 0"))), (188, 137, 0))
        self.close(self.render(paint(icc, 3, TILE, bytes([128, 0, 255]))), (188, 0, 255))

    def test_float_lab_and_image_range(self):
        identity = matrix(3, 3, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0)
        icc = profile(b"Lab ", b"Lab ", {b"D2B1": mpe(3, 3, identity)})
        ranges = b"/Range [0 100 -128 127 -128 127]"
        self.close(self.render(paint(icc, 3, TILE, bytes([128, 128, 128]), entries=ranges)), (119,) * 3)
        self.close(self.render(paint(icc, 3, swatch(b"54.29 80.81 69.89"), entries=ranges)), (255, 0, 0))

    def test_d2b_intent_precedence_absolute_white_and_image_override(self):
        tags = {b"wtpt": b"XYZ " + bytes(4) + fixed(*neutral(.1)), b"kTRC": curve()}
        for i, value in enumerate((.1, .25, .5, 1)):
            tags[b"D2B%d" % i] = mpe(1, 3, matrix(1, 3, 0, 0, 0, *neutral(value)))
        icc = profile(b"GRAY", b"XYZ ", tags)
        content = b"/C cs 0 scn 0 0 30 90 re f /Perceptual ri 30 0 30 90 re f " \
                  b"/Saturation ri 60 0 30 90 re f /AbsoluteColorimetric ri 90 0 30 90 re f"
        self.render(paint(icc, 1, content))
        for x, expected in zip((15, 45, 75, 105), (.25, .1, .5, 1)):
            self.close(self.rgb.getpixel((x, 45)), (gray(expected),) * 3)
        self.close(self.render(paint(icc, 1, TILE, bytes([0]), b"/Intent /Saturation")), (188,) * 3)

    def test_optional_d2b_and_unknown_element_fall_back_in_order(self):
        absolute = mpe(4, 3, matrix(4, 3, *([0] * 12), 100, 0, 0))
        bad = mpe(4, 3, element(b"futu", 4, 3))
        tags = {b"D2B0": absolute, b"D2B1": bad, b"A2B0": legacy_lut(16, lambda *p: 0),
                b"A2B1": legacy_lut(16, lambda *p: .5)}
        icc = profile(b"CMYK", b"Lab ", tags)
        self.close(self.render(paint(icc, 4, swatch(b"0 0 0 0"))), (119,) * 3)
        self.close(self.render(paint(icc, 4, b"/Saturation ri " + swatch(b"0 0 0 0"))), (0,) * 3)
        self.close(self.render(paint(icc, 4, b"/Perceptual ri " + swatch(b"0 0 0 0"))), (255,) * 3)

    def test_no_intermediate_clipping_and_shared_position_entries(self):
        # .25 -> -.5 -> -1 -> -2 -> .5. The repeated matrix uses a shared slice.
        twice = matrix(1, 1, 2, 0)
        icc = gray_profile(matrix(1, 1, 2, -1), twice, twice, matrix(1, 1, -.25, 0), xyz_gray())
        self.check_gray(icc, b".25", .5)

    def test_device_input_range_does_not_limit_intermediate_values(self):
        icc = gray_profile(matrix(1, 1, .5, .5), xyz_gray())
        self.check_gray(icc, b"-.5", .5)
        explicit = paint(icc, 1, swatch(b"-.5"), entries=b"/Range [-1 1]")
        self.close(self.render(explicit), (gray(.25),) * 3)

    def test_shared_curves_and_expansion_markers(self):
        square = segmented([], formula(0, 2, 1, 0, 0))
        start = element(b"bACS", 3, 3) + b"test"
        end = element(b"eACS", 3, 3) + b"test"
        rgb = mpe(3, 3, start, curves(square, square, square), end, matrix(3, 1, .2, .4, .4, 0), xyz_gray())
        icc = profile(b"RGB ", b"XYZ ", {b"D2B1": rgb})
        self.close(self.render(paint(icc, 3, swatch(b".5 1 .25"))), (gray(.475),) * 3)

    def test_log_and_exp_curve_segments(self):
        log = segmented([0], formula(0, 1, 0, 0, 0), formula(1, 1, 1, 9, 1, 0))
        self.check_gray(gray_profile(curves(log), xyz_gray()), b".5", math.log10(5.5))
        exp = segmented([1], formula(2, 1, 2, 1, -1, 0), formula(0, 1, 0, 0, 1))
        self.check_gray(gray_profile(curves(exp), xyz_gray()), b".5", 2 ** -.5)

    def test_sampled_curve_implicit_left_end_and_adjacent_segments(self):
        fn = segmented([.2, .6, .8], formula(0, 1, .5, 0, .1),
                       sampled(.4, .5), sampled(.9), formula(0, 1, .5, 0, .5))
        icc = gray_profile(curves(fn), xyz_gray())
        for value, expected in ((b".1", .15), (b".3", .3), (b".5", .45), (b".6", .5),
                                (b".7", .7), (b".8", .9), (b".9", .95)):
            self.check_gray(icc, value, expected)

    def test_clut_input_clipping_and_unbounded_output(self):
        # -0.5 and 1.5 clamp on input. Table entries beyond 1 survive until the matrix.
        icc = gray_profile(matrix(1, 1, 2, -.5), clut([3], 1, lambda x: (x + .5,)),
                           matrix(1, 1, .25, 0), xyz_gray())
        for v, expected in ((b"0", .125), (b".375", .25), (b"1", .625)):
            self.check_gray(icc, v, expected)

    def test_clut_order_and_intermediate_dimensions(self):
        for count in (2, 3, 4, 5):
            with self.subTest(count=count):
                # The last channel alone selects the brightness. Intermediate
                # channels have distinct values and nonuniform table dimensions.
                expand = matrix(1, count, *([0] * (count - 1)), 1, *([0] * count))
                lookup = clut([2] * (count - 1) + [3], 3, lambda *x: neutral(.5 * x[-1]))
                self.check_gray(gray_profile(expand, lookup), b".625", .625)

    def test_b2d0_perceptual_inverse_for_cmyk_black_point(self):
        forward = matrix(4, 3, 0, 0, 0, -70, *([0] * 8), 100, 0, 0)
        # A floating Lab absorber is (0,0,0). Using legacy offsets would affect K.
        reverse = matrix(3, 4, *([0] * 9), 0, .1, .1, 0, 0, 0, .8)
        tags = {b"D2B1": mpe(4, 3, forward), b"B2D0": mpe(3, 4, reverse),
                b"B2A0": inverse_cmyk("mBA").replace(bytes([0, 0, 0, 204]), bytes([0, 0, 0, 255]))}
        icc = profile(b"CMYK", b"Lab ", tags)
        self.render(icc_swatch(b"/C cs 0 0 0 .8 scn /Off gs 0 0 60 90 re f /On gs 60 0 60 90 re f", icc, 4))
        self.close(self.rgb.getpixel((30, 45)), (104,) * 3)
        self.close(self.rgb.getpixel((90, 45)), (0,) * 3)

    def test_invalid_mpet_payloads_use_trc(self):
        good = mpe(1, 3, xyz_gray())
        incorrect_offset = good[:16] + struct.pack(">I", 17) + good[20:]
        out_of_bounds = good[:20] + struct.pack(">I", 0x7ffffffc) + good[24:]
        disordered = segmented([1, 0], *([formula(0, 1, 1, 0, 0)] * 3))
        impossible = element(b"clut", 8, 3) + bytes([255] * 8 + [0] * 8)
        for tag in [incorrect_offset, out_of_bounds, mpe(1, 3), good[:-1], mpe(1, 3, matrix(1, 1, 1, 0)),
                    mpe(1, 3, matrix(1, 3, 0, 0, 0, math.nan, 0, 0)), mpe(1, 3, curves(disordered), xyz_gray()),
                    mpe(1, 3, curves(segmented([], sampled(.1))), xyz_gray()),
                    mpe(1, 3, matrix(1, 8, *([0] * 16)), impossible), mpe(1, 3, clut([1], 3, lambda x: neutral(1))),
                    mpe(1, 3, *([matrix(1, 1, 1, 0)] * 32), xyz_gray())]:
            self.check_gray(profile(b"GRAY", b"XYZ ", {b"D2B1": tag, b"kTRC": curve()}), b".25", .25)

    def test_unknown_element_without_fallback_uses_pdf_alternate(self):
        icc = gray_profile(element(b"futu", 1, 3))
        self.assertEqual(self.render(paint(icc, 1, swatch(b".25"), entries=b"/Alternate /DeviceGray")), (64,) * 3)
        self.assertTrue(any("ICC" in warning for warning in self.info["Warnings"]))

    def test_float_components_against_littlecms(self):
        # A conflicting matrix fallback makes it observable which transform the
        # reference CMM selected. ImageCms is used only as a regression oracle.
        xyz = matrix(3, 3, .436041, .385113, .143046, .222485, .716905, .06061,
                     .013920, .097067, .713913, 0, 0, 0)
        fn = segmented([.2, .6, .8], formula(0, 1, .5, 0, .1),
                       sampled(.4, .5), sampled(.9), formula(0, 1, .5, 0, .5))
        reshuffle = clut([2, 2, 2], 3, lambda r, g, b: (b, r, g))
        for transform, target in [(mpe(3, 3, xyz), (188, 137, 0)),
                                  (mpe(3, 3, curves(fn, fn, fn), xyz), (179, 137, 89)),
                                  (mpe(3, 3, reshuffle, xyz), (0, 188, 137))]:
            def colourant(*xyz):
                return b"XYZ " + bytes(4) + fixed(*xyz)
            raw = bytearray(profile(b"RGB ", b"XYZ ", {
                b"D2B1": transform, b"wtpt": colourant(*neutral(1)),
                b"rTRC": curve(), b"gTRC": curve(), b"bTRC": curve(),
                b"rXYZ": colourant(.143046, .06061, .713913), b"gXYZ": colourant(.385113, .716905, .097067),
                b"bXYZ": colourant(.436041, .222485, .013920)}))
            raw[9] = 0x40
            pixel = (128, 64, 0)
            actual = self.render(paint(bytes(raw), 3, TILE, bytes(pixel)))
            self.close(actual, target)
            if os.environ.get("FREESLATE_PDF_ORACLES") == "1":
                from PIL import Image, ImageCms
                source = ImageCms.getOpenProfile(io.BytesIO(raw))
                srgb = ImageCms.createProfile("sRGB")
                reference = ImageCms.profileToProfile(Image.new("RGB", (1, 1), pixel), source,
                                                      srgb, renderingIntent=1, outputMode="RGB")
                self.close(actual, reference.getpixel((0, 0)))

    def test_validator_checks_unused_intents_and_distinguishes_limits(self):
        def validate(tags):
            icc = profile(b"GRAY", b"XYZ ", {b"kTRC": curve(), **tags})
            data = paint(icc, 1, swatch(b".5"))
            self.source.write_bytes(data)
            result = core.probe("validate", self.source, timeout=30)
            return json.loads(result.stdout)
        future = mpe(1, 3, element(b"futu", 1, 3))
        expensive = mpe(1, 3, *([matrix(1, 1, 1, 0)] * 32), xyz_gray())
        self.assertEqual(validate({b"D2B3": mpe(1, 3, xyz_gray())})["Issues"], [])
        for tag in [future, expensive]:
            check = validate({b"D2B3": tag})
            self.assertEqual(check["Outcome"], "Incomplete")
            self.assertTrue(all(i["Severity"] == "Limitation" for i in check["Issues"]))
        for tags in [{b"D2B0": mpe(1, 3, xyz_gray())[:-4]},
                     {b"D2B2": mpe(1, 3, matrix(1, 3, 1, 1, math.inf, 0, 0, 0))},
                     {b"B2D0": mpe(1, 3, xyz_gray())}]:
            check = validate(tags)
            self.assertEqual(check["Outcome"], "ViolationsFound")
            self.assertIn(("color.icc.mpet", 5), [(i["Code"], i["ObjectNumber"]) for i in check["Issues"]])
