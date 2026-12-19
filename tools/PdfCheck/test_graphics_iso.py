"""PDF 2.0 colour-state and ICC profile tests with generated source data."""
import json
import os
import struct
import unittest

import test_pdf as core
from test_icc import curve, fixed, legacy_lut, profile


STATE = (b"/ExtGState << /On << /UseBlackPtComp /ON >> /Off << /UseBlackPtComp /OFF >> "
         b"/Default << /UseBlackPtComp /Default >> /Abs << /UseBlackPtComp /ON /RI /AbsoluteColorimetric >> "
         b"/Sat << /RI /Saturation >> >> ")
GRAY = profile(b"GRAY", b"XYZ ", {b"kTRC": curve(6554, 65535)})
BOX = b"0 0 120 90 re f"


def pdf20(content, entries=b"", resources=b"", objects=None):
    page = core.PAGE[:-2] + b"/Resources << " + STATE + resources + b" >> " + entries + b" >>"
    data = core.pdf(content, {3: page, **(objects or {})}).replace(b"%PDF-1.7", b"%PDF-2.0")
    identifier = b"<0123456789abcdef0123456789abcdef>"
    return data.replace(b"trailer\n<<", b"trailer\n<< /ID [" + identifier * 2 + b"]")


def icc_swatch(content, icc=GRAY, channels=1, resources=b"", objects=None):
    return pdf20(content, resources=b"/ColorSpace << /C [/ICCBased 5 0 R] >> " + resources,
                 objects={5: core.stream(icc, b"/N %d" % channels), **(objects or {})})


def inverse_cmyk(kind):
    # Constant inverse table representing a fixed local black with K=80%.
    if kind == "mBA":
        bcurves = curve() * 3
        clut = bytes((2, 2, 2)) + bytes(13) + bytes((1, 0, 0, 0)) + bytes((0, 0, 0, 204)) * 8
        header = b"mBA " + bytes(4) + bytes((3, 4, 0, 0))
        return header + struct.pack(">5I", 32, 0, 0, 32+len(bcurves), 32+len(bcurves)+len(clut)) + bcurves + clut + curve() * 4
    header = kind.encode() + bytes(4) + bytes((3, 4, 2, 0)) + fixed(1, 0, 0, 0, 1, 0, 0, 0, 1)
    if kind == "mft1":
        table = bytes(range(256))
        node = bytes((0, 0, 0, 204))
    else:
        header += struct.pack(">HH", 2, 2)
        table = b"\0\0\xff\xff"
        node = struct.pack(">4H", 0, 0, 0, 52428)
    return header + table * 3 + node * 8 + table * 4


class TestGraphicsIso(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def gray(self, x, expected, tolerance=1):
        actual = self.rgb.getpixel((x, 45))
        self.assertLessEqual(max(abs(c - expected) for c in actual), tolerance, (x, expected, actual))

    def test_bpc_existing_fill_stroke_stack_and_absolute(self):
        # The source maps zero to PCS Y=.1, which maps to sRGB 89 without BPC.
        data = icc_swatch(b"/C cs 0 sc /C CS 0 SC 18 w /On gs 0 0 20 90 re f "
                          b"q /Off gs 20 0 20 90 re f Q 50 0 m 50 90 l S "
                          b"/Abs gs 60 0 20 90 re f /RelativeColorimetric ri 80 0 20 90 re f "
                          b"/Default gs 100 0 20 90 re f")
        self.render(data)
        for x, expected in zip(range(10, 120, 20), (0, 89, 0, 89, 0, 89)):
            self.gray(x, expected)
        self.assertFalse(self.info["Warnings"])

    def test_bpc_rescales_xyz_before_srgb_encoding(self):
        self.render(icc_swatch(b"/On gs /C cs .5 sc 0 0 60 90 re f 1 sc 60 0 60 90 re f"))
        self.gray(30, 188)
        self.gray(90, 255)

    def test_bpc_applies_to_default_before_first_colour_operator(self):
        self.render(pdf20(b"/On gs 0 0 60 90 re f /Off gs 60 0 60 90 re f",
                          resources=b"/ColorSpace << /DefaultGray [/ICCBased 5 0 R] >>",
                          objects={5: core.stream(GRAY, b"/N 1")}))
        self.gray(30, 0)
        self.gray(90, 89)

    def test_bpc_shared_image_and_per_image_intent(self):
        image = b"/Subtype /Image /ColorSpace [/ICCBased 5 0 R] /Width 1 /Height 1 /BitsPerComponent 8 "
        shared = core.stream(b"\x00", image)
        absolute = core.stream(b"\x00", image + b"/Intent /AbsoluteColorimetric")
        self.render(icc_swatch(b"q 30 0 0 90 0 0 cm /A Do Q /On gs q 30 0 0 90 30 0 cm /A Do Q "
                               b"q 30 0 0 90 60 0 cm /B Do Q /Off gs q 30 0 0 90 90 0 cm /A Do Q",
                               resources=b"/XObject << /A 6 0 R /B 7 0 R >>", objects={6: shared, 7: absolute}))
        for x, expected in zip(range(15, 120, 30), (89, 0, 89, 89)):
            self.gray(x, expected)

    def test_calgray_off_and_absolute_ignore_blackpoint(self):
        src = b"/ColorSpace << /C [/CalGray << /WhitePoint [.9642 1 .8249] /BlackPoint [.09642 .1 .08249] >>] >>"
        self.render(pdf20(b"/C cs .1 sc /Off gs 0 0 40 90 re f /On gs 40 0 40 90 re f /Abs gs 80 0 40 90 re f", resources=src))
        self.gray(20, 89)
        self.gray(60, 0)
        self.gray(100, 89)

    def test_output_profile_and_inherited_default_in_form(self):
        form = core.stream(b"/On gs " + BOX, b"/Subtype /Form /BBox [0 0 120 90] /Resources << " + STATE + b" >>")
        for extra, device in [(b"/OutputIntents [<< /S /GTS_PDFX /DestOutputProfile 5 0 R >>]", b""),
                              (b"", b"/ColorSpace << /DefaultGray [/ICCBased 5 0 R] >>")]:
            with self.subTest(extra=extra):
                self.render(pdf20(b"0 g /F Do 0 0 60 90 re f", entries=extra,
                                  resources=b"/XObject << /F 6 0 R >> " + device,
                                  objects={5: core.stream(GRAY, b"/N 1"), 6: form}))
                self.gray(30, 89)
                self.gray(90, 0)

    def test_intent_after_colour_and_unknown_fallback(self):
        icc = profile(b"CMYK", b"Lab ", {
            b"A2B0": legacy_lut(16, lambda *p: 0),
            b"A2B1": legacy_lut(16, lambda *p: .5),
            b"A2B2": legacy_lut(16, lambda *p: 1),
        }, 2)
        self.render(icc_swatch(b"/C cs 0 0 0 0 scn /Sat gs 0 0 40 90 re f "
                               b"/Perceptual ri 40 0 40 90 re f /Unspecified ri 80 0 40 90 re f", icc, 4))
        self.gray(20, 255)
        self.gray(60, 0)
        self.gray(100, 119)

    def test_bpc_cmyk_source_uses_perceptual_inverse(self):
        for kind in ("mBA", "mft1", "mft2"):
            with self.subTest(kind=kind):
                icc = profile(b"CMYK", b"Lab ", {b"A2B0": legacy_lut(16, lambda c, m, y, k: 1-.7*k),
                                                 b"B2A0": inverse_cmyk(kind)})
                self.render(icc_swatch(b"/C cs 0 0 0 .8 scn /Off gs 0 0 60 90 re f /On gs 60 0 60 90 re f",
                                       icc, 4))
                self.gray(30, 104)
                self.gray(90, 0)
                self.assertFalse(self.info["Warnings"])

    def test_bad_inverse_retains_forward_transform_and_warns(self):
        icc = profile(b"CMYK", b"Lab ", {b"A2B0": legacy_lut(16, lambda c, m, y, k: 1-.7*k),
                                         b"B2A0": b"mBA " + bytes(8)})
        self.render(icc_swatch(b"/On gs /C cs 0 0 0 1 scn " + BOX, icc, 4))
        self.gray(60, 0)
        self.assertIn("Approximated CMYK black point without perceptual reverse transform", self.info["Warnings"])

    def test_pattern_shading_bpc_is_local(self):
        pattern = (b"<< /Type /Pattern /PatternType 2 /ExtGState << /UseBlackPtComp /ON >> "
                   b"/Shading << /ShadingType 2 /ColorSpace [/ICCBased 5 0 R] /Coords [0 0 120 0] "
                   b"/Function << /FunctionType 2 /Domain [0 1] /N 1 /C0 [0] /C1 [0] >> >> >>")
        self.render(icc_swatch(b"/Pattern cs /P scn 0 0 60 90 re f /C cs 0 sc 60 0 60 90 re f",
                               resources=b"/Pattern << /P 6 0 R >>", objects={6: pattern}))
        self.gray(30, 0)
        self.gray(90, 89)

    def diagnostics(self, data):
        self.source.write_bytes(data)
        p = core.probe("validate", self.source, timeout=30)
        self.assertIn(p.returncode, {0, 1, 3}, p.stderr)
        return {issue["Code"] for issue in json.loads(p.stdout)["Issues"]}

    def test_validate_color_components_and_profiles(self):
        data = pdf20(b"/Bad gs /C cs 0 sc /L cs 1 sc /Index cs 0 sc",
                     resources=(b"/ColorSpace << /C [/ICCBased 5 0 R] "
                                b"/L [/CalGray << /WhitePoint [0 0 0] /BlackPoint [-1 0 1] /Gamma 0 >>] "
                                b"/Index [/Indexed /DeviceRGB 2 <ff000000ff00>] >>"),
                     objects={5: core.stream(GRAY, b"/N 3 /Alternate /DeviceGray /Range [0 1]")})
        data = data.replace(b"/On << /UseBlackPtComp /ON >>", b"/Bad << /UseBlackPtComp /X >>")
        codes = self.diagnostics(data)
        self.assertTrue({"color.bpc", "color.range", "color.icc.alternate", "color.icc.mismatch",
                         "color.white", "color.black", "color.gamma", "color.indexed.lookup"} <= codes, codes)

    def test_validate_devicen_and_shading(self):
        data = pdf20(b"/C cs 0 0 0 scn /S sh",
                     resources=(b"/ColorSpace << /C [/DeviceN [/A /A /None] /DeviceRGB 5 0 R "
                                b"<< /Subtype /NChannel >>] >> /Shading << /S 6 0 R >>"),
                     objects={5: core.stream(b"{ }", b"/FunctionType 4 /Domain [0 1 0 1 0 1] /Range [0 1 0 1 0 1]"),
                              6: (b"<< /ShadingType 3 /Coords [0 0 -1 30 10 5] /Extend [1 0] "
                                  b"/ColorSpace [/Indexed /DeviceRGB 1 <FF00000000FF>] "
                                  b"/Function << /FunctionType 2 /N 1 /Domain [0 1] >> >>")})
        codes = self.diagnostics(data)
        self.assertTrue({"color.devicen.names", "color.devicen.spot", "shading.space", "shading.radius",
                         "shading.extend"} <= codes, codes)

    def test_nchannel_native_additive_process_and_cmyk_subset(self):
        # A deliberately different alternate makes a lost process dictionary
        # visible. Component names need not be the names of the process inks.
        for space, channels, names, samples, expected in (
                (b"/DeviceRGB", b"/A /B /C", b"/A /B /C", b".2 .8 .4", (51, 204, 102)),
                (b"/DeviceGray", b"/A", b"/A", b".8", (204, 204, 204)),
                (b"/DeviceCMYK", b"/C /M /Y /K", b"/Y /C", b".2 .8", (51, 255, 204))):
            with self.subTest(space=space):
                n = len(names.split())
                tint = core.stream(b"{ " + b"pop " * n + b"1 0 0 }",
                                   b"/FunctionType 4 /Domain [" + b"0 1 " * n + b"] /Range [0 1 0 1 0 1]")
                colors = (b"/ColorSpace << /C [/DeviceN [" + names + b"] /DeviceRGB 5 0 R "
                          b"<< /Subtype /NChannel /Process << /ColorSpace " + space +
                          b" /Components [" + channels + b"] >> >>] >>")
                data = pdf20(b"/C cs " + samples + b" scn " + BOX, resources=colors, objects={5: tint})
                self.assertEqual(self.render(data), expected)
                self.assertFalse(any(c.startswith("color.") for c in self.diagnostics(data)))

    def test_indexed_mesh_interpolates_base_values(self):
        # 0 maps to red, 1 maps to green, 2 maps to blue. An interpolated
        # index would be green at the centre, where the base must be purple.
        for kind in (4, 5, 6, 7):
            with self.subTest(kind=kind):
                if kind < 6:
                    vertices = [(0, 0, 0, 0), (0, 255, 0, 255), (0, 0, 255, 0), (1, 255, 255, 255)]
                    stream = b"".join(bytes(row[1:] if kind == 5 else row) for row in vertices)
                else:
                    points = [(0, 0), (85, 0), (170, 0), (255, 0), (255, 85), (255, 170),
                              (255, 255), (170, 255), (85, 255), (0, 255), (0, 170), (0, 85)]
                    if kind == 7:
                        points += [(85, 85), (170, 85), (170, 170), (85, 170)]
                    stream = bytes(1) + b"".join(bytes(p) for p in points) + bytes((0, 255, 255, 0))
                entries = (b"/ShadingType %d /ColorSpace [/Indexed /DeviceRGB 2 <FF000000FF000000FF>]"
                           b" /BitsPerCoordinate 8 /BitsPerComponent 8 /Decode [0 120 0 90 0 2] " % kind)
                entries += b"/VerticesPerRow 2" if kind == 5 else b"/BitsPerFlag 8"
                data = pdf20(b"/S sh", resources=b"/Shading << /S 5 0 R >>", objects={5: core.stream(stream, entries)})
                self.render(data)
                for x in (20, 60, 100):
                    r, g, b = self.rgb.getpixel((x, 45))
                    self.assertLessEqual(abs(b - x / 120 * 255), 3)
                    self.assertEqual(g, 0)
                    self.assertLessEqual(abs(r + b - 255), 1)
                self.assertFalse(self.diagnostics(data))
                if kind in (4, 5) and os.environ.get("FREESLATE_PDF_ORACLES") == "1":
                    import pymupdf
                    with pymupdf.open(stream=data, filetype="pdf") as doc:
                        ref = doc[0].get_pixmap(dpi=72)
                        for x in (20, 60, 100):
                            actual = self.rgb.getpixel((x, 45))
                            self.assertLessEqual(max(abs(a-b) for a, b in zip(actual, ref.pixel(x, 45))), 3)
