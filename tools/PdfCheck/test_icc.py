"""ICCBased PDF fixtures. Generate small profiles directly from the ICC v2/v4 binary layouts."""
from itertools import product
import struct
import unittest
import zlib

import test_pdf as fixtures


def fixed(*values):
    return b"".join(struct.pack(">i", round(v * 65536)) for v in values)


def profile(device, pcs, tags, version=4):
    header = bytearray(132)
    header[8] = version
    # A single forward lookup table describes an input profile. Both
    # directions in the same fixture describe a colour space converter.
    kind = b"prtr" if device == b"CMYK" else b"mntr"
    if b"A2B0" in tags and device in (b"CMYK",b"Lab "):
        kind = b"spac" if b"B2A0" in tags else b"scnr"
    header[12:24] = kind + device + pcs
    header[24:36] = struct.pack(">6H",2020,2,29,12,34,56)
    header[36:40] = b"acsp"
    header[68:80] = fixed(.9642, 1, .8249)
    # Supply the common tags in addition to the transformation under test.
    # Preserve the caller's custom values and the order of its tag entries.
    tags = dict(tags)
    tags.setdefault(b"wtpt",b"XYZ " + bytes(4) + header[68:80])
    def label(text):
        if version == 2:
            raw = text.encode("ascii") + b"\0"
            return b"desc" + bytes(4) + struct.pack(">I",len(raw)) + raw + bytes(78)
        raw = text.encode("utf-16-be")
        return b"mluc" + bytes(4) + struct.pack(">II4sII",1,12,b"enUS",len(raw),28) + raw
    tags.setdefault(b"desc",label("Test profile"))
    tags.setdefault(b"cprt",label("Test data") if version != 2 else b"text" + bytes(4) + b"Test data\0")
    header[128:] = struct.pack(">I", len(tags))
    pos = 132 + 12 * len(tags)
    payload = bytearray()
    for name, tag in tags.items():
        header += struct.pack(">4sII", name, pos + len(payload), len(tag))
        payload += tag + bytes(-len(tag) % 4)
    header[:4] = struct.pack(">I", len(header) + len(payload))
    return bytes(header + payload)


def curve(*points):
    return b"curv" + bytes(4) + struct.pack(">I", len(points)) + b"".join(struct.pack(">H", p) for p in points)


def parametric(kind, *coefficients):
    return b"para" + bytes(4) + struct.pack(">HH", kind, 0) + fixed(*coefficients)


def swapped_rgb():
    def xyz(*v):
        return b"XYZ " + bytes(4) + fixed(*v)
    return profile(b"RGB ", b"XYZ ", {
        b"rXYZ": xyz(.143046, .06061, .713913),
        b"gXYZ": xyz(.385113, .716905, .097067),
        b"bXYZ": xyz(.436041, .222485, .013920),
        b"rTRC": curve(), b"gTRC": curve(0, 16384, 65535), b"bTRC": curve(512)
    })


def legacy_lut(depth, lightness):
    # Four two-point axes. The last axis (black) varies fastest.
    h = (b"mft1" if depth == 8 else b"mft2") + bytes(4) + bytes([4, 3, 2, 0])
    h += fixed(1, 0, 0, 0, 1, 0, 0, 0, 1)
    if depth == 8:
        identity = bytes(range(256))
        def node(v):
            return bytes((round(v * 255), 128, 128))
    else:
        h += struct.pack(">HH", 2, 2)
        identity = b"\0\0\xff\xff"
        def node(v):
            return struct.pack(">HHH", round(v * 65280), 32768, 32768)
    nodes = b"".join(node(lightness(*p)) for p in product(range(2), repeat=4))
    return h + identity * 4 + nodes + identity * 3


def multistage():
    # A squares K. The CLUT outputs neutral L*=100*(1-K). M is identity.
    # The matrix halves L*, then B adds a 10% offset to the output.
    tag = bytearray(b"mAB " + bytes(4) + bytes((4, 3)) + bytes(22))
    def stage(i, payload):
        struct.pack_into(">I", tag, i, len(tag))
        tag.extend(payload)
        tag.extend(bytes(-len(tag) % 4))
    stage(28, curve() * 3 + parametric(0, 2))
    nodes = b"".join(bytes((255*(1-k), 128, 128)) for _, _, _, k in product(range(2), repeat=4))
    stage(24, bytes([2]*4) + bytes(12) + bytes([1, 0, 0, 0]) + nodes)
    stage(20, curve() * 3)
    stage(16, fixed(.5, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0))
    stage(12, parametric(2, 1, 1, 0, .1) + curve() * 2)
    return bytes(tag)


def paint(icc, channels, content, image=None, intent=b"", entries=b""):
    resources = b"/ColorSpace << /C [/ICCBased 5 0 R] >>"
    extra = {5: fixtures.stream(zlib.compress(icc), b"/N %d /Filter /FlateDecode " % channels + entries)}
    if image is not None:
        resources += b" /XObject << /Tile 6 0 R >>"
        extra[6] = fixtures.stream(image, b"/Type /XObject /Subtype /Image /ColorSpace [/ICCBased 5 0 R] "
                                   b"/Width 1 /Height 1 /BitsPerComponent 8 " + intent)
    extra[3] = fixtures.PAGE[:-2] + b"/Resources << " + resources + b" >> >>"
    return fixtures.pdf(content, extra)


def swatch(values):
    return b"/C cs " + values + b" scn 0 0 120 90 re f"


TILE = b"120 0 0 90 0 0 cm /Tile Do"


class TestIcc(unittest.TestCase):
    setUp = fixtures.TestImport.setUp
    render = fixtures.TestImport.render

    def assert_rgb(self, data, expected, tolerance=1):
        actual = self.render(data)
        self.assertFalse(self.info["Warnings"])
        self.assertLessEqual(max(abs(a-b) for a, b in zip(actual, expected)), tolerance, actual)

    def test_matrix_sampled_and_gamma_curves_for_path_and_image(self):
        icc = swapped_rgb()
        self.assert_rgb(paint(icc, 3, swatch(b"1 .5 0")), (0, 137, 255))
        self.assert_rgb(paint(icc, 3, TILE, bytes([0, 0, 128])), (137, 0, 0))

    def test_gray_trc_xyz_and_lab(self):
        for pcs, tag, result in [
            (b"XYZ ", curve(512), 137),
            (b"XYZ ", parametric(1, 2, 1, -.25), 71),
            (b"XYZ ", parametric(3, 2, 1, 0, .5, .6), 137),
            (b"XYZ ", parametric(4, 2, 1, 0, .5, .3, .25, 0), 188),
            (b"Lab ", curve(), 119),
        ]:
            with self.subTest(pcs=pcs, tag=tag):
                icc = profile(b"GRAY", pcs, {b"kTRC": tag})
                self.assert_rgb(paint(icc, 1, swatch(b".5")), (result,) * 3)

    def test_cmyk_lut8_and_lut16(self):
        for depth in (8, 16):
            with self.subTest(depth=depth):
                tag = legacy_lut(depth, lambda c, m, y, k: 1 - .5*c - .5*k)
                icc = profile(b"CMYK", b"Lab ", {b"A2B0": tag}, 2)
                self.assert_rgb(paint(icc, 4, swatch(b".25 0 0 .75")), (119,) * 3)

    def test_cmyk_multistage(self):
        icc = profile(b"CMYK", b"Lab ", {b"A2B0": multistage()})
        self.assert_rgb(paint(icc, 4, swatch(b"0 0 0 .5")), (113,) * 3)

    def test_intent_selection_save_restore_and_image_override(self):
        icc = profile(b"CMYK", b"Lab ", {
            b"A2B0": legacy_lut(16, lambda *p: 0),
            b"A2B1": legacy_lut(16, lambda *p: .5),
            b"A2B2": legacy_lut(16, lambda *p: 1),
        }, 2)
        self.assert_rgb(paint(icc, 4, b"q /Saturation ri /C cs 0 0 0 0 scn 0 0 40 90 re f Q "
                              b"/C cs 0 0 0 0 scn 40 0 40 90 re f "
                              b"/Perceptual ri 0 0 0 0 scn 80 0 40 90 re f"), (119,) * 3)
        self.assertEqual(self.rgb.getpixel((20, 45)), (255,) * 3)
        self.assertEqual(self.rgb.getpixel((100, 45)), (0,) * 3)
        self.assert_rgb(paint(icc, 4, b"/Saturation ri " + TILE, bytes(4), b"/Intent /Perceptual"), (0,) * 3)

    def test_image_lab_profile_range(self):
        # Three B curves are a complete identity mAB transform.
        tag = b"mAB " + bytes(4) + bytes((3, 3, 0, 0)) + struct.pack(">I", 32) + bytes(16) + curve()*3
        icc = profile(b"Lab ", b"Lab ", {b"A2B0": tag})
        self.assert_rgb(paint(icc, 3, TILE, bytes((128, 128, 128)),
                              entries=b"/Range [0 100 -128 127 -128 127]"), (119,) * 3)

    def test_bad_profiles_use_alternate(self):
        rgb = swapped_rgb()
        broken = bytearray(rgb)
        struct.pack_into(">I", broken, 136, 0xfffffff0)
        for icc in (rgb[:-2], broken, profile(b"GRAY", b"XYZ ", {b"kTRC": curve()}),
                    profile(b"RGB ", b"Lab ", {b"A2B0": b"mft1" + bytes(4) + bytes((3, 3, 255)) + bytes(40)})):
            with self.subTest(length=len(icc)):
                self.assertEqual(self.render(paint(icc, 3, swatch(b"1 0 0"), entries=b"/Alternate /DeviceRGB")),
                                 (255, 0, 0))
                self.assertTrue(any("ICC" in w for w in self.info["Warnings"]))

    def test_document_page_and_resource_precedence(self):
        def condition(ref):
            return b"/OutputIntents [<< /Type /OutputIntent /S /GTS_PDFX /DestOutputProfile %d 0 R >>]" % ref
        def destination(lightness):
            lut = legacy_lut(16, lambda *p: lightness)
            return fixtures.stream(profile(b"CMYK", b"Lab ", {b"A2B0": lut}, 2), b"/N 4")
        catalog = fixtures.CATALOG[:-2] + condition(5) + b" >>"
        objects = {1: catalog, 5: destination(0), 6: destination(.5), 7: destination(1)}
        content = b"0 0 0 0 k 0 0 120 90 re f"
        self.assert_rgb(fixtures.pdf(content, objects), (0,) * 3)
        objects[3] = fixtures.PAGE[:-2] + condition(6) + b" >>"
        self.assert_rgb(fixtures.pdf(content, objects), (119,) * 3)
        objects[3] = objects[3][:-2] + b"/Resources << /ColorSpace << /DefaultCMYK [/ICCBased 7 0 R] >> >> >>"
        self.assert_rgb(fixtures.pdf(content, objects), (255,) * 3)

    def test_default_gray_clips_without_remapping_mask_opacity(self):
        page = fixtures.PAGE[:-2] + (b"/Resources << /ColorSpace << /DefaultGray [/ICCBased 5 0 R] >> "
                                     b"/XObject << /Tile 6 0 R >> >> >>")
        icc = profile(b"GRAY", b"XYZ ", {b"kTRC": curve()})
        objects = {3: page, 5: fixtures.stream(icc, b"/N 1 /Range [.25 .75]")}
        self.assert_rgb(fixtures.pdf(b"0 g 0 0 120 90 re f", objects), (137,) * 3)
        gray = fixtures.stream(bytes([128]), b"/Subtype /Image /ColorSpace /DeviceGray /Width 1 /Height 1 /BitsPerComponent 8")
        objects[6] = gray
        self.assert_rgb(fixtures.pdf(TILE, objects), (188,) * 3)
        objects[7] = gray
        objects[6] = fixtures.stream(bytes([255, 0, 0]), b"/Subtype /Image /ColorSpace /DeviceRGB /Width 1 /Height 1 "
                                    b"/BitsPerComponent 8 /SMask 7 0 R")
        self.assert_rgb(fixtures.pdf(TILE, objects), (255, 127, 127))

    def test_defaults_are_scoped_for_forms_and_shared_images(self):
        page = fixtures.PAGE[:-2] + (b"/Resources << /ColorSpace << /DefaultRGB [/ICCBased 5 0 R] >> "
                                     b"/XObject << /Tile 6 0 R /F 7 0 R >> >> >>")
        image = fixtures.stream(bytes([255, 0, 0]), b"/Subtype /Image /ColorSpace /DeviceRGB /Width 1 /Height 1 "
                                b"/BitsPerComponent 8")
        form = fixtures.stream(b"40 0 0 90 40 0 cm /Tile Do", b"/Subtype /Form /BBox [0 0 120 90] "
                               b"/Resources << /XObject << /Tile 6 0 R >> >>")
        content = b"q 40 0 0 90 0 0 cm /Tile Do Q /F Do 1 0 0 rg 80 0 40 90 re f"
        objects = {3: page, 5: fixtures.stream(swapped_rgb(), b"/N 3"), 6: image, 7: form}
        self.assert_rgb(fixtures.pdf(content, objects), (255, 0, 0))
        for x in (20, 100):
            self.assertEqual(self.rgb.getpixel((x, 45)), (0, 0, 255))

    def test_default_rgb_inside_special_spaces(self):
        page = fixtures.PAGE[:-2] + (b"/Resources << /ColorSpace << /DefaultRGB [/ICCBased 5 0 R] "
            b"/Palette [/Indexed /DeviceRGB 0 <ff0000>] /Ink [/Separation /Blue /DeviceRGB "
            b"<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0] /C1 [1 0 0] /N 1 >>] >> >> >>")
        objects = {3: page, 5: fixtures.stream(swapped_rgb(), b"/N 3")}
        for op in [b"/Palette cs 0 scn", b"/Ink cs 1 scn", b"/DeviceRGB cs 1 0 0 sc"]:
            with self.subTest(op=op):
                self.assert_rgb(fixtures.pdf(op + b" 0 0 120 90 re f", objects), (0, 0, 255))


if __name__ == "__main__":
    unittest.main()
