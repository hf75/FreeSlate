"""DCTDecode interacting with PDF masks, colour spaces and Decode arrays."""
from io import BytesIO
import unittest

from PIL import Image, ImageChops

import test_pdf as fixtures
from test_icc import swapped_rgb


def jpeg(image, **options):
    out = BytesIO()
    image.save(out, format="JPEG", quality=96, **options)
    return out.getvalue()


def tile(data, size=(17, 15), space=b"/DeviceRGB", entries=b""):
    return fixtures.stream(data, b"/Type /XObject /Subtype /Image /BitsPerComponent 8 "
                           b"/Width %d /Height %d /Filter /DCTDecode /ColorSpace %s " % (*size, space) + entries)


def page(image, extra=None):
    resources = fixtures.PAGE[:-2] + b"/Resources << /XObject << /Tile 5 0 R >> >> >>"
    objects = {3: resources, 5: image}
    if extra is not None:
        objects[6] = extra
    return fixtures.pdf(b"120 0 0 90 0 0 cm /Tile Do", objects)


class TestDct(unittest.TestCase):
    setUp = fixtures.TestImport.setUp
    render = fixtures.TestImport.render

    def assert_rgb(self, data, expected, tolerance=2):
        actual = self.render(data)
        self.assertFalse(self.info["Warnings"])
        self.assertLessEqual(max(abs(a-b) for a, b in zip(actual, expected)), tolerance, actual)

    def test_baseline_rgb_decode_and_icc(self):
        red = jpeg(Image.new("RGB", (17, 15), (255, 0, 0)))
        self.assert_rgb(page(tile(red, entries=b"/Decode [1 0 1 0 1 0]")), (0, 255, 255))
        self.assert_rgb(page(tile(red, space=b"[/ICCBased 6 0 R]"),
                             fixtures.stream(swapped_rgb(), b"/N 3")), (0, 0, 255))

    def test_pdf_color_transform_and_adobe_marker_override(self):
        red = jpeg(Image.new("RGB", (17, 15), (255, 0, 0)))
        disable = b"/DecodeParms << /ColorTransform 0 >>"
        self.assert_rgb(page(tile(red, entries=disable)), (76, 85, 255))
        adobe_ycbcr = b"\xff\xee\0\x0eAdobe\0\x64\0\0\0\0\x01"
        self.assert_rgb(page(tile(red[:2] + adobe_ycbcr + red[2:], entries=disable)), (255, 0, 0))

    def test_color_key_and_jpeg_soft_mask(self):
        gray = jpeg(Image.new("L", (17, 15), 128), progressive=True)
        self.assert_rgb(page(tile(gray, space=b"/DeviceGray", entries=b"/Mask [128 128]")), (255, 255, 255))
        red = jpeg(Image.new("RGB", (17, 15), (255, 0, 0)), progressive=True)
        self.assert_rgb(page(tile(red, entries=b"/SMask 6 0 R"), tile(gray, space=b"/DeviceGray")), (255, 127, 127))

    def test_cmyk_adobe_polarity_is_controlled_by_decode(self):
        data = jpeg(Image.new("CMYK", (17, 15), (0, 255, 255, 0)))
        actual = self.render(page(tile(data, space=b"/DeviceCMYK", entries=b"/Decode [1 0 1 0 1 0 1 0]")))
        self.assertEqual(actual, (255, 0, 0))
        self.assertFalse(any("JPEG" in w for w in self.info["Warnings"]))

    def test_document_output_profile_overrides_jpeg_passthrough(self):
        red = jpeg(Image.new("RGB", (17, 15), (255, 0, 0)))
        catalog = fixtures.CATALOG[:-2] + b"/OutputIntents [<< /S /GTS_PDFA1 /DestOutputProfile 6 0 R >>] >>"
        resources = fixtures.PAGE[:-2] + b"/Resources << /XObject << /Tile 5 0 R >> >> >>"
        objects = {1: catalog, 3: resources, 5: tile(red), 6: fixtures.stream(swapped_rgb())}
        self.assert_rgb(fixtures.pdf(b"120 0 0 90 0 0 cm /Tile Do", objects), (0, 0, 255))

    def test_adobe_ycck(self):
        # Pillow writes inverted channels for a CMYK JPEG. Encode YCbCr red and K=0,
        # then select the Adobe YCCK transform in the APP14 marker.
        data = bytearray(jpeg(Image.new("CMYK", (17, 15), (179, 170, 0, 255))))
        data[data.index(b"Adobe") + 11] = 2
        actual = self.render(page(tile(bytes(data), space=b"/DeviceCMYK")))
        self.assertGreaterEqual(actual[0], 253)
        self.assertLessEqual(max(actual[1:]), 2)
        self.assertFalse(any("JPEG" in w for w in self.info["Warnings"]))

    def test_progressive_refinement_subsampling_and_restart_markers(self):
        image = Image.new("RGB", (120, 90))
        image.putdata([((x*7 + y*13) % 256, (x*x + y) % 256, (4*x ^ 3*y) % 256)
                       for y in range(90) for x in range(120)])
        for progressive, sampling in ((False, 0), (True, 1), (True, 2)):
            with self.subTest(progressive=progressive, sampling=sampling):
                data = jpeg(image, progressive=progressive, optimize=True, subsampling=sampling,
                            restart_marker_blocks=3)
                with Image.open(BytesIO(data)) as decoded:
                    expected = decoded.convert("RGB")
                self.render(page(tile(data, size=image.size, entries=b"/Decode [0 1 0 1 0 1]")))
                self.assertFalse(self.info["Warnings"])
                difference = ImageChops.difference(self.rgb, expected)
                # Independent inverse DCT rounding and chroma interpolation may differ slightly.
                self.assertLessEqual(max(v for _, v in difference.getextrema()), 5)
                self.assertLess(sum(difference.convert("L").tobytes()) / (120*90), 0.6)


if __name__ == "__main__":
    unittest.main()
