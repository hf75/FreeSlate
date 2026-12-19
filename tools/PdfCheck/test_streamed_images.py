"""Large image rows through native raster, SVG and the structural diagnostics."""
import json
import random
import unittest
import zlib

import test_pdf as core
import test_image_extra as images
import test_validation as checks

W, H = 523, 504


def plane(data, rgb, extra=b"", compress=zlib.compress, width=W, height=H, filters=b"/FlateDecode"):
    space = b"/DeviceRGB" if rgb else b"/DeviceGray"
    return images.image(compress(data), b"/ColorSpace " + space + b" /Filter " + filters + b" " + extra, width, height)


def fixture(data, alpha=None, rgb=True, extra=b"", mask_extra=b"", compress=zlib.compress):
    mask = [plane(alpha, False, mask_extra)] if alpha is not None else []
    return images.page(plane(data, rgb, extra + (b" /SMask 6 0 R" if mask else b""), compress), *mask)


class TestRowImages(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    png = images.TestImageExtra.png
    validate = checks.TestValidation.validate

    def test_exact_rgb_and_alpha_across_png_chunks(self):
        random_source = random.Random(771)
        data = random_source.randbytes(W * H * 3)
        mask = random_source.randbytes(W * H)
        pdf = fixture(data, mask)
        self.render(pdf)
        raw = self.png().tobytes()
        self.assertEqual(raw[3::4], mask)
        for channel in range(3):
            self.assertEqual(raw[channel::4], data[channel::3])
        self.assertFalse(self.info["Warnings"])
        self.assertEqual(self.info["Pictures"], 0)
        self.validate(pdf)

    def test_gray_mask_and_no_mask(self):
        for gray in [True, False]:
            for alpha in [None, b"\x80" * (W * H)]:
                with self.subTest(gray=gray, mask=alpha is not None):
                    raw = (b"\x40" if gray else b"\x40\x20\x10") * (W * H)
                    data = fixture(raw, alpha, not gray)
                    self.render(data)
                    expected = ((64, 64, 64) if gray else (64, 32, 16)) + (128 if alpha else 255,)
                    self.assertEqual(self.png().getpixel((W - 1, H - 1)), expected)
                    self.assertEqual(self.info["Pictures"], 0)
                    self.validate(data)

    def test_surplus_samples_and_truncated_streams(self):
        rgb = images.RED * (W * H)
        mask = bytes(W * H)
        self.validate(fixture(rgb + b"x"), "ImageDataLength")
        self.validate(fixture(rgb, mask + b"x"), "MaskDataLength")
        self.validate(fixture(rgb, compress=lambda x: zlib.compress(x) + b"x"), "ImageFlateTail")
        for data in [fixture(rgb[:-1]), fixture(rgb, mask[:-1]), fixture(rgb, compress=lambda x: zlib.compress(x)[:-1])]:
            self.validate(data, "InvalidData")

    def test_transforms_stay_on_general_path(self):
        rgb = images.RED * (W * H)
        mask = b"\xff" * (W * H)
        self.assertEqual(self.render(fixture(rgb, mask, extra=b"/Decode [1 0 1 0 1 0]")), (0, 255, 255))
        self.assertEqual(self.render(fixture(rgb, mask, mask_extra=b"/Decode [1 0]")), (255, 255, 255))
        self.assertEqual(self.render(fixture(rgb, mask, mask_extra=b"/Interpolate true")), (255, 0, 0))

    def test_large_repeated_use_does_not_consume_a_new_budget_each_time(self):
        image = plane(b"\x20" * (W * H), False, b"/DecodeParms [null]", filters=b"[/FlateDecode]")
        data = images.page(image, content=b"120 0 0 90 0 0 cm " + (b"/A Do " * 800))
        self.validate(data)

    def test_page_work_limit_applies_before_expanding_missing_samples(self):
        # A regular single-image limit still applies before starting the streaming decoder.
        image = plane(b"", False, width=10001, height=4000)
        self.source.write_bytes(images.page(image))
        result = core.probe("validate", self.source, timeout=15)
        self.assertEqual(result.returncode, 3, result.stdout)
        self.assertEqual(json.loads(result.stdout)["Outcome"], "Incomplete")
