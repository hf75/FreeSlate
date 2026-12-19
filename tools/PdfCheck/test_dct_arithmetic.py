"""T.81 Annexes D/F/G/H arithmetic JPEG via PDF image streams."""
import base64
from io import BytesIO
import unittest

from PIL import Image

import test_pdf as core
import test_dct_iso
import test_dct_lossless
from test_dct_lossless import image, marker

# Independently encoded with libjpeg-turbo. Input sample at zero-based
# (x,y,channel) = (11*x + 35*y + 75*channel + 9*x*y) mod 2^precision.
# Quality 83, unless noted. 19x9 gray, 19x17 RGB 4:2:0, DRI=1 for RGB.
# CUSTOM and PROGRESSIVE use L=1 U=4 Kx=19. WIDE uses 9x8 gray, 12 bits,
# quality 90, L=3 U=8 Kx=33. CMYK is constant (0,255,255,0), quality 85.
GRAY = base64.b64decode(
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAUEBAUEAwUFBAUGBgUGCA4JCAcHCBEMDQoOFBEVFBMRExMWGB8bFhceFxMTGyUc"
    "HiAhIyMjFRomKSYiKR8iIyL/yQALCAAJABMBAREA/8wABgAQEAX/2gAIAQEAAD8A/os0EaKtOgzoWjiUyrZ2car6bJhztxad"
    "1hcknS76wNC4tINfq0KnXmIcb4XJqYPw3HndXyrXoT3d3gLu6fS1Vs92MFQn8zHaT9VPU9rAtYHfawB/obdSdCyEBZN0SBz6"
    "Cr9+MTPju6pdEyI/4Tt4wfiRBuhfMPVUZ4YOdDxGXaZbjMhZjepfNHRI6wNjwKe1I/4jPJ+v/wDsIrpioo8wIsoA9kJBmdRN"
    "l6pYgf8AQN+jN4qA/9k=")

COLOR = base64.b64decode(
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAUEBAUEAwUFBAUGBgUGCA4JCAcHCBEMDQoOFBEVFBMRExMWGB8bFhceFxMTGyUc"
    "HiAhIyMjFRomKSYiKR8iIyL/2wBDAQYGBggHCBAJCRAiFhMWIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIi"
    "IiIiIiIiIiIiIiIiIiL/yQARCAARABMDASIAAhEBAxEB/8wACgAQEAUBEBEF/90ABAAB/9oADAMBAAIRAxEAPwCdLpZ7P6Ke"
    "QvDTXZVPOnss1vf14/nvsJwENLt63lrUux6YwBSoln1L4lnE7KktY1oPdAF6OjMOATyccortwQVSqFHYgKdC2DxzhqeKrro0"
    "P1onA13Q7lHZ+TSQXB9oHAWgxut/RMefwJ5tazM++ZNsGRzUKfJa8fGz9a6e+nuvsnu2dgFkvUTAEfkqrDYSXdXH7xHgOSQS"
    "01fV+Ej9SRCFdyuL2/C6g75xFWkvW2sWLlYRWIANblKXFOr/0MChVVduqvUOj3Wogt1O7oE5SofcG+ozwtIQGctinEDevRjb"
    "cxn7HYEvf899fgokpqwFkuIrdj5S5qAmy4hKvIzcppZk+eIE2S7aNHh0Xh7xZ2u/CgBgfn2mCOSFynLMBjc/qrIOIP/R/osw"
    "iXlndtv/AOBCTw03ptIuWcOegFEXasThCu38A+NDodHBZZQ953LsgP/S/wClafXTAJrXpBOtK0obV4m4DtbA88jZVgXoha9l"
    "AXfA/9k=")

PROGRESSIVE = base64.b64decode(
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAUEBAUEAwUFBAUGBgUGCA4JCAcHCBEMDQoOFBEVFBMRExMWGB8bFhceFxMTGyUc"
    "HiAhIyMjFRomKSYiKR8iIyL/2wBDAQYGBggHCBAJCRAiFhMWIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIiIi"
    "IiIiIiIiIiIiIiIiIiL/ygARCAARABMDASIAAhEBAxEB/8wABgBBAUH/3QAEAAH/2gAMAwEAAhADEAAAAS1mPYD/0Lst/9H8"
    "6I+ugP/S/wBJ95lacP/MAAQQE//aAAgBAQABBQIYIl7/0A+9Bf/RnlD/0ifdQP/TF67R/9QPO//VFuj/1hmtgP/XONdA/8wA"
    "BBET/9oACAEDAQE/ARKYhgwg/9CHZbLXkOjyp6WA/9E8JNpI325S/9I4EMOxNP/MAAQRE//aAAgBAgEBPwEglcfE6AAAAAAT"
    "/9Btp1C6ItJc/9E4EMNH7WeQYP/SFZJFPpH7gP/MAAQQE//aAAgBAQAGPwKUVXG1HBktqBsJ+v/QFwAF4OShdbD/0Xq8R/N5"
    "fuSA/9Inb+7qoy6Q5uIcrgmA/9NJMcTAXCIg/9R1hYPQ/wD7GYD/1UwrM5WzQP/WGZDUXtrg/9dMVZ5L/8wABBAT/9oACAEB"
    "AAE/IbBVQifUyyJijYGA/9DSgooWqhJauYp+/9GvJOLac1V/KP/SZNfBsrJR+8qH/9PrluKPUpt4Up4h6LD/1Bzk0P8A3TEA"
    "skT/1VcSEuD/1lyz4sj/11cSEsz/2gAMAwEAAgADAAAAEID/0KT/0Vj/0vb/zAAEERP/2gAIAQMBAT8Qqdep9kN0G/lNa6WN"
    "k/D/0L87KWh8+fV0EzD/0UvI0Pj/0qiz6A1A/8wABBET/9oACAECAQE/EO6voha9OE2lQ7kJwP/QzCrSwxXdQtgYQP/RUXBC"
    "yP/SS8uh9//MAAQQE//aAAgBAQABPxBk8XqxjN3HltuQ/9B3pnCl/izOjoNi5f/Rf8Y9dvmGHYn4/9KviwZhNd8FAfc66P/T"
    "O56kB9pNbRrR+CL/1PMRXOLgjO4B6+kIgP/VpeRoiP/WrliJEP/XrlW4EP/Z")

CUSTOM = base64.b64decode(
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAUEBAUEAwUFBAUGBgUGCA4JCAcHCBEMDQoOFBEVFBMRExMWGB8bFhceFxMTGyUc"
    "HiAhIyMjFRomKSYiKR8iIyL/yQALCAAJABMBAREA/8wABgBBEBP/2gAIAQEAAD8A/os0EaKtOgzoapu+n1y8LovFHcWglxpu"
    "CvfsEUrA/wC0NC90GiloQJeYhtD/AJJlc1xuPO6y6pKzOC8rpOqP7KwZohwc4ACeZCLQrpiuQNyW9VOpmi1c5T+Co4PR8XF5"
    "8b817GukuVzyEonq3pIEvwOZbZTUoTgReUHgHe1BEf0X/wA4w8YXOdBDKGd72BjFtDXB3/0hC2P/AIGjgHYxLIFwhT6dwMrw"
    "4qP+TzsjRaOFdk47eUD/2Q==")

WIDE = base64.b64decode(
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQ"
    "ERMUFRUVDA8XGBYUGBIUFRT/ygALDAAIAAkBAREA/8wABACD/9oACAEBAAAAAf8A/bhPSP/MAAQQIf/aAAgBAQABBQIWmYHg"
    "BR7y+CD/zAAEECH/2gAIAQEABj8CE6eJCcD9nxBLZP/MAAQQIf/aAAgBAQABPyHhZ+RhH0D/2gAIAQEAAAAQgP/MAAQQIf/a"
    "AAgBAQABPxC0D3gURk7cklj/2Q==")

WIDE_HUFF = base64.b64decode(
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQ"
    "ERMUFRUVDA8XGBYUGBIUFRT/wQALDAAIAAkBAREA/8QAFQABAQAAAAAAAAAAAAAAAAAACQ3/xAAiEAAABAQHAAAAAAAAAAAA"
    "AAAAERIUCQoVGBomRGFnpOH/2gAIAQEAAD8AmvsHyWhu7omVXrpGnUZlsH+wGHHfT8H/2Q==")

CMYK = base64.b64decode(
    "/9j/7gAOQWRvYmUAZAAAAAAA/9sAQwAFAwQEBAMFBAQEBQUFBgcMCAcHBwcPCwsJDBEPEhIRDxERExYcFxMUGhURERghGBod"
    "HR8fHxMXIiQiHiQcHh8e/8kAFAgACAAIBEMRAE0RAFkRAEsRAP/MAAYAEBAF/9oADgRDAE0AWQBLAAA/AP8A6AiBhWRXWP/Z")


class TestArithmeticDct(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    png = test_dct_lossless.TestLossless.png
    diagnostics = test_dct_iso.TestExtendedDct.diagnostics

    def test_jpeg_arithmetic_sequential_default_and_explicit_tables(self):
        # SOI establishes the initial DAC values, even if DAC is absent.
        dac = marker(0xcc, b"\x00\x10\x10\x05")
        self.assertIn(dac, GRAY)
        expected = self.png(image(GRAY, (19, 9)))
        self.assertGreater(len(set(expected)), 70)
        for raw in (GRAY.replace(dac, b""), CUSTOM):
            self.assertEqual(self.png(image(raw, (19, 9))), expected)
        self.assertEqual(self.png(image(CUSTOM, (19, 9), entries=b"/Decode [1 0]")),
                         bytes(255-v for v in expected))

    def test_jpeg_arithmetic_progression_restarts_and_subsampling(self):
        self.assertGreater(PROGRESSIVE.count(b"\xff\xda"), 5)
        self.assertIn(b"\xff\xd0", PROGRESSIVE)
        self.assertIn(b"\xff\x00", PROGRESSIVE)
        channels = []
        for raw in (COLOR, PROGRESSIVE):
            samples = self.png(image(raw, (19, 17), b"/DeviceRGB"), "RGB")
            self.assertNotIn("data:image/jpeg", self.html)
            self.assertEqual(len(samples), 19*17*3)
            channels.append(samples)
        self.assertEqual(channels[0], channels[1])

    def test_jpeg_arithmetic_independent_pixels(self):
        for raw in (GRAY, CUSTOM, COLOR, PROGRESSIVE):
            with Image.open(BytesIO(raw)) as oracle:
                try:
                    expected = oracle.tobytes()
                except OSError as ex:
                    self.skipTest(f"Pillow build without arithmetic JPEG decoding: {ex}")
                space = b"/DeviceRGB" if oracle.mode == "RGB" else b"/DeviceGray"
                actual = self.png(image(raw, oracle.size, space), oracle.mode)
                self.assertEqual(len(actual), len(expected))
                # Floating-point IDCT and centre-aligned chroma interpolation
                # vs libjpeg's integer IDCT and fancy upsampling.
                self.assertLessEqual(max(abs(a-b) for a, b in zip(actual, expected)), 3)

    def test_jpeg_arithmetic_wide_coefficients(self):
        for bits in (8, 16):
            expected = self.png(image(WIDE_HUFF, (9, 8), bits=bits))
            self.assertEqual(self.png(image(WIDE, (9, 8), bits=bits)), expected)
        self.assertIn("DctPrecision", self.diagnostics(image(WIDE, (9, 8))))

    def test_jpeg_arithmetic_cmyk_and_color_key(self):
        self.assertEqual(self.render(image(CMYK, (8, 8), b"/DeviceCMYK")), (255, 0, 0))
        masked = image(CMYK, (8, 8), b"/DeviceCMYK", b"/Mask [0 0 255 255 255 255 0 0]")
        self.assertEqual(self.render(masked), (255, 255, 255))

    def test_jpeg_arithmetic_lossless_prediction_and_restarts(self):
        # SOF11 fixtures made by encoding known samples with predictor 1.
        # The interval for each binary decision was accumulated with exact
        # integers, selecting a whole-byte code inside the final interval.
        # Exercise all five neighbour categories in Table H.3, DRI=10.
        raw = bytes.fromhex("ffd8ffcb000b080004000501011100ffdd0004000affda0008010100010000"
                            "06362f4074b939e1ffd0ff00bec76e025c69a095e859ffd9")
        samples = [128,127,129,130,129, 128,131,129,17,120, 0,1,2,2,255, 253,254,64,69,67]
        self.assertEqual(self.png(image(raw, (5, 4))), bytes(samples))
        wide = bytes.fromhex("ffd8ffcb000b100003000401011100ffda0008010100010000ff00ff00c1d369"
                             "fdd4f68615ecd6bce8f4c4f48d4b771a01876c58ffd9")
        values = [0,65535,1,32769,2,17,128,42,11050,61342,21000,32768]
        self.assertEqual(self.png(image(wide, (4, 3), bits=16)), bytes(round(v*255/65535) for v in values))

    def test_jpeg_arithmetic_lossless_shared_model_and_point_transform(self):
        # Three components share table 0 and retain independent neighbours.
        raw = bytes.fromhex("ffd8ffcb00110a0006000403011100021100031100ffdd00040008ffda000c"
                            "03010002000300010002ff00bd1d573721e36221c9740ff35a7cfe1904d3de"
                            "060c89ae83ffd0ff00ca79dace5131adb6dc9740ff0035a7cfe1904d3de060c"
                            "9778dac69ffd1ff00cf73260041a22c2f357e4f45b44f9fc3209a7bc0c1dec69e18c31bffd9")
        expected = bytes(round((i * 45 % 1024 & ~3)*255/1023) for i in range(72))
        pdf = image(raw, (4, 6), b"/DeviceRGB", b"/DecodeParms << /ColorTransform 0 >>")
        self.assertEqual(self.png(pdf, "RGB"), expected)

    def test_jpeg_arithmetic_invalid_conditioning(self):
        start = GRAY.index(b"\xff\xcc")
        end = GRAY.index(b"\xff\xda")
        for payload in (b"", b"\0", b"\x04\x10", b"\0\x12", b"\x10\0", b"\x10\x40"):
            bad = GRAY[:start] + marker(0xcc, payload) + GRAY[end:]
            self.assertIn("DctMarkers", self.diagnostics(image(bad, (19, 9))))
        self.render(image(bad, (19, 9)), fail="arithmetic JPEG")

    def test_jpeg_arithmetic_broken_restarts_and_truncated_scan(self):
        for invalid in (COLOR.replace(b"\xff\xd0", b"\xff\xd6", 1), COLOR[:-2],
                        PROGRESSIVE[:PROGRESSIVE.index(b"\xff\xda")+15]):
            self.render(image(invalid, (19, 17), b"/DeviceRGB"), fail="arithmetic JPEG")

    def test_jpeg_arithmetic_progressive_version(self):
        data = image(PROGRESSIVE, (19, 17), b"/DeviceRGB")
        self.assertEqual(self.diagnostics(data), {})
        self.assertIn("DctProgressiveVersion", self.diagnostics(data.replace(b"%PDF-1.7", b"%PDF-1.2", 1)))
        self.assertIn("DctProcess", self.diagnostics(image(GRAY, (19, 9))))
