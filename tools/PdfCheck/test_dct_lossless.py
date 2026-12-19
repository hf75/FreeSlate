"""T.81 Annex H lossless Huffman scans and PDF sample processing."""
import base64
import io
import re
import shutil
import subprocess
import unittest

from PIL import Image

import test_dct
import test_pdf as core


def word(n):
    return n.to_bytes(2, "big")


def marker(code, payload):
    return bytes([255, code]) + word(len(payload) + 2) + payload


def compressed(bits):
    bits += "1" * (-len(bits) % 8)
    return int(bits, 2).to_bytes(len(bits) // 8, "big").replace(b"\xff", b"\xff\0")


def jpeg(planes, w, h, p=8, predictor=1, point=0, restart=0, separate=False):
    """Canonical code of length five for every difference category."""
    ids = list(range(1, len(planes) + 1))
    components = b"".join(bytes([i, 0x11, 0]) for i in ids)
    frame = bytes([p]) + word(h) + word(w) + bytes([len(ids)]) + components
    counts = bytes([0] * 4 + [17] + [0] * 11)
    data = b"\xff\xd8" + marker(0xc3, frame) + marker(0xc4, b"\0" + counts + bytes(range(17)))
    if restart:
        data += marker(0xdd, word(restart * w))
    for scan in ([[i] for i in ids] if separate else [ids]):
        selectors = b"".join(bytes([i, 0]) for i in scan)
        data += marker(0xda, bytes([len(scan)]) + selectors + bytes([predictor, 0, point]))
        bits = ""
        for y in range(h):
            first = y == 0 or bool(restart and y % restart == 0)
            if first and y:
                data += compressed(bits) + bytes([255, 0xd0 + (y // restart - 1) % 8])
                bits = ""
            for x in range(w):
                for i in scan:
                    plane = planes[i - 1]
                    pos = y * w + x
                    if first:
                        pred = plane[pos-1] >> point if x else 1 << (p - point - 1)
                    elif x == 0:
                        pred = plane[pos-w] >> point
                    else:
                        a, b, c = (plane[j] >> point for j in (pos-1, pos-w, pos-w-1))
                        pred = [0, a, b, c, a+b-c, a+(b-c)//2, b+(a-c)//2, (a+b)//2][predictor]
                    delta = ((plane[pos] >> point) - pred + 32768) % 65536 - 32768
                    category = abs(delta).bit_length()
                    bits += f"{category:05b}"
                    if 0 < category < 16:
                        bits += format(delta if delta > 0 else (1 << category) - 1 + delta, f"0{category}b")
        data += compressed(bits)
    return data + b"\xff\xd9"


def image(data, size, space=b"/DeviceGray", entries=b"", bits=8):
    tile = test_dct.tile(data, size, space, entries)
    return test_dct.page(tile.replace(b"/BitsPerComponent 8", b"/BitsPerComponent %d" % bits, 1))


class TestLossless(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def png(self, data, mode="L"):
        self.render(data)
        self.assertFalse(self.info["Warnings"])
        encoded = re.search(r'data:image/png;base64,([^"]+)', self.html).group(1)
        with Image.open(io.BytesIO(base64.b64decode(encoded))) as im:
            return im.convert(mode).tobytes()

    def test_predictors_restart_wrap_and_default_jpeg_path(self):
        size = (13, 23)
        values = bytes((x*x + 77*y + 35*x*y) % 256 for y in range(23) for x in range(13))
        for predictor in range(1, 8):
            with self.subTest(predictor=predictor):
                encoded = jpeg([values], *size, predictor=predictor, restart=2)
                self.assertEqual(self.png(image(encoded, size)), values)

    def test_point_transform_and_precision(self):
        for p, point in [(2, 0), (4, 1), (8, 2), (12, 3), (16, 0), (16, 9)]:
            with self.subTest(precision=p, point=point):
                maximum = (1 << p) - 1
                plane = [0, maximum, 0, 1, maximum // 3, 5, maximum*2//3, 2]
                plane = [x & maximum for x in plane]
                data = jpeg([plane], 4, 2, p, 4, point)
                expected = bytes(round((x >> point << point) * 255 / maximum) for x in plane)
                self.assertEqual(self.png(image(data, (4, 2), bits=16 if p > 8 else 8)), expected)

    def test_full_precision_color_key(self):
        data = jpeg([[0, 32768, 32769, 65535]], 4, 1, 16)
        result = self.png(image(data, (4, 1), entries=b"/Mask [32768 32768]", bits=16), "RGBA")
        self.assertEqual(result[3::4], b"\xff\0\xff\xff")

    def test_neutral_chroma_at_different_precisions(self):
        for p in (4, 8, 12, 16):
            midpoint = 1 << (p - 1)
            data = jpeg([[0, (1 << p)-1], [midpoint]*2, [midpoint]*2], 2, 1, p)
            result = self.png(image(data, (2, 1), b"/DeviceRGB", bits=16 if p > 8 else 8), "RGB")
            self.assertEqual(result, b"\0\0\0\xff\xff\xff")

    def test_separate_interleaved_and_adobe_marker(self):
        planes = [bytes((i*33 + c*59) % 256 for i in range(15)) for c in range(3)]
        expected = bytes(v for triple in zip(*planes) for v in triple)
        for separate in (False, True):
            data = jpeg(planes, 5, 3, predictor=6, separate=separate)
            data = data[:2] + marker(0xee, b"Adobe\0\x64\0\0\0\0\0") + data[2:]
            self.assertEqual(self.png(image(data, (5, 3), b"/DeviceRGB"), "RGB"), expected)

    @unittest.skipUnless(shutil.which("ffmpeg"), "optional independent lossless JPEG encoder")
    def test_ffmpeg_interleaved(self):
        # FFmpeg uses an interleaved MCU with two samples per component.
        w, h = 16, 10
        raw = bytes((v * 53 + v*v // 7) % 256 for v in range(w*h*3))
        expected = bytes(v for triple in zip(raw, raw[w*h:], raw[2*w*h:]) for v in triple)
        for predictor in ("1", "2", "3"):
            args = ["ffmpeg", "-v", "error", "-f", "rawvideo", "-pixel_format", "yuvj444p",
                    "-video_size", f"{w}x{h}", "-i", "pipe:0", "-frames:v", "1", "-c:v", "ljpeg",
                    "-pred", predictor, "-f", "image2pipe", "pipe:1"]
            data = subprocess.run(args, input=raw, capture_output=True, check=True, timeout=15).stdout
            result = self.png(image(data, (w, h), b"/DeviceRGB", b"/DecodeParms << /ColorTransform 0 >>"), "RGB")
            self.assertEqual(result, expected)

    def test_malformed_headers_restart_and_truncation(self):
        data = jpeg([[1, 2, 3, 4]], 2, 2, restart=1)
        sos = data.index(b"\xff\xda")
        for invalid in [data[:sos+7] + b"\0" + data[sos+8:],
                        data[:sos+9] + b"\x08" + data[sos+10:],
                        data.replace(b"\xff\xd0", b"\xff\xd1"),
                        data[:sos+11]]:
            self.render(image(invalid, (2, 2)), fail="lossless JPEG")


if __name__ == "__main__":
    unittest.main()
