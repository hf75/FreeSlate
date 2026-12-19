"""JPEG marker conformance and tolerant rendering of T.81 extended frames."""
import json
import math
import os
import shutil
import subprocess
import unittest

from PIL import Image

import test_pdf as core
import test_dct_lossless
from test_dct import jpeg, page, tile
from test_dct_lossless import compressed, image, marker, word


def amplitude(value, width):
    n = abs(value).bit_length()
    if not n:
        return "0" * width
    encoded = value if value > 0 else (1 << n) + value - 1
    return format(n, f"0{width}b") + format(encoded, f"0{n}b")


def extended(planes, *, ac=0, progressive=False, q=1, refine=False, width=None, height=8):
    """12-bit JPEG with one horizontal row of 8x8 blocks per channel.

    Levels here specify the values after IDCT of the DC coefficient alone.
    The optional AC value is the quantized coefficient at frequency (1, 0).
    """
    count = len(planes)
    components = b"".join(bytes((i+1, 0x11, 0)) for i in range(count))
    frame = b"\x0c" + word(height) + word(width or len(planes[0])*8) + bytes([count]) + components
    data = b"\xff\xd8" + marker(0xc2 if progressive else 0xc1, frame)
    data += marker(0xdb, b"\x10" + 64*word(q))
    # Canonical five-bit codes for all 16 DC categories and four-bit codes
    # for EOB and 14 non-zero AC categories (zero preceding zeros).
    dc = b"\x00" + bytes([0]*4 + [16] + [0]*11) + bytes(range(16))
    table = b"\x10" + bytes([0]*3 + [15] + [0]*12) + bytes(range(15))
    data += marker(0xc4, dc + table)
    scan = bytes([count]) + b"".join(bytes((i+1, 0)) for i in range(count))
    data += marker(0xda, scan + bytes([0, 0 if progressive else 63, int(refine)]))
    dc_bits = correction = ""
    previous = [0]*count
    for blocks in zip(*planes):
        for c, value in enumerate(blocks):
            coefficient = round((value - 2048) * 8 / q)
            initial = coefficient >> int(refine)
            dc_bits += amplitude(initial - previous[c], 5)
            previous[c] = initial
            correction += str(coefficient & 1)
            if not progressive:
                dc_bits += (amplitude(ac, 4) if ac else "") + "0000"
    data += compressed(dc_bits)
    if refine:
        data += marker(0xda, scan + b"\x00\x00\x10") + compressed(correction)
    if progressive:
        for i, plane in enumerate(planes):
            data += marker(0xda, bytes((1, i+1, 0, 1, 63, 0)))
            data += compressed(((amplitude(ac, 4) if ac else "") + "0000") * len(plane))
    return data + b"\xff\xd9"


def as_byte(level):
    return round(max(0, min(4095, level)) * 255 / 4095)


class TestExtendedDct(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    png = test_dct_lossless.TestLossless.png

    def diagnostics(self, data):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertTrue(proc.stdout, proc.stderr)
        return {i["Code"]: i for i in json.loads(proc.stdout)["Issues"] if i["Code"].startswith("Dct")}

    def test_extended_and_progressive_dc_extremes(self):
        # The zero-to-white difference requires category 15. The last MCU
        # straddles both edges of an image with non-integral block dimensions.
        levels = [0, 4095, 2048, 1024, 2791]
        for progressive in (False, True):
            raw = extended([levels], progressive=progressive, width=35, height=7)
            expected = bytes(as_byte(x) for x in levels for _ in range(8))[:35] * 7
            self.assertEqual(self.png(image(raw, (35, 7))), expected)
            self.assertEqual(self.png(image(raw, (35, 7), bits=16)), expected)

    def test_12_bit_ac_categories_and_inverse_quantization(self):
        for q, coefficient in [(1, 13000), (1, -12288), (503, 7), (65535, -1)]:
            # A single horizontal AC coefficient has a closed form IDCT.
            row = bytes(as_byte(round(2048 + q*coefficient*math.cos((2*x+1)*math.pi/16) / math.sqrt(32)))
                        for x in range(8))
            for progressive in (False, True):
                with self.subTest(q=q, ac=coefficient, progressive=progressive):
                    raw = extended([[2048]], ac=coefficient, q=q, progressive=progressive)
                    self.assertEqual(self.png(image(raw, (8, 8))), row * 8)

    def test_12_bit_progressive_dc_refinement(self):
        levels = [2048 - 37, 2048 + 37, 2048 + 3*37]
        raw = extended([levels], progressive=True, refine=True, q=8*37)
        row = bytes(as_byte(x) for x in levels for _ in range(8))
        self.assertEqual(self.png(image(raw, (24, 8))), row * 8)

    def test_12_bit_ycbcr_and_adobe_override(self):
        raw = extended([[2048], [1024], [2560]], progressive=True)
        rgb = [2048 + 1.402*512, 2048 + .344136*1024 - .714136*512, 2048 - 1.772*1024]
        self.assertEqual(self.png(image(raw, (8, 8), b"/DeviceRGB"), "RGB"), bytes(map(as_byte, rgb))*64)
        adobe = marker(0xee, b"Adobe\0\x64\0\0\0\0\0")
        result = self.png(image(raw[:2] + adobe + raw[2:], (8, 8), b"/DeviceRGB",
                                b"/DecodeParms << /ColorTransform 1 >>"), "RGB")
        self.assertEqual(result, bytes(map(as_byte, [2048, 1024, 2560]))*64)

    def test_12_bit_decode_and_color_key(self):
        raw = extended([[2048, 2049]])
        half = round(2048 * 65535 / 4095)
        for bits, key in [(8, 128), (16, half)]:
            data = image(raw, (16, 8), entries=b"/Mask [%d %d] /Decode [1 0]" % (key, key), bits=bits)
            result = self.png(data, "RGBA")
            self.assertEqual(result[3], 0)
            self.assertEqual(result[35], 255 if bits == 16 else 0)
            self.assertEqual(result[32], 127)

    def test_12_bit_extensions_reported_separately(self):
        for progressive in (True, False):
            raw = extended([[2048]], progressive=progressive)
            report = self.diagnostics(image(raw, (8, 8), bits=16))
            self.assertEqual(report["DctPrecision"]["ObjectNumber"], 5)
            self.assertEqual(report["DctSampleSize"]["Severity"], "Error")
            self.assertNotIn("DctMarkers", report)

    def test_dnl_after_first_scan_and_truncated_stream(self):
        raw = jpeg(Image.new("L", (19, 13), 63))
        frame = raw.index(b"\xff\xc0")
        without_height = raw[:frame+5] + b"\0\0" + raw[frame+7:-2]
        dnl = marker(0xdc, word(13))
        data = image(without_height + dnl + b"\xff\xd9", (19, 13))
        self.assertEqual(self.png(data), bytes([63])*19*13)
        self.assertEqual(self.diagnostics(data), {})
        self.assertIn("DctMarkers", self.diagnostics(image(without_height + b"\xff\xd9", (19, 13))))
        self.assertIn("DctDimensions", self.diagnostics(image(without_height + marker(0xdc, word(12)) +
                                                             b"\xff\xd9", (19, 13))))
        self.assertIn("DctMarkers", self.diagnostics(image(raw[:-2], (19, 13))))

    def test_progressive_dnl_and_restart_order(self):
        size = (31, 16)
        raw = jpeg(Image.new("L", size, 91), progressive=True, restart_marker_blocks=1)
        start = raw.index(b"\xff\xc2")
        raw = raw[:start+5] + word(0) + raw[start+7:]
        # Find the first marker whose code is neither a restart nor a
        # stuffed zero byte following the first SOS segment.
        pos = raw.index(b"\xff\xda") + 2
        pos += int.from_bytes(raw[pos:pos+2], "big")
        while True:
            pos = raw.index(b"\xff", pos)
            if raw[pos+1] != 0 and not 0xd0 <= raw[pos+1] <= 0xd7:
                break
            pos += 2
        dnl = marker(0xdc, word(size[1]))
        complete = raw[:pos] + dnl + raw[pos:]
        self.assertEqual(self.png(image(complete, size)), bytes([91]) * 31 * 16)
        self.assertEqual(self.diagnostics(image(complete, size)), {})
        self.assertIn(b"\xff\xd0", complete)
        for invalid in [complete.replace(b"\xff\xd0", b"\xff\xd2", 1),
                        raw[:-2] + dnl + raw[-2:], complete.replace(dnl, dnl+dnl)]:
            self.assertIn("DctMarkers", self.diagnostics(core.pdf(extra={5: tile(invalid, size, b"/DeviceGray")})))

    def test_progressive_version_and_app_markers(self):
        raw = jpeg(Image.new("RGB", (17, 15), "red"), progressive=True, restart_marker_blocks=1)
        # Bogus EOI and SOF3 markers in APP1 belong to the thumbnail only.
        raw = raw[:2] + marker(0xe1, b"\xff\xd9\xff\xc3\0\x0b") + raw[2:]
        data = page(tile(raw))
        self.assertEqual(self.diagnostics(data), {})
        self.assertEqual(self.diagnostics(data.replace(b"%PDF-1.7", b"%PDF-1.3", 1)), {})
        self.assertIn("DctProgressiveVersion", self.diagnostics(data.replace(b"%PDF-1.7", b"%PDF-1.2", 1)))
        self.assertGreaterEqual(self.render(data)[0], 253)
        self.assertIn("data:image/jpeg", self.html)

    def test_mismatched_metadata_in_unused_and_inline_jpegs(self):
        raw = jpeg(Image.new("RGB", (17, 15), "red"))
        unused = tile(raw, (16, 14), b"/DeviceGray", b"/DecodeParms << /ColorTransform 9 >>")
        findings = self.diagnostics(core.pdf(extra={5: unused}))
        for key in ["DctDimensions", "DctComponents", "DctColorTransform"]:
            self.assertEqual(findings[key]["ObjectNumber"], 5)
        inline = core.pdf(b"BI /F /DCT /W 16 /H 15 /CS /RGB /BPC 8 ID " + raw + b" EI")
        self.assertIn("DctDimensions", self.diagnostics(inline))
        self.assertIn("DctFrame", self.diagnostics(core.pdf(extra={5: tile(b"invalid")})))

    @unittest.skipUnless(os.environ.get("FREESLATE_PDF_ORACLES") and shutil.which("ffmpeg"),
                         "optional independent 12-bit FFmpeg comparison")
    def test_ffmpeg_12_bit_jpeg(self):
        cmd = ["ffmpeg", "-v", "error", "-f", "mjpeg", "-i", "pipe:0", "-frames:v", "1",
               "-f", "rawvideo", "-pix_fmt", "gray16le", "pipe:1"]
        for progressive in (False, True):
            for levels, ac in [([0, 4095, 2048, 1024], 0), ([2048], 13000), ([2048], -12288)]:
                raw = extended([levels], ac=ac, progressive=progressive)
                result = self.png(image(raw, (8 * len(levels), 8)))
                out = subprocess.run(cmd, input=raw, capture_output=True, check=True, timeout=15).stdout
                self.assertEqual(len(out), len(result)*2)
                self.assertLessEqual(max(abs(x - y) for x, y in zip(result, out[1::2])), 1)
