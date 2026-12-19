"""T.81 Annex J hierarchical decoder and ISO 32000 process boundaries."""
from io import BytesIO
import unittest

from PIL import Image

import test_pdf as core
import test_dct
import test_dct_lossless
import test_image_payloads
from test_dct_iso import amplitude
from test_dct_lossless import compressed, image, jpeg, marker, word


def header(w, h, ids=(1,), precision=8):
    return (bytes([precision]) + word(h) + word(w) + bytes([len(ids)]) +
            b"".join(bytes([component, 0x11, 0]) for component in ids))


def begin(w, h, ids=(1,), precision=8):
    return b"\xff\xd8" + marker(0xde, header(w, h, ids, precision))


def direct(w, h, deltas, *, expand=0, channel=1, point=0, precision=8, restart=0):
    # The first lossless frame defines the five-bit Huffman codes. There
    # is no prediction in SOF7, even on the first sample after a restart.
    out = marker(0xdf, bytes([expand])) if expand else b""
    out += marker(0xc7, header(w, h, (channel,), precision))
    if restart:
        out += marker(0xdd, word(restart))
    out += marker(0xda, bytes([1, channel, 0, 0, 0, point]))
    interval = restart or w*h
    for i in range(0, len(deltas), interval):
        if i:
            out += bytes([255, 0xd0+(i//interval-1) % 8])
        out += compressed("".join(amplitude(x, 5) if abs(x) != 32768 else "10000"
                                  for x in deltas[i:i+interval]))
    return out


def dc_frame(levels, *, progressive=False, residual=False, precision=8):
    process = (0xc2 if progressive else 0xc1) + (4 if residual else 0)
    out = marker(process, header(8*len(levels), 8, precision=precision))
    out += marker(0xdb, b"\x00" + bytes([1])*64)
    dc = b"\x00" + bytes([0]*4+[16]+[0]*11) + bytes(range(16))
    ac = b"\x10\x01" + bytes(16)
    out += marker(0xc4, dc + ac)
    out += marker(0xda, b"\x01\x01\x00\x00" + bytes([0 if progressive else 63, 0]))
    bits = ""
    previous = 0
    for level in levels:
        coefficient = level*8 if residual else (level - (1 << (precision-1)))*8
        bits += amplitude(coefficient-previous, 5)
        if not residual:
            previous = coefficient
        if not progressive:
            bits += "0"
    out += compressed(bits)
    if progressive:
        out += marker(0xda, b"\x01\x01\x00\x01\x3f\x00") + compressed("0"*len(levels))
    return out


def hidden(payload, w, h):
    return test_image_payloads.hidden(payload, b"DCTDecode", w, h, b"/BitsPerComponent 8 /ColorSpace /DeviceGray")


class TestHierarchy(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    png = test_dct_lossless.TestLossless.png
    findings = test_image_payloads.TestImagePayloads.findings

    def test_jpeg_hierarchy_lossless_interpolation(self):
        plane = [10, 25, 79, 91]
        base = jpeg([plane], 2, 2)[2:-2]
        # Horizontal first. The four central neighbours average to 51.25,
        # but each pass truncates, as visible in the replicated right column.
        reference = [10, 17, 25, 25, 44, 51, 58, 58, 79, 85, 91, 91, 79, 85, 91, 91]
        deltas = [1, -2, 0, 2]*4
        raw = begin(4, 4) + base + direct(4, 4, deltas, expand=17, point=1, restart=4) + b"\xff\xd9"
        self.assertEqual(self.png(image(raw, (4, 4))), bytes(x+2*d for x, d in zip(reference, deltas)))
        issues = self.findings(hidden(raw, 4, 4))
        self.assertEqual(set(issues), {"DctProcess"})
        self.assertEqual(issues["DctProcess"]["Severity"], "Error")
        left = direct(4, 2, [0]*8, expand=16)
        down = direct(4, 4, [0]*16, expand=1)
        raw = begin(4, 4) + base + left + down + b"\xff\xd9"
        self.assertEqual(self.png(image(raw, (4, 4))), bytes(reference))

    def test_jpeg_hierarchy_lossless_order_and_modulo(self):
        first = jpeg([[13, 14]], 2, 1)[2:-2]
        def component(n, values):
            part = jpeg([values], 2, 1)[2:-2]
            return (part[:10] + bytes([n]) + part[11:]).replace(b"\xff\xda\x00\x08\x01\x01",
                                                               b"\xff\xda\x00\x08\x01"+bytes([n]))
        raw = begin(2, 1, (3, 1, 2)) + first + component(2, [90, 91]) + component(3, [44, 45])
        raw += direct(2, 1, [-2, 2], channel=3) + b"\xff\xd9"
        pdf = image(raw, (2, 1), b"/DeviceRGB", b"/DecodeParms << /ColorTransform 0 >>")
        self.assertEqual(self.png(pdf, "RGB"), bytes([42, 13, 90, 47, 14, 91]))
        raw = begin(4, 1, precision=16) + jpeg([[0, 65535, 0, 32768]], 4, 1, p=16)[2:-2]
        raw += direct(4, 1, [-1, 1, 32768, 32768], precision=16) + b"\xff\xd9"
        self.assertEqual(self.png(image(raw, (4, 1), bits=16)), bytes([255, 0, 128, 0]))

    def test_jpeg_hierarchy_dc_direct_and_final_exact(self):
        for precision in (8, 12):
            factor = 1 << (precision-8)
            start = [120*factor, 99*factor]
            for progressive in (False, True):
                with self.subTest(progressive=progressive, precision=precision):
                    raw = begin(16, 8, precision=precision)
                    raw += dc_frame(start, progressive=not progressive, precision=precision)
                    raw += dc_frame([-10*factor, 5*factor], progressive=progressive, residual=True, precision=precision)
                    raw += direct(16, 8, [-1, 1]*64, precision=precision) + b"\xff\xd9"
                    actual = self.png(image(raw, (16, 8), bits=16 if precision > 8 else 8))
                    maximum = (1 << precision)-1
                    expected = bytes(round((x*factor+d)*255/maximum) for x in (110, 104) for d in [-1, 1]*4)
                    self.assertEqual(actual, expected*8)
                    self.assertNotIn("ImagePayload", self.findings(hidden(raw, 16, 8)))

    def test_jpeg_hierarchy_ac_independent_idct(self):
        # For a single block there is no previous DC predictor. Reuse an
        # independent libjpeg scan as a signed residual by omitting the level
        # shift. The reference is the libjpeg reconstruction plus the offset.
        values = bytes(70+(x*19+y*13) % 110 for y in range(8) for x in range(8))
        for progressive in (False, True):
            packet = test_dct.jpeg(Image.frombytes("L", (8, 8), values), progressive=progressive)
            with Image.open(BytesIO(packet)) as oracle:
                expected = bytes(v-8 for v in oracle.tobytes())
            before, after = (b"\xff\xc2", b"\xff\xc6") if progressive else (b"\xff\xc0", b"\xff\xc5")
            delta = packet[2:-2].replace(before, after, 1)
            raw = begin(8, 8) + dc_frame([120]) + delta + b"\xff\xd9"
            actual = self.png(image(raw, (8, 8)))
            self.assertLessEqual(max(abs(x-y) for x, y in zip(expected, actual)), 1)

    def test_jpeg_hierarchy_arithmetic_differentials(self):
        # An arithmetic zero DC and one EOB both consume zero-valued coding
        # bits for the first block. The encoder can omit trailing zero bytes.
        for code in (0xcd, 0xce):
            raw = begin(8, 8) + dc_frame([111]) + marker(code, header(8, 8))
            raw += marker(0xda, bytes([1, 1, 0, 0, 63 if code == 0xcd else 0, 0]))
            if code == 0xce:
                raw += marker(0xda, b"\x01\x01\x00\x01\x3f\x00") + b"\xc0"
            raw += b"\xff\xd9"
            with self.subTest(code=code):
                self.assertEqual(self.png(image(raw, (8, 8))), bytes([111])*64)

    def test_jpeg_hierarchy_arithmetic_lossless_restart(self):
        # The same independently encoded differences as the SOF11 predictor
        # test. Supply its predictor values in the reference image and use
        # direct signed differences after both arithmetic coder resets.
        samples = [128,127,129,130,129, 128,131,129,17,120, 0,1,2,2,255, 253,254,64,69,67]
        references = [128 if i % 10 == 0 else samples[i-5 if i % 5 == 0 else i-1] for i in range(20)]
        raw = begin(5, 4) + jpeg([references], 5, 4)[2:-2]
        raw += marker(0xcf, header(5, 4)) + marker(0xdd, word(10))
        raw += marker(0xda, b"\x01\x01\x00\x00\x00\x00")
        raw += bytes.fromhex("06362f4074b939e1ffd0ff00bec76e025c69a095e859ffd9")
        self.assertEqual(self.png(image(raw, (5, 4))), bytes(samples))
        self.assertEqual(set(self.findings(hidden(raw, 5, 4))), {"DctProcess"})

    def test_jpeg_hierarchy_structure_and_dnl(self):
        base = jpeg([[40, 50]], 2, 1)[2:-2]
        dnl = base[:5] + word(0) + base[7:] + marker(0xdc, word(1))
        good = begin(4, 1) + dnl + direct(4, 1, [0]*4, expand=16) + b"\xff\xd9"
        self.assertEqual(self.png(image(good, (4, 1))), bytes([40, 45, 50, 50]))
        self.assertEqual(set(self.findings(hidden(good, 4, 1))), {"DctProcess"})
        for invalid in (
                begin(4, 1) + base,
                begin(4, 1) + direct(4, 1, [0]*4),
                begin(4, 1) + base + direct(4, 1, [0]*4),
                begin(4, 1) + base + direct(4, 1, [0]*4, expand=17),
                begin(4, 1) + base + marker(0xdf, b"\x10") + direct(4, 1, [0]*4, expand=16),
                begin(4, 1) + base + direct(4, 1, [0]*4, expand=16, precision=12),
                begin(4, 1) + base + base,
                begin(4, 1) + base + marker(0xdf, b"\x10"),
                begin(4, 1) + base + direct(4, 1, [0]*4, expand=16, channel=2)):
            with self.subTest(length=len(invalid)):
                issues = self.findings(hidden(invalid + b"\xff\xd9", 4, 1))
                self.assertEqual(issues["ImagePayload"]["Severity"], "Error")
                self.assertNotIn("ImagePayloadUnsupported", issues)

    def test_jpeg_entropy_damage_vs_extension(self):
        raw = b"\xff\xd8" + dc_frame([128]) + b"\xff\xd9"
        # Six zero-coded data bits are followed by two one fill bits.
        self.assertEqual(raw[-3], 3)
        issues = self.findings(hidden(raw[:-3]+b"\0\xff\xd9", 8, 8))
        self.assertIn("ImagePayload", issues)
        self.assertNotIn("ImagePayloadUnsupported", issues)
        unknown = raw.replace(b"\xff\xc1", b"\xff\xf7", 1)
        issues = self.findings(hidden(unknown, 8, 8))
        self.assertEqual(issues["ImagePayloadUnsupported"]["Severity"], "Limitation")
        self.assertIn("DctProcess", issues)
        self.assertNotIn("ImagePayload", issues)
