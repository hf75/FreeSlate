"""Exercise embedded JBIG2 segments through the public PDF importer. Run after building PdfCheck."""
import struct
import unittest
import zlib

import test_pdf as fixtures


def pack(bits):
    bits += '0' * (-len(bits) % 8)
    return int(bits, 2).to_bytes(len(bits) // 8, "big")


def segment(number, kind, body, refs=b"", page=1, unknown=False):
    header = struct.pack(">IBB", number, kind, len(refs) << 5) + refs
    return header + struct.pack(">BI", page, 0xffffffff if unknown else len(body)) + body


def page(width, height, flags=0x40):
    return segment(3, 48, struct.pack(">IIIIBH", width, height, 0, 0, flags, 0))


def region(width, height, x=0, y=0, op=0):
    return struct.pack(">IIIIB", width, height, x, y, op)


def image(width, height, data, shared=b"", decode=b""):
    resources = b"/Resources << /XObject << /Im 5 0 R >> >> /Contents"
    extra = {3: fixtures.PAGE.replace(b"/Contents", resources)}
    params = (b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /BitsPerComponent 1 "
              b"/Width %d /Height %d " % (width, height)) + decode
    if shared:
        extra[6] = fixtures.stream(zlib.compress(shared), b"/Filter /FlateDecode")
        params += (b"/Filter [/FlateDecode /JBIG2Decode] "
                   b"/DecodeParms [null << /JBIG2Globals 6 0 R >>]")
        data = zlib.compress(data)
    else:
        params += b"/Filter /JBIG2Decode"
    extra[5] = fixtures.stream(data, params)
    content = b"q %d 0 0 %d 0 %d cm /Im Do Q" % (width, height, 90 - height)
    return fixtures.pdf(content, extra)


def mmr8(height, split=False, eof=False):
    # T.6 horizontal first row, then two vertical zero shifts per row.
    # Run pairs are white(0) + black(8) and white(4) + black(4).
    first = '001' + ('1011' + '011' if split else '00110101' + '000101')
    return pack(first + '11' * (height - 1) + ('000000000001' * 2 if eof else ''))


class TestJbig(unittest.TestCase):
    setUp = fixtures.TestImport.setUp
    render = fixtures.TestImport.render

    def check(self, width, height, data, ink, shared=b"", decode=b""):
        self.render(image(width, height, data, shared, decode))
        self.assertFalse(self.info["Warnings"])
        actual = self.rgb.crop((0, 0, width, height)).convert("L").tobytes()
        expected = bytes(0 if ink(x, y) else 255 for y in range(height) for x in range(width))
        self.assertEqual(actual, expected)

    def test_generic_arithmetic_typical_prediction(self):
        # T.88 Annex H, segment 11. The compressed sample describes a two-pixel frame.
        # Both sets of nominal AT positions give the same neighbourhood.
        for header in ("08 03ff fdff 02fe fefe",
                       "18 fe00 00fe feff fffe 01fe 02ff fd00 fc00 02fe 03ff fefe fdff"):
            with self.subTest(header=header):
                bitmap = bytes.fromhex(header + " 04 ee ed 87 fb cb 2b ff ac")
                data = page(54, 44) + segment(4, 39, region(54, 44) + bitmap)
                self.check(54, 44, data, lambda x, y: x < 2 or x >= 52 or y < 2 or y >= 42)

    def test_refine_page_replaces_pixels(self):
        # Deterministic arithmetic payload. Reference values independently rendered with MuPDF.
        expected = bytes.fromhex("7d cc fb 78 ce 9d 52 37")
        for header in (b"\x00" + b"\xff" * 4, b"\x01"):
            with self.subTest(header=header):
                data = page(8, 8, flags=2) + segment(4, 38, region(8, 8) + b"\x01" + mmr8(8, split=True))
                payload = bytes(i * 17 for i in range(10)) + b"\xff\xac"
                data += segment(5, 42, region(8, 8, op=4) + header + payload)
                self.check(8, 8, data, lambda x, y: expected[y] & (128 >> x))

    def test_unknown_length_and_stripes(self):
        bitmap = bytes.fromhex("08 03 ff fd ff 02 fe fe fe 04 ee ed 87 fb cb 2b ff ac")
        data = page(54, 50) + segment(4, 50, struct.pack(">I", 5))
        data += segment(5, 38, region(54, 60, 0, 6) + bitmap + struct.pack(">I", 44), unknown=True)
        self.check(54, 50, data, lambda x, y: y >= 6 and (x < 2 or x >= 52 or y < 8 or y >= 48))

    def test_mmr_xor_clipping_and_pdf_decode(self):
        data = page(13, 9)
        data += segment(4, 38, region(8, 5, 2, 1) + b"\x01" + mmr8(5))
        data += segment(5, 38, region(8, 6, 6, 3, 2) + b"\x01" + mmr8(6))
        self.check(13, 9, data, lambda x, y: (2 <= x < 10 and 1 <= y < 6) == (x >= 6 and y >= 3),
                   decode=b"/Decode [1 0]")

    def test_halftone_mmr_patterns(self):
        patterns = struct.pack(">BBBI", 1, 4, 4, 1) + mmr8(4, split=True)
        shared = segment(1, 16, patterns, page=0)
        grid = struct.pack(">BIIIIHH", 1, 8, 6, 0, 0, 4 << 8, 0)
        body = region(32, 24) + grid + mmr8(6, split=True, eof=True)
        self.check(32, 24, page(32, 24) + segment(4, 22, body, b"\x01"), lambda x, y: x >= 16, shared)

    def test_arithmetic_dictionary_and_aggregate(self):
        # Hand-encoded with T.88 Annex E. The shared dictionary has two
        # 4x5 glyphs, H and I, using template 2. Draw them separately and
        # as one 9x5 aggregate. The S coordinate advances by (width - 1) + 2.
        glyphs = struct.pack(">HbbII", 0x800, 2, -1, 2, 2)
        glyphs += bytes.fromhex("52 a1 f1 99 d7 e1 68 c4 3b 4d fd ff ac")
        shared = segment(2, 0, glyphs, page=0)
        rows = ("100101111", "100100110", "111100110", "100100110", "100101111")
        for aggregate in (False, True):
            with self.subTest(aggregate=aggregate):
                data = page(9, 5)
                if aggregate:
                    combined = struct.pack(">HbbII", 0x1802, 2, -1, 1, 1)
                    combined += bytes.fromhex("52 89 63 a9 e8 24 90 57 6e 7f ff ac")
                    data += segment(4, 0, combined, b"\x02")
                    payload = bytes.fromhex("93 c4 27 7f ff ac")
                else:
                    payload = bytes.fromhex("93 e9 ed 88 7f ff ac")
                text = region(9, 5) + struct.pack(">HI", 16, 1 if aggregate else 2) + payload
                data += segment(5, 6, text, b"\x04" if aggregate else b"\x02")
                self.check(9, 5, data, lambda x, y: rows[y][x] == '1', shared)

    def test_reject_invalid_segments(self):
        invalid = (segment(4, 38, region(99999, 99999) + b"\x01"),
                   segment(4, 38, region(8, 8))[:-1],
                   segment(4, 6, region(8, 8), b"\x02"),
                   segment(4, 0, struct.pack(">HII", 1, 3, 2)))
        for body in invalid:
            with self.subTest(segment=body):
                self.render(image(8, 8, page(8, 8) + body), fail="Invalid JBIG2")

    def test_huffman_symbol_dictionary_and_text(self):
        for custom in (False, True):
            with self.subTest(custom=custom):
                # Height 3, widths 3 and 3, OOB, raw collective bitmap, export both.
                shared = b""
                if custom:
                    table = struct.pack(">Bii", 0, 3, 4) + pack("1000")
                    shared = segment(1, 53, table, page=0)
                body = struct.pack(">HII", 13 if custom else 1, 2, 2)
                body += pack(("0" if custom else "110") + "1110000" + "0" + "111111" + "00000")
                body += bytes([0b01010100, 0b11101000, 0b01010100]) + pack("00000" + "00010")
                shared += segment(2, 0, body, b"\x01" if custom else b"", page=0)
                # Two one-bit IDs. Top-left placement and DS offset 2 put the
                # second glyph four pixels after the first.
                text = region(7, 3) + struct.pack(">HHI", 0x811, 0, 2)
                text += pack("0000" + "0001" + "0000" * 33 + "00")
                text += pack("00" + "00" + "0" * 7 + "0" + "000" + "1" + "01")
                data = page(7, 3) + segment(4, 6, text, b"\x02")
                self.check(7, 3, data, lambda x, y: (x < 3 and (x == 1 or y == 1))
                           or (x >= 4 and (x - 4 == y or x - 4 == 2 - y)), shared)


if __name__ == "__main__":
    unittest.main()
