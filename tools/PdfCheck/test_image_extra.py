"""CCITT framing, decoded sample values and independently sampled PDF masks."""
import base64
import io
import random
import re
import unittest

from PIL import Image

import test_document
import test_pdf as core


EOL = "000000000001"
WHITE = "10011"                 # Eight white pixels
BLACK = "00110101" + "000101"  # Zero white, eight black
DRAW = b"120 0 0 90 0 0 cm /A Do"
RED = b"\xff\0\0"


def pack(bits):
    padded = bits + "0" * (-len(bits) % 8)
    return int(padded, 2).to_bytes(len(padded) // 8, "big")


def image(data, entries, w=1, h=1, bits=8):
    return core.stream(data, b"/Type /XObject /Subtype /Image /Width %d /Height %d /BitsPerComponent %d "
                       % (w, h, bits) + entries)


def page(tile, *extras, resources=b"", content=DRAW):
    entries = b"/Resources << /XObject << /A 5 0 R >> " + resources + b" >>"
    return core.pdf(content, {3: test_document.page(entries), 5: tile,
                              **{n: extra for n, extra in enumerate(extras, 6)}})


def fax(data, height, parameters, width=8):
    return page(image(data, b"/ColorSpace /DeviceGray /Filter /CCITTFaxDecode /DecodeParms << /Columns %d "
                      % width + parameters + b" >>", width, height, 1))


class TestImageExtra(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def png(self):
        data = re.search(r'data:image/png;base64,([^"]+)', self.html).group(1)
        with Image.open(io.BytesIO(base64.b64decode(data))) as source:
            return source.convert("RGBA")

    def test_tiff_strips_mixed_modes_and_nonbyte_width(self):
        # libtiff encodes densely alternating runs, pass and vertical offsets.
        original = Image.frombytes("1", (173, 27), random.Random(52).randbytes(22 * 27))
        for compression, flags, parameters in [
                ("tiff_ccitt", 0, b"/EncodedByteAlign true /EndOfBlock false /Rows 27"),
                ("group3", 0, b""),  # EOL permitted even when not requested
                ("group3", 1, b"/K 2 /EndOfLine true"),
                ("group3", 4, b"/EncodedByteAlign true"),
                ("group3", 4, b"/EndOfLine true /EncodedByteAlign true"),
                ("group3", 5, b"/K 4 /EncodedByteAlign true"),
                ("group3", 5, b"/K 4 /EndOfLine true /EncodedByteAlign true"),
                ("group4", 0, b"/K -1")]:
            with self.subTest(compression=compression, flags=flags):
                out = io.BytesIO()
                original.save(out, format="TIFF", compression=compression, tiffinfo={292: flags} if flags else {})
                with Image.open(out) as tiff:
                    start, size = tiff.tag_v2[273][0], tiff.tag_v2[279][0]
                strip = out.getvalue()[start:start+size]
                self.render(fax(strip, 27, b"/BlackIs1 true " + parameters, 173))
                self.assertEqual(self.png().convert("L").tobytes(), original.convert("L").tobytes())

    def test_long_makeup_codes_and_filter_chain(self):
        # White 2560+2560+64+0, then black 2560+64+1. Width 7809.
        extended = "000000011111"
        line = extended * 2 + "11011" + "00110101" + extended + "0000001111" + "010"
        data = pack(line).hex().encode() + b">"
        self.render(page(image(data, b"/ColorSpace /DeviceGray /Filter [/ASCIIHexDecode /CCITTFaxDecode] "
                               b"/DecodeParms [null << /Columns 7809 /Rows 1 /EndOfBlock false >>]", 7809, 1, 1)))
        self.assertEqual(self.png().convert("L").tobytes(), b"\xff" * 5184 + b"\0" * 2625)

    def test_inline_fax_with_false_end_token(self):
        # T.4 runs 12W 9B 51W 3B 27W 7B happen to begin with the EI delimiter.
        row = "001000" + "000100" + "01010100" + "10" + "0100100" + "00011"
        self.assertTrue(pack(row).startswith(b" EI "))
        for args, footer in [(b"/EndOfBlock false /Rows 1", ""), (b"", EOL * 6)]:
            data = core.pdf(b"120 0 0 90 0 0 cm BI /W 109 /H 1 /BPC 1 /CS /G /F /CCF /DP << "
                            b"/Columns 109 " + args + b" >> ID\n" + pack(row + footer) + b"\r\nEI")
            self.render(data)
            expected = b"".join(bytes([255 if i % 2 == 0 else 0]) * n
                                for i, n in enumerate((12, 9, 51, 3, 27, 7)))
            self.assertEqual(self.png().convert("L").tobytes(), expected)

    def test_mixed_tags_without_eols_and_termination(self):
        rows = "1" + BLACK + "011" + "1" + WHITE + "01"
        rtc = (EOL + "1") * 6
        self.render(fax(pack(rows + rtc + "1111111"), 4, b"/K 2 /Rows 1"))
        self.assertEqual(self.png().convert("1").tobytes(), b"\0\0\xff\xff")
        self.render(fax(pack(rows + "1111111"), 4, b"/K 2 /Rows 4 /EndOfBlock false /BlackIs1 true"))
        self.assertEqual(self.png().convert("1").tobytes(), b"\xff\xff\0\0")

    def test_byte_aligned_rows_and_end_markers(self):
        for parameters, rows, end in [
                (b"", [WHITE, BLACK, BLACK, WHITE], EOL * 6),
                (b"/EndOfLine true", [EOL + code for code in (WHITE, BLACK, BLACK, WHITE)], EOL * 6),
                (b"/K -1", ["1", "001" + BLACK, "11", "0001"], EOL * 2)]:
            with self.subTest(parameters=parameters):
                data = b"".join(map(pack, rows)) + pack(end) + b"\xff"
                self.render(fax(data, 4, parameters + b" /EncodedByteAlign true"))
                self.assertEqual(self.png().convert("1").tobytes(), b"\xff\0\0\xff")

    def test_damaged_rows_reuse_valid_then_white(self):
        # A run of nine white pixels overruns the eight-column line.
        data = pack("".join(EOL + code for code in (BLACK, "10100", "10100", BLACK)) + EOL * 6)
        self.render(fax(data, 4, b"/EndOfLine true /DamagedRowsBeforeError 2"))
        self.assertEqual(self.png().convert("1").tobytes(), b"\0\0\xff\0")
        self.assertTrue(any("2 damaged" in w for w in self.info["Warnings"]))
        for parameters in (b"/EndOfLine true /DamagedRowsBeforeError 1", b"/DamagedRowsBeforeError 2"):
            self.render(fax(data, 4, parameters), fail="CCITT")

    def test_required_eol_short_data_and_row_count(self):
        self.render(fax(pack(WHITE), 1, b"/EndOfLine true"), fail="CCITT")
        self.render(fax(pack(WHITE + EOL * 6), 2, b""), fail="Short PDF image")
        self.render(fax(pack(WHITE + BLACK), 2, b"/EndOfBlock false /Rows 1"), fail="Short PDF image")
        self.render(fax(pack("00000111"), 1, b"/K -1"), fail="CCITT")

    def test_uncompressed_extensions(self):
        for mode, header in [(b"", "000000001111"), (b"/K -1", "0000001111")]:
            bits = header + "01" + "1" + "01" + "00000000010"
            self.render(fax(pack(bits), 1, mode + b" /BlackIs1 true"))
            self.assertEqual(self.png().convert("1").tobytes(), b"\x68")

    def test_explicit_mask_at_higher_resolution(self):
        for decode, colors in [(b"", [255, 0]), (b"/Decode [1 0]", [0, 255])]:
            self.render(page(image(RED, b"/ColorSpace /DeviceRGB /Mask 6 0 R"),
                             image(b"\x40\x80", b"/ImageMask true " + decode, 2, 2, 1)))
            for y, expected in [(15, colors[::-1]), (75, colors)]:
                self.assertEqual([self.rgb.getpixel((x, y))[1] for x in (10, 100)], expected)
            self.assertIn("<mask", self.html)

    def test_soft_mask_has_its_own_interpolation(self):
        for width in (1, 2):
            self.render(page(image(RED * width, b"/ColorSpace /DeviceRGB /SMask 6 0 R", width),
                             image(b"\xff\0", b"/ColorSpace /DeviceGray /Interpolate true /Decode [1 0]", 2)))
            for x, expected in [(10, 255), (45, 189), (60, 125), (75, 62), (110, 0)]:
                self.assertAlmostEqual(self.rgb.getpixel((x, 45))[1], expected, delta=3)
            self.assertEqual(self.html.count('image-rendering="pixelated"'), 1)

    def test_rotated_mask_uses_image_transform(self):
        self.render(page(image(RED, b"/ColorSpace /DeviceRGB /Mask 6 0 R"),
                         image(b"\x40", b"/ImageMask true", 2, 1, 1),
                         content=b"0 90 -120 0 120 0 cm /A Do"))
        self.assertEqual([self.rgb.getpixel((60, y)) for y in (15, 75)],
                         [(255, 255, 255), (255, 0, 0)])

    def test_matte_before_cmyk_conversion(self):
        # Half opacity over zero ink. Original C=1, K=0.5. Removing a
        # converted RGB background would leave cyan contaminated with red.
        self.render(page(image(bytes([128, 0, 0, 64]), b"/ColorSpace /DeviceCMYK /SMask 6 0 R"),
                         image(b"\x80", b"/ColorSpace /DeviceGray /Matte [0 0 0 0]")))
        self.assertEqual(self.png().getpixel((0, 0)), (0, 128, 128, 128))

    def test_decoded_index_can_exceed_sample_range(self):
        palette = b"/ColorSpace [/Indexed /DeviceRGB 3 <ff000000ff000000ffff00ff>] /Decode [0 3]"
        self.render(page(image(b"\x40", palette, 2, 1, 1)))
        self.assertEqual([self.rgb.getpixel((x, 45)) for x in (10, 100)], [(255, 0, 0), (255, 0, 255)])

    def test_matte_after_decode_preserves_sixteen_bit_opacity(self):
        # Inverted Decode on both planes. The unblended color is exactly
        # 100/200 even though coverage rounds to a single 8-bit step.
        self.render(page(image((65535 - 100).to_bytes(2, "big"),
                               b"/ColorSpace /DeviceGray /Decode [1 0] /SMask 6 0 R", bits=16),
                         image((65535 - 200).to_bytes(2, "big"),
                               b"/ColorSpace /DeviceGray /Decode [1 0] /Matte [0]", bits=16)))
        r, g, b, a = self.png().getpixel((0, 0))
        self.assertTrue(127 <= r == g == b <= 128)
        self.assertEqual(a, 1)

    def test_image_soft_mask_replaces_graphics_mask(self):
        self.render(page(image(RED, b"/ColorSpace /DeviceRGB /SMask 6 0 R /Mask [255 255 0 0 0 0]"),
                         image(b"\xff", b"/ColorSpace /DeviceGray"),
                         core.stream(b"", b"/Subtype /Form /BBox [0 0 120 90] /Group << /S /Transparency >>"),
                         resources=b"/ExtGState << /M << /SMask << /S /Alpha /G 7 0 R >> /ca 0.5 >> >>",
                         content=b"/M gs " + DRAW))
        self.assertEqual(self.rgb.getpixel((60, 45)), (255, 127, 127))

    def test_tiling_pattern_stencil(self):
        tile = core.stream(b"1 0 0 rg 0 0 10 20 re f 0 0 1 rg 10 0 10 20 re f",
                           b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 "
                           b"/XStep 20 /YStep 20 /BBox [0 0 20 20] /Resources << >>")
        self.render(page(image(b"\x40", b"/ImageMask true", 2, 1, 1), tile,
                         resources=b"/Pattern << /P 6 0 R >>", content=b"/Pattern cs /P scn " + DRAW))
        self.assertEqual([self.rgb.getpixel((x, 45)) for x in (5, 15, 85)],
                         [(255, 0, 0), (0, 0, 255), (255, 255, 255)])
        self.assertIn("<pattern", self.html)
        self.assertIn("<mask", self.html)


if __name__ == "__main__":
    unittest.main()
