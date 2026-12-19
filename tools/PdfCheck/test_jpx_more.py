"""JPXDecode, ISO 32000 7.4.9 and ITU-T T.800 Annex I / T.801 Annex M."""
import struct
import unittest

from PIL import Image, features

import test_jpx as jp


def colr(value, priority=0, approximation=0, method=1, ep=b""):
    data = struct.pack(">I", value) if method == 1 else value
    return jp.box(b"colr", struct.pack(">BbB", method, priority, approximation) + data + ep)


def palette(source, formats, rows, payload, mapping=None):
    if mapping is None:
        mapping = b"".join(struct.pack(">HBB", 0, 1, i) for i in range(len(formats)))
    body = struct.pack(">HB", rows, len(formats)) + bytes(formats) + payload
    return jp.replace_header(jp.encode(source), lambda h: h.replace(colr(17), colr(16)) +
                             jp.box(b"pclr", body) + jp.box(b"cmap", mapping))


def wide(values):
    return Image.frombytes("I;16", (len(values), 1), struct.pack("<%dH" % len(values), *values))


@unittest.skipUnless(features.check("jpg_2000"), "Pillow JPEG 2000 encoder required for fixtures")
class TestJpxMore(unittest.TestCase):
    decode = jp.TestJpx.decode
    assertPixels = jp.TestJpx.assertPixels

    def test_jp2_native_index_precision_before_display_scaling(self):
        values = [0, 1, 254, 255, 256, 257, 511, 512, 1022, 1023, 65535]
        source = wide(values)
        colors = [bytes((i % 256, (i >> 8) * 70, 255 - i % 256)) for i in range(1024)]
        data = palette(source, [7, 7, 7], len(colors), b"".join(colors))
        expected = Image.frombytes("RGB", source.size, b"".join(colors[min(i, 1023)] for i in values))
        self.assertPixels(self.decode(data, source.size), expected)

    def test_pdf_indexed_wide_codestream_ignores_jp2_palette(self):
        source = wide([0, 1, 2, 3])
        data = palette(source, [7, 7, 7], 4, bytes(12))
        colors = b"ff0000 00ff00 0000ff 123456"
        entries = b"/ColorSpace [/Indexed /DeviceRGB 3 <" + colors + b">]"
        expected = Image.frombytes("RGB", source.size, bytes.fromhex(colors.decode()))
        self.assertPixels(self.decode(data, source.size, entries), expected)

    def test_jp2_signed_and_unsigned_palette_columns(self):
        source = Image.frombytes("L", (3, 1), b"\0\1\2")
        # Signed two's-complement 10- and 38-bit columns with zero high
        # padding. A one-bit unsigned channel occupies one full byte.
        rows = [(512, 1 << 37, 0), (0, 0, 1), (511, (1 << 37) - 1, 0)]
        columns = b"".join(r.to_bytes(2, "big") + g.to_bytes(5, "big") + bytes([b]) for r, g, b in rows)
        data = palette(source, [0x89, 0xa5, 0], 3, columns)
        expected = Image.frombytes("RGB", source.size, bytes.fromhex("000000 8080ff ffff00"))
        self.assertPixels(self.decode(data, source.size), expected)

    def test_jp2_bad_palette_precision_padding_and_direct_mapping(self):
        source = Image.new("L", (1, 1), 0)
        for data in [palette(source, [38], 1, bytes(5)), palette(source, [2], 1, b"\x80"),
                     palette(source, [7], 1, b"\x01", b"\0\0\0\1")]:
            self.decode(data, source.size, error=True)

    def test_jpx_precedence_quality_and_supported_profile_fallback(self):
        source = Image.new("RGB", (4, 3), (255, 0, 0))
        encoded = jp.encode(source)
        invalid = colr(bytes(200), 3, 1, method=3)
        profile = colr(jp.swapped_rgb(), 1, 1, method=2)
        for specs in [colr(16, -1, 1) + profile, colr(16, 1, 3) + profile, invalid + profile,
                      colr(0xffffffff, 2, 1) + profile]:
            data = jp.replace_header(encoded, lambda h: h.replace(colr(16), specs))
            self.assertPixels(self.decode(data, source.size), Image.new("RGB", source.size, (0, 0, 255)), 1)
        self.assertPixels(self.decode(data, source.size, b"/ColorSpace /DeviceRGB"), source)
        fallback = jp.replace_header(encoded, lambda h: h.replace(colr(16), invalid + colr(0xffffffff)))
        self.assertPixels(self.decode(fallback, source.size), source)

    def test_jpx_first_layer_color_group(self):
        source = Image.new("RGB", (3, 2), (100, 128, 192))
        data = jp.encode(source)
        start = data.index(b"jp2c") - 4
        layer = jp.box(b"jplh", jp.box(b"cgrp", colr(18, 0, 1)))
        mapped = data[:start] + layer + data[start:]
        self.assertPixels(self.decode(mapped, source.size), Image.new("RGB", source.size, (190, 54, 100)))
        self.assertPixels(self.decode(mapped, source.size, b"/ColorSpace /DeviceRGB"), source)

    def test_jpx_cielab_default_and_explicit_parameters(self):
        for a, b, ep in [(128, 96, b""), (128, 128, struct.pack(">7I", 100, 0, 255, 128, 255, 128, 0x00443635))]:
            source = Image.frombytes("RGB", (3, 1), bytes((0, a, b, 128, a, b, 255, a, b)))
            data = jp.replace_header(jp.encode(source), lambda h: h.replace(colr(16), colr(14, ep=ep)))
            # Neutral Lab values with L*=0, ~50, 100 converted to sRGB.
            expected = Image.frombytes("L", source.size, bytes((0, 119, 255)))
            self.assertPixels(self.decode(data, source.size), expected, 1)


if __name__ == "__main__":
    unittest.main()
