"""JPEG 2000 integration tests. Pillow generates fixtures and checks pixels only."""
import base64
import io
import json
import os
from pathlib import Path
import random
import re
import struct
import subprocess
import tempfile
import unittest

from PIL import Image, ImageChops, features

from test_icc import swapped_rgb
from test_pdf import CHECK, PAGE, pdf, stream


def encode(source, **options):
    output = io.BytesIO()
    source.save(output, "JPEG2000", **options)
    return output.getvalue()


def pattern(mode, w=97, h=81):
    data = random.Random(2706).randbytes(w*h*len(mode))
    return Image.frombytes(mode, (w, h), data)


def box(name, payload):
    return struct.pack(">I", len(payload)+8) + name + payload


def marker(name, payload):
    return bytes((255, name)) + struct.pack(">H", len(payload)+2) + payload


def replace_header(data, transform):
    header = data.index(b"jp2h")-4
    end = header + struct.unpack_from(">I", data, header)[0]
    return data[:header] + box(b"jp2h", transform(data[header+8:end])) + data[end:]


def single_packet(packed):
    # A 1x1 gray tile, sample 129. Header c021 includes one coding pass
    # (one byte). Move its two header bytes to PPM or PPT, include EPH and
    # keep SOP immediately before the packet body. POC overrides COD.
    raw = encode(Image.new("L", (1, 1), 129), no_jp2=True)
    main = bytearray(raw[:raw.index(b"\xff\x90")])
    main[main.index(b"\xff\x52")+4] |= 6
    main += marker(0x5f, b"\x00\x00\x00\x01\x01\x01\x04")
    packet = b"\xc0\x21\xff\x92"
    if packed == "PPM":
        main += marker(0x60, b"\x00" + struct.pack(">I", len(packet)) + packet)
    extra = marker(0x61, b"\x00" + packet) if packed == "PPT" else b""
    body = extra + b"\xff\x93" + marker(0x91, b"\x00\x00") + b"\x03"
    sot = marker(0x90, struct.pack(">HIBB", 0, 12+len(body), 0, 1))
    return bytes(main + sot + body + b"\xff\xd9")


@unittest.skipUnless(features.check("jpg_2000"), "Pillow JPEG 2000 encoder required for fixtures")
class TestJpx(unittest.TestCase):
    def decode(self, data, size, entries=b"", wrapped=False, error=False):
        page = PAGE[:-2] + b"/Resources << /XObject << /Tile 5 0 R >> >> >>"
        entries += b" /Type /XObject /Subtype /Image /Width %d /Height %d " % size
        if wrapped:
            entries += b"/Filter [/ASCIIHexDecode /JPXDecode]"
            data = data.hex().encode() + b">"
        else:
            entries += b"/Filter /JPXDecode"
        document = pdf(b"120 0 0 90 0 0 cm /Tile Do", {3: page, 5: stream(data, entries)})
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)/"test.pdf"
            path.write_bytes(document)
            command = ["dotnet", os.environ["PDFCHECK_DLL"]] if "PDFCHECK_DLL" in os.environ else CHECK
            run = subprocess.run([*command, "render", path, tmp, "72", "1"], capture_output=True, timeout=30)
            if error:
                self.assertNotEqual(run.returncode, 0)
                self.assertIn(b"JPXDecode", run.stderr)
                return
            self.assertEqual(run.returncode, 0, run.stderr.decode("utf8"))
            self.assertFalse(json.loads(run.stdout)["Warnings"])
            # Compare the embedded PNG at its native resolution, independent of
            # display scaling, premultiplied-alpha rounding or page interpolation.
            html = (Path(tmp)/"page-1.html").read_bytes()
            match = re.search(rb"data:image/png;base64,([A-Za-z0-9+/=]+)", html)
            self.assertIsNotNone(match)
            result = Image.open(io.BytesIO(base64.b64decode(match[1]))).convert("RGBA")
            self.assertEqual(result.size, size)
            return result

    def assertPixels(self, actual, expected, tolerance=0):
        delta = ImageChops.difference(actual, expected.convert("RGBA"))
        for low, high in delta.getextrema():
            self.assertLessEqual(high, tolerance)

    def test_lossless_tiles_precincts_layers_and_progression(self):
        original = pattern("RGB")
        for order in ["LRCP", "RLCP", "RPCL", "PCRL", "CPRL"]:
            with self.subTest(order=order):
                data = encode(original, mct=1, tile_size=(61, 57), progression=order,
                              codeblock_size=(8, 8), precinct_size=(32, 32), quality_layers=[4, 2, 1])
                self.assertPixels(self.decode(data, original.size), original)

    def test_raw_codestream_filter_chain_and_ignored_decode_array(self):
        original = pattern("RGB", 63, 49)
        data = encode(original, no_jp2=True, offset=(7, 5), tile_offset=(3, 2), tile_size=(45, 37))
        entries = b"/ColorSpace /DeviceRGB /Decode [1 0 1 0 1 0]"
        self.assertPixels(self.decode(data, original.size, entries, wrapped=True), original)

    def test_lossy_wavelet_and_color_transform(self):
        for mode in ["L", "RGB"]:
            with self.subTest(mode=mode):
                source = pattern(mode)
                data = encode(source, irreversible=True, mct=int(mode == "RGB"), quality_layers=[8, 4, 2])
                reference = Image.open(io.BytesIO(data))
                self.assertPixels(self.decode(data, source.size), reference, tolerance=1)

    def test_channel_definitions_and_embedded_alpha(self):
        for mode in ["LA", "RGBA"]:
            original = pattern(mode, 37, 39)
            data = encode(original)
            self.assertPixels(self.decode(data, original.size), original.convert("RGB"))
            self.assertPixels(self.decode(data, original.size, b"/SMaskInData 1"), original)
        premultiplied = Image.new("RGBA", (16, 16), (90, 30, 0, 85))
        expected = Image.new("RGBA", (16, 16), (255, 90, 0, 85))
        self.assertPixels(self.decode(encode(premultiplied), expected.size, b"/SMaskInData 2"), expected)

    def test_sixteen_bit_gray(self):
        source = pattern("L", 59, 41)
        wide = Image.frombytes("I;16", source.size, bytes(n for n in source.tobytes() for _ in range(2)))
        self.assertPixels(self.decode(encode(wide), source.size), source)

    def test_jp2_palette(self):
        source = pattern("L", 27, 21).point(lambda n: n % 3)
        colors = bytes.fromhex("ff2a00 13d513 2857be")

        def palette(contents):
            contents = contents.replace(b"colr\x01\x00\x00\x00\x00\x00\x11",
                                        b"colr\x01\x00\x00\x00\x00\x00\x10")
            contents += box(b"pclr", b"\x00\x03\x03\x07\x07\x07" + colors)
            return contents + box(b"cmap", b"".join(struct.pack(">HBB", 0, 1, i) for i in range(3)))

        mapped = replace_header(encode(source), palette)
        expected = Image.frombytes("P", source.size, source.tobytes())
        expected.putpalette(colors)
        self.assertPixels(self.decode(mapped, source.size), expected)

    def test_packed_headers_and_packet_markers(self):
        for mode in ["PPM", "PPT"]:
            self.assertPixels(self.decode(single_packet(mode), (1, 1)), Image.new("L", (1, 1), 129))

    def test_channel_reordering_and_sycc(self):
        source = Image.new("RGB", (9, 7), (100, 128, 192))
        data = encode(source)
        definitions = b"\x00\x03" + b"".join(struct.pack(">HHH", i, 0, 3-i) for i in range(3))
        bgr = replace_header(data, lambda contents: contents + box(b"cdef", definitions))
        self.assertPixels(self.decode(bgr, source.size), Image.new("RGB", source.size, (192, 128, 100)))
        ycc = data.replace(b"colr\x01\x00\x00\x00\x00\x00\x10", b"colr\x01\x00\x00\x00\x00\x00\x12")
        self.assertPixels(self.decode(ycc, source.size), Image.new("RGB", source.size, (190, 54, 100)))
        self.assertPixels(self.decode(ycc, source.size, b"/ColorSpace /DeviceRGB"), source)

    def test_jp2_icc_and_pdf_color_space_precedence(self):
        source = Image.new("RGB", (11, 13), (255, 0, 0))
        srgb = box(b"colr", b"\x01\x00\x00\x00\x00\x00\x10")
        profile = box(b"colr", b"\x02\x00\x00" + swapped_rgb())
        data = replace_header(encode(source), lambda contents: contents.replace(srgb, profile))
        self.assertPixels(self.decode(data, source.size), Image.new("RGB", source.size, (0, 0, 255)), tolerance=1)
        self.assertPixels(self.decode(data, source.size, b"/ColorSpace /DeviceRGB"), source)

    def test_pdf_indexed_preserves_two_bit_samples(self):
        # The level-shifted samples are -2, -1, 0, 1 for both 8 and 2 bits.
        source = Image.frombytes("L", (4, 1), bytes((126, 127, 128, 129)))
        raw = bytearray(encode(source, no_jp2=True))
        raw[raw.index(b"\xff\x51")+40] = 1  # Ssiz: two unsigned bits
        colors = b"ff0000 00ff00 0000ff ffffff"
        entries = b"/ColorSpace [/Indexed /DeviceRGB 3 <" + colors + b">]"
        expected = Image.frombytes("RGB", source.size, bytes.fromhex(colors.decode()))
        self.assertPixels(self.decode(bytes(raw), source.size, entries), expected)

    def test_progression_changes_between_tile_parts(self):
        # A first tile-part containing only blue, followed by a progression
        # covering all components. Blue must not be consumed twice.
        original = Image.new("RGB", (1, 1), (0, 128, 129))
        data = encode(original, no_jp2=True, mct=0)
        raw = data[:data.index(b"\xff\x90")]
        for i, (start, body) in enumerate([(2, b"\xc0\x21\x03"), (0, b"\xdf\x80\x08\x07\x80")]):
            poc = marker(0x5f, struct.pack(">BBHBBB", 0, start, 1, 1, 3, 0))
            tail = poc + b"\xff\x93" + body
            raw += marker(0x90, struct.pack(">HIBB", 0, 12+len(tail), i, 2)) + tail
        self.assertPixels(self.decode(raw + b"\xff\xd9", original.size), original)

    def test_invalid_grid_and_short_packets_are_rejected(self):
        source = pattern("L", 7, 9)
        data = encode(source, no_jp2=True)
        self.decode(data, (8, 9), error=True)
        self.decode(data[:-3], source.size, error=True)


if __name__ == "__main__":
    unittest.main()
