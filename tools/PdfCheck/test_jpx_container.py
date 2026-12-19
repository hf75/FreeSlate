"""JPX baseline packaging, layer selection and edition-dependent PDF handling."""
import struct
import unittest

from PIL import Image, features

import test_pdf as core
import test_image_payloads as payload
import test_jpx as jp
from test_jpx import box, encode
from test_jpx_more import colr


def parts(source):
    data = encode(source)
    split = data.index(b"jp2h")-4
    end = data.index(b"jp2c")-4
    return data[split:end], data[end+8:]


def filetype(baseline=True):
    return (box(b"jP  ", b"\r\n\x87\n") +
            box(b"ftyp", b"jpx " + bytes(4) + b"jpx " + (b"jpxb" if baseline else b"")))


def fragments(entries):
    return box(b"flst", struct.pack(">H", len(entries)) +
               b"".join(struct.pack(">QIH", *entry) for entry in entries))


def hidden(data, source, attrs=b"", modern=True):
    return payload.hidden(data, b"JPXDecode", *source.size, attrs, modern=modern)


@unittest.skipUnless(features.check("jpg_2000"), "Pillow JPEG 2000 encoder required")
class TestJpxContainer(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    findings = payload.TestImagePayloads.findings
    decode = jp.TestJpx.decode
    assertPixels = jp.TestJpx.assertPixels

    def test_jpx_first_composited_layer(self):
        image = jp.pattern("RGB", 16, 8)
        header, stream = parts(image)
        # Later streams may depend on extensions outside the baseline set.
        registration = box(b"creg", struct.pack(">HHHBBBB", 1, 1, 0, 1, 1, 0, 0))
        data = (filetype() + header + box(b"jpch", b"") + box(b"jpch", b"") +
                box(b"jplh", registration) + box(b"jplh", registration) +
                box(b"jp2c", stream) + box(b"jp2c", b"unused by PDF baseline"))
        self.assertPixels(self.decode(data, image.size), image)
        self.assertEqual(self.findings(hidden(data, image)), {})
        second = registration[:12] + b"\x00\x01" + registration[14:]
        self.assertIn("JpxRegistration", self.findings(hidden(data.replace(registration, second, 1), image)))

    def test_jpx_fragmented_codestream_offsets(self):
        image = jp.pattern("RGB", 23, 12)
        header, stream = parts(image)
        prefix = filetype() + header
        a, b = stream[:37], stream[37:]
        content = prefix + box(b"mdat", a) + box(b"free", b"skip") + box(b"mdat", b)
        first = (len(prefix)+8, len(a), 0)
        second = (len(content)-len(b), len(b), 0)
        data = content + box(b"ftbl", fragments([first, second]))
        self.assertPixels(self.decode(data, image.size, wrapped=True), image)
        self.assertEqual(self.findings(hidden(data, image)), {})
        for locations in ([second, first], [first, first], [(2**32, 1, 0)], [(len(data), 999, 0)], []):
            issues = self.findings(hidden(content + box(b"ftbl", fragments(locations)), image))
            self.assertIn("ImagePayload", issues)
        external = content + box(b"ftbl", fragments([(0, 123, 1)]))
        issues = self.findings(hidden(external, image))
        self.assertEqual(issues["ImagePayloadUnsupported"]["Severity"], "Limitation")
        self.assertIn("external fragment", issues["ImagePayloadUnsupported"]["Message"])

    def test_jpx_internal_header_cross_reference(self):
        image = Image.new("RGB", (4, 3), (100, 128, 192))
        header, stream = parts(image)
        # The referenced payload has no cgrp box header. It is formed
        # from two earlier parts of the file that together contain colr.
        head = jp.replace_header(header, lambda h: h.replace(colr(16), b""))
        prefix = filetype() + head
        color = colr(18)
        data = prefix + box(b"free", color[:6]) + box(b"free", color[6:])
        offsets = [(len(prefix) + 8, 6, 0), (len(data)-len(color)+6, len(color)-6, 0)]
        def linked(kind, spans):
            return data + box(b"jplh", box(b"cref", kind+fragments(spans))) + box(b"jp2c", stream)
        encoded = linked(b"cgrp", offsets)
        self.assertPixels(self.decode(encoded, image.size), Image.new("RGB", image.size, (190, 54, 100)))
        self.assertEqual(self.findings(hidden(encoded, image)), {})
        for packet in (linked(b"cref", offsets), linked(b"cgrp", [(len(encoded)-10, 4, 0)])):
            self.assertIn("ImagePayload", self.findings(hidden(packet, image)))

    def test_jpx_opacity_box_and_chroma_key(self):
        rgba = Image.new("RGBA", (9, 8), (41, 52, 63, 85))
        header, stream = parts(rgba)
        header = jp.replace_header(header, lambda h: h[:h.index(b"cdef")-4] if b"cdef" in h else h)
        for kind in (0, 1):
            data = filetype() + header + box(b"jplh", box(b"opct", bytes([kind]))) + box(b"jp2c", stream)
            expected = (41, 52, 63, 85) if kind == 0 else (123, 156, 189, 85)
            self.assertPixels(self.decode(data, rgba.size, b"/SMaskInData %d" % (kind+1)),
                              Image.new("RGBA", rgba.size, expected))
            self.assertPixels(self.decode(data, rgba.size), rgba.convert("RGB"))
        rgb = rgba.convert("RGB")
        header, stream = parts(rgb)
        data = filetype() + header + box(b"jplh", box(b"opct", bytes([2, 3, 41, 52, 63]))) + box(b"jp2c", stream)
        self.assertEqual(self.decode(data, rgb.size).getchannel("A").getextrema(),(0,0))
        self.assertIn("JpxOpacity", self.findings(hidden(data, rgb, b"/SMaskInData 1")))

    def test_jpx_decode_array_editions_and_stencil_precision(self):
        source = Image.new("L", (7, 9), 30)
        packet = encode(source)
        page = core.PAGE.replace(b"/Contents", b"/Resources << /XObject << /Tile 5 0 R >> >> /Contents")
        attrs = b"/Type /XObject /Subtype /Image /Width 7 /Height 9 /Filter /JPXDecode /Decode [1 0]"
        for version in (b"1.7", b"2.0"):
            for space in (b"", b" /ColorSpace /DeviceGray"):
                data = core.pdf(b"120 0 0 90 0 0 cm /Tile Do", {3: page, 5: core.stream(packet, attrs+space)})
                expected = 225 if space and version == b"2.0" else 30
                self.assertEqual(self.render(data.replace(b"%PDF-1.7", b"%PDF-"+version)), (expected,)*3)
        issues = self.findings(hidden(packet, source, b"/ImageMask true"))
        self.assertEqual(issues["JpxStencil"]["Severity"], "Error")

    def test_jpx_box_consistency_and_colour_requirements(self):
        source = Image.new("RGB", (2, 2), "red")
        packet = encode(source)
        def issues(data, attrs=b"", modern=True):
            return self.findings(hidden(data, source, attrs, modern))
        unsupported = packet.replace(colr(16), colr(0x808080))
        self.assertIn("JpxColor", issues(unsupported))
        self.assertNotIn("JpxColor", issues(unsupported, b"/ColorSpace /DeviceRGB"))
        self.assertIn("JpxApproximation", issues(packet.replace(colr(16), colr(16, 0, 4))))
        cie = packet.replace(colr(16), colr(19))
        self.assertIn("JpxColor", issues(cie))
        self.assertNotIn("JpxColor", issues(cie, modern=False))
        pos = packet.index(b"ihdr")+4
        self.assertIn("JpxPrecision", issues(packet[:pos+10]+b"\x06"+packet[pos+11:]))
        self.assertIn("JpxHeader", issues(packet[:pos+9]+b"\x01"+packet[pos+10:]))
        signature = packet[:12]
        self.assertIn("JpxContainer", issues(signature+packet[packet.index(b"jp2h")-4:]))

    def test_jpx_native_precision_key_and_extended_colour(self):
        from test_jpx_more import wide
        values = [16383, 16384, 16385, 16386]
        gray = wide(values)
        result = self.decode(encode(gray), gray.size,
                             b"/ColorSpace /DeviceGray /Mask [16384 16385]")
        self.assertEqual(list(result.getchannel("A").tobytes()), [255, 0, 0, 255])
        # e-sRGB has black at 384, white at 894 in a ten-bit representation.
        rgb = Image.frombytes("RGB", (4, 1), bytes((96, 96, 96, 128, 160, 192, 224, 225, 230, 0, 50, 95)))
        mapped = encode(rgb).replace(colr(16), colr(20))
        self.assertPixels(self.decode(mapped, rgb.size), Image.frombytes("RGB", rgb.size,
                          bytes((0, 0, 0, 64, 128, 192, 255, 255, 255, 0, 0, 0))))
        self.assertPixels(self.decode(mapped, rgb.size, b"/ColorSpace /DeviceRGB"), rgb)
        ycc = Image.frombytes("RGB", (4, 1), bytes((96, 128, 128, 160, 128, 128, 224, 128, 128, 148, 112, 160)))
        mapped = encode(ycc).replace(colr(16), colr(24))
        self.assertPixels(self.decode(mapped, ycc.size), Image.frombytes("RGB", ycc.size,
                          bytes((0, 0, 0, 128, 128, 128, 255, 255, 255, 194, 69, 47))), 1)

    def test_jpx_romm_rgb_reference(self):
        # Independent colour calculation using ICC ROMM RGB, D50-adapted
        # sRGB primaries and the two segments of the output encoding.
        import math
        def convert(rgb):
            r, g, b = [v/4080 if v < 8 else math.pow(v/255, 1.8) for v in rgb]
            x = 0.797675*r+0.135192*g+0.031353*b
            y = 0.288040*r+0.711874*g+0.000086*b
            z = 0.825210*b
            linear = (3.133856*x-1.616867*y-0.490615*z,
                      -0.978768*x+1.916142*y+0.033454*z,
                      0.071945*x-0.228991*y+1.405243*z)
            return bytes(max(0, min(255, round(255*(12.92*v if v <= .0031308 else
                                                    1.055*math.pow(v, 1/2.4)-.055)))) for v in linear)
        colors = [(0, 0, 0), (5, 6, 8), (255, 255, 255), (102, 98, 51), (117, 155, 181),
                  (210, 170, 150), (100, 65, 75), (20, 45, 80), (255, 0, 0)]
        source = Image.frombytes("RGB", (len(colors), 1), b"".join(bytes(t) for t in colors))
        expected = Image.frombytes("RGB", source.size, b"".join(convert(t) for t in colors))
        packet = encode(source).replace(colr(16), colr(21))
        self.assertPixels(self.decode(packet, source.size), expected, 1)
        self.assertEqual(self.findings(hidden(packet, source)), {})

    def test_jpx_perceptual_whites_and_offsets(self):
        source = Image.new("RGB", (6, 3), (128, 128, 96))
        for white in (0x00443735, 0x5341, 0x5343, 0x4632, 0x4637, 0x463131, 0x43541964, 0x43540bb8):
            ep = struct.pack(">7I", 100, 0, 170, 128, 200, 96, white)
            packet = jp.replace_header(encode(source), lambda h: h.replace(colr(16), colr(14, ep=ep)))
            self.assertPixels(self.decode(packet, source.size), Image.new("L", source.size, 119), 1)
        source = Image.frombytes("RGB", (3, 1), bytes((0, 128, 128, 127, 128, 128, 255, 128, 128)))
        packet = encode(source).replace(colr(16), colr(19))
        actual = self.decode(packet, source.size)
        self.assertEqual(actual.getpixel((0, 0)), (0, 0, 0, 255))
        self.assertEqual(actual.getpixel((2, 0)), (255, 255, 255, 255))
        middle = actual.getpixel((1, 0))
        self.assertEqual(middle[0], middle[1])
        self.assertEqual(middle[1], middle[2])
        self.assertTrue(80 < middle[0] < 180)

    def components(self, source, flags, markers, transform=0):
        header, stream = parts(source)
        data = bytearray(stream)
        data[6:8] = struct.pack(">H", flags)
        cod = data.index(b"\xff\x52")
        data[cod+8] = transform
        at = data.index(b"\xff\x90")
        return filetype() + header + box(b"jp2c", data[:at] + markers + data[at:])

    def test_jpx_gamma_and_lut_transforms(self):
        image = Image.frombytes("L", (7, 1), bytes((0, 3, 32, 99, 128, 195, 255)))
        # Inverse exponent 2 above the toe. 8.16 format, unsigned 8-bit result.
        parameters = b"".join(bytes((v,)) + struct.pack(">H", f)
                              for v, f in ((0, 32768), (1, 0), (0, 0), (1, 0), (0, 0)))
        gamma = jp.marker(0x76, b"\xff\xff\x07\x01" + parameters)
        packet = self.components(image, 0x8200, gamma)
        self.assertPixels(self.decode(packet, image.size), image.point(lambda x: round(x*x/255)), 1)
        self.assertEqual(self.findings(hidden(packet, image)), {})
        # A specific curve precedes the global default in selection order.
        table = struct.pack(">HBBHIIB", 0, 7, 2, 1, 0, 0xffffffff, 8) + bytes((255, 0))
        result = self.components(image, 0x8200, gamma + jp.marker(0x76, table))
        self.assertPixels(self.decode(result, image.size), image.point(lambda x: 255-x))
        clipped = struct.pack(">HBBHIIB", 0, 7, 2, 2, 0x40000000, 0xbfffffff, 16)
        clipped += struct.pack(">HHH", 0, 65535, 0)
        result = self.components(image, 0x8200, jp.marker(0x76, clipped))
        expected = image.point(lambda x: max(0, round(255-4*abs(x-127.5))))
        self.assertPixels(self.decode(result, image.size), expected, 1)
        for bad in (gamma + gamma, gamma[:-1], jp.marker(0x76, table[:-1]), jp.marker(0x76, b"\0\x01"+table[2:])):
            self.assertIn("ImagePayload", self.findings(hidden(self.components(image, 0x8200, bad), image)))

    def test_jpx_array_decorrelation_and_fragments(self):
        image = jp.pattern("RGB", 17, 15)
        depth = jp.marker(0x78, b"\x80\x03\x07")
        # MCT array 1 exchanges red and blue. Array 2 restores the
        # unsigned midpoint after the inverse spatial transform.
        matrix = struct.pack(">9f", 0, 0, 1, 0, 1, 0, 1, 0, 0)
        offsets = jp.marker(0x74, struct.pack(">HHH3h", 0, 0x202, 0, 128, 128, 128))
        cluster = (struct.pack(">HBHHB", 0, 1, 0, 1, 1) + b"\x00\x03\x00\x01\x02"*2 + b"\x00\x02\x01")
        order = jp.marker(0x77, b"\x01\x01")
        body = depth + offsets + jp.marker(0x75, cluster) + order
        def encode_matrix(numbers):
            return jp.marker(0x74, struct.pack(">HHH", 0, 0x901, 0)+numbers)
        split = jp.marker(0x74, struct.pack(">HHH", 0, 0x901, 1)+matrix[:13])
        split += jp.marker(0x74, struct.pack(">HH", 1, 0x901)+matrix[13:])
        expected = Image.merge("RGB", image.split()[::-1])
        for record in (encode_matrix(matrix), split):
            packet = self.components(image, 0x8100, record+body, 2)
            self.assertPixels(self.decode(packet, image.size), expected)
            self.assertEqual(self.findings(hidden(packet, image)), {})
        for record in (b"", split[:-24], encode_matrix(matrix[4:]),
                       encode_matrix(struct.pack(">f", float("nan"))+matrix[4:])):
            packet = self.components(image, 0x8100, record+body, 2)
            self.assertIn("ImagePayload", self.findings(hidden(packet, image)))

    def test_jpx_reconstructed_component_count(self):
        image = Image.frombytes("L", (5, 1), bytes([0, 40, 120, 151, 255]))
        depth = jp.marker(0x78, b"\x00\x03\x07\x07\x07")
        matrix = jp.marker(0x74, struct.pack(">HHH3i", 0, 0x501, 0, 1, -1, 0))
        offsets = jp.marker(0x74, struct.pack(">HHH3h", 0, 0x202, 0, 128, 127, 17))
        cluster = (struct.pack(">HBHHB", 0, 1, 0, 1, 1) + b"\x00\x01\x00" +
                   b"\x00\x03\x00\x01\x02" + b"\x00\x02\x01")
        markers = depth + matrix + offsets + jp.marker(0x75, cluster) + jp.marker(0x77, b"\x01\x01")
        data = self.components(image, 0x8100, markers, 2).replace(colr(17), colr(16))
        pos = data.index(b"ihdr")+4
        data = data[:pos+9] + b"\x03" + data[pos+10:]
        expected = Image.merge("RGB", (image, image.point(lambda x: 255-x), Image.new("L", image.size, 17)))
        self.assertPixels(self.decode(data, image.size), expected)
        self.assertEqual(self.findings(hidden(data, image)), {})

    def test_jpx_static_composition_crop_position_and_opacity(self):
        # The second source has an unassociated opacity channel. Crop two
        # columns, double their size and draw over the first layer.
        back = Image.new("RGB", (6, 4), (30, 60, 90))
        front = Image.new("RGBA", (4, 2), (60, 160, 10, 128))
        front.paste((255, 0, 0, 255), (0, 0, 1, 2))
        front.paste((0, 255, 0, 255), (3, 0, 4, 2))
        header, first = parts(back)
        extra, second = parts(front)
        # Keep the second image header with its codestream. Its opacity
        # definition belongs to the corresponding compositing layer.
        extra = jp.replace_header(extra, lambda h: h[:h.index(b"cdef")-4] if b"cdef" in h else h)
        layers = box(b"jpch", b"") + box(b"jpch", extra[8:])
        layers += box(b"jplh", b"") + box(b"jplh", box(b"opct", b"\0"))
        options = box(b"copt", struct.pack(">IIB", 4, 6, 0))
        instructions = box(b"inst", struct.pack(">HHIII", 1, 0, 0, 0, 0))
        instructions += box(b"inst", struct.pack(">HHI8I", 19, 0, 0, 1, 0, 4, 4, 1, 0, 2, 2))
        payloads = box(b"jp2c", first)+box(b"jp2c", second)
        data = header + layers + box(b"comp", options + instructions) + payloads
        # jpxb carries a precomposited first layer, independent of the
        # instructions for a non-baseline presentation.
        self.assertPixels(self.decode(filetype()+data, back.size), back)
        expected = back.copy()
        expected.paste(Image.blend(back, Image.new("RGB", back.size, (60, 160, 10)), 128/255).crop((0,0,4,4)),
                       (1, 0))
        self.assertPixels(self.decode(filetype(False)+data, back.size), expected, 1)
        self.assertIn("JpxBaseline", self.findings(hidden(filetype(False)+data, back)))

    def test_jpx_registration_combines_codestreams(self):
        images = [Image.new("L", (4, 4), 31), Image.new("L", (2, 2), 128), Image.new("L", (4, 4), 211)]
        header, _ = parts(images[0])
        headers = b"".join(box(b"jpch", parts(im)[0][8:]) for im in images)
        streams = b"".join(box(b"jp2c", parts(im)[1]) for im in images)
        grid = struct.pack(">HH", 1, 1)
        for i, size in enumerate((1, 2, 1)):
            grid += struct.pack(">HBBBB", i, size, size, 0, 0)
        layer = box(b"jplh", box(b"creg", grid) + box(b"cgrp", colr(16)))
        data = filetype(False) + header + headers + layer + streams
        self.assertPixels(self.decode(data, (4, 4)), Image.new("RGB", (4, 4), (31, 128, 211)))
        broken = data.replace(grid, grid[:-6]+struct.pack(">HBBBB", 1, 1, 1, 0, 0))
        self.assertIn("ImagePayload", self.findings(hidden(broken, images[0])))

    def test_jpx_still_frame_reuse_and_time_boundary(self):
        red = Image.new("RGB", (1, 1), "red")
        header, stream = parts(red)
        def packet(timing):
            options = box(b"copt", struct.pack(">IIB", 1, 3, 255))
            # Reuse layer 0 once, then pause before the unreachable layer.
            inst = struct.pack(">HHI", 5, 0, 1)
            inst += struct.pack(">IIII", 0, 0, 0x80000000, 1)
            inst += struct.pack(">IIII", 2, 0, timing, 0)
            inst += struct.pack(">IIII", 1, 0, 1, 0)
            return filetype(False) + header + box(b"comp", options + box(b"inst", inst)) + box(b"jp2c", stream)
        result = self.decode(packet(1), (3, 1), b"/SMaskInData 1")
        self.assertEqual(list(result.getchannel("A").tobytes()), [255, 0, 255])
        self.assertEqual(result.getpixel((2, 0)), (255, 0, 0, 255))
        self.decode(packet(0), (3, 1), error=True)

    def test_jpx_capabilities_htj2k_vs_malformed(self):
        gray = Image.new("L", (6, 6), 95)
        header, stream = parts(gray)
        def packet(flags, capability):
            data = bytearray(stream)
            data[6:8] = struct.pack(">H", flags)
            pos = data.index(b"\xff\x52")
            return filetype() + header + box(b"jp2c", data[:pos] + capability + data[pos:])
        cap = jp.marker(0x50, struct.pack(">IH", 1 << 17, 0))
        issues = self.findings(hidden(packet(0x4000, cap), gray))
        self.assertIn("JpxHighThroughput", issues)
        self.assertEqual(issues["ImagePayloadUnsupported"]["Severity"], "Limitation")
        self.assertIn("HTJ2K", issues["ImagePayloadUnsupported"]["Message"])
        for invalid in (packet(0, cap), packet(0x4000, b""), packet(0x4000, jp.marker(0x50, bytes(5)))):
            self.assertIn("ImagePayload", self.findings(hidden(invalid, gray)))
        # An unrelated registered PDF 2.0 extension cannot relax the JPX baseline.
        catalog = (core.CATALOG[:-2] + b"/Extensions << /ISO_ [<< /BaseVersion /2.0 "
                   b"/ExtensionLevel 32001 /ExtensionRevision (:2022) "
                   b"/URL (https://www.iso.org/standard/45874.html) >>] >> >>")
        entries = b"/Type /XObject /Subtype /Image /Width 6 /Height 6 /Filter /JPXDecode"
        doc = payload.checks.base(extra={1: catalog, 5: core.stream(packet(0x4000, cap), entries)}, v20=True)
        self.assertIn("JpxHighThroughput", self.findings(doc))
        self.assertEqual(self.findings(doc)["ImagePayloadUnsupported"]["Severity"], "Limitation")

    def test_jpx_cref_metadata_before_fragmented_stream(self):
        image = Image.new("RGB", (4, 3), (100, 128, 192))
        header, stream = parts(image)
        prefix = filetype() + jp.replace_header(header, lambda h: h.replace(colr(16), b""))
        color = colr(18)
        def packet(earlier):
            before = box(b"mdat", color) if earlier else b""
            after = b"" if earlier else box(b"mdat", color)
            data = prefix + before + box(b"mdat", stream) + after
            loc = (data.index(color), len(color), 0)
            layer = box(b"jplh", box(b"cref", b"cgrp" + fragments([loc])))
            return data + layer + box(b"ftbl", fragments([(data.index(stream), len(stream), 0)]))
        self.assertPixels(self.decode(packet(True), image.size), Image.new("RGB", image.size, (190, 54, 100)))
        self.assertEqual(self.findings(hidden(packet(True), image)), {})
        self.assertIn("ImagePayload", self.findings(hidden(packet(False), image)))

    def test_jpx_alpha_requires_a_spare_channel(self):
        source = Image.new("RGBA", (7, 11), (20, 200, 80, 90))
        header, stream = parts(source)
        header = jp.replace_header(header, lambda h: h[:h.index(b"cdef")-4] if b"cdef" in h else h)
        attrs = b"/ColorSpace /DeviceRGB /SMaskInData 1"
        data = filetype() + header + box(b"jp2c", stream)
        self.assertPixels(self.decode(data, source.size, attrs), source)
        self.assertEqual(self.findings(hidden(data, source, attrs)), {})
        # Never reinterpret K or a fourth explicitly ordinary channel as opacity.
        cmyk = filetype() + header.replace(colr(16), colr(12)) + box(b"jp2c", stream)
        declared = b"\x00\x04" + b"".join(struct.pack(">HHH", i, 0, i+1) for i in range(4))
        ordinary = filetype() + header + box(b"jplh", box(b"cdef", declared)) + box(b"jp2c", stream)
        for packet in (cmyk, ordinary, encode(source.convert("RGB"))):
            self.assertIn("JpxOpacity", self.findings(hidden(packet, source, b"/SMaskInData 1")))
            self.decode(packet, source.size, b"/SMaskInData 1", error=True)
