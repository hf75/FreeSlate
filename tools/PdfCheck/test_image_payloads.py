"""Terminal image filters without Do, including unselected alternate resources."""
import json
import struct
import unittest
import zlib

from PIL import Image

import test_pdf as core
import test_validation as checks
import test_jbig as jb
import test_jpx as jp
from test_dct import jpeg, tile


def hidden(payload, codec, width, height, attributes=b"", *, wrapped=False, modern=False):
    if wrapped:
        payload = zlib.compress(payload)
        codec = b"[/FlateDecode /" + codec + b"]"
    else:
        codec = b"/" + codec
    d = (b"/Type /XObject /Subtype /Image /Width %d /Height %d /Filter %s " %
         (width, height, codec)) + attributes
    return checks.base(extra={5: core.stream(payload, d)}, v20=modern)


class TestImagePayloads(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate
    decode = jp.TestJpx.decode

    def findings(self, data):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        report = json.loads(proc.stdout)
        self.assertEqual(report["PagesExamined"], 1)
        return {i["Code"]: i for i in report["Issues"] if i["ObjectNumber"] == 5}

    def test_jbig2_unused_mmr_body_and_required_extension(self):
        def sample(body):
            return hidden(jb.page(8, 2) + body, b"JBIG2Decode", 8, 2, b"/BitsPerComponent 1 /ColorSpace /DeviceGray",
                          wrapped=True)
        valid = jb.segment(4, 38, jb.region(8, 2) + b"\x01" + jb.mmr8(2))
        self.validate(sample(valid))
        damaged = jb.segment(4, 38, jb.region(8, 2) + b"\x01")
        self.validate(sample(damaged), "ImagePayload")
        required = jb.segment(4, 62, b"\x80\x00\x00\x01")
        issues = self.findings(sample(required))
        self.assertEqual(issues["jbig2.extension"]["Severity"], "Limitation")
        self.validate(sample(jb.segment(4, 62, b"\x00\x00\x00\x01")))

    def test_dct_entropy_and_eoi_after_pass_through(self):
        raw = jpeg(Image.new("RGB", (17, 15), "blue"))
        data = lambda payload: checks.base(extra={5: tile(payload)})
        self.validate(data(raw))
        pos = raw.index(b"\xff\xda") + 2
        empty = raw[:pos + int.from_bytes(raw[pos:pos+2], "big")] + b"\xff\xd9"
        self.assertIn("DctMarkers", self.findings(data(empty)))
        self.assertEqual(self.findings(data(empty))["ImagePayload"]["Severity"], "Error")
        self.assertNotIn("ImagePayloadUnsupported", self.findings(data(empty)))
        self.validate(data(raw + b"extra"), "FilterTrailingData")
        self.validate(checks.base(extra={5: tile(raw, entries=b"/DecodeParms << /ColorTransform 1.0 >>")}),
                      "DctColorTransform")

    def test_dct_cross_scan_dc_and_refinement_order(self):
        raw = jpeg(Image.new("L", (17, 15), 90), progressive=True)
        def issues(packet):
            return self.findings(checks.base(extra={5: tile(packet, space=b"/DeviceGray")}))
        self.assertFalse(issues(raw))
        sos = raw.index(b"\xff\xda")
        # T.81 Table B.3. An unused AC selector can be nonzero in the first
        # progressive DC scan. Out-of-range values are still invalid.
        self.assertFalse(issues(raw[:sos+6] + b"\x01" + raw[sos+7:]))
        self.assertIn("DctMarkers", issues(raw[:sos+6] + b"\x04" + raw[sos+7:]))
        # A DC refinement without an earlier initial scan. Markers, entropy
        # bytes and lengths remain intact.
        bad = raw[:sos+9] + b"\x10" + raw[sos+10:]
        self.assertEqual(issues(bad)["DctMarkers"]["Severity"], "Error")
        second = raw.index(b"\xff\xda", sos+2)
        bad = raw[:second+7] + b"\x00\x00\x00" + raw[second+10:]
        self.assertIn("DctMarkers", issues(bad))

    def test_jpx_unused_box_and_sample_checks(self):
        source = Image.new("RGB", (8, 8), "red")
        def data(packet, attrs=b""):
            return hidden(packet, b"JPXDecode", 8, 8, attrs, modern=True, wrapped=True)
        encoded = jp.encode(source)
        self.validate(data(encoded))
        self.validate(data(encoded[:-4]), "ImagePayload")
        self.validate(data(jp.encode(source, no_jp2=True)), "image.jpxContainer")
        self.validate(data(encoded, b"/ColorSpace /DeviceGray"), "JpxComponents")
        self.validate(data(encoded, b"/SMaskInData 1"), "JpxOpacity")

    def test_per_component_opacity_and_global_mask(self):
        source = Image.new("RGBA", (8, 8), (140, 50, 20, 72))
        encoded = jp.encode(source)
        def channels(associations):
            rows = [(0, 0, 1), (1, 0, 2), (2, 0, 3)] + [(3, 1, n) for n in associations]
            defs = struct.pack(">H", len(rows)) + b"".join(struct.pack(">HHH", *r) for r in rows)
            return jp.replace_header(encoded, lambda h: h.split(b"cdef")[0][:-4] + jp.box(b"cdef", defs)
                                     if b"cdef" in h else h + jp.box(b"cdef", defs))
        single = channels([1])
        self.assertEqual(self.decode(single, source.size).getpixel((0, 0)), (140, 50, 20, 255))
        self.validate(hidden(single, b"JPXDecode", 8, 8, b"/SMaskInData 1"), "ImagePayload")
        all_channels = channels([1, 2, 3])
        self.assertEqual(self.decode(all_channels, source.size, b"/SMaskInData 1").tobytes(), source.tobytes())
        self.validate(hidden(channels([1, 1]), b"JPXDecode", 8, 8), "ImagePayload")
