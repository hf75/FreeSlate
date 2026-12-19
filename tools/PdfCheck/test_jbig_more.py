"""ISO 32000 7.4.7 and T.88 embedded segments, profiles and extensions."""
import json
import struct
import unittest

import test_pdf as core
import test_jbig
from test_jbig import image, mmr8, page, region, segment


def word(value):
    return struct.pack(">I", value)


def comment(name, value, wide=False):
    encoding = "utf-16be" if wide else "latin1"
    return word(0x20000002 if wide else 0x20000000) + (name+"\0"+value+"\0\0").encode(encoding)


class TestJbigSegments(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    check = test_jbig.TestJbig.check

    def findings(self, data):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertTrue(proc.stdout, proc.stderr)
        return {i["Code"]: i for i in json.loads(proc.stdout)["Issues"] if "jbig2" in i["Code"]}

    def test_jbig_comments_refer_to_completed_regions(self):
        shared = segment(1, 62, comment("Author", "Hélène"), page=0)
        data = page(8, 8) + segment(4, 38, region(8, 8) + b"\x01" + mmr8(8, split=True))
        data += segment(5, 62, comment("Titel", "日本語", True), refs=b"\x04")
        data += segment(6, 62, comment("Review", ""), refs=b"\x01\x05")
        self.check(8, 8, data, lambda x, y: x >= 4, shared)
        self.assertEqual(self.findings(image(8, 8, data, shared)), {})

    def test_jbig_comment_and_extension_diagnostics(self):
        data = page(8, 8)
        bad = segment(4, 62, comment("x", "y")[:-1])
        bad += segment(5, 62, word(0xa0000011))
        issues = self.findings(image(8, 8, data + bad))
        self.assertEqual(issues["jbig2.comments"]["ObjectNumber"], 5)
        self.assertEqual(issues["jbig2.extension"]["Severity"], "Limitation")
        optional = segment(4, 62, word(0x00101010) + b"ignored", refs=b"\x03")
        self.assertEqual(self.findings(image(8, 8, data + optional)), {})

    def test_jbig_embedded_organization(self):
        for kind in (49, 51):
            data = page(8, 8) + segment(4, kind, b"")
            self.assertIn("jbig2.end", self.findings(image(8, 8, data)))
        standalone = b"\x97JB2\r\n\x1a\n" + b"\x01" + word(1) + page(8, 8)
        self.assertIn("jbig2.header", self.findings(image(8, 8, standalone)))
        self.assertIn("jbig2.dimensions", self.findings(image(8, 8, page(8, 7))))
        self.assertIn("jbig2.truncated", self.findings(image(8, 8, page(8, 8)[:-1])))

    def test_jbig_global_and_page_association(self):
        data = page(8, 8)
        wrong = segment(4, 62, comment("x", "y"), page=0)
        self.assertIn("jbig2.association", self.findings(image(8, 8, data + wrong)))
        mixed = segment(4, 62, comment("x", "y"), page=2, refs=b"\x03")
        issues = self.findings(image(8, 8, data + mixed))
        self.assertIn("jbig2.multiplePages", issues)
        self.assertIn("jbig2.reference", issues)
        self.assertIn("jbig2.globals", self.findings(image(8, 8, data, decode=b"/DecodeParms << /JBIG2Globals 4 >> ")))

    def test_jbig_profiles_and_duplicate_headers(self):
        profiles = word(1) + word(1)
        shared = segment(1, 52, profiles, page=0)
        data = page(8, 8) + segment(4, 52, profiles)
        self.assertEqual(self.findings(image(8, 8, data, shared)), {})
        self.assertIn("jbig2.profiles", self.findings(image(8, 8, data)))
        issues = self.findings(image(8, 8, data + segment(4, 52, word(2)), shared))
        self.assertIn("jbig2.duplicate", issues)
        self.assertIn("jbig2.profiles", issues)

    def test_jbig_unknown_height_stripe_progress(self):
        data = segment(3, 48, struct.pack(">IIIIBH", 8, 0xffffffff, 0, 0, 0x40, 0x8004))
        for i in range(2):
            data += segment(4+2*i, 38, region(8, 4, 0, 4*i) + b"\x01" + mmr8(4, split=bool(i)))
            data += segment(5+2*i, 50, word(4*i+3))
        self.check(8, 8, data, lambda x, y: y < 4 or x >= 4)
        self.assertEqual(self.findings(image(8, 8, data)), {})
        bad = self.findings(image(8, 8, data[:-4] + word(3)))
        self.assertIn("jbig2.stripe", bad)
        self.assertIn("jbig2.stripeHeight", bad)

    def test_jbig_refinement_intermediate_geometry(self):
        data = page(8, 8, flags=0x42) + segment(4, 36, region(8, 8, op=4) + b"\x01" + mmr8(8, split=True))
        payload = b"\x01" + bytes(i * 17 for i in range(10)) + b"\xff\xac"
        good = data + segment(5, 42, region(8, 8, op=4) + payload, b"\x04")
        expected = bytes.fromhex("7d cc fb 78 ce 9d 52 37")
        self.check(8, 8, good, lambda x, y: expected[y] & (128 >> x))
        self.assertEqual(self.findings(image(8, 8, good)), {})
        bad = data + segment(5, 42, region(8, 8, x=1, op=4) + payload, b"\x04")
        self.assertIn("jbig2.refinement", self.findings(image(8, 8, bad)))

    def test_jbig_inline_is_not_permitted(self):
        data = core.pdf(b"BI /F /JBIG2Decode /W 8 /H 8 /CS /G /BPC 1 ID " + page(8, 8) + b" EI")
        self.assertIn("content.inline.jbig2", self.findings(data))

    def test_jbig_page_one_versions_and_markers(self):
        def findings(data, modern=True):
            pdf = image(8, 8, data)
            return self.findings(pdf.replace(b"%PDF-1.7", b"%PDF-2.0") if modern else pdf)
        data = page(8, 8)
        nonstandard = data[:6] + b"\x02" + data[7:]
        self.assertEqual(findings(nonstandard, False), {})
        self.assertEqual(findings(nonstandard)["jbig2.pageNumber"]["Severity"], "Error")
        for framed in (b"\xff\xaa" + data, data + b"\xff\xab", b"\xff\xaa" + data + b"\xff\xab"):
            self.assertIn("jbig2.marker", findings(framed))
        # Segment numbers cover the entire unsigned range, including the marker prefixes.
        self.assertEqual(findings(word(0xffaa0001) + data[4:]), {})
        self.assertEqual(findings(data + segment(7, 62, word(0x10) + b"\xff\xaa\xff\xab")), {})

    def test_jbig_bitonal_only(self):
        palette = segment(2, 54, b"\x00" * 7, page=0)
        region_data = segment(4, 38, region(8, 8, op=12) + b"\x01" + mmr8(8))
        for data, shared in ((page(8, 8, 0x80), b""), (page(8, 8), palette),
                             (page(8, 8) + region_data, b"")):
            pdf = image(8, 8, data, shared).replace(b"%PDF-1.7", b"%PDF-2.0")
            self.assertEqual(self.findings(pdf)["jbig2.color"]["Severity"], "Error")
            self.render(pdf)
            self.assertIn("JBIG2 colour", str(self.info["Warnings"]))

    def test_jbig_extension_dependencies_and_flags(self):
        def findings(identifier):
            return self.findings(image(8, 8, page(8, 8) + segment(4, 62, word(identifier))))
        self.assertEqual(findings(0x40000042), {})
        self.assertIn("jbig2.extensionFlags", findings(0x80000042))
        self.assertNotIn("jbig2.extensionFlags", findings(0xe0000042))
        self.assertEqual(findings(0xe0000042)["jbig2.extension"]["Severity"], "Limitation")
        self.render(image(8, 8, page(8, 8) + segment(4, 62, word(0xe0000042))))
        self.assertIn("E0000042", str(self.info["Warnings"]))

    def test_jbig_structural_references_and_flags(self):
        data = page(8, 8, 0x62)
        source = segment(4, 36, region(8, 8, op=4) + b"\x01" + mmr8(8, split=True))
        refined = region(8, 8, op=4) + b"\x01" + bytes(i * 17 for i in range(10)) + b"\xff\xac"
        refinement = segment(5, 42, refined, b"\x04")
        extension = segment(6, 62, comment("Label", "x"), b"\x04")
        self.assertEqual(self.findings(image(8, 8, data + source + refinement + extension)), {})
        for body, code in (
                (source + refinement + segment(6, 42, refined, b"\x04"), "reuse"),
                (segment(5, 40, refined), "referenceType"),
                (segment(5, 20, region(8, 8) + b"\x01", b"\x03"), "referenceType"),
                (segment(5, 38, region(8, 8, op=16) + b"\x01" + mmr8(8)), "flags"),
                (segment(5, 38, region(8, 8) + b"\x02\x00\x00\xff\xac"), "adaptive"),
                (segment(5, 39, region(8, 8) + b"\x01" + mmr8(8), b"\x03"), "referenceType"),
                (segment(5, 62, comment("A", "B"))[:5] + b"\x02" + segment(5, 62, comment("A", "B"))[6:], "retention")):
            with self.subTest(code=code):
                self.assertIn("jbig2." + code, self.findings(image(8, 8, data + body)))
        self.assertIn("jbig2.refinementFlag", self.findings(image(8, 8, page(8, 8) + source + refinement)))

    def test_jbig_declared_profiles_are_cumulative(self):
        def shared(*ids):
            return segment(1, 52, word(len(ids)) + b"".join(word(i) for i in ids), page=0)
        data = page(8, 8) + segment(4, 38, region(8, 8) + b"\x01" + mmr8(8))
        self.assertEqual(self.findings(image(8, 8, data, shared(1, 4, 5))), {})
        for profile in (2, 3, 6, 7, 8):
            self.assertIn("jbig2.profileUse", self.findings(image(8, 8, data, shared(profile))))
        two_stripes = segment(3, 48, struct.pack(">IIIIBH", 8, 8, 0, 0, 0x40, 0x8004))
        for i in range(2):
            two_stripes += segment(4+2*i, 38, region(8, 4, 0, 4*i) + b"\x01" + mmr8(4))
            two_stripes += segment(5+2*i, 50, word(4*i+3))
        self.assertEqual(self.findings(image(8, 8, two_stripes, shared(7))), {})
        extra = segment(5, 52, word(1) + word(4))
        self.assertIn("jbig2.profileSet", self.findings(image(8, 8, data + extra, shared(1))))
        findings = self.findings(image(8, 8, data, shared(0x41424300)))
        self.assertEqual(findings["jbig2.profileUnknown"]["Severity"], "Limitation")

    def test_jbig_refinement_templates_and_typical_prediction(self):
        # MuPDF reference rows for refinement of the page. A stored intermediate
        # of the same dimensions must address exactly the same reference pixels.
        samples = (
            (0, "ffffffff", "1e08021014e00706080217070704110c001d07"),
            (2, "ffffffff", "a1a5a6a0bcacb0adb1af3ba1adbaac3808b80d"),
            (0, "feff0201", "2f729636598a4aaa46c72d4dde3b5ffebb46b8"),
            (2, "feff0201", "916b3bcbfa6a0e0e069206934406160e0e06b0"),
            (1, "", "1e0802120212001302101d1018031302100c18"),
            (3, "", "a1a5a6a0bcacb0adb1af3ba1adbaac3808b80d"))
        for flags, at, rows in samples:
            for stored in (False, True):
                with self.subTest(flags=flags, at=at, stored=stored):
                    data = page(8, 19, flags=0x62)
                    pixels = region(8, 19, op=4 if stored else 0) + b"\x01" + mmr8(19, split=True)
                    data += segment(4, 36 if stored else 38, pixels)
                    payload = bytes(((i+2)*37) % 239 for i in range(75)) + b"\xff\xac"
                    final = region(8, 19, op=4) + bytes([flags]) + bytes.fromhex(at) + payload
                    data += segment(5, 42, final, b"\x04" if stored else b"")
                    ink = bytes.fromhex(rows)
                    self.check(8, 19, data, lambda x, y: ink[y] & (128 >> x))
