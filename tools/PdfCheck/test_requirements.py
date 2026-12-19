"""Document requirements before presentation and stored thumbnail validation."""
import base64
import io
import json
import unittest
import zlib

from PIL import Image
import test_associated as associated
import test_document as doc
import test_pdf as core
import test_validation as checks
import test_jpx as jp
import test_jbig as jb
from test_dct import jpeg


def declarations(entries, modern=True):
    return checks.base(extra={1: doc.catalog(b"/Requirements [" + entries + b"]")}, v20=modern)


class TestRequirements(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    findings = associated.TestAssociated.findings

    def assess(self, data, status=0):
        self.source.write_bytes(data)
        result = core.probe("requirements", self.source, timeout=30)
        self.assertEqual(result.returncode, status, result.stderr)
        return json.loads(result.stdout)

    def test_requirements_costs_and_presentation_boundary(self):
        required = (b"<< /S /OCInteract /V /2.0 >> << /S /EnableJavaScripts /RH << /S /JS /Script (never-run) >> >> "
                    b"<< /S /AttachmentEditing /Penalty 0 >>")
        data = declarations(required)
        result = self.assess(data)
        self.assertNotIn("never-run", json.dumps(result))
        self.assertEqual([(i["Support"], i["AppliedPenalty"]) for i in result["Results"]],
                         [("Supported", 0), ("Disabled", 100), ("Partial", 0)])
        self.assertEqual(result["TotalPenalty"], 100)
        self.assertTrue(result["CanPresent"])
        self.assertEqual(self.render(data), (255, 0, 0))
        blocked = declarations(required + b"<< /S /Navigation /Penalty 1 >>")
        self.assertEqual(self.assess(blocked, 3)["TotalPenalty"], 101)
        self.render(blocked, fail="presentation penalty")
        self.assertIn("DocumentPresentation", self.findings(blocked))

    def test_requirements_version_and_extension_dictionaries(self):
        valid = declarations(b"<< /S /OCInteract /V /3.0 /Penalty 10 >>"
                             b"<< /S /OCInteract /V << /VEND << /BaseVersion /2.0 /ExtensionLevel 1 >> >> /Penalty 20 >>"
                             b"<< /S /U3D /V /1.2.3 /Penalty 0 >> << /S /VendorFeature /Penalty 0 >>")
        r = self.assess(valid)
        self.assertEqual(r["TotalPenalty"], 30)
        self.assertEqual([x["Support"] for x in r["Results"]],
                         ["UnsupportedVersion", "UnverifiedExtension", "Partial", "Unknown"])
        self.assertEqual(r["Results"][1]["Requirement"]["ExtensionPrefix"], "VEND")
        self.assertNotIn("RequirementVersion", self.findings(valid))
        for bad in (b"/1...7", b"/one", b"/1.1.1", b"<< >>", b"<< /VEND << /ExtensionLevel 1 >> >>"):
            self.assertIn("RequirementVersion", self.findings(declarations(b"<< /S /Navigation /V " + bad + b" >>")))

    def test_requirement_handlers_and_type_specific_keys(self):
        for penalty in (b"101", b"-1", b"2.0"):
            self.assertIn("RequirementPenalty", self.findings(declarations(b"<< /S /Action /Penalty " + penalty + b" >>")))
        issues = self.findings(declarations(b"<< /S /Encryption /DigSig << >> /RH << /S /JS /Script 3 >> >>"))
        self.assertTrue({"RequirementEncryption", "RequirementSignature", "RequirementScript"} <= issues)
        old = declarations(b"<< /S /EnableJavaScripts >>", False)
        self.assertEqual(self.assess(old)["TotalPenalty"], 0)
        self.assertEqual(self.findings(old), {"DocumentRequirement"})
        self.assertTrue({"RequirementLegacyHandler", "RequirementType"} <= self.findings(
            declarations(b"<< /S /Attachment /RH [] >>", False)))

    def test_thumbnail_filters_across_editions(self):
        raw = bytes([255] * 16)
        gray = Image.new("L", (8, 2), 255)
        codes = "".join(f"{i:09b}" for i in [256, *raw, 257])
        lzw = int(codes + "0" * (-len(codes) % 8), 2).to_bytes((len(codes)+7)//8, "big")
        items = [(b"/FlateDecode", zlib.compress(raw), 8), (b"/ASCIIHexDecode", raw.hex().encode()+b">", 8),
                 (b"/ASCII85Decode", base64.a85encode(raw)+b"~>", 8), (b"/RunLengthDecode", b"\xf1\xff\x80", 8),
                 (b"/LZWDecode", lzw, 8), (b"/DCTDecode", jpeg(gray), 8), (b"/JPXDecode", jp.encode(gray), None),
                 (b"/JBIG2Decode", jb.page(8, 2), 1),
                 (b"/CCITTFaxDecode /DecodeParms << /Columns 8 /Rows 2 /K -1 /EndOfBlock false >>", b"\xc0", 1)]
        for codec, data, bits in items:
            with self.subTest(filter=codec):
                attrs = b"/Width 8 /Height 2 /ColorSpace /DeviceGray /Filter " + codec
                if bits:
                    attrs += b" /BitsPerComponent %d" % bits
                for modern in (False, True):
                    pdf = checks.base(extra={3: doc.page(b"/Thumb 5 0 R /Rotate 90"), 5: core.stream(data, attrs)}, v20=modern)
                    thumb = self.inspect(pdf)["Thumbnail"]
                    self.assertIsNotNone(thumb)
                    with Image.open(io.BytesIO(base64.b64decode(thumb["Png"]))) as decoded:
                        self.assertEqual(decoded.convert("L").tobytes(), raw)

    def test_attachment_thumbnail_validation_and_limits(self):
        def member(attrs, data=b"\x80"):
            return associated.version2({
                1: doc.catalog(b"/Names << /EmbeddedFiles << /Names [(a) 5 0 R] >> >>"),
                5: associated.spec(b"a", 6, b"/Thumb 7 0 R"), 6: associated.attachment(b"x"),
                7: core.stream(data, b"/BitsPerComponent 1 /Height 1 " + attrs)})
        data = member(b"/Width 1 /ColorSpace [/Indexed /DeviceRGB 1 <FF000000FF00>]")
        attachment, = self.inspect(data)["Attachments"]
        with Image.open(io.BytesIO(base64.b64decode(attachment["Thumbnail"]["Png"]))) as image:
            self.assertEqual(image.convert("RGB").getpixel((0, 0)), (0, 255, 0))
        for attrs, code in [(b"/Width 1.0 /ColorSpace /DeviceGray", "geometry"),
                            (b"/Width 1 /ColorSpace /DeviceGray /Decode [0]", "decode"),
                            (b"/Width 1 /ColorSpace [/Indexed /DeviceRGB 1 <AA>]", "palette"),
                            (b"/Width 1 /ColorSpace /DeviceCMYK", "color"),
                            (b"/Width 9 /ColorSpace /DeviceGray", "data")]:
            self.assertIn("thumbnail-" + code, self.findings(member(attrs)))
        self.assertIn("ReaderWarning", self.findings(member(b"/Width 4194305 /ColorSpace /DeviceGray")))
