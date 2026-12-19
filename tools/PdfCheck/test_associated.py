"""Embedded streams, associated file scopes, collection sorting and stored thumbnails."""
import base64
import hashlib
import io
import json
import unittest
import zlib

from PIL import Image

import test_pdf as core
import test_document
from test_document import catalog, page


def version2(extra, content=core.RED):
    entries = {3: page(b"/Resources << >>"), **extra}
    data = core.pdf(content, entries).replace(b"%PDF-1.7", b"%PDF-2.0", 1)
    identifier = hashlib.sha256(data).hexdigest()[:32].encode("ascii")
    return data.replace(b"/Root 1 0 R >>", b"/Root 1 0 R /ID [<%s> <%s>] >>" % (identifier, identifier))


def attachment(data, metadata=b""):
    return core.stream(zlib.compress(data), b"/Type /EmbeddedFile /Filter /FlateDecode "
                      b"/Subtype /application#2Foctet-stream " + metadata)


def spec(name, stream, additional=b""):
    return b"<< /Type /Filespec /F (%s) /EF << /F %d 0 R >> %s >>" % (name, stream, additional)


class TestAssociated(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = test_document.TestDocument.inspect

    def findings(self, data):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode, [0, 1, 3], proc.stderr)
        return {issue["Code"] for issue in json.loads(proc.stdout)["Issues"]}

    def test_scoped_associations(self):
        data = version2({
            1: catalog(b"""/AF [5 0 R] /Names << /EmbeddedFiles << /Names [(tree) 5 0 R] >> >>
                /DPartRoot << /DPartRootNode 11 0 R >>
                /StructTreeRoot << /AF [5 0 R] /K << /S /Figure /Pg 3 0 R /AF [5 0 R] >> >>"""),
            3: page(b"""/AF [5 0 R] /Annots [7 0 R]
                /Resources << /XObject << /F 8 0 R >> /Properties << /MF 10 0 R >> >>"""),
            5: spec(b"data.bin", 6, b"/AFRelationship /Data"),
            6: attachment(b"single copy"),
            7: b"<< /Subtype /FileAttachment /Rect [1 1 4 4] /FS 5 0 R /AF [5 0 R] >>",
            8: core.stream(b"/I Do", b"/Subtype /Form /BBox [0 0 1 1] /AF [5 0 R] /Resources << /XObject << /I 9 0 R >> >>"),
            9: core.stream(b"\x7f", b"/Subtype /Image /ColorSpace /DeviceGray /Width 1 /Height 1 /BitsPerComponent 8 /AF [5 0 R]"),
            10: b"<< /MCAF [5 0 R] >>",
            11: b"<< /Type /DPart /Start 3 0 R /AF [5 0 R] >>"},
            b"/AF /MF BDC /F Do EMC")
        doc = self.inspect(data)
        self.assertEqual(len(doc["Attachments"]), 1)
        af, = doc["AssociatedFiles"]
        self.assertEqual((af["Relationship"], af["AttachmentIndices"]), ("Data", [0]))
        sources = {s["Scope"]: s for s in af["Sources"]}
        self.assertEqual(set(sources), {"Catalog", "Page", "Annotation", "MarkedContentProperty",
                                        "Image", "Form", "StructureTree", "StructureElement", "DocumentPart"})
        self.assertEqual(sources["MarkedContentProperty"]["Property"], "MF")
        self.assertEqual(sources["Image"]["ObjectNumber"], 9)
        self.assertEqual(sources["StructureElement"]["Page"], 1)
        self.assertEqual(sources["DocumentPart"]["Page"], 1)

    def test_related_files_and_parameters(self):
        first, second = b"main\x00binary", b"auxiliary"
        checksum = hashlib.md5(first, usedforsecurity=False).hexdigest().encode()
        data = version2({
            1: catalog(b"/Names << /EmbeddedFiles << /Names [(one) 5 0 R (two) 5 0 R] >> >>"),
            5: b"""<< /Type /Filespec /F (fallback.dat) /UF <FEFF00DC002E006400610074> /Unix (other.dat)
                   /EF << /F 6 0 R /UF 6 0 R /Unix 8 0 R >>
                   /RF << /UF [(main.dat) 6 0 R (auxiliary.dat) 7 0 R (other.dat) 8 0 R] >> >>""",
            6: attachment(first, b"/Params << /Size %d /ModDate (D:20260503) /CheckSum <%s> >>" % (len(first), checksum)),
            7: attachment(second),
            8: attachment(b"third", b"/Params << /Size 3 /CheckSum <00000000000000000000000000000000> >>")})
        doc = self.inspect(data)
        primary, alternate, related = doc["Attachments"]
        info = primary["Info"]
        self.assertEqual(info["Name"], "\u00dc.dat")
        self.assertEqual(info["FileNames"]["F"], "fallback.dat")
        self.assertEqual(info["StreamKeys"], ["UF", "F"])
        self.assertEqual(info["TreeNames"], ["one", "two"])
        self.assertEqual(info["ModificationDate"], "D:20260503")
        self.assertEqual(info["Checksum"], checksum.decode().upper())
        self.assertEqual([r["AttachmentIndex"] for r in info["RelatedFiles"]], [0, 2, 1])
        self.assertEqual(primary["Verification"], {"SizeMatches": True, "ChecksumMatches": True})
        self.assertEqual(alternate["Verification"], {"SizeMatches": False, "ChecksumMatches": False})
        self.assertEqual(related["Verification"], {"SizeMatches": None, "ChecksumMatches": None})
        self.assertEqual(related["Info"]["RelatedTo"], 0)
        self.assertEqual(related["Hash"], hashlib.sha256(second).hexdigest().upper())
        self.assertEqual(doc["AssociatedFiles"], [])

    def test_external_files_and_encrypted_payload_are_inert(self):
        data = version2({
            1: catalog(b"""/AF [5 0 R 6 0 R 8 0 R] /Collection << /D (payload) /View /H >>
                /Names << /EmbeddedFiles << /Names [(payload) 8 0 R] >> >>"""),
            5: b"<< /Type /Filespec /FS /URL /F (https://example.invalid/never) /AFRelationship /Source >>",
            6: spec(b"external.bin", 7, b"/AFRelationship /Alternative"),
            7: core.stream(b"dummy", b"/Type /EmbeddedFile /F (external.bin)"),
            8: spec(b"payload.dat", 9, b"/AFRelationship /EncryptedPayload /EP << /Subtype /Example /Version /v1 >>"),
            9: attachment(b"uninterpreted bytes")})
        doc = self.inspect(data)
        item, = doc["Attachments"]
        self.assertEqual(item["Info"]["EncryptedPayload"], {"Subtype": "Example", "Version": "v1"})
        self.assertEqual(item["Hash"], hashlib.sha256(b"uninterpreted bytes").hexdigest().upper())
        external = [a for a in doc["AssociatedFiles"] if not a["AttachmentIndices"]]
        self.assertEqual(len(external), 2)
        self.assertEqual(external[0]["FileSystem"], "URL")
        self.assertEqual(doc["Collection"]["InitialAttachmentIndex"], 0)

    def test_collection_fields_subitems_sort_and_folders(self):
        data = version2({
            1: catalog(b"""/Collection << /D (B) /View /T /Folders 12 0 R
                /Schema << /Type /CollectionSchema
                    /price << /Subtype /N /N (Price) /O 2 /E true >>
                    /created << /Subtype /D /N (Date) /O 3 >>
                    /name << /Subtype /F /N (Name) /O 1 >>
                    /bytes << /Subtype /Size /N (Bytes) /O 4 /V false >> >>
                /Sort << /S [/price /created] /A [false] >>
                /Split << /Direction /V /Position 36 >> /Colors << /Background [1 1 1] >> >>
                /Names << /EmbeddedFiles << /Names [(A) 5 0 R (B) 7 0 R (C) 9 0 R] >> >>
                /AF [11 0 R]"""),
            5: spec(b"first.dat", 6, b"/CI << /price 2 /created (D:2024) >>"),
            6: attachment(b"first", b"/Params << /Size 5 >>"),
            7: spec(b"second.dat", 8, b"/CI << /price << /P (USD ) /D 10 >> /created (D:20250503110000+02'00') >>"),
            8: attachment(b"second"),
            9: spec(b"third.dat", 10, b"/CI << /price 10 /created (D:20250503100000Z) >>"),
            10: attachment(b"third"),
            11: spec(b"extra.dat", 10, b"/AFRelationship /Supplement"),
            12: b"<< /ID 0 /Name (Root) /Child 13 0 R >>",
            13: b"<< /ID 1 /Name (Sub) /Parent 12 0 R /Next 13 0 R >>"})
        doc = self.inspect(data)
        coll = doc["Collection"]
        self.assertEqual((coll["View"], coll["InitialDocument"], coll["InitialAttachmentIndex"]), ("T", "B", 1))
        self.assertEqual([(f["Id"], f["ParentId"]) for f in coll["Folders"]], [(0, None), (1, 0)])
        self.assertEqual([f["Key"] for f in coll["Fields"]], ["name", "price", "created", "bytes"])
        self.assertTrue(coll["Fields"][1]["Editable"])
        self.assertFalse(coll["Fields"][-1]["Visible"])
        self.assertEqual([s["Ascending"] for s in coll["Sort"]], [False, True])
        self.assertEqual([item["TreeName"] for item in coll["Items"]], ["B", "C", "A"])
        self.assertEqual(coll["Items"][0]["Values"]["price"]["Prefix"], "USD ")
        self.assertEqual(coll["Items"][0]["Values"]["name"]["Text"], "second.dat")
        self.assertEqual(coll["Items"][2]["Values"]["bytes"]["Number"], 5)
        self.assertEqual(coll["Colors"]["Background"], [1, 1, 1])
        self.assertEqual(coll["SplitPosition"], 36)

    def test_collection_initial_is_byte_string(self):
        data = version2({1: catalog(b"/Collection << /D <FEFF0041> >> /Names << /EmbeddedFiles << /Names [(A) 5 0 R] >> >>"),
                         5: spec(b"file.dat", 6), 6: attachment(b"file")})
        coll = self.inspect(data)["Collection"]
        self.assertEqual(coll["View"], "D")
        self.assertIsNone(coll["InitialAttachmentIndex"])
        self.assertEqual(coll["Items"][0]["AttachmentIndex"], 0)

    def test_stored_thumbnail_independent_of_page(self):
        for space, bpc, samples, expected in [
            (b"/DeviceRGB", 8, bytes.fromhex("ff000000ff00"), [(255, 0, 0), (0, 255, 0)]),
            (b"/DeviceGray /Decode [1 0]", 8, b"\xff\x00", [(0, 0, 0), (255, 255, 255)]),
            (b"[/Indexed /DeviceRGB 1 <00FF00FF0000>]", 1, b"\x40", [(0, 255, 0), (255, 0, 0)])]:
            data = core.pdf(extra={3: page(b"/Thumb 5 0 R /Rotate 90"),
                5: core.stream(zlib.compress(samples), b"/Subtype /Image /Width 2 /Height 1 /ColorSpace %s /BitsPerComponent %d "
                               b"/Filter /FlateDecode /Mask [0 255 0 255 0 255]" % (space, bpc))})
            thumb = self.inspect(data)["Thumbnail"]
            self.assertEqual((thumb["Width"], thumb["Height"]), (2, 1))
            with Image.open(io.BytesIO(base64.b64decode(thumb["Png"]))) as picture:
                rgb = picture.convert("RGBA")
                self.assertEqual([rgb.getpixel((x, 0)) for x in range(2)], [c + (255,) for c in expected])

    def test_thumbnail_invalid_and_external(self):
        for extra in [b"/F (external)", b"/ColorSpace /DeviceCMYK", b"/ColorSpace /DeviceGray"]:
            data = core.pdf(extra={3: page(b"/Thumb 5 0 R"),
                5: core.stream(b"", b"/Width 8 /Height 8 /BitsPerComponent 8 " + extra)})
            self.assertIsNone(self.inspect(data)["Thumbnail"])

    def test_strict_filespec_and_media_type(self):
        data = version2({
            1: catalog(b"/AF [5 0 R 7 0 R]"),
            5: b"<< /EF << /F 6 0 R >> /RF << /F [(missing)] >> >>",
            6: core.stream(b"a", b"/Type /EmbeddedFile /Params << /CheckSum <ABCD> /Size -1 >>"),
            7: spec(b"example.txt", 8, b"/AFRelationship /Supplement"),
            8: core.stream(b"b", b"/Type /EmbeddedFile /Subtype /text#2Fplain#3Bcharset#3Dutf-8")})
        expected = {"filespec-type", "filespec-name", "related-pairs", "associated-relationship",
                    "embedded-checksum", "embedded-size", "associated-media-type", "embedded-media-type"}
        self.assertEqual(expected - self.findings(data), set())
        clean = version2({1: catalog(b"/AF [5 0 R]"),
                          5: spec(b"example.txt", 6, b"/AFRelationship /Supplement"),
                          6: core.stream(b"b", b"/Type /EmbeddedFile /Subtype /text#2Fplain /Params << /ModDate (D:20240501) >>")})
        self.assertEqual(self.findings(clean), set())
        self.assertIn("attachment.associatedParams", self.findings(
            clean.replace(b"/Params << /ModDate (D:20240501) >>", b" " * len(b"/Params << /ModDate (D:20240501) >>"))))

    def test_strict_associations_and_collection(self):
        data = version2({
            1: catalog(b"/AF 5 0 R /Collection << /Schema << /Bad << /N (No type) >> >> /Sort << >> >>"),
            3: page(b"/Thumb 6 0 R /Resources << /Properties << /MF << /MCAF [] >> >> >> "
                    b"/Annots [<< /Subtype /FileAttachment /Rect [1 1 4 4] /FS 5 0 R >>]"),
            5: b"<< /Type /Filespec /F (external.txt) >>",
            6: core.stream(b"\x00", b"/Width 1 /Height 1 /ColorSpace /DeviceGray /Subtype /Form")})
        expected = {"associated-array", "mcaf-empty", "attachment-annotation-ef", "collection-field",
                    "collection-sort", "thumbnail-subtype", "thumbnail-geometry"}
        self.assertEqual(expected - self.findings(data), set())
