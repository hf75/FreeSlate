"""Small independent PDF attachment and portable collection validation cases."""
import hashlib
import json
import unittest

import test_pdf as core
from test_associated import attachment, spec, version2
from test_document import catalog, page


def member(entries=b"", stream=None, extra=None, config=b"", tree=b"(key) 5 0 R"):
    return version2({
        1: catalog(b"/Names << /EmbeddedFiles << /Names [" + tree + b"] >> >> " + config),
        5: spec(b"example.bin", 6, entries),
        6: stream if stream is not None else attachment(b"example"),
        **(extra or {})})


class TestAttachmentValidation(unittest.TestCase):
    setUp = core.TestImport.setUp

    def audit(self, data, *expected, status=None):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        report = json.loads(proc.stdout)
        self.assertEqual(proc.returncode, status if status is not None else int(bool(expected)), report)
        found = {i["Code"] for i in report["Issues"]}
        for code in expected:
            self.assertIn("attachment." + code, found, report)
        self.assertEqual(self.source.read_bytes(), data)
        return report["Issues"]

    def test_decoded_size_and_checksum_including_aliases(self):
        data = b"abc\0" * 2048
        md5 = hashlib.md5(data, usedforsecurity=False).hexdigest().encode()
        def checked(size, digest):
            payload = attachment(data, b"/Params 7 0 R")
            params = b"<< /ModDate (D:20241105) /CheckSum <%s> /Size %d >>" % (digest, size)
            return member(b"/AFRelationship /Data", payload, {7: params}, b"/AF [5 0 R]", b"(A) 5 0 R (B) 5 0 R")
        self.audit(checked(len(data), md5))
        issues = self.audit(checked(len(data) + 1, b"00" * 16), "sizeMismatch", "checksumMismatch")
        self.assertEqual([i["ObjectNumber"] for i in issues], [6, 6])

    def test_binary_and_zero_length(self):
        for data in (b"", bytes(range(256))):
            digest = hashlib.md5(data, usedforsecurity=False).hexdigest().encode()
            self.audit(member(stream=core.stream(data, b"/Params << /CheckSum <%s> /Size %d >>" % (digest, len(data)))))

    def test_related_file_verification_and_structure(self):
        related = attachment(b"help", b"/Params << /Size 5 >>")
        self.audit(member(b"/RF << /F [(help) 7 0 R] >>", extra={7: related}), "sizeMismatch")
        self.audit(member(b"/RF << /UF true /F [(help) 5 0 R] >>"), "primary", "pairs", "entry")
        self.audit(member(b"/RF << /F 7 0 R >>", extra={7: b"[(help) 8 0 R]", 8: attachment(b"help")}))

    def test_file_name_map_and_scalar_types(self):
        attributes = b"/ID [(one) (two)] /V false /Desc (description) /FS /URL"
        self.audit(member(attributes), "url")
        self.audit(member(extra={5: spec(b"https://example.invalid/object", 6, attributes)}))
        self.audit(member(b"/ID [true (two)] /V /true /UF 12 /AFRelationship 1"), "id", "attributes", "string", "relationship")
        self.audit(member(extra={5: b"<< /Type /Filespec /F (abc) /EF << /UF 6 0 R /F 7 0 R >> >>",
                                 7: b"<< >>"}), "key", "streamReference")
        self.audit(member(extra={5: b"<< /Type /Filespec /F (abc) /EF << >> >>"}), "empty")

    def test_unreferenced_typed_stream_and_unrelated_private_keys(self):
        self.audit(version2({5: b"<< /Type /Private /EF 9 /AF true /RF 7 /Params true /CI 42 >>"}))
        self.audit(version2({5: attachment(b"123", b"/Params << /Size 4 /ModDate 23 >>")}), "sizeMismatch", "date")
        self.audit(version2({5: b"<< /Type /EmbeddedFile >>"}), "stream")
        self.audit(member(stream=core.stream(b"", b"/Type /Other /Params 42")), "type", "dictionary")

    def test_external_stream_is_not_read_or_hashed(self):
        stream = core.stream(b"dummy", b"/Type /EmbeddedFile /F (never-open-this.txt) /Params << /Size 999 >>")
        issues = self.audit(member(stream=stream), status=3)
        self.assertIn("ExternalStream", {i["Code"] for i in issues})
        self.assertNotIn("attachment.sizeMismatch", {i["Code"] for i in issues})

    def test_embedded_file_spec_requires_indirect_reference(self):
        extra = {1: catalog(b"/Names << /EmbeddedFiles << /Names [(data) " + spec(b"data", 5) + b"] >> >>"),
                 3: page(b"/Resources << >>"), 5: attachment(b"123")}
        self.audit(core.pdf(extra=extra), "indirectSpec")
        self.audit(version2(extra), "indirectSpec")
        extra = {1: catalog(b"/Names << /EmbeddedFiles << /Names [(data) 5 0 R] >> >>"),
                 3: page(b"/Resources << >>"), 5: b"<< /Type /Filespec /F (abc) /Unix (abc) /EF << /Unix 6 0 R >> >>",
                 6: attachment(b"123")}
        self.audit(core.pdf(extra=extra))
        self.audit(version2(extra), "key")

    def test_encrypted_payload_allows_additional_members(self):
        # The approved correction to 7.6.7 removes the single-member restriction.
        def wrapper(config, payload=b"/Type /EncryptedPayload /Subtype /Example /Version /V1"):
            return member(b"/AFRelationship /EncryptedPayload /EP << " + payload + b" >>",
                          attachment(b"example", b"/Params << /ModDate (D:20240501) >>"), extra={
                7: spec(b"more", 8), 8: attachment(b"uninterpreted")
            }, config=config, tree=b"(key) 5 0 R (more) 7 0 R")
        valid = b"/AF [5 0 R] /Collection << /D (key) /View /H >>"
        self.audit(wrapper(valid))
        self.audit(wrapper(valid.replace(b"(key)", b"(more)")), "payloadCollection")
        self.audit(wrapper(valid.replace(b"(key)", b"<feff006b00650079>")), "payloadCollection")
        self.audit(wrapper(valid.replace(b"/AF [5 0 R]", b"")), "payloadAssociation")
        self.audit(wrapper(valid, b"/Type /Other /Version 1"), "type", "payload")

    def test_collection_fields_sort_and_subitems(self):
        config = b"""/Collection << /Schema << /cost << /Subtype /N /N (Cost) /V true >>
                    /title << /Subtype /S /N (Title) /O 1 >>
                    /compressed << /Subtype /CompressedSize /N (Zip) >> >>
                    /Sort << /S [/cost /title] /A [false true] >> >>"""
        def entry(item, portfolio=config):
            return member(b"/CI 7 0 R", extra={7: item}, config=portfolio)
        self.audit(entry(b"<< /cost << /P (USD) /D 25 >> /title (sample) >>"))
        self.audit(entry(b"<< /cost << /P 42 /D (25) >> /title 88 >>"), "prefix", "item")
        self.audit(entry(b"<< >>", config.replace(b"/title]", b"/unknown]").replace(b"false true", b"false 1")), "sortKeys", "directions")
        self.audit(member(b"/CI << /cost 1 >>", config=config), "indirectItem")

    def test_collection_structure_and_flags(self):
        self.audit(member(config=b"/Collection << /D 1 /View /Unknown /Schema << /bad 42 >> >>"), "default", "view", "schema")
        self.audit(member(config=b"/Collection << /Schema << /x << /Subtype /Unknown /N 9 /O 2.5 /E 1 >> >> >>"), "fieldType", "field")
        self.audit(member(config=b"/Collection << /View /C >>"), "navigator")
        self.audit(member(config=b"/Collection << /Sort << /S [] >> >>"), "sortKeys")

    def test_collection_folders(self):
        def folders(sibling, parent=b"7 0 R"):
            return member(extra={7: b"<< /ID 0 /Name (Root) /Child 8 0 R >>",
                                 8: b"<< /ID 1 /Name (First) /Parent " + parent + b" /Next 9 0 R >>",
                                 9: sibling}, config=b"/Collection << /Folders 7 0 R >>")
        self.audit(folders(b"<< /ID 2 /Name (Second) /Parent 7 0 R >>"))
        self.audit(folders(b"<< /ID 1 /Parent 7 0 R /Next 9 0 R >>", b"9 0 R"), "folderId", "folderName", "folderCycle", "folderParent")

    def test_collection_palette_and_split(self):
        self.audit(member(config=b"/Collection << /Colors << /CardBorder [0 .5 1] >> /Split << /Direction /V /Position 50 >> >>"))
        self.audit(member(config=b"/Collection << /Colors << /CardBorder [0 1 4] >> /Split << /Position (bad) >> >>"), "color", "split")
