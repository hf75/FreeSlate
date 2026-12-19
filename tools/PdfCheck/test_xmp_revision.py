"""Document metadata revisions and page pieces. All sources are synthetic."""
import json
import os
import subprocess
import unittest
import zlib

import pymupdf
import test_document as doc
import test_pdf as core
import test_validation as diag
import test_xmp_resources as resources
from test_pdf_metadata import metadata, packet
import test_rotation_revision as rotation


def pieces(modern=True):
    form = b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >> "
    info = b"/PieceInfo << /Product 6 0 R /EXMP_Flag << /LastModified (D:20010102) /Private true >> >> "
    data = diag.base(b"/F Do", {1: doc.catalog(info),
        3: doc.page(b"/Resources << /XObject << /F 5 0 R >> >> /LastModified (D:20010101010000+01'00) " + info),
        5: core.stream(b"", form + b"/LastModified (D:20010101) " + info),
        6: b"<< /LastModified (D:20010101000000Z) /Private 7 0 R >>",
        7: core.stream(b"opaque"), 8: b"<< /ModDate (D:20010101) >>"}, v20=modern)
    return data.replace(b"/Root 1 0 R", b"/Root 1 0 R /Info 8 0 R")


def complex_packet():
    return packet(resources.title(b"Before").replace(b"</rdf:Alt>", b'<rdf:li xml:lang="fr">Avant</rdf:li></rdf:Alt>')
         + b"""<xmp:ModifyDate rdf:parseType="Resource"><rdf:value>2010-03-08T10:20:30Z</rdf:value>
              <custom:origin>scanner</custom:origin></xmp:ModifyDate>
          <mm:InstanceID><rdf:Description><rdf:value>old</rdf:value>
              <custom:raw>Line&#13;Two</custom:raw></rdf:Description></mm:InstanceID>
          <custom:raw><rdf:Description custom:old="yes"/></custom:raw>"""
         + resources.history(), resources.MM + b' xmp:CreateDate="2001-01-01T00:00Z"')


class TestXmpRevision(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate
    graph = resources.TestXmpResources.graph
    rotate = rotation.TestRotationRevision.rotate

    def change(self, data, values, fail=False, password=""):
        self.source.write_bytes(data)
        edit = self.out / "values.json"
        edit.write_text(json.dumps(values), encoding="utf-8")
        target = self.out / f"result-{len(list(self.out.iterdir()))}.pdf"
        result = subprocess.run([*core.CHECK, "edit-metadata", self.source, target, edit],
                                env=dict(os.environ, FREESLATE_PDF_PASSWORD=password), capture_output=True, timeout=30)
        self.assertEqual(self.source.read_bytes(), data)
        if fail:
            self.assertEqual(result.returncode, 2, result.stderr)
            self.assertFalse(target.exists())
            return
        self.assertEqual(result.returncode, 0, result.stderr)
        output = target.read_bytes()
        self.assertTrue(output.startswith(data))
        return output

    def test_pieces_share_data_and_compare_only_equality(self):
        for modern in (False, True):
            data = pieces(modern)
            self.validate(data)
            parts = self.graph(data, -1)["Pieces"]
            self.assertEqual(len(parts), 6)
            self.assertEqual({p["Scope"] for p in parts}, {"Catalog", "Page", "Form"})
            for p in parts:
                primary = p["Application"] == "Product"
                self.assertEqual(p["MatchesModification"], primary)
                self.assertEqual(p["PrivateType"], "Stream" if primary else "Boolean")
                self.assertEqual(p["PrivateObject"], 7 if primary else None)
            changed = self.graph(self.rotate(data, 1, 180), -1)["Pieces"]
            # Rotation updates both the catalog's Info.ModDate and page date.
            self.assertEqual([x["Scope"] for x in changed if x["MatchesModification"]], ["Form"])

    def test_piece_dictionary_shape_and_date_requirements(self):
        for modern in (False, True):
            data = pieces(modern)
            self.validate(data.replace(b"/LastModified", b"/GhostModifie", 1), "PieceDate")
            self.validate(data.replace(b"/LastModified (D:2001010101", b"/GhostModifie (D:2001010101"), "PieceOwnerDate")
            self.validate(data.replace(b"/LastModified (D:20010101)", b"/GhostModifie (D:20010101)"), "PieceOwnerDate")
            self.validate(data.replace(b"/Product 6 0 R", b"/Product 7 0 R"), "PieceData")
            self.validate(diag.base(extra={3: doc.page(b"/Resources << >> /PieceInfo 123")}, v20=modern),
                          "PieceDictionary", "PieceOwnerDate")

    def test_metadata_new_revisions_both_editions(self):
        for modern in (False, True):
            data = diag.base(v20=modern)
            edit = {"Titles": {"de": "März", "x-default": "Spring"}, "Authors": ["Zoë", "María"],
                    "Creator": "Layout", "Keywords": "First, Second", "Trapped": False, "Producer": "A press",
                    "Descriptions": {"x-default": "Draft"}, "CreationTime": "2023-02-01T01:02:03+01:00"}
            saved = self.change(data, edit)
            self.validate(saved)
            info = self.inspect(saved)
            self.assertEqual((info["Title"], info["LocalizedTitle"], info["Author"]), ("Spring", "Spring", "Zoë, María"))
            self.assertEqual(info["DocumentInfo"]["CreationDate"], "D:20230201000203Z")
            self.assertEqual(info["Created"]["Hour"], 0)
            self.assertEqual(set(info["DocumentInfo"]) == {"ModDate", "CreationDate"}, modern)
            result = self.graph(saved)
            self.assertEqual(result["Graph"]["History"][-1]["Action"], "saved")
            self.assertFalse(any(c["Comparison"] == "Different" for c in result["MetadataChoices"]))
            self.assertEqual(next(p for p in result["Graph"]["Properties"] if p["Name"] == "title")["Children"][0]["Language"],
                             "x-default")
            self.assertEqual(self.change(saved, {}), saved)
            with pymupdf.open(stream=saved, filetype="pdf") as check:
                self.assertFalse(check.is_repaired)
                self.assertEqual(check.version_count, 2)
                self.assertEqual(check[0].get_pixmap().pixel(20, 20), (255, 0, 0))

    def test_metadata_rotation_updates_qualified_dates_and_history(self):
        src = b'<?xpacket begin="\xef\xbb\xbf" id="W5M0MpCehiHzreSzNTczkc9d"?>' + complex_packet() + b'<?xpacket end="w"?>'
        for modern in (False, True):
            data = metadata(src, b"/CreationDate (D:2003) /ModDate (D:20100308102030Z)", modern)
            saved = self.rotate(data, 1, 90)
            self.validate(saved)
            result = self.graph(saved)
            graph = result["Graph"]
            props = {p["Name"]: p for p in graph["Properties"]}
            self.assertEqual(props["ModifyDate"]["Qualifiers"][0]["Value"], "scanner")
            self.assertEqual(props["InstanceID"]["Qualifiers"][0]["Value"], "Line\rTwo")
            self.assertNotEqual(props["InstanceID"]["Value"], "old")
            self.assertEqual(len(graph["History"]), 3)
            self.assertEqual(graph["History"][-1]["InstanceID"], props["InstanceID"]["Value"])
            self.assertEqual(graph["History"][-1]["SoftwareAgent"], "FreeSlate")
            self.assertIn(b'<?xpacket end="w"?>', saved[len(data):])
            comparisons = {i["Name"]: i["Comparison"] for i in result["MetadataChoices"]}
            self.assertEqual((comparisons["CreationDate"], comparisons["ModDate"]), ("Different", "Equal"))
            self.assertEqual(props["CreateDate"]["Value"], "2001-01-01T00:00Z")
            self.assertEqual(self.inspect(saved)["DocumentInfo"]["CreationDate"], "D:2003")

    def test_metadata_revision_preserves_translations_and_unknown_fields(self):
        for modern in (False, True):
            original = metadata(complex_packet(), b"/Title (Before) /Custom (retain)", modern)
            saved = self.change(original, {"Titles": {"de-AT": "Neu", "x-default": "After"}})
            self.validate(saved)
            info = self.inspect(saved)
            self.assertEqual((info["DocumentInfo"]["Title"], info["DocumentInfo"]["Custom"]), ("After", "retain"))
            props = {p["Name"]: p for p in self.graph(saved)["Graph"]["Properties"]}
            self.assertEqual([(i["Language"], i["Value"]) for i in props["title"]["Children"]],
                             [("x-default", "After"), ("fr", "Avant"), ("de-AT", "Neu")])
            self.assertEqual(props["raw"]["Children"][0]["Value"], "yes")

    def test_metadata_revision_splits_component_alias(self):
        for modern in (False, True):
            original = diag.base(extra={1: doc.catalog(b"/Metadata 5 0 R"),
                3: doc.page(b"/Resources << >> /Metadata 5 0 R"),
                5: core.stream(zlib.compress(complex_packet()), resources.TYPE + b" /Filter /FlateDecode")}, v20=modern)
            original_digest = self.graph(original, 1)["Digest"]
            saved = self.change(original, {"Titles": {"x-default": "Only here"}})
            self.validate(saved)
            result = self.graph(saved)
            self.assertEqual(result["Title"], "Only here")
            self.assertNotEqual(result["Digest"], original_digest)
            self.assertEqual(self.graph(saved, 1)["Digest"], original_digest)
            self.assertEqual(result["Sources"][1]["StreamObject"], 5)
            self.assertNotEqual(result["Sources"][0]["StreamObject"], 5)

    def test_metadata_revision_preserves_legacy_source_authority(self):
        xmp = packet(resources.title(b"Stale"), b'xmp:MetadataDate="2010-03-08T10:20:30Z"')
        original = metadata(xmp, b"/Title (Current) /ModDate (D:2011)", False)
        saved = self.rotate(original, 1, 180)
        self.assertEqual(self.graph(saved)["Title"], "Current")
        self.assertIn(b"Stale", saved[len(original):])

    def test_metadata_revision_refuses_unrepresentable_or_ambiguous_values(self):
        for edit in [{"Titles": {"en": "1", "EN": "2"}}, {"Titles": {"en_IE": "1"}},
                     {"CreationTime": "2021-11-06T10:11:12.123Z"}, {"Creator": "no\x02control"}]:
            self.change(diag.base(), edit, fail=True)
        for xml in [packet(b'<xmp:ModifyDate><rdf:Bag/></xmp:ModifyDate>'),
                    packet(b'<xmp:ModifyDate>date</xmp:ModifyDate>', b'xmp:ModifyDate="date"')]:
            self.rotate(metadata(xml), 1, 90, fail=True)
        self.change(diag.base(extra={1: doc.catalog(b"/Perms << >>")}), {"Keywords": "x"}, fail=True)

    def test_metadata_revision_encrypted_new_and_existing_packets(self):
        from test_protected_access import modern
        for clear, identity in ((True, False), (False, False), (False, True)):
            source = modern(6, clear, identity=identity, permissions=-4)
            copy = self.change(source, {"Titles": {"x-default": "fragment"}}, password="reader")
            self.assertEqual(b"fragment" in copy[len(source):], clear or identity)
            with pymupdf.open(stream=copy, filetype="pdf") as check:
                self.assertTrue(check.authenticate("reader"))
                self.assertIn("fragment", check.get_xml_metadata())
        self.change(modern(6, True, permissions=-3904), {"Keywords": "x"}, fail=True, password="reader")

    def test_metadata_encryption_exemption_is_document_only(self):
        from test_security_iso import standard, aes_stream, secure
        for clear_component in (False, True):
            cfg, key = standard("reader", metadata=False)
            packet1 = packet(resources.title(b"Document"))
            packet2 = packet(resources.title(b"Component"))
            extra = b"/Filter /Crypt /DecodeParms << /Name /Identity >>" if clear_component else b""
            source = secure(aes_stream(key, core.RED), {
                1: doc.catalog(b"/Metadata 6 0 R"), 3: doc.page(b"/Resources << >> /Metadata 7 0 R"),
                5: cfg, 6: core.stream(packet1, resources.TYPE),
                7: core.stream(packet2 if clear_component else aes_stream(key, packet2), resources.TYPE + b" " + extra)})
            for data in (source, self.change(source, {"Creator": "Updated"}, password="reader")):
                self.source.write_bytes(data)
                result = subprocess.run([*core.CHECK, "metadata", self.source, "1"],
                                        capture_output=True, timeout=30, check=True,
                                        env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"))
                obj = json.loads(result.stdout)
                self.assertEqual(obj["Title"], "Document")
                self.assertEqual(obj["Graph"]["Properties"][0]["Children"][0]["Value"], "Component")

    def test_metadata_new_encrypted_catalog_stream(self):
        from test_security_iso import standard, aes_stream, secure
        for clear in (False, True):
            cfg, key = standard("reader", metadata=not clear)
            data = secure(aes_stream(key, core.RED), {5: cfg})
            saved = self.change(data, {"Titles": {"x-default": "written"}}, password="reader")
            self.assertEqual(b"written" in saved[len(data):], clear)
            self.assertEqual(b"/Name /Identity" in saved[len(data):], clear)
            with pymupdf.open(stream=saved, filetype="pdf") as check:
                self.assertTrue(check.authenticate("reader"))
                self.assertIn("written", check.get_xml_metadata())

    def test_metadata_wrapper_preserves_read_marker_drops_obsolete_hints(self):
        head = b"""<?xpacket begin='' id='W5M0MpCehiHzreSzNTczkc9d' bytes="2034" encoding="UTF-8" extra="keep"?>"""
        tail = b"<?xpacket end='r'?>"
        xml = head + packet() + tail
        self.validate(metadata(xml))
        data = metadata(xml)
        copy = self.change(data, {"Creator": "replacement"})
        suffix = copy[len(data):]
        self.assertIn(tail, suffix)
        self.assertIn(b'extra="keep"', suffix)
        self.assertIn(b'\xef\xbb\xbf', suffix)
        self.assertNotIn(b'bytes="2034"', suffix)
        self.validate(copy)
        for malformed in (xml.replace(tail, b""), xml.replace(b"id='W5", b"id='x5"),
                          xml.replace(tail, b'<?xpacket end="q"?>'), tail + packet() + head):
            self.validate(metadata(malformed), "MetadataWrapper")
            self.change(metadata(malformed), {"Creator": "no"}, fail=True)

    def test_metadata_no_external_data_and_bounded_xml(self):
        data = diag.base(extra={1: doc.catalog(b"/Metadata 5 0 R"),
                         5: core.stream(packet(), resources.TYPE + b" /F (https://invalid.example/missing)")})
        self.source.write_bytes(data)
        report = json.loads(core.probe("validate", self.source, timeout=20).stdout)
        self.assertFalse(report["Completed"])
        xml = packet(b'<custom:x rdf:parseType="Resource">' * 65 + b"</custom:x>" * 65)
        self.source.write_bytes(metadata(xml))
        result = json.loads(core.probe("validate", self.source, timeout=20).stdout)
        self.assertFalse(result["Completed"])
        self.assertIn("ProcessingLimit", [issue["Code"] for issue in result["Issues"]])
