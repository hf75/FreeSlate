"""File use accounting and conditional checks for ISO 32000-1/-2."""
import hashlib
import json
import os
import subprocess
import unittest

import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_file_references as refs
from test_associated import attachment, spec, version2
from test_access_rights import encrypted
from test_attachment_validation import member
from test_media_validation import media


def by_owner():
    return version2({
        1: doc.catalog(b"/StructTreeRoot << /PronunciationLexicon [5 0 R] "
                       b"/Namespaces [<< /NS (https://example.invalid/) /Schema 5 0 R >>] >> "
                       b"/Names << /AlternatePresentations << /Names [(deck) 8 0 R] >> >> "
                       b"/OutputIntents [<< /DestOutputProfileRef << /URLs [6 0 R] >> >>] "
                       b"/EXMP_Private << /URLs [6 0 R] /Scripts [5 0 R] /AF [5 0 R] "
                       b"/Namespaces [<< /Schema 5 0 R >>] /PronunciationLexicon [5 0 R] >>"),
        3: doc.page(b"/Resources << >> /Annots [11 0 R] /OutputIntents [<< /DestOutputProfileRef "
                    b"<< /URLs [<< /FS /URL /F (https://example.invalid/image) >> 5 0 R] >> >>]"),
        5: spec(b"private-member", 7), 6: b"<< /F (https://example.invalid/profile) /FS /URL >>",
        7: attachment(b"local"),
        8: b"<< /Subtype /Embedded /Resources << /Kids [9 0 R] >> >>",
        9: b"<< /Names [(a) 5 0 R (b) 10 0 R (c) << /Type /Private /F (none) >>] >>",
        10: core.stream(b"\x00", b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /Width 1 /Height 1 /BitsPerComponent 8"),
        11: b"<< /Subtype /Sound /Rect [0 0 0 0] /Sound 12 0 R >>",
        12: core.stream(b"", b"/F (remote.wav) /R 8000")})


def subtype(media, modern):
    data = member(stream=core.stream(b"", b"/Type /EmbeddedFile /Subtype /"+media))
    return data if modern else data.replace(b"%PDF-2.0", b"%PDF-1.7", 1)


def alias_document():
    data = b"abc"
    params = b"/Params << /ModDate (D:202501) /Size 3 /CheckSum <%s> >>" % hashlib.md5(
        data, usedforsecurity=False).hexdigest().encode()
    return member(b"/AFRelationship /Data /RF << /F [(self) 6 0 R (aux) 7 0 R] >>",
                  attachment(data, params), {7: attachment(data, params), 8: spec(b"b", 6)},
                  b"/AF [5 0 R] /OpenAction << /S /GoToR /F (remote) /D [0 /Fit] >>",
                  b"(a) 5 0 R (b) 8 0 R")


class TestAttachmentOwners(unittest.TestCase):
    setUp = core.TestImport.setUp
    refs = refs.TestFileReferences.refs
    validate = checks.TestValidation.validate
    inspect = doc.TestDocument.inspect

    def audit(self, source):
        self.source.write_bytes(source)
        result = core.probe("validate", self.source, timeout=30)
        self.assertIn(result.returncode, (0, 1, 3))
        self.assertEqual(self.source.read_bytes(), source)
        self.assertNotIn(b"private-member", result.stdout)
        return json.loads(result.stdout)

    def test_owner_positions_for_lexicons_slides_profiles_and_sounds(self):
        data = by_owner()
        result = self.refs(data)
        expected = {"PronunciationLexicon": 1, "OutputProfile": 3, "SlideResource": 1, "Namespace": 1,
                    "ExternalSound": 1}
        self.assertEqual(sorted(x["Role"] for x in result), sorted(k for k in expected for _ in range(expected[k])))
        slide, = [x for x in result if x["Role"] == "SlideResource"]
        self.assertEqual((slide["OwnerObject"], slide["Path"]), (9, "/Names/1"))
        self.assertEqual(len([x for x in result if x["Role"] == "OutputProfile" and x["Page"] == 1]), 2)
        stats = self.audit(data)["Attachments"]
        self.assertEqual(stats["Roles"], expected)
        self.assertEqual((stats["Uses"], stats["IndirectUses"], stats["DirectUses"], stats["SimpleUses"],
                          stats["InvalidUses"], stats["AssociatedSpecifications"]), (7, 5, 1, 1, 0, 0))
        self.assertEqual([x["Info"]["Name"] for x in self.inspect(data)["Attachments"]], ["private-member"])

    def test_activation_scripts_are_counted_without_running_them(self):
        data = media(b"/Activation << /Configuration 13 0 R /View 17 0 R /Scripts [11 0 R] >>")
        refs = self.refs(data)
        script, = [x for x in refs if x["Role"] == "ActivationScript"]
        self.assertEqual((script["Path"].split("/")[-2:], script["Specification"]["ObjectNumber"]),
                         (["Scripts", "0"], 11))
        self.validate(data)
        stats = self.report["Attachments"]
        self.assertEqual(stats["Roles"]["ActivationScript"], 1)
        self.assertGreaterEqual(stats["MediaSpecifications"], 1)
        malformed = self.audit(media(b"/Activation << /Scripts [(private-member)] >>"))
        self.assertGreater(malformed["Attachments"]["InvalidUses"], 0)
        self.assertIn("attachment.owner", {i["Code"] for i in malformed["Issues"]})

    def test_malformed_dictionary_owners_independently_reported(self):
        docdata = version2({
            1: doc.catalog(b"/StructTreeRoot << /PronunciationLexicon [(private-member)] >> "
                           b"/OutputIntents [<< /DestOutputProfileRef << /URLs [false] >> >>] /AF [42]")})
        report = self.audit(docdata)
        stats = report["Attachments"]
        self.assertEqual((stats["InvalidUses"], stats["Uses"]), (3, 3))
        self.assertCountEqual([e["Message"].split("the ")[-1] for e in report["Issues"] if e["Code"]=="attachment.owner"],
                              ["PronunciationLexicon entry.", "OutputProfile entry.", "AF entry."])

    def test_usage_counts_separate_owners_from_distinct_streams(self):
        data = alias_document()
        self.validate(data)
        stats = self.report["Attachments"]
        self.assertEqual(stats["Roles"], {"EmbeddedFiles": 2, "AF": 1, "GoToR": 1})
        expected = dict(Uses=4, SimpleUses=1, DirectUses=0, IndirectUses=3, Specifications=2,
                        AssociatedSpecifications=1, EmbeddedStreams=2, LinkedStreams=2, RelatedEntries=2,
                        AvailableStreams=2, UnavailableStreams=0, CheckedDigests=2, CheckedSizes=2, CheckedBytes=6)
        self.assertEqual({key: stats[key] for key in expected}, expected)
        self.assertEqual(stats["Relationships"], {"Data": 1})

    def test_conditional_association_metadata_follows_both_ef_entries(self):
        data = version2({
            1: doc.catalog(b"/AF [5 0 R]"),
            5: b"<< /Type /Filespec /F (f) /UF (u) /AFRelationship /Source /EF << /F 6 0 R /UF 7 0 R >> >>",
            6: core.stream(b"f", b"/Type /EmbeddedFile"),
            7: attachment(b"u", b"/Params << /CreationDate (D:2026) >>")})
        issues = self.validate(data, "attachment.associatedMediaType", "attachment.associatedParams",
                               "attachment.associatedModDate")
        self.assertEqual(issues["attachment.associatedModDate"]["ObjectNumber"], 7)
        self.assertEqual(issues["attachment.associatedMediaType"]["ObjectNumber"], 6)
        self.assertEqual(issues["attachment.associatedParams"]["ObjectNumber"], 6)

    def test_relationship_values_and_extension_classification(self):
        values = ["Source", "Data", "Alternative", "Supplement", "FormData", "Schema", "Unspecified", "ABCp_private"]
        specs = {5+i: b"<< /F (private-member) /AFRelationship /%s >>" % name.encode() for i, name in enumerate(values)}
        targets = b" ".join(b"%d 0 R" % n for n in specs)
        data = version2({1: doc.catalog(b"/AF ["+targets+b"]"), **specs})
        self.validate(data)
        stats = self.report["Attachments"]
        self.assertEqual(stats["Relationships"], {**{k:1 for k in values[:-1]}, "Custom":1})
        self.assertEqual((stats["ExternalSpecifications"], stats["AssociatedSpecifications"]), (8, 8))
        self.assertNotIn("ABCp_private", json.dumps(self.report))
        missing = version2({1: doc.catalog(b"/AF [<< /F (missing) >>]")})
        self.validate(missing, "attachment.relationship")

    def test_unused_replacement_and_thumbnail_xobjects_retain_associations(self):
        data = version2({
            3: doc.page(b"/Resources << >> /Annots [5 0 R] /Thumb 7 0 R"),
            5: b"<< /Subtype /Redact /Rect [0 0 0 0] /RO 6 0 R >>",
            6: core.stream(b"", b"/Subtype /Form /BBox [0 0 1 1] /Resources << >> /AF [8 0 R]"),
            7: core.stream(b"\0", b"/Subtype /Image /Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceGray /AF [8 0 R]"),
            8: b"<< /Type /Filespec /F (external) /AFRelationship /Alternative >>"})
        item, = self.inspect(data)["AssociatedFiles"]
        self.assertCountEqual([(x["Scope"], x["ObjectNumber"], x["Page"]) for x in item["Sources"]],
                              [("Form",6,1), ("Image",7,1)])
        self.assertEqual(self.audit(data)["Attachments"]["Roles"], {"AF":2})

    def test_marked_content_relationships_and_inactive_properties(self):
        objects = {
            3: doc.page(b"/Resources << /Properties << /A << /MCAF [5 0 R] >> /B << /MCAF [6 0 R] >> >> >>"),
            5: b"<< /F (one) /AFRelationship /Source >>", 6: b"<< /F (two) /AFRelationship /Supplement >>"}
        data = version2(objects,b"/AF /A BDC q Q EMC /AF /A BDC q Q EMC")
        item, = self.inspect(data)["AssociatedFiles"]
        self.assertEqual([s["Property"] for s in item["Sources"]], ["A", "A"])
        self.assertEqual(self.audit(data)["Attachments"]["Roles"], {"MCAF": 2})
        broken = version2({**objects,6:b"<< /F (two) >>"},b"q Q")
        self.validate(broken, "attachment.relationship")

    def test_name_escaped_mime_tokens_and_edition_sensitive_hash(self):
        for modern in (False, True):
            for valid in (b"text#2Fplain", b"application#2fx.priv+xml", b"image#2Fsvg+xml"):
                self.validate(subtype(valid, modern))
            for invalid in (b"text", b"#2Fdata", b"image#2F", b"x#2Fy#2Fz", b"x#2Ff#3Bs", b"x#2Fn#3Da",
                            b"x#2F#40", b"x#2F#7F", b"a#2F#5C", b"a#2F#2A"):
                self.validate(subtype(invalid, modern), "attachment.mediaType")
        self.validate(subtype(b"ABCp_Registered", False))
        self.validate(subtype(b"ABCp_Registered", True), "attachment.mediaType")
        self.validate(subtype(b"text#2Fx#23local", False))
        self.validate(subtype(b"text#2Fx#23local", True), "attachment.mediaType")

    def test_typed_file_specification_listing_observes_copy_permission(self):
        source = encrypted(mu.PDF_ENCRYPT_AES_256, mu.PDF_PERM_PRINT, alias_document())
        self.source.write_bytes(source)
        for password in ("reader","owner"):
            proc = subprocess.run([*core.CHECK, "file-specs", self.source],
                                  env=dict(os.environ, FREESLATE_PDF_PASSWORD=password),
                                  capture_output=True, timeout=30)
            self.assertEqual(proc.returncode, 2 if password == "reader" else 0)
            if password == "reader":
                self.assertEqual(proc.stdout, b"")
            else:
                self.assertEqual(len(json.loads(proc.stdout)["Files"]), 2)
