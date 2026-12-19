"""Collection schema binding is per file or folder, even with shared CI dictionaries."""
import io
import unittest
import zlib

from pypdf import PdfReader

import test_pdf as core
import test_document as doc
from test_associated import attachment, spec, version2
from test_collection import TestCollection as _Collection, action, add, flat, string, value
from test_validation import TestValidation as _Validation


def schema(modern=True):
    return (b"/Schema << /name << /Subtype /F /N (Name) /E true >> "
            b"/alternate << /Subtype /F /N (File) >> "
            b"/caption << /Subtype /Desc /N (Description) /E true >> "
            b"/changed << /Subtype /ModDate /N (Time) /E true >> "
            b"/created << /Subtype /CreationDate /N (When) /E true >> "
            b"/size << /Subtype /Size /N (Decoded) >> "
            b"/count << /Subtype /N /N (Revenue) /E true >> " +
            (b"/stored << /Subtype /CompressedSize /N (Encoded) >>" if modern else b"") + b" >>")


def bound(modern=True, changes=None, extras=None, tree=b"(A) 5 0 R", config=b""):
    data = b"abc" * 100
    item = (b"<< /Type /CollectionItem /name << /P (File ) /D (name.txt) /Private 9 >> "
            b"/alternate (name.txt) /caption << /P (Note ) /D (details) >> /count 0 "
            b"/changed (D:20250314150000+03'00') /created (D:202501) /size 300 " +
            (b"/stored %d" % len(zlib.compress(data)) if modern else b"") + b" >>")
    for old, new in (changes or {}).items():
        assert old in item
        item = item.replace(old, new)
    extra = {1: doc.catalog(b"/Names << /EmbeddedFiles << /Names [" + tree + b"] >> >> "
                            b"/Collection << " + schema(modern) + b" " + config + b" >>"),
             3: doc.page(b"/Resources << >>"),
             5: spec(b"fallback", 6, b"/CI 7 0 R /Desc (details) /UF " + string("name.txt")),
             6: attachment(data, b"/Params << /Size 300 /CreationDate (D:202501) /ModDate (D:20250314120000Z) >>"),
             7: item, **(extras or {})}
    return version2(extra) if modern else core.pdf(extra=extra)


class TestCollectionBinding(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = _Validation.validate
    execute = _Collection.execute

    def test_collection_sources_unescape_names_normalize_dates_and_count_bytes(self):
        for modern in (False, True):
            data = bound(modern)
            self.validate(data)
            stats = self.report["Attachments"]
            self.assertEqual((stats["ComparedValues"], stats["Fields"], stats["Items"]),
                             (6 + int(modern), 7 + int(modern), 1))
            fields = self.inspect(data)["Collection"]["Items"][0]["Values"]
            self.assertEqual((fields["name"]["Display"], fields["alternate"]["Display"]), ("File name.txt", "name.txt"))
            self.assertEqual(fields["caption"]["Display"], "Note details")
            self.assertEqual(fields["changed"]["Text"], "D:20250314120000Z")
            self.assertEqual(fields["size"]["Number"], 300)
            if modern:
                self.assertEqual(fields["stored"]["Number"], len(zlib.compress(b"abc"*100)))

    def test_mismatched_metadata_is_diagnosed_without_overriding_source(self):
        for old, bad in [(b"/D (name.txt)", b"/D (fallback)"), (b"/D (details)", b"/D (forged)"),
                         (b"/size 300", b"/size 301"), (b"/stored %d" % len(zlib.compress(b"abc"*100)), b"/stored 300"),
                         (b"20250314150000", b"20250314150001"), (b"202501", b"202502")]:
            with self.subTest(field=old):
                data = bound(changes={old: bad})
                self.validate(data, "attachment.derivedValue")
                fields = self.inspect(data)["Collection"]["Items"][0]["Values"]
                self.assertEqual(fields["name"]["Text"], "name.txt")
                self.assertEqual(fields["caption"]["Text"], "details")
                self.assertEqual(fields["size"]["Number"], 300)
                self.assertEqual(fields["stored"]["Number"], len(zlib.compress(b"abc"*100)))

    def test_derived_values_compared_per_member_for_shared_items(self):
        extra = {8: spec(b"other", 6, b"/CI 7 0 R /Desc (details)")}
        data = bound(extras=extra, tree=b"(A) 5 0 R (B) 8 0 R")
        issues = self.validate(data, "attachment.derivedValue")
        self.assertEqual(issues["attachment.derivedValue"]["ObjectNumber"], 8)
        stats = self.report["Attachments"]
        self.assertEqual((stats["Specifications"], stats["Items"], stats["ComparedValues"]), (2, 1, 14))

    def test_schema_binding_and_optional_prefix_only_entries(self):
        for modern in (False, True):
            self.validate(bound(modern, {b"/count 0": b"/fee 0"}), "attachment.unknownField")
            self.validate(bound(modern, {b"/count 0": b"/count << /P (unknown) >>"}))
            data = bound(modern, {b"/D (details)": b""})
            self.validate(data)
            fields = self.inspect(data)["Collection"]["Items"][0]["Values"]
            self.assertEqual(fields["caption"]["Display"], "Note details")
            self.validate(bound(modern, {b"/size 300": b"/size 300.0"}), "attachment.item")
            self.validate(bound(modern, {b"/count 0": b"/count true"}), "attachment.item")

    def test_folder_values_have_their_own_sources(self):
        folder = (b"<< /ID 0 /Name (All) /Desc (root) /ModDate (D:20250401) /CI "
                  b"<< /name << /P (Folder ) /D (All) >> /changed (D:20250401) /caption (root) >> >>")
        data = bound(extras={8: folder}, config=b"/Folders 8 0 R")
        self.validate(data)
        self.assertEqual(self.report["Attachments"]["ComparedValues"], 10)
        self.validate(bound(extras={8: folder.replace(b"/D (All)", b"/D (Bad)")}, config=b"/Folders 8 0 R"),
                      "attachment.derivedValue")
        self.execute(data, action("rename", id=0, name="New"), add("next"), save=True)
        self.validate(self.saved)
        node = self.inspect(self.saved)["Collection"]["Folders"][0]
        self.assertEqual(node["Values"]["name"]["Display"], "Folder New")
        self.assertEqual(node["Values"]["changed"]["Text"], node["ModificationDate"])

    def test_edited_values_update_all_derived_copies_and_preserve_prefix(self):
        for modern in (False, True):
            data = bound(modern)
            self.execute(data, value("name", "edited.txt"), value("caption", "changed"),
                         value("changed", "D:20260104"), value("created", None), save=True)
            self.validate(self.saved)
            values = self.inspect(self.saved)["Collection"]["Items"][0]["Values"]
            self.assertEqual(values["name"]["Display"], "File edited.txt")
            self.assertEqual(values["alternate"]["Display"], "edited.txt")
            self.assertEqual(values["caption"]["Display"], "Note changed")
            reader = PdfReader(io.BytesIO(self.saved), strict=True)
            item = reader.root_object["/Names"]["/EmbeddedFiles"]["/Names"][1].get_object()["/CI"]
            self.assertEqual((item["/name"]["/D"], item["/name"]["/Private"]), ("edited.txt", 9))
            self.assertEqual((item["/caption"]["/D"], item["/changed"]), ("changed", "D:20260104"))
            self.assertNotIn("/created", item)

    def test_writer_limits_each_media_name_component(self):
        for modern in (False, True):
            original = flat(modern)
            for media in ("application/x.test+xml", "a"*127 + "/" + "c"*127):
                self.execute(original, add("valid", type=media), save=True)
                self.validate(self.saved)
            for media in ("+bad/data", "abc/-bad", "text/plain;charset=ascii", "a"*128+"/pdf",
                          "application/"+"c"*128, "x/x#20", "a/b/c", "a/*", "a/"):
                with self.subTest(media=media):
                    self.execute(original, add("invalid", type=media), fail=True)


del _Collection, _Validation
