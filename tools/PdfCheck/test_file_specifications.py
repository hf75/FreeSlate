"""ISO 32000 7.11. All paths and URLs are inert test data."""
import hashlib
import json
import subprocess
import unittest
import zlib

import test_pdf as core
import test_document as doc
import test_validation as checks
from test_associated import attachment, spec, version2
from test_attachment_validation import member
from test_navigation_validation import action
from test_revisions import update


class TestSpecifications(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate

    def path(self, raw, *options, fail=False):
        result = subprocess.run([*core.CHECK, "file-path", raw.hex(), *options], timeout=30, capture_output=True)
        self.assertEqual(result.returncode, 2 if fail else 0, result.stderr)
        if not fail:
            report = json.loads(result.stdout)
            for name in ("Dos", "Mac", "Unix"):
                report[name] = bytes.fromhex(report[name])
            report["Parts"] = [bytes.fromhex(value) for value in report["Parts"]]
            return report

    def inventory(self, data):
        self.source.write_bytes(data)
        result = subprocess.run([*core.CHECK, "file-specs", self.source], timeout=30, capture_output=True)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.source.read_bytes(), data)
        return json.loads(result.stdout)

    def test_file_path_escaped_separators_and_empty_components(self):
        parts = self.path(b"/vol/a\\/b//end/")
        self.assertTrue(parts["Absolute"])
        self.assertEqual(parts["Parts"], [b"vol", b"a/b", b"", b"end", b""])
        self.assertEqual(parts["Mac"], b"vol:a/b:end")
        self.assertEqual(self.path(b"")["Parts"], [b""])
        self.assertEqual(self.path(b"/")["Unix"], b"/")

    def test_file_path_relative_parent_cancellation(self):
        base = b"/store/projects/edition/doc.pdf".hex()
        path = self.path(b"../../images/fig.pdf", "--base", base)
        self.assertEqual(path["Unix"], b"/store/images/fig.pdf")
        self.assertEqual(self.path(b"/z/x", "--base", base)["Unix"], b"/z/x")
        self.assertEqual(self.path(b"../a\\/b/../c", "--base", base)["Unix"], b"/store/projects/c")
        self.path(b"a", "--base", b"relative".hex(), fail=True)

    def test_file_path_legacy_platform_spellings(self):
        self.assertEqual(self.path(b"/r/data/a.bin")["Dos"], b"r:\\data\\a.bin")
        self.assertEqual(self.path(b"//data/a.bin")["Dos"], b"\\data\\a.bin")
        self.assertEqual(self.path(b"/server/share/a.bin")["Dos"], b"server/share:\\a.bin")
        self.assertEqual(self.path(b"/Disk 1/data/a.bin")["Mac"], b"Disk 1:data:a.bin")
        self.assertEqual(self.path(b"data/a.bin")["Unix"], b"data/a.bin")

    def test_file_path_legacy_multibyte_names(self):
        value = self.path(b"images/\x89\\\\\x80\x9f\\/x")
        self.assertEqual(value["Parts"], [b"images", b"\x89\\\x80\x9f/x"])
        self.assertEqual(value["Unix"], b"images/\x89\\\x80\x9f/x")

    def test_relative_url_uses_path_bytes_without_navigation(self):
        base = ("--url-base", "https://host.invalid/one/two/file.pdf?previous=1#old")
        value = self.path(b"../x y/\x80a\\/b%23", *base)
        self.assertEqual(value["Url"], "https://host.invalid/one/x%20y/%80a%2Fb%2523")
        for raw in (b"other:abc", b"//other", b"/path", b"x?query", b"x#frag", b"x;params"):
            self.path(raw, *base, fail=True)

    def test_filespec_maintenance_active_dictionary_and_raw_ids(self):
        raw = b"/Type /Filespec /F <2F6469722F80FF> /UF <FEFF0041002F00C4> /V true /ID [<FF> <FEFF00>]"
        original = checks.base(extra={5: b"<< " + raw + b" >>", 6: b"<< /Type /Private /F (unrelated) >>"})
        item, = self.inventory(original)["Files"]
        self.assertEqual(item["UnicodeName"], "A/Ä")
        self.assertTrue(item["Absolute"] and item["Volatile"])
        self.assertEqual((item["F"], item["PermanentId"], item["ChangingId"]), ("2F6469722F80FF", "FF", "FEFF00"))
        self.assertEqual((item["ObjectNumber"], item["Generation"]), (5, 0))
        changed = update(original, item=5, size=7, value=b"<< /Type /Filespec /F (new) >>")
        current, = self.inventory(changed)["Files"]
        self.assertEqual(current["F"], "6E6577")
        self.assertIsNone(current["UnicodeName"])

    def test_filespec_prefers_unicode_but_preserves_byte_fallback(self):
        data = member(extra={5: b"<< /Type /Filespec /F <FEFF0041> /UF <EFBBBFCEA9> /EF << /F 6 0 R >> >>"})
        self.validate(data)
        info = self.inspect(data)["Attachments"][0]["Info"]
        self.assertEqual(info["Name"], "Ω")
        self.assertEqual(info["FileNames"]["F"].encode("latin1"), b"\xfe\xff\x00A")
        row, = self.inventory(data)["Files"]
        self.assertEqual(row["EmbeddedKeys"], ["F"])
        self.assertEqual(row["UnicodeName"], "Ω")
        self.validate(member(b"/UF <FEFFD800>"), "TextEncoding")
        self.validate(member(b"/Desc <EFBBBFF09F>"), "TextEncoding")

    def test_url_dictionary_inside_action_validates_without_exposing_target(self):
        for modern in (False, True):
            def make(raw):
                return action(b"/S /GoToR /D [0 /Fit] /F << /FS /URL /F <" + raw.hex().encode() + b"> >>", v20=modern)
            self.validate(make(b"https://example.invalid/path%20a.pdf?x=5"))
            self.validate(make(b"ftp://host.invalid/name"))
            for raw in (b"private", b"https://host.invalid/private a", b"https://host.invalid/%xy",
                        b"https://host.invalid/\x80", b"https://host.invalid/a\\b", b"9bad://host.invalid"):
                issue = self.validate(make(raw), "attachment.url")["attachment.url"]
                self.assertEqual(issue["Clause"], "7.11.5")
                self.assertEqual(issue["ObjectNumber"], 1)
                self.assertNotIn("host.invalid", json.dumps(self.report))
            self.validate(action(b"/S /GoToR /F (relative.pdf) /D [0 /Fit]", v20=modern))

    def test_mac_file_codes_and_compressed_resource_fork(self):
        blob = b"\xfffork\0" * 10
        def mac(entries):
            return checks.base(extra={
                1: doc.catalog(b"/Names << /EmbeddedFiles << /Names [(item) 5 0 R] >> >>"),
                5: spec(b"example", 6), 6: attachment(b"file", b"/Params << /Mac << " + entries + b" >> >>"),
                7: core.stream(zlib.compress(blob), b"/Filter /FlateDecode")})
        data = mac(b"/Subtype 1128354383 /Creator %d /ResFork 7 0 R" % int.from_bytes(b"TEST", "big"))
        self.validate(data)
        fork, = self.inventory(data)["Forks"]
        self.assertEqual(fork["Mac"], {"FileType": "CARO", "Creator": "TEST", "HasResourceFork": True})
        self.assertEqual(fork["Hash"], hashlib.sha256(blob).hexdigest().upper())
        for code in (b"1.0", b"-1", b"128", b"2147483648", b"(TEXT)"):
            self.validate(mac(b"/Subtype " + code), "attachment.macCode")
        self.validate(mac(b"/ResFork (not a stream)"), "attachment.resourceFork")

    def test_associated_file_requires_local_metadata_in_all_scopes(self):
        for key in (b"/AF [5 0 R]", b"/Resources << /Properties << /MF << /MCAF [5 0 R] >> >> >>"):
            def make(params):
                page = doc.page((b"/Resources << >> " if key.startswith(b"/AF") else b"") + key)
                return version2({3: page, 5: spec(b"item", 6, b"/AFRelationship /Data"), 6: attachment(b"x", params)})
            self.validate(make(b"/Params << /ModDate (D:20240101) >>"))
            error = self.validate(make(b""), "attachment.associatedParams")["attachment.associatedParams"]
            self.assertEqual(error["ObjectNumber"], 6)
            self.validate(make(b"/Params << /Size 1 >>"), "attachment.associatedModDate")
        self.validate(member(b"/AFRelationship /Data"))

    def test_embedded_stream_origin_includes_related_files(self):
        self.validate(version2({5: attachment(b"detached")}), "attachment.unlinked")
        self.validate(member(b"/RF << /F [(extra) 7 0 R] >>", extra={7: attachment(b"related")}))
        self.validate(checks.base(extra={5: attachment(b"old")}))

    def test_rich_media_assets_require_media_type(self):
        def asset(via_tree, stream):
            # EC3 #58. Exercise the Assets tree and a standalone instance
            # independently, with a complete appearance and configuration.
            target = b"11" if via_tree else b"6"
            return version2({3: doc.page(b"/Resources << >> /Annots [5 0 R]"),
                             5: b"<< /Subtype /RichMedia /Rect [1 1 4 4] /AP << /N 8 0 R >> "
                                b"/RichMediaContent << /Configurations [9 0 R] /Assets << /Names [(video) " +
                                (b"6" if via_tree else b"11") + b" 0 R] >> >> >>",
                             6: spec(b"video", 7, b"/UF (video)"), 7: stream,
                             8: core.stream(b"", b"/Type /XObject /Subtype /Form /BBox [0 0 3 3] /Resources << >>"),
                             9: b"<< /Instances [10 0 R] >>",
                             10: b"<< /Subtype /Video /Asset " + target + b" 0 R >>",
                             11: spec(b"video", 12, b"/UF (video)"), 12: attachment(b"control")})
        for via_tree in (True, False):
            self.validate(asset(via_tree, attachment(b"x")))
            self.validate(asset(via_tree, core.stream(b"x", b"/Type /EmbeddedFile")), "attachment.assetMediaType")

    def test_collection_text_cells_and_subitem_prefixes(self):
        config = b"/Collection << /Schema << /title << /Subtype /S /N (Name) >> >> >>"
        for cell in (b"<FEFFD800>", b"<< /D (ok) /P <FEFFD800> >>"):
            self.validate(member(b"/CI 7 0 R", extra={7: b"<< /title " + cell + b" >>"}, config=config), "TextEncoding")
        self.validate(member(b"/Thumb << >>"), "attachment.thumbnail")
