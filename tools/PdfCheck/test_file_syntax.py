"""Physical sections, object intervals, edition-specific dictionaries and revision state."""
import json
import struct
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_revisions import update


IDS = b"/ID [<00112233445566778899aabbccddeeff><ffeeddccbbaa99887766554433221100>]"
ROOT = b"/Root 1 0 R"


def edition(data, modern):
    return data.replace(b"%PDF-1.7", b"%PDF-2.0", 1) if modern else data


def appendix(previous, objects=(), *, size=6, free=(), extra=b"", old=None, gen=0):
    """Emit the changed table rows only, allowing precise failures at the transition."""
    out = bytearray(previous + b"\n% appended\n")
    rows = {index: (at, generation, b"f") for index, at, generation in free}
    for number, value in objects:
        rows[number] = (len(out), gen, b"n")
        out += b"%d %d obj\n" % (number, gen) + value + b"\nendobj\n"
    if old is not None:
        rows[5] = (old, gen, b"n")
    xref = len(out)
    out += b"xref\n"
    for index, row in sorted(rows.items()):
        out += b"%d 1\n" % index + b"%010d %05d %s \n" % row
    if previous.startswith(b"%PDF-2.0") and b"/ID" not in extra:
        extra += b" " + IDS
    before = int(previous.rsplit(b"startxref\n", 1)[1].split()[0])
    out += b"trailer\n<< /Size %d /Prev %d %s %s >>\n" % (size, before, ROOT, extra)
    return bytes(out + b"startxref\n%d\n%%%%EOF\n" % xref)


def packed(modern=False, prefix=b"7 0 8 3 ", values=b"12090", omit_self=False, stale=False):
    """Numeric members at adjacent, independently addressed byte intervals."""
    page = doc.page(b"/Resources << >> /MediaBox [0 0 7 0 R 8 0 R]")
    stream = core.stream(prefix + values, b"/Type /ObjStm /N 2 /First %d" % len(prefix))
    data, pos = core.objects({1: core.CATALOG, 2: core.PAGES, 3: page if not stale else doc.page(b"/Resources << >>"),
                              4: core.stream(core.RED), 5: stream})
    pos[6] = len(data)
    rows = [(0, 0, 65535), *((1, pos[i], 0) for i in range(1, 7)), (2, 5, 0), (2, 5, 1)]
    if omit_self:
        rows[6] = (0, 0, 65535)
    if stale:
        rows[8] = (0, 0, 65535)
    table = b"".join(struct.pack(">BIH", *row) for row in rows)
    fields = b"/Type /XRef /Size 9 /Root 1 0 R /W [1 4 2] " + (IDS if modern else b"")
    data += b"6 0 obj\n" + core.stream(table, fields)
    return edition(bytes(data + b"\nendobj\nstartxref\n%d\n%%%%EOF\n" % pos[6]), modern)


def before_table(data, insertion):
    head, tail = data.rsplit(b"\nxref\n", 1)
    old = len(head) + 1
    return head + b"\n" + insertion + b"xref\n" + tail.replace(
        b"startxref\n%d\n" % old, b"startxref\n%d\n" % (old + len(insertion)))


class TestFileSyntax(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def test_syntax_body_boundaries_ignore_data_strings_and_comments(self):
        for modern in (False, True):
            control = diag.base(extra={5: core.stream(b"5 0 obj\nendobj\nxref\n%%EOF"), 6: b"(2 0 obj endobj)"}, v20=modern)
            self.validate(before_table(control, b"% 9 0 obj endobj\r\n% xref\n\t\x00"))
            end = control.rindex(b"\nxref\n") + 1
            issues = self.validate(before_table(control, b"7 0 obj\n100\nendobj\n"), "UnindexedObject")
            self.assertEqual(issues["UnindexedObject"]["ByteOffset"], end)
            issues = self.validate(before_table(control, b"rogue\n"), "FileBodyData")
            self.assertEqual(issues["FileBodyData"]["ByteOffset"], end)
            self.validate(before_table(control, b"% hides table"), "CommentOverlap")

    def test_syntax_index_cannot_point_inside_another_object(self):
        for modern in (False, True):
            control = diag.base(extra={5: core.stream(b"6 0 obj\n42\nendobj\n"), 6: b"42"}, v20=modern)
            self.validate(control)
            nested = control.index(b"6 0 obj")
            last = control.rindex(b"6 0 obj")
            broken = control.replace(b"%010d 00000 n " % last, b"%010d 00000 n " % nested)
            issues = self.validate(broken, "ObjectOverlap")
            self.assertEqual((issues["ObjectOverlap"]["ObjectNumber"], issues["ObjectOverlap"]["ByteOffset"]), (6, nested))

    def test_syntax_object_stream_members_do_not_consume_adjacent_digits(self):
        for modern in (False, True):
            control = packed(modern)
            self.validate(control)
            self.assertEqual(self.render(control), (255, 0, 0))
            self.assertEqual(self.rgb.size, (120, 90))
            self.validate(packed(modern, prefix=b"7 0 8 4 ", values=b"120\n90"))
            self.validate(packed(modern, prefix=b"7 0 8 6 ", values=b"120 1 90"), "CompressedBoundary")
            self.validate(packed(modern, prefix=b"7 0 8 3 0 ", values=b"12090"), "ObjectStreamHeader")
            self.validate(packed(modern, values=b"120(abc", stale=True), "CompressedBoundary")

    def test_syntax_cross_stream_indexes_itself(self):
        for modern in (False, True):
            self.validate(packed(modern))
            self.validate(packed(modern, omit_self=True), "MissingCrossReferenceStream")

    def test_syntax_catalog_map_scalar_and_optional_groups(self):
        for modern in (False, True):
            def catalog(entries, unused=None):
                return diag.base(extra={1: doc.catalog(entries), **(unused or {})}, v20=modern)
            self.validate(catalog(b"/URI << /Base (https://example.test/) >> /MarkInfo << /Marked false >> /AA null"))
            for entries, error in ((b"/URI 7", "CatalogEntry"), (b"/OpenAction /Fit", "CatalogEntry"),
                                   (b"/URI << /Base <FF> >>", "UriBase"), (b"/MarkInfo << /Marked 1 >>", "MarkInfoFlag")):
                self.validate(catalog(entries), error)
            self.validate(catalog(b"", {5: b"<< /Type /OCG /Name (test) >>"}), "MissingOcProperties")
            self.validate(catalog(b"/Private << /URI 5 /AA 8 /Type /Page >>"))
        self.validate(diag.base(extra={1: doc.catalog(b"/StructTreeRoot << /Type /StructTreeRoot >>")}, v20=True), "CatalogIndirect")

    def test_syntax_page_entry_values_and_piece_timestamp(self):
        for modern in (False, True):
            def page(entries):
                return diag.base(extra={3: doc.page(b"/Resources << >> " + entries)}, v20=modern)
            for tabs in (b"R", b"C", b"S", b"A", b"W"):
                errors = ("PageEntry",) if tabs in (b"A", b"W") and not modern else ()
                self.validate(page(b"/Tabs /" + tabs), *errors)
            self.validate(page(b"/PieceInfo << >> /LastModified (D:20241113)"))
            self.validate(page(b"/PieceInfo << >>"), "PageModified")
            self.validate(page(b"/LastModified (D:20241132)"), "PageModifiedDate")
            self.validate(page(b"/VP [false]"), "ViewportEntry")
            for bad in (b"/Trans /Dissolve", b"/StructParents 3.0", b"/Metadata (text)", b"/ID 2", b"/B 42"):
                self.validate(page(bad), "PageEntry")

    def test_syntax_directory_targets_and_rendition_encoding(self):
        for modern in (False, True):
            def tree(key, value, name=b"(one)"):
                return diag.base(extra={1: doc.catalog(b"/Names << /" + key + b" << /Names [" + name + b" " + value + b"] >> >>")},
                                 v20=modern)
            self.validate(tree(b"Pages", b"3 0 R"))
            self.validate(tree(b"Pages", b"2 0 R"), "NameTreeTarget")
            for key in (b"JavaScript", b"Templates", b"AP", b"IDS", b"URLS", b"AlternatePresentations", b"EmbeddedFiles"):
                self.validate(tree(key, b"(text)"), "NameTreeTarget")
            self.validate(tree(b"Renditions", b"<< >>"), "RenditionKey")
            self.validate(tree(b"Renditions", b"<< >>", b"<EFBBBF41>"), "RenditionKey")
        self.validate(tree(b"EmbeddedFiles", b"<< /Type /Filespec /F (external) >>"), "EmbeddedFileEntry")

    def test_syntax_info_id_and_threads_edition_changes(self):
        for modern in (False, True):
            data = diag.base(v20=modern).replace(ROOT, ROOT + b" /Info << /ModDate (D:20220305) >>")
            self.validate(data, *(() if modern else ("InfoDictionary",)))
            self.assertEqual(self.inspect(data)["DocumentInfo"]["ModDate"], "D:20220305")
        self.validate(diag.base(v20=True).replace(b"aabbccddeeff>", b"aabbccddeeff1234>"))
        self.validate(diag.base(v20=True).replace(b"aabbccddeeff>", b"aabbccdd>"), "FileIdLength")
        self.validate(diag.base(extra={1: doc.catalog(b"/Threads []")}, v20=True))

    def test_syntax_external_file_spec_and_parameters(self):
        for modern in (False, True):
            def stream(attrs):
                return diag.base(extra={5: core.stream(b"", attrs)}, v20=modern)
            self.validate(stream(b"/F 123"), "ExternalStreamType")
            self.validate(stream(b"/DecodeParms << /Columns 4 >>"), "FilterParameters")
            self.validate(stream(b"/F (other) /FDecodeParms [null]"), "FilterParameters")
            self.validate(stream(b"/Filter [] /DecodeParms []"))
            self.source.write_bytes(stream(b"/F (other) /FFilter /FlateDecode /FDecodeParms << >>"))
            p = core.probe("validate", self.source, timeout=20)
            report = json.loads(p.stdout)
            self.assertEqual(report["Outcome"], "Incomplete")
            self.assertIn("ExternalStream", {item["Code"] for item in report["Issues"] if item["Severity"] == "Limitation"})

    def test_syntax_prior_body_error_reported_with_prefix_and_position(self):
        for modern in (False, True):
            root = ROOT + (b" " + IDS if modern else b"")
            valid = diag.base(v20=modern)
            first = before_table(valid, b"orphan\n")
            middle = update(first, trailer=root)
            last = update(middle, trailer=root)
            self.validate(last, "PriorFileSyntax")
            history = self.report["HistoricalFiles"]
            self.assertEqual([(h["Number"], h["ByteLength"], h["ObjectsExamined"]) for h in history],
                             [(1, len(first), 4), (2, len(middle), 4)])
            self.assertEqual([h["Outcome"] for h in history], ["ViolationsFound", "NoViolationsDetected"])
            old = next(i for i in history[0]["Issues"] if i["Code"] == "FileBodyData")
            self.assertEqual(old["ByteOffset"], valid.index(b"\nxref\n") + 1)
            # Superseded content is outside structural inspection of a prefix.
            self.validate(update(diag.base(b"Q", v20=modern), trailer=root))
            self.assertTrue(self.report["HistoricalFiles"][0]["Completed"])

    def test_syntax_prior_unavailable_boundary_limits_inspection(self):
        damaged = update(diag.base().replace(b"%%EOF", b"%gone"))
        self.validate(damaged, "RevisionBoundary")
        first, = self.report["HistoricalFiles"]
        self.assertEqual(first["Outcome"], "Incomplete")
        self.assertIsNone(first["ByteLength"])
        self.assertFalse(self.report["Completed"])

    def test_syntax_prior_lookups_use_earlier_catalog_and_pages(self):
        entries = b"/Names << /Pages << /Names [(b) 3 0 R (a) 3 0 R] >> >>"
        first = diag.base(extra={1: doc.catalog(entries)})
        self.validate(update(first, 1, core.CATALOG))
        old, = self.report["HistoricalFiles"]
        self.assertIn("TreeOrder", {i["Code"] for i in old["Issues"]})
        self.assertEqual(old["Outcome"], "ViolationsFound")

    def test_syntax_reuse_delete_retire_and_generation(self):
        for modern in (False, True):
            original = diag.base(extra={5: b"(old)"}, v20=modern)
            deleted = appendix(original, free=[(0, 5, 65535), (5, 0, 1)])
            reused = appendix(deleted, [(5, b"(new)")], free=[(0, 0, 65535)], gen=1)
            self.validate(appendix(reused, [(5, b"(next)")], gen=1))
            self.validate(appendix(original, [(5, b"(new)")], gen=1), "RevisionGeneration")
            self.validate(appendix(original, free=[(0, 5, 65535), (5, 0, 2)]), "RevisionGeneration")
            self.validate(appendix(deleted, [(5, b"(new)")], free=[(0, 0, 65535)]), "RevisionGeneration")
            self.validate(appendix(diag.base(v20=modern), [(5, b"(new)")], gen=2), "RevisionGeneration")
            retired = original.replace(b"%010d 00000 n " % original.index(b"5 0 obj"), b"0000000000 65535 f ")
            retired = retired.replace(b"5 0 obj\n(old)\nendobj", b"% 0 obj\n%old)\n%ndobj")
            self.validate(retired)
            self.validate(appendix(retired, [(5, b"(new)")]), "RevisionRetired")

    def test_syntax_unchanged_rewound_and_private_trailer(self):
        for modern in (False, True):
            original = diag.base(extra={5: b"(old)"}, v20=modern)
            where = original.index(b"5 0 obj")
            self.validate(appendix(original, old=where), "RevisionUnchanged")
            altered = appendix(original, [(5, b"(new)")])
            self.validate(appendix(altered, old=where), "RevisionObjectLocation")
            private = original.replace(ROOT, ROOT + b" /XX_Keep (test)")
            # Carrying an entry forward satisfies the update rule, but both
            # editions prohibit the private trailer key itself (Annex E.1).
            self.validate(appendix(private, [(5, b"(new)")], extra=b"/XX_Keep (changed)"),
                          "PriorFileSyntax", "DeveloperTrailerKey")
            self.assertNotIn("RevisionTrailerEntry", [i["Code"] for i in self.report["Issues"]])
            self.assertIn("DeveloperTrailerKey", [i["Code"] for i in self.report["HistoricalFiles"][0]["Issues"]])
            # Repeating the standard Info reference is permissible.
            info = diag.base(extra={5:b"<< /Title (old) >>"}, v20=modern)
            info = info.replace(ROOT,ROOT+b" /Info 5 0 R")
            self.validate(appendix(info,[(5,b"<< /Title (new) >>")],extra=b"/Info 5 0 R"))
            self.validate(appendix(private, [(5, b"(new)")], extra=b"/XX_Keep null"), "RevisionTrailerEntry")
            self.validate(appendix(private, [(5, b"(new)")]), "RevisionTrailerEntry")

    def test_syntax_indirect_permanent_identifier_is_compared(self):
        for modern in (False, True):
            src = diag.base(extra={5: b"[<00112233445566778899aabbccddeeff><ffeeddccbbaa99887766554433221100>]"})
            src = edition(src.replace(ROOT, ROOT + b" /ID 5 0 R"), modern)
            data = appendix(src, [(5, b"[<00112233445566778899aabbccddeeff><00112233445566778899aabbccddeeff>]")],
                            extra=b"/ID 5 0 R")
            self.validate(data)
            self.validate(data.replace(b"00112233", b"11223344"))
            self.validate(data[:len(src)] + data[len(src):].replace(b"00112233", b"11223344", 1), "FileIdMismatch")

    def test_syntax_hybrid_compatibility_view_of_existing_objects(self):
        for modern in (False, True):
            raw = packed(modern)
            at = int(raw.rsplit(b"startxref\n", 1)[1].split()[0])
            content = raw[:raw.rindex(b"startxref\n")]
            prior = len(content)
            trailer = ROOT + (b" " + IDS if modern else b"")
            # The older view shares the page but cannot resolve its compressed dimensions.
            content += b"xref\n0 9\n0000000000 65535 f \n"
            for index in range(1,7):
                if index == 5:
                    content += b"0000000000 65535 f \n"
                else:
                    content += b"%010d 00000 n \n" % raw.index(b"%d 0 obj\n" % index)
            content += b"0000000000 65535 f \n" * 2
            content += b"trailer\n<< /Size 9 " + trailer + b" >>\nstartxref\n%d\n%%%%EOF\n" % prior
            body = content + b"xref\n0 0\ntrailer\n<< /Size 9 " + trailer
            body += b" /Prev %d /XRefStm %d >>\nstartxref\n%d\n%%%%EOF\n" % (prior, at, len(content))
            self.validate(body, *([] if modern else ["HybridHiddenRequired"]))
            first, = self.report["HistoricalFiles"]
            # The private fallback cannot resolve the current width or height.
            self.assertIn("PageRectangle", {item["Code"] for item in first["Issues"]})
            self.assertNotIn("UnindexedObject", {item["Code"] for item in first["Issues"]})
            self.assertEqual(self.render(body), (255,0,0))
            self.assertEqual(self.rgb.size, (120,90))

    def test_syntax_direct_info_revisions_and_long_permanent_identifier(self):
        from test_rotation_revision import TestRotationRevision
        from test_xmp_revision import TestXmpRevision
        import re
        source = diag.base(v20=True).replace(ROOT, ROOT + b" /Info << /CreationDate (D:20200202) /ModDate (D:20210304) >>")
        source = source.replace(b"aabbccddeeff>", b"aabbccddeeff12345678>")
        self.validate(source)
        for data in (TestRotationRevision.rotate(self, source, 1, 180),
                     TestXmpRevision.change(self, source, {"Titles":{"x-default":"long id"}})):
            self.validate(data)
            info = self.inspect(data)["DocumentInfo"]
            self.assertEqual(info["CreationDate"], "D:20200202")
            self.assertNotEqual(info["ModDate"], "D:20210304")
            self.assertRegex(data[len(source):], rb"/Info\s+\d+ 0 R")
            identifiers = re.findall(rb"/ID\s*\[\s*<([a-fA-F0-9]+)>",data)
            self.assertEqual(len(identifiers),2)
            self.assertEqual(identifiers[0].lower(),identifiers[1].lower())
            self.assertEqual(len(identifiers[0]),40)
