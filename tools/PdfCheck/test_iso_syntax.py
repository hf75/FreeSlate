"""Independent byte fixtures for edition, lexical, object and cross-reference rules."""
import struct
import unittest
import zlib

import test_pdf as core
import test_document as doc
import test_editions as editions
import test_validation as checks
from test_image_validation import image
from test_revisions import update
from test_attachment_validation import member


def marker(data, comment):
    # Rebuild the fixed-width byte offsets for a different second line.
    body, table = data.split(b"\nxref\n", 1)
    body = data[:9] + b"%" + comment + b"\n" + body[len(core.HEADER):]
    rows, trailer = table.split(b"trailer\n")
    rows = rows.splitlines(keepends=True)
    for i in range(1, len(rows) - 1):
        rows[i+1] = b"%010d 00000 n \n" % body.index(b"%d 0 obj\n" % i)
    return (body + b"\nxref\n" + b"".join(rows) + b"trailer\n" +
            trailer.split(b"startxref")[0] + b"startxref\n%d\n%%%%EOF\n" % (len(body)+1))


def xstream(entry, first=0, extra=None):
    data, pos = core.objects({1: core.CATALOG, 2: core.PAGES, 3: doc.page(b"/Resources << >>"),
                              4: core.stream(core.RED), **(extra or {})})
    pos[6] = len(data)
    rows = [(0, first, 65535), *((1, pos[i], 0) for i in range(1, 5)), entry, (1, pos[6], 0)]
    rows.extend((1, pos[i], 0) for i in range(7, 7+len(extra or {})))
    index = b"".join(struct.pack(">BII", *row) for row in rows)
    data += b"6 0 obj\n" + core.stream(index, b"/Type /XRef /Size %d /Root 1 0 R /W [1 4 4]" % len(rows))
    return bytes(data + b"\nendobj\nstartxref\n%d\n%%%%EOF\n" % pos[6])


class TestSyntax(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate
    audit = editions.TestEditions.audit

    def test_binary_comment_edition_and_catalog_upgrade(self):
        mixed = b"v\xff\xfe \x82\x80"
        self.validate(marker(checks.base(), mixed))
        data = checks.base(v20=True)
        self.validate(marker(data, b"\x80\x81\x82\x83 tail"))
        self.validate(marker(data, mixed), "BinaryMarker")
        upgraded = marker(checks.base(extra={1: doc.catalog(b"/Version /2.0")}), mixed)
        self.validate(upgraded, "BinaryMarker", "MissingFileId")
        self.assertEqual(self.report["EffectiveVersion"], "2.0")
        self.validate(marker(checks.base(), b"\x80\x81\x82"), "BinaryMarker")

    def test_whitespace_and_comments(self):
        for newline in (b"\n", b"\r", b"\r\n"):
            content = b"1% 0 /not-a-token\t)" + newline + b"0\x000\trg\x0c0 0 120 90 re f"
            data = checks.base(content, extra={5: b"[true%/false" + newline + b"false null]"})
            self.validate(data)
            self.assertEqual(self.render(data), (255, 0, 0))
        self.validate(checks.base(extra={5: b"[TRUE False NULL]"}), "ArrayValue")
        self.validate(checks.base(extra={5: b"[1\v2]"}), "NumericSyntax")

    def test_decimal_grammar(self):
        valid = b"[0 +0 -0 007 123 -001 +.8 -.5 0. 1.0 000.97]"
        for modern in (False, True):
            self.validate(checks.base(extra={5: valid}, v20=modern))
            for bad in (b"3+4", b".", b"+", b"16#FF", b"1E6", b"2.3.4", b"+1\v"):
                with self.subTest(token=bad):
                    issue = self.validate(checks.base(extra={5: b"["+bad+b"]"}, v20=modern), "NumericSyntax")
                    self.assertEqual(issue["NumericSyntax"]["ObjectNumber"], 5)

    def test_strings_and_escapes(self):
        def title(token):
            source = checks.base(extra={5: b"<< /Title " + token + b" >>"})
            return source.replace(b"/Root 1 0 R >>", b"/Root 1 0 R /Info 5 0 R >>")
        for token, expected in [(b"(A%()\rB\r\nC\nD)", "A%()\nB\nC\nD"),
                                (b"(A\\\rB\\\r\nC\\\nD)", "ABCD"),
                                (br"(\101\502\\\(\)\q)", "AB\\()q"),
                                (b"<41\t4\n2\x00\x0c4>", "AB@")]:
            data = title(token)
            self.validate(data)
            self.assertEqual(self.inspect(data)["Title"], expected)
        for token in (b"<4%bad\n1>", b"<4Z>"):
            self.validate(title(token), "HexStringDigit")

    def test_name_equality_and_null_values(self):
        self.validate(checks.base(extra={5: b"<< /a 1 /A null / 10 /#23 /#20 /Void 99 0 R >>"}))
        for bad, code in [(b"/A null /#41 1", "DuplicateKey"), (b"/B /Too#A", "InvalidNameEscape"),
                          (b"/#00 false", "NameNull"), (b"/B Hello", "DictionaryValue")]:
            self.validate(checks.base(extra={5: b"<< " + bad + b" >>"}), code)

    def test_brace_in_name_depends_on_edition(self):
        for raw in (b"/A{B", b"/A}B"):
            self.validate(checks.base(extra={5: raw}), "NameDelimiter")
            self.validate(checks.base(extra={5: raw}, v20=True))
            catalog = doc.catalog(b"/Version /2.0 /Private " + raw)
            self.validate(checks.base(extra={1: catalog}), "MissingFileId")
            self.assertNotIn("NameDelimiter", {i["Code"] for i in self.report["Issues"]})
        self.validate(checks.base(extra={5: b"[/A#7BB#7D ({})]"}))
        self.validate(checks.base(extra={1: doc.catalog(b"/Private /A{B")}), "NameDelimiter")

    def test_integer_fields_outside_page_tree(self):
        def labels(key):
            return checks.base(extra={1: doc.catalog(b"/PageLabels << /Nums [" + key + b" << /S /D >>] >>")})
        self.validate(labels(b"0"))
        self.validate(labels(b"0.0"), "TreeKey")
        for size, expected in ((b"3", ()), (b"3.0", ("attachment.size",))):
            self.validate(member(stream=core.stream(b"ABC", b"/Params << /Size " + size + b" >>")), *expected)
        def sound(keys):
            return checks.base(extra={3: doc.page(b"/Resources << >> /Annots [5 0 R]"),
                                      5: b"<< /Subtype /Link /Rect [5 5 35 35] /A << /S /Sound /Sound 6 0 R >> >>",
                                      6: core.stream(b"A", b"/Type /Sound /R 11025.0 " + keys)})
        for key in (b"/C 1.", b"/B 8.0"):
            self.validate(sound(key), "SoundParameters")
        self.validate(sound(b"/C 1 /B 8"))

    def test_content_numeric_types(self):
        inline = b"BI /W 1 /H 1 /CS /RGB /BPC 8 ID \x00\x00\xff EI"
        self.validate(checks.base(b"1.0 w 1 J 2 j BT 0 Tr ET /Span << /MCID 0 >> BDC EMC " + inline))
        for data, code in [(b"1.0 J", "line.style"), (b"2. j", "line.style"), (b"BT 0.0 Tr ET", "text.mode"),
                           (b"/Span << /MCID 0.0 >> BDC EMC", "marked.id"),
                           (inline.replace(b"/W 1", b"/W 1.0"), "inline.size"),
                           (inline.replace(b"/BPC 8", b"/BPC 8."), "inline.bits")]:
            with self.subTest(data=data):
                self.validate(checks.base(data), "content." + code)

    def test_limit_is_not_a_file_error(self):
        for modern, clause in ((False, "2.2"), (True, "6.3")):
            for item in (b"/" + b"z"*16385, b"9"*400, b"7"*1100):
                self.assertEqual(self.audit(checks.base(extra={5: item}, v20=modern), 3), {"ProcessingLimit"})
                self.assertEqual(self.report["Issues"][0]["Clause"], clause)
                self.assertFalse(self.report["Completed"])

    def test_stream_length_accepts_only_integer_objects(self):
        for length, expected in [(b"3", ()), (b"+03", ()), (b"3.0", ("StreamLengthType",)),
                                 (b"3.", ("StreamLengthType",)), (b"-1", ("StreamLengthType",)),
                                 (b"null", ("StreamLengthType",)), (b"(3)", ("StreamLengthType",))]:
            for indirect in (False, True):
                stream = core.stream(b"ABC").replace(b"/Length 3", b"/Length " + (b"6 0 R" if indirect else length))
                self.validate(checks.base(extra={5: stream, 6: length if indirect else b"3.0"}), *expected)
                if expected:
                    self.assertIn(5, [i["ObjectNumber"] for i in self.report["Issues"]])

    def test_stream_boundary_and_hint(self):
        for modern in (False, True):
            def sample(hint, gap=b"\x00\t\r\n\f "):
                return checks.base(extra={5: core.stream(b"%inside", b"/DL " + hint) + gap, 6: b"7"}, v20=modern)
            self.validate(sample(b"6 0 R"))
            self.validate(sample(b"0"))
            self.validate(sample(b"7.0"), "StreamDecodedLength")
            self.validate(sample(b"-1"), "StreamDecodedLength")
            self.validate(sample(b"7", b" % comment\n"), "AfterStream")
            payload = zlib.compress(b"%comment\n")
            for suffix in (b"", b"\n", b"\r", b"\r\n"):
                stream = core.stream(payload, b"/Filter /FlateDecode").replace(b"\nendstream", suffix + b"endstream")
                self.validate(checks.base(extra={5: stream}, v20=modern))
            longer = core.stream(payload + b"\n", b"/Filter /FlateDecode")
            self.validate(checks.base(extra={5: longer}, v20=modern), "FilterTrailingData")

    def test_sampled_function_integer_fields(self):
        keys = b"/FunctionType 0 /Domain [0 1] /Range [0 1] /Size [2] /BitsPerSample 8 /Order 1"
        def sample(entries):
            return checks.base(extra={5: core.stream(b"\x00\xff", entries), 6: b"2", 7: b"2.0"})
        self.validate(sample(keys))
        self.validate(sample(keys.replace(b"[2]", b"[6 0 R]")))
        for token, value, code in [(b"Type 0", b"Type 0.", "typeInteger"), (b"[2]", b"[7 0 R]", "sizeInteger"),
                                   (b"Sample 8", b"Sample 8.", "parameterInteger"), (b"Order 1", b"Order 1.", "parameterInteger")]:
            self.validate(sample(keys.replace(token, value)), "function." + code)

    def test_real_and_integer_with_same_value(self):
        pages = core.PAGES.replace(b"/Count 1", b"/Count 1.0")
        self.validate(checks.base(extra={2: pages}), "PageCount")
        self.validate(checks.base(extra={3: doc.page(b"/Resources <<>> /Rotate -90 /UserUnit 1.0")}))
        self.validate(checks.base(extra={3: doc.page(b"/Resources <<>> /Rotate -90.")}), "PageRotation")
        self.validate(checks.base().replace(b"/Size 5", b"/Size 5."), "TrailerSize")
        pic = image(b"/Mask [0 0 0 0 3.0 6]", b"/Width 1 /Height 1.", bits=b"/BitsPerComponent 8.")
        self.validate(checks.base(extra={5: pic}), "image.dimensions", "image.bits", "image.keyRange")
        pred = core.stream(zlib.compress(b"\0a"), b"/Filter /FlateDecode /DecodeParms "
                           b"<< /Predictor 12.0 /Colors 1. /Columns 1. /BitsPerComponent 8. >>")
        self.validate(checks.base(extra={5: pred}), "PredictorColors", "PredictorColumns", "PredictorValue", "PredictorBits")

    def test_external_content_is_not_local(self):
        for modern in (False, True):
            data = checks.base(extra={4: core.stream(core.RED, b"/F (no-such-file)")}, v20=modern)
            self.assertIn("ExternalStream", self.audit(data, 3))
            self.assertEqual(self.render(data), (255, 255, 255))
            self.assertTrue(any("External" in w for w in self.info["Warnings"]))
            self.assertEqual(self.render(checks.base(v20=modern)), (255, 0, 0))

    def test_free_list_links_in_table_and_stream(self):
        def classic(head, tail):
            return (checks.base().replace(b"0000000000 65535 f", b"%010d 65535 f" % head)
                    .replace(b"0 5\n", b"0 6\n").replace(b"/Size 5", b"/Size 6")
                    .replace(b"trailer\n", b"%010d 00001 f \ntrailer\n" % tail))
        for make in (classic, lambda a, b: xstream((0, b, 1), a)):
            self.validate(make(5, 0))
            self.validate(make(5, 5), "FreeListCycle")
            self.validate(make(5, 3), "FreeListTarget")
            self.validate(make(7, 0), "FreeListTarget")
            self.validate(make(0, 0), "FreeListDetached")
        self.validate(xstream((0, 0, 65535)))
        self.validate(xstream((0, 5, 65535)), "FreeListDetached")
        self.validate(checks.base().replace(b"\nxref\n", b"\nxref "), "XrefLine")

    def test_table_rows_comments_and_subsections(self):
        for modern in (False, True):
            base = checks.base(v20=modern)
            self.validate(base.replace(b" n \n", b" n\r\n").replace(b" f \n", b" f \r"))
            self.validate(base.replace(b" f \n", b" f \r\n"), "XrefRow")
            self.validate(base.replace(b"trailer\n", b"%unexpected\ntrailer\n"), "XrefComment")
            self.validate(base.replace(b"trailer\n", b"trailer\n%permitted\n"))
            two = base.replace(b"0 5\n", b"0 1\n").replace(b" f \n", b" f \n1 4\n")
            self.validate(two, "XrefSubsections")
        self.validate(update(checks.base(), item=5, size=6))
        self.validate(update(checks.base(), item=6, size=7), "XrefGap")
        self.validate(update(checks.base(), hybrid=True))
        gap = update(checks.base(), item=7, hybrid=True).replace(b"/Size 6", b"/Size 8")
        self.validate(gap, "XrefGap")

    def test_revision_inherits_info_entry(self):
        base = checks.base(extra={5: b"<< /Title (A) >>"})
        base = base.replace(b"/Root 1 0 R", b"/Root 1 0 R /Info 5 0 R")
        self.validate(update(base, size=6, trailer=b"/Root 1 0 R /Info 5 0 R"))
        self.validate(update(base, size=6), "RevisionInfo")

    def test_cross_stream_excludes_metadata_in_pdf20(self):
        raw = xstream((0, 0, 65535)).replace(b"%PDF-1.7", b"%PDF-2.0")
        raw = raw.replace(b"/W [", b"/ID [<" + b"af"*16 + b"><" + b"af"*16 + b">] /W [")
        self.validate(raw)
        for entry in (b"/AF []", b"/Metadata 4 0 R"):
            self.validate(raw.replace(b"/W [", entry + b" /W ["), "CrossReferenceMetadata")

    def test_cross_stream_types_and_generation(self):
        self.validate(xstream((0, 0, 65536)), "XrefGeneration")
        self.validate(xstream((0, 0, 1 << 31)), "XrefGeneration")
        unknown = xstream((3, 0, 0))
        self.validate(unknown, "CrossReferenceType")
        self.assertEqual(self.render(unknown), (255, 0, 0))

    def test_compressed_object_stream_length(self):
        packed = core.stream(b"5 0 5", b"/Type /ObjStm /First 4 /N 1")
        other = core.stream(b"9 0 0", b"/Type /ObjStm /First 4 /N 1")
        self.validate(xstream((2, 7, 0), extra={7: packed, 8: other}))
        self.validate(xstream((2, 7, 0), extra={7: packed, 8: other.replace(b"/Length 5", b"/Length 5 0 R")}),
                      "CompressedStreamLength")
        obj = checks.base(extra={5: other})
        obj = obj.replace(b"5 0 obj", b"5 1 obj").replace(b"00000 n \ntrailer", b"00001 n \ntrailer")
        self.validate(obj, "ObjectStreamGeneration")
