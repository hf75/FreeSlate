"""Edition-paired examples for the object and encoding terminology in 4/3 and 7."""
from io import BytesIO
import unittest
import zlib

import pypdf

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_file_specifications as files
import test_trap_networks as traps


def hex_string(data):
    return b"<" + data.hex().encode() + b">"


def literal(data):
    return b"(" + b"".join(b"\\%03o" % c for c in data) + b")"


class TestPdfConcepts(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    inventory = files.TestSpecifications.inventory
    validate = checks.TestValidation.validate

    def test_octets_literal_and_hex_strings_preserve_all_byte_values(self):
        content = bytes(range(256))
        for modern in (False, True):
            for encode in (literal, hex_string):
                body = b"<< /Type /Filespec /F (file.bin) /ID [" + encode(content) + b" " + encode(content[::-1]) + b"] >>"
                data = checks.base(extra={5:body},v20=modern)
                self.assertFalse(self.validate(data))
                entry, = self.inventory(data)["Files"]
                self.assertEqual(bytes.fromhex(entry["PermanentId"]), content)
                self.assertEqual(bytes.fromhex(entry["ChangingId"]), content[::-1])
                other = pypdf.PdfReader(BytesIO(data),strict=True).get_object(5)
                self.assertEqual([x.original_bytes for x in other["/ID"]],[content,content[::-1]])

    def test_six_lexical_spaces_and_comment_endings_are_independent_of_strings(self):
        for modern in (False, True):
            for eol in (b"\n", b"\r", b"\r\n"):
                paint = b"1%this 1 (is /not a token" + eol + b"0\x000\trg\x0c0 0 120 90 re f"
                token = b"<< /Type /Filespec /F (report) /ID [(A\rB\r\nC\nD)(A\\\rB\\\r\nC\\\nD)] >>"
                data = checks.base(paint,{5:token},v20=modern)
                self.assertFalse(self.validate(data))
                self.assertEqual(self.render(data),(255,0,0))
                row, = self.inventory(data)["Files"]
                self.assertEqual(bytes.fromhex(row["PermanentId"]),b"A\nB\nC\nD")
                self.assertEqual(bytes.fromhex(row["ChangingId"]),b"ABCD")
            self.validate(checks.base(extra={5:b"[1\v2]"},v20=modern),"NumericSyntax")

    def test_spaces_in_text_are_data_and_do_not_terminate_strings(self):
        source = "A\tB\nC\vD\fE\rF G\u00a0H\u2002I\u2028J"
        for modern in (False, True):
            prefix = hex_string(b"\xfe\xff"+source.encode("utf-16-be"))
            catalog = doc.catalog(b"/PageLabels << /Nums [0 << /P "+prefix+b" >>] >>")
            data = checks.base(extra={1:catalog},v20=modern)
            self.assertFalse(self.validate(data))
            self.assertEqual(self.inspect(data)["Page"]["Label"],source)

    def test_object_kinds_and_indirect_identity_in_a_page_graph(self):
        # The same references may be used twice. Preserve a null array slot.
        # A null dictionary value acts as a missing entry.
        for modern in (False,True):
            catalog = doc.catalog(b"/PageLabels 5 0 R")
            entries = {1:catalog,5:b"<< /N#75ms [0 6 0 R] >>",
                       6:b"<< /S null /P 7 0 R >>",7:b"(A)",
                       8:b"[true false null +2 -2.000 /Case /case 7 0 R 7 0 R [1] << /X (A) >>]"}
            data = checks.base(extra=entries,v20=modern)
            self.assertFalse(self.validate(data))
            self.assertEqual(self.inspect(data)["Page"]["Label"],"A")
            ref = pypdf.PdfReader(BytesIO(data),strict=True)
            self.assertEqual(ref.root_object.raw_get("/PageLabels").idnum,5)
            items = ref.get_object(8)
            self.assertEqual([type(x).__name__ for x in items],
                ["BooleanObject","BooleanObject","NullObject","NumberObject","FloatObject",
                 "NameObject","NameObject","IndirectObject","IndirectObject","ArrayObject","DictionaryObject"])
            self.assertNotEqual(items[5],items[6])
            self.assertEqual(items[7],items[8])
            for bad,code in [(b"[True false null]","ArrayValue"),
                             (b"<< /K 5 /#4B 7 >>","DuplicateKey"),
                             (b"<< /A Empty >>","DictionaryValue")]:
                self.validate(checks.base(extra={**entries,8:bad},v20=modern),code)

    def test_stored_length_and_filtered_content_are_separate(self):
        text = b"1 0 0 rg " + b"% /Length 1 endstream\r\n"*300 + b"0 0 120 90 re f"
        encoded = zlib.compress(text)
        for modern in (False,True):
            stream = b"<< /Filter /FlateDecode /Length 5 0 R >>\nstream\n"+encoded+b"\nendstream"
            data = checks.base(extra={4:stream,5:str(len(encoded)).encode()},v20=modern)
            self.assertFalse(self.validate(data))
            self.assertNotEqual(len(encoded),len(text))
            self.assertEqual(pypdf.PdfReader(BytesIO(data),strict=True).pages[0].get_contents().get_data(),text)
            self.assertEqual(self.render(data),(255,0,0))
            self.validate(checks.base(extra={4:stream,5:str(len(text)).encode()},v20=modern),"StreamLength")

    def test_running_text_and_heading_keep_distinct_roles_in_reading_order(self):
        import test_tagged_reading as tagged
        # The heading is painted after the paragraphs. The logical parent orders it first.
        body = b" ".join(b"/Span << /MCID %d /ActualText (%s) >> BDC EMC" % pair
                        for pair in [(1, b"One"), (2, b"Two"), (0, b"Lead")])
        for modern in (False, True):
            nodes = {
                5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R 8 0 R 9 0 R]] >> >>",
                6: b"<< /P 5 0 R /S /Document /K [7 0 R 8 0 R 9 0 R] >>",
                7: b"<< /P 6 0 R /Pg 3 0 R /S /H1 /K 0 >>",
                8: b"<< /P 6 0 R /Pg 3 0 R /S /P /K 1 >>",
                9: b"<< /P 6 0 R /Pg 3 0 R /S /P /K 2 >>"}
            info = self.inspect(tagged.simple(body, modern=modern, more=nodes))
            self.assertEqual(info["LogicalText"].splitlines(), ["Lead", "One", "Two"])
            self.assertEqual([x["Role"] for x in info["Structure"][0]["Children"]], ["H1", "P", "P"])

    def test_production_data_stays_with_its_record_and_appearance(self):
        import test_part_actions as parts
        job = b"<< /Channels [(print) (screen)] /Copies 3 /Media (A4) >>"
        data = parts.data([(11, b"<<", b"<< /Production " + job)])
        parent, first, second = self.inspect(data)["DocumentParts"]
        self.assertNotIn("Production", parent["Metadata"])
        self.assertIsNone(second["Metadata"])
        record = first["Metadata"]["Production"]["Properties"]
        self.assertEqual((record["Media"]["Text"], record["Copies"]["Number"]), ("A4", 3))
        self.assertEqual([v["Text"] for v in record["Channels"]["Items"]], ["print", "screen"])
        for modern in (False, True):
            for props, expected in [(traps.PARAMS, [8]), (b"/PCM /DeviceCMYK", [])]:
                net, = self.inspect(traps.example(modern=modern, props=props))["TrapNetworks"]
                self.assertEqual([a["Regions"] for a in net["Alternatives"]], [expected, []])

    def test_object_stream_can_pack_arbitrary_string_data_but_no_nested_stream(self):
        import struct

        def packed(member):
            header = b"7 0 "
            data, offsets = core.objects({
                1: core.CATALOG, 2: core.PAGES, 3: doc.page(b"/Resources << >>"),
                4: core.stream(core.RED),
                5: core.stream(header + member, b"/Type /ObjStm /N 1 /First 4")})
            offsets[6] = len(data)
            rows = [(0, 0, 65535)] + [(1, offsets[i], 0) for i in range(1, 7)] + [(2, 5, 0)]
            table = b"".join(struct.pack(">BIH", *r) for r in rows)
            trailer = b"/Type /XRef /Size 8 /Root 1 0 R /W [1 4 2] /ID [<0123456789ABCDEF0123456789ABCDEF><0123456789ABCDEF0123456789ABCDEF>]"
            data += b"6 0 obj\n" + core.stream(table, trailer)
            return bytes(data + b"\nendobj\nstartxref\n%d\n%%%%EOF\n" % offsets[6])

        raw = core.stream(b"not packed")
        for version in (b"1.7", b"2.0"):
            def example(member):
                return packed(member).replace(b"%PDF-1.7", b"%PDF-" + version)
            self.validate(example(b"(" + raw + b")"))
            self.validate(example(raw), "CompressedBoundary")
