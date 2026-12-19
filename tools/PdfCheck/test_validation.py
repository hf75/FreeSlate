"""Original, byte-level paired controls for the diagnostic reader."""
import json
import struct
from check_session import probe
import subprocess
import unittest
import test_pdf as core
import test_document as doc


def base(content=core.RED, extra=None, v20=False):
    items = {3: doc.page(b"/Resources << >>")}
    items.update(extra or {})
    data = core.pdf(content, items)
    if v20:
        ident = b"<00112233445566778899aabbccddeeff>"
        data = data.replace(b"%PDF-1.7", b"%PDF-2.0").replace(
            b"/Root 1 0 R >>", b"/Root 1 0 R /ID [" + ident + ident + b"] >>")
    return data


class TestValidation(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect

    def validate(self, data, *expected):
        self.source.write_bytes(data)
        proc = probe(core.CHECK, "validate", self.source, timeout=20)
        result = json.loads(proc.stdout)
        issues = {i["Code"]: i for i in result["Issues"]}
        self.assertEqual(self.source.read_bytes(), data)
        if expected:
            self.assertEqual(proc.returncode, 1, result)
            self.assertEqual(result["Outcome"], "ViolationsFound")
            for code in expected:
                self.assertIn(code, issues)
                self.assertEqual(issues[code]["Severity"], "Error")
        else:
            self.assertEqual(proc.returncode, 0, result)
            self.assertTrue(result["Completed"])
            self.assertEqual(result["Outcome"], "NoViolationsDetected")
            self.assertEqual(result["PagesExamined"], result["PageCount"])
        self.report = result
        return issues

    def test_strict_controls_and_tolerant_recovery(self):
        for v20 in (False, True):
            self.validate(base(v20=v20))
            self.assertEqual(self.report["ObjectsExamined"], 4)
            self.assertEqual(self.report["EffectiveVersion"], "2.0" if v20 else "1.7")
        broken = base().split(b"xref")[0]
        self.assertEqual(self.render(broken), (255, 0, 0))
        self.validate(broken, "RecoveredIndex")
        self.assertTrue(self.report["Recovered"])
        self.assertFalse(self.report["Completed"])

    def test_trailer_and_version_rules(self):
        self.validate(base().replace(b"1.7", b"2.0", 1), "MissingFileId")
        self.validate(base(v20=True).replace(b"aabbccddeeff", b"aabbccdd"), "FileIdLength")
        # A complete rewrite has no Prev pointer. Different IDs alone cannot
        # establish an error without independent evidence of a first write.
        self.validate(base(v20=True).replace(b"445566", b"445500", 1))
        self.validate(base().replace(b"/Size 5", b"/Size 4"), "TrailerSize")
        self.validate(base() + b"trailing", "EndOfFile")
        self.validate(base().replace(b"startxref\n", b"startxref "), "StartXrefLines")

    def test_permanent_id_across_incremental_updates(self):
        data = base(v20=True)
        prev = int(data.split(b"startxref\n")[1].splitlines()[0])
        obj = b"5 0 obj\n<< /Producer (Update) >>\nendobj\n"
        trailer = (b"xref\n5 1\n%010d 00000 n \ntrailer\n<< /Size 6 /Root 1 0 R /Info 5 0 R /Prev %d "
                   b"/ID [<00112233445566778899aabbccddeeff><ffeeddccbbaa99887766554433221100>] >>\n"
                   b"startxref\n%d\n%%%%EOF\n" % (len(data), prev, len(data) + len(obj)))
        self.validate(data + obj + trailer)
        self.validate(data + obj + trailer.replace(b"445566", b"445500", 1), "FileIdMismatch")

    def test_header_and_catalog_upgrade(self):
        self.validate(base().replace(core.HEADER[-6:-1], b"%abcd"))
        binary = base(extra={5: core.stream(b"\x82\x81\x80")})
        self.validate(binary.replace(core.HEADER[-6:-1], b"%abcd"), "BinaryMarker")
        old_catalog = base(extra={1: doc.catalog(b"/Version /1.3")})
        self.assertEqual(self.inspect(old_catalog)["Version"], "1.7")
        newer = base(extra={1: doc.catalog(b"/Version /2.0")})
        self.assertEqual(self.inspect(newer)["Version"], "2.0")
        self.validate(newer, "MissingFileId")

    def test_unreferenced_filter_declarations(self):
        chain = b"/Filter [/Crypt /ASCIIHexDecode] /DecodeParms [<< >> null]"
        self.validate(base(extra={5: core.stream(b">", chain)}))
        self.validate(base(extra={5: core.stream(b"", chain)}), "ASCIIHexEOD")
        self.validate(base(extra={5: core.stream(b"", b"/Filter /Fl /DecodeParms []"),
                                  6: core.stream(b"", b"/Filter [/FlateDecode /Crypt] /DecodeParms [null]")}),
                      "FilterAbbreviation", "FilterParameters", "CryptPosition")
        self.validate(base(extra={5: core.stream(b"", b"/Filter [/FlateDecode 42]")}), "FilterType")

    def test_requirement_declarations_are_inert(self):
        source = base(extra={1: doc.catalog(b"/Requirements [5 0 R] /Names << /JavaScript << /Names [(secret) 6 0 R] >> >>"),
                             6: b"<< /S /JavaScript /JS (PRIVATE) >>",
                             5: b"<< /Type /Requirement /S /EnableJavaScripts /V /2.0 /Penalty 50 "
                                b"/RH [<< /S /JS /Script (secret) >> << /S /NoOp >>] >>"}, v20=True)
        data = self.inspect(source)
        self.assertNotIn("secret", json.dumps(data))
        req, = data["Requirements"]
        self.assertEqual((req["Kind"], req["Version"], req["Penalty"], req["Handlers"]),
                         ("EnableJavaScripts", "2.0", 50, ["JS", "NoOp"]))
        proc = subprocess.run([*core.CHECK, "validate", self.source], capture_output=True, timeout=20)
        self.assertEqual(proc.returncode, 3, proc.stderr)
        issue, = json.loads(proc.stdout)["Issues"]
        self.assertEqual((issue["Code"], issue["ObjectNumber"]), ("DocumentRequirement", 5))
        self.validate(base(extra={1: doc.catalog(b"/Requirements [<< /RH 3 >>]")}), "RequirementType", "RequirementHandler")

    def test_directory_deduplication_and_exit_status(self):
        def scan(code):
            proc = subprocess.run([*core.CHECK, "validate", self.out], capture_output=True, timeout=30)
            self.assertEqual(proc.returncode, code, proc.stderr)
            return [json.loads(line) for line in proc.stdout.splitlines()]
        self.assertEqual(scan(2), [])
        self.source.write_bytes(base())
        (self.out / "duplicate.PDF").write_bytes(base())
        self.assertEqual(len(scan(0)), 1)
        (self.out / "other.pdf").write_bytes(base(extra={5: core.stream(b"", b"/Filter /Extension")}))
        self.assertEqual(len(scan(3)), 2)
        (self.out / "invalid.pdf").write_bytes(b"invalid")
        self.assertEqual({row["report"]["Outcome"] for row in scan(1)},
                         {"Incomplete", "NoViolationsDetected", "ViolationsFound"})

    def test_object_format_and_unreferenced_data(self):
        data = base(extra={5: b"<< /Key 1 /K#65y 2 /Bad /#00 >>", 6: b"[1e3 1 2]"})
        issues = self.validate(data, "DuplicateKey", "NameNull", "NumericSyntax")
        self.assertEqual(issues["DuplicateKey"]["ObjectNumber"], 5)
        self.assertEqual(issues["NumericSyntax"]["ObjectNumber"], 6)
        self.validate(base(extra={5: b"<< /Valid (nothing) /V null >>"}))
        self.validate(base().replace(b" 00000 n \n", b" 00000 n  \n", 1), "XrefRow")
        self.validate(base().replace(b"0000000000 65535 f", b"0000000000 00000 f"), "ObjectZero")
        self.validate(base().replace(b"endobj\nxref", b"      \nxref"), "MissingEndObject")

    def test_stream_length_and_line_endings(self):
        data = base()
        self.validate(data.replace(b"/Length %d" % len(core.RED), b"/Length 10"), "StreamLength")
        self.validate(data.replace(b"stream\n1", b"stream 1"), "StreamEol")
        self.validate(base(extra={4: b"<< /Length 5 0 R >>\nstream\r\n" + core.RED + b"\nendstream",
                                  5: str(len(core.RED)).encode("ascii")}))
        self.validate(base(extra={5: core.stream(b"a\nendstream\nb")}))
        self.validate(base(extra={5: core.stream(b"abcd", b"/Filter 7")}), "FilterType")

    def test_tree_consistency_and_inheritance(self):
        self.validate(core.pdf(), "MissingResources")
        self.validate(core.pdf(extra={2: core.PAGES[:-2] + b"/Resources << >> >>"}))
        self.validate(base(extra={2: core.PAGES.replace(b"Count 1", b"Count 4")}), "PageCount")
        bad = doc.page(b"/Resources << >> /Rotate 80 /CropBox [0 0 120 90] /BleedBox [1 2 3]")
        issues = self.validate(base(extra={3: bad.replace(b"/Parent 2", b"/Parent 4")}),
                               "PageParent", "PageRotation", "PageRectangle")
        self.assertEqual(issues["PageParent"]["Page"], 1)
        self.assertEqual(issues["PageParent"]["ObjectNumber"], 3)
        self.validate(base(extra={3: doc.page(b"/Resources << >> /Rotate -270 /UserUnit 1.5")}))

    def test_annotation_presence_exceptions(self):
        def annotation(kind, rect=b"0 0 10 10", extra=b"", v20=True):
            return base(extra={3: doc.page(b"/Resources << >> /Annots [5 0 R]"),
                               5: b"<< /Subtype /" + kind + b" /Rect [" + rect + b"] " + extra + b" >>"}, v20=v20)
        self.validate(annotation(b"Square"), "MissingAppearance")
        self.validate(annotation(b"Square", b"0 0 0 10"), "MissingAppearance")
        self.validate(annotation(b"Text", b"3 4 3 4"))
        self.validate(annotation(b"Link", extra=b"/Dest [3 0 R /Fit]"))
        self.validate(annotation(b"Link", extra=b"/Dest [3 0 R /Fit] /A << /S /Named /N /NextPage >>"), "LinkTargets")
        self.validate(annotation(b"Square", extra=b"/AP << >>"), "NormalAppearance")

    def test_name_tree_byte_order_limits_and_cycles(self):
        def names(tree, extra=None):
            return base(extra={1: doc.catalog(b"/Names << /AP 5 0 R >>"),
                4: core.stream(core.RED, b"/Subtype /Form /BBox [0 0 120 90] /Resources << >>"),
                5: tree, **(extra or {})})
        # A string precedes its own extension. Octets are unsigned, including
        # the two bytes of a potential Unicode byte order marker.
        self.validate(names(b"<< /Names [(a) 4 0 R (aa) 4 0 R <80> 4 0 R <feff> 4 0 R] >>"))
        self.validate(names(b"<< /Names [(a) 4 0 R <61> 4 0 R] >>"), "TreeOrder")
        self.validate(names(b"<< /Names [/A 4 0 R] >>"), "TreeKey")
        self.validate(names(b"<< /Names [(A)] >>"), "TreePairs")
        self.validate(names(b"<< /Kids [5 0 R] >>"), "TreeNode")
        self.validate(names(b"<< /Kids [6 0 R] /Names [] >>", {6: b"<< >>"}), "TreeShape")
        self.validate(names(b"<< /Kids [<< /Names [] >>] >>"), "TreeKids")
        self.validate(names(b"<< /Limits [(a)(a)] /Names [(a) 4 0 R] >>"), "TreeRootLimits")
        root = b"<< /Kids [6 0 R 7 0 R] >>"
        leaves = {6: b"<< /Names [(a) 4 0 R (b) 4 0 R] /Limits [(a)(b)] >>",
                  7: b"<< /Names [(c) 4 0 R] /Limits [(c)(c)] >>"}
        self.validate(names(root, leaves))
        leaves[7] = b"<< /Names [(b) 4 0 R] /Limits [(c)(c)] >>"
        issues = self.validate(names(root, leaves), "TreeOrder", "TreeLimits")
        self.assertEqual(issues["TreeLimits"]["ObjectNumber"], 7)

    def test_number_tree_numeric_order_and_nested_limits(self):
        def labels(numbers):
            return base(extra={1: doc.catalog(b"/PageLabels 5 0 R"), 5: numbers})
        self.validate(labels(b"<< /Nums [0 << /S /D >>] >>"))
        self.validate(labels(b"<< /Nums [1 << /S /D >>] >>"), "FirstPageLabel")
        self.validate(labels(b"<< /Nums [0 << >> 0.5 << >>] >>"), "TreeKey")
        def lookup(limit):
            return base(extra={1: doc.catalog(b"/StructTreeRoot << /Type /StructTreeRoot /ParentTree 5 0 R >>"),
                               5: b"<< /Kids [6 0 R] >>",
                               6: b"<< /Kids [7 0 R] /Limits [2 " + limit + b"] >>",
                               7: b"<< /Nums [2 [] 10 []] /Limits [2 10] >>"})
        self.validate(lookup(b"10"))
        self.validate(lookup(b"11"), "TreeLimits")

    def test_object_stream_members_and_offsets(self):
        def packed(second=b"8", first=b"42 ", more=b"", pad=b"", kind=b"ObjStm"):
            header = b"7 0 " + second + b" " + str(len(first)).encode() + b" " + pad
            entries = b"/Type /%s /N 2 /First %d " % (kind, len(header)) + more
            data, pos = core.objects({1: core.CATALOG, 2: core.PAGES, 3: doc.page(b"/Resources << >>"),
                                      4: core.stream(core.RED), 5: core.stream(header + first + b"(a)", entries)})
            pos[6] = len(data)
            rows = [(0, 0, 65535)] + [(1, pos[i], 0) for i in range(1, 7)] + [(2, 5, 0), (2, 5, 1)]
            table = b"".join(struct.pack(">BIH", *row) for row in rows)
            data += b"6 0 obj\n" + core.stream(table, b"/Type /XRef /Size 9 /Root 1 0 R /W [1 4 2]")
            return bytes(data + b"\nendobj\nstartxref\n%d\n%%%%EOF\n" % pos[6])
        self.validate(packed())
        self.validate(packed(first=b"(abc) % comment\n"))
        self.validate(packed(second=b"7"), "ObjectStreamNumber")
        self.validate(packed(first=b"42 false "), "CompressedBoundary")
        self.validate(packed(first=b"1 0 R "), "CompressedValue")
        self.validate(packed(pad=b"extra "), "ObjectStreamHeader")
        self.validate(packed(kind=b"Other"), "ObjectStreamType")
        self.validate(packed(more=b"/Extends 5 0 R"), "CyclicObjectStreams")
        self.validate(packed(more=b"/Extends 3 0 R"), "ObjectStreamParent")
        modern = packed(more=b"/Private 7 0 R").replace(b"%PDF-1.7", b"%PDF-2.0")
        self.validate(modern, "CompressedStreamEntry")

    def test_image_processing_limit_is_not_a_file_violation(self):
        def image(width):
            entries = (b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /BitsPerComponent 8 "
                       b"/Width %d /Height 1" % width)
            return base(b"/Im Do", {3: doc.page(b"/Resources << /XObject << /Im 5 0 R >> >>"),
                                    5: core.stream(bytes(100001), entries)})
        self.source.write_bytes(image(100001))
        proc = subprocess.run([*core.CHECK, "validate", self.source], capture_output=True, timeout=20)
        report = json.loads(proc.stdout)
        self.assertEqual(proc.returncode, 3, report)
        self.assertEqual(report["Outcome"], "Incomplete")
        self.assertIn("ProcessingLimit", {i["Code"] for i in report["Issues"]})
        self.validate(image(0), "InvalidData")

    def test_xmp_properties_and_stream_field(self):
        xmp = (b'<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
               b'<rdf:Description xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmlns:pdf="http://ns.adobe.com/pdf/1.3/" '
               b'pdf:Producer="PdfTest" xmp:CreatorTool="Origin"><xmp:CreateDate>2026-02-01</xmp:CreateDate>'
               b'</rdf:Description></rdf:RDF>')
        data = base(extra={1: doc.catalog(b"/AcroForm << /Fields [5 0 R] >> /Metadata 7 0 R"),
                           3: doc.page(b"/Resources << >> /Annots [5 0 R]"),
                           5: b"<< /FT /Tx /Subtype /Widget /T (name) /V 6 0 R /Rect [5 5 100 50] >>",
                           6: core.stream(b"\xfe\xff\x00A\x00d\x00a"),
                           7: core.stream(xmp, b"/Type /Metadata /Subtype /XML")})
        info = self.inspect(data)
        self.assertEqual(info["Fields"][0]["Values"], ["Ada"])
        self.assertEqual([info["Creator"], info["Producer"], info["CreationDate"]], ["Origin", "PdfTest", "2026-02-01"])
        self.render(data)
        self.assertEqual(self.page["Annotations"][0]["Value"], "Ada")
