"""ISO 32000 operator grammar, independent stream scopes and forgiving reading."""
import json
import unittest

import test_pdf as core
import test_document as doc
from test_type_extra import COLOR, STENCIL, TYPE3, type3


class TestContentValidation(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def report(self, data):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertTrue(proc.stdout, proc.stderr.decode("utf8"))
        return json.loads(proc.stdout)["Issues"]

    def issues(self, data):
        issues = self.report(data)
        return [i["Code"][8:] for i in issues if i["Code"].startswith("content.")]

    def test_graphics_scope_errors(self):
        for data, expected in [(b"q", "graphics.open"), (b"Q", "graphics.end"), (b"BT", "text.open"),
                               (b"ET", "text.end"), (b"/Span BMC", "marked.open"), (b"EMC", "marked.end"),
                               (b"BX", "compatibility.open"), (b"EX", "compatibility.end"),
                               (b"BT BT ET ET", "text.nested"), (b"BT /Span BMC ET EMC", "nesting")]:
            with self.subTest(data=data):
                self.assertIn(expected, self.issues(core.pdf(data)))

    def test_pair_nesting_20(self):
        def modern(content):
            return core.pdf(content).replace(b"%PDF-1.7", b"%PDF-2.0")
        for data in [b"q BX Q EX", b"/Span BMC q EMC Q", b"BX BT EX ET", b"BT q ET Q"]:
            self.assertIn("nesting", self.issues(modern(data)))
        self.assertEqual(self.issues(modern(b"q /Span BMC BT q 20 20 Td Q BX NEW EX ET EMC Q")), [])

    def test_compatibility_and_unknown_operator(self):
        data = core.pdf(b"BX BX /Key << /A [1 2] >> Experimental EX Future EX " + core.RED)
        self.assertEqual(self.issues(data), [])
        self.assertEqual(self.render(data), (255, 0, 0))
        self.assertFalse(self.info["Warnings"])
        data = core.pdf(b"EX NewOperator")
        self.assertIn("operator.unknown", self.issues(data))
        self.render(data)
        self.assertIn("Unknown PDF operator NewOperator", self.info["Warnings"])
        self.assertIn("operand.count", self.issues(core.pdf(b"BX 1 0 rg EX")))

    def test_content_path_state(self):
        for data, expected in [(b"2 3 l n", "path.point"), (b"0 0 m 3 w S", "path.interrupted"),
                               (b"0 0 2 2 re W* 1 1 l n", "path.clip"), (b"0 0 1 1 re", "path.open"),
                               (b"W n", "path.empty"), (b"BT 1 1 m 2 2 l S ET", "text.object")]:
            with self.subTest(data=data):
                self.assertIn(expected, self.issues(core.pdf(data)))
        self.assertEqual(self.issues(core.pdf(b"0 0 m 0 5 l 5 5 5 0 0 0 c h W* b*")), [])

    def test_content_syntax_and_ranges(self):
        for data, expected in [(b"1 0 0 1 cm", "operand.count"), (b"12 w 5", "operand.trailing"),
                               (b"(name) Do", "operand.type"), (b"1 0 /x rg", "operand.type"),
                               (b"-1 w", "width"), (b"[0 0] 0 d", "dash"), (b"[-1 1] 0 d", "dash"),
                               (b"[1 /Invalid] 0 d", "dash"), (b"3 J", "line.style"), (b"8 Tr", "text.mode"),
                               (b"44 12 Tm", "text.outside"), (b"BT (x) Tj ET", "text.font"),
                               (b"BT [2 /Invalid] TJ ET", "text.array"), (b"BT 7 Tr 0 Tr ET", "text.clip"),
                               (b"1 0 d0", "glyph.context"), (b"ID", "inline.context")]:
            with self.subTest(data=data):
                self.assertIn(expected, self.issues(core.pdf(data)))
        self.assertEqual(self.issues(core.pdf(b"[] 0 d 0 w /Span << /ActualText (a) >> BDC 1 Tc 2 Tw BT 1 0 0 1 0 0 Tm T* ET EMC")), [])

    def test_content_required_resources(self):
        missing = b"/BAD gs /BAD Do /BAD sh /BAD cs /TAG /BAD DP /BAD 14 Tf /Pattern cs /BAD scn"
        self.assertIn("resource", self.issues(core.pdf(missing)))
        data = core.pdf(b"/X Do", {3: doc.page(b"/Resources << /XObject << /X 5 0 R >> >>"),
            5: core.stream(b"/Bad gs q", b"/Type /XObject /Subtype /Form /BBox [0 0 20 20] /Resources << >>")})
        self.assertTrue({"resource", "graphics.open"}.issubset(self.issues(data)))

    def test_inactive_form_program_validation(self):
        data = core.pdf(b"/X Do", {
            1: doc.catalog(b"/OCProperties << /OCGs [6 0 R] /D << /OFF [6 0 R] >> >>"),
            3: doc.page(b"/Resources << /XObject << /X 5 0 R >> >>"),
            5: core.stream(b"/Bad gs " + core.RED, b"/Type /XObject /Subtype /Form /OC 6 0 R /BBox [0 0 120 90] /Resources << >>"),
            6: b"<< /Type /OCG /Name (hidden) >>"})
        self.assertEqual(self.render(data), (255, 255, 255))
        issue, = [i for i in self.report(data) if i["Code"] == "content.resource"]
        self.assertEqual((issue["Page"], issue["ObjectNumber"]), (1, 5))

    def test_unused_form_programs(self):
        # A declaration on a page, a nested program, and a completely orphaned stream.
        form = b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources "
        data = core.pdf(extra={
            3: doc.page(b"/Resources << /XObject << /F 5 0 R >> >>"),
            5: core.stream(b"/G Do /Missing gs", form + b"<< /XObject << /G 6 0 R >> >>"),
            6: core.stream(b"q", form + b"<< /XObject << /F 5 0 R >> >>"),
            7: core.stream(b"BT", form + b"<< >>")})
        findings = [i for i in self.report(data) if i["Code"].startswith("content.")]
        self.assertCountEqual([(i["ObjectNumber"], i["Page"], i["Code"]) for i in findings], [
            (5, None, "content.resource"), (6, None, "content.graphics.open"), (7, None, "content.text.open")])
        self.assertEqual(self.render(data), (255, 0, 0))
        self.assertFalse(self.info["Warnings"])

    def test_unused_form_resource_scope_and_initial_state(self):
        form = b"/Subtype /Form /BBox [0 0 120 90]"
        program = b"BT (caller font) Tj ET 1 0 0 sc q /DeviceCMYK cs 0 1 0 1 sc Q 1 0 0 SC"
        data = core.pdf(extra={5: core.stream(program + b" /Inherited gs", form)})
        self.assertEqual(self.issues(data), [])
        limitation, = [i for i in self.report(data) if i["Code"] == "UnboundFormResource"]
        self.assertEqual((limitation["Severity"], limitation["ObjectNumber"]), ("Limitation", 5))
        self.assertEqual(self.issues(data.replace(b"%PDF-1.7", b"%PDF-2.0")), ["form.resources"])
        data = core.pdf(extra={
            3: doc.page(b"/Resources << /ExtGState << /Inherited << /LW 3 >> >> >>"),
            5: core.stream(program + b" /Inherited gs", form + b" /Resources << >>")})
        self.assertEqual(self.issues(data), ["resource"])
        data = core.pdf(b"/X Do", {
            3: doc.page(b"/Resources << /ExtGState << /Inherited << /LW 3 >> >> /XObject << /X 5 0 R >> >>"),
            5: core.stream(b"/Inherited gs", form)})
        self.assertEqual(self.issues(data), [])

    def test_unused_form_declarations(self):
        data = core.pdf(extra={
            5: core.stream(b"", b"/Subtype /Form /FormType 2 /Matrix [1 0 0 /x 0 0] /Resources 6 0 R"),
            6: b"<< /Font 3 /XObject << /Bad 99 >> >>",
            7: b"<< /Type /XObject /Subtype /Form >>",
            8: core.stream(b"", b"/Subtype /Form /BBox [0 0 1 1] /Resources []")})
        self.assertCountEqual(self.issues(data), ["form.type", "form.bbox", "form.matrix",
            "form.category", "form.entry", "form.stream", "form.resources"])

    def test_unused_form_grammar_and_inline_bytes(self):
        form = b"/Subtype /Form /BBox [0 0 100 100] /Resources << /ColorSpace << /C /DeviceRGB >> >>"
        program = (b"BI /W 4 /H 1 /BPC 8 /CS /G ID Q BT EI BX future EX "
                   b"/C cs q /DeviceGray cs 1 sc Q 0 sc")
        self.assertEqual(self.issues(core.pdf(extra={5: core.stream(program, form)})), ["color.count"])

    def test_unused_form_local_graphics_resources(self):
        form = (b"/Subtype /Form /BBox [0 0 100 100] /Resources << "
                b"/ColorSpace << /C [/CalGray << >>] >> "
                b"/Shading << /Sh << /ShadingType 2 /ColorSpace /DeviceRGB >> >> >>")
        issues = self.report(core.pdf(extra={5: core.stream(b"/C cs /Sh sh", form)}))
        codes = {i["Code"] for i in issues if i["ObjectNumber"] == 5}
        self.assertTrue({"color.white", "shading.function", "shading.coords"}.issubset(codes))

    def test_contents_array_is_one_program(self):
        data = core.pdf(b"q /Test BMC 1 0", {
            3: b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents [4 0 R 5 0 R 6 0 R] >>",
            5: core.stream(b"0 rg 0 0 120 90 re W"),
            6: core.stream(b"f EMC Q")})
        self.assertEqual(self.issues(data), [])
        self.assertEqual(self.render(data), (255, 0, 0))
        for value, code in [(b"[]", "array.empty"), (b"[4 0 R 13]", "array.stream"), (b"/None", "type")]:
            self.assertIn(code, self.issues(core.pdf(extra={3: core.PAGE.replace(b"4 0 R", value)})))

    def test_validation_reports_the_decoded_stream(self):
        data = core.pdf(b"q 0", {
            3: core.PAGE.replace(b"4 0 R", b"[4 0 R 5 0 R]"),
            5: core.stream(b"0 rg Q Unknown")})
        items = [i for i in self.report(data) if i["Code"].startswith("content.")]
        self.assertEqual([(i["Page"], i["ObjectNumber"]) for i in items], [(1, 5), (1, 5)])
        self.assertIn("decoded byte 2 ", items[0]["Message"])
        self.assertIn("decoded byte 7 ", items[1]["Message"])

    def test_color_operand_rules_and_reserved_names(self):
        data = core.pdf(b"/DeviceRGB cs 1 0 0 sc 0 0 120 90 re f",
                        {3: doc.page(b"/Resources << /ColorSpace << /DeviceRGB /DeviceGray >> >>")})
        self.assertEqual(self.issues(data), [])
        self.assertEqual(self.render(data), (255, 0, 0))
        self.assertEqual(self.render(core.pdf(b"/Pattern cs 0 0 120 90 re f")), (255, 255, 255))
        self.assertIn("color.count", self.issues(core.pdf(b"/DeviceRGB cs 1 0 sc")))
        self.assertIn("color.type", self.issues(core.pdf(b"/DeviceRGB cs /R 0 0 sc")))
        self.assertIn("pattern.name", self.issues(core.pdf(b"/Pattern cs 1 scn")))
        self.assertIn("color.range", self.issues(core.pdf(b"1.2 0 0 rg")))

    def test_uncolored_pattern_restricts_cell_color(self):
        def pattern(symbol):
            return core.pdf(b"/P cs 1 0 0 /Cell scn 0 0 120 90 re f", {
                3: doc.page(b"/Resources << /ColorSpace << /P [/Pattern /DeviceRGB] >> /Pattern << /Cell 5 0 R >> >>"),
                5: core.stream(symbol + b"0 0 8 8 re f", b"/Type /Pattern /PatternType 1 /PaintType 2 /TilingType 1 "
                               b"/BBox [0 0 8 8] /XStep 8 /YStep 8 /Resources << >>")})
        self.assertEqual(self.issues(pattern(b"")), [])
        self.assertIn("stencil.color", self.issues(pattern(b"0 0 1 rg ")))
        self.assertEqual(self.render(pattern(b"0 0 1 rg ")), (255, 0, 0))

    def test_type3_glyph_validation(self):
        program = b"BT /F 30 Tf 12 12 Td (A) Tj ET"
        self.assertEqual(self.issues(type3(program)), [])
        self.assertIn("glyph.declaration", self.issues(type3(program, a=b"0 0 m n")))
        self.assertIn("glyph.width", self.issues(type3(program, a=b"80 12 d0")))
        self.assertIn("stencil.color", self.issues(type3(program, a=b"80 0 0 0 70 70 d1 1 g")))

    def test_marked_content_uniqueness(self):
        data = core.pdf(b"/Span << /MCID 3 >> BDC EMC /Other << /MCID 3 >> BDC EMC")
        self.assertIn("marked.id", self.issues(data))
        self.assertEqual(self.issues(core.pdf(b"/Meta MP /Inline << /A 1 >> DP")), [])

    def test_inline_grammar(self):
        self.assertEqual(self.issues(core.pdf(b"BI /W 1 /H 1 /CS /RGB /BPC 8 ID \x00\x00\xff EI")), [])
        self.assertIn("inline.mask", self.issues(core.pdf(b"BI /W 1 /H 1 /IM true /CS /G ID \x00 EI")))
        self.assertIn("inline.bits", self.issues(core.pdf(b"BI /W 1 /H 1 /CS /G ID \x00 EI")))
        self.assertIn("inline.color", self.issues(core.pdf(b"BI /W 1 /H 1 /BPC 8 ID \x00 EI")))

    def test_all_operator_categories(self):
        # A legal use of each fixed-grammar operator. The two glyph-metric
        # declarations belong to the separate A and B CharProcs below.
        commands = b"""
            q 1 0 0 1 0 0 cm 1 w 1 J 2 j 10 M [3 1] 0 d /GS gs /Perceptual ri 1 i
            1 2 m 2 3 l 2 4 3 4 3 5 c 4 6 6 8 v 5 7 8 8 y h S
            0 0 10 10 re s 1 0 1 1 re f 2 0 1 1 re F 3 0 1 1 re f*
            4 0 1 1 re B 5 0 1 1 re B* 6 0 1 1 re b 7 0 1 1 re b*
            0 0 120 90 re W n 0 0 120 90 re W* n
            /DeviceRGB CS /DeviceRGB cs 0 .1 .2 SC 1 .2 0 sc 1 1 0 SCN .2 .3 .4 scn
            0 G .5 g 1 0 0 RG 0 1 0 rg 1 0 0 0 K 0 1 0 0 k
            /Sky sh BI /W 1 /H 1 /BPC 8 /CS /G ID \xff EI /Tile Do
            BT 0 Tc 1 Tw 100 Tz 12 TL /F 10 Tf 0 Tr 0 Ts
            0 70 Td 10 -12 TD 1 0 0 1 9 68 Tm T* (A) Tj [(B) 15 (A)] TJ
            (B) ' 2 1 (A) " ET
            /Point MP /Point << /Tag 1 >> DP /Span BMC /Span << /MCID 0 >> BDC EMC EMC BX EX Q
        """
        data = core.pdf(commands, {
            3: doc.page(b"/Resources << /Font << /F 5 0 R >> /XObject << /Tile 8 0 R >> "
                        b"/ExtGState << /GS << /LW 1 >> >> /Shading << /Sky 9 0 R >> >>"),
            5: TYPE3, 6: core.stream(COLOR), 7: core.stream(STENCIL + b" 10 0 60 70 re f"),
            8: core.stream(b"0 0 1 1 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>"),
            9: b"<< /ShadingType 2 /ColorSpace /DeviceGray /Coords [0 0 120 0] "
               b"/Function << /FunctionType 2 /Domain [0 1] /N 1 >> >>"})
        operators = json.loads((core.ROOT / "catalog/features/pdf.json").read_text(encoding="utf-8"))["operators"]
        tokens = (commands + b" " + COLOR + b" " + STENCIL).split()
        self.assertEqual([o["op"] for o in operators if o["op"].encode() not in tokens], [])
        self.assertEqual(self.issues(data), [])
        # Match actual parsed instructions including the two Type 3
        # programs and binary inline delimiters. A substring is insufficient.
        run=core.probe("validate", self.source, timeout=30)
        report=json.loads(run.stdout)
        # This fixture deliberately exercises CMYK without an output intent.
        self.assertEqual(run.returncode,3)
        self.assertEqual([(i["Code"],i["Message"]) for i in report["Issues"]],
                         [("ReaderWarning","DeviceCMYK converted without output profile")])
        self.assertEqual(set(report["ContentOperators"]),{row["op"] for row in operators})
        self.assertEqual({row["Kind"] for row in report["ContentPrograms"]},{"Page","Type3","Form"})
        self.assertEqual(report["ContentOperators"]["d0"],3)
        self.assertEqual(report["ContentOperators"]["d1"],2)
