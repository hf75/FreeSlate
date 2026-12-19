"""XFA 3.3 chapters 7, 8 and 17. Render real templates through both scene backends."""
from itertools import groupby
import unittest

import test_pdf as fixtures
from test_xfa_layout import dynamic


COLUMNS = b"""<pageSet><pageArea id="master"><medium short="120pt" long="90pt"/>
  <contentArea x="5pt" y="12pt" w="50pt" h="60pt" id="left"/>
  <contentArea x="65pt" y="14pt" w="50pt" h="60pt" id="right"/>
  <draw h="12pt"><value><text>List</text></value></draw>
</pageArea></pageSet>"""


def block(text, properties=b"", height=20):
    return (b'<subform h="%dpt">' % height + properties +
            b'<draw h="14pt"><value><text>' + text + b'</text></value></draw></subform>')


class TestXfaMore(unittest.TestCase):
    setUp = fixtures.TestImport.setUp
    render = fixtures.TestImport.render

    def first(self, character):
        return next(g for g in self.page["Glyphs"] if g["Text"] == character)

    def test_xfa_column_overflow_bound_rows(self):
        data = dynamic(b'<subform layout="tb">' + COLUMNS + b"""
            <subform name="row" layout="row"><occur min="0" max="-1"/>
              <field name="item" h="26pt"/>
            </subform></subform>""",
            b"<form>" + b''.join(b'<row><item>%d</item></row>' % i for i in range(1, 6)) + b"</form>")
        self.render(data, export=True)
        self.assertEqual(self.info["PageCount"], 2)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "1", "2", "3", "4"])
        for ch, x in zip("1234", [5, 5, 65, 65]):
            self.assertAlmostEqual(self.first(ch)["X"], x)
        self.assertAlmostEqual(self.first("3")["Y"] - self.first("1")["Y"], 2)
        self.render(data, page=2)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "5"])
        self.assertAlmostEqual(self.first("5")["X"], 5)

    def test_xfa_content_page_and_legacy_breaks(self):
        data = dynamic(b'<subform layout="tb">' + COLUMNS +
                       block(b"A", b'<breakAfter targetType="contentArea"/>') +
                       block(b"B", b'<break after="pageArea"/>') +
                       block(b"C", b'<breakAfter targetType="contentArea"><script>1</script></breakAfter>') +
                       block(b"D") +
                       block(b"E", b'<breakBefore targetType="contentArea"/>') + b'</subform>')
        self.render(data)
        self.assertEqual(self.info["PageCount"], 2)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "A", "B"])
        self.assertAlmostEqual(self.first("B")["X"], 65)
        self.render(data, page=2)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "C", "D", "E"])
        self.assertAlmostEqual(self.first("D")["X"], 5)
        self.assertAlmostEqual(self.first("E")["X"], 65)

    def test_xfa_target_id_continue_and_restart(self):
        same = b'<breakBefore targetType="contentArea" target="#right"/>'
        restart = b'<breakBefore targetType="contentArea" target="#right" startNew="1"/>'
        data = dynamic(b'<subform layout="tb">' + COLUMNS + block(b"A") + block(b"B", same) +
                       block(b"C", same) + block(b"D", restart) + b'</subform>')
        self.render(data)
        self.assertEqual(self.info["PageCount"], 2)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "A", "B", "C"])
        self.assertAlmostEqual(self.first("B")["X"], 65)
        self.assertAlmostEqual(self.first("C")["X"], 65)
        self.render(data, page=2)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "D"])
        self.assertAlmostEqual(self.first("D")["X"], 65)

    def test_xfa_break_to_named_nonsequential_master(self):
        data = dynamic(b"""<subform layout="tb"><pageSet>
          <pageArea><medium short="110pt" long="120pt"/></pageArea>
          <pageArea><medium short="115pt" long="130pt"/></pageArea>
          <pageArea name="final"><medium short="130pt" long="140pt"/>
            <contentArea x="23pt" y="10pt"/></pageArea></pageSet>""" +
          block(b"A") + block(b"B", b'<breakBefore targetType="pageArea" target="final"/>') + b'</subform>')
        self.render(data, page=2)
        self.assertEqual(self.rgb.size, (130, 140))
        self.assertEqual(self.page["Text"], "B")
        self.assertAlmostEqual(self.first("B")["X"], 23)

    def test_xfa_page_parity_with_background_only_page(self):
        data = dynamic(b'<subform layout="tb">' + COLUMNS + block(b"A") +
                       block(b"B", b'<breakBefore targetType="pageOdd"/>') +
                       block(b"C", b'<breakBefore targetType="pageEven"/>') + b'</subform>')
        self.render(data, page=2)
        self.assertEqual(self.info["PageCount"], 4)
        self.assertEqual(self.page["Text"], "List")
        self.render(data, page=3)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "B"])
        self.render(data, page=4)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "C"])

    def test_xfa_keep_next_previous_in_column(self):
        data = dynamic(b'<subform layout="tb">' + COLUMNS + block(b"A", height=30) +
                       block(b"B", b'<keep next="contentArea"/>') + block(b"C") +
                       block(b"D", b'<keep previous="contentArea"/>') + b'</subform>')
        self.render(data)
        self.assertEqual(self.info["PageCount"], 1)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "A", "B", "C", "D"])
        self.assertEqual([self.first(c)["X"] for c in "ABCD"], [5, 65, 65, 65])

    def test_xfa_exclusive_groups_select_and_clear(self):
        template = b"""<subform layout="tb"><subform name="row" layout="tb">
          <occur max="-1"/>
          <exclGroup name="answer" h="25pt">
            <field name="red" w="24pt" h="24pt">
              <ui><checkButton shape="round" size="16pt"/></ui>
              <items><text>red</text><text>no</text></items><value><text>red</text></value></field>
            <field name="blue" x="30pt" w="24pt" h="24pt">
              <ui><checkButton shape="round" size="16pt"/></ui>
              <items><text>blue</text><text>off</text></items></field>
          </exclGroup>
        </subform></subform>"""
        self.render(dynamic(template, b"""<form><row><answer>blue</answer></row>
            <row><answer/></row><row/></form>"""))
        self.assertEqual([a["Value"] for a in self.page["Annotations"]], ["no", "blue", "no", "off", "red", "off"])
        for y, colors in zip([12, 37, 62], [(255, 0), (255, 255), (0, 255)]):
            self.assertEqual(tuple(self.rgb.getpixel((x, y))[0] for x in (12, 42)), colors)

    def barcode(self, kind, value, options='moduleWidth="1pt" textLocation="none"', width=112, export=False):
        body = f"""<subform><field name="key" x="4pt" y="6pt" w="{width}pt" h="42pt">
            <ui><barcode type="{kind}" {options}/></ui></field></subform>""".encode()
        self.render(dynamic(body, b"<form><key>" + value.encode() + b"</key></form>"), export=export)
        self.assertEqual(self.page["Annotations"][0]["Value"], value)

    def modules(self, y=22):
        # Compare actual black/white module lengths. The reference vectors have
        # no quiet zones. The template places the first bar four points in.
        ink = [self.rgb.getpixel((x, y))[0] < 128 for x in range(self.rgb.width)]
        if not any(ink):
            return ""
        self.assertEqual(ink.index(True), 4)
        return "".join(str(len(list(g))) for _, g in groupby(ink[4:len(ink)-ink[::-1].index(True)]))

    def test_xfa_barcode_retail(self):
        # GS1 examples. Run lengths also cross-checked against ReportLab SVG.
        for kind, data, pattern in [
                ("EAN13", "400638133393", "11132111123111414113121122211111141114111411311214112221111"),
                ("ean8", "12345670", "1112221212214111132111111231111413123211111"),
                ("upcA", "01234567890", "11132112221212214111132123111111111413121213311232111231111")]:
            with self.subTest(kind=kind):
                self.barcode(kind, data, export=True)
                self.assertEqual(self.modules(), pattern)
                self.assertEqual(self.page["Text"], "")
                self.assertNotIn("data:image", self.html)
                self.assertGreater((self.out / "export.pdf").stat().st_size, 200)

    def test_xfa_barcode_code128_sets(self):
        # Start, payload, modulo-103 symbol and Stop, measured in modules.
        for kind, data, pattern in [
                ("Code128A", "A", "2114121113231113232331112"),
                ("code128B", "A", "2112141113231311232331112"),
                ("code128C", "123456", "2112321122321311233311211321312331112"),
                ("code128", "XFa-8", "2112143311211323111211241221323112224212112331112")]:
            with self.subTest(kind=kind):
                self.barcode(kind, data)
                self.assertEqual(self.modules(), pattern)

    def test_xfa_barcode_variable_ratio(self):
        self.barcode("Code3Of9", "A")
        base = "13113131113111131131131131311"
        self.assertEqual(self.modules(), base)
        self.barcode("Code3Of9", "A", 'wideNarrowRatio="4:2" dataLength="1" textLocation="none"', width=76)
        self.assertEqual(self.modules(), base.translate(str.maketrans("13", "24")))
        self.barcode("code2Of5Interleaved", "12")
        self.assertEqual(self.modules(), "11113113111133311")
        self.barcode("code2Of5Interleaved", "12345",
                     'moduleWidth="1pt" checksum="1mod10" printCheckDigit="1" textLocation="above"')
        self.assertEqual(self.modules(y=34), "1111311311113331311311133111311313311")
        self.assertEqual(self.page["Text"], "123457")

    def test_xfa_barcode_legends_checksum_and_height(self):
        self.barcode("ean13", "400638133393",
                     'moduleWidth="1pt" moduleHeight="14pt" checksum="auto" printCheckDigit="1"')
        self.assertEqual(self.page["Text"], "4006381333931")
        self.assertEqual(self.modules(y=11), "11132111123111414113121122211111141114111411311214112221111")
        self.assertEqual(self.modules(y=40), "")
        self.barcode("code3of9", "A7", 'moduleWidth="1pt" checksum="auto" printCheckDigit="1"')
        self.assertEqual(self.page["Text"], "A7H")
        self.assertEqual(self.modules(), "1311313111311113113111131131313111133111131131311")

    def test_xfa_barcode_rejects_bad_payload(self):
        for kind, value in [("ean13", "4006381333937"), ("code3of9", "a"),
                            ("code128c", "123"), ("code128a", "foo"), ("code128", "a"*1025),
                            ("upca", "123"), ("invalid", "12345")]:
            with self.subTest(kind=kind, length=len(value)):
                self.barcode(kind, value)
                self.assertEqual(self.modules(), "")
                self.assertEqual(self.page["Text"], "")
                self.assertIn("Skipped unsupported or invalid XFA barcode", self.info["Warnings"])


if __name__ == "__main__":
    unittest.main()
