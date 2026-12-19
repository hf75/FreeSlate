"""Small XFA template, binding and pagination fixtures, with no external resources."""
import base64
import io
import json
import unittest
from PIL import Image

import test_pdf as fixtures
import test_document as document
from test_pdf import pdf, stream
from test_xfa import form, BEGIN, END, DATA, CLOSE, compressed


def xdp(template, data=b""):
    return (BEGIN + b'<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/">' +
            template + b'</template>' + DATA + data + CLOSE + END)


def dynamic(template, data=b""):
    return pdf(b"", {1: form(b"5 0 R"), 5: compressed(xdp(template, data))})


def picture(image, fmt):
    buffer = io.BytesIO()
    image.save(buffer, fmt)
    return base64.b64encode(buffer.getvalue())


class TestXfaLayout(unittest.TestCase):
    setUp = fixtures.TestImport.setUp
    render = fixtures.TestImport.render
    inspect = document.TestDocument.inspect

    def test_positioned_master_page_graphics_and_bound_caption(self):
        data = dynamic(b"""
        <subform name="form" layout="position">
          <pageSet><pageArea>
            <medium short="1.5in" long="2in" orientation="landscape"/>
            <contentArea x="10pt" y="12pt" w="124pt" h="90pt"/>
            <draw x="6pt" y="1pt" h="11pt" w="100pt">
              <font size="8pt" weight="bold"/><value><text>Invoice</text></value>
            </draw>
          </pageArea></pageSet>
          <draw x="5pt" y="5pt" w="100pt" h="24pt">
            <value><rectangle><edge thickness="2pt"/>
              <fill><color value="16,128,240"/></fill></rectangle></value>
          </draw>
          <field name="town" x="5pt" y="36pt" w="100pt" h="20pt">
            <caption reserve="32pt"><value><text>City</text></value></caption>
            <ui><textEdit><border><edge/></border></textEdit></ui>
            <value><text>Fallback</text></value>
          </field>
        </subform>""", b"<form><town>Paris</town></form>")
        doc = self.inspect(data)
        self.assertTrue(doc["UsesXfaLayout"])
        self.assertEqual(doc["PageCount"], 1)
        self.render(data, export=True)
        self.assertEqual(self.rgb.size, (144, 108))
        self.assertEqual(self.rgb.getpixel((40, 22)), (16, 128, 240))
        self.assertEqual(self.rgb.getpixel((9, 22)), (255, 255, 255))
        self.assertEqual(self.page["Text"].splitlines(), ["Invoice", "City", "Paris"])
        self.assertEqual(self.page["Annotations"][0]["Value"], "Paris")
        first = next(g for g in self.page["Glyphs"] if g["Text"] == "P")
        self.assertAlmostEqual(first["X"], 47)
        self.assertLess(48, first["Y"])
        self.assertLess(first["Y"], 68)
        self.assertGreater((self.out / "export.pdf").stat().st_size, 200)

    def test_repeated_rows_flow_to_new_master_page(self):
        data = dynamic(b"""
        <subform layout="tb">
          <pageSet><pageArea><medium short="90pt" long="120pt" orientation="landscape"/>
            <contentArea x="10pt" y="20pt" w="100pt" h="60pt"/>
            <draw x="10pt" y="2pt" w="80pt" h="12pt"><value><text>List</text></value></draw>
          </pageArea></pageSet>
          <subform layout="table" columnWidths="30pt 70pt">
            <subform layout="row" name="row"><occur min="0" max="-1"/>
              <field name="id" h="25pt"/><field name="item" h="25pt"/>
            </subform>
          </subform>
        </subform>""", b"""<form><row><id>1</id><item>Milk</item></row>
            <row><id>2</id><item>Tea</item></row><row><id>3</id><item>Bread</item></row></form>""")
        self.render(data)
        self.assertEqual(self.info["PageCount"], 2)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "1", "Milk", "2", "Tea"])
        self.render(data, page=2)
        self.assertEqual(self.page["Text"].splitlines(), ["List", "3", "Bread"])
        self.assertEqual([a["Value"] for a in self.page["Annotations"]], ["3", "Bread"])
        self.assertAlmostEqual(next(g["X"] for g in self.page["Glyphs"] if g["Text"] == "B"), 40)

    def test_packet_array_som_choices_and_check(self):
        template = b"""<template><subform layout="tb" name="doc">
          <field name="id" h="16pt"><bind match="dataRef" ref="$record.@code"/></field>
          <field name="country" h="16pt"><ui><choiceList/></ui>
            <bind match="dataRef" ref="$data.doc.office[1].country"/>
            <items><text>Britain</text><text>France</text></items>
            <items save="1"><text>GB</text><text>FR</text></items>
          </field>
          <field name="blank" h="16pt"><value><text>Not empty</text></value></field>
          <field name="active" w="24pt" h="24pt"><ui><checkButton mark="square" size="16pt"/></ui>
            <items><text>yes</text><text>no</text></items>
          </field>
        </subform></template>"""
        dataset = b"""<datasets><data><doc code="A4"><office><country>GB</country></office>
          <office><country>FR</country></office><blank/><active>yes</active></doc></data></datasets>"""
        data = pdf(b"q Q", {1: form(b"[(template) 5 0 R (datasets) 6 0 R]"), 5: stream(template), 6: compressed(dataset)})
        self.render(data)
        self.assertEqual(self.page["Text"].splitlines(), ["A4", "France"])
        self.assertEqual([a["Value"] for a in self.page["Annotations"]], ["A4", "FR", "", "yes"])
        self.assertEqual(self.rgb.getpixel((12, 60)), (0, 0, 0))

    def test_horizontal_wrap_and_root_records(self):
        data = dynamic(b"""<subform name="person" layout="rl-tb"><occur min="1" max="-1"/>
            <field w="55pt" h="28pt" name="name"/>
            <field w="55pt" h="28pt" name="city"><bind match="dataRef" ref="$record.town"/></field>
            <draw w="70pt" h="28pt"><value><text>End</text></value></draw>
        </subform>""", b"""<person><name>Ada</name><town>Paris</town></person>
            <person><name>Jan</name><town>Oslo</town></person>""")
        self.render(data)
        self.assertEqual(self.info["PageCount"], 2)
        self.assertEqual(self.page["Text"].splitlines(), ["Ada", "Paris", "End", "Jan", "Oslo"])
        self.assertAlmostEqual(self.page["Glyphs"][0]["X"], 65)
        self.assertAlmostEqual(next(g["X"] for g in self.page["Glyphs"] if g["Text"] == "P"), 10)
        self.render(data, page=2)
        self.assertEqual(self.page["Text"], "End")

    def test_direct_data_and_measurement_units(self):
        data = dynamic(b"""<subform layout="tb">
            <pageSet><pageArea><medium short="25.4mm" long="5.08cm"/>
              <contentArea x=".1" y="6pt" w=".8in" h="10pc"/>
            </pageArea></pageSet>
            <field name="first" h="2pc"/>
            <field name="second" h="2pc"/>
        </subform>""", b"<first>Ada</first><second>Kay</second>")
        self.render(data)
        self.assertEqual(self.rgb.size, (72, 144))
        self.assertEqual(self.page["Text"].splitlines(), ["Ada", "Kay"])
        self.assertAlmostEqual(self.page["Glyphs"][0]["X"], 7.2)

    def test_breaks_keep_static_rich_text_and_skip_inactive_data(self):
        data = dynamic(b"""<subform layout="tb">
            <draw h="18pt"><value><exData contentType="text/html">
              <body xmlns="http://www.w3.org/1999/xhtml"><p>Hello <b>World</b><script>hidden_script</script></p></body>
            </exData></value></draw>
            <field name="pass" h="15pt"><ui><passwordEdit/></ui><value><text>fallback_secret</text></value>
                <bind match="dataRef" ref="$record.pwd"/></field>
            <field name="hidden" presence="hidden"><value><text>hidden_value</text></value></field>
            <field name="invisible" presence="invisible" h="12pt"><value><text>hidden_value</text></value></field>
            <event><script>never run</script></event>
            <subform><breakBefore targetType="pageArea" startNew="1"/>
              <draw w="100pt" h="15pt"><value><text>Done</text></value></draw>
              <draw y="20pt"><value><image href="https://invalid.example/never"/></value></draw>
            </subform>
        </subform>""", b"<form><pwd>dataset_secret</pwd></form>")
        doc = self.inspect(data)
        self.assertEqual(doc["PageCount"], 2)
        self.assertEqual(doc["Text"], "Hello World")
        self.render(data)
        self.assertIsNone(self.page["Annotations"][0]["Value"])
        for excluded in ["secret", "never run", "hidden_script", "hidden_value"]:
            self.assertNotIn(excluded, json.dumps(doc) + json.dumps(self.page) + self.html)
        self.render(data, page=2)
        self.assertEqual(self.page["Text"], "Done")
        self.assertNotIn("invalid.example", self.html)

    def test_existing_graphics_text_or_widgets_take_priority(self):
        template = xdp(b'<subform><draw h="14pt"><value><text>Template</text></value></draw></subform>')
        form_data = form(b"5 0 R").replace(b"/AcroForm", b"/NeedsRendering true /AcroForm")
        common = {1: form_data, 5: compressed(template)}
        self.assertEqual(self.render(pdf(extra=common)), (255, 0, 0))
        self.assertEqual(self.page["Text"], "")
        resources = b"/Resources << /Font << /F << /Subtype /Type1 /BaseFont /Helvetica >> >> >>"
        common[3] = document.page(resources)
        content = b"BT /F 8 Tf 2 70 Td (Please wait... for a reply) Tj ET"
        doc = self.inspect(pdf(content, common))
        self.assertFalse(doc["UsesXfaLayout"])
        self.assertEqual(doc["Text"], "Please wait... for a reply")
        common[3] = document.page(b"/Annots [6 0 R]")
        common[6] = b"<< /Subtype /Widget /Rect [5 5 100 30] /FT /Tx /T (town) /V (Paris) >>"
        self.assertFalse(self.inspect(pdf(b"", common))["UsesXfaLayout"])

    def test_recognized_viewer_placeholder(self):
        form_data = form(b"5 0 R").replace(b"/AcroForm", b"/NeedsRendering true /AcroForm")
        data = pdf(b"BT /F 8 Tf 2 70 Td (Please wait...) Tj ET", {
            1: form_data,
            3: document.page(b"/Resources << /Font << /F << /Subtype /Type1 /BaseFont /Helvetica >> >> >>"),
            5: stream(xdp(b'<subform><draw h="14pt"><value><text>Template</text></value></draw></subform>'))})
        doc = self.inspect(data)
        self.assertTrue(doc["UsesXfaLayout"])
        self.assertEqual(doc["Text"], "Template")

    def test_viewer_disclaimer_and_mixed_graphics(self):
        body = (b"BT /F 6 Tf 2 70 Td (Please wait...) Tj 0 -12 Td "
                b"(If this message is not eventually replaced by the proper contents) Tj ET")
        resources = {
            1: form(b"5 0 R"),
            3: document.page(b"/Resources << /Font << /F << /Subtype /Type1 /BaseFont /Helvetica >> >> >>"),
            5: stream(xdp(b'<subform><draw h="14pt"><value><text>Template</text></value></draw></subform>'))}
        self.assertTrue(self.inspect(pdf(body, resources))["UsesXfaLayout"])
        self.assertFalse(self.inspect(pdf(fixtures.RED + b"\n" + body, resources))["UsesXfaLayout"])
        resources[5] = stream(xdp(b'<subform><draw><value><image href="https://invalid.example"/></value></draw></subform>'))
        self.assertFalse(self.inspect(pdf(body, resources))["UsesXfaLayout"])

    def test_sequential_masters_and_explicit_break_after(self):
        data = dynamic(b"""<subform layout="tb">
            <pageSet>
              <pageArea><occur max="1"/><medium short="100pt" long="150pt"/>
                <contentArea x="10pt" y="12pt"/>
              </pageArea>
              <pageArea><medium short="90pt" long="130pt" orientation="landscape"/>
                <contentArea x="14pt" y="16pt"/>
              </pageArea>
            </pageSet>
            <subform><draw h="12pt"><value><text>First</text></value></draw>
              <breakAfter targetType="pageArea" startNew="1"/></subform>
            <subform><draw h="12pt"><value><text>Next</text></value></draw></subform>
        </subform>""")
        self.render(data)
        self.assertEqual(self.info["PageCount"], 2)
        self.assertEqual(self.rgb.size, (100, 150))
        self.assertEqual(self.page["Text"], "First")
        self.render(data, page=2)
        self.assertEqual(self.rgb.size, (130, 90))
        self.assertEqual(self.page["Text"], "Next")
        self.assertAlmostEqual(self.page["Glyphs"][0]["X"], 14)

    def test_embedded_png_and_data_bound_jpeg(self):
        stripes = Image.new("RGB", (20, 10), (255, 0, 0))
        stripes.paste((0, 0, 255), (0, 5, 20, 10))
        png = picture(stripes, "PNG")
        jpeg = picture(Image.new("RGB", (18, 8), (28, 190, 84)), "JPEG")
        data = dynamic(b"""<subform>
            <draw x="4pt" y="4pt" w="40pt" h="40pt">
              <para hAlign="center" vAlign="middle"/>
              <value><image contentType="image/png" transferEncoding="base64" aspect="fit">
                """ + png + b"""
              </image></value>
            </draw>
            <field name="logo" x="64pt" y="4pt" w="40pt" h="40pt">
              <ui><imageEdit/></ui><value><image contentType="image/jpeg" aspect="none"/></value>
            </field>
        </subform>""", b"<form><logo>" + jpeg + b"</logo></form>")
        self.render(data, export=True)
        self.assertEqual(self.page["Text"], "")
        self.assertIsNone(self.page["Annotations"][0]["Value"])
        self.assertEqual(self.rgb.getpixel((25, 8)), (255, 255, 255))
        self.assertEqual(self.rgb.getpixel((25, 18)), (255, 0, 0))
        self.assertEqual(self.rgb.getpixel((25, 30)), (0, 0, 255))
        for sample, expected in zip(self.rgb.getpixel((85, 40)), (28, 190, 84)):
            self.assertAlmostEqual(sample, expected, delta=3)
        self.assertIn("data:image/jpeg;base64," + jpeg.decode(), self.html)
        self.assertIn("data:image/png;base64," + png.decode(), self.html)
        self.assertGreater((self.out / "export.pdf").stat().st_size, 200)

    def test_external_malformed_and_oversized_images_skipped(self):
        png = picture(Image.new("RGB", (8, 8), (255, 0, 0)), "PNG")
        raw = base64.b64decode(png)
        huge = base64.b64encode(raw[:16] + b"\x7f\xff\xff\xff" + raw[20:])
        bad_chunk = base64.b64encode(raw[:33] + b"\x7f\xff\xff\xff" + raw[37:])
        values = [b'<image href="https://invalid.example/path">' + png + b'</image>',
                  b'<image href="file:///never"/>', b'<image>!!</image>',
                  b'<image contentType="image/jpeg">' + png + b'</image>',
                  b'<image>' + huge + b'</image>', b'<image>' + bad_chunk + b'</image>',
                  b'<image transferEncoding="none">' + png + b'</image>',
                  b'<image contentType="image/svg+xml">' + base64.b64encode(b"<svg/>") + b'</image>']
        body = b''.join(b'<draw w="30pt" h="30pt"><value>' + value + b'</value></draw>' for value in values)
        data = dynamic(b'<subform>' + body + b'<draw y="50pt" h="12pt"><value><text>Safe</text></value></draw></subform>')
        self.render(data)
        self.assertEqual(self.page["Text"], "Safe")
        self.assertEqual(self.rgb.getpixel((12, 12)), (255, 255, 255))
        self.assertNotIn("invalid.example", self.html)
        self.assertNotIn("file://", self.html)
        self.assertNotIn("data:image", self.html)
        self.assertIn("Skipped unsupported or invalid XFA image", self.info["Warnings"])

    def test_invalid_template_and_expansion_limit_preserve_pdf(self):
        for xml in [b"<!DOCTYPE template SYSTEM 'file:///never'><template/>",
                    xdp(b'<subform><occur min="200000" max="-1"/><field name="bad"/></subform>')]:
            data = pdf(b"", {1: form(b"5 0 R"), 5: compressed(xml)})
            doc = self.inspect(data)
            self.assertFalse(doc["UsesXfaLayout"])
            self.assertEqual(doc["Text"], "")
            self.assertTrue(any("Unreadable XFA" in reason for reason in doc["Warnings"]))


if __name__ == "__main__":
    unittest.main()
