"""Static XDP packets, dataset projection and matching AcroForm widgets."""

import json
import unittest
import zlib

import test_pdf as fixtures
import test_document as document
from test_pdf import pdf, stream

BEGIN = b'<xdp:xdp xmlns:xdp="http://ns.adobe.com/xdp/" xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/">'
END = b'</xdp:xdp>'
DATA = b'<xfa:datasets><xfa:data>'
CLOSE = b'</xfa:data></xfa:datasets>'


def form(resource, fields=b""):
    return document.catalog(b"/AcroForm << /Fields [" + fields + b"] /XFA " + resource + b" /DA (/Helv 10 Tf) >>")


def compressed(data):
    return stream(zlib.compress(data), b"/Filter /FlateDecode")


class TestXfa(unittest.TestCase):
    setUp = fixtures.TestImport.setUp
    render = fixtures.TestImport.render
    inspect = document.TestDocument.inspect

    def test_single_stream_values_groups_attributes_and_repetition(self):
        xml = (BEGIN + DATA + b'<form code="42"><group xfa:dataNode="dataGroup"/>'
               b'<row><id>one</id></row><row><id>two</id></row><empty/>'
               b'<description xfa:dataNode="dataValue">A &amp; <b>B</b></description>'
               b'</form>' + CLOSE + END)
        data = pdf(b"", {1: form(b"5 0 R"), 5: compressed(xml)})
        doc = self.inspect(data)
        self.assertTrue(doc["HasXfa"])
        self.assertEqual(doc["XfaPackets"], [{"Index": 0, "Name": "xdp:xdp", "Length": len(xml)}])
        self.assertEqual([(v["Name"], v["Value"]) for v in doc["XfaValues"]], [
            ("form.@code", "42"), ("form.row[0].id", "one"), ("form.row[1].id", "two"),
            ("form.empty", ""), ("form.description", "A & B")])
        self.assertEqual(doc["Text"], "")

    def test_packet_array_root_namespaces_and_widget_fallback(self):
        template = b'<template><event><script>do not run</script></event></template>'
        dataset = DATA + '<form><account>Müller</account><city>Lyon</city></form>'.encode("utf-8") + CLOSE
        data = pdf(b"", {
            1: form(b"[(xdp:xdp) 5 0 R (template) 6 0 R (datasets) 7 0 R (/xdp:xdp) 8 0 R]", b"9 0 R 10 0 R"),
            3: document.page(b"/Annots [9 0 R 10 0 R]"), 5: stream(BEGIN), 6: stream(template),
            7: compressed(dataset), 8: stream(END),
            9: b"<< /Subtype /Widget /Rect [5 50 115 85] /T (form[0].#subform[0].account[0]) /FT /Tx >>",
            10: b"<< /Subtype /Widget /Rect [5 5 115 40] /T (city) /FT /Tx /V (Paris) >>"})
        doc = self.inspect(data)
        self.assertEqual([p["Name"] for p in doc["XfaPackets"]], ["xdp:xdp", "template", "datasets", "/xdp:xdp"])
        self.assertEqual([p["Length"] for p in doc["XfaPackets"]], list(map(len, [BEGIN, template, dataset, END])))
        self.assertEqual(doc["Fields"][0]["Values"], ["Müller"])
        self.assertEqual(doc["Fields"][1]["Values"], ["Paris"])
        self.assertEqual(doc["Text"].splitlines(), ["Müller", "Paris"])
        self.assertNotIn("do not run", json.dumps(doc))
        self.render(data)
        self.assertEqual(self.page["Annotations"][0]["Value"], "Müller")
        self.assertNotIn("do not run", self.html)

    def test_choices_ambiguous_leaf_and_explicit_empty_field(self):
        xml = b'<datasets><data><a><name>Alpha</name><choice>GB</choice></a><b><name>Beta</name></b></data></datasets>'
        data = pdf(b"", {
            1: form(b"[(datasets) 5 0 R]", b"6 0 R 7 0 R 8 0 R"),
            3: document.page(b"/Annots [6 0 R 7 0 R 8 0 R]"), 5: stream(xml),
            6: b"<< /Subtype /Widget /FT /Tx /T (name) /Rect [5 60 115 86] >>",
            7: b"<< /Subtype /Widget /FT /Tx /T (a.name) /V () /Rect [5 31 115 57] >>",
            8: b"<< /Subtype /Widget /FT /Ch /T (choice) /Ff 131072 /Rect [5 2 115 28] /Opt [[(GB)(Britain)] (US)] >>"})
        doc = self.inspect(data)
        self.assertEqual([f["Values"] for f in doc["Fields"]], [[], [""], ["GB"]])
        self.assertEqual(doc["Text"], "Britain")

    def test_explicit_repeated_record_indices(self):
        xml = b'<datasets><data><form><row><id>A</id></row><row><id>B</id></row></form></data></datasets>'
        data = pdf(b"", {
            1: form(b"5 0 R", b"6 0 R 7 0 R"),
            3: document.page(b"/Annots [6 0 R 7 0 R]"), 5: stream(xml),
            6: b"<< /Subtype /Widget /FT /Tx /T (form[0].row[0].id[0]) /Rect [5 50 115 85] >>",
            7: b"<< /Subtype /Widget /FT /Tx /T (form[0].row[1].id[0]) /Rect [5 5 115 40] >>"})
        doc = self.inspect(data)
        self.assertEqual([f["Values"] for f in doc["Fields"]], [["A"], ["B"]])
        self.assertEqual(doc["Text"].splitlines(), ["A", "B"])

    def test_password_fields_from_template_and_acroform(self):
        template = (b'<template><field name="pwd"><ui><passwordEdit/></ui>'
                    b'<bind ref="$record.user.bound"/></field></template>')
        dataset = (b'<datasets><data><user><bound>secret1</bound><pwd>secret2</pwd>'
                   b'<pin>secret3</pin><name>Visible</name></user></data></datasets>')
        doc = self.inspect(pdf(b"", {
            1: form(b"[(template) 5 0 R (datasets) 6 0 R]", b"7 0 R 8 0 R"),
            3: document.page(b"/Annots [7 0 R 8 0 R]"), 5: stream(template), 6: stream(dataset),
            7: b"<< /Subtype /Widget /FT /Tx /T (pin) /Ff 8192 /Rect [5 40 115 80] >>",
            8: b"<< /Subtype /Widget /FT /Tx /T (user.bound) /Rect [5 5 115 35] >>"}))
        self.assertEqual(doc["XfaValues"], [{"Name": "user.name", "Value": "Visible"}])
        self.assertNotIn("secret", json.dumps(doc))

    def test_reject_dtd_and_deep_xml_without_losing_page(self):
        for xml in [b'<!DOCTYPE datasets [<!ENTITY x SYSTEM "file:///never">]>'
                    b'<datasets><data><name>&x;</name></data></datasets>',
                    b'<datasets><data>' + b'<a>' * 90 + b'</a>' * 90 + b'</data></datasets>']:
            with self.subTest(length=len(xml)):
                data = pdf(extra={1: form(b"5 0 R"), 5: stream(xml)})
                doc = self.inspect(data)
                self.assertEqual(doc["XfaValues"], [])
                self.assertIn("Unreadable XFA datasets", doc["Warnings"])
                self.assertEqual(self.render(data), (255, 0, 0))

    def test_bad_packet_pair_and_absent_xfa(self):
        doc = self.inspect(pdf(extra={1: form(b"[(datasets)]")}))
        self.assertEqual(doc["XfaPackets"], [])
        self.assertIn("Unreadable XFA packets", doc["Warnings"])
        doc = self.inspect(pdf())
        self.assertFalse(doc["HasXfa"])
        self.assertEqual(doc["XfaPackets"], [])
        self.assertEqual(doc["XfaValues"], [])


if __name__ == "__main__":
    unittest.main()
