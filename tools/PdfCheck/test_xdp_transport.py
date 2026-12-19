"""Package boundaries for approved layout and linked XDP saves across both PDF editions."""
import re
import unittest
from xml.etree import ElementTree as ET

import pymupdf as mu
import test_document as doc
import test_pdf as core
import test_xfa_binding as binding
import test_xfa_regeneration as rendering
from test_validation import base
from test_xfa import form, compressed, BEGIN, END, DATA, CLOSE
from test_xfa_layout import xdp
from test_xfa_schema import template

ITEM = b'<subform name="form" layout="tb"><field name="name" h="18pt"/></subform>'
ROWS = (b'<subform name="form" layout="tb"><pageSet><pageArea>'
        b'<medium short="160pt" long="220pt"/><contentArea w="150pt" h="200pt"/>'
        b'</pageArea></pageSet><subform name="row" layout="tb"><occur min="1" max="-1"/>'
        b'<field name="name" h="18pt"/></subform></subform>')
KEY = "form[0].name[0]"


def split(modern, codec="utf-8", label=b"d:datasets"):
    parts = [(b"preamble", BEGIN.replace(b"xmlns:xfa", b"xmlns:d")),
             (b"template", template(ITEM)),
             (label, (DATA + rendering.VALUES + CLOSE).replace(b"xfa:", b"d:")),
             (b"postamble", END)]
    refs = b" ".join(b"(" + name + b") %d 0 R" % n for n, (name, _) in enumerate(parts, 5))
    streams = {n: compressed(text.decode().encode(codec)) for n, (_, text) in enumerate(parts, 5)}
    return base(b"", {1: form(b"[" + refs + b"]"), **streams}, modern)


class TestXdpTransport(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    request = rendering.TestXfaRegeneration.request
    save = binding.TestXfaBinding.save
    audit = binding.TestXfaBinding.audit

    def test_xdp_require_envelope_before_program_callback(self):
        original = xdp(rendering.BASIC, rendering.VALUES)
        malformed = [
            original.replace(b"http://ns.adobe.com/xdp/", b"urn:other"),
            original.replace(DATA, template(rendering.BASIC) + DATA),
            original.replace(b"<xfa:data>", b"<xfa:data/><xfa:data>"),
            original.replace(b"<xdp:xdp ", b'<xdp:xdp timeStamp="not-a-date" '),
            original.replace(b"xfa-template/3.3/", b"xfa-template/8.0/"),
        ]
        for modern in (False, True):
            catalog = form(b"5 0 R").replace(b"/AcroForm", b"/NeedsRendering true /AcroForm")
            for xml in malformed:
                raw = base(b"q Q", {1: catalog, 5: compressed(xml)}, modern)
                rejected = self.request(raw)
                self.assertEqual((rejected["status"], rejected["Received"], rejected["Calls"]),
                                 ("InvalidLayout", 0, []))
                self.assertFalse(rejected["UsesXfaLayout"])
            accepted = original.replace(b"<xdp:xdp ", b'<xdp:xdp timeStamp="2020-05-01T10:20:30Z" ')
            accepted = accepted.replace(END, b'<notes xmlns="urn:private"><name>opaque</name></notes>' + END)
            result = self.request(base(b"q Q", {1: catalog, 5: compressed(accepted)}, modern))
            self.assertEqual((result["status"], result["Received"]), ("Rendered", 2))

    def test_xdp_save_qualified_packet_and_preserve_encoding(self):
        for modern in (False, True):
            for codec in ("utf-8", "utf-16-le", "utf-16-be", "utf-32-le", "utf-32-be"):
                source = split(modern, codec)
                changed = self.save(source, "--set", KEY, "A & B")
                self.assertEqual(self.audit(changed), {})
                reopened = self.inspect(changed)
                self.assertEqual(reopened["Fields"][0]["Values"], ["A & B"])
                self.assertEqual(reopened["XfaValues"][0]["Value"], "A & B")
                with mu.open(stream=changed, filetype="pdf") as pdf:
                    kind, array = pdf.xref_get_key(pdf.pdf_catalog(), "AcroForm/XFA")
                    self.assertEqual(kind, "array")
                    self.assertIn("(d:datasets)", array)
                    refs = [int(n) for n in re.findall(r"(\d+) 0 R", array)]
                    self.assertEqual((refs[0], refs[1], refs[3]), (5, 6, 8))
                    self.assertGreater(refs[2], 8)
                    raw = b"".join(pdf.xref_stream(n) for n in refs)
                    tree = ET.fromstring(raw.decode(codec))
                    self.assertEqual(tree.find(".//name").text, "A & B")
            self.save(split(modern, label=b"unrelated"), "--set", KEY, "B", error=b"XDP")

    def test_xdp_invoice_variable_length_pagination(self):
        for count in (2, 100):
            labels = ["Line%03d" % i for i in range(count)]
            values = b"<form>" + b"".join(b"<row><name>" + label.encode() + b"</name></row>"
                                           for label in labels) + b"</form>"
            raw = rendering.opening(True, template=ROWS, data=values)
            result = self.request(raw, "render")
            self.assertEqual((result["status"], result["Received"]), ("Rendered", 0))
            self.assertEqual(result["PageCount"] == 1, count == 2)
            self.assertEqual([label for p in result["pages"] for label in p["Text"].split()], labels)
            self.assertTrue(all((p["width"], p["height"]) == (160, 220) for p in result["pages"]))
