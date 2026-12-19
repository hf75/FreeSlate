"""Independent form values, cross-reference revisions and pattern fixtures."""
import base64
import io
import json
import re
import struct
import subprocess
import unittest
from xml.etree import ElementTree as ET
from PIL import Image

import test_pdf as core
import test_document as doc
import test_shading


def widgets(beta=False):
    return core.pdf(b"", {
        1: doc.catalog(b"/AcroForm << /Fields [5 0 R 7 0 R 8 0 R 9 0 R 10 0 R] /DA (/Helv 12 Tf 0 g) >>"),
        3: doc.page(b"/Annots [6 0 R 7 0 R 8 0 R 11 0 R 12 0 R]"),
        5: b"<< /FT /Tx /T (order) /MaxLen 6 /Kids [6 0 R] >>",
        6: b"<< /Subtype /Widget /Parent 5 0 R /T (name) /Rect [0 60 120 90] /V (OLD) /AP << /N 13 0 R >> >>",
        7: b"<< /Subtype /Widget /FT /Ch /T (color) /Ff 2097152 /Rect [0 0 52 60] "
           b"/Opt [[(g)(Green)] [(b)(Blue)] [(r)(Red)]] /V (b) /I [1] >>",
        8: b"<< /Subtype /Widget /FT /Tx /T (pin) /Ff 8192 /Rect [55 30 120 60] /V (secret) >>",
        9: b"<< /FT /Tx /T (locked) /V (Fixed) /Ff 1 >>",
        10: b"<< /FT /Btn /Ff 32768 /T (radio) /V /Mark /Opt [(Alpha)(Beta)] /Kids [11 0 R 12 0 R] >>",
        11: b"<< /Subtype /Widget /Parent 10 0 R /Rect [55 0 85 30] /AS /%s /AP << /N << /Mark 13 0 R /Off 14 0 R >> >> >>" % (b"Off" if beta else b"Mark"),
        12: b"<< /Subtype /Widget /Parent 10 0 R /Rect [90 0 120 30] /AS /%s /AP << /N << /Mark 13 0 R /Off 14 0 R >> >> >>" % (b"Mark" if beta else b"Off"),
        13: core.stream(core.RED, b"/BBox [0 0 120 90]"),
        14: core.stream(b"", b"/BBox [0 0 120 90]"),
    })


def linearized():
    # First-page index is followed by the page marked as index 1 (/P 1).
    # All fields have fixed width so prefix length is stable between passes.
    prefix_index = 0
    places = [0] * 9
    length = end = main = hints = 0
    for _ in range(3):
        body = bytearray(core.HEADER)
        def append(n, item):
            places[n] = len(body)
            body.extend(b"%d 0 obj\n" % n + item + b"\nendobj\n")
        append(4, b"<< /Linearized 1 /L %010d /H [%010d %010d] /O 7 /E %010d /N 2 /T %010d /P 1 >>" %
               (length, places[6], hints, end, main + 8))
        prefix_index = len(body)
        body += b"xref\n4 5\n" + b"".join(b"%010d 00000 n \n" % p for p in places[4:])
        body += b"trailer\n<< /Size 9 /Root 5 0 R /Prev %010d >>\nstartxref\n0\n%%%%EOF\n" % main
        append(5, b"<< /Type /Catalog /Pages 1 0 R >>")
        append(6, core.stream(b"\x00" * 64, b"/S 48"))
        hints = len(body) - places[6]
        append(7, b"<< /Type /Page /Parent 1 0 R /MediaBox [0 0 120 90] /Resources << >> /Contents 8 0 R >>")
        append(8, core.stream(core.RED + b" " * 2048))
        end = len(body)
        append(1, b"<< /Type /Pages /Kids [2 0 R 7 0 R] /Count 2 /MediaBox [0 0 120 90] >>")
        append(2, b"<< /Type /Page /Parent 1 0 R /Contents 3 0 R >>")
        append(3, core.stream(b"0 1 0 rg 0 0 120 90 re f" + b" " * 65536))
        main = len(body)
        body += b"xref\n0 4\n0000000000 65535 f \n" + b"".join(b"%010d 00000 n \n" % p for p in places[1:4])
        body += b"trailer\n<< /Size 4 >>\nstartxref\n%d\n%%%%EOF" % prefix_index
        length = len(body)
    return bytes(body), end


class TestMore(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect

    def test_find_text_offsets_across_lines(self):
        data = core.pdf(b"BT /F 10 Tf 5 64 Td (Alpha   beta) Tj 0 -18 Td (Gamma beta) Tj ET", {
            3: doc.page(b"/Resources << /Font << /F 5 0 R >> >>"),
            5: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"})
        self.render(data)
        def find(query, *flags):
            output = subprocess.check_output([*core.CHECK, "search", self.source, query, *flags], timeout=30)
            return [json.loads(line) for line in output.splitlines()]
        hit, = find("BETA Gamma")
        self.assertEqual(hit["Page"], 1)
        matched = self.page["Text"][hit["Start"]:hit["Start"] + hit["Length"]]
        self.assertEqual(matched.splitlines(), ["beta", "Gamma"])
        self.assertEqual(find("BETA Gamma", "--case"), [])
        self.assertEqual(len(find("beta", "--logical")), 2)
        self.assertEqual(find(" Alpha beta ")[0]["Length"], 12)

    def test_linearized_page_prefix(self):
        data, end = linearized()
        info = self.inspect(data)
        self.assertEqual(info["Linearization"]["FirstPage"], 2)
        self.assertEqual(info["PageCount"], 2)
        self.assertFalse(info["Warnings"])
        dest = self.out / "prefix.png"
        result = subprocess.run([*core.CHECK, "preview", self.source, dest], capture_output=True, timeout=30)
        self.assertEqual(result.returncode, 0, result.stderr)
        preview = json.loads(result.stdout)
        self.assertEqual(preview["BytesRead"], end)
        self.assertLess(end, len(data) / 10)
        self.assertEqual(preview["Number"], 2)
        with Image.open(dest) as im:
            self.assertEqual(im.convert("RGB").getpixel((60, 45)), (255, 0, 0))
        self.assertEqual(self.render(data), (0, 255, 0))
        self.assertEqual(self.render(data, page=2), (255, 0, 0))
        for stale in (data + b"\n% appended update\n", core.pdf()):
            self.assertIsNone(self.inspect(stale)["Linearization"])
            result = subprocess.run([*core.CHECK, "preview", self.source, dest], capture_output=True, timeout=30)
            self.assertEqual(result.returncode, 3, result.stderr)

    def custom(self, data, *parameters, dpi=72, error=None):
        self.source.write_bytes(data)
        cmd = [*core.CHECK, "render", self.source, self.out, str(dpi), "1", *parameters]
        proc = subprocess.run(cmd, capture_output=True, timeout=30)
        if error:
            self.assertNotEqual(proc.returncode, 0)
            self.assertIn(error, proc.stderr.decode("utf8"))
            return
        self.assertEqual(proc.returncode, 0, proc.stderr.decode("utf8"))
        self.assertEqual(data, self.source.read_bytes())
        self.page = json.loads((self.out / "page-1.json").read_bytes())
        with Image.open(self.out / "page-1.png") as image:
            self.rgb = image.convert("RGB")

    def test_fill_acroform_xfdf_roundtrip(self):
        target = self.out / "filled.xfdf"
        data = widgets()
        result = self.inspect(data, "--set", "order.name", "A&B", "--set", "color", "r",
                              "--set", "color", "g", "--set", "pin", "7893", "--set", "radio", "Beta",
                              "--xfdf-out", target)
        fields = {f["Name"]: f for f in result["Fields"]}
        self.assertEqual(fields["order.name"]["MaxLength"], 6)
        self.assertEqual(fields["color"]["ExportValues"], ["g", "b", "r"])
        self.assertEqual(fields["color"]["Values"], ["g", "r"])
        self.assertFalse(fields["pin"]["Values"])
        self.assertNotIn("7893", str(result))
        self.assertNotIn("secret", str(result))
        xml = target.read_bytes()
        self.assertNotIn(b"pin", xml)
        self.assertIn(b"A&amp;B", xml)
        self.assertEqual(ET.fromstring(xml).tag, "{http://ns.adobe.com/xfdf/}xfdf")
        self.custom(data, "--xfdf-in", target)
        self.assertEqual(self.page["Annotations"][0]["Value"], "A&B")
        self.assertEqual(self.rgb.getpixel((70, 75)), (255, 255, 255))
        self.assertEqual(self.rgb.getpixel((105, 75)), (255, 0, 0))
        self.assertEqual(self.rgb.getpixel((100, 10)), (255, 255, 255))
        self.custom(data, "--xfdf-in", target, "--reset", "order.name")
        self.assertEqual(self.rgb.getpixel((100, 10)), (255, 0, 0))
        self.assertEqual(self.page["Annotations"][0]["Value"], "OLD")

    def test_field_validation(self):
        for key, value, message in [("order.name", "abcdefg", "MaxLen"), ("order.name", "a\nb", "single-line"),
                                    ("color", "ultraviolet", "choice"), ("locked", "new", "read-only"),
                                    ("radio", "missing", "button state"), ("absent", "new", "Unknown PDF field")]:
            with self.subTest(field=key):
                self.custom(widgets(), "--set", key, value, error=message)
        self.custom(widgets(), "--set", "order.name", "12345\U0001f308")
        xml = self.out / "bad.xfdf"
        xml.write_text('<!DOCTYPE xfdf [<!ENTITY x "x">]><xfdf/>')
        self.custom(widgets(), "--xfdf-in", xml, error="DTD")

    def test_radio_export_state_and_checkbox(self):
        radio = self.inspect(widgets(beta=True))["Fields"][-1]
        self.assertEqual(radio["Values"], ["Beta"])
        checkbox = core.pdf(b"", {
            1: doc.catalog(b"/AcroForm << /Fields [5 0 R] >>"),
            3: doc.page(b"/Annots [5 0 R]"),
            5: b"<< /Subtype /Widget /Rect [0 0 120 90] /FT /Btn /T (ready) /AS /Off /AP << /N << /Checked 6 0 R /Off 7 0 R >> >> >>",
            6: core.stream(core.RED, b"/BBox [0 0 120 90]"),
            7: core.stream(b"", b"/BBox [0 0 120 90]")})
        self.custom(checkbox, "--set", "ready", "Checked")
        self.assertEqual(self.rgb.getpixel((60, 45)), (255, 0, 0))
        self.custom(checkbox, "--set", "ready", "Off")
        self.assertEqual(self.rgb.getpixel((60, 45)), (255, 255, 255))

    def test_hybrid_xref_newest_entries_win(self):
        data = core.pdf()
        previous = int(data.split(b"startxref\n")[1].splitlines()[0])
        base = len(data)
        data += b"4 0 obj\n" + core.stream(b"0 1 0 rg 0 0 120 90 re f") + b"\nendobj\n"
        xref = len(data)
        data += b"5 0 obj\n" + core.stream(struct.pack(">BIH", 1, xref, 0),
            b"/Type /XRef /Index [5 1] /Size 6 /Prev %d /W [1 4 2]" % previous) + b"\nendobj\n"
        data += (b"xref\n4 2\n%010d 00000 n \n%010d 00000 n \ntrailer\n"
                 b"<< /Size 6 /Root 1 0 R /Prev %d /XRefStm %d >>\nstartxref\n%d\n%%%%EOF" %
                 (base, xref, previous, xref, len(data)))
        self.assertEqual(self.render(data), (0, 255, 0))
        self.assertFalse(self.info["Warnings"])

    def test_recover_object_stream_and_skip_stream_contents(self):
        for data in (core.compressed().split(b"startxref")[0], core.compressed().split(b"6 0 obj")[0],
                     core.pdf(extra={5: core.stream(b"garbage\n1 0 obj\n<< /Type /Catalog >>\nendobj\ntrailer\n<< /Root 909 0 R >>")}).split(b"xref")[0]):
            self.assertEqual(self.render(data), (255, 0, 0))
            self.assertIn("Rebuilt damaged cross-reference index", self.info["Warnings"])

    def test_overlapping_pattern_period(self):
        for step in (10, -10):
            data = core.pdf(b"/Pattern cs /P scn 0 0 120 90 re f", {
                3: doc.page(b"/Resources << /Pattern << /P 5 0 R >> >>"),
                5: core.stream(b"1 0 0 rg 10 10 5 5 re f", b"/Type /Pattern /PatternType 1 /PaintType 1 "
                               b"/TilingType 1 /BBox [0 0 15 15] /XStep %d /YStep %d /Resources << >>" % (step, step))})
            self.render(data)
            self.assertFalse(self.info["Warnings"])
            self.assertEqual(self.rgb.getpixel((32, 47)), (255, 0, 0))
            self.assertEqual(self.rgb.getpixel((37, 47)), (255, 255, 255))

    def test_resolution_aware_shading(self):
        data = test_shading.calculator(b"{ 0 }")
        for dpi in [72, 288]:
            self.custom(data, dpi=dpi)
            html = (self.out / "page-1.html").read_text(encoding="utf8")
            encoded = re.search("data:image/png;base64,([A-Za-z0-9+/=]+)", html).group(1)
            with Image.open(io.BytesIO(base64.b64decode(encoded))) as im:
                self.assertEqual(im.size, (240, 180) if dpi == 72 else (480, 360))
