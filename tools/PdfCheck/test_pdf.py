"""Small, auditable binary fixtures, generated in a temporary directory. Run after building PdfCheck."""
import base64
import json
import os
from pathlib import Path
import struct
import subprocess
import tempfile
import unittest
import zlib
from xml.etree import ElementTree

from PIL import Image

import check_session

ROOT = Path(__file__).resolve().parents[2]
CHECK = ["dotnet", os.environ.get("PDFCHECK_DLL", str(ROOT / "tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll"))]
HEADER = b"%PDF-1.7\n%\x81\x82\x83\x84\n"
CATALOG = b"<< /Type /Catalog /Pages 2 0 R >>"
PAGES = b"<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 120 90] >>"
PAGE = b"<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>"
RED = b"1 0 0 rg 0 0 120 90 re f"


def probe(verb, source, *extra, timeout):
    return check_session.probe(CHECK, verb, source, *extra, timeout=timeout)


def stream(data, entries=b""):
    return b"<< /Length %d %s >>\nstream\n" % (len(data), entries) + data + b"\nendstream"


def objects(items):
    data = bytearray(HEADER)
    positions = {}
    for number, item in items.items():
        positions[number] = len(data)
        data += b"%d 0 obj\n" % number + item + b"\nendobj\n"
    return data, positions


def pdf(content=RED, extra=None, entries=b""):
    items = {1: CATALOG, 2: PAGES, 3: PAGE, 4: stream(content, entries)}
    items.update(extra or {})
    data, positions = objects(items)
    index = len(data)
    data += b"xref\n0 %d\n0000000000 65535 f \n" % (len(items) + 1)
    for i in range(1, len(items) + 1):
        data += b"%010d 00000 n \n" % positions[i]
    return bytes(data + b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(items)+1, index))


def compressed():
    payload = b"1 0 2 %d 3 %d " % (len(CATALOG)+1, len(CATALOG)+len(PAGES)+2)
    packed = zlib.compress(payload + b" ".join((CATALOG, PAGES, PAGE)))
    data, pos = objects({4: stream(RED), 5: stream(packed, b"/Type /ObjStm /N 3 /First %d /Filter /FlateDecode" % len(payload))})
    pos[6] = len(data)
    rows = [(0, 0, 65535), (2, 5, 0), (2, 5, 1), (2, 5, 2), *((1, pos[i], 0) for i in (4, 5, 6))]
    table = zlib.compress(b"".join(struct.pack(">BIH", *row) for row in rows))
    data += b"6 0 obj\n" + stream(table, b"/Type /XRef /Size 7 /Root 1 0 R /W [1 4 2] /Filter /FlateDecode")
    return bytes(data + b"\nendobj\nstartxref\n%d\n%%%%EOF\n" % pos[6])


class TestImport(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.out = Path(self.temp.name)
        self.source = self.out / "test.pdf"

    def render(self, data, password="", fail=None, page=1, export=False):
        self.source.write_bytes(data)
        cmd = [*CHECK, "render", self.source, self.out, "72", str(page)]
        if export:
            cmd.append("--export")
        else:
            cmd.append("--check-view")
        result = None if export or password or fail else check_session.display(CHECK, self.source, page, timeout=30)
        if result is None:
            result = subprocess.run(cmd, capture_output=True, timeout=30,
                                    env=dict(os.environ, FREESLATE_PDF_PASSWORD=password))
        elif any(result.page):
            for suffix, payload in zip(("png", "json", "html"), result.page):
                (self.out / f"page-{page}.{suffix}").write_bytes(payload)
        if fail:
            self.assertNotEqual(result.returncode, 0)
            self.assertIn(fail, result.stderr.decode("utf8"))
            return
        self.assertEqual(result.returncode, 0, result.stderr.decode("utf8"))
        self.info = json.loads(result.stdout)
        if "DisplaySample" in self.info:
            self.assertFalse(self.info["AccessRights"]["CanCopy"])
            self.assertFalse(export)
            self.page = self.html = self.rgb = None
            return tuple(self.info["DisplaySample"])
        self.assertTrue(self.info["AccessRights"]["CanCopy"])
        self.page = json.loads((self.out / f"page-{page}.json").read_bytes())
        self.html = (self.out / f"page-{page}.html").read_text(encoding="utf8")
        ElementTree.fromstring(self.html[self.html.index("<svg"):self.html.rindex("</svg>")+6])
        with Image.open(self.out / f"page-{page}.png") as image:
            self.rgb = image.convert("RGB")
        return self.rgb.getpixel((60, 45))

    def test_xref_stream_and_compressed_page_tree(self):
        self.assertEqual(self.render(compressed()), (255, 0, 0))
        self.assertFalse(self.info["Warnings"])

    def test_incremental_replacement(self):
        original = pdf()
        previous = int(original.split(b"startxref\n")[1].splitlines()[0])
        updated = original + b"4 0 obj\n" + stream(b"0 1 0 rg 0 0 120 90 re f") + b"\nendobj\n"
        tail = b"xref\n4 1\n%010d 00000 n \ntrailer\n<< /Size 5 /Prev %d >>\nstartxref\n%d\n%%%%EOF" % (
            len(original), previous, len(updated))
        self.assertEqual(self.render(updated+tail), (0, 255, 0))
        self.assertFalse(self.info["Warnings"])

    def test_escaped_name_inherited_rotation_crop_and_offset_header(self):
        root = PAGES.replace(b"/MediaBox", b"/Rotate 90 /CropBox [10 10 110 80] /MediaBox")
        data = pdf(extra={2: root, 3: PAGE.replace(b"/Contents", b"/Co#6Etents")})
        self.assertEqual(self.render(b"not part of the PDF\n" + data), (255, 0, 0))
        self.assertEqual(self.rgb.size, (70, 100))
        self.assertFalse(self.info["Warnings"])

    def test_filters_and_binary_literals(self):
        bits = "".join(f"{c:09b}" for c in [256, *RED, 257])
        bits += "0" * (-len(bits) % 8)
        for entries, data in [
            (b"/Filter [/ASCII85Decode /FlateDecode]", base64.a85encode(zlib.compress(RED)) + b"~>"),
            (b"/Filter /RunLengthDecode", bytes([len(RED) - 1]) + RED + b"\x80"),
            (b"/Filter /ASCIIHexDecode", RED.hex().encode() + b">"),
            (b"/Filter /LZWDecode", int(bits, 2).to_bytes(len(bits)//8, "big")),
        ]:
            with self.subTest(entries=entries):
                self.assertEqual(self.render(pdf(data, entries=entries)), (255, 0, 0))

    def test_raster_predictors_and_soft_mask(self):
        page = PAGE[:-2] + b"/Resources << /XObject << /Tile 5 0 R >> >> >>"
        for predictor, raw in [(15, b"\x01\xff\x00\x00\x00\x00\x00"), (2, b"\xff\x00\x00\x00\x00\x00")]:
            entries = (b"/Type /XObject /Subtype /Image /Width 2 /Height 1 /ColorSpace /DeviceRGB "
                       b"/BitsPerComponent 8 /SMask 6 0 R /Filter /FlateDecode /DecodeParms "
                       b"<< /Predictor %d /Columns 2 /Colors 3 >>" % predictor)
            mask = stream(b"\x80\x80", b"/Type /XObject /Subtype /Image /Width 2 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8")
            self.assertEqual(self.render(pdf(b"120 0 0 90 0 0 cm /Tile Do",
                                {3: page, 5: stream(zlib.compress(raw), entries), 6: mask})), (255, 127, 127))

    def test_inline_image(self):
        content = b"120 0 0 90 0 0 cm BI /W 1 /H 1 /CS /RGB /BPC 8 ID \x00\x00\xff EI"
        self.assertEqual(self.render(pdf(content)), (0, 0, 255))

    def test_clipping_and_graphics_stack(self):
        self.assertEqual(self.render(pdf(b"q 0 0 120 90 re 25 25 70 40 re W* n " + RED +
                                         b" Q 0 0 1 rg 0 0 10 10 re f")), (255, 255, 255))
        self.assertEqual(self.rgb.getpixel((3, 5)), (255, 0, 0))
        self.assertEqual(self.rgb.getpixel((3, 85)), (0, 0, 255))
        self.assertIn("clipPath", self.html)

    def test_text_to_unicode_and_safe_navigation(self):
        page = PAGE[:-2] + b"/Resources << /Font << /F 5 0 R >> >> /Annots [7 0 R 8 0 R] >>"
        extra = {3: page, 5: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /ToUnicode 6 0 R >>",
                 6: stream(b"1 beginbfchar <41> <03A9> endbfchar\n1 beginbfrange <42> <43> [<00660069> <0058>] endbfrange"),
                 7: b"<< /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (javascript:alert\\(42\\)) >> >>",
                 8: b"<< /Subtype /Link /Rect [20 0 30 10] /A << /S /URI /URI (https://example.org/) >> >>"}
        self.render(pdf(b"BT /F 12 Tf 10 30 Td [(\\101B) -120 <43>] TJ ET", extra), export=True)
        self.assertEqual(self.page["Text"], "\u03a9fiX")
        self.assertTrue(self.page["Glyphs"][2]["X"] > self.page["Glyphs"][0]["X"])
        self.assertNotIn("javascript", self.html)
        self.assertIn("https://example.org/", self.html)
        self.assertTrue((self.out / "export.pdf").read_bytes().startswith(b"%PDF-"))

    def test_hidden_membership_and_nested_form(self):
        extra = {1: CATALOG[:-2] + b"/OCProperties << /OCGs [6 0 R] /D << /OFF [6 0 R] >> >> >>",
                 3: PAGE[:-2] + b"/Resources << /XObject << /X 5 0 R >> >> >>",
                 5: stream(RED, b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /OC << /Type /OCMD /OCGs 6 0 R >>"),
                 6: b"<< /Type /OCG /Name (hidden) >>"}
        self.assertEqual(self.render(pdf(b"/X Do", extra)), (255, 255, 255))
        extra[1] = CATALOG
        self.assertEqual(self.render(pdf(b"/X Do", extra)), (255, 0, 0))

    def test_page_at_a_time_and_errors(self):
        extra = {2: PAGES.replace(b"3 0 R", b"3 0 R 5 0 R").replace(b"/Count 1", b"/Count 2"),
                 5: PAGE.replace(b"4 0 R", b"6 0 R"), 6: stream(RED, b"/Filter /Invalid")}
        self.assertEqual(self.render(pdf(extra=extra)), (255, 0, 0))
        self.assertEqual(self.info["PageCount"], 2)
        self.render(pdf(extra=extra), fail="Invalid", page=2)
        self.render(pdf(extra={2: PAGES.replace(b"3 0 R", b"2 0 R")}), fail="Cycle")
        self.render(b"Not a PDF", fail="header")
        self.render(pdf(b"["*5000), fail="nesting limit")
        self.render(pdf(b"BI /W 999999 /H 40 /BPC 1 /CS /G ID \xff EI"), fail="dimensions")

    def test_recovery(self):
        self.assertEqual(self.render(pdf().split(b"xref")[0]), (255, 0, 0))
        self.assertIn("Rebuilt damaged cross-reference index", self.info["Warnings"])

    def test_standard_security(self):
        # MuPDF is a fixture writer only; PdfCheck runs in a separate process, without any PDF library.
        import pymupdf as mu
        for method in (mu.PDF_ENCRYPT_RC4_40, mu.PDF_ENCRYPT_RC4_128, mu.PDF_ENCRYPT_AES_128, mu.PDF_ENCRYPT_AES_256):
            with self.subTest(method=method), mu.open(stream=pdf(), filetype="pdf") as doc:
                data = doc.tobytes(encryption=method, owner_pw="owner", user_pw="reader")
                self.render(data, password="wrong", fail="PdfPasswordException")
                for password in ("reader", "owner"):
                    self.assertEqual(self.render(data, password=password), (255, 0, 0))
                    self.assertIsNotNone(self.info["Permissions"])


if __name__ == "__main__":
    unittest.main()
