"""Pattern pens, knockout colorants and text painted more than once."""
import unittest
import io
import zlib
from PIL import Image
import test_pdf as core
import test_document


class TestPaint(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def test_device_transfer(self):
        data = core.pdf(b"/Inv gs 1 0 0 rg 0 0 40 90 re f "
                        b"/Channel gs 40 0 40 90 re f /Reset gs 80 0 40 90 re f", {
            3: test_document.page(b"""/Resources << /ExtGState <<
                /Inv << /TR 5 0 R >> /Channel << /TR2 [5 0 R 5 0 R /Identity /Identity] >>
                /Reset << /TR 5 0 R /TR2 /Default >> >> >>"""),
            5: b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [1] /C1 [0] >>"})
        self.render(data)
        self.assertEqual(self.rgb.getpixel((20, 45)), (0, 255, 255))
        self.assertEqual(self.rgb.getpixel((60, 45)), (0, 255, 0))
        self.assertEqual(self.rgb.getpixel((100, 45)), (255, 0, 0))
        self.assertIn("<feFuncR", self.html)

    def test_inline_early_ei(self):
        samples = b" EI " + b"\x00\xff\x00\xff"
        for filter_name, encoded in [(b"/Fl", zlib.compress(samples, 0)),
                                     (b"/RL", bytes([len(samples) - 1]) + samples + b"\x80")]:
            self.assertIn(b" EI ", encoded)
            self.render(core.pdf(b"120 0 0 90 0 0 cm BI /W 8 /H 1 /BPC 8 /CS /G /F " +
                                 filter_name + b" ID\n" + encoded + b"\r\nEI"))
            self.assertEqual(bytes(self.rgb.getpixel((x*15+7, 45))[0] for x in range(8)), samples)

    def test_ccitt_group_3_and_4(self):
        # Extract just the independently encoded TIFF strip. PDF samples are
        # black for zero, so reverse TIFF's WhiteIsZero fax representation here.
        image = Image.new("1", (120, 90), 0)
        for y in range(90):
            for x in range(120):
                image.putpixel((x,y), ((x//17) ^ (y//11)) & 1)
        for compression, parameters in [("group3", b"/K 0 /EndOfLine true"), ("group4", b"/K -1")]:
            buffer = io.BytesIO()
            image.save(buffer, format="TIFF", compression=compression)
            with Image.open(buffer) as tiff:
                start, size = tiff.tag_v2[273][0], tiff.tag_v2[279][0]
            raw = buffer.getvalue()[start:start+size]
            data = core.pdf(b"120 0 0 90 0 0 cm /Scan Do", {
                3: test_document.page(b"/Resources << /XObject << /Scan 5 0 R >> >>"),
                5: core.stream(raw, b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /Width 120 /Height 90 "
                               b"/BitsPerComponent 1 /Filter /CCITTFaxDecode /DecodeParms << /Columns 120 /Rows 90 "
                               b"/BlackIs1 true " + parameters + b" >>")})
            self.render(data)
            self.assertEqual(self.rgb.tobytes(), image.convert("RGB").tobytes())

    def test_stroke_tile(self):
        data = core.pdf(b"/Pattern CS /Tile SCN 14 w 0 45 m 120 45 l S", {
            3: test_document.page(b"/Resources << /Pattern << /Tile 5 0 R >> >>"),
            5: core.stream(b"1 0 0 rg 0 0 5 10 re f 0 0 1 rg 5 0 5 10 re f",
                           b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 "
                           b"/XStep 10 /YStep 10 /BBox [0 0 10 10] /Resources << >>")})
        self.render(data)
        self.assertEqual(self.rgb.getpixel((12, 45)), (255, 0, 0))
        self.assertEqual(self.rgb.getpixel((17, 45)), (0, 0, 255))
        self.assertEqual(self.rgb.getpixel((12, 30)), (255, 255, 255))
        self.assertIn("<mask", self.html)
        self.assertIn("<pattern", self.html)

    def test_non_marking_colorant(self):
        data = core.pdf(b"/Ink cs 1 scn 0 0 120 90 re f", {
            3: test_document.page(b"/Resources << /ColorSpace << /Ink [/Separation /None /DeviceGray 5 0 R] >> >>"),
            5: b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [1] /C1 [0] >>"})
        self.assertEqual(self.render(data), (255, 255, 255))

    def test_overlaid_text(self):
        data = core.pdf(b"BT /F 12 Tf 10 10 Td (X) Tj 0 0 Td (X) Tj (X) Tj ET", {
            3: test_document.page(b"/Resources << /Font << /F 5 0 R >> >>"),
            5: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"})
        self.render(data)
        self.assertEqual(self.page["Text"], "XX")
        self.assertEqual(len(self.page["Glyphs"]), 3)


if __name__ == "__main__":
    unittest.main()
