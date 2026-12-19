"""Self-contained PDF font fixtures. Run after building PdfCheck, optionally setting PDFCHECK_DLL."""
import json
import os
from pathlib import Path
import struct
import subprocess
import tempfile
import unittest

from PIL import Image

from test_pdf import CHECK, PAGE, pdf, stream


def document(font, content=b"<4142>", extra=None, size=50):
    page = PAGE[:-2] + b" /Resources << /Font << /F 5 0 R >> >> >>"
    return pdf(b"BT /F %d Tf 10 12 Td %s Tj ET" % (size, content), {3: page, 5: font, **(extra or {})})


def num(n):
    if -107 <= n <= 107:
        return bytes([n + 139])
    return bytes([247 + (abs(n) - 108) // 256 + (4 if n < 0 else 0), (abs(n) - 108) % 256])


def index(*entries):
    if not entries:
        return b"\0\0"
    offsets = [1]
    for e in entries:
        offsets.append(offsets[-1] + len(e))
    return struct.pack(">HB", len(entries), 1) + bytes(offsets) + b"".join(entries)


def cff(cid=False):
    """Two outlines. The CID version deliberately uses sparse CIDs, 42 and 300."""
    def integer(n):
        return b"\x1d" + struct.pack(">i", n)

    def dictionaries(base, end):
        private = num(0) + integer(end) + b"\x12"
        fd = index(private)
        top = integer(base) + b"\x0f" + integer(base + 5) + b"\x11"
        if cid:
            top = (num(391) + num(392) + num(0) + b"\x0c\x1e" + top +
                   integer(end - len(fd)) + b"\x0c\x24" + integer(end - len(fd) - 4) + b"\x0c\x25")
            return index(top), b"\0\0\0\0" + fd
        return index(top + private + integer(end - 4) + b"\x10"), b"\0\2AB"

    header = b"\1\0\4\4" + index(b"Shapes")
    strings = (index(b"Adobe", b"Identity") if cid else index(b"uni03A9")) + index()
    charsets = struct.pack(">BHH", 0, *([42, 300] if cid else [391, 35]))
    start = num(800) + num(100) + b"\x16"
    triangle = start + num(600) + num(0) + num(-300) + num(700) + b"\x05\x0e"
    box = start + num(600) + num(700) + num(-600) + b"\x06\x0e"
    outlines = index(b"\x0e", triangle, box)
    top, tail = dictionaries(0, 0)
    base = len(header + top + strings)
    top, tail = dictionaries(base, base + len(charsets + outlines + tail))
    return header + top + strings + charsets + outlines + tail


def truetype(include_cmap=True):
    """Three blank glyphs with known Unicode subtables and one custom post name."""
    fmt4 = struct.pack(">16H", 4, 32, 0, 4, 4, 1, 0, 65, 65535, 0, 65, 65535, 65536 - 64, 1, 0, 0)
    fmt12 = struct.pack(">HH6I", 12, 0, 28, 0, 1, 0x1F642, 0x1F642, 2)
    tables = {
        b"cmap": struct.pack(">4HI2HI", 0, 2, 3, 1, 20, 3, 10, 52) + fmt4 + fmt12,
        b"glyf": bytes(4),
        b"head": struct.pack(">I8xI2xH34x", 65536, 0x5F0F3CF5, 1000),
        b"hhea": struct.pack(">Ihh26xH", 65536, 800, -200, 3),
        b"hmtx": struct.pack(">Hh", 800, 0) * 3,
        b"loca": bytes(8),
        b"maxp": struct.pack(">IH26x", 65536, 3),
        b"post": struct.pack(">I28x4H", 0x20000, 3, 0, 36, 258) + b"\x06ShapeX",
    }
    if not include_cmap:
        del tables[b"cmap"]
    count = len(tables)
    size = 12+16*count
    power = count.bit_length()-1
    directory = struct.pack(">I4H",65536,count,16 << power,power,16*count-(16 << power))
    data = b""
    for tag, table in sorted(tables.items()):
        directory += struct.pack(">4sIII", tag, 0, size + len(data), len(table))
        data += table + bytes(-len(table) % 4)
    return directory + data


def encrypt(data, seed):
    encrypted = bytearray()
    for b in b"test" + data:
        c = b ^ (seed >> 8)
        encrypted.append(c)
        seed = ((c + seed) * 52845 + 22719) & 65535
    return bytes(encrypted)


def type1(ascii_hex=False, encrypt_charstrings=True):
    def charstring(data):
        if encrypt_charstrings:
            data = encrypt(data, 4330)
        return b"%d RD " % len(data) + data

    header = (b"%!PS-AdobeFont-1.0: Shapes 1.0\n10 dict begin\n/FontName /Shapes def\n/FontType 1 def\n"
              b"/FontMatrix [.001 0 0 .001 0 0] readonly def\n/FontBBox [0 0 800 700] readonly def\n/PaintType 0 def\n"
              b"/Encoding 256 array 0 1 255 { 1 index exch /.notdef put } for dup 65 /uni03A9 put dup 66 /B put "
              b"readonly def\ncurrentdict end\ncurrentfile eexec\n")
    program = (b"dup /Private 8 dict dup begin\n/RD {string currentfile exch readstring pop} bind def\n"
               b"/ND {noaccess def} bind def\n/NP {noaccess put} bind def\n/lenIV 4 def\n"
               b"/Subrs 1 array dup 0 " + charstring(num(600) + b"\x06\x0b") + b" NP def\n"
               b"2 index /CharStrings 3 dict dup begin\n")
    start = num(100) + num(800) + b"\x0d" + num(0) + b"\x16" + num(0) + b"\x0a"
    program += b"/.notdef " + charstring(num(0) + num(800) + b"\x0d\x0e") + b" ND\n"
    program += b"/uni03A9 " + charstring(start + num(-300) + num(700) + b"\x05\x09\x0e") + b" ND\n"
    program += b"/B " + charstring(start + num(700) + b"\x07" + num(-600) + b"\x06\x09\x0e") + b" ND\n"
    program += b"end end readonly put put dup /FontName get exch definefont pop mark currentfile closefile\n"
    if not encrypt_charstrings:
        program = program.replace(b"/lenIV 4", b"/lenIV -1", 1)
    binary = encrypt(program, 55665)
    if ascii_hex:
        binary = binary.hex().encode()
    return header + binary, b"/Length1 %d /Length2 %d /Length3 0" % (len(header), len(binary))


def embedded(data, entries, fmt=b"FontFile3", encoding=b"", content=b"<4142>"):
    font = (b"<< /Type /Font /Subtype /Type1 /BaseFont /Shapes /FirstChar 65 /LastChar 66 /Widths [800 800] "
            b"/FontDescriptor 6 0 R " + encoding + b" >>")
    descriptor = (b"<< /Type /FontDescriptor /FontName /Shapes /Flags 4 /FontBBox [0 0 800 700] "
                  b"/ItalicAngle 0 /Ascent 700 /Descent -1 /CapHeight 700 /StemV 70 /" + fmt + b" 7 0 R >>")
    return document(font, content, {6: descriptor, 7: stream(data, entries)})


def composite(cmap=b"/Identity-H", content=b"<002A012C>", extra=None):
    font = (b"<< /Type /Font /Subtype /Type0 /BaseFont /Shapes /Encoding " + cmap +
            b" /DescendantFonts [6 0 R] /ToUnicode 9 0 R >>")
    desc = (b"<< /Type /Font /Subtype /CIDFontType0 /BaseFont /Shapes /DW 800 /FontDescriptor 7 0 R "
            b"/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> >>")
    metrics = (b"<< /Type /FontDescriptor /FontName /Shapes /Flags 4 /FontBBox [0 0 800 700] "
               b"/ItalicAngle 0 /Ascent 700 /Descent -1 /CapHeight 700 /StemV 70 /FontFile3 8 0 R >>")
    unicode = b"1 begincodespacerange <0000> <FFFF> endcodespacerange 2 beginbfchar <002a> <03a9> <012c> <0042> endbfchar"
    return document(font, content, {6: desc, 7: metrics, 8: stream(cff(True), b"/Subtype /CIDFontType0C"),
                                    9: stream(unicode), **(extra or {})})


class FontTests(unittest.TestCase):
    def render(self, data):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "font.pdf"
            out = Path(tmp) / "out"
            src.write_bytes(data)
            cmd = ["dotnet", os.environ.get("PDFCHECK_DLL", CHECK[1]), "render", src, out, "72", "1"]
            run = subprocess.run(cmd, capture_output=True, timeout=60)
            self.assertEqual(run.returncode, 0, run.stderr)
            self.info = json.loads(run.stdout)
            self.page = json.loads((out / "page-1.json").read_bytes())
            with Image.open(out / "page-1.png") as png:
                self.pixels = png.convert("RGB")
            return self.page["Text"]

    def check_shapes(self, data):
        self.assertEqual(self.render(data), "\u03a9B")
        self.assertFalse(self.info["Warnings"])
        self.assertEqual(self.page["Glyphs"][1]["X"], 50)
        for x, y, value in [(18, 50, 255), (30, 50, 0), (18, 75, 0), (58, 50, 0), (82, 50, 0), (90, 75, 255)]:
            self.assertEqual(self.pixels.getpixel((x, y)), (value,) * 3, (x, y))

    def test_cff(self):
        self.check_shapes(embedded(cff(), b"/Subtype /Type1C"))

    def test_cff_differences(self):
        data = embedded(cff(), b"/Subtype /Type1C", encoding=b"/Encoding << /Differences [65 /B /uni03A9] >>")
        self.assertEqual(self.render(data), "B\u03a9")
        self.assertEqual(self.pixels.getpixel((18, 50)), (0, 0, 0))

    def test_cid_cff(self):
        self.check_shapes(composite())

    def test_truetype_cid_without_tounicode(self):
        font = (b"<< /Type /Font /Subtype /Type0 /BaseFont /Shapes /Encoding /Identity-H "
                b"/DescendantFonts [6 0 R] >>")
        descendant = (b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Shapes /CIDToGIDMap 8 0 R "
                      b"/FontDescriptor 7 0 R /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> >>")
        extra = {6: descendant, 7: b"<< /Type /FontDescriptor /FontFile2 9 0 R >>",
                 8: stream(struct.pack(">3H", 0, 2, 1)), 9: stream(truetype())}
        self.assertEqual(self.render(document(font, b"<00010002>", extra)), "\U0001f642A")
        self.assertEqual([g["Id"] for g in self.page["Glyphs"]], [2, 1])
        extra[10] = stream(b"1 beginbfchar <0001> <0042> endbfchar")
        self.assertEqual(self.render(document(font[:-2] + b" /ToUnicode 10 0 R >>", b"<00010002>", extra)), "BA")

    def test_truetype_custom_post_name(self):
        font = (b"<< /Type /Font /Subtype /TrueType /BaseFont /Shapes /Encoding << /Differences [65 /ShapeX] >> "
                b"/FirstChar 65 /LastChar 65 /Widths [800] /FontDescriptor 6 0 R /ToUnicode 8 0 R >>")
        extra = {6: b"<< /Type /FontDescriptor /FontFile2 7 0 R >>", 7: stream(truetype()),
                 8: stream(b"1 beginbfchar <41> <0042> endbfchar")}
        self.assertEqual(self.render(document(font, b"<41>", extra)), "B")
        self.assertEqual(self.page["Glyphs"][0]["Id"], 2)

    def test_type1(self):
        for hex_format in (False, True):
            with self.subTest(hex_format=hex_format):
                self.check_shapes(embedded(*type1(hex_format), fmt=b"FontFile"))
        self.check_shapes(embedded(*type1(encrypt_charstrings=False), fmt=b"FontFile"))

    def test_variable_length_cmap(self):
        base = b"2 begincodespacerange <00> <7F> <8000> <FFFF> endcodespacerange 1 begincidchar <41> 42 endcidchar"
        delta = b"1 begincidrange <8101> <8101> 300 endcidrange"
        data = composite(b"10 0 R", b"<418101>", {
            9: stream(b"1 beginbfchar <41> <03a9> endbfchar 1 beginbfrange <8101> <8101> [<0042>] endbfrange"),
            10: stream(delta, b"/UseCMap 11 0 R"), 11: stream(base)})
        self.check_shapes(data)

    def test_vertical_cmap_stream(self):
        codes = b"/WMode 1 def 1 begincodespacerange <0000> <FFFF> endcodespacerange"
        self.render(composite(b"10 0 R", extra={10: stream(codes, b"/UseCMap /Identity-H")}))
        first, second = self.page["Glyphs"]
        self.assertEqual(first["X"], second["X"])
        self.assertAlmostEqual(second["Y"] - first["Y"], 50)

    def test_four_byte_cmap(self):
        codes = (b"1 begincodespacerange <D800DC00> <DBFFDFFF> endcodespacerange "
                 b"2 begincidchar <D83DDE42> 42 <D83DDE43> 300 endcidchar")
        unicode = b"1 beginbfrange <D83DDE42> <D83DDE43> <D83DDE42> endbfrange"
        data = composite(b"10 0 R", b"<D83DDE42D83DDE43>", {9: stream(unicode), 10: stream(codes)})
        self.assertEqual(self.render(data), "\U0001F642\U0001F643")
        self.assertEqual([g["Id"] for g in self.page["Glyphs"]], [1, 2])

    def test_simple_encodings(self):
        for family, enc, content, expected in [
            (b"Symbol", b"", b"<41426162>", "\u0391\u0392\u03b1\u03b2"),
            (b"ZapfDingbats", b"", b"<212233>", "\u2701\u2702\u2713"),
            (b"Helvetica", b"", b"<2760AEAF>", "\u2019\u2018\ufb01\ufb02"),
            (b"Helvetica", b"/Encoding /WinAnsiEncoding", b"<8096E4DF>", "\u20ac\u2013\u00e4\u00df"),
            (b"Helvetica", b"/Encoding /MacRomanEncoding", b"<808AFF>", "\u00c4\u00e4\u02c7"),
            (b"Helvetica", b"/Encoding /MacExpertEncoding", b"<474849>", "\u00bc\u00bd\u00be"),
            (b"Helvetica", b"/Encoding << /Differences [65 /u1F642 /f_f_l.alt /uni00440045 /Omega] >>",
             b"<41424344>", "\U0001f642fflDE\u2126"),
        ]:
            with self.subTest(family=family, encoding=enc):
                font = b"<< /Type /Font /Subtype /Type1 /BaseFont /%s %s >>" % (family, enc)
                self.assertEqual(self.render(document(font, content, size=14)), expected)

    def test_standard_metrics(self):
        for family, advance in [(b"Helvetica", 667), (b"Helvetica-Bold", 722), (b"Times-Roman", 722),
                                (b"Courier", 600), (b"Symbol", 722), (b"ZapfDingbats", 692)]:
            with self.subTest(family=family):
                self.render(document(b"<< /Type /Font /Subtype /Type1 /BaseFont /%s >>" % family))
                self.assertAlmostEqual(self.page["Glyphs"][1]["X"], 10 + advance * .05)

    def test_postscript_family_aliases(self):
        # Compare with the canonical PDF family on this machine, including the
        # selected style. Explicit widths keep advances independent of the AFM.
        def substitute(name):
            font = (b"<< /Type /Font /Subtype /TrueType /BaseFont /%s /FirstChar 65 "
                    b"/LastChar 66 /Widths [800 800] >>" % name)
            self.assertEqual(self.render(document(font)), "AB")
            family = next(w.partition(" (")[2] for w in self.info["Warnings"] if w.startswith("Substituted font "))
            return family, self.pixels.tobytes()

        for alias, canonical in [
            (b"TimesNewRomanPS-BoldMT", b"Times-Bold"),
            (b"TimesNewRomanPS-ItalicMT", b"Times-Italic"),
            (b"ABCDEF+TimesNewRomanPS-BoldItalicMT", b"Times-BoldItalic"),
            (b"CourierNewPS-BoldMT", b"Courier-Bold"),
            (b"CourierNewPS-ItalicMT", b"Courier-Oblique"),
            (b"CourierNewPS-BoldItalicMT", b"Courier-BoldOblique"),
        ]:
            with self.subTest(alias=alias):
                expected, reference = substitute(canonical)
                actual, pixels = substitute(alias)
                self.assertEqual(actual, expected)
                self.assertTrue(pixels == reference, "Substitute style differs from the canonical family")

        # A PostScript style suffix must keep the original family. Compare two
        # aliases so the check also works on systems with substitute fonts.
        for standard, postscript in [(b"Times-Bold", b"TimesNewRomanPS-BoldMT"),
                                     (b"Times-Italic", b"TimesNewRomanPS-ItalicMT"),
                                     (b"Courier-Bold", b"CourierNewPS-BoldMT")]:
            with self.subTest(alias=postscript):
                def render_alias(name):
                    self.render(document(b"<< /Type /Font /Subtype /TrueType /BaseFont /%s "
                                         b"/FirstChar 65 /LastChar 66 /Widths [700 700] >>" % name))
                    return self.pixels.tobytes()
                self.assertEqual(render_alias(standard), render_alias(postscript))

    def test_broken_cff(self):
        self.render(embedded(b"\x01\x00\x04\x04\xFF\xFF\x04", b"/Subtype /Type1C"))
        self.assertTrue(any("Damaged embedded font" in warning for warning in self.info["Warnings"]))

    def test_predefined_cmaps(self):
        for encoding, ordering, code, cid, expected in [
            (b"GBK-EUC-H", b"GB1", b"D6D0", 4559, "\u4e2d"),
            (b"B5pc-H", b"CNS1", b"A4A4", 661, "\u4e2d"),
            (b"90ms-RKSJ-H", b"Japan1", b"93FA", 3284, "\u65e5"),
            (b"KSCms-UHC-H", b"Korea1", b"C7D1", 3296, "\ud55c"),
            (b"GBK2K-H", b"GB1", b"82308436", 22726, "\u34c7"),
            (b"UniJIS-UTF16-H", b"Japan1", b"65E5", 3284, "\u65e5"),
            (b"Identity-H", b"Japan1", b"0CD4", 3284, "\u65e5"),
        ]:
            with self.subTest(encoding=encoding):
                font = (b"<< /Type /Font /Subtype /Type0 /BaseFont /Shapes /Encoding /%s "
                        b"/DescendantFonts [6 0 R] >>" % encoding)
                descendant = (b"<< /Type /Font /Subtype /CIDFontType0 /BaseFont /Shapes /W [%d [555]] "
                              b"/CIDSystemInfo << /Registry (Adobe) /Ordering (%s) /Supplement 0 >> >>" % (cid, ordering))
                self.assertEqual(self.render(document(font, b"<%s>" % (code * 2), {6: descendant}, 20)), expected * 2)
                self.assertAlmostEqual(self.page["Glyphs"][1]["X"], 21.1)
                self.assertFalse(any("approximated" in warning for warning in self.info["Warnings"]))

    def test_type3_matrix_and_default_encoding(self):
        data = document(b"<< /Type /Font /Subtype /Type3 /Name /Shapes /FirstChar 65 /LastChar 66 /Widths [80 80] "
                        b"/FontMatrix [.01 0 0 .01 0 0] /FontBBox [0 0 80 70] /Encoding /StandardEncoding "
                        b"/CharProcs << /A 6 0 R /B 6 0 R >> >>", extra={6: stream(b"80 0 d0 10 0 60 70 re f")})
        self.assertEqual(self.render(data), "AB")
        self.assertEqual(self.page["Glyphs"][1]["X"], 50)
        self.assertEqual(self.pixels.getpixel((18, 50)), (0, 0, 0))


if __name__ == "__main__":
    unittest.main()
