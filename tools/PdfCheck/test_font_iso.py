"""Independent CMap and sfnt fixtures for ISO 32000, 9.6, 9.7 and 9.10."""
import json
import os
from pathlib import Path
import struct
import subprocess
import tempfile
import unittest

import test_fonts as fonts
from test_pdf import CHECK, stream
from test_type_extra import truetype_map


def remap_font(data, **tables):
    """Replace selected table directory entries without using a font SDK."""
    data = bytearray(data)
    for i in range(struct.unpack_from(">H", data, 4)[0]):
        pos = 12 + i * 16
        tag = data[pos:pos+4].decode("ascii")
        if tag in tables:
            data.extend(bytes(-len(data) % 4))
            struct.pack_into(">II", data, pos + 8, len(data), len(tables[tag]))
            data.extend(tables[tag])
    return bytes(data)


def tt(data, differences=b"", text=b"<4142>", unicode=None):
    encoding = (b"<< /BaseEncoding /WinAnsiEncoding /Differences [" + differences + b"] >>"
                if differences else b"/WinAnsiEncoding")
    font = (b"<< /Type /Font /Subtype /TrueType /BaseFont /Shapes /Encoding " + encoding +
            b" /FirstChar 65 /LastChar 66 /Widths [800 800] /FontDescriptor 6 0 R" +
            (b" /ToUnicode 8 0 R" if unicode else b"") + b" >>")
    extra = {6: b"<< /Type /FontDescriptor /Flags 32 /FontFile2 7 0 R >>", 7: stream(data)}
    if unicode:
        extra[8] = stream(unicode)
    return fonts.document(font, text, extra)


def bmp(code, *gids):
    return struct.pack(">5H", 6, 10 + 2 * len(gids), 0, code, len(gids)) + struct.pack(f">{len(gids)}H", *gids)


def post2(*slots, custom=b""):
    return struct.pack(f">I28xH{len(slots)}H", 0x20000, len(slots), *slots) + custom


class IsoFontTests(unittest.TestCase):
    render = fonts.FontTests.render

    def ids(self, data):
        self.render(data)
        return [g["Id"] for g in self.page["Glyphs"]]

    def diagnostics(self, data):
        with tempfile.TemporaryDirectory() as folder:
            src = Path(folder) / "font.pdf"
            src.write_bytes(data)
            cmd = ["dotnet", os.environ.get("PDFCHECK_DLL", CHECK[1]), "validate", src]
            proc = subprocess.run(cmd, capture_output=True, timeout=30)
            self.assertTrue(proc.stdout, proc.stderr)
            return {i["Code"]: i["ObjectNumber"] for i in json.loads(proc.stdout)["Issues"]
                    if i["Code"].startswith("font.")}

    def test_usecmap_from_stream_with_explicit_wmode(self):
        # The local horizontal WMode takes precedence over Identity-V.
        data = fonts.composite(b"10 0 R", extra={
            10: stream(b"begincmap /Identity-V usecmap /CMapName /Horizontal def /WMode 0 def endcmap",
                       b"/UseCMap /Identity-V /WMode 0 /Type /CMap /CMapName /Horizontal "
                       b"/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >>")})
        self.assertEqual(self.ids(data), [1, 2])
        first, second = self.page["Glyphs"]
        self.assertEqual(first["Y"], second["Y"])
        self.assertAlmostEqual(second["X"] - first["X"], 40)
        self.assertEqual(self.diagnostics(data), {})

    def test_identity_trailing_partial_code(self):
        # A stray last byte must not select the glyph for CID 42.
        self.assertEqual(self.ids(fonts.composite(content=b"<002A2A>")), [1, 0])

    def test_destination_length_and_multiple_runes(self):
        sequence = "\U0001F642" * 128
        encoded = sequence.encode("utf-16-be").hex().encode()
        for mapping in [
            b"1 beginbfchar <002a> <" + encoded + b"> endbfchar",
            b"1 beginbfrange <002a> <002b> [<" + encoded + b"> <fffd>] endbfrange",
            b"1 beginbfrange <002a> <002b> <" + encoded + b"> endbfrange",
        ]:
            with self.subTest(mapping=mapping[:20]):
                data = fonts.composite(content=b"<002a>", extra={
                    9: stream(b"1 begincodespacerange <0000> <ffff> endcodespacerange "+mapping)})
                self.assertEqual(self.render(data), sequence)
                self.assertEqual(self.page["Glyphs"][0]["Id"], 1)
                self.assertEqual(self.diagnostics(data), {})

    def test_malformed_unicode_diagnostics(self):
        for mapping, error in [
            (b"1 beginbfchar <002a> <" + b"0041" * 257 + b"> endbfchar", "font.unicodeLength"),
            (b"1 beginbfchar <002a> <d83d0041> endbfchar", "font.unicodeEncoding"),
            (b"1 beginbfchar <002a> <de42> endbfchar", "font.unicodeEncoding"),
            (b"1 beginbfchar <002a> <004100> endbfchar", "font.unicodeEncoding"),
            (b"1 beginbfrange <002a> <002b> <00ff> endbfrange", "font.unicodeCarry"),
            (b"1 beginbfrange <002a> <002b> [<0041>] endbfrange", "font.unicodeCount")
        ]:
            with self.subTest(code=error, end=mapping[-32:]):
                data = fonts.composite(extra={9: stream(mapping)})
                self.assertEqual(self.diagnostics(data)[error], 9)
                self.assertEqual(self.ids(data), [1, 2])
                self.assertEqual(self.page["Glyphs"][1]["X"], 50)

    def test_malformed_cmap_diagnostics(self):
        for entries, program, code in [
            (b"/UseCMap 10 0 R", b"", "font.cmapCycle"),
            (b"", b"/Identity-H usecmap", "font.cmapBase"),
            (b"/CMapName /Local", b"/CMapName /Other def", "font.cmapName"),
            (b"/WMode 0", b"/WMode 1 def", "font.cmapMode"),
            (b"/WMode 2", b"", "font.cmapMode"),
            (b"", b"1 usefont", "font.cmapOperator"),
            (b"", b"1 beginbfchar <002a> <0041> endbfchar", "font.cmapOperator"),
            (b"", b"1 begincodespacerange <10f0> <1200> endcodespacerange", "font.cmapBounds"),
            (b"", b"1 begincidrange <002a> <002b> 65535 endcidrange", "font.cid")
        ]:
            with self.subTest(program=program, entry=entries):
                data = fonts.composite(b"10 0 R", extra={10: stream(program, entries)})
                self.assertEqual(self.diagnostics(data)[code], 10)
        data = tt(fonts.truetype(), unicode=b"1 beginbfchar <0041> <0041> endbfchar")
        self.assertEqual(self.diagnostics(data)["font.cmapCode"], 8)

    def test_cmap_microsoft_bmp_is_selected_by_glyph_name(self):
        # Both maps claim A and B but disagree on the actual indices.
        full = struct.pack(">HH9I", 12, 0, 40, 0, 2, 65, 65, 1, 66, 66, 2)
        sfnt = truetype_map((3, 1, bmp(65, 2, 1)), (3, 10, full))
        self.assertEqual(self.ids(tt(sfnt)), [2, 1])
        self.assertEqual(self.ids(tt(sfnt, b"65 /B /A")), [1, 2])

    def test_post_mac_standard_and_custom_names(self):
        empty = truetype_map((3, 1, bmp(32, 0)))
        self.assertEqual(self.ids(tt(remap_font(empty, post=post2(0, 37, 36)))), [2, 1])
        for slot, name in [(10, b"quotesingle"), (67, b"grave"), (98, b"Adieresis"), (146, b"infinity"),
                           (172, b"nonbreakingspace"), (189, b"currency"), (210, b"apple"), (257, b"dcroat")]:
            with self.subTest(name=name):
                data = remap_font(empty, post=post2(0, 258, slot, custom=b"\x06Custom"))
                self.assertEqual(self.ids(tt(data, b"65 /" + name + b" /Custom")), [2, 1])

    def test_post_legacy_signed_offsets(self):
        empty = truetype_map((3, 1, bmp(32, 0)))
        post = struct.pack(">I28xH3b", 0x25000, 3, 0, 36 - 1, 1 - 2)
        self.assertEqual(self.ids(tt(remap_font(empty, post=post), b"65 /A /.null")), [1, 2])

    def test_post_format_one(self):
        # The standard Macintosh font has exactly 258 glyphs.
        empty = truetype_map((3, 1, bmp(32, 0)))
        data = remap_font(empty, post=struct.pack(">I28x", 0x10000),
                          maxp=struct.pack(">IH26x", 65536, 258), loca=bytes(259 * 2),
                          hmtx=struct.pack(">Hh", 800, 0) * 3 + bytes(2 * 255))
        self.assertEqual(self.ids(tt(data)), [36, 37])

    def test_cmap_precedes_post_and_notdef_has_no_encoded_glyph(self):
        data = remap_font(truetype_map((3, 1, bmp(65, 1, 2))), post=post2(0, 37, 36))
        self.assertEqual(self.ids(tt(data, b"65 /A /.notdef", unicode=b"1 beginbfchar <42> <0041> endbfchar")), [1, 0])
        self.assertEqual(self.page["Text"], "AA")

    def test_truncated_post_names_are_ignored(self):
        empty = truetype_map((3, 1, bmp(32, 0)))
        data = remap_font(empty, post=post2(0, 36, 258, custom=b"\x0cBroken"))
        self.assertEqual(self.ids(tt(data, b"65 /A /Broken")), [1, 0])


if __name__ == "__main__":
    unittest.main()
