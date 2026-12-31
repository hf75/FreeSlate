"""Redaction in an editing session: what stands in an area is not in the file any more, and everything else is as it was."""
from io import BytesIO
import json
import re
import unittest
import zlib

import numpy
from PIL import Image
import pymupdf
import pypdf

import test_pdf as core
from atlas import Facts, atlas, words
from test_access_rights import encrypted
from test_comment_editing import PENDING, Commenting, sheet
import test_jbig as jbig

N = 120
ROW, COLUMN = numpy.mgrid[0:N, 0:N]


def hexed(data):
    return data.hex().encode() + b">"


def picture(width, height, data, extra=b"", codec=b""):
    data = hexed(data)
    return (b"<< /Type /XObject /Subtype /Image /Width %d /Height %d /Filter [/ASCIIHexDecode %s] %s /Length %d >>\nstream\n" %
            (width, height, codec, extra, len(data)) + data + b"\nendstream")


def packed(samples, bits):
    """Rows of samples with less than eight bits or with sixteen."""
    rows = samples.reshape(samples.shape[0], -1)
    if bits == 16:
        return rows.astype(">u2").tobytes()
    return b"".join(numpy.packbits(((row[:, None] >> numpy.arange(bits - 1, -1, -1)) & 1).astype(numpy.uint8).ravel()).tobytes() for row in rows)


def photo(mode="RGB"):
    colors = numpy.stack([COLUMN * 2, ROW * 2, COLUMN + ROW], 2).astype(numpy.uint8)
    colors[(COLUMN // 8 + ROW // 8) % 2 == 0] //= 2
    return Image.fromarray(colors, "RGB").convert(mode)


def saved(image, kind, **options):
    out = BytesIO()
    image.save(out, kind, **options)
    return out.getvalue()


def fax(image, kind):
    file = saved(image, "TIFF", compression=kind)
    with Image.open(BytesIO(file)) as tiff:
        (at,), (size,) = tiff.tag_v2[273], tiff.tag_v2[279]
    return file[at:at + size]


RGB, GRAY = numpy.array(photo()), numpy.array(photo("L"))
STRIPES = (COLUMN + ROW) // 5 % 2
SHOWN = b"0.8 0.2 0.2 rg q 120 0 0 120 40 100 cm /Im Do Q"  # At 40,120 on the page as it is shown.


def pictured(image, content=SHOWN, more=None, **options):
    return resourced(b"/XObject << /Im @image >>", content, dict(image=image, **(more or {})), **options)


def resourced(names, content, parts=None, **options):
    return sheet(content=content, extra=parts, resources=names, **options)


def strings(data):
    """Everything a file holds: its objects and the decoded streams, apart from the ones that are pictures."""
    with pymupdf.open(stream=data) as file:
        for number in range(1, file.xref_length()):
            yield file.xref_object(number, compressed=True).encode("utf-8", "replace")
            if file.xref_is_stream(number) and file.xref_get_key(number, "Subtype")[1] != "/Image":
                yield file.xref_stream(number)


def letters(data, page=0):
    """The letters that can be read and where they stand on the page as it is shown."""
    with pymupdf.open(stream=data) as file:
        text = pymupdf.TextPage(file[page].get_displaylist(annots=0).get_textpage(pymupdf.TEXT_PRESERVE_WHITESPACE)).extractRAWDICT()
        return [(c["c"], round(c["origin"][0], 1), round(c["origin"][1], 1)) for block in text["blocks"] for line in block.get("lines", [])
                for span in line["spans"] for c in span["chars"]]


def program(data, page=0):
    contents = pypdf.PdfReader(BytesIO(data)).pages[page].get_contents()
    return contents.get_data().decode("latin-1") if contents is not None else ""


class Redacting(Commenting):
    def redact(self, data, *areas, page=1, fill="none", scale=2, tolerance=0, around=.6, check=True, **more):
        """The file without what stands in some areas, which are boxes on the page as it is shown."""
        out = self.edit(data, dict(Do="redact", At=page, Several=[dict(Kind="Redaction", Areas=[a], Fill=fill) for a in areas]), **more)
        if check:
            self.compare(data, out, areas, page, scale, tolerance, around)
        return out

    def compare(self, data, out, areas, page=1, scale=2, tolerance=0, around=.6):
        def drawn(file):
            with pymupdf.open(stream=file) as document:
                p = document[page - 1].get_pixmap(matrix=pymupdf.Matrix(scale, scale), colorspace=pymupdf.csRGB, alpha=False)
                return numpy.frombuffer(p.samples, numpy.uint8).reshape(p.height, p.width, 3).astype(int)
        before, after = drawn(data), drawn(out)
        self.assertEqual(before.shape, after.shape)
        outside, inside = numpy.ones(before.shape[:2], bool), numpy.zeros(before.shape[:2], bool)
        for x, y, w, h in areas:
            outside[max(0, int((y - around) * scale)):int((y + h + around) * scale) + 1, max(0, int((x - around) * scale)):int((x + w + around) * scale) + 1] = False
            inside[max(0, int((y + around) * scale)):int((y + h - around) * scale), max(0, int((x + around) * scale)):int((x + w - around) * scale)] = True
        self.assertLessEqual((numpy.abs(before - after).max(2) * outside).max(), tolerance, "outside")
        self.assertEqual(((255 - after).max(2) * inside).max(), 0, "inside")
        self.assertTrue((numpy.abs(before - after).max(2) * inside).any(), "There was nothing to see before.")

    def gone(self, out, *texts):
        everything = b"\n".join(strings(out))
        for text in texts:
            for form in (text, text.hex().encode(), text.hex().upper().encode()):
                self.assertNotIn(form, everything)


class TestRedactedText(Redacting):
    LINES = (b"BT /F 10 Tf 12 TL 20 300 Td (Name: Ann Smith, paid) Tj T* [(Sec) 100 (ret w) -200 (ord here)] TJ (next) ' 2 1 (two words) \" "
             b"0 Tw 0 Tc 50 Tz T* (narrow letters) Tj 100 Tz 3 Ts T* (raised words) Tj ET")

    def test_letters_go_and_the_others_stay(self):
        data = sheet(content=self.LINES)
        before = letters(data)
        out = self.redact(data, (56, 30, 54, 13))
        after = letters(out)
        self.assertEqual("".join(c for c, *_ in before if c.strip())[:18], "Name:AnnSmith,paid")
        # Nine letters are gone, and all others are where they were.
        self.assertEqual([c for c in before if c not in after], [c for c in before if c[2] == 40 and 56 <= c[1] < 110])
        self.assertEqual([c for c in after if c not in before and c[0] != " "], [])
        self.gone(out, b"Ann Smith", b"Ann", b"Smith")
        self.assertIn("(Name: ) Tj".replace("(Name: ) Tj", "[<4E616D653A20>-5400 <2C2070616964>] TJ"), program(out))

    def test_a_gap_is_one_number(self):
        # A way for each letter would tell which ones they were, in a font whose letters have ways of their own.
        data = resourced(b"/Font << /H << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>", b"BT /H 10 Tf 20 300 Td (The girl is Liv) Tj 0 -12 Td [(Will) 50 (iam)] TJ ET")
        out = self.edit(data, dict(Do="redact", Text="girl", Most=1), dict(Do="redact", Text="William", Most=1))
        self.assertRegex(program(out), r"\[<54686520>-1333 <206973204C6976>\] TJ")
        # Nothing follows the second one, so how wide it was is not said either.
        self.assertRegex(program(out), r"TJ\s+0 -12 Td\s+ET")
        self.gone(out, b"girl", b"Will", b"iam")

    def test_operators_that_begin_lines_still_do(self):
        data = sheet(content=self.LINES)
        for area, kept in (((20, 55, 24, 11), "twowords"), ((20, 67, 100, 11), "narrowletters"), ((20, 42, 200, 24), "raisedwords")):
            with self.subTest(kept=kept):
                before, after = letters(data), letters(self.redact(data, area))
                self.assertIn(kept, "".join(c for c, *_ in after if c != " "))
                self.assertEqual([c for c in after if c not in before and c[0] != " "], [])

    def test_text_that_nobody_sees_goes_too(self):
        # Without ink, behind something, in a layer that is off, and white on white.
        data = resourced(b"/Properties << /L @layer >>",
                         b"BT /F 10 Tf 3 Tr 20 300 Td (unseen one) Tj ET BT /F 10 Tf 0 Tr 20 280 Td (below two) Tj ET 0 0 1 rg 15 270 100 20 re f "
                         b"/OC /L BDC BT /F 10 Tf 20 260 Td (layer three) Tj ET EMC 1 g BT /F 10 Tf 20 240 Td (white four) Tj ET",
                         dict(layer=b"<< /Type /OCG /Name (Off) >>"), catalog=b"/OCProperties << /OCGs [@layer] /D << /OFF [@layer] >> >>", modern=True)
        out = self.redact(data, (10, 25, 150, 80), expected=[("optionalContent.name", "Error")])
        self.gone(out, b"unseen", b"below", b"layer three", b"white")
        self.assertEqual([c for c in letters(out) if c[0].strip()], [])

    def test_a_missing_font_hides_nothing(self):
        data = sheet(content=b"BT /Lost 10 Tf 20 300 Td (cannot be read) Tj ET BT /Lost 10 Tf 20 200 Td (is far away) Tj ET")
        out = self.redact(data, (30, 30, 40, 13), check=False)
        self.gone(out, b"cannot be read")
        self.assertIn(b"is far away", b"\n".join(strings(out)))

    def test_letters_that_something_shows_through(self):
        clipped = b"q BT /F 40 Tf 7 Tr 20 250 Td (ABCD) Tj ET 1 0 0 rg 0 230 240 60 re f Q 0 g BT /F 10 Tf 20 200 Td (after) Tj ET"
        data = sheet(content=clipped)
        out = self.redact(data, (44, 55, 24, 40))
        self.gone(out, b"ABCD")
        # Without any letter there is no clip path at all, so what was painted through them must not show up as a whole.
        self.assertEqual("".join(c for c, *_ in letters(self.redact(data, (15, 50, 110, 45)))), "after")

    def test_a_form_that_shows_up_twice(self):
        form = core.stream(b"BT /F 10 Tf 0 0 Td (reused text) Tj ET", b"/Type /XObject /Subtype /Form /BBox [0 -5 100 20] /Resources << /Font << /F @font >> >>")
        nested = core.stream(b"q 1 0 0 1 0 20 cm /X Do Q /X Do", b"/Type /XObject /Subtype /Form /BBox [0 -5 100 40] /Resources << /XObject << /X @form >> >>")
        data = resourced(b"/XObject << /N @nested >>", b"q 1 0 0 1 20 280 cm /N Do Q q 1 0 0 1 20 200 cm /N Do Q", dict(form=form, nested=nested))
        out = self.redact(data, (20, 32, 36, 12))
        text = "".join(c for c, *_ in sorted(letters(out), key=lambda c: (c[2], c[1])))
        self.assertEqual(text.replace(" ", ""), "text" + 3 * "reusedtext")
        out = self.redact(data, (20, 32, 36, 12), (20, 52, 36, 12), (20, 112, 36, 12), (20, 132, 36, 12))
        self.assertEqual("".join(c for c, *_ in letters(out)).replace(" ", ""), 4 * "text")
        self.gone(out, b"reused")

    def test_words_of_type_3_and_of_two_bytes(self):
        kinds = dict(
            glyph=core.stream(b"600 0 0 0 500 500 d1 0 0 500 500 re f"),
            type3=b"<< /Type /Font /Subtype /Type3 /FontBBox [0 0 600 600] /FontMatrix [.001 0 0 .001 0 0] /CharProcs << /a @glyph /b @glyph >>"
                  b" /Encoding << /Type /Encoding /Differences [97 /a /b] >> /FirstChar 97 /LastChar 98 /Widths [600 600] /Resources << >> >>",
            wide=b"<< /Type /Font /Subtype /Type0 /BaseFont /Heisei /Encoding /UniJIS-UCS2-H /DescendantFonts [@cid] >>",
            cid=b"<< /Type /Font /Subtype /CIDFontType0 /BaseFont /Heisei /CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 2 >> /DW 1000 /FontDescriptor @about >>",
            about=b"<< /Type /FontDescriptor /FontName /Heisei /Flags 4 /FontBBox [0 -200 1000 900] /ItalicAngle 0 /Ascent 880 /Descent -120 /CapHeight 700 /StemV 80 >>")
        data = resourced(b"/Font << /T @type3 /W @wide >>", b"BT /T 20 Tf 20 280 Td (abba) Tj ET BT /W 20 Tf 20 240 Td <6771 4EAC 90FD> Tj ET", kinds)
        out = self.redact(data, (32, 45, 24, 16), (40, 82, 20, 22), check=False)
        self.assertIn("[<61>-1200 <61>] TJ", program(out))
        self.assertIn("[<6771>-1000 <90FD>] TJ", program(out))

    def test_what_is_said_in_place_of_the_text(self):
        data = resourced(b"/Properties << /P << /MCID 1 /ActualText (Ann Smith again) >> >>",
                         b"/Span << /MCID 0 /ActualText (Ann Smith) /Alt (a name) /E (expanded) >> BDC BT /F 10 Tf 20 300 Td (Ann Smith) Tj ET EMC "
                         b"/Span /P BDC BT /F 10 Tf 20 280 Td (Ann Smith) Tj ET EMC /Span << /MCID 2 /ActualText (else) >> BDC BT /F 10 Tf 20 200 Td (other) Tj ET EMC % Ann Smith\n",
                         dict(tree=b"<< /Type /StructTreeRoot /K @above /ParentTree << /Nums [0 [@one @two @three]] >> /ParentTreeNextKey 1 >>",
                              above=b"<< /Type /StructElem /S /P /P @tree /K [@one @two @three] /Alt (all of Ann Smith) /T (Ann Smith) /Lang (en) >>",
                              one=b"<< /Type /StructElem /S /Span /P @above /Pg @page /K 0 /ActualText (Ann Smith) >>",
                              two=b"<< /Type /StructElem /S /Span /P @above /Pg @page /K 1 /E (Ann Smith) >>",
                              three=b"<< /Type /StructElem /S /Span /P @above /Pg @page /K 2 /ActualText (else) >>"),
                         entries=b"/StructParents 0 /Tabs /S", catalog=b"/StructTreeRoot @tree /MarkInfo << /Marked true >> /Lang (en)", modern=True)
        out = self.redact(data, (15, 25, 100, 40))
        self.gone(out, b"Ann Smith", b"a name", b"expanded")
        everything = b"\n".join(strings(out))
        self.assertEqual(everything.count(b"(else)"), 2)
        self.assertEqual(everything.count(b"/Lang"), 2)
        self.assertRegex(program(out), r"/MCID 0 *>> BDC")

    def test_words_are_found_wherever_they_are(self):
        data = atlas(title=b"Ann, ann\\100example.org, ")
        out = self.edit(data, dict(Do="redact", Text="ann", Most=8, Comment=dict(Kind="Redaction", Fill="none")))
        self.assertTrue(all("nn" not in t.replace("nnn", "") for t in Facts(out).pages()), Facts(out).pages())
        out = self.edit(data, dict(Do="redact", Text="Ann", By=1, Pages=[2, 3], Most=2))
        self.assertEqual(["Ann" in t for t in Facts(out).pages()], [True, False, False, True])
        out = self.edit(data, dict(Do="redact", Name="EmailAddress", Most=4))
        self.assertFalse(any("@" in t or "example" in t for t in Facts(out).pages()))
        self.assertTrue(all("page" in t for t in Facts(out).pages()))
        # A word that is not there makes no step.
        self.edit(data, dict(Do="redact", Text="nowhere"))
        self.assertFalse(self.report[0]["Changed"])

    def test_patterns_of_what_is_private(self):
        lines = dict(EmailAddress=["ann.smith+news@mail.example.org", "ANN@EXAMPLE.COM"], Iban=["DE89 3704 0044 0532 0130 00", "GB82WEST12345698765432"],
                     CreditCard=["4111 1111 1111 1111", "5500-0000-0000-0004"], SocialSecurityNumber=["219-09-9999"], Date=["24.12.2026", "2026-12-24", "12/24/2026"],
                     PhoneNumber=["+49 30 1234567", "(555) 010-9999", "030 / 123 45 67"])
        shown = [text for texts in lines.values() for text in texts] + ["Invoice 12345", "1,234.56", "page 3 of 12"]
        data = sheet(content=b"BT /F 6 Tf 12 TL 10 300 Td " + b" ".join(
            b"(%d: %s!) Tj T*" % (i, re.sub(rb"[()@]", lambda m: b"\\%03o" % m[0][0], text.encode())) for i, text in enumerate(shown)) + b" ET")

        def read(file):
            rows = {}
            for letter, x, y in letters(file):
                rows[y] = rows.get(y, "") + letter
            return [" ".join(row.split(": ", 1)[1].split()) for _, row in sorted(rows.items())]
        self.assertEqual(read(data), [text + "!" for text in shown])
        for name, texts in lines.items():
            with self.subTest(name=name):
                out = self.edit(data, dict(Do="redact", Name=name, Most=len(texts), Comment=dict(Kind="Redaction", Fill="none")))
                self.assertEqual(read(out), ["!" if text in texts else text + "!" for text in shown])


def corners(text):
    """The points of the paths in a program, as far as its operators stand in the space of the page."""
    for numbers, operator in re.findall(r"((?:-?[\d.]+ )+)(m|l|c|re)\b", text):
        values = [float(v) for v in numbers.split()]
        if operator == "re":
            x, y, w, h = values
            values = [x, y, x + w, y, x + w, y + h, x, y + h]
        yield from zip(values[::2], values[1::2])


class TestRedactedDrawings(Redacting):
    AREA = (60, 60, 50, 40)  # Between 60 and 110 across and between 240 and 280 from below.
    EDGE = 24  # A line that begins elsewhere is smoothed a little differently.

    def inside(self, out, area=AREA):
        x, y, w, h = area
        return [(a, b) for a, b in corners(program(out)) if x + .1 < a < x + w - .1 and y + .1 < 340 - b < y + h - .1]

    def test_surfaces_are_cut_along_the_area(self):
        shapes = dict(
            box=b"20 220 100 80 re f", outline=b"20 230 m 150 230 l 100 300 l 40 290 l h f", curve=b"30 230 m 60 330 130 330 140 230 c f",
            hole=b"20 220 120 90 re 50 235 80 50 re 70 245 20 20 re f*", wound=b"20 220 120 90 re 130 235 m 50 235 l 50 285 l 130 285 l h 70 245 20 20 re f",
            within=b"70 250 20 20 re f 20 200 30 30 re f", star=b"85 320 m 45 200 l 150 275 l 20 275 l 125 200 l h f", ring=b"85 320 m 45 200 l 150 275 l 20 275 l 125 200 l h f*",
            both=b"2 w 1 0 0 RG 20 220 100 80 re B", open=b"20 230 m 150 230 l 100 300 l 40 290 l f")
        for name, shape in shapes.items():
            for turned in (False, True):
                with self.subTest(name=name, turned=turned):
                    # Shapes in a space of their own are cut in it.
                    before = b"0.866 0.5 -0.5 0.866 0 0 cm 0.866 -0.5 0.5 0.866 0 0 cm " if turned else b""
                    data = sheet(content=b"0.2 0.4 0.8 rg " + before + shape)
                    out = self.redact(data, self.AREA, tolerance=self.EDGE)
                    self.assertEqual(self.inside(out), [])

    def test_areas_that_overlap_or_touch(self):
        data = sheet(content=b"0.9 0.9 0.6 rg 0 0 240 340 re f 0 0.4 0.8 rg 30 180 120 120 re f 1 0 0 RG 3 w 20 190 m 170 290 l S")
        for areas in ([(60, 60, 30, 30), (80, 75, 40, 30)], [(60, 60, 30, 30), (90, 60, 30, 30)], [(60, 60, 30, 30), (90, 70, 30, 50), (75, 90, 15, 30)],
                      [(60, 60, 60, 60), (70, 70, 20, 20)], [(60, 60, 30, 30), (60, 60, 30, 30)], [(60, 60, 30, 30), (59.99, 89.99, 30, 30)]):
            with self.subTest(areas=areas):
                self.redact(data, *areas, around=.8, tolerance=self.EDGE)

    def test_lines_end_at_the_area(self):
        for name, line in dict(straight=b"2 w 20 250 m 200 270 l S", dashed=b"2 w [7 3 1 3] 2 d 20 250 m 200 270 l S", thick=b"16 w 20 236 m 200 236 l S",
                               round=b"9 w 1 J 1 j 20 250 m 90 260 l 200 200 l S", curve=b"3 w [5 2] 0 d 20 220 m 80 295 90 295 150 220 c S", closed=b"3 w 30 230 60 30 re S",
                               hidden=b"q 0 0 20 20 re W n 5 w 20 250 m 200 270 l S Q 2 w 20 260 m 200 260 l S", thin=b"0 w 20 250 m 200 270 l S").items():
            with self.subTest(name=name):
                data = sheet(content=b"0.1 0.5 0.2 RG " + line)
                out = self.redact(data, self.AREA, tolerance=self.EDGE)
                if name not in ("thick", "round"):
                    self.assertEqual([p for p in self.inside(out, (62, 62, 46, 36))], [])

    def test_shapes_that_others_show_through(self):
        # The outline of something can be told from what is painted through it.
        data = sheet(content=b"q 85 320 m 45 200 l 150 275 l 20 275 l 125 200 l h W n 1 0 0 rg 0 0 240 340 re f 0 0 1 RG 4 w 0 200 m 240 330 l S Q")
        out = self.redact(data, self.AREA, tolerance=self.EDGE, around=.8)
        self.assertEqual(self.inside(out, (62, 62, 46, 36)), [])
        data = sheet(content=b"q 70 250 20 20 re 75 245 m 100 245 l 90 275 l h W n 1 0 0 rg 0 0 240 340 re f Q 0 0 1 rg 20 100 20 20 re f")
        self.redact(data, self.AREA, tolerance=self.EDGE)

    def test_shapes_with_patterns(self):
        cell = core.stream(b"0 0.6 0 rg 0 0 5 5 re f BT /F 4 Tf 5 5 Td (xy) Tj ET",
                           b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Font << /F @font >> >>")
        data = resourced(b"/Pattern << /P @cell /S << /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 0 150 0] /Extend [true true]"
                         b" /Function << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 0 0] /C1 [0 0 1] >> >> >> >>",
                         b"/Pattern cs /P scn 20 220 100 80 re f /S scn 20 150 160 50 re f", dict(cell=cell))
        out = self.redact(data, self.AREA, (40, 145, 30, 60))
        self.assertEqual(self.inside(out), [])

    def test_shadings_leave_the_area(self):
        def mesh(kind, entries, points):
            return core.stream(points, b"/ShadingType %d /ColorSpace /DeviceRGB /BitsPerCoordinate 8 /BitsPerComponent 8 /Decode [0 255 80 335 0 1 0 1 0 1] %s" % (kind, entries))

        def point(x, y, *color):
            return bytes([x, y - 80, *color])
        grid = [point(20 + 20 * i, 220 + 20 * j, 40 * i, 255 - 50 * j, 90) for j in range(5) for i in range(6)]
        free = b"".join(b"\0" + p for a in range(4) for b in range(5) for p in (grid[6 * a + b], grid[6 * a + b + 1], grid[6 * a + b + 6]))
        edge = [(20, 220), (20, 245), (20, 270), (20, 300), (55, 310), (90, 310), (130, 300), (130, 270), (130, 245), (130, 220), (90, 210), (55, 210)]
        coons = b"\0" + bytes(v for x, y in edge for v in (x, y - 80)) + bytes([255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 0])
        kinds = {
            "axial": b"<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 0 150 0] /Extend [true true] /Function @ramp >>",
            "radial": b"<< /ShadingType 3 /ColorSpace /DeviceRGB /Coords [80 260 0 80 260 70] /Function @ramp >>",
            "free": mesh(4, b"/BitsPerFlag 8", free), "lattice": mesh(5, b"/VerticesPerRow 6", b"".join(grid)), "coons": mesh(6, b"/BitsPerFlag 8", coons)}
        for name, shading in kinds.items():
            for named, used in ((b"/Shading << /S @shading >>", b"q 10 200 150 120 re W n /S sh Q"), (b"/Pattern << /P @pattern >>", b"/Pattern cs /P scn 10 200 150 120 re f")):
                with self.subTest(name=name, used=used):
                    data = resourced(named, used, dict(shading=shading, ramp=b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 0 0] /C1 [0 0 1] >>",
                                                       pattern=b"<< /PatternType 2 /Shading @shading >>"))
                    out = self.redact(data, self.AREA, tolerance=1)
                    if name in ("free", "lattice"):
                        # Each triangle has a flag, two bytes for its place and three for its color.
                        points = max((s for s in strings(out) if len(s) % 18 == 0 and not s.startswith(b"<<")), key=len)
                        triangles = [[(points[i + 1], points[i + 2] + 80) for i in range(at, at + 18, 6)] for at in range(0, len(points), 18)]
                        self.assertFalse([t for t in triangles if all(60 <= x <= 110 and 240 <= y <= 280 for x, y in t)])
                        # Of the first one only a half of each cell is there.
                        self.assertEqual(len(triangles), dict(free=16, lattice=32)[name])

    def test_what_is_shown_through_a_mask(self):
        group = b"/Type /XObject /Subtype /Form /BBox [0 0 240 340] /Group << /S /Transparency /CS /DeviceGray >> /Resources << /Font << /F @font >> >>"
        data = resourced(b"/ExtGState << /M << /SMask << /Type /Mask /S /Luminosity /G @mask >> >> >> /XObject << /X @mask >>",
                         b"/M gs 1 0 0 rg 0 0 240 340 re f",
                         dict(mask=core.stream(b"1 g BT /F 24 Tf 20 250 Td (SECRET) Tj ET 20 200 60 20 re f", group)))
        out = self.redact(data, (15, 65, 110, 30))
        self.gone(out, b"SECRET", b"SEC")
        out = self.redact(data, (48, 65, 29, 30), around=1)
        self.gone(out, b"SECRET", b"CR")


def pictures():
    """Pictures of 120 by 120 pixels in all forms of storage: a name, the picture, and how much may change around an area."""
    raw = [("gray", GRAY.tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8"), ("colors", RGB.tobytes(), b"/ColorSpace /DeviceRGB /BitsPerComponent 8"),
           ("inks", numpy.array(photo("CMYK")).tobytes(), b"/ColorSpace /DeviceCMYK /BitsPerComponent 8"),
           ("one bit", packed(STRIPES, 1), b"/ColorSpace /DeviceGray /BitsPerComponent 1"), ("one bit turned", packed(STRIPES, 1), b"/ColorSpace /DeviceGray /BitsPerComponent 1 /Decode [1 0]"),
           ("two bits", packed(GRAY >> 6, 2), b"/ColorSpace /DeviceGray /BitsPerComponent 2"), ("four bits", packed(RGB >> 4, 4), b"/ColorSpace /DeviceRGB /BitsPerComponent 4"),
           ("sixteen bits", packed(GRAY.astype(int) * 257, 16), b"/ColorSpace /DeviceGray /BitsPerComponent 16"),
           ("table", packed(COLUMN // 9 % 4, 4), b"/ColorSpace [/Indexed /DeviceRGB 3 <FF0000 FFFFFF 008000 0000FF>] /BitsPerComponent 4"),
           ("table without white", packed(COLUMN // 9 % 4, 4), b"/ColorSpace [/Indexed /DeviceRGB 3 <FF0000 808080 008000 0000FF>] /BitsPerComponent 4"),
           ("stencil", packed(STRIPES, 1), b"/ImageMask true /BitsPerComponent 1"), ("stencil turned", packed(STRIPES, 1), b"/ImageMask true /BitsPerComponent 1 /Decode [1 0]"),
           ("gold", GRAY.tobytes(), b"/ColorSpace [/Separation /Gold /DeviceRGB << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 1 1] /C1 [.8 .6 .1] >>] /BitsPerComponent 8"),
           ("color key", RGB.tobytes(), b"/ColorSpace /DeviceRGB /BitsPerComponent 8 /Mask [0 60 0 60 0 60]")]
    for name, data, entries in raw:
        yield name, picture(N, N, data, entries), 0
    lines = b"".join(b"\2" + ((GRAY[y].astype(int) - (GRAY[y - 1].astype(int) if y else 0)) % 256).astype(numpy.uint8).tobytes() for y in range(N))
    yield "predicted", picture(N, N, zlib.compress(lines), b"/ColorSpace /DeviceGray /BitsPerComponent 8 /DecodeParms [null << /Predictor 15 /Columns 120 >>]", b"/FlateDecode"), 0
    black = Image.fromarray((STRIPES * 255).astype(numpy.uint8)).convert("1")
    yield "fax 4", picture(N, N, fax(black, "group4"), b"/ColorSpace /DeviceGray /BitsPerComponent 1 /DecodeParms [null << /K -1 /Columns 120 >>]", b"/CCITTFaxDecode"), 0
    yield "fax 3", picture(N, N, fax(black, "group3"), b"/ColorSpace /DeviceGray /BitsPerComponent 1 /DecodeParms [null << /K 0 /EndOfLine true /Columns 120 >>]", b"/CCITTFaxDecode"), 0
    for name, mode, options in (("jpeg gray", "L", {}), ("jpeg", "RGB", dict(subsampling=0)), ("jpeg halved", "RGB", dict(subsampling=2)), ("jpeg wide", "RGB", dict(subsampling=1)),
                                ("jpeg in passes", "RGB", dict(progressive=True)), ("jpeg inks", "CMYK", {})):
        space = dict(L=b"/DeviceGray", RGB=b"/DeviceRGB", CMYK=b"/DeviceCMYK")[mode]
        yield name, picture(N, N, saved(photo(mode), "JPEG", quality=85, **options), b"/BitsPerComponent 8 /ColorSpace " + space, b"/DCTDecode"), 12
    see = photo().convert("RGBA")
    see.putalpha(Image.fromarray((ROW * 2).astype(numpy.uint8)))
    yield "jpeg 2000", picture(N, N, saved(photo(), "JPEG2000"), b"", b"/JPXDecode"), 0
    yield "jpeg 2000 with losses", picture(N, N, saved(photo(), "JPEG2000", irreversible=True, quality_mode="rates", quality_layers=[8]), b"/ColorSpace /DeviceRGB", b"/JPXDecode"), 2
    yield "jpeg 2000 with opacity", picture(N, N, saved(see, "JPEG2000"), b"/SMaskInData 1", b"/JPXDecode"), 3


class TestRedactedPictures(Redacting):
    AREA = (70.3, 150.2, 41, 33.5)

    def colors(self, out, name=None):
        """The pixels of a picture as they are stored."""
        with pymupdf.open(stream=out) as file:
            found = {i[7]: i[0] for i in file[0].get_images()}
            pix = pymupdf.Pixmap(file, found[name] if name else next(iter(found.values())))
            return numpy.frombuffer(pix.samples, numpy.uint8).reshape(pix.height, pix.width, pix.n).astype(int)

    def test_every_kind_of_picture(self):
        for name, image, near in pictures():
            with self.subTest(name=name):
                # The picture has a pixel to a point and a frame of its color where it is transparent.
                data = pictured(image)
                out = self.redact(data, self.AREA, around=1.1, tolerance=near)
                self.assertNotIn(b"/ASCIIHexDecode", out)
                if name.startswith("stencil"):
                    continue
                # The tool that reads the picture multiplies the colors of this one by their opacity.
                before, after = RGB.astype(int) if "opacity" in name else self.colors(data), self.colors(out)
                # At the border of an area a block of a photo gets the color of what is around it, and is not shown there.
                block = after[32:64, 32:64, :3] if near == 12 else after[31:63, 31:71, :3]
                if name not in ("table without white", "gold", "inks", "jpeg inks"):
                    self.assertGreaterEqual(block.min(), 250 if near else 255)
                # What the picture shows in the areas is one color, and everything beside of them is as it was.
                self.assertLessEqual((block.max((0, 1)) - block.min((0, 1))).max(), 2)
                rest = numpy.ones((N, N), bool)
                rest[(slice(16, 80), slice(16, 80)) if name.startswith("jpeg") and near == 12 else (slice(30, 64), slice(30, 72))] = False
                self.assertLessEqual((numpy.abs(before[:, :, :3] - after[:, :, :3]).max(2) * rest).max(), 1 if "2000" in name else 0)

    def test_pictures_within_a_program(self):
        def inline(entries, data):
            return b"q 120 0 0 120 40 100 cm BI " + entries + b" ID " + hexed(data) + b"\nEI Q"
        kinds = dict(gray=(b"/W 120 /H 120 /CS /G /BPC 8 /F /AHx", GRAY.tobytes()), colors=(b"/W 120 /H 120 /CS /RGB /BPC 8 /F [/AHx /Fl]", zlib.compress(RGB.tobytes())),
                     stencil=(b"/W 120 /H 120 /IM true /D [1 0] /F /AHx", packed(STRIPES, 1)),
                     table=(b"/W 120 /H 120 /CS [/I /RGB 3 <FF0000FFFFFF0080000000FF>] /BPC 4 /F /AHx", packed(COLUMN // 9 % 4, 4)),
                     photo=(b"/W 120 /H 120 /CS /RGB /BPC 8 /F [/AHx /DCT]", saved(photo(), "JPEG", quality=85)),
                     named=(b"/W 120 /H 120 /CS /Own /BPC 8 /F /AHx", GRAY.tobytes()))
        for name, (entries, data) in kinds.items():
            with self.subTest(name=name):
                source = resourced(b"/ColorSpace << /Own [/Separation /Gold /DeviceRGB << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 1 1] /C1 [.8 .6 .1] >>] >>",
                                   b"0 0.5 0 rg " + inline(entries, data) + b" BT /F 10 Tf 20 300 Td (after) Tj ET")
                out = self.redact(source, self.AREA, around=1.1, tolerance=12 if name == "photo" else 0)
                self.assertNotIn(b" ID ", b"".join(strings(out)))
                self.assertEqual("".join(c for c, *_ in letters(out)), "after")

    def test_a_scan_stays_small(self):
        # The sample of T.88, a frame of two pixels.
        frame = jbig.page(54, 44) + jbig.segment(4, 39, jbig.region(54, 44) + bytes.fromhex("08 03ff fdff 02fe fefe 04 ee ed 87 fb cb 2b ff ac"))
        data = pictured(picture(54, 44, frame, b"/ColorSpace /DeviceGray /BitsPerComponent 1", b"/JBIG2Decode"), b"q 54 0 0 44 40 100 cm /Im Do Q")
        out = self.redact(data, (30, 200, 30, 50), around=1.1)
        self.assertIn(b"/JBIG2Decode", out)
        after = self.colors(out)[:, :, 0]
        self.assertTrue((after[4:, :20] == 255).all())
        self.assertTrue((after[4:42, 52:] == 0).all())

    def test_photos_keep_their_other_blocks(self):
        for name, options in (("full", dict(subsampling=0)), ("halved", dict(subsampling=2)), ("in passes", dict(subsampling=2, progressive=True))):
            with self.subTest(name=name):
                file = saved(photo(), "JPEG", quality=80, **options)
                out = self.redact(pictured(picture(N, N, file, b"/ColorSpace /DeviceRGB /BitsPerComponent 8", b"/DCTDecode")), self.AREA, around=1.1, tolerance=16)
                with pymupdf.open(stream=out) as document:
                    stored = document.xref_stream_raw(document[0].get_images()[0][0])
                before, after = (Image.open(BytesIO(b)) for b in (file, stored))
                self.assertEqual(before.quantization, after.quantization)
                self.assertEqual(before.layer, after.layer)
                self.assertLess(len(stored), len(file))
                before, after = (numpy.array(i.convert("YCbCr")).astype(int) for i in (before, after))
                size = 8 if name == "full" else 16
                touched = numpy.zeros((N, N), bool)
                # A block that shares its colors with a neighbour is smoothed into it by the decoder.
                for y in range(30 // size * size, 64, size):
                    for x in range(30 // size * size, 72, size):
                        touched[max(0, y - (size == 16)):y + size + (size == 16), max(0, x - (size == 16)):x + size + (size == 16)] = True
                self.assertEqual((numpy.abs(before - after).max(2) * ~touched).max(), 0)

    def test_masks_lose_their_areas_too(self):
        # The outline of something shows in a mask as well.
        soft = picture(60, 60, (COLUMN[:60, :60] * 4).astype(numpy.uint8).tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        hard = picture(240, 240, packed(numpy.kron(STRIPES, numpy.ones((2, 2), int)), 1), b"/ImageMask true /BitsPerComponent 1")
        for name, entry, mask in (("soft", b" /SMask @mask", soft), ("hard", b" /Mask @mask", hard)):
            for stored in ("raw", "jpeg"):
                with self.subTest(name=name, stored=stored):
                    space = b"/ColorSpace /DeviceRGB /BitsPerComponent 8" + entry
                    image = picture(N, N, RGB.tobytes(), space) if stored == "raw" else picture(N, N, saved(photo(), "JPEG", quality=85), space, b"/DCTDecode")
                    data = pictured(image, more=dict(mask=mask))
                    out = self.redact(data, self.AREA, around=2.2 if name == "soft" else 1.1, tolerance=12 if stored == "jpeg" else 0)
                    with pymupdf.open(stream=out) as file:
                        number = file[0].get_images()[0][0]
                        other = pymupdf.Pixmap(file, int(file.xref_get_key(number, "SMask" if name == "soft" else "Mask")[1].split()[0]))
                        shown = numpy.frombuffer(other.samples, numpy.uint8).reshape(other.height, other.width, -1)[:, :, 0]
                    part = shown[16:31, 16:35] if name == "soft" else shown[62:126, 62:142]
                    self.assertEqual(part.max() - part.min(), 0)

    def test_pictures_wherever_they_are_drawn(self):
        image = picture(N, N, GRAY.tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        for name, content, area in (("turned", b"q 80 60 -60 80 100 100 cm /Im Do Q", (80, 180, 41, 33.5)), ("mirrored", b"q -120 0 0 -120 160 220 cm /Im Do Q", self.AREA),
                                    ("skewed", b"q 120 30 40 100 30 100 cm /Im Do Q", (80, 150, 41, 33.5))):
            with self.subTest(name=name):
                self.redact(pictured(image, content), area, around=1.5)
        for turn in (90, 180, 270):
            with self.subTest(turn=turn):
                self.redact(pictured(image, b"q 120 0 0 120 60 100 cm /Im Do Q", rotation=turn), (95.3, 155.2, 41, 33.5), around=1.1)
        self.redact(pictured(image, b"q 60 0 0 60 20 50 cm /Im Do Q", unit=2), self.AREA, around=1.1)
        self.redact(pictured(image, b"q 120 0 0 120 140 -100 cm /Im Do Q", box=(100, -200, 240, 340)), self.AREA, around=1.1)
        # A picture that lies completely below an area is taken away, and one with large pixels keeps those at the border.
        self.assertNotIn(b"/Image", b"".join(strings(self.redact(pictured(image), (35, 115, 130, 130)))))
        large = pictured(picture(12, 12, GRAY[::10, ::10].tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8"))
        stays = self.colors(self.redact(large, self.AREA)) == self.colors(large)
        self.assertEqual([(int(x), int(y)) for y, x in zip(*numpy.nonzero(~stays.all(2)))], [(x, y) for y in (4, 5) for x in (4, 5, 6)])

    def test_a_picture_that_is_used_elsewhere_stays_there(self):
        image = picture(N, N, GRAY.tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        twice = b"q 60 0 0 60 40 100 cm /Im Do Q q 60 0 0 60 140 100 cm /Im Do Q"
        out = self.redact(pictured(image, twice), (50, 200, 30, 20), around=1.1)
        with pymupdf.open(stream=out) as file:
            self.assertEqual(len(file[0].get_images()), 2)
        look = core.stream(b"q 20 0 0 20 0 0 cm /Im Do Q", b"/Type /XObject /Subtype /Form /BBox [0 0 20 20] /Resources << /XObject << /Im @image >> >>")
        stamp = b"<< /Type /Annot /Subtype /Stamp /Rect [200 300 220 320] /F 4 /AP << /N @look >> >>"
        out = self.redact(pictured(image, more=dict(look=look, stamp=stamp), entries=b"/Annots [@stamp]"), self.AREA, around=1.1)
        with pymupdf.open(stream=out) as file:
            sizes = [numpy.frombuffer(pymupdf.Pixmap(file, x).samples, numpy.uint8).tobytes() for x in range(1, file.xref_length()) if file.xref_get_key(x, "Subtype")[1] == "/Image"]
        self.assertEqual(len(sizes), 2)
        self.assertIn(GRAY.tobytes(), sizes)

    def test_other_versions_of_a_picture_go(self):
        # Some would still show everything.
        other = picture(N, N, GRAY.tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        image = picture(N, N, RGB.tobytes(), b"/ColorSpace /DeviceRGB /BitsPerComponent 8 /Alternates [<< /Image @other /DefaultForPrinting true >>] /Metadata @about")
        about = core.stream(b"<x>Seen on this picture</x>", b"/Type /Metadata /Subtype /XML")
        thumb = picture(N, N, GRAY.tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        out = self.redact(pictured(image, more=dict(other=other, about=about, thumb=thumb), entries=b"/Thumb @thumb /LastModified (D:20250101) /PieceInfo << /Own << /LastModified (D:20250101) /Private (Seen) >> >>"),
                          self.AREA, around=1.1)
        self.gone(out, b"Seen")
        with pymupdf.open(stream=out) as file:
            self.assertEqual([x for x in range(1, file.xref_length()) if file.xref_get_key(x, "Width")[1] == "120"], [file[0].get_images()[0][0]])

    def test_what_cannot_be_read_is_taken_away(self):
        broken = picture(N, N, b"no picture at all", b"/ColorSpace /DeviceGray /BitsPerComponent 8", b"/JPXDecode")
        data = pictured(broken, SHOWN + b" BT /F 10 Tf 20 300 Td (after) Tj ET")
        out = self.redact(data, self.AREA, check=False)
        self.gone(out, b"no picture at all", b"/Image")
        self.assertEqual("".join(c for c, *_ in letters(out)), "after")
        # Far away from the areas nothing happens to it.
        self.assertIn(b"/JPXDecode", self.redact(data, (20, 30, 60, 12)))


def mark(*areas, **look):
    return dict(Kind="Redaction", Areas=[list(a) for a in areas], **look)


class TestRedactionMarks(Redacting):
    TEXT = b"BT /F 10 Tf 14 TL 20 300 Td (first line of it) Tj T* (second line of it) Tj T* (third line of it) Tj ET"

    def shows(self, data, *points, page=1):
        """The colors of points of the page as it is shown."""
        with pymupdf.open(stream=data) as file:
            shown = file[page - 1].get_pixmap(matrix=pymupdf.Matrix(4, 4), colorspace=pymupdf.csRGB, alpha=False)
        for x, y, color in points:
            for value, wanted in zip(shown.pixel(int(x * 4), int(y * 4)), bytes.fromhex(color)):
                self.assertAlmostEqual(value, wanted, delta=2)

    def test_marks_are_applied(self):
        data = sheet(content=self.TEXT)
        steps = [dict(Do="comment", At=1, Several=[mark((20, 31, 36, 12)), mark((20, 45, 42, 12), Fill="ff8800")]), dict(Do="mark", Text="third", Comment=mark(Fill="none"))]
        pending = self.edit(data, *steps, expected=[PENDING])
        self.assertEqual("".join(c for c, *_ in letters(pending) if c != " "), "firstlineofitsecondlineofitthirdlineofit")
        for source, before in ((data, steps), (pending, [])):
            out = self.edit(source, *before, dict(Do="apply", Most=3))
            self.gone(out, b"first", b"second", b"third")
            self.assertEqual([c[1:] for c in letters(out) if c[0] == "l"], [(56, 40), (62, 54), (56, 68)])
            self.shows(out, (30, 36, "000000"), (30, 50, "ff8800"), (30, 64, "ffffff"))
            self.assertEqual(self.comments(out), [[]])
            self.assertNotIn(b"/Redact", b"".join(strings(out)))
        # The marks of one page only, and none where there is none.
        two = self.edit(data, *steps, dict(Do="duplicate", Pages=[1], At=2), dict(Do="apply", Pages=[2], Most=3), dict(Do="apply", Pages=[2]), expected=[PENDING])
        self.assertEqual([len(p) for p in self.comments(two)], [3, 0])
        self.assertEqual([len(letters(two, p)) > 40 for p in (0, 1)], [True, False])

    def test_marks_that_another_program_has_made(self):
        look = core.stream(b"0 0 1 rg 20 280 100 40 re f 1 g BT /F 8 Tf 24 296 Td (LOOK) Tj ET",
                           b"/Type /XObject /Subtype /Form /BBox [20 280 120 320] /Matrix [1 0 0 1 -20 -280] /Resources << /Font << /F @font >> >>")
        one = b"<< /Type /Annot /Subtype /Redact /Rect [20 294 56 309] /P @page /F 4 /IC [1 0 0] /RO @look >>"
        # Two areas, of which the first one stands on its side, and a text of its own.
        two = b"<< /Type /Annot /Subtype /Redact /Rect [60 260 200 310] /P @page /F 4 /IC [0 .5 0] /QuadPoints [62 309 98 309 62 295 98 295 20 280 62 280 20 267 62 267] /OverlayText (abc) /DA (/Helv 6 Tf 1 g) >>"
        data = sheet(content=self.TEXT, extra=dict(one=one, two=two, look=look), entries=b"/Annots [@one @two]")
        out = self.edit(data, dict(Do="apply", Most=2))
        text = "".join(c for c, *_ in letters(out) if c != " ")
        self.gone(out, b"first", b"third", b"/OverlayText")
        self.assertEqual("".join(c for c, _, y in letters(out) if c != " " and y == 54), "secondlineofit")
        self.assertIn("LOOK", text)
        self.assertEqual(text.count("abc"), 2)
        # The look of the first one is only seen in its area.
        self.shows(out, (21, 32, "0000ff"), (63, 32, "008000"), (21, 61, "008000"), (40, 25, "ffffff"))

    def test_labels_of_areas(self):
        data = sheet(content=self.TEXT)
        areas = (20, 100, 60, 20), (100, 100, 100, 60)
        out = self.edit(data, dict(Do="redact", At=1, Comment=mark(*areas, Overlay="gone", Fill="000000")))
        placed = [c for c in letters(out) if c[2] > 90]
        self.assertEqual("".join(c for c, *_ in placed), "gonegone")
        # White, as large as the area allows and in the middle of its height.
        with pymupdf.open(stream=out) as file:
            sizes = [(round(s["size"], 1), s["color"], s["bbox"]) for b in file[0].get_text("dict")["blocks"] for line in b["lines"] for s in line["spans"] if s["bbox"][1] > 90]
        self.assertEqual([c for _, c, _ in sizes], [0xffffff] * 2)
        for (size, _, box), (x, y, w, h) in zip(sizes, areas):
            self.assertGreater(size, 10)
            self.assertTrue(x - 1 <= box[0] and box[2] <= x + w + 1, (box, x, w))
            self.assertAlmostEqual((box[1] + box[3]) / 2, y + h / 2, delta=3)
        out = self.edit(data, dict(Do="redact", At=1, Comment=mark((20, 100, 100, 40), Overlay="(b) (6)", Repeat=True, Format=dict(Font="Helvetica", Size=8, Color=0xff0000), Fill="dddddd")))
        self.assertGreater("".join(c for c, *_ in letters(out)).count("(b) (6)"), 8)
        self.assertEqual([c for c in letters(out) if c[2] > 90 and not (20 <= c[1] <= 121 and 100 <= c[2] <= 148)], [])

    def test_notes_links_and_fields_go(self):
        form = b"/AcroForm << /Fields [@field @other] /DA (/F 10 Tf 0 g) /DR << /Font << /F @font >> >> >>"
        notes = dict(
            link=b"<< /Type /Annot /Subtype /Link /Rect [20 290 60 310] /P @page /A << /S /URI /URI (http://example.org/link) >> >>",
            far=b"<< /Type /Annot /Subtype /Link /Rect [20 100 60 110] /P @page /A << /S /URI /URI (http://example.org/far) >> >>",
            note=b"<< /Type /Annot /Subtype /Text /Rect [50 295 70 315] /P @page /F 132 /Contents (a locked remark) /T (Ann) /NM (n1) /Popup @popup >>",
            popup=b"<< /Type /Annot /Subtype /Popup /Rect [150 200 200 250] /P @page /Parent @note >>",
            answer=b"<< /Type /Annot /Subtype /Text /Rect [50 100 70 120] /P @page /F 30 /Contents (an answer) /T (Bob) /NM (n2) /IRT @note >>",
            beside=b"<< /Type /Annot /Subtype /Text /Rect [150 295 170 315] /P @page /F 4 /Contents (beside) /T (Ann) /NM (n3) >>",
            field=b"<< /Type /Annot /Subtype /Widget /FT /Tx /T (hit) /TU (hit) /V (typed text) /Rect [30 292 120 306] /P @page /F 4 /DA (/F 10 Tf 0 g) /AP << /N @look >> >>",
            other=b"<< /Type /Annot /Subtype /Widget /FT /Tx /T (kept) /TU (kept) /V (other text) /Rect [30 60 120 80] /P @page /F 4 /DA (/F 10 Tf 0 g) /AP << /N @shape >> >>",
            look=core.stream(b"BT /F 10 Tf 2 4 Td (typed text) Tj ET", b"/Type /XObject /Subtype /Form /BBox [0 0 90 14] /Resources << /Font << /F @font >> >>"),
            shape=core.stream(b"BT /F 10 Tf 2 4 Td (other text) Tj ET", b"/Type /XObject /Subtype /Form /BBox [0 0 90 14] /Resources << /Font << /F @font >> >>"))
        data = sheet(content=self.TEXT, extra=notes, entries=b"/Annots [@link @far @note @popup @answer @beside @field @other]", catalog=form)
        out = self.edit(data, dict(Do="redact", At=1, Comment=mark((40, 28, 30, 14), Fill="none")))
        self.gone(out, b"example.org/link", b"locked remark", b"an answer", b"typed text", b"(hit)", b"/Popup")
        everything = b"".join(strings(out))
        for kept in (b"example.org/far", b"beside", b"other text", b"(kept)"):
            self.assertIn(kept, everything)
        # What only touches an area stays.
        out = self.edit(data, dict(Do="redact", At=1, Comment=mark((60.5, 26, 80, 3), Fill="none")))
        self.assertIn(b"example.org/link", b"".join(strings(out)))

    def test_a_document_with_tags(self):
        data = atlas(title=b"Ann, ", comments=True)
        out = self.edit(data, dict(Do="redact", Text="third page", Most=1, Comment=mark(Overlay="x")), order=[1, 2, 0, 4])
        # The cover is no content that anybody reads, and the element of the paragraph has the rest of it.
        text = program(out, 2)
        self.assertRegex(text, r"/Artifact BMC\s+q")
        self.assertEqual(Facts(out).tags(), Facts(data).tags())
        out = self.edit(data, dict(Do="redact", At=3, Comment=mark((0, 85, 60, 15))))
        self.assertEqual([t[:2] for t in Facts(out).tags()[3:4]], [["Sect", ["P", 3]]])

    def test_pages_that_are_turned(self):
        for turn in (0, 90, 180, 270):
            for unit in (1, 2):
                with self.subTest(turn=turn, unit=unit):
                    data = sheet(content=b"BT /F 10 Tf 40 100 Td (abcdefghijklmnop) Tj ET 0 0 1 rg 30 150 60 40 re f", rotation=turn, unit=unit)
                    before = letters(data)
                    # The box of the letters from c to f as the page is shown.
                    places = [c for c in before if c[0] in "cdef"]
                    out = self.edit(data, dict(Do="redact", Text="cdef", Most=1, Comment=mark(Fill="00aa00")))
                    after = letters(out)
                    self.assertEqual([c for c in before if c not in after], places)
                    x, y = (sum(c[i] for c in places) / 4 for i in (1, 2))
                    step = [places[1][i] - places[0][i] for i in (1, 2)]
                    # Half a letter on and a little above the line.
                    x, y = x + step[0] / 2 + step[1] * .4, y + step[1] / 2 - step[0] * .4
                    self.shows(out, (x, y, "00aa00"))

    def test_steps_and_files(self):
        data = sheet(content=self.TEXT)
        apply = dict(Do="redact", Text="second", Most=1)
        out = self.edit(data, apply, dict(Do="undo"), dict(Do="same"))
        self.assertEqual("".join(c for c, *_ in letters(out)).count("second"), 1)
        out = self.edit(data, apply, dict(Do="undo"), dict(Do="redo"))
        self.gone(out, b"second")
        # A revision would still have the text in the bytes before it.
        self.edit(data, apply, Revision=True, fail="Only a complete file")
        # Without the step it may be written again.
        self.assertTrue(self.edit(data, dict(Do="rotate", Pages=[1], By=90), apply, dict(Do="undo"), Revision=True).startswith(data))

    def test_who_may_take_content_out(self):
        data = sheet(content=self.TEXT)
        step = dict(Do="redact", Text="second", Most=1)
        locked = encrypted(pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_PERM_ANNOTATE | pymupdf.PDF_PERM_PRINT, data)
        self.edit(locked, step, password="reader", fail="UnauthorizedAccessException")
        out = self.edit(locked, step, password="owner")
        with pymupdf.open(stream=out) as file:
            self.assertTrue(file.authenticate("reader"))
            self.assertNotIn("second", file[0].get_text())
        self.edit(data, dict(Do="redact", At=1, Comment=mark()), fail="ArgumentException")
        self.edit(data, dict(Do="redact", At=2, Comment=mark((1, 1, 5, 5))), fail="ArgumentOutOfRangeException")


if __name__ == "__main__":
    unittest.main()
