"""Words that only the pen separates, and what a pointer selects on a page."""
import json
import math
import os
import subprocess
import unittest

import pymupdf
import test_pdf as core
from test_access_rights import encrypted
from test_document import page
from test_text_areas import words

LINE = os.linesep


def coded(body, letters, extra=b"", modern=False):
    """Text whose character codes stand for other letters."""
    cmap = b" endbfchar 1 beginbfchar ".join(b"<%02x> <%s>" % (ord(code), text.encode("utf-16-be").hex().encode())
                                             for code, text in letters.items())
    return words(body, extra, modern, cmap)


class TestPageText(unittest.TestCase):
    setUp = core.TestImport.setUp

    def ask(self, data, *questions, code=0, password=None):
        self.source.write_bytes(data)
        run = subprocess.run([*core.CHECK, "text-select", self.source, "1", json.dumps(questions)], capture_output=True, text=True,
                             encoding="utf-8", timeout=60, env={**os.environ, "PYTHONUTF8": "1",
                                                                **({"FREESLATE_PDF_PASSWORD": password} if password else {})})
        self.assertEqual(run.returncode, code, run.stderr)
        return json.loads(run.stdout) if code == 0 else run.stderr

    def text(self, *arguments, **more):
        return self.ask(words(*arguments, **more), ["text"])[0]

    def test_a_movement_of_the_pen_separates_words(self):
        for modern in (False, True):
            self.assertEqual(self.text(b"[(Hello) -300 (world,) -100 (AV) 80 (AT)] TJ 20 0 Td (far) Tj", modern=modern), "Hello world,AVAT far")
            # The pen can also be set anew. A space that is there stays the only one.
            self.assertEqual(self.text(b"(one) Tj 21 0 Td (two) Tj 21 0 Td ( three) Tj", modern=modern), "one two three")
            self.assertEqual(self.text(b"(one) Tj 18 0 Td (two) Tj", modern=modern), "onetwo")
        # Characters that all stand apart belong together, and so do letters under a turned or widened matrix.
        self.assertEqual(self.text(b"5 Tc (apart) Tj 0 Tc [(a) -400 (b)] TJ"), "aparta b")
        self.assertEqual(self.text(b"200 Tz [(a) -300 (b) -100 (c)] TJ"), "a bc")
        self.assertEqual(self.text(b".6 .8 -.8 .6 20 20 Tm [(turned) -300 (text)] TJ"), "turned text")
        self.assertEqual(self.text(b"-1 0 0 1 90 50 Tm [(mirror) -300 (text)] TJ"), "mirror text")

    def test_accents_columns_and_scripts_without_spaces(self):
        # An accent goes back over its letter, and the next letter goes on from there.
        self.assertEqual(self.text(b"[(e) 600 (^) (te) ] TJ"), "e^te")
        # From the end of a line back to another column at the same height.
        self.assertEqual(self.text(b"60 0 Td (right) Tj -60 0 Td (left) Tj"), "right left")
        spread = coded(b"[(A) -500 (B) -500 (C) -500 (D)] TJ", {"A": "\u6f22", "B": "\u5b57", "C": "\u304b", "D": "D"})
        self.assertEqual(self.ask(spread, ["text"], ["word", 1], ["word", 4]), ["\u6f22\u5b57\u304b D", "\u5b57", "D"])

    def test_what_replaces_letters_stands_where_they_did(self):
        for modern in (False, True):
            # 14.9.4. At the beginning of a line, and behind a gap.
            self.assertEqual(self.text(b"(First words) Tj 0 -14 Td /Span << /ActualText (I ) >> BDC (1) Tj EMC 9 0 Td (am here) Tj", modern=modern), f"First words{LINE}I am here")
            self.assertEqual(self.text(b"(one) Tj 24 0 Td /Span << /ActualText (two) >> BDC (2) Tj EMC", modern=modern), "one two")
            # A space or a line of its own is enough, and letters that touch stay together.
            self.assertEqual(self.text(b"(one) Tj 24 0 Td /Span << /ActualText ( two) >> BDC (2) Tj EMC", modern=modern), "one two")
            self.assertEqual(self.text(b"(of) Tj /Span << /ActualText (fer) >> BDC (1) Tj EMC (ed) Tj", modern=modern), "offered")

    def test_a_tagged_document_states_its_spaces_itself(self):
        import test_tagged_reading as tagged
        for modern in (False, True):
            data = tagged.simple(b"/P << /MCID 0 >> BDC BT /F 10 Tf 10 50 Td [(Hello) -300 (world)] TJ ET EMC", modern=modern, more={
                3: page(b"/Resources << /Font << /F << /Type /Font /Subtype /Type1 /BaseFont /Courier >> >> >> /StructParents 0")})
            self.source.write_bytes(data)
            for order, expected in ((), 1), (("--logical",), 0):
                run = subprocess.run([*core.CHECK, "search", self.source, "Hello world", *order], capture_output=True, text=True, timeout=60)
                self.assertEqual(len(run.stdout.splitlines()), expected, run.stdout + run.stderr)

    def test_a_pointer_selects_characters_words_and_lines(self):
        data = words(b"(Hello wide, wide) Tj 0 -18 Td (Don't 3.14) Tj", modern=False)
        text = "Hello wide, wide" + LINE + "Don\u2019t 3.14"
        found = self.ask(data, ["text"], ["offset", 10, 38], ["offset", 12.9, 38], ["offset", 13.1, 38], ["offset", 149, 38],
                         ["offset", 0, 0], ["offset", 500, 500], ["is", 12, 38], ["is", 12, 47], ["is", 3, 38],
                         ["word", 12, 38], ["word", 42, 38], ["word", 47, 38], ["word", 72, 38], ["word", 12, 57], ["word", 50, 57],
                         ["line", 12, 38], ["line", 100, 70], ["between", 16, 38, 40, 57], ["between", 40, 57, 16, 38])
        self.assertEqual(found, [text, 0, 0, 1, 16, 0, len(text), True, False, False,
                                 "Hello", " ", "wide", ",", "Don\u2019t", "3.14",
                                 "Hello wide, wide", "Don\u2019t 3.14", *[("ello wide, wide" + LINE + "Don\u2019t")] * 2])
        # Offsets give the same as places.
        first = len("Hello wide, wide" + LINE)
        self.assertEqual(self.ask(data, ["word", 0], ["word", 5], ["word", 7], ["word", first + 4], ["word", len(text)],
                                  ["line", 3], ["line", first], ["line", len(text)], ["word", first - 1]),
                         ["Hello", " ", "wide", "Don\u2019t", "3.14", "Hello wide, wide", "Don\u2019t 3.14", "Don\u2019t 3.14", ""])

    def test_areas_follow_the_lines_and_leave_out_large_gaps(self):
        data = words(b"(Hello) Tj 5 Ts (up) Tj 0 Ts 90 0 Td (far) Tj -90 -18 Td (Next) Tj", modern=False)
        areas = self.ask(data, ["areas", 0, 7], ["areas", 0, 11], ["areas", 1, 1], ["areas", 0, 0], ["drawn", 12, 35, 14, 57],
                         ["cursor", 0], ["cursor", 7], ["cursor", 8], ["cursor", 11])
        self.assertEqual(areas[0], [[10, 28.71, 52, 28.71, 10, 41.57, 52, 41.57]])
        self.assertEqual(areas[1], [areas[0][0], [100, 33.71, 118, 33.71, 100, 41.57, 118, 41.57]])
        self.assertEqual(areas[2:4], [[[16, 33.71, 22, 33.71, 16, 41.57, 22, 41.57]], []])
        self.assertEqual(len(areas[4]), 3)
        self.assertEqual(areas[5], [10, 33.71, 10, 33.71, 10, 41.57, 10, 41.57])
        self.assertEqual(areas[6], [52, 28.71, 52, 28.71, 52, 36.57, 52, 36.57])
        self.assertEqual(areas[7][0], 100)
        self.assertEqual(areas[8][0], 118)

    def test_turned_text_has_turned_areas(self):
        data = words(b"(ABC) Tj", b"/Rotate 90 /UserUnit 2 /CropBox [5 5 110 75]", False)
        self.assertEqual(self.ask(data, ["areas", 1, 1]), [[[102.58, 22, 102.58, 34, 86.86, 22, 86.86, 34]]])
        for degrees in (30, 200):
            c, s = math.cos(math.radians(degrees)), math.sin(math.radians(degrees))
            data = words(b"%.6f %.6f %.6f %.6f 60 45 Tm (some words) Tj" % (c, s, -s, c), modern=False)
            with pymupdf.open(stream=data, filetype="pdf") as ref:
                quad = ref[0].search_for("words", quads=True)[0]
            areas, middle = self.ask(data, ["areas", 5, 5], ["word", (quad.ul.x + quad.lr.x) / 2, (quad.ul.y + quad.lr.y) / 2])
            self.assertEqual(middle, "words")
            left, top, right, end = areas[0][:4]
            # The heights are the ones each program takes from the font. Beginning, end and direction are given by the text.
            self.assertAlmostEqual((right - left) * c - (end - top) * s, 30, places=2)
            self.assertAlmostEqual((right - left) * s + (end - top) * c, 0, places=2)
            for x, y in ((quad.ul.x, quad.ul.y), (quad.ll.x, quad.ll.y)):
                self.assertAlmostEqual((x - left) * c - (y - top) * s, 0, places=2)

    def test_columns_are_read_one_after_the_other(self):
        data = words(b"(Left long) Tj 70 0 Td (Right) Tj -70 -12 Td (ab) Tj 70 0 Td (cd) Tj", modern=False)
        # Drawn line by line, the columns are still told apart by the gap between them.
        self.assertEqual(self.ask(data, ["line", 12, 38], ["line", 85, 38], ["line", 12, 50], ["line", 90, 50]), ["Left long", "Right", "ab", "cd"])
        data = words(b"(Left long) Tj 0 -12 Td (ab) Tj 70 12 Td (Right) Tj 0 -12 Td (cd) Tj", modern=False)
        # Beside a short line a pointer still is in its column.
        self.assertEqual(self.ask(data, ["offset", 50, 50], ["offset", 75, 50], ["between", 40, 38, 12, 80]),
                         [len("Left long" + LINE + "ab"), len("Left long" + LINE + "ab" + LINE + "Right" + LINE), "long" + LINE])

    def test_right_to_left_and_vertical_text(self):
        hebrew = {"A": "\u05d0", "B": "\u05d1", "C": "\u05d2"}
        # Every letter is set to the left of the one before.
        data = coded(b"50 0 Td [(A) 1200 (B) 1200 (C)] TJ", hebrew)
        whole = "\u05d0\u05d1\u05d2"
        self.assertEqual(self.ask(data, ["text"], ["offset", 65, 38], ["offset", 61, 38], ["offset", 49, 38], ["word", 55, 38],
                                  ["areas", 0, 3], ["areas", 0, 1], ["cursor", 0], ["cursor", 3]),
                         [whole, 0, 1, 3, whole, [[48, 33.71, 66, 33.71, 48, 41.57, 66, 41.57]], [[60, 33.71, 66, 33.71, 60, 41.57, 66, 41.57]],
                          [66, 33.71, 66, 33.71, 66, 41.57, 66, 41.57], [48, 33.71, 48, 33.71, 48, 41.57, 48, 41.57]])
        font = {3: page(b"/Resources << /Font << /F 5 0 R >> >>"),
                5: b"<< /Type /Font /Subtype /Type0 /BaseFont /Ming /Encoding /UniJIS-UTF16-V /DescendantFonts [6 0 R] >>",
                6: b"<< /Type /Font /Subtype /CIDFontType0 /BaseFont /Ming /FontDescriptor 7 0 R /CIDSystemInfo "
                   b"<< /Registry (Adobe) /Ordering (Japan1) /Supplement 2 >> >>",
                7: b"<< /Type /FontDescriptor /FontName /Ming /Flags 4 /FontBBox [0 -200 1000 800] /ItalicAngle 0 /Ascent 800 /Descent -200 "
                   b"/CapHeight 700 /StemV 80 >>"}
        data = core.pdf(b"BT /F 10 Tf 40 80 Td <65e5672c8a9e> Tj ET", font)
        text, first, third, areas = self.ask(data, ["text"], ["offset", 40, 11], ["offset", 40, 31], ["areas", 0, 3])
        self.assertEqual((text, first, third), ("\u65e5\u672c\u8a9e", 0, 2))
        # The line goes down, and above it is on the right.
        self.assertEqual(areas, [[45, 10, 45, 40, 35, 10, 35, 40]])

    def test_a_document_can_keep_its_text_and_still_be_marked(self):
        data = encrypted(pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_PERM_ANNOTATE, words(b"(Hello) Tj", modern=False))
        self.assertEqual(len(self.ask(data, ["areas", 0, 5], password="reader")[0]), 1)
        self.assertIn("copying", self.ask(data, ["text"], code=2, password="reader"))
        self.assertEqual(self.ask(data, ["text"], password="owner"), ["Hello"])

    def test_a_page_without_text(self):
        self.assertEqual(self.ask(core.pdf(b"1 1 2 2 re f"), ["text"], ["offset", 1, 1], ["is", 1, 1], ["between", 1, 1, 9, 9], ["word", 1, 1],
                                  ["word", 0], ["line", 0], ["areas", 0, 0], ["cursor", 0]), ["", None, False, "", "", "", "", [], None])


if __name__ == "__main__":
    unittest.main()
