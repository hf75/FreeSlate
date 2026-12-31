"""The text on the pages of a file: replaced, formatted and set anew in an editing session."""
from io import BytesIO
import subprocess
import unittest

import pymupdf
import pypdf

import test_pdf as core
from test_content_editing import BELOW, GROUND, LINES, LINK, RULE, SEAL, Content, elements, marked, scene, tagged
from test_redaction_editing import letters, program
import test_shrinking as shrinking


class Text(Content):
    def rows(self, data, page=0):
        """The lines of a page by MuPDF: their text, and where the first letter begins and the last one ends."""
        with pymupdf.open(stream=data) as file:
            text = pymupdf.TextPage(file[page].get_displaylist(annots=0).get_textpage(pymupdf.TEXT_PRESERVE_WHITESPACE)).extractRAWDICT()
        found = []
        for block in text["blocks"]:
            for line in block.get("lines", []):
                chars = [c for s in line["spans"] for c in s["chars"]]
                if any(c["c"].strip() for c in chars):
                    last = [c for c in chars if c["c"].strip()][-1]
                    found.append(("".join(c["c"] for c in chars).rstrip(), round(chars[0]["origin"][0], 1), round(chars[0]["origin"][1], 1), round(last["bbox"][2], 1)))
        return found

    def fonts(self, data, page=0):
        with pymupdf.open(stream=data) as file:
            text = pymupdf.TextPage(file[page].get_displaylist(annots=0).get_textpage()).extractDICT()
        return [(s["text"], s["font"].split("+")[-1], round(s["size"], 1), s["color"]) for b in text["blocks"] for line in b.get("lines", []) for s in line["spans"]]


def width(text, size=10, font="helv"):
    return pymupdf.get_text_length(text, font, size)


def line(x, y, text, font=b"/T 10 Tf"):
    return b"BT %s 1 0 0 1 %.4f %g Tm (%s) Tj ET\n" % (font, x, y, text.encode("latin-1"))


FIRST, SECOND = ("The first line of a paragraph has several words", "and goes on in a second line below it."), ("This paragraph follows the first one and has as", "many lines as that.")
WHOLE = " ".join(FIRST), " ".join(SECOND)


class TestParagraphs(Text):
    def layout(self):
        """A page with paragraphs of many kinds: the text, and the lines of each."""
        words = ("Paragraphs can look very different and still be easy to tell apart for whoever reads them because the first line of each begins further to the right than the others or has "
                 "more room above it and because the last one ends before the edge of the column in most cases").split()
        parts, y = [], 325

        def broken(text, most, size=8):
            rows = [[]]
            for word in text:
                if width(" ".join(rows[-1] + [word]), size) > most:
                    rows.append([])
                rows[-1].append(word)
            return [" ".join(row) for row in rows]

        def put(*lines):
            parts.append([(x, y, size, text) for x, y, size, text in lines])

        put(*[(20, y - 16 * i, 14, row) for i, row in enumerate(broken("Paragraphs of every kind that a page has".split(), 200, 14))])
        y -= 34
        # First lines that begin further to the right, without a gap between the paragraphs.
        for text in (words, words[7:], words[:30]):
            first = broken(text, 188)[0]
            rows = [first, *broken(text[len(first.split()):], 200)]
            put(*[(32 if i == 0 else 20, y - 10 * i, 8, row) for i, row in enumerate(rows)])
            y -= 10 * len(rows)
        y -= 6
        # A list whose text stands beside its bullets.
        for text in (words[:20], words[20:26], words[26:45]):
            rows = broken(text, 180)
            put((20, y, 8, "\225"), *[(32, y - 10 * i, 8, row) for i, row in enumerate(rows)])
            y -= 10 * len(rows)
        y -= 8
        # Two columns, one after the other.
        for x in (20, 128):
            rows = broken(words[:24], 92)
            put(*[(x, y - 10 * i, 8, row) for i, row in enumerate(rows)])
        y -= 10 * len(rows) + 8
        # In the middle, and at the right side.
        rows = broken(words[:22], 150)
        put(*[(120 - width(row, 8) / 2, y - 10 * i, 8, row) for i, row in enumerate(rows)])
        put(*[(220 - width(row, 8), y - 10 * i - 46, 8, row) for i, row in enumerate(rows)])
        return parts

    def test_lines_are_joined_as_their_tags_say(self):
        parts = self.layout()
        content, kinds = b"", []
        for i, lines in enumerate(parts):
            content += b"/P <</MCID %d>> BDC BT " % i + b"".join(b"/T %g Tf 1 0 0 1 %.4f %g Tm (%s) Tj " % (size, x, y, text.encode("latin-1")) for x, y, size, text in lines) + b"ET EMC\n"
            kinds.append((b"P", b"", [i]))
        data = tagged(content, *kinds)
        self.source.write_bytes(data)
        p = subprocess.run([*core.CHECK, "paragraph-check", self.source, "--all"], capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertRegex(p.stdout.decode("utf-8"), r"^right \d\d split 0 joined 0 ")
        said = [" ".join(text.encode("latin-1").decode("cp1252") for *_, text in lines) for lines in parts]
        self.assertEqual(self.texts(data), said)
        self.assertEqual([i["Alignment"] for i in self.items(data)], ["Left"] * 9 + ["Center", "Right"])


class TestReplacing(Text):
    def test_a_word_is_replaced(self):
        data = scene(GROUND + LINES + BELOW + SEAL + RULE)
        out = self.edit(data, dict(Do="substitute", Text="first line", To="2nd row", Most=1))
        self.assertEqual(self.report[0]["Steps"], ["Replace text"])
        self.assertEqual(self.texts(out), [WHOLE[0].replace("first line", "2nd row"), WHOLE[1]])
        # What stands before it has kept its place, and what follows has moved up to it.
        before, after = letters(data), letters(out)
        self.assertEqual(before[:4], after[:4])
        self.assertEqual("".join(c for c, _, _ in after[4:12]), "2nd row ")
        way = width("2nd row") - width("first line")
        for old, new in zip(before[14:47], after[11:44]):
            self.assertEqual((old[0], old[2]), (new[0], new[2]))
            self.assertAlmostEqual(old[1] + way, new[1], delta=.11)
        self.assertEqual(before[47:], after[44:])
        self.kept(data, out, [38, 32, 228, 44])
        # The page has all letters for it in its own font.
        self.assertEqual({font for _, font, _, _ in self.fonts(out)}, {"Helvetica"})
        self.assertEqual(self.edit(data, dict(Do="substitute", Text="nothing like that", To="x", Most=0), Revision=True), data)
        self.assertEqual(self.report[0]["Steps"], [])

    def test_lines_are_broken_where_they_were(self):
        data = scene(LINES + BELOW + RULE)
        cases = [
            # More words make a line more, and what follows moves down.
            (dict(Text="first line", To="line that has got many more words than before"),
             [("The line that has got many more words than", 40), ("before of a paragraph has several words and", 52), ("goes on in a second line below it.", 64), (SECOND[0], 88), (SECOND[1], 100)]),
            # Fewer words let others move up. One space is left where some have been.
            (dict(Text="several words", To=""), [("The first line of a paragraph has and goes on in", 40), ("a second line below it.", 52), (SECOND[0], 76), (SECOND[1], 88)]),
            (dict(Text="a paragraph has several words and goes on in a second line below it.", To="it."), [("The first line of it.", 40), (SECOND[0], 64), (SECOND[1], 76)]),
            # Both paragraphs change, and the second one moves as well.
            (dict(Name=r"(?i)(\w+) paragraph", To="$1 [$0]", Most=2),
             [("The first line of a [a paragraph] has several", 40), ("words and goes on in a second line below it.", 52), ("This [This paragraph] follows the first one and", 76), ("has as many lines as that.", 88)]),
            (dict(Text="PARAGRAPH", To="section", Most=2), [(FIRST[0].replace("paragraph", "section"), 40), (FIRST[1], 52), (SECOND[0].replace("paragraph", "section"), 76), (SECOND[1], 88)]),
            (dict(Text="PARAGRAPH", To="section", By=1, Most=0), [(FIRST[0], 40), (FIRST[1], 52), (SECOND[0], 76), (SECOND[1], 88)]),
            # A new line where the text says so.
            (dict(Text="several", To="several\nnew"), [("The first line of a paragraph has several", 40), ("new words and goes on in a second line below", 52), ("it.", 64), (SECOND[0], 88), (SECOND[1], 100)]),
            # Without that the lines get as long as they have to be.
            (dict(Text="a paragraph", To="a part", Wrap=False), [(FIRST[0].replace("paragraph", "part"), 40), (FIRST[1], 52), (SECOND[0], 76), (SECOND[1], 88)])]
        for change, rows in cases:
            with self.subTest(change=change):
                out = self.edit(data, dict(dict(Do="substitute", Most=1), **change))
                self.assertEqual([(text, y) for text, _, y, _ in self.rows(out)], rows)
                self.assertEqual({x for _, x, _, _ in self.rows(out)}, {20})
                self.kept(data, out, [18, 30, 238, 105])

    def test_something_else_altogether(self):
        # Nothing is left of the letters, so that the paragraph only gives its place and its look.
        data = scene(LINES + BELOW)
        for text, rows in (("Something else", [("Something else", 40), (SECOND[0], 64), (SECOND[1], 76)]),
                           ("Entirely different words that fill three lines, because nobody has said that there should be less of them than before",
                            [("Entirely different words that fill three lines,", 40), ("because nobody has said that there should be", 52), ("less of them than before", 64), (SECOND[0], 88), (SECOND[1], 100)])):
            out = self.edit(data, dict(Do="say", At=1, Index=0, To=text))
            self.assertEqual([(text, y) for text, _, y, _ in self.rows(out)], rows)
        # A paragraph that has nothing to say is gone.
        out = self.edit(data, dict(Do="say", At=1, Index=0, To=""))
        self.assertEqual(self.texts(out), [WHOLE[1]])

    def test_a_text_that_changes_and_changes_back(self):
        data = scene(LINES + BELOW)
        out = self.edit(data, dict(Do="substitute", Text="first line", To="line that has got many more words than before", Most=1),
                        dict(Do="substitute", Text="line that has got many more words than before", To="first line", Most=1))
        for (a, x, y), (b, r, t) in zip(letters(data), letters(out), strict=True):
            self.assertEqual((a, y), (b, t))
            self.assertAlmostEqual(x, r, delta=.11)

    def test_every_alignment_stays(self):
        lines = ["A paragraph with its lines in", "the middle of the page that has", "three of them"]
        content = b"".join(line(120 - width(text) / 2, 300 - 12 * i, text) for i, text in enumerate(lines)) + b"".join(line(220 - width(text), 240 - 12 * i, text) for i, text in enumerate(lines))
        data = scene(content)
        self.assertEqual([i["Alignment"] for i in self.items(data)], ["Center", "Right"])
        for old, new, rows in (("the middle", "the very middle", 3), ("three of them", "three of them and some more words, so that a line is added", 4)):
            out = self.edit(data, dict(Do="substitute", Text=old, To=new, Most=2))
            found = self.rows(out)
            self.assertEqual(len(found), 2 * rows)
            for i, (text, x, _, right) in enumerate(found):
                self.assertAlmostEqual((x + right) / 2 if i < rows else right, 120 if i < rows else 220, delta=.4, msg=text)

    def test_lines_go_from_edge_to_edge(self):
        words = ("Each line of this paragraph goes from the left edge of its column to the right one because all the spaces have been made wider or narrower for that and only "
                 "the last line ends before").split()
        rows = [[]]
        for word in words:
            if width(" ".join(rows[-1] + [word])) > 200:
                rows.append([])
            rows[-1].append(word)
        content = b"BT /T 10 Tf 12 TL 20 300 Td\n" + b"".join(b"%.4f Tw (%s) Tj T*\n" % (
            (200 - width(" ".join(row))) / (len(row) - 1) if row != rows[-1] else 0, " ".join(row).encode()) for row in rows) + b"0 Tw ET\n"
        data = scene(content + SEAL)
        self.assertEqual(self.items(data)[0]["Alignment"], "Justify")
        for old, new in (("wider or narrower", "as wide"), ("left edge", "very first letter on the left edge")):
            out = self.edit(data, dict(Do="substitute", Text=old, To=new, Most=1))
            found = self.rows(out)
            self.assertEqual(" ".join(text for text, *_ in found), " ".join(words).replace(old, new))
            for i, (text, x, y, right) in enumerate(found):
                self.assertEqual((x, y), (20, 40 + 12 * i))
                if i < len(found) - 1:
                    self.assertAlmostEqual(right, 220, delta=.3, msg=text)
            self.kept(data, out, [18, 30, 222, 104])

    def test_a_cell_of_a_table_is_the_limit(self):
        grid = b"0.5 w " + b" ".join(b"20 %d m 220 %d l S" % (y, y) for y in (310, 280, 250)) + b" " + b" ".join(b"%d 250 m %d 310 l S" % (x, x) for x in (20, 90, 220)) + b"\n"
        data = scene(grid + line(24, 297, "Name") + line(94, 297, "What it is") + line(24, 267, "First") + line(94, 267, "A short text"))
        self.assertEqual(self.texts(data), ["Name", "What it is", "First", "A short text"])
        out = self.edit(data, dict(Do="substitute", Text="Name", To="The name of the thing", Most=1))
        self.assertEqual([(text, x, y) for text, x, y, _ in self.rows(out)][:2], [("The name of", 24, 43), ("the thing", 24, 55)])
        self.assertEqual(self.rows(out)[2:], self.rows(data)[1:])
        # Three lines do not find room, so the letters get smaller.
        out = self.edit(data, dict(Do="substitute", Text="A short text", To="A text that has got much longer than it was and would need three lines", Most=1))
        found = self.rows(out)[3:]
        self.assertEqual(" ".join(text for text, *_ in found), "A text that has got much longer than it was and would need three lines")
        self.assertLessEqual(max(right for *_, right in found), 217)
        size = min(size for _, _, size, _ in self.fonts(out))
        self.assertTrue(6 < size < 10, size)
        self.kept(data, out, [91, 61, 219, 89], around=0)
        # At half of its size it does not have room either.
        self.edit(data, dict(Do="substitute", Text="A short text", To="much too long " * 40, Most=1), fail="The text does not have room on its page")

    def test_turned_pages_and_other_units(self):
        for rotation, unit in ((90, 1), (180, 2), (270, 1.5)):
            with self.subTest(rotation=rotation):
                w, h = 240, 340
                turn = {90: (0, 1, -1, 0, h / unit, 0), 180: (-1, 0, 0, -1, w / unit, h / unit), 270: (0, -1, 1, 0, 0, w / unit)}[rotation]
                data = scene(b"%g %g %g %g %g %g cm %g 0 0 %g 0 0 cm\n" % (*turn, 1 / unit, 1 / unit) + LINES + BELOW, rotation=rotation, unit=unit)
                out = self.edit(data, dict(Do="substitute", Text="first line", To="line that has got many more words than before", Most=1),
                                dict(Do="format", At=1, Text="follows", Look=dict(Bold=True, Color=0xff0000)))
                self.assertEqual([(text, x, y) for text, x, y, _ in self.rows(out)], [
                    ("The line that has got many more words than", 20, 40), ("before of a paragraph has several words and", 20, 52), ("goes on in a second line below it.", 20, 64),
                    (SECOND[0], 20, 88), (SECOND[1], 20, 100)])
                self.assertEqual([(text.strip(), color) for text, font, _, color in self.fonts(out) if "Bold" in font], [("follows", 0xff0000)])

    def test_new_words_use_the_font_of_the_page_if_it_has_their_letters(self):
        fonts = shrinking.TestFontShrinking("file")
        data = fonts.file(b"BT /S 20 Tf 20 200 Td (ABC DEF) Tj ET BT /W 20 Tf 20 140 Td <000200030004> Tj ET")
        self.assertEqual(self.texts(data), ["ABC DEF", "ABC"])
        for old, new, own, other in (("DEF", "XYZ", "ABC XYZ", ""), ("DEF", "Dog", "ABC ", "Dog"), ("DEF", "ABE Ä", "ABC ABE ", "Ä"), ("EF", "Eg", "ABC ", "DEg")):
            with self.subTest(new=new):
                out = self.edit(data, dict(Do="substitute", Text=old, To=new, Most=1))
                self.assertEqual(self.texts(out), ["ABC DEF".replace(old, new), "ABC"])
                found = [(text, font) for text, font, _, _ in self.fonts(out)]
                self.assertEqual("".join(text for text, font in found[:-1] if font == "Shapes"), own)
                self.assertEqual("".join(text for text, font in found[:-1] if font != "Shapes"), other)
        # The font of the other text has no names for its codes. New ones get theirs.
        out = self.edit(data, dict(Do="say", At=1, Index=1, To="CAB"))
        self.assertEqual(self.texts(out), ["ABC DEF", "CAB"])
        self.assertEqual({font for _, font, _, _ in self.fonts(out)}, {"Shapes"})

    def test_a_shadow_and_a_second_print_change_with_their_text(self):
        data = scene(b".6 g " + line(21, 299, "A shadow below it") + b"0 g " + line(20, 300, "A shadow below it") + line(20, 270, "Twice for bold") + line(20.3, 270, "Twice for bold") +
                     b"/Span <</ActualText (spoken words)>> BDC " + line(20, 240, "written words") + b"EMC")
        self.assertEqual(self.texts(data), ["A shadow below it", "Twice for bold", "spoken words"])
        out = self.edit(data, dict(Do="substitute", Text="shadow", To="long shadow", Most=1), dict(Do="substitute", Text="Twice", To="Two times", Most=1), dict(Do="substitute", Text="words", To="letters", Most=1))
        self.assertEqual(self.texts(out), ["A long shadow below it", "Two times for bold", "spoken letters"])
        self.assertEqual([(text, x, y) for text, x, y, _ in self.rows(out)], [
            ("A long shadow below it", 21, 41), ("A long shadow below it", 20, 40), ("Two times for bold", 20, 70), ("Two times for bold", 20.3, 70), ("spoken letters", 20, 100)])
        self.assertEqual([color for *_, color in self.fonts(out)][:2], [0x999999, 0])
        # Letters of another font, and another color.
        out = self.edit(data, dict(Do="dress", At=1, Text="shadow", First=2, Last=6, Look=dict(Font="Times New Roman", Color=0xff0000)))
        self.assertEqual([(text.strip(), color) for text, font, _, color in self.fonts(out) if "Times" in font], [("shadow", 0x999999), ("shadow", 0xff0000)])
        # The text of the page has both copies. The first one stands for the one above it.
        out = self.edit(data, dict(Do="retext", At=1, First=2, Last=6, To="line"))
        self.assertEqual(self.texts(out)[0], "A line below it")
        out = self.edit(data, dict(Do="displace", At=1, Indices=[0], Area=[30, 5]))
        self.assertEqual([(x, y) for _, x, y, _ in self.rows(out)][:3], [(51, 46), (50, 45), (20, 70)])

    def test_a_form_that_is_drawn_twice(self):
        inner = core.stream(b"BT /T 10 Tf 0 18 Td (in a form) Tj ET", b"/Type /XObject /Subtype /Form /BBox [0 0 78 38] /Resources << /Font << /T @text >> >>")
        data = scene(b"q 1 0 0 1 20 200 cm /Outer Do Q q 0 1 -1 0 200 60 cm /Outer Do Q", dict(outer=inner), forms=b"/Outer @outer")
        self.assertEqual(self.texts(data), ["in a form"] * 2)
        out = self.edit(data, dict(Do="substitute", Text="a form", To="it", Most=2))
        self.assertEqual(self.texts(out), ["in it"] * 2)
        out = self.edit(data, dict(Do="say", At=1, Index=1, To="another one"))
        self.assertEqual(self.texts(out), ["in a form", "another one"])

    def test_a_clip_path_gives_way_if_nothing_else_comes_to_light(self):
        text = b"BT /T 10 Tf 24 300 Td (Short text) Tj ET Q "
        change = dict(Do="substitute", Text="Short", To="A considerably longer", Most=1, Wrap=False)
        for before, wider in ((b"q 20 290 60 20 re W n ", True), (b"q 20 290 60 20 re W n .8 g 0 250 240 90 re f 0 g ", False), (b"q 1 0 0 1 10 0 cm 10 290 60 20 re W* n ", True)):
            for rotation in (0, 90):
                with self.subTest(before=before, rotation=rotation):
                    data = scene((b"0 1 -1 0 340 0 cm " if rotation else b"") + before + text.replace(b"24 ", b"14 " if b"10 0 cm" in before else b"24 ") + BELOW, rotation=rotation)
                    out = self.edit(data, change)
                    self.assertEqual(self.texts(out)[0], "A considerably longer text")
                    for shown in self.pixels(out):
                        self.assertEqual((shown[30:50, 82:200].min() < 100).item(), wider)
                    self.kept(data, out, [20, 30, 200 if wider else 80, 50])

    def test_every_word_keeps_its_look(self):
        content = b"BT /F1 10 Tf 20 300 Td (Some words are ) Tj /F2 10 Tf (bold) Tj /F1 10 Tf ( and ) Tj 1 0 0 rg (others) Tj 0 g ( are red.) Tj ET\n"
        fonts = b"/F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >> /F2 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>"
        data = scene(content, fonts=fonts)
        looks = lambda out: [(text.strip(), font, color) for text, font, _, color in self.fonts(out) if text.strip()]
        plain, bold = "Helvetica", "Helvetica-Bold"
        self.assertEqual(looks(data), [("Some words are", plain, 0), ("bold", bold, 0), ("and", plain, 0), ("others", plain, 0xff0000), ("are red.", plain, 0)])
        # A new word looks like the one whose place it takes, and one that is only new like what stands before it.
        for old, new, rows in (("bold", "fat", [("Some words are", plain, 0), ("fat", bold, 0), ("and", plain, 0), ("others", plain, 0xff0000), ("are red.", plain, 0)]),
                               ("words", "letters", [("Some letters are", plain, 0), ("bold", bold, 0), ("and", plain, 0), ("others", plain, 0xff0000), ("are red.", plain, 0)]),
                               ("others", "others too", [("Some words are", plain, 0), ("bold", bold, 0), ("and", plain, 0), ("others too", plain, 0xff0000), ("are red.", plain, 0)])):
            out = self.edit(data, dict(Do="substitute", Text=old, To=new, Most=1))
            self.assertEqual(looks(out), rows)
        # The whole sentence: what has not changed keeps its look.
        out = self.edit(data, dict(Do="say", At=1, Index=0, To="Some of the words are bold and most others are red."))
        self.assertEqual(looks(out), [("Some of the words are", plain, 0), ("bold", bold, 0), ("and most", plain, 0), ("others", plain, 0xff0000), ("are red.", plain, 0)])

    def test_tags_stay_with_their_text(self):
        content = b"/H1 <</MCID 0>> BDC " + line(20, 300, "A heading") + b"EMC /P <</MCID 1>> BDC " + BELOW + b"EMC /P <</MCID 2>> BDC " + line(20, 220, "The end") + b"EMC"
        data = tagged(content, (b"H1", b"", [0]), (b"P", b"/ActualText (This paragraph follows the first one and has as many lines as that.)", [1]), (b"P", b"", [2]))
        out = self.edit(data, dict(Do="substitute", Text="heading", To="title", Most=1), dict(Do="substitute", Text="follows", To="comes after", Most=1))
        self.assertEqual([(role, contents) for role, _, contents in elements(out)], [("H1", [0]), ("P", [1]), ("P", [2])])
        self.assertEqual(self.texts(out), ["A title", WHOLE[1].replace("follows", "comes after"), "The end"])
        # What a reader would have said in its place is not true any more.
        self.assertNotIn("/ActualText", elements(out)[1][1])
        shown = program(out)
        self.assertLess(shown.index("/P <</MCID 1>>"), shown.index("follows") if "follows" in shown else len(shown))

    def test_what_nobody_sees_is_left_alone(self):
        data = scene(LINES + b"3 Tr " + line(20, 200, "first line of what has been recognized"))
        self.assertEqual([i["Hidden"] for i in self.items(data)], ["None", "HiddenText"])
        out = self.edit(data, dict(Do="substitute", Text="first line", To="2nd row", Most=1))
        self.assertEqual(self.texts(out), [WHOLE[0].replace("first line", "2nd row"), "first line of what has been recognized"])

    def test_divided_words_are_found_as_a_whole(self):
        data = scene(b"BT /T 10 Tf 12 TL 20 300 Td (A long word at the end of its line can be di-) Tj T* (vided there, and the word still is what it was) Tj T* (before that. Then the text goes on.) Tj ET")
        self.assertEqual(self.texts(data), ["A long word at the end of its line can be divided there, and the word still is what it was before that. Then the text goes on."])
        out = self.edit(data, dict(Do="substitute", Text="divided there", To="cut", Most=1))
        self.assertEqual([text for text, *_ in self.rows(out)], ["A long word at the end of its line can be cut,", "and the word still is what it was before that.", "Then the text goes on."])
        out = self.edit(data, dict(Do="substitute", Text="A long word", To="A word", Most=1))
        self.assertEqual(self.rows(out)[0][0], "A word at the end of its line can be divided")

    def test_right_to_left(self):
        # The second word changes, and stands to the left of the first one.
        data = scene(b"")
        out = self.edit(data, dict(Do="write", At=1, To="שלום עולם גדול", Area=[20, 40, 200, 20], Format=dict(Font="Arial", Size=12, Alignment="Right")))
        self.assertEqual(self.texts(out), ["שלום עולם גדול"])
        out = self.edit(out, dict(Do="substitute", Text="עולם", To="חבר", Most=1))
        self.assertEqual(self.texts(out), ["שלום חבר גדול"])
        places = {c: x for c, x, _ in letters(out)}
        self.assertTrue(places["ש"] > places["ח"] > places["ג"])


class TestFormatting(Text):
    def test_a_part_gets_another_look(self):
        data = scene(LINES + BELOW)
        plain = dict(Font="Arial", Size=10, Bold=False, Italic=False, Underline=False, StrikeOut=False, Color=0)
        at, part = WHOLE[0].index("several"), "several words and goes"
        for look in (dict(Bold=True), dict(Italic=True, Color=0xff0000), dict(Color=0x123456), dict(Underline=True), dict(StrikeOut=True, Font="Times New Roman"), dict(Underline=True, Bold=True, Size=8)):
            with self.subTest(look=look):
                out = self.edit(data, dict(Do="format", At=1, Text=part, Look=look))
                self.assertEqual(self.report[0]["Steps"], ["Format text"])
                self.assertEqual(self.texts(out), list(WHOLE))
                runs = self.items(out)[0]["Runs"]
                # The end of a line is not underlined.
                same = {**plain, **look}
                for run in runs:
                    text, start, end = WHOLE[0][run.pop("Start"):], None, run.pop("Length")
                    del start
                    text = text[:end]
                    if text.strip() and text.strip() in part:
                        self.assertEqual(run, same, text)
                    elif text.strip():
                        self.assertEqual(run, plain, text)
                self.assertEqual("".join(WHOLE[0][r["Start"]:r["Start"] + r["Length"]] for r in self.items(out)[0]["Runs"] if {k: r[k] for k in same} == same).replace(" ", ""), part.replace(" ", ""))
                self.assertGreater(at, 0)

    def test_larger_letters_need_more_room(self):
        data = scene(LINES + BELOW)
        out = self.edit(data, dict(Do="format", At=1, Text="several words and goes", Look=dict(Size=14)))
        found = self.rows(out)
        self.assertEqual([text for text, *_ in found], ["The first line of a paragraph has several", "words and goes on in a second line below", "it.", *SECOND])
        steps = [b[2] - a[2] for a, b in zip(found, found[1:])]
        self.assertTrue(steps[0] > 14 and abs(steps[1] - 12) < .2 and abs(steps[2] - 24) < .2 and abs(steps[3] - 12) < .2, steps)
        out = self.edit(data, dict(Do="dress", At=1, Index=0, Look=dict(Size=20)))
        self.assertEqual({round(r["Size"], 1) for r in self.items(out)[0]["Runs"]}, {20})

    def test_lines_marks_and_links_get_as_long_as_their_text(self):
        x, y = 20 + width("The "), 300
        r = x + width("first line")
        data = scene(b"1 1 0 rg %.3f %g %.3f 11 re f 0 g\n" % (x, y - 3, r - x) + LINES + b"0 0 1 rg %.3f %g %.3f .6 re f 0 g " % (x, y - 2, r - x) + BELOW,
                     dict(n0=LINK % (x, y - 3, r, y + 9), n1=marked(x, y - 3, r, y + 9)), entries=b"/Annots [@n0 @n1]")
        for new in ("first words of a very long line", "row"):
            with self.subTest(new=new):
                out = self.edit(data, dict(Do="substitute", Text="first line", To=new, Most=1))
                end = x + width(new)
                items = self.items(out)
                self.assertEqual([i["Kind"] for i in items], ["drawing", "text", "drawing", "text"])
                self.near(self.box(items[0]), [x, 32, end, 43], .3)
                self.near(self.box(items[2]), [x, 41.4, end, 42], .3)
                self.assertEqual([(r["Start"], r["Length"], r["Underline"]) for r in items[1]["Runs"]][1], (4, len(new), True))
                for a in pypdf.PdfReader(BytesIO(out)).pages[0]["/Annots"]:
                    self.near(list(map(float, a.get_object()["/Rect"])), [x, y - 3, end, y + 9], 1)


if __name__ == "__main__":
    unittest.main()
