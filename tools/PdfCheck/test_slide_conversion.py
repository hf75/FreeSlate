"""PDF files as presentations for PowerPoint: their texts, tables, pictures and shapes, and whether everything still stands where it was."""
from io import BytesIO
from xml.etree import ElementTree
import zipfile

import pymupdf

import test_pdf as core
from test_access_rights import encrypted
from test_comparison import BOLD, book, said
from test_content_editing import scene, tagged
from test_redaction_editing import photo, picture, saved
from test_word_conversion import CENTER, Converting, HEBREW, INSET, LETTERS, RIGHT, SCREEN, SENTENCE, SYMBOL, TWICE, WIDE, at, flow, fraction, grid, line, local, rounded

SPACES = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main", "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships", "p15": "http://schemas.microsoft.com/office/powerpoint/2012/main"}


def tag(name):
    space, name = name.split(":")
    return f"{{{SPACES[space]}}}{name}"


class Deck:
    """A presentation as its parts tell it. Lengths are in points."""
    def __init__(self, data):
        self.file = zipfile.ZipFile(BytesIO(data))
        self.names = self.file.namelist()
        self.main = self.part("ppt/presentation.xml")
        size = self.main.find("p:sldSz", SPACES)
        self.size = tuple(int(size.get(n)) / 12700 for n in ("cx", "cy"))
        targets = self.targets("ppt/presentation.xml")
        self.parts = [targets[s.get(tag("r:id"))] for s in self.main.iterfind("p:sldIdLst/p:sldId", SPACES)]
        self.slides = [self.part(n) for n in self.parts]

    def part(self, name):
        return ElementTree.fromstring(self.file.read(name))

    def targets(self, name):
        """What the relations of a part lead to."""
        folder, file = name.rsplit("/", 1)
        result = {}
        for relation in ElementTree.fromstring(self.file.read(f"{folder}/_rels/{file}.rels")):
            target = relation.get("Target")
            if relation.get("TargetMode") != "External":
                steps = [] if target.startswith("/") else folder.split("/")
                for step in target.strip("/").split("/"):
                    steps = steps[:-1] if step == ".." else [*steps, step]
                target = "/".join(steps)
            result[relation.get("Id")] = target
        return result

    def layout(self, slide=0):
        return next(t for t in self.targets(self.parts[slide]).values() if "slideLayout" in t)

    def shapes(self, slide=0, kind=None):
        """What stands on a slide, from below to above."""
        return [s for s in self.slides[slide].find("p:cSld/p:spTree", SPACES) if local(s) not in ("nvGrpSpPr", "grpSpPr") and (kind is None or local(s) == kind)]

    def box(self, shape):
        """Left, top, width and height."""
        place = shape.find("p:xfrm", SPACES)
        if place is None:
            place = shape.find("p:spPr/a:xfrm" if local(shape) != "grpSp" else "p:grpSpPr/a:xfrm", SPACES)
        return [round(int(place[i].get(n)) / 12700, 1) for i, names in enumerate((("x", "y"), ("cx", "cy"))) for n in names]

    def turned(self, shape):
        return int(shape.find("p:spPr/a:xfrm", SPACES).get("rot", 0)) / 60000

    def text(self, element):
        """What stands in a paragraph, or in all those of something."""
        if element.tag != tag("a:p"):
            return "\n".join(self.text(p) for p in element.iter(tag("a:p")))
        return "".join("\n" if e.tag == tag("a:br") else e.findtext("a:t", "", SPACES) for e in element if e.tag in (tag("a:r"), tag("a:fld"), tag("a:br")))

    def texts(self, slide=0):
        """The texts of the shapes."""
        return [t for t in (self.text(s) for s in self.shapes(slide, "sp")) if t]

    def find(self, text, slide=0):
        """The only paragraph with a text in it."""
        found = [p for p in self.slides[slide].iter(tag("a:p")) if text in self.text(p)]
        assert len(found) == 1, (text, len(found), self.texts(slide))
        return found[0]

    def holder(self, text, slide=0):
        """The shape with a text in it."""
        found = [s for s in self.slides[slide].iter(tag("p:sp")) if text in self.text(s)]
        assert len(found) == 1, (text, len(found), self.texts(slide))
        return found[0]

    def shape(self, paragraph):
        """The properties of a paragraph: its attributes, and what stands below it by its name."""
        look = paragraph.find("a:pPr", SPACES)
        if look is None:
            return {}
        return dict(look.attrib) | {local(e): dict(e.attrib) or {local(c): dict(c.attrib) for c in e} for e in look}

    def looks(self, paragraph):
        """The runs with text: that and the looks of its letters."""
        result = []
        for run in (e for e in paragraph if e.tag in (tag("a:r"), tag("a:fld"))):
            own = run.find("a:rPr", SPACES)
            look = {k: v for k, v in own.attrib.items() if k not in ("lang", "kern")}
            look.update(font=own.find("a:latin", SPACES).get("typeface"), color=own.find("a:solidFill/a:srgbClr", SPACES).get("val"))
            if (ground := own.find("a:highlight/a:srgbClr", SPACES)) is not None:
                look["ground"] = ground.get("val")
            said = run.findtext("a:t", "", SPACES)
            if result and result[-1][1] == look:
                result[-1] = (result[-1][0] + said, look)
            else:
                result.append((said, look))
        return result

    def table(self, frame):
        """The rows of a table: the text of each cell, how many columns and rows it takes if it is more than one, and its color."""
        rows = []
        for row in frame.iter(tag("a:tr")):
            cells = []
            for cell in row.iterfind("a:tc", SPACES):
                if cell.get("hMerge") or cell.get("vMerge"):
                    continue
                ground = cell.find("a:tcPr/a:solidFill/a:srgbClr", SPACES)
                cells.append(dict(Text=self.text(cell.find("a:txBody", SPACES)), **({"Wide": int(cell.get("gridSpan"))} if cell.get("gridSpan") else {}), **({"High": int(cell.get("rowSpan"))} if cell.get("rowSpan") else {}),
                                  **({"Ground": ground.get("val")} if ground is not None else {})))
            rows.append(cells)
        return rows

    def tables(self, slide=0):
        return [self.table(f) for f in self.shapes(slide, "graphicFrame")]

    def media(self):
        """The files of the pictures."""
        return [self.file.read(n) for n in self.names if n.startswith("ppt/media/")]

    def remarks(self, slide=0):
        """The comments: who says what, and to which one it is an answer."""
        name = next((t for t in self.targets(self.parts[slide]).values() if "/comments/" in t), None)
        if name is None:
            return []
        people = {a.get("id"): a.get("name") for a in self.part("ppt/commentAuthors.xml")}
        all = list(self.part(name))
        keys = [(c.get("authorId"), c.get("idx")) for c in all]
        above = [c.find(".//p15:parentCm", SPACES) for c in all]
        return [(people[c.get("authorId")], c.findtext("p:text", "", SPACES), None if a is None else keys.index((a.get("authorId"), a.get("idx")))) for c, a in zip(all, above)]


class Showing(Converting):
    ending = "pptx"

    def deck(self, data, *steps, fail=None, **options):
        """The presentation that a file becomes."""
        made = self.converted("slides", data, steps, fail, options)
        return made and Deck(made)

    def stands(self, before, after=None, most=2.5, **more):
        # PowerPoint gives each letter a whole number of small units, so that a line of small letters can be a little shorter or longer.
        super().stands(before, after, most, **more)


PLAIN = dict(font="Arial", sz="1000", color="000000")


class TestTexts(Showing):
    def test_paragraphs_below_each_other_share_a_box(self):
        data = book(flow(SENTENCE, y=300) + flow(INSET, y=270))
        made = self.deck(data)
        self.assertEqual(made.size, (240, 340))
        box, = made.shapes()
        self.assertEqual([made.text(p) for p in box.iter(tag("a:p"))], [SENTENCE, INSET])
        self.assertEqual(made.looks(made.find(SENTENCE)), [(SENTENCE, PLAIN)])
        # The second one begins as far below the first as on the page.
        self.assertEqual([made.shape(p).get("spcBef") for p in box.iter(tag("a:p"))], [None, dict(spcPct=dict(val="50000"))])
        self.assertEqual(made.box(box)[0], 20)
        self.stands(data)
        self.alike(data)

    def test_letters_keep_their_looks(self):
        x = [20]
        for text, size, font in (("Plain, ", 10, "helv"), ("bold, ", 10, "hebo"), ("red, ", 14, "helv")):
            x.append(x[-1] + pymupdf.get_text_length(text, font, size))
        content = (at(x[0], 300, "Plain, ") + at(x[1], 300, "bold, ", font=b"/B") + b"1 0 0 rg " + at(x[2], 300, "red, ", 14) + b"0 0 1 rg " + at(x[3], 300, "and below it a line") +
                   b"%g 298 %g .6 re f" % (x[3], pymupdf.get_text_length("and below it a line", "helv", 10)))
        made = self.deck(book(content))
        self.assertEqual(made.looks(made.find("Plain")), [("Plain, ", PLAIN), ("bold, ", dict(PLAIN, b="1")), ("red, ", dict(PLAIN, sz="1400", color="FF0000")), ("and below it a line", dict(PLAIN, color="0000FF", u="sng"))])
        self.assertEqual(len(made.shapes()), 1)
        self.stands(self.source.read_bytes())

    def test_lines_end_where_they_did(self):
        content = flow(TWICE, y=390, width=260) + flow(RIGHT, y=330, width=260, align="right") + flow(CENTER, y=270, width=260, align="center") + flow(TWICE, y=200, width=260, align="justify")
        data = book((content, WIDE))
        made = self.deck(data)
        self.assertEqual([made.shape(made.find(t)).get("algn") for t in ("These lines all end", "While the lines")], ["r", "ctr"])
        self.assertEqual(sorted(p.get("algn", "l") for p in (made.shape(q) for q in made.slides[0].iter(tag("a:p"))) if p.get("algn") not in ("r", "ctr")), ["just", "l"])
        self.stands(data)
        self.alike(data)

    def test_a_line_that_ends_early_ends_by_itself(self):
        # The first word of the next one would have room in it.
        data = book(at(20, 300, "Anna Miller", 12) + at(20, 285.6, "Long Street 12 in the third house", 12) + at(20, 271.2, "Hamburg", 12))
        made = self.deck(data)
        self.assertEqual("\n".join(made.texts()).split("\n"), ["Anna Miller", "Long Street 12 in the third house", "Hamburg"])
        self.stands(data)

    def test_signs_and_numbers_make_lists(self):
        content = at(20, 380, "What there is:") + b"".join(at(30, 360 - 14 * i, "\u2022") + at(44, 360 - 14 * i, t) for i, t in enumerate(("Apples and pears", "Cherries")))
        content += at(20, 310, "And what to do:") + b"".join(at(30, 290 - 14 * i, f"{i + 1}.") + at(44, 290 - 14 * i, t) for i, t in enumerate(("Wash them", "Cut them", "Eat them")))
        data = book((content, WIDE))
        made = self.deck(data)
        looks = [made.shape(made.find(t)) for t in ("Apples", "Cherries", "Wash", "Cut", "Eat")]
        self.assertEqual([p.get("buChar") or p.get("buAutoNum") for p in looks], [dict(char="\u2022")] * 2 + [dict(type="arabicPeriod")] * 3)
        self.assertEqual({(p["marL"], p["indent"]) for p in looks}, {(str(24 * 12700), str(-14 * 12700))})
        self.assertEqual(made.text(made.find("Cherries")), "Cherries")
        self.stands(data, without=("\u2022",))

    def test_the_largest_text_names_the_slide(self):
        titled = at(20, 380, "What this page is about", 18, b"/B") + flow(TWICE, y=330, width=260)
        made = self.deck(book((titled, WIDE), (flow(TWICE, y=330, width=260), WIDE)))
        title, = [s for s in made.shapes() if s.find("p:nvSpPr/p:nvPr/p:ph", SPACES) is not None]
        self.assertEqual((made.text(title), title.find("p:nvSpPr/p:nvPr/p:ph", SPACES).get("type")), ("What this page is about", "title"))
        self.assertEqual([made.part(made.layout(i)).get("type") for i in (0, 1)], ["titleOnly", "blank"])
        self.stands(self.source.read_bytes())
        # Or what the tags say, even if it is no larger than the others.
        data = tagged(b"/H1 << /MCID 0 >> BDC " + at(20, 300, "A heading") + b"EMC /P << /MCID 1 >> BDC " + flow(SENTENCE, y=270) + b"EMC", (b"H1", b"", [0]), (b"P", b"", [1]))
        made = self.deck(data)
        self.assertEqual([made.text(s) for s in made.shapes() if s.find("p:nvSpPr/p:nvPr/p:ph", SPACES) is not None], ["A heading"])

    def test_numbers_of_pages_count_the_slides(self):
        def paged(first):
            return book(*((flow(TWICE, y=380, width=260) + at(20, 20, f"Page {n} of our paper", 8), WIDE) for n in range(first, first + 3)))
        made = self.deck(paged(1))
        fields = [[(f.get("type"), f.findtext("a:t", "", SPACES)) for f in s.iter(tag("a:fld"))] for s in made.slides]
        self.assertEqual(fields, [[("slidenum", str(n))] for n in (1, 2, 3)])
        self.assertEqual(made.text(made.find("of our paper", 1)), "Page 2 of our paper")
        # Also if the first one has another number.
        made = self.deck(paged(7))
        self.assertEqual((made.main.get("firstSlideNum"), [f.findtext("a:t", "", SPACES) for s in made.slides for f in s.iter(tag("a:fld"))]), ("7", ["7", "8", "9"]))

    def test_turned_text(self):
        data = book(flow(TWICE, y=310) + b"BT /T 10 Tf 0 1 -1 0 40 60 Tm (Up along the edge) Tj ET\nBT /T 10 Tf .8 -.6 .6 .8 100 200 Tm (Down a little) Tj ET\n")
        made = self.deck(data)
        self.assertEqual([round(made.turned(made.holder(t)), 1) for t in ("Up along", "Down a little")], [270, 36.9])
        self.stands(data)
        self.alike(data)

    def test_words_from_the_right_to_the_left(self):
        data = scene(b"BT /H 10 Tf 150 300 Td (abc 12 def) Tj ET\n" + flow(SENTENCE, y=250), dict(hebrew=HEBREW), fonts=b"/H @hebrew")
        made = self.deck(data)
        said = "abc 12 def".translate(LETTERS)
        runs = [(r.find("a:rPr", SPACES).get("lang"), r.findtext("a:t", "", SPACES)) for r in made.slides[0].iter(tag("a:r"))]
        # PowerPoint reads a run in the direction of its language.
        self.assertEqual({lang for lang, text in runs if any("\u05d0" <= c <= "\u05ea" for c in text)}, {"he-IL"})
        self.assertNotIn("he-IL", {lang for lang, text in runs if "line" in text})
        self.assertEqual(sorted("".join(t for _, t in runs if any(c in said for c in t) and "line" not in t)), sorted(said))

    def test_gaps_between_words_stay(self):
        data = book(at(20, 300, "Near") + at(60, 300, "farther") + at(150, 300, "far") + at(20, 270, "Below these"))
        self.deck(data)
        self.stands(data)


class TestPages(Showing):
    def test_pages_of_another_size_stand_in_the_middle(self):
        box = b" .2 .4 .8 rg 0 0 40 40 re f"
        made = self.deck(book((at(60, 470, "As large as the others", 18) + box, SCREEN), (at(60, 470, "So is this one", 18) + box, SCREEN), (at(10, 250, "A small one", 18) + box, b"/MediaBox [0 0 360 270]"), (at(60, 1000, "A large one", 36) + box, b"/MediaBox [0 0 1440 1080]")))
        self.assertEqual(made.size, (720, 540))
        self.assertEqual([made.box(next(s for s in made.shapes(i) if not made.text(s))) for i in range(4)], [[0, 500, 40, 40]] * 2 + [[180, 365, 40, 40], [0, 520, 20, 20]])
        self.assertEqual([made.looks(made.find(t, i))[0][1]["sz"] for i, t in ((2, "A small one"), (3, "A large one"))], ["1800", "1800"])

    def test_what_fills_a_page_is_its_ground(self):
        data = book((b".9 .95 1 rg 0 0 720 540 re f 0 g " + at(60, 470, "On a light blue", 24), SCREEN))
        made = self.deck(data)
        self.assertEqual(made.slides[0].find("p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr", SPACES).get("val"), "E6F2FF")
        self.assertEqual(len(made.shapes()), 1)
        self.alike(data)
        # A picture as well.
        made = self.deck(scene(b"q 240 0 0 340 0 0 cm /Im Do Q " + at(20, 300, "On a picture")))
        self.assertEqual((made.slides[0].find("p:cSld/p:bg/p:bgPr/a:blipFill", SPACES) is not None, len(made.shapes()), len(made.media())), (True, 1, 1))

    def test_some_of_the_pages(self):
        data = book(*((at(20, 300, t), b"") for t in ("One", "Two", "Three")))
        self.assertEqual([self.deck(data, Pages=pages).slides.__len__() for pages in ([], [3], [3, 1])], [3, 1, 2])
        made = self.deck(data, Pages=[3, 1])
        self.assertEqual([made.texts(i) for i in (0, 1)], [["Three"], ["One"]])

    def test_empty_pages_stay(self):
        made = self.deck(book((b"", b""), (at(20, 300, "Words"), b"")))
        self.assertEqual([made.shapes(i).__len__() for i in (0, 1)], [0, 1])

    def test_recognized_text_takes_the_place_of_the_scan(self):
        paper = picture(120, 170, b"\xf0" * 20400, b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        data = scene(b"q 240 0 0 340 0 0 cm /Im Do Q 3 Tr " + flow(TWICE, y=310), dict(image=paper))
        made = self.deck(data)
        self.assertEqual((made.texts(), made.media()), ([TWICE], []))
        self.stands(data)


class TestTables(Showing):
    def test_lines_make_a_table(self):
        across, down = [20, 90, 150, 220], [300, 280, 260, 240]
        rows = [("Year", "Heating", "Water"), ("2024", "12,450", "3,100"), ("2025", "11,020", "2,990")]
        content = said(20, 320, "The costs of each year") + b"0.8 0.9 1 rg 20 280 200 20 re f 0 g " + grid(across, down)
        for i, row in enumerate(rows):
            content += b"".join(said(x + 4, down[i] - 14, text, font=b"/T 10 Tf" if i else b"/B 10 Tf") for x, text in zip(across, row))
        data = book(content + said(20, 215, "They went down."))
        made = self.deck(data)
        self.assertEqual(made.tables(), [[[dict(Text=t, Ground="CCE6FF") if i == 0 else dict(Text=t) for t in row] for i, row in enumerate(rows)]])
        table, = made.shapes(0, "graphicFrame")
        self.assertEqual((made.box(table), [int(c.get("w")) / 12700 for c in table.iter(tag("a:gridCol"))], [int(r.get("h")) / 12700 for r in table.iter(tag("a:tr"))]), ([20, 40, 200, 60], [70, 60, 70], [20] * 3))
        self.assertEqual({int(e.get("w")) for e in table.iter(tag("a:lnT"))}, {6350})
        self.stands(data)
        self.alike(data)

    def test_cells_can_reach_over_others(self):
        lines = b".5 w 20 300 200 -80 re S 20 280 m 220 280 l S 20 260 m 220 260 l S 100 240 m 220 240 l S 100 280 m 100 220 l S 160 280 m 160 220 l S "
        texts = ((80, 286, "Over all of them"), (24, 266, "Left"), (24, 250, "Two rows"), (104, 266, "A"), (164, 266, "B"), (104, 246, "C"), (164, 246, "D"), (104, 226, "E"), (164, 226, "F"))
        data = book(lines + b"".join(said(x, y, text) for x, y, text in texts))
        made = self.deck(data)
        self.assertEqual(made.tables(), [[[dict(Text="Over all of them", Wide=3)], [dict(Text="Left"), dict(Text="A"), dict(Text="B")],
                                          [dict(Text="Two rows", High=2), dict(Text="C"), dict(Text="D")], [dict(Text="E"), dict(Text="F")]]])
        self.stands(data)
        self.alike(data)

    def test_a_cell_that_its_text_fills(self):
        # Another program needs a little more room for the same letters.
        text = "As wide as this"
        data = book(grid([20, 24 + pymupdf.get_text_length(text, "helv", 10), 200], [300, 286, 272]) + b"".join(at(x, y, t) for x, y, t in ((22, 290, text), (22, 276, "Narrow"), (110, 290, "One"), (110, 276, "Two"))))
        made = self.deck(data)
        cell = next(c for c in made.slides[0].iter(tag("a:tc")) if made.text(c) == text).find("a:tcPr", SPACES)
        self.assertLess(int(cell.get("marR")), 12700)
        self.stands(data)

    def test_turned_texts_in_cells(self):
        data = book(grid([20, 60, 120, 200], [300, 230, 200]) + b"BT /T 10 Tf 0 1 -1 0 44 236 Tm (Upwards) Tj ET\nBT /T 10 Tf .7071 .7071 -.7071 .7071 76 240 Tm (Aslant) Tj ET\n" + at(130, 260, "Flat") +
                    b"".join(at(x, 212, t) for x, t in ((24, "a"), (64, "b"), (130, "c"))))
        made = self.deck(data)
        cell = next(c for c in made.slides[0].iter(tag("a:tc")) if made.text(c) == "Upwards")
        self.assertEqual(cell.find("a:tcPr", SPACES).get("vert"), "vert270")
        # Cells cannot turn their text by any other angle.
        self.assertEqual(round(made.turned(made.holder("Aslant")), 1), 315)
        self.stands(data, most=3)

    def test_drawings_on_the_colors_of_a_table(self):
        across, down = [20, 80, 140, 200], [300, 260, 220]
        ground = b"".join(b".9 .9 .95 rg %g %g 60 40 re f " % (x, y) for x in across[:3] for y in down[1:])
        texts = b"0 g " + b"".join(at(x + 4, y + 30, t, 8) for x, y, t in zip(across[:3] * 2, [260] * 3 + [220] * 3, "abcdef"))
        made = self.deck(book(ground + grid(across, down) + b"2 w 1 0 0 RG 30 230 m 110 280 l 190 230 l S " + texts))
        self.assertEqual([local(s) for s in made.shapes()], ["graphicFrame", "sp"])
        self.alike(self.source.read_bytes())

    def test_the_lines_of_a_chart_are_no_table(self):
        # Bars that go across them.
        lines = b".7 G .5 w " + b"".join(line(40, y, 200) for y in range(100, 220, 20)) + line(40, 100, 40, 200) + line(200, 100, 200, 200)
        bars = b".2 .4 .8 rg 60 100 20 70 re f 100 100 20 90 re f 140 100 20 35 re f 0 g "
        data = book(lines + bars + b"".join(at(24, 97 + 20 * i, str(20 * i), 8) for i in range(6)) + b"".join(at(64 + 40 * i, 88, t, 8) for i, t in enumerate("XYZ")))
        made = self.deck(data)
        self.assertEqual(made.tables(), [])
        self.alike(data)


class TestFigures(Showing):
    def test_pictures_stay_as_they_are(self):
        jpeg = saved(photo(), "JPEG", quality=85)
        data = scene(b"q 80 0 0 40 20 200 cm /Im Do Q q 60 20 -20 60 140 200 cm /Ph Do Q", dict(photo=picture(120, 120, jpeg, b"/ColorSpace /DeviceRGB /BitsPerComponent 8", b"/DCTDecode")), forms=b"/Ph @photo")
        made = self.deck(data)
        self.assertEqual([(local(s), made.box(s)) for s in made.shapes()][0], ("pic", [20, 100, 80, 40]))
        self.assertEqual(len(made.media()), 2)
        self.assertIn(jpeg, made.media())
        self.alike(data)

    def test_drawings_become_shapes(self):
        data = book(b".2 .5 .8 rg 20 280 60 40 re f 1 0 0 RG 2 w 100 280 60 40 re S [6 3] 0 d 20 240 m 200 240 l S [] 0 d 0 .6 0 rg 20 180 m 60 220 100 220 140 180 c h f")
        made = self.deck(data)
        self.assertEqual([s.find("p:spPr/a:prstGeom", SPACES).get("prst") if s.find("p:spPr/a:prstGeom", SPACES) is not None else "own" for s in made.slides[0].iter(tag("p:sp"))], ["rect", "rect", "line", "own"])
        self.alike(data)

    def test_boxes_hold_their_text(self):
        data = book(b"1 .95 .8 rg .5 .3 0 RG 1 w " + rounded(20, 200, 220, 260, more=b"B") + b"0 g " + at(32, 226, "A text in a box", 12))
        made = self.deck(data)
        group, = made.shapes()
        self.assertEqual(local(group), "grpSp")
        box, text = group.iter(tag("p:sp"))
        self.assertEqual((box.find("p:spPr/a:solidFill/a:srgbClr", SPACES).get("val"), made.text(text)), ("FFF2CC", "A text in a box"))
        self.stands(data)
        self.alike(data)

    def test_a_line_of_many_pieces(self):
        # Some programs draw each dash as a narrow box, and its first piece apart.
        dashes = b"".join(b"%g 200 .24 .72 re f %g 200 3.4 .72 re f " % (x, x + .24) for x in range(20, 180, 8))
        data = book(dashes + at(20, 300, "Above it"))
        self.deck(data)
        self.alike(data, most=.0005)

    def test_formulas_are_drawings_in_their_text(self):
        content, room = fraction(65, 250, "a + b", "2c")
        data = scene(flow(SENTENCE, y=310) + at(20, 250, "So it is") + content + at(65 + room + 2.8, 250, "for each of them."))
        made = self.deck(data)
        said = made.text(made.find("So it is"))
        self.assertTrue(said.startswith("So it is") and said.endswith("for each of them.") and "\u00a0" in said, said)
        self.assertEqual([e.get("descr") for e in made.slides[0].iter(tag("p:cNvPr")) if e.get("descr")], ["(a + b)/(2c)"])
        self.alike(data)

    def test_texts_of_a_drawing_stand_apart(self):
        # Labels in one line, and some far below each other.
        axis = b"1 w " + line(40, 100, 220) + b"".join(line(40 + 60 * i, 97, 40 + 60 * i, 103) for i in range(4))
        data = book(axis + b"".join(at(58 + 60 * i, 86, t, 9) for i, t in enumerate(("low", "middle", "high"))))
        made = self.deck(data)
        self.assertEqual(sorted(made.texts()), ["high", "low", "middle"])
        self.stands(data)


class TestLinksAndComments(Showing):
    def test_links_lead_where_they_did(self):
        data = book(at(20, 300, "To a page of the web") + at(20, 270, "To the second page"), at(20, 300, "Here it is"))
        made = self.deck(data, dict(Do="link", Text="To a page of the web", Link=dict(Target=dict(Address="https://example.com/a"))), dict(Do="link", Text="To the second page", Link=dict(Target=dict(Page=2, Place=[0, 85]))))
        targets = made.targets(made.parts[0])
        found = {made.text(p): [targets[h.get(tag("r:id"))] for h in p.iter(tag("a:hlinkClick"))] for p in made.slides[0].iter(tag("a:p"))}
        self.assertEqual(found, {"To a page of the web": ["https://example.com/a"], "To the second page": [made.parts[1]]})

    def test_comments_keep_their_places_and_answers(self):
        data = book(flow(TWICE, y=310) + at(20, 250, "The second one says something."))
        steps = [dict(Do="author", Text="Ann"), dict(Do="mark", Text="second one", Comment=dict(Kind="Highlight", Text="Which one?", Color="FFEE00")), dict(Do="author", Text="Ben"), dict(Do="reply", At=1, Index=0, Text="The one below."),
                 dict(Do="comment", At=1, Comment=dict(Kind="Note", Place=[130, 85], Text="What does it say?"))]
        made = self.deck(data, *steps)
        self.assertEqual(made.remarks(), [("Ann", "Which one?", None), ("Ben", "The one below.", 0), ("Ben", "What does it say?", None)])
        self.assertEqual(made.looks(made.find("second one")), [("The ", PLAIN), ("second one", dict(PLAIN, ground="FFEE00")), (" says something.", PLAIN)])
        without = self.deck(data, *steps, Comments=False)
        self.assertEqual((without.remarks(), len(without.looks(without.find("second one")))), ([], 1))

    def test_values_of_fields_are_text(self):
        fields = [dict(Kind="Text", Name="name", Area=[60, 91, 100, 14], Value="Anna"), dict(Kind="Check", Name="yes", Area=[20, 120, 12, 12], Checked=True)]
        made = self.deck(book(flow(TWICE, y=310) + at(20, 240, "Name:")), dict(Do="field", At=1, Fields=fields))
        self.assertIn("Anna", " ".join(made.texts()).split())


class TestRefusals(Showing):
    def test_a_file_that_nobody_may_copy(self):
        data = encrypted(pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_PERM_PRINT, book(flow(TWICE, y=310)))
        self.converted("slides", data, (), "UnauthorizedAccessException", {}, password="reader")
        self.assertEqual(Deck(self.converted("slides", data, (), None, {}, password="owner")).texts(), [TWICE])

    def test_pages_that_are_not_there(self):
        data = book(flow(TWICE, y=310))
        self.deck(data, Pages=[2], fail="ArgumentOutOfRangeException")
        self.deck(data, Pages=[1, 1], fail="ArgumentException")
