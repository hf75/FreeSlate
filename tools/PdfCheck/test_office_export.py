"""Links and bookmarks of PDF files made from Word, PowerPoint and Excel files."""
from io import BytesIO
import subprocess
import unittest

import pymupdf as mu
import pypdf

import test_pdf as core
from office_files import book, deck, field, note, open_document, paragraph, rows, run, shape, word

ADDRESSES = ("https://example.com/a?b=1&amp;c=2", "https://b\u00fccher.example/gr\u00f6\u00dfe b%20c%zz#\u00fc", "C:\\Files\\a b.txt", "..\\up\\x.docx",
             "mailto:someone@example.com", "\\\\server\\share\\x.txt", "javascript:alert(1)", "http://example.com?q=1", "file:///C:\\\\a\\\\b.txt")
WRITTEN = ("https://example.com/a?b=1&c=2", "https://xn--bcher-kva.example/gr%C3%B6%C3%9Fe%20b%20c%25zz#%C3%BC", "file:///C:/Files/a%20b.txt", "../up/x.docx",
           "mailto:someone@example.com", "file://server/share/x.txt", None, "http://example.com/?q=1", "file:///C:/a/b.txt")


def link(content, address=None, place=None, tip=None):
    """A hyperlink of a text to an address of the list or a bookmark."""
    given = {"r:id": None if address is None else f"L{address}", "w:anchor": place, "w:tooltip": tip}
    return f'<w:hyperlink{"".join(f" {k}={chr(34)}{v}{chr(34)}" for k, v in given.items() if v is not None)}>{content}</w:hyperlink>'


def mark(name, content, number):
    return f'<w:bookmarkStart w:id="{number}" w:name="{name}"/>{content}<w:bookmarkEnd w:id="{number}"/>'


def heading(text, level):
    return paragraph(run(text), f'<w:pStyle w:val="H{level}"/>')


def table(*cells):
    return (f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>{"<w:gridCol w:w=" + chr(34) + "4000" + chr(34) + "/>" * len(cells)}</w:tblGrid>'
            f'<w:tr>{"".join(f"<w:tc><w:tcPr/>{c}</w:tc>" for c in cells)}</w:tr></w:tbl>')


BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'


class TestOfficeExport(unittest.TestCase):
    setUp = core.TestImport.setUp

    def export(self, data, kind, *options):
        """The PDF of an Office file, which other readers have to open without any repair."""
        source = self.out / f"source.{kind}"
        source.write_bytes(data)
        target = self.out / f"export-{len(list(self.out.glob('export-*.pdf')))}.pdf"
        p = subprocess.run([*core.CHECK, "office-pdf", source, target, *options], capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        result = target.read_bytes()
        self.assertEqual((result.count(b"startxref\n"), result.count(b"%%EOF")), (1, 1))
        reader = pypdf.PdfReader(BytesIO(result), strict=True)
        self.assertEqual(len(reader.xref[0]) + len(reader.xref_objStm) + 1, reader.trailer["/Size"])
        opened = mu.open(stream=result, filetype="pdf")
        self.addCleanup(opened.close)
        self.assertFalse(opened.is_repaired)
        for page in reader.pages:
            for note in page.get("/Annots", ()):
                note = note.get_object()
                self.assertEqual((note["/Subtype"], note["/F"], list(note["/Border"])), ("/Link", 4, [0, 0, 0]))
                self.assertIsInstance(page["/Annots"][0], pypdf.generic.IndirectObject)
        return result, opened

    def links(self, page):
        """What the links of a page stand over and lead to: an address, or the number of a page from one."""
        pdf, found = page.parent, []
        for note in page.annot_xrefs():
            kind, target = pdf.xref_get_key(note[0], "A/URI")
            if kind == "null":
                target = 1 + next(p.number for p in pdf if p.xref == int(pdf.xref_get_key(note[0], "Dest")[1].strip("[").split()[0]))
            box = [float(v) for v in pdf.xref_get_key(note[0], "Rect")[1].strip("[]").split()]
            # Without the letters beside it that touch it.
            found.append((" ".join(page.get_textbox(mu.Rect(box) * page.transformation_matrix + (1, 1, -1, -1)).split()), target))
        return found

    def test_text(self):
        body = (paragraph(run("Before ") + link(run("plain"), 0, tip="A tip") + run(" after"))
                + paragraph(run("Runs: ") + link(run("one ") + run("bold ", "<w:b/>") + run("big", '<w:sz w:val="40"/>'), 1))
                + paragraph(link(run("many words " * 12), 2)) + paragraph(link(run("up"), 3) + run(" and ") + link(run("mail"), 4))
                + paragraph(link(run("share"), 5)) + paragraph(link(run("script"), 6) + link(run("root "), 7) + link(run("doubled"), 8)) + paragraph(run("Field: ") + field('HYPERLINK "https://example.com/field"', "field"))
                + table(paragraph(link(run("cell"), 0))) + paragraph(run("end")))
        result, pdf = self.export(word(body, ADDRESSES, paragraph(link(run("footer"), 4))), "docx")
        found = self.links(pdf[0])
        # The two lines of one link.
        self.assertEqual((found[3][1], found[3][0] + " " + found[4][0]), (found[4][1], "many words " * 11 + "many words"))
        found[3:5] = [("lines", found[3][1])]
        self.assertEqual(found, [
            ("footer", WRITTEN[4]), ("plain", WRITTEN[0]), ("one bold big", WRITTEN[1]), ("lines", WRITTEN[2]),
            ("up", WRITTEN[3]), ("mail", WRITTEN[4]), ("share", WRITTEN[5]), ("root", WRITTEN[7]), ("doubled", WRITTEN[8]), ("field", "https://example.com/field"), ("cell", WRITTEN[0])])
        notes = [a.get_object() for a in pypdf.PdfReader(BytesIO(result)).pages[0]["/Annots"]]
        # What says where a link leads: its tip, else its text.
        self.assertEqual([n["/Contents"] for n in notes][:5], ["footer", "A tip", "one bold big", ("many words " * 8)[:-7], "words " + "many words " * 3 + "many words"])
        # As high as its line, however small its own letters are.
        rect = pdf[0].get_links()[2]["from"]
        self.assertGreater(rect.height, 20)

    def test_places(self):
        body = (paragraph(link(run("other case"), place="TARGET")) + paragraph(link(run("Entry") + "<w:r><w:tab/></w:r>" + run("2"), place="target"))
                + paragraph(run("see ") + field("REF target \\h", "Goal")) + paragraph(run("see ") + field("REF target", "Goal"))
                + paragraph(run("page ") + field("PAGEREF cell \\h", "2")) + paragraph(link(run("nowhere"), place="missing")) + paragraph(link(run("top"), place="_top"))
                + BREAK + paragraph(run("A line")) + paragraph(run("before ") + mark("target", run("Goal"), 1)) + table(paragraph(mark("cell", run("In a cell"), 2)))
                + paragraph(link(run("back"), place="start")) + BREAK + paragraph(run("end")))
        body = paragraph(mark("start", run("Start"), 3)) + body
        _, pdf = self.export(word(body), "docx")
        self.assertEqual(self.links(pdf[0]), [("other case", 2), ("Entry 2", 2), ("Goal", 2), ("2", 2), ("top", 1)])
        self.assertEqual(self.links(pdf[1]), [("back", 1)])
        lines = {w[4]: w[1] for w in pdf[1].get_text("words")}
        first = pdf[0].get_links()
        for at, said in ((0, "Goal"), (1, "Goal"), (2, "Goal"), (3, "cell")):
            self.assertLess(abs(first[at]["to"].y - lines[said]), 4, said)
        self.assertEqual(first[4]["to"], (0, 0))

    def test_notes(self):
        own = lambda kind: f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:{kind}Ref/></w:r>'
        said = lambda kind, text: paragraph(own(kind) + run(" " + text))
        body = (paragraph(run("Some") + note(1) + run(" words with") + note(2, properties="") + run("out a look") + note(1, "endnote") + run(" of its own"))
                + BREAK + paragraph(run("Later") + note(3)))
        notes = {"footnote": [said("footnote", "First"), said("footnote", "Second") + said("footnote", "more"), said("footnote", "Third")],
                 "endnote": [said("endnote", "Last")]}
        _, pdf = self.export(word(body, notes=notes), "docx")
        self.assertEqual(self.links(pdf[0]), [("1", 1), ("2", 1), ("i", 2)])
        self.assertEqual(self.links(pdf[1]), [("3", 2)])
        for page, at, lead, line in ((0, 0, 0, "First"), (0, 1, 0, "Second"), (0, 2, 1, "Last"), (1, 0, 1, "Third")):
            to = pdf[page].get_links()[at]["to"]
            place = next(w for w in pdf[lead].get_text("words") if w[4] == line)
            self.assertLess(abs(to.y - place[1]), 3, line)
            self.assertLess(to.x, place[0])

    def test_places_in_shapes(self):
        box = lambda number, content, turn=0, width=200: (
            f'<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="{width * 12700}" cy="762000"/>'
            f'<wp:docPr id="{number}" name="B{number}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData '
            'uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            f'<wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm rot="{turn * 60000}"><a:off x="0" y="0"/><a:ext cx="{width * 12700}" cy="762000"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>'
            '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')
        counted = field("SEQ Figure", "1").replace("<w:t ", '<w:t x="" ', 1).replace('<w:r><w:t x=""', '<w:bookmarkStart w:id="9" w:name="counted"/><w:r><w:t')
        body = (paragraph(run("see ") + field("REF caption \\h", "Figure 1") + run(" and ") + link(run("turned"), place="turned") + run(" and ")
                          + link(run("one ") + box(3, paragraph(""), width=60) + run(" two"), 1) + run(" and ") + link(run("counted"), place="counted"))
                + BREAK + paragraph(run("A line")) + paragraph(run("Picture ") + counted + '<w:bookmarkEnd w:id="9"/>')
                + paragraph(box(1, paragraph(run("Above")) + paragraph(mark("caption", run("Figure 1"), 1) + run(": all")) + paragraph(link(run("web"), 0))))
                + paragraph(box(2, paragraph(mark("turned", run("Round"), 2)), turn=180)))
        _, pdf = self.export(word(body, ADDRESSES), "docx")
        self.assertEqual(self.links(pdf[0]), [("Figure 1", 2), ("turned", 2), ("one two", WRITTEN[1]), ("counted", 2)])
        self.assertGreater(pdf[0].get_links()[2]["from"].width, 100)
        self.assertEqual(self.links(pdf[1]), [("web", WRITTEN[0])])
        words = {w[4]: mu.Rect(w[:4]) for w in pdf[1].get_text("words")}
        caption, turned, counted = (k["to"] for k in pdf[0].get_links() if "page" in k)
        self.assertLess(abs(caption.y - words["Figure"].y0), 4)
        self.assertLess(abs(counted.y - words["Picture"].y0), 4)
        # The first letter's place is at the right and at the bottom.
        self.assertLess(abs(turned.y - words["Round"].y1), 4)
        self.assertLess(abs(turned.x + 3 - words["Round"].x1), 4)

    def test_headings(self):
        body = (heading("One", 1) + heading("First part", 2) + heading("Deep", 4) + heading("Sec\u00adond part", 2) + heading("", 1) + heading("  ", 1)
                + table(heading("In a table", 1)) + BREAK + paragraph(run("Level alone"), '<w:outlineLvl w:val="2"/>') + heading("Two", 1)
                + paragraph(run("tab") + "<w:r><w:tab/><w:br/></w:r>" + run("break"), '<w:pStyle w:val="H9"/>') + heading("\u00c4\u20ac\u4e2d\U0001f600", 1))
        data = word(body)
        result, pdf = self.export(data, "docx")
        self.assertEqual([e[:3] for e in pdf.get_toc()], [
            [1, "One", 1], [2, "First part", 1], [3, "Deep", 1], [2, "Second part", 1], [3, "Level alone", 2], [1, "Two", 2], [2, "tab break", 2],
            [1, "\u00c4\u20ac\u4e2d\U0001f600", 2]])
        top = pypdf.PdfReader(BytesIO(result)).trailer["/Root"]["/Outlines"]
        self.assertEqual(("/Count" in top, top["/First"]["/Count"], top["/First"]["/First"]["/Count"], "/Count" in top["/Last"]), (False, -2, -1, False))
        for level, title, number, place in pdf.get_toc(simple=False):
            where = next(w[1] for w in pdf[number - 1].get_text("words") if title.startswith(w[4].replace("\u00ad", "")))
            self.assertLess(abs(place["to"].y - where), 4, title)
        # Without them the file is what the graphics backend writes.
        plain, pdf = self.export(data, "docx", "--without-bookmarks")
        self.assertEqual((pdf.get_toc(), pypdf.PdfReader(BytesIO(plain)).trailer["/Root"].get("/Outlines")), ([], None))
        self.assertEqual([p.get_text() for p in pdf], [p.get_text() for p in mu.open(stream=result)])

    def test_turned_text(self):
        body = (paragraph(link(run("down the page"), 0)) + paragraph(run("and ") + link(run("inside"), place="there")) + BREAK
                + heading("Head", 1) + paragraph(run("line")) + paragraph(mark("there", run("Goal"), 1)))
        _, pdf = self.export(word(body, ADDRESSES, page='<w:pgSz w:w="12240" w:h="15840"/><w:textDirection w:val="tbRl"/>'), "docx")
        self.assertEqual(self.links(pdf[0]), [("down the page", WRITTEN[0]), ("inside", 2)])
        box = pdf[0].get_links()[0]["from"]
        self.assertGreater(box.height, 2 * box.width)
        goal = next(mu.Rect(w[:4]) for w in pdf[1].get_text("words") if w[4] == "Goal")
        self.assertLess(abs(pdf[0].get_links()[1]["to"].y - goal.y0), 4)

    def slides(self):
        jump = lambda what: f'<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump={what}"/>'
        to = lambda number: f'<a:hlinkClick r:id="S{number}" action="ppaction://hlinksldjump"/>'
        text = lambda said, inner="", look="": f'<a:r><a:rPr lang="en-US" sz="1800"{look}>{inner}</a:rPr><a:t>{said}</a:t></a:r>'
        web = lambda number, tip="": f'<a:hlinkClick r:id="L{number}"{f" tooltip={chr(34)}{tip}{chr(34)}" if tip else ""}/>'
        group = ('<p:grpSp><p:nvGrpSpPr><p:cNvPr id="30" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="6350000" y="5080000"/>'
                 '<a:ext cx="1270000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="2540000"/></a:xfrm></p:grpSpPr>'
                 + shape(31, 100, 100, 100, 100, link=web(3)) + '</p:grpSp>')
        first = (shape(2, 20, 20, 300, 40, text("The ") + "<a:br/>" + text("title"), 'type="title"')
                 + shape(3, 20, 100, 200, 30, text("web ", web(0, "A tip")) + text("bold", web(0, "A tip"), ' b="1"') + text(" plain"))
                 + shape(4, 400, 100, 200, 50, "turned", link=web(1), turn=90) + shape(5, 20, 150, 100, 30, "three", link=to(3))
                 + shape(6, 20, 200, 100, 30, "next", link=jump("nextslide")) + shape(7, 20, 250, 100, 30, "last", link=jump("lastslide"))
                 + shape(8, 20, 300, 100, 30, "back", link=jump("previousslide")) + shape(9, 20, 350, 100, 30, "end", link=jump("endshow"))
                 + shape(10, 20, 400, 100, 30, text("both ", web(4)) + text("ways"), link=to(2)) + group)
        return [first, shape(2, 20, 20, 300, 40, "Second", 'type="ctrTitle"'), "", shape(2, 20, 20, 300, 40, "Fourth", 'type="title"') + shape(3, 20, 100, 100, 30, "next", link=jump("nextslide"))]

    def test_slides(self):
        _, pdf = self.export(deck(self.slides(), ADDRESSES), "pptx")
        self.assertEqual([e[:3] for e in pdf.get_toc()], [[1, "The title", 1], [1, "Second", 2], [1, "Slide 3", 3], [1, "Fourth", 4]])
        self.assertEqual(self.links(pdf[0]), [
            ("web bold", WRITTEN[0]), ("turned", WRITTEN[1]), ("three", 3), ("next", 2), ("last", 4), ("both ways", 2), ("both", WRITTEN[4]), ("", WRITTEN[3])])
        self.assertEqual([self.links(p) for p in list(pdf)[1:]], [[], [], []])
        found = pdf[0].get_links()
        for at, box in ((1, (475, 25, 525, 225)), (2, (20, 150, 120, 180)), (7, (550, 450, 600, 500))):
            for a, b in zip(found[at]["from"], box):
                self.assertAlmostEqual(a, b, delta=0.1)

    def test_hidden_slides(self):
        data = deck(self.slides(), ADDRESSES, hidden=(2, 4))
        _, pdf = self.export(data, "pptx")
        self.assertEqual([e[:3] for e in pdf.get_toc()], [[1, "The title", 1], [1, "Slide 3", 2]])
        # The slide the text's shape leads to is not there.
        self.assertEqual([t for t in self.links(pdf[0]) if t[0] in ("three", "next", "last", "both ways")], [("three", 2), ("next", 2), ("last", 2)])
        _, pdf = self.export(data, "pptx", "--hidden")
        self.assertEqual((len(pdf), len(pdf.get_toc()), dict(self.links(pdf[0]))["both ways"]), (4, 4, 2))

    def sheets(self):
        cells = {"A1": "start", "B2": "cell", "B4": "a text much wider than the cell it stands in", "B6": "other sheet", "B8": "later page", "B10": "range",
                 "B13": ('HYPERLINK("https://example.com/formula","formula")', "formula"), "B14": ('HYPERLINK("#\'Second sheet\'!A1","place")', "place"),
                 "B15": ('IF(TRUE,HYPERLINK("#Named","name"))', "name"), "B16": ('HYPERLINK(D1&amp;"x","built")', "built"), "D1": "https://example.com/", "B18": "merged",
                 "B20": "nowhere", "A60": "Later"}
        links = ('<hyperlink ref="B2" r:id="L0" tooltip="A tip"/><hyperlink ref="B4" r:id="L1"/><hyperlink ref="B6" location="\'Second sheet\'!C5"/><hyperlink ref="B8" location="A60"/>'
                 '<hyperlink ref="B10:C11" r:id="L2"/><hyperlink ref="B18" r:id="L3"/><hyperlink ref="B20" location="Missing!A1"/>')
        first = (f'{rows(cells)}<mergeCells count="1"><mergeCell ref="B18:C19"/></mergeCells><hyperlinks>{links}</hyperlinks>'
                 '<rowBreaks count="1" manualBreakCount="1"><brk id="40" max="16383" man="1"/></rowBreaks>')
        return [("First", first), ("Second sheet", rows({"A1": "Second", "C5": "Target"}))]

    def test_sheets(self):
        _, pdf = self.export(book(self.sheets(), ADDRESSES, names=[("Named", None, "'Second sheet'!$C$5")]), "xlsx")
        self.assertEqual([e[:3] for e in pdf.get_toc()], [[1, "First", 1], [1, "Second sheet", 3]])
        self.assertEqual(sorted(self.links(pdf[0]), key=str), sorted([
            ("cell", WRITTEN[0]), ("a text much wider than the cell it stands in", WRITTEN[1]), ("other sheet", 3), ("later page", 2), ("range", WRITTEN[2]),
            ("formula", "https://example.com/formula"), ("place", 3), ("name", 3), ("built", "https://example.com/x"), ("merged", WRITTEN[3])], key=str))
        found = {self.links(pdf[0])[i][0]: k for i, k in enumerate(pdf[0].get_links())}
        second = {w[4]: mu.Rect(w[:4]) for w in pdf[2].get_text("words")}
        self.assertLess(abs(found["other sheet"]["to"].y - second["Target"].y0), 6)
        self.assertLess(abs(found["place"]["to"].y - second["Second"].y0), 6)
        self.assertLess(abs(found["name"]["to"].y - second["Target"].y0), 6)
        one, wide = found["cell"]["from"], found["merged"]["from"]
        self.assertAlmostEqual(wide.width, 2 * one.width, delta=1)
        self.assertAlmostEqual(wide.height, 2 * one.height, delta=1)
        self.assertAlmostEqual(found["range"]["from"].width, 2 * one.width, delta=1)

    def test_sheet_from_right_to_left(self):
        cells = rows({"B2": "cell", "E4": "a text much wider than the cell it stands in"})
        sheet = ('<sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews>' + cells
                 + '<hyperlinks><hyperlink ref="B2" r:id="L0"/><hyperlink ref="E4" r:id="L1"/></hyperlinks>')
        _, pdf = self.export(book([("Only", sheet)], ADDRESSES), "xlsx")
        self.assertEqual(pdf.get_toc(), [])
        self.assertEqual(self.links(pdf[0]), [("cell", WRITTEN[0]), ("a text much wider than the cell it stands in", WRITTEN[1])])
        self.assertGreater(pdf[0].get_links()[0]["from"].x0, 300)

    def test_print_titles(self):
        sheet = (rows({"A1": "title", "A2": "one", "A60": "sixty"}) + '<hyperlinks><hyperlink ref="A1" r:id="L0"/><hyperlink ref="A60" location="A1"/></hyperlinks>'
                 '<rowBreaks count="1" manualBreakCount="1"><brk id="40" max="16383" man="1"/></rowBreaks>')
        _, pdf = self.export(book([("Only", sheet)], ADDRESSES, names=[("_xlnm.Print_Titles", 0, "Only!$1:$1")]), "xlsx")
        self.assertEqual([self.links(p) for p in pdf], [[("title", WRITTEN[0])], [("title", WRITTEN[0]), ("sixty", 1)]])

    def test_areas_of_pictures(self):
        """The parts of a picture that lead somewhere, in the order of the file: of two that overlap the first counts, so it lies on top."""
        picture = mu.Pixmap(mu.csRGB, mu.IRect(0, 0, 40, 20))
        picture.clear_with(200)
        # The areas are measured on the picture in its own size.
        picture.set_dpi(10, 10)
        address = lambda number: f'xlink:type="simple" xlink:href="https://example.com/{number}"'
        areas = (f'<draw:area-rectangle {address(1)} svg:x="0cm" svg:y="0cm" svg:width="2cm" svg:height="2cm"/><draw:area-circle {address(2)} svg:cx="5cm" svg:cy="2cm" svg:r="1cm"/>'
                 f'<draw:area-polygon {address(3)} svg:x="7cm" svg:y="1cm" svg:width="2cm" svg:height="3cm" svg:viewBox="0 0 200 300" draw:points="0,0 200,0 100,300"/>')
        framed = lambda more: (f'<draw:frame {more} svg:width="10.16cm" svg:height="5.08cm"><draw:image xlink:href="Pictures/a.png" xlink:type="simple"/><draw:image-map>{areas}</draw:image-map></draw:frame>')
        # The boxes of the areas in the picture, in centimeters.
        boxes = {1: (0, 0, 2, 2), 2: (4, 1, 6, 3), 3: (7, 1, 9, 4)}
        page = lambda content: f'<draw:page draw:name="own name">{content}</draw:page>'
        for kind, extension, body in (("graphics", "odg", page(framed('svg:x="1cm" svg:y="2cm"')) + page("")), ("presentation", "odp", page(framed('svg:x="1cm" svg:y="2cm"'))),
                                      ("text", "odt", f'<text:p>{framed("text:anchor-type=" + chr(34) + "as-char" + chr(34))}</text:p>')):
            with self.subTest(kind):
                _, pdf = self.export(open_document(kind, body, pictures=[("Pictures/a.png", picture.tobytes("png"))]), extension)
                left, top = pdf[0].get_image_info()[0]["bbox"][:2]
                found = {int(k["uri"][-1]): [round((v - o) / 72 * 2.54, 1) for v, o in zip(k["from"], (left, top, left, top))] for k in pdf[0].get_links()}
                self.assertEqual(found, {k: list(map(float, v)) for k, v in boxes.items()})
                if kind != "text":
                    self.assertEqual([e[1] for e in pdf.get_toc()], ["Page 1", "Page 2"] if kind == "graphics" else ["Slide 1"])

    def test_archive(self):
        body = heading("One", 1) + paragraph(link(run("web"), 0, tip="A tip")) + paragraph(link(run("inside"), place="there")) + paragraph(mark("there", run("Goal"), 1))
        plain, _ = self.export(word(body, ADDRESSES), "docx", "--archive", "--without-bookmarks")
        result, pdf = self.export(word(body, ADDRESSES), "docx", "--archive")
        self.assertEqual((self.links(pdf[0]), pdf.get_toc()), ([("web", WRITTEN[0]), ("inside", 1)], [[1, "One", 1]]))
        trailer = pypdf.PdfReader(BytesIO(result)).trailer
        self.assertEqual(len(trailer["/ID"]), 2)
        metadata = trailer["/Root"]["/Metadata"].get_data()
        self.assertIn(b"pdfaid:part", metadata)
        # The identifier the metadata names is still that of the file.
        self.assertIn(trailer["/ID"][0].original_bytes.hex(), metadata.decode("latin-1").replace("-", "").lower())
        self.assertNotIn("/Outlines", pypdf.PdfReader(BytesIO(plain)).trailer["/Root"])


if __name__ == "__main__":
    unittest.main()
