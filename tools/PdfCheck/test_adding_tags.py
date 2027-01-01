"""Tags for documents that have none: what their elements are, which content belongs to them, and that the pages stay what they were."""
from io import BytesIO
import json
import re
import subprocess
import unittest

import pymupdf
import pypdf

import test_pdf as core
from office_files import paragraph, run, word
from structure import structure
from test_access_rights import encrypted
from test_comparison import book, drawn, said
from test_content_editing import BELOW, LINES, SEAL, Content, marked, scene, tagged
from test_office_export import heading, link, table
from test_word_conversion import LONG, TWICE, flow, grid, line, noted

SMALL = b"/T 8 Tf"
BIG = b"/B 16 Tf"


def tight(text):
    """Without its blanks: programs often leave them out where a line ends."""
    return re.sub(r"\s", "", text)


def bare(data):
    """A file whose structure has been thrown away. The numbers of its content are still there."""
    writer = pypdf.PdfWriter(clone_from=pypdf.PdfReader(BytesIO(data)))
    for name in ("/StructTreeRoot", "/MarkInfo", "/Lang", "/Metadata"):
        writer.root_object.pop(name, None)
    result = BytesIO()
    writer.write(result)
    return result.getvalue()


class TestAddingTags(Content):
    def tag(self, data, *before, language=None, descriptions=None):
        """The elements of a file that gets some, how it looks and what it says having stayed the same."""
        step = dict(Do="tags", Text=language, **(dict(Values=descriptions) if descriptions is not None else {}))
        self.tags = self.edit(data, *before, step)
        self.told = self.report[-1]["Read"]
        self.assertEqual(self.report[-1]["Steps"][-1], "Add tags")
        document, self.root, _ = structure(self.tags)
        if not before:
            with pymupdf.open(stream=data) as old, pymupdf.open(stream=self.tags) as new:
                self.assertFalse(new.is_repaired)
                for number, (one, other) in enumerate(zip(old, new, strict=True), 1):
                    self.assertEqual(one.get_text("rawdict", flags=0)["blocks"], other.get_text("rawdict", flags=0)["blocks"])
                    for a, b in zip(self.pixels(data, number), self.pixels(self.tags, number)):
                        self.assertTrue((a == b).all())
        return document

    def ornaments(self, page=0):
        """What the ornaments of a page say."""
        reader = pypdf.PdfReader(BytesIO(self.tags))
        found, inside = [], None
        for operands, name in pypdf.generic.ContentStream(reader.pages[page].get_contents(), reader).operations:
            if name in (b"BDC", b"BMC") and operands[0] == "/Artifact":
                inside = [operands[1].get("/Type") if name == b"BDC" else None, ""]
                found.append(inside)
            elif name == b"EMC":
                inside = None
            elif name == b"Tj" and inside:
                inside[1] += str(operands[0])
        return [tuple(f) for f in found if f[1]]

    def test_a_page_of_text(self):
        content = (said(20, 310, "The title of the report", font=BIG) + flow(LONG, y=285) + said(20, 200, "A part of it", font=b"/B 12 Tf") + flow("A short text comes before a list:", y=184)
                   + b"".join(said(26, 168 - 14 * i, b"\x95") + said(38, 168 - 14 * i, text) for i, text in enumerate(("Apples", "Pears", "Plums")))
                   + said(20, 118, "Another part", font=b"/B 12 Tf") + b"".join(said(26, 102 - 14 * i, f"{i + 1}.") + said(40, 102 - 14 * i, text) for i, text in enumerate(("First", "Second")))
                   + said(20, 66, "The end of it."))
        data = book(content)
        document = self.tag(data, language="en-GB")
        bullets = " ".join(f"LI(Lbl'\x95' LBody'{t}')" for t in ("Apples", "Pears", "Plums"))
        numbers = " ".join(f"LI(Lbl'{i}.' LBody'{t}')" for i, t in ((1, "First"), (2, "Second")))
        self.assertEqual(tight(str(document)), tight(f"Document(H1'The title of the report' P'{LONG}' H2'A part of it' P'A short text comes before a list:' L({bullets}) H2'Another part' L({numbers}) P'The end of it.')"))
        self.assertEqual([e.attributes().get("/ListNumbering") for e in document.find("L")], ["/Disc", "/Decimal"])
        self.assertEqual((self.root["/Lang"], self.told), ("en-GB", dict(Headings=3, Paragraphs=8, Lists=2, Tables=0, Language="en-GB", Undescribed=[], Asked=[])))
        # Everything can go back, and be there again.
        out = self.edit(data, dict(Do="tags"), dict(Do="undo"))
        self.assertEqual(out, self.edit(data))
        out = self.edit(data, dict(Do="tags", Text="en-GB"), dict(Do="undo"), dict(Do="redo"))
        self.assertEqual(str(structure(out)[0]), str(document))

    def test_tables(self):
        across, down = [20, 90, 150, 220], [300, 280, 260, 240]
        rows = [("Year", "Heating", "Water"), ("2024", "12,450", "3,100"), ("2025", "11,020", "2,990")]
        content = said(20, 320, "The costs of each year") + b"0.8 0.9 1 rg 20 280 200 20 re f 0 g " + grid(across, down)
        # A program can draw all that stands in a row with one operator.
        for i, row in enumerate(rows):
            ways = [(across[k + 1] - across[k]) for k in range(2)]
            if i:
                sizes = [pymupdf.get_text_length(t, "helv", 10) for t in row]
                content += b"BT /T 10 Tf %d %d Td [(%s) %.3f (%s) %.3f (%s)] TJ ET " % (
                    across[0] + 4, down[i] - 14, row[0].encode(), -(ways[0] - sizes[0]) * 100, row[1].encode(), -(ways[1] - sizes[1]) * 100, row[2].encode())
            else:
                content += b"".join(said(x + 4, down[i] - 14, text, font=b"/B 10 Tf") for x, text in zip(across, row))
        document = self.tag(book(content + said(20, 215, "They went down.")))
        self.assertEqual(str(document), "Document(P'The costs of each year' Table(THead(TR(TH(P'Year') TH(P'Heating') TH(P'Water'))) TBody(TR(TD(P'2024') TD(P'12,450') TD(P'3,100')) "
                                        "TR(TD(P'2025') TD(P'11,020') TD(P'2,990')))) P'They went down.')")
        self.assertEqual({e.attributes().get("/Scope") for e in document.find("TH")}, {"/Column"})
        self.assertEqual(self.told["Tables"], 1)

    def test_cells_can_reach_over_others(self):
        lines = b".5 w 20 300 200 -80 re S 20 280 m 220 280 l S 20 260 m 220 260 l S 100 240 m 220 240 l S 100 280 m 100 220 l S 160 280 m 160 220 l S "
        texts = ((80, 286, "Over all of them"), (24, 266, "Left"), (24, 250, "Two rows"), (104, 266, "A"), (164, 266, "B"), (104, 246, "C"), (164, 246, "D"), (104, 226, "E"), (164, 226, "F"))
        document = self.tag(book(lines + b"".join(said(x, y, text) for x, y, text in texts)))
        spans = {e.text(): (e.attributes().get("/ColSpan", 1), e.attributes().get("/RowSpan", 1)) for e in document.find("TH", "TD")}
        self.assertEqual({k: v for k, v in spans.items() if v != (1, 1)}, {"Over all of them": (3, 1), "Two rows": (1, 2)})

    def test_what_goes_on_on_the_next_page(self):
        text = " ".join([LONG] * 3)
        heads = said(60, 555, "The report of the year", font=SMALL) + line(60, 548, 360)
        across = [60, 200, 360]
        row = lambda y, a, b, font=b"/T 10 Tf": said(64, y - 14, a, font=font) + said(204, y - 14, b, font=font)
        first, second = [500 - 20 * i for i in range(8)], [530 - 20 * i for i in range(5)]
        parts = [grid(across, first) + row(500, "Name", "Place", b"/B 10 Tf") + b"".join(row(y, f"Name {i}", f"Place {i}") for i, y in enumerate(first[1:-1])),
                 grid(across, second) + row(530, "Name", "Place", b"/B 10 Tf") + b"".join(row(y, f"Name {i}", f"Place {i}") for i, y in enumerate(second[1:-1], 10))]
        whole = flow(LONG, x=60, y=530, width=300) + b"".join(flow(LONG, x=60, y=480 - 50 * i, width=300) for i in range(7))
        lines = flow(text, x=60, y=110, width=300).splitlines(keepends=True)
        data = book(*((heads + page + said(200, 30, f"Page {n} of 4", font=SMALL), b"/MediaBox [0 0 420 595]") for n, page in enumerate((
            whole + b"".join(lines[:5]), flow(text, x=60, y=110 + 12 * 5 + 370, width=300).split(b"\n", 5)[5] + flow(LONG, x=60, y=300, width=300), flow(LONG, x=60, y=560 - 30, width=300) + parts[0], parts[1] + flow(LONG, x=60, y=400, width=300)), 1)))
        document = self.tag(data)
        self.assertEqual([e.text() for e in document.find("Table")[0].find("TH")], ["Name", "Place"])
        self.assertEqual(len(document.find("Table")), 1)
        self.assertEqual([e.text()[:6] for e in document.find("TR")], ["NamePl"] + [f"Name {i}"[:6] for i in (0, 1, 2, 3, 4, 5)] + ["Name 1"] * 3)
        self.assertEqual([tight(k.text()) for k in document.kids if k.role == "P"].count(tight(text)), 1)
        # Headers and footers are no content, nor are the names of the columns that stand there again.
        self.assertEqual(self.ornaments(0), [("/Pagination", "The report of the year"), ("/Pagination", "Page 1 of 4")])
        self.assertEqual(self.ornaments(3), [("/Pagination", "The report of the year"), ("/Pagination", "NamePlace"), ("/Pagination", "Page 4 of 4")])

    def test_pictures_and_drawings(self):
        content = (flow(LONG, y=320) + drawn(20, 200, 80, 40) + said(20, 188, "Figure 1: The sign", font=SMALL) + flow(TWICE, y=170) + b"1 0 0 rg 20 60 m 80 60 l 50 100 l f 0 0 1 rg 50 50 m 110 50 l 110 90 l 80 95 l f 0 g "
                   + flow("Something else follows.", y=30))
        document = self.tag(book(content), descriptions=["Four fields of color", "  "])
        self.assertEqual(tight(str(document)), tight(f"Document(P'{LONG}' Figure Caption(P'Figure 1: The sign') P'{TWICE}' Figure P'Something else follows.')"))
        first, second = document.find("Figure")
        self.assertEqual((first.entries["/Alt"], [round(float(v)) for v in first.attributes()["/BBox"]], "/Alt" in second.entries), ("Four fields of color", [20, 200, 100, 240], False))
        self.assertEqual([round(float(v)) for v in second.attributes()["/BBox"]], [20, 50, 110, 100])
        self.assertEqual((len(self.told["Asked"]), self.told["Undescribed"]), (2, self.told["Asked"][1:]))
        self.assertEqual(self.told["Asked"][0], dict(Page=1, Area=[20, 100, 100, 140]))

    def test_areas_are_those_of_the_page_that_is_turned(self):
        for rotation, unit in ((90, 1), (180, 2), (270, 1)):
            with self.subTest(rotation=rotation):
                w, h = 240, 340
                turn = {90: (0, 1, -1, 0, h / unit, 0), 180: (-1, 0, 0, -1, w / unit, h / unit), 270: (0, -1, 1, 0, 0, w / unit)}[rotation]
                document = self.tag(scene(b"%g %g %g %g %g %g cm %g 0 0 %g 0 0 cm\n" % (*turn, 1 / unit, 1 / unit) + LINES + BELOW + SEAL, rotation=rotation, unit=unit))
                self.assertEqual([k.role for k in document.kids], ["P", "P", "Figure"])
                x, y, r, t = map(float, document.find("Figure")[0].attributes()["/BBox"])
                # The picture is 60 points wide and 30 high.
                self.assertEqual((round((r - x) * unit), round((t - y) * unit)), (60, 30) if rotation == 180 else (30, 60))
                self.assertEqual(self.told["Undescribed"], [dict(Page=1, Area=[20, 130, 80, 160])])

    def test_links_fields_and_comments(self):
        notes = dict(web=b"<< /Type /Annot /Subtype /Link /Border [0 0 0] /Rect [20 296 76 310] /A << /S /URI /URI (http://example.org/) >> >>",
                     mark=marked(20, 262, 60, 274),
                     name=b"<< /Type /Annot /Subtype /Widget /FT /Tx /T (name) /V (Anna) /DA (/T 10 Tf 0 g) /Rect [80 196 160 212] /P @page1 /F 4 /AP << /N @look >> >>",
                     look=core.stream(b"/Tx BMC q BT /T 10 Tf 2 4 Td (Anna) Tj ET Q EMC", b"/Type /XObject /Subtype /Form /BBox [0 0 80 16] /Resources << /Font << /T @text >> >>"))
        content = said(20, 300, "The address") + said(80, 300, "leads to a page.") + flow(TWICE, y=264) + said(20, 200, "Your name") + flow(LONG, y=180)
        data = book((content, b"/Annots [@web @mark @name]"), catalog=b"/AcroForm << /Fields [@name] /DR << /Font << /T @text >> >> /DA (/T 10 Tf 0 g) >>", extra=notes)
        document = self.tag(data)
        # The words below the link are its content, and it says what they say.
        self.assertEqual([(e.text(), e.links) for e in document.find("Link")], [("The address", 1)])
        self.assertEqual(tight(str(document.kids[0])), "P(Link'Theaddress''leadstoapage.')")
        reader = pypdf.PdfReader(BytesIO(self.tags))
        links = [a.get_object() for a in reader.pages[0]["/Annots"]]
        self.assertEqual((links[0]["/Contents"], reader.pages[0]["/Tabs"]), ("The address", "/S"))
        self.assertEqual([len(document.find(role)) for role in ("Form", "Annot")], [1, 1])
        # A field stands behind the words beside it.
        self.assertEqual([k.role for k in document.kids], ["P", "P", "P", "Form", "P", "Annot"])

    def test_notes(self):
        document = self.tag(book(noted("The first word", 1, "The first note."), noted("The second word", 2, "The second note.")))
        notes = document.find("Note")
        self.assertEqual([n.text() for n in notes], ["1The first note.", "2The second note."])
        self.assertEqual(len({n.entries["/ID"] for n in notes}), 2)
        first = [k for k in document.kids if k.text().startswith("The first word")][0]
        self.assertEqual([k.strip() if isinstance(k, str) else k.role for k in first.kids], ["The first word", "Reference", "Note", "It goes on."])

    def test_forms(self):
        """What a form draws can belong to several elements. Then it has numbers of its own, and each page has a form of its own."""
        text = core.stream(LINES + BELOW, b"/Type /XObject /Subtype /Form /BBox [0 0 240 340] /Resources << /Font << /T @text >> >>")
        single = core.stream(b"BT /T 10 Tf 20 200 Td (One line of it) Tj ET", b"/Type /XObject /Subtype /Form /BBox [0 0 240 340] /Resources << /Font << /T @text >> >>")
        forms = b"/Resources << /Font << /T @text >> /XObject << /Two @two /One @one >> >>"
        parts = dict(two=text, one=single)
        page = lambda content: b"<< /Type /Page /Parent @pages /MediaBox [0 0 240 340] %s /Contents %s >>" % (forms, content)
        data = book(b"", b"", extra=dict(parts, page1=page(b"@content1"), page2=page(b"@content2"), content1=core.stream(b"/Two Do /One Do"), content2=core.stream(b"/One Do q 1 0 0 1 0 -120 cm /Two Do Q")))
        document = self.tag(data)
        first, second = ("The first line of a paragraph has several words and goes on in a second line below it.", "This paragraph follows the first one and has as many lines as that.")
        self.assertEqual([tight(e.text()) for e in document.kids], [tight(t) for t in (first, second, "One line of it", "One line of it", first, second)])
        reader = pypdf.PdfReader(BytesIO(self.tags))
        drawn = [p["/Resources"]["/XObject"][n].indirect_reference.idnum for p in reader.pages for n in p["/Resources"]["/XObject"] if "/StructParents" in p["/Resources"]["/XObject"][n]]
        self.assertEqual(len(set(drawn)), 2)

    def test_marks_of_a_structure_that_is_gone(self):
        content = (b"/P <</MCID 0>> BDC " + LINES + b"EMC /P <</MCID 1 /Lang (de)>> BDC " + BELOW + b"EMC /Artifact BMC " + said(20, 240, "Not for reading") + b"EMC "
                   b"/Span <</ActualText (Whole words)>> BDC " + said(20, 220, "Who") + said(38, 220, "le wrds") + b"EMC /P <</MCID 0>> BDC q EMC Q " + SEAL)
        document = self.tag(scene(content, entries=b"/StructParents 7"))
        self.assertEqual([k.role for k in document.kids], ["P", "P", "P", "Figure"])
        self.assertEqual(document.kids[2].text(), "Whole words")
        self.assertEqual(self.ornaments(), [(None, "Not for reading")])
        program = pypdf.PdfReader(BytesIO(self.tags)).pages[0].get_contents().get_data()
        self.assertEqual(len(re.findall(rb"/MCID", program)), 4)
        self.assertIn(b"/Lang", program)

    def test_what_nobody_sees_stays(self):
        # A page that has been scanned, with the text that a program has found on it, and one without.
        text = b"3 Tr " + flow(LONG, y=300) + b"0 Tr "
        document = self.tag(book(drawn(0, 0, 240, 340) + text, drawn(0, 0, 240, 340)))
        self.assertIn(tight(LONG), [tight(e.text()) for e in document])
        self.assertEqual([e["Page"] for e in self.told["Undescribed"]][-1], 2)

    def test_office_files_have_the_elements_that_they_had(self):
        lines = "".join(f'<w:{e} w:val="single" w:sz="4" w:space="0" w:color="auto"/>' for e in ("top", "left", "bottom", "right", "insideH", "insideV"))
        body = (heading("One", 1) + paragraph(run("Before ") + link(run("a link"), 0) + run(".")) + heading("Two", 2) + paragraph(run(LONG))
                + table(paragraph(run("Anna")), paragraph(run("Vienna"))).replace("</w:tblPr>", f'<w:tblBorders>{lines}</w:tblBorders><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>') + paragraph(run("The end.")))
        source, target = self.out / "source.docx", self.out / "export.pdf"
        source.write_bytes(word(body, ["https://example.org/"]))
        subprocess.run([*core.CHECK, "office-pdf", source, target], capture_output=True, timeout=60, check=True)
        data = target.read_bytes()
        own = structure(data)[0]
        document = self.tag(bare(data))
        roles = lambda tree: [(e.role, e.text()) for e in tree if e.role[0] in "HPLT" and e.role not in ("TD", "TH", "THead", "TBody")]
        self.assertEqual(roles(document), roles(own))

    def test_refusals(self):
        # 14.7. The tags that a document has are those of its author.
        self.edit(tagged(b"/P <</MCID 0>> BDC " + LINES + b"EMC", (b"P", b"", [0])), dict(Do="tags", Fails="InvalidOperationException"))
        self.edit(scene(LINES), dict(Do="tags", Text="de_DE", Fails="ArgumentException"))
        self.edit(encrypted(5, -20, core.pdf()), dict(Do="tags", Fails="UnauthorizedAccessException"), password="reader")
        # Nothing there is no reason not to do it.
        self.assertEqual(str(self.tag(scene(b""))), "Document")
        twice = self.edit(scene(LINES), dict(Do="tags"), dict(Do="tags", Fails="InvalidOperationException"))
        structure(twice)


if __name__ == "__main__":
    unittest.main()
