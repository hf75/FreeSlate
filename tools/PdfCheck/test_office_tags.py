"""The tags of PDF files made from Word, PowerPoint and Excel files."""
from io import BytesIO
import json
import re
import subprocess
import unittest
import zipfile

import pymupdf as mu
import pypdf

import test_pdf as core
from office_files import MAIN, PACKAGE, book, deck, field, note, paragraph, rows, run, shape, word
from structure import structure
from test_office_export import BREAK, heading, link, mark, table

WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
NUMBERS = ('<w:abstractNum w:abstractNumId="1">' + "".join(
    f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{kind}"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>'
    for i, (kind, text) in enumerate((("decimal", "%1."), ("lowerLetter", "%2)")))) + '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>')


def described(data, title="A title", language="en-US", **parts):
    """A file with a title and a language in its properties and its styles, and more parts of a text: (name, relationship, type, xml)."""
    result = BytesIO()
    with zipfile.ZipFile(BytesIO(data)) as old, zipfile.ZipFile(result, "w", zipfile.ZIP_DEFLATED) as new:
        for name in old.namelist():
            said = old.read(name).decode()
            if name == "[Content_Types].xml":
                said = said.replace("</Types>", f'<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
                                    + "".join(f'<Override PartName="/word/{n}.xml" ContentType="{kind}"/>' for n, (kind, _) in parts.items()) + "</Types>")
            elif name == "_rels/.rels" and title:
                said = said.replace("</Relationships>", f'<Relationship Id="C" Type="{PACKAGE}/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>')
            elif name == "word/_rels/document.xml.rels":
                said = said.replace("</Relationships>", "".join(
                    f'<Relationship Id="{n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{n}" Target="{n}.xml"/>' for n in parts) + "</Relationships>")
            elif name == "word/styles.xml" and language:
                said = said.replace('<w:sz w:val="22"/></w:rPr></w:rPrDefault>', f'<w:sz w:val="22"/><w:lang w:val="{language}"/></w:rPr></w:rPrDefault>')
            new.writestr(name, said)
        new.writestr("docProps/core.xml", f'<cp:coreProperties xmlns:cp="{PACKAGE}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>{title or ""}</dc:title></cp:coreProperties>')
        for name, (_, xml) in parts.items():
            new.writestr(f"word/{name}.xml", xml)
    return result.getvalue()


def drawing(number, words="", text=None, decorates=False):
    """A shape in the line, 100 by 50 points, with the words of its author, and with paragraphs."""
    sign = ('<a:extLst xmlns:a="{0}"><a:ext uri="{{C183D7F6-B498-43B3-948B-1728B52AA6E4}}"><d:decorative xmlns:d="http://schemas.microsoft.com/office/drawing/2017/decorative" '
            'val="1"/></a:ext></a:extLst>').format(MAIN) if decorates else ""
    return (f'<w:r><w:drawing><wp:inline xmlns:wp="{WP}"><wp:extent cx="1270000" cy="635000"/><wp:docPr id="{number}" name="D{number}"{f" descr={chr(34)}{words}{chr(34)}" if words else ""}>{sign}</wp:docPr>'
            f'<a:graphic xmlns:a="{MAIN}"><a:graphicData uri="{WPS}"><wps:wsp xmlns:wps="{WPS}"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm>'
            '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></wps:spPr>'
            f'{f"<wps:txbx><w:txbxContent>{text}</w:txbxContent></wps:txbx>" if text else ""}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')


class TestOfficeTags(unittest.TestCase):
    setUp = core.TestImport.setUp

    def export(self, data, kind, *options):
        """The PDF of an Office file, the root of its structure as every reader has to find it, its catalog and its metadata."""
        source, target = self.out / f"source.{kind}", self.out / f"export-{len(list(self.out.glob('export-*.pdf')))}.pdf"
        source.write_bytes(data)
        p = subprocess.run([*core.CHECK, "office-pdf", source, target, *options], capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        result = target.read_bytes()
        opened = mu.open(stream=result, filetype="pdf")
        self.addCleanup(opened.close)
        self.assertFalse(opened.is_repaired)
        found = {i["Code"] for i in json.loads(core.probe("validate", target, timeout=30).stdout)["Issues"]}
        # Tables do not say where they stand, as in the files of Word.
        self.assertEqual({c for c in found if c.startswith(("structure.", "content.", "Outline"))} - {"structure.singlePageBounds"}, set())
        return result, *structure(result)

    def test_text(self):
        item = lambda text, level, more="": paragraph(run(text) + more, f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="1"/></w:numPr>')
        body = (heading("One", 1) + paragraph(run("Before ") + link(run("a link"), 0) + run(" and a note") + note(1) + run("."))
                + item("first", 0) + item("within", 1) + item("second", 0) + paragraph(run("between")) + item("third", 0)
                + heading("Two", 2) + paragraph(run("A shape ") + drawing(1, "A red ellipse") + drawing(2, decorates=True)) + paragraph(drawing(3, text=paragraph(run("in it")))) + BREAK
                + table(paragraph(run("left")), paragraph(run("right")) + paragraph(run("below"))) + paragraph(run("Fran\u00e7ais", '<w:lang w:val="fr-FR"/>')) + paragraph(run("end")))
        data = described(word(body, ["https://example.com/"], paragraph(run("a footer")), notes={"footnote": [paragraph(run("What it says"))]}),
                         numbering=("application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
                                    f'<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{NUMBERS}</w:numbering>'))
        result, document, root, metadata = self.export(data, "docx")
        self.assertEqual(str(document), "Document(H1'One' P('Before' Link'a link' 'and a note' Link'1' Note(P'What it says') '.') "
                         "L(LI(Lbl'1.' LBody('first' L(LI(Lbl'a)' LBody'within')))) LI(Lbl'2.' LBody'second')) P'between' L(LI(Lbl'3.' LBody'third')) "
                         "H2'Two' P'A shape' Figure Sect(P'in it') Table(TBody(TR(TH(P'left') TD(P'right' P'below')))) P'Fran\u00e7ais' P'end')")
        self.assertEqual([e.attributes().get("/ListNumbering") for e in document.find("L")], ["/Decimal", "/LowerAlpha", "/Decimal"])
        figure = document.find("Figure")[0]
        self.assertEqual(figure.entries["/Alt"], "A red ellipse")
        box = mu.Rect([float(v) for v in figure.attributes()["/BBox"]])
        self.assertAlmostEqual(box.width, 100, delta=2)
        self.assertAlmostEqual(box.height, 50, delta=2)
        self.assertEqual([e.entries["/Lang"] for e in document if "/Lang" in e.entries], ["fr-FR"])
        self.assertEqual(root["/Lang"], "en-US")
        self.assertIn("pdfuaid:part>1<", metadata)
        # What reads aloud and what copies the text finds the same words, and the pages show none of the figures that carried the numbers.
        pdf = mu.open(stream=result)
        self.assertEqual("".join(" ".join(p.get_text() for p in pdf).split()).replace("afooter", "").replace("\u00a0", ""),
                         "One" "Beforealinkandanote1.1.firsta)within2.secondbetween3.thirdTwoAshape" "Whatitsays" "initleftrightbelowFran\u00e7aisend")
        self.assertEqual([len(p.get_drawings()) for p in pdf], [1 + 3 + 1, 1], "the paper, the shapes and the line over the note")

    def test_gaps(self):
        """The file says that everybody can read it only where that is so."""
        body = heading("One", 1) + paragraph(run("Text ") + drawing(1, "A red ellipse"))
        said = lambda *a, **k: "pdfuaid:part" in self.export(described(*a, **k), "docx")[3]
        self.assertTrue(said(word(body)))
        self.assertFalse(said(word(body), title=None))
        self.assertFalse(said(word(body), language=None))
        self.assertFalse(said(word(body + paragraph(drawing(2)))), "a shape nobody has described")
        self.assertFalse(said(word(body + heading("Three", 3))), "a level left out")
        self.assertFalse(said(word(heading("Two", 2))))

    def test_archive(self):
        body = heading("One", 1) + paragraph(run("Text"))
        for data, level in ((described(word(body)), "A"), (word(body), "A")):
            result, document, root, metadata = self.export(data, "docx", "--archive")
            self.assertEqual(str(document), "Document(H1'One' P'Text')")
            self.assertIn(f"pdfaid:conformance>{level}<", metadata)
            self.assertIn("pdfaid:part>2<", metadata)
            self.assertEqual("pdfuaid:part>1<" in metadata, "docProps" in repr(zipfile.ZipFile(BytesIO(data)).namelist()))
            # What PDF/A wants described.
            self.assertEqual("<pdfaProperty:name>part<" in metadata, "pdfuaid:part>1<" in metadata)
            self.assertTrue(result.startswith(b"%PDF-1.7"))

    def test_table_heads(self):
        cells = lambda *texts: "".join(f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>{more}</w:tcPr>{paragraph(run(t))}</w:tc>' for t, more in texts)
        look = '<w:tblLook w:val="0000" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>'
        grid = '<w:tblGrid>' + '<w:gridCol w:w="3000"/>' * 3 + '</w:tblGrid>'
        body = (f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblCaption w:val="Sales"/><w:tblDescription w:val="By year"/>{look}</w:tblPr>{grid}'
                f'<w:tr>{cells(("Both", chr(60) + "w:gridSpan w:val=" + chr(34) + "2" + chr(34) + "/>"), ("C", ""))}</w:tr>'
                f'<w:tr>{cells(("a", "<w:vMerge w:val=" + chr(34) + "restart" + chr(34) + "/>"), ("b", ""), ("c", ""))}</w:tr>'
                f'<w:tr>{cells(("", "<w:vMerge/>"), ("e", ""), ("f", ""))}</w:tr></w:tbl>') + paragraph(run("end"))
        _, document, _, _ = self.export(word(body), "docx")
        self.assertEqual(str(document), "Document(Table(THead(TR(TH(P'Both') TH(P'C'))) TBody(TR(TH(P'a') TD(P'b') TD(P'c')) TR(TD(P'e') TD(P'f')))) P'end')")
        self.assertEqual([(e.attributes().get("/Scope"), e.attributes().get("/ColSpan"), e.attributes().get("/RowSpan")) for e in document.find("TH")],
                         [("/Column", 2, None), ("/Column", None, None), ("/Row", None, 2)])
        self.assertEqual(document.find("Table")[0].attributes()["/Summary"], "Sales By year")

    def test_slides(self):
        words = lambda text, look="": f'<a:r><a:rPr lang="en-GB" sz="1800">{look}</a:rPr><a:t>{text}</a:t></a:r>'
        point = lambda text, level=0: f'</a:p><a:p><a:pPr lvl="{level}" marL="{(level + 1) * 342900}" indent="-342900"><a:buChar char="\u2022"/></a:pPr>{words(text)}'
        picture = lambda number, words: shape(number, 400, 300, 50, 50).replace(f'name="S{number}"', f'name="S{number}" {words}').replace(
            "</p:spPr>", '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:spPr>')
        cell = lambda text: f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>{words(text)}</a:p></a:txBody><a:tcPr/></a:tc>'
        grid = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="254000" y="2540000"/><a:ext cx="2540000" cy="741680"/>'
                f'</p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid><a:gridCol w="1270000"/><a:gridCol w="1270000"/></a:tblGrid>'
                f'<a:tr h="370840">{cell("A")}{cell("B")}</a:tr><a:tr h="370840">{cell("1")}{cell("2")}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>')
        first = (shape(2, 20, 20, 300, 40, words("The title"), 'type="ctrTitle"') + picture(3, 'title="Sign" descr="A green box"') + picture(4, "")
                 + shape(5, 20, 100, 300, 90, words("before") + point("one") + point("deeper", 1) + point("two")) + shape(6, 20, 500, 100, 20, words("A foot"), 'type="ftr"'))
        second = shape(2, 20, 20, 300, 40, words("Another", '<a:hlinkClick r:id="L0"/>'), 'type="title"') + grid
        result, document, root, metadata = self.export(described(deck([first, second], ["https://example.com/"])), "pptx")
        self.assertEqual(str(document), "Document(Sect(Sect(H1'The title') Figure Figure Sect(P'before' L(LI(Lbl'\u2022' LBody('one' L(LI(Lbl'\u2022' LBody'deeper')))) LI(Lbl'\u2022' LBody'two')))) "
                         "Sect(Sect(H2(Link'Another')) Table(THead(TR(TH(P'A') TH(P'B'))) TBody(TR(TD(P'1') TD(P'2'))))))")
        self.assertEqual([e.entries.get("/Alt") for e in document.find("Figure")], ["Sign A green box", None])
        self.assertEqual((root["/Lang"], "pdfuaid" in metadata), ("en-GB", False))

    def test_sheets(self):
        cells = {"A1": "Name", "B1": "Sum", "A2": "x", "B2": "1", "A3": "y", "B4": "2", "D2": "alone", "A7": "wide", "D7": "beside", "B9": "far", "C10": "corner"}
        first = (rows(cells) + '<mergeCells count="1"><mergeCell ref="A7:C8"/></mergeCells><hyperlinks><hyperlink ref="A2" r:id="L0"/></hyperlinks>'
                 '<headerFooter><oddHeader>&amp;CThe head</oddHeader></headerFooter>')
        _, document, root, metadata = self.export(described(book([("One & only".replace("&", "&amp;"), first), ("Empty", rows({})), ("Next", rows({"B2": "end"}))], ["https://example.com/"])), "xlsx")
        self.assertEqual(str(document), "Document(Part(Table(TR(TD'Name' TD'Sum') TR(TD(Link'x') TD'1') TR(TD'y' TD) TR(TD TD'2')) P'alone' "
                         "Table(TR(TD'wide' TD'beside') TR(TD TD'far' TD) TR(TD TD'corner' TD))) Part(P'end'))")
        self.assertEqual([e.entries["/T"] for e in document.find("Part")], ["One & only", "Next"])

    def test_sheet_over_pages(self):
        cells = {f"{c}{r}": f"{c}{r}" for c in "ABCDEFGHIJKL" for r in range(1, 70, 4)} | {f"A{r}": f"row {r}" for r in range(1, 70)}
        sheet = rows(cells) + '<pageSetup paperSize="9"/>'
        _, document, _, _ = self.export(described(book([("S", sheet)], names=[("_xlnm.Print_Titles", 0, "S!$A:$A,S!$1:$1")])), "xlsx")
        table = document.find("Table")
        self.assertEqual(len(table), 1)
        # In the order of the sheet, whatever pages the cells are on; the titles, which all pages show, once.
        self.assertEqual([c.text().strip() for c in table[0].find("TD") if c.text()], [cells[k] for k in sorted(cells, key=lambda k: (int(k[1:]), k[0]))])


if __name__ == "__main__":
    unittest.main()
