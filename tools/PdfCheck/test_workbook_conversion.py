"""PDF files as workbooks for Excel: their cells, numbers, sheets, headers and pictures, and whether everything still stands where it was when they are printed."""
import json
import os
import re
import subprocess
import unittest
from io import BytesIO
from xml.etree import ElementTree
import zipfile

from PIL import Image
import pymupdf

import check_session
import test_pdf as core
from test_access_rights import encrypted
from test_comparison import book, drawn, said
from test_content_editing import scene
from test_redaction_editing import picture
from test_word_conversion import Converting, HEBREW, LETTERS, SENTENCE, SMALL, TWICE, WIDE, WIDTHS, at, fill, flow, grid, line, wide

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RELATION = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
PLACE = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
THREAD = "{http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments}"
# 18.8.30. The formats that have no code of their own in a file.
FORMATS = {0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 14: "date", 49: "@"}


class Sheet:
    """A sheet of a workbook."""
    def __init__(self, own, name, path):
        self.own, self.name, self.path = own, name, path
        self.root = own.part(path)
        self.targets = own.targets(path)
        self.values, self.styles, self.runs = {}, {}, {}
        for cell in self.root.iter(MAIN + "c"):
            place, kind, found = cell.get("r"), cell.get("t"), cell.find(MAIN + "v")
            self.styles[place] = int(cell.get("s") or 0)
            if kind == "s":
                self.values[place], self.runs[place] = own.strings[int(found.text)]
            elif kind == "inlineStr":
                self.values[place] = "".join(t.text or "" for t in cell.iter(MAIN + "t"))
            elif found is not None:
                self.values[place] = float(found.text)

    def rows(self):
        """What the cells have, row by row from the first one with something in it."""
        found = {}
        for place, value in self.values.items():
            letters, number = re.fullmatch("([A-Z]+)([0-9]+)", place).groups()
            found.setdefault(int(number), {})[sum((ord(c) - 64) * 26 ** i for i, c in enumerate(reversed(letters)))] = value
        if not found:
            return []
        first = min(min(r) for r in found.values())
        return [[row.get(c) for c in range(first, max(row, default=0) + 1)] for row in (found.get(r, {}) for r in range(min(found), max(found) + 1))]

    def texts(self):
        """All that the cells have, in the order in which it is read."""
        return [v for row in self.rows() for v in row if v is not None]

    def find(self, text):
        """The only cell with a text."""
        found = [p for p, v in self.values.items() if v == text]
        assert len(found) == 1, (text, found, self.values)
        return found[0]

    def look(self, place):
        """How a cell looks, without what is usual."""
        style = self.own.formats[self.styles[place]]
        font, ground, border = self.own.fonts[int(style.get("fontId"))], self.own.fills[int(style.get("fillId"))], self.own.borders[int(style.get("borderId"))]
        code = int(style.get("numFmtId"))
        align = style.find(MAIN + "alignment")
        result = dict(self.own.font(font), Format=self.own.codes.get(code) or FORMATS[code], Align={} if align is None else dict(align.attrib))
        if (color := ground.find(f"{MAIN}patternFill/{MAIN}fgColor")) is not None and ground[0].get("patternType") == "solid":
            result["Ground"] = color.get("rgb")[2:]
        elif ground[0].tag == MAIN + "gradientFill":
            result["Ground"] = [round(float(ground[0].get("degree") or 0)), *(c.get("rgb")[2:] for c in ground.iter(MAIN + "color"))]
        elif ground[0].get("patternType") not in (None, "none"):
            result["Ground"] = [ground[0].get("patternType"), *(c.get("rgb")[2:] for c in ground[0])]
        edges = {side.tag.removeprefix(MAIN): (side.get("style"), color.get("rgb")[2:] if (color := side.find(MAIN + "color")) is not None and color.get("rgb") else None) for side in border if side.get("style")}
        return {**result, **({"Edges": edges} if edges else {})}

    @property
    def merged(self):
        return sorted(m.get("ref") for m in self.root.iter(MAIN + "mergeCell"))

    @property
    def widths(self):
        """The widths of the columns, in letters."""
        return [round(float(c.get("width")), 1) for c in self.root.iter(MAIN + "col") for _ in range(int(c.get("min")), int(c.get("max")) + 1)]

    @property
    def heights(self):
        """The heights of the rows in points."""
        return [float(r.get("ht")) for r in self.root.iter(MAIN + "row") if r.get("ht")]

    def said(self, name):
        """The entries of a part of the sheet that is there at most once."""
        found = self.root.find(MAIN + name)
        return {} if found is None else dict(found.attrib)

    @property
    def headers(self):
        """What stands above and below the cells, in the codes of 18.3.1.39."""
        found = self.root.find(MAIN + "headerFooter")
        return {} if found is None else {e.tag.removeprefix(MAIN): e.text for e in found}

    @property
    def breaks(self):
        """After how many rows and columns another page begins."""
        return [[int(b.get("id")) for b in self.root.iterfind(f"{MAIN}{name}/{MAIN}brk")] for name in ("rowBreaks", "colBreaks")]

    @property
    def links(self):
        return {h.get("ref"): self.targets[h.get(RELATION + "id")] if h.get(RELATION + "id") else "#" + h.get("location") for h in self.root.iter(MAIN + "hyperlink")}

    def drawings(self):
        """The pictures over the cells: the cell at their upper left corner, their size in points, their files and what is said about them."""
        found = self.root.find(MAIN + "drawing")
        if found is None:
            return []
        path = "xl/drawings/" + self.targets[found.get(RELATION + "id")].rsplit("/", 1)[1]
        targets, result = self.own.targets(path), []
        for anchor in self.own.part(path):
            start, shape = anchor.find(PLACE + "from"), anchor.find(PLACE + "pic")
            size = shape.find(f"{PLACE}spPr/{DRAWING}xfrm/{DRAWING}ext")
            name = targets[shape.find(f"{PLACE}blipFill/{DRAWING}blip").get(RELATION + "embed")].rsplit("/", 1)[1]
            result.append(((int(start.find(PLACE + "row").text), int(start.find(PLACE + "col").text)), (int(size.get("cx")) / 12700, int(size.get("cy")) / 12700), self.own.file.read("xl/media/" + name),
                           shape.find(f"{PLACE}nvPicPr/{PLACE}cNvPr").get("descr")))
        return result

    def threads(self):
        """The comments: at which cell, who says what, and to which one it is an answer."""
        found = [t for t in self.targets.values() if "threadedComment" in t]
        if not found:
            return []
        people = {p.get("id"): p.get("displayName") for n in self.own.names if n.startswith("xl/persons/") for p in self.own.part(n)}
        own = list(self.own.part("xl/threadedComments/" + found[0].rsplit("/", 1)[1]))
        numbers = {c.get("id"): i for i, c in enumerate(own)}
        return [(c.get("ref"), people[c.get("personId")], c.find(THREAD + "text").text, numbers.get(c.get("parentId"))) for c in own]


class Book:
    """A workbook as its parts tell it."""
    def __init__(self, data):
        self.file = zipfile.ZipFile(BytesIO(data))
        self.names = self.file.namelist()
        root, targets = self.part("xl/workbook.xml"), self.targets("xl/workbook.xml")
        self.root = root
        styles = self.part("xl/styles.xml")
        self.fonts, self.fills, self.borders, self.formats = (list(styles.find(MAIN + n)) for n in ("fonts", "fills", "borders", "cellXfs"))
        self.codes = {int(f.get("numFmtId")): f.get("formatCode") for f in styles.iter(MAIN + "numFmt")}
        self.strings = []
        if "xl/sharedStrings.xml" in self.names:
            for own in self.part("xl/sharedStrings.xml"):
                runs = [(r.find(MAIN + "t").text, self.font(r.find(MAIN + "rPr"))) for r in own.iterfind(MAIN + "r")]
                self.strings.append(("".join(t.text or "" for t in own.iter(MAIN + "t")), runs))
        self.sheets = [Sheet(self, s.get("name"), "xl/" + targets[s.get(RELATION + "id")].removeprefix("/xl/")) for s in root.iter(MAIN + "sheet")]
        self.places = {(d.get("name"), None if (i := d.get("localSheetId")) is None else int(i)): d.text for d in root.iter(MAIN + "definedName")}

    def part(self, name):
        return ElementTree.fromstring(self.file.read(name))

    def targets(self, name):
        """What the relations of a part lead to."""
        folder, file = name.rsplit("/", 1)
        path = f"{folder}/_rels/{file}.rels"
        return {r.get("Id"): r.get("Target") for r in ElementTree.fromstring(self.file.read(path))} if path in self.names else {}

    @staticmethod
    def font(font):
        """A font without what is usual."""
        result = {}
        for child in [] if font is None else font:
            name = child.tag.removeprefix(MAIN)
            if name in ("name", "rFont"):
                result["Font"] = child.get("val")
            elif name == "sz":
                result["Size"] = float(child.get("val"))
            elif name == "color" and child.get("rgb") not in (None, "FF000000"):
                result["Color"] = child.get("rgb")[2:]
            elif name in ("b", "i", "strike", "u", "vertAlign") and child.get("val") not in ("0", "false", "none", "baseline"):
                result[name] = child.get("val") or True
        return result


class Tabling(Converting):
    def sheets(self, data, *steps, fail=None, password=None, layers=None, **options):
        """The workbook that a file becomes."""
        self.source.write_bytes(data)
        path = self.out / "workbook.json"
        path.write_text(json.dumps(dict(Steps=list(steps), Password=password, Layers=layers, Workbook=options)), encoding="utf-8")
        p = None if fail else check_session.revision(core.CHECK, self.source, path, timeout=60, verb="check-workbook")
        if p is None:
            target = self.out / f"made-{len(list(self.out.glob('made-*.xlsx')))}.xlsx"
            p = subprocess.run([*core.CHECK, "workbook", self.source, target, path], capture_output=True, timeout=60, env=os.environ)
        if fail:
            self.assertEqual(p.returncode, 2, p.stderr)
            self.assertIn(fail, p.stderr.decode("utf-8"))
            self.assertFalse(target.exists())
            return None
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual(self.source.read_bytes(), data)
        self.made = getattr(p, "revision", None) or target.read_bytes()
        return Book(self.made)

    def sheet(self, data, *steps, **options):
        """The only sheet that a file becomes."""
        made = self.sheets(data, *steps, **options)
        self.assertEqual(len(made.sheets), 1)
        return made.sheets[0]

    def places(self, data):
        """The words of each page. How a number is written depends on the computer."""
        return [[(text.replace(".", ","), x, y) for text, x, y in page] for page in super().places(data)]

    def printed(self, made=None):
        """The workbook as a PDF file again."""
        number = len(list(self.out.glob("printed-*.pdf")))
        source, target = self.out / f"printed-{number}.xlsx", self.out / f"printed-{number}.pdf"
        source.write_bytes(made or self.made)
        p = subprocess.run([*core.CHECK, "office-pdf", source, target], capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        return target.read_bytes()


def ruled(across, down, rows, right=()):
    """A table: the lines around its cells and what they say. Below the first row some columns end at their right edge."""
    content = grid(across, down)
    for i, row in enumerate(rows):
        # Two signs whose widths are not known here.
        content += b"".join(said(across[k + 1] - 3 - wide(text.translate({0xb0: "*", 0xa3: "0"})) if k in right and i else across[k] + 3, down[i + 1] + 4, text) for k, text in enumerate(row) if text)
    return content


def table(rows, right=(), across=(20, 80, 150, 220), top=330, step=18):
    return ruled(list(across), [top - step * i for i in range(len(rows) + 1)], rows, right)


def made_by(name, data):
    """The same file, made by another program."""
    data = data[:data.rindex(b"xref")]
    count = max(int(n) for n in re.findall(rb"(\d+) 0 obj", data)) + 1
    data += b"%d 0 obj\n<< /Producer (%s) /Creator (%s) >>\nendobj\n" % (count, name, name)
    places = {int(m[1]): m.start(1) for m in re.finditer(rb"(\d+) 0 obj", data)}
    return data + b"xref\n0 %d\n0000000000 65535 f \n" % (count + 1) + b"".join(b"%010d 00000 n \n" % places[i] for i in range(1, count + 1)) + b"trailer\n<< /Size %d /Root 1 0 R /Info %d 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (count + 1, count, len(data))


def by_excel(*pages, **options):
    """A file that Excel has made of a workbook."""
    return made_by(b"Microsoft Excel", book(*pages, **options))


def seen(x, y, r, t, content):
    """Something that can only be seen within a cell, as Excel prints it: half a line away from the edges at the left and above."""
    return b"q %g %g %g %g re W n %s Q\n" % (x + .4, y, r - x - .4, t - y - .4, content)


def cell(x, y, r, t, *lines, right=False, whole=None):
    """A cell that Excel has printed. What it says can only be seen within it, or within the whole of its row."""
    a, b = whole or (x, r)
    return seen(a, y, b, t, said(r - 1.7 - wide(lines[0]) if right else x + 1.7, y + 3 + 12 * (len(lines) - 1), *lines))


class TestCells(Tabling):
    def test_lines_make_cells(self):
        rows = [("Year", "Heating", "Water"), ("2024", "12,450", "3,100"), ("2025", "11,020", "2,990")]
        content = said(20, 320, "The costs of each year") + b".8 .9 1 rg 20 280 200 20 re f 0 g " + grid([20, 90, 150, 220], [300, 280, 260, 240])
        for i, row in enumerate(rows):
            content += b"".join(said(x + 4, 286 - 20 * i, text, font=b"/T 10 Tf" if i else b"/B 10 Tf") for x, text in zip((20, 90, 150), row))
        data = book(content + said(20, 215, "They went down."))
        made = self.sheet(data)
        self.assertEqual((made.name, made.rows()), ("Page 1", [["The costs of each year"], [], ["Year", "Heating", "Water"], [2024, 12450, 3100], [2025, 11020, 2990], [], ["They went down."]]))
        line = ("thin", "000000")
        self.assertEqual(made.look("B3"), dict(Font="Arial", Size=10, b=True, Format="General", Align=dict(vertical="center"), Ground="CCE6FF", Edges=dict(right=line, bottom=line)))
        self.assertEqual([made.look(p)["Format"] for p in ("A4", "B4", "C5")], ["General", "#,##0", "#,##0"])
        self.assertEqual(made.look("A4")["Align"], dict(horizontal="left", vertical="center"))
        self.assertEqual((made.widths, made.merged), ([12.7, 10.9, 12.7], []))
        self.assertNotIn("Edges", made.look("A7"))
        self.stands(data, most=3)

    def test_rows_and_columns_without_lines(self):
        rows = [("City", "Area", "Rain"), ("Oslo", "454", "763"), ("Bergen", "465", "2495"), ("Rome", "1285", "799")]
        data = book(b"".join(said(28, 300 - 16 * i, a) + said(130 - wide(b), 300 - 16 * i, b) + said(200 - wide(c), 300 - 16 * i, c) for i, (a, b, c) in enumerate(rows)))
        made = self.sheet(data)
        self.assertEqual(made.rows(), [["City", "Area", "Rain"], ["Oslo", 454, 763], ["Bergen", 465, 2495], ["Rome", 1285, 799]])
        self.assertEqual([made.look(p)["Align"] for p in ("A1", "B1", "C1", "A3", "C3")], [{}, dict(horizontal="right"), dict(horizontal="right"), {}, {}])
        self.stands(data)

    def test_cells_over_others(self):
        content = b"".join(line(*own) for own in [(20, y, 220) for y in (310, 290, 262, 206)] + [(90, 234, 220)] + [(20, 206, 20, 310), (220, 206, 220, 310), (90, 206, 90, 290), (150, 206, 150, 290)])
        content += said(120 - wide("Costs") / 2, 296, "Costs") + said(24, 272, "Left") + said(24, 230.5, "Two rows") + said(94, 279, "First line of", "this text") + said(154, 272, "12") + said(94, 244, "Next") + said(154, 244, "34")
        data = book(content)
        made = self.sheet(data)
        self.assertEqual(made.rows(), [["Costs"], ["Left", "First line of this text", 12], ["Two rows", "Next", 34]])
        self.assertEqual(made.merged, ["A1:C1", "A3:A4"])
        self.assertEqual([made.look(p)["Align"] for p in ("A1", "B2", "A3")], [dict(horizontal="center", vertical="center"), dict(vertical="center", wrapText="1"), dict(vertical="center")])
        self.stands(data, most=3)

    def test_letters_keep_their_looks(self):
        content = b"BT /T 10 Tf 20 300 Td (Some words are ) Tj /B 10 Tf 1 0 0 rg (bold) Tj /T 10 Tf 0 g ( or not) Tj ET " + at(20, 280, "All of it is large", 14, b"/B") + b"BT /T 10 Tf 20 260 Td (H) Tj /T 6 Tf -2 Ts (2) Tj /T 10 Tf 0 Ts (O) Tj ET "
        content += b"1 1 0 rg 160 257 40 12 re f 0 g " + said(164, 260, "Marked") + said(160, 300, "Below") + b"160 298.5 28 .6 re f "
        data = book(content)
        made = self.sheet(data)
        plain = dict(Font="Arial", Size=10)
        self.assertEqual(made.texts(), ["Some words are bold or not", "Below", "All of it is large", "H2O", "Marked"])
        self.assertEqual(made.runs["A1"], [("Some words are ", plain), ("bold ", dict(plain, b=True, Color="FF0000")), ("or not", plain)])
        self.assertEqual(made.runs[made.find("H2O")], [("H", plain), ("2", dict(plain, vertAlign="subscript")), ("O", plain)])
        looks = [made.look(made.find(t)) for t in ("All of it is large", "Below", "Marked")]
        self.assertEqual([(k.get("b"), k["Size"], k.get("u"), k.get("Ground")) for k in looks], [(True, 14, None, None), (None, 10, True, None), (None, 10, None, "FFFF00")])
        self.stands(data, most=2.5)

    def test_text_that_runs_upwards_or_downwards(self):
        data = book(grid([20, 40, 120, 200], [300, 220, 200]) + b"BT /T 10 Tf 0 1 -1 0 33.5 240 Tm (Upwards) Tj ET BT /T 10 Tf 0 -1 1 0 77 285 Tm (Downwards) Tj ET " + said(124, 256, "Straight") + said(44, 206, "One") + said(124, 206, "Two"))
        made = self.sheet(data)
        self.assertEqual(made.rows(), [["Upwards", "Downwards", "Straight"], [None, "One", "Two"]])
        self.assertEqual([made.look(p)["Align"].get("textRotation") for p in ("A1", "B1", "C1")], ["90", "180", None])
        self.stands(data, most=3)

    def formats(self, *rows, **options):
        """The values that the cells of a table get, each with its format if it has one."""
        catalog = options.pop("catalog", b"")
        across = (20, 90, 190, 290)[:len(rows[0]) + 1]
        data = book((table([("Name", "One", "Two")[:len(rows[0])], *rows], (1, 2), across, 400), WIDE), catalog=catalog)
        made = self.sheet(data, **options)
        self.assertEqual(len(made.rows()), len(rows) + 1)
        return [[(v, f) if (f := made.look(f"{chr(65 + k)}{i}")["Format"]) != "General" else v for k, v in enumerate(row)][1:] for i, row in enumerate(made.rows()[1:], 2)]

    def test_numbers_as_people_write_them(self):
        found = self.formats(("Plain", "1234", "0.5"), ("Groups", "1,234,567", "1,234.50"), ("Percent", "12.5%", "7%"), ("Minus", "-15.25", "(45)"), ("Money", "$12.00", "\xa3 1,250.00"), ("Date", "2024-03-01", "31 December 2024"), ("Time", "14:30", "2:05 PM"), ("Power", "1.5E+06", "+4"),
                             ("Warm", "21.5\xb0", "-3\xb0C"), ("Names", "007", "012"), ("Phone", "0049 30 1234", "555-0199"), ("Others", "1.2.3", "192.168.0.1"), ("Long", "12345678901234567", "TRUE"), ("Parts", "3/4", "12 kg"))
        self.assertEqual(found, [
            [1234, (0.5, "0.0")], [(1234567, "#,##0"), (1234.5, "#,##0.00")], [(0.125, "0.0%"), (0.07, "0%")], [(-15.25, "0.00"), (-45, "0;\\(0\\)")], [(12, '"$"0.00'), (1250, '"\xa3"\\ #,##0.00')],
            [(45352, "yyyy\\-mm\\-dd;@"), (45657, "[$-409]d\\ mmmm\\ yyyy;@")], [(0.6041666666666666, "hh:mm;@"), (0.5868055555555556, "h:mm\\ AM/PM;@")], [(1500000, "0.0E+00"), (4, "\\+0;\\-0;0")],
            # What only looks like a number stays as it is.
            [(21.5, '0.0"\xb0"'), (-3, '0"\xb0C"')], [("007", "@"), ("012", "@")], ["0049 30 1234", ("555-0199", "@")], [("1.2.3", "@"), ("192.168.0.1", "@")], [("12345678901234567", "@"), "TRUE"], [("3/4", "@"), "12 kg"]])
        self.stands(self.source.read_bytes(), most=3)

    def test_commas_and_the_order_of_dates(self):
        german = (("Bonn", "1.234,50", "01.03.2024"), ("Ulm", "12,5", "24.12.2024"), ("Kiel", "1.500", "2. Mai 2024"))
        self.assertEqual(self.formats(*german, catalog=b"/Lang (de-DE)"), [[(1234.5, "#,##0.00"), (45352, "dd\\.mm\\.yyyy;@")], [(12.5, "#,##0.0"), (45650, "dd\\.mm\\.yyyy;@")], [(1500, "#,##0"), (45414, "[$-407]d\\.\\ mmmm\\ yyyy;@")]])
        # The other numbers tell it as well.
        self.assertEqual(self.formats(("Bonn", "1.234,50", "3"), ("Ulm", "12,5", "1.500")), [[(1234.5, "#,##0.00"), (3, "#,##0")], [(12.5, "#,##0.0"), (1500, "#,##0")]])
        days = (("One", "03/04/2024", "1,500"), ("Two", "05/06/2024", "2.5"))
        self.assertEqual([row[0] for row in self.formats(*days)], [("03/04/2024", "@"), ("05/06/2024", "@")])
        self.assertEqual([row[0] for row in self.formats(*days, Culture="en-US")], [(45355, "mm\\/dd\\/yyyy;@"), (45418, "mm\\/dd\\/yyyy;@")])
        self.assertEqual([row[0] for row in self.formats(*days, Culture="en-GB")], [(45385, "dd\\/mm\\/yyyy;@"), (45448, "dd\\/mm\\/yyyy;@")])
        self.assertEqual(self.formats(("One", "03/04/2024"), ("Two", "05/16/2024"))[0][0], (45355, "mm\\/dd\\/yyyy;@"))
        self.assertEqual(self.formats(*days, Culture="en-GB", Numbers=False), [[("03/04/2024", "@"), ("1,500", "@")], [("05/06/2024", "@"), ("2.5", "@")]])

    def test_digits_that_are_names(self):
        self.assertEqual([row[0] for row in self.formats(("One", "00123"), ("Two", "45678"), ("Three", "90210"))], [("00123", "@"), ("45678", "@"), ("90210", "@")])

    def test_accounts(self):
        rows = [("Revenue", "$", "1,250", "$", "1,100"), ("Costs", "", "(450)", "", "(400)"), ("Profit", "", "800", "", "700"), ("Income", "$", "675", "$", "700")]
        end = lambda text: wide(text.strip(")"))
        content = said(150 - wide("2024"), 300, "2024") + said(220 - wide("2023"), 300, "2023")
        for i, (name, *own) in enumerate(rows):
            y = 282 - 16 * i
            content += said(20, y, name) + b"".join(said(x, y, sign) * bool(sign) + said(r - end(text), y, text) for x, r, sign, text in ((112, 150, *own[:2]), (182, 220, *own[2:])))
        data = book(content)
        made = self.sheet(data)
        self.assertEqual(made.rows(), [[None, 2024, 2023], ["Revenue", 1250, 1100], ["Costs", -450, -400], ["Profit", 800, 700], ["Income", 675, 700]])
        self.assertEqual([made.look(p)["Format"] for p in ("B2", "B3", "B4", "C5")], ['"$"* #,##0_);\\("$"* #,##0\\)', "#,##0_);\\(#,##0\\)", "#,##0_);\\(#,##0\\)", '"$"* #,##0_);\\("$"* #,##0\\)'])
        # The brackets stand beyond the edge at which the digits end.
        self.assertEqual([made.look(p)["Align"] for p in ("B2", "B3", "B4")], [dict(horizontal="right", indent="3")] * 3)
        self.stands(data, without="$")
        # A line stands for nothing. Signs with a heading of their own are a column.
        down = [330 - 18 * i for i in range(4)]
        content = grid([20, 90, 160], down) + said(23, 316, "Item") + said(93, 316, "Cost") + b"".join(said(23, down[i + 1] + 4, name) + said(93, down[i + 1] + 4, "$") + said(157 - wide(cost), down[i + 1] + 4, cost) for i, (name, cost) in enumerate([("Pipes", "1,250.00"), ("Taps", "-")], 1))
        content += b"".join(said(20, 220 - 16 * i, a) + said(90, 220 - 16 * i, b) + said(200 - wide(c), 220 - 16 * i, c) for i, (a, b, c) in enumerate([("Place", "Sign", "Amount"), ("Rome", "$", "12"), ("Oslo", "$", "340")]))
        made = self.sheet(book(content))
        self.assertEqual([(made.values[p], made.look(p)["Format"]) for p in ("B2", "B3")], [(1250, '"$"* #,##0.00'), (0, '"$"* #,##0.00;\\-"$"* #,##0.00;"$"* "-"')])
        self.assertEqual(sorted(made.values[p] for p in made.values if made.values[p] == "$"), ["$", "$"])


    def test_colors_and_patterns(self):
        dots = b"".join(b"\xc0\x00\x00" if (x + y) % 2 == 0 else b"\xff\xff\xff" for y in range(8) for x in range(8))
        parts = dict(axial=b"<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 0 120 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 1 1] /C1 [0 .4 .8] /N 1 >> /Extend [true true] >>",
                     dots=core.stream(dots, b"/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceRGB /BitsPerComponent 8"),
                     tile=core.stream(b"q 8 0 0 8 0 0 cm /Dots Do Q", b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 8 8] /XStep 8 /YStep 8 /Matrix [.75 0 0 .75 0 0] /Resources << /XObject << /Dots @dots >> >>"))
        content = b"q 20 280 100 20 re W n /S sh Q /Pattern cs /P scn 120 280 100 20 re f .9 .95 1 rg 20 260 100 20 re f 0 g " + grid([20, 120, 220], [300, 280, 260, 240])
        content += b"".join(said(x, y, text) for x, y, text in ((24, 286, "Goes over"), (124, 286, "Dotted"), (24, 266, "Plain"), (124, 266, "Nothing"), (24, 246, "Last"), (124, 246, "row")))
        made = self.sheet(scene(content, parts, resources=b"/Shading << /S @axial >> /Pattern << /P @tile >>"))
        self.assertEqual(made.rows(), [["Goes over", "Dotted"], ["Plain", "Nothing"], ["Last", "row"]])
        # A gradient has its direction and its colors, and a pattern the name that sheets have for it.
        self.assertEqual([made.look(p).get("Ground") for p in ("A1", "B1", "A2", "B2")], [[0, "FFFFFF", "0066CC"], ["darkGray", "C00000", "FFFFFF"], "E6F2FF", None])
        self.assertEqual(made.drawings(), [])

    def test_rows_far_from_each_other(self):
        # The same distance again and again makes high rows, and more of it an empty one.
        rows = [("Pipes", "12"), ("Taps", "7"), ("Pumps", "3"), ("Hoses", "25"), ("Screws", "900")]
        made = self.sheet(book(b"".join(said(20, 300 - 30 * i, a) + said(150 - wide(b), 300 - 30 * i, b) for i, (a, b) in enumerate(rows)) + said(20, 120, "Sum") + said(150 - wide("947"), 120, "947")))
        self.assertEqual(made.rows(), [["Pipes", 12], ["Taps", 7], ["Pumps", 3], ["Hoses", 25], ["Screws", 900], [], ["Sum", 947]])
        for own in made.heights[1:5]:
            self.assertAlmostEqual(own, 31, delta=1.5)

    def test_paragraphs(self):
        made = self.sheet(book(at(20, 310, "A heading", 16, b"/B") + flow(TWICE, y=280) + flow(SENTENCE, y=220) + said(20, 160, "Name:") + said(120, 160, "Anna")))
        self.assertEqual(made.rows(), [["A heading"], [], [TWICE], [], [SENTENCE], [], ["Name:", "Anna"]])
        self.assertEqual(made.merged, ["A3:B3", "A5:B5"])
        self.assertEqual([made.look(p).get("Align") for p in ("A3", "A5")], [dict(vertical="top", wrapText="1")] * 2)

    def test_boxes_to_tick_are_no_cells(self):
        square = lambda x, y: b"%d %d 10 10 re S " % (x, y)
        made = self.sheet(book(table([("Name", "Anna"), ("Town", "Rom")]) + square(20, 260) + said(36, 262, "Yes") + square(20, 242) + said(22.5, 243.5, "x") + said(36, 244, "No")))
        self.assertEqual(made.rows(), [["Name", "Anna"], ["Town", "Rom"], [], ["Yes"], ["No"]])
        self.assertEqual([(d[3], round(d[1][1])) for d in made.drawings()], [(None, 10), ("x", 10)])


class TestPrints(Tabling):
    """What Excel has printed: each text can only be seen within its cell or its row, so their edges are known."""
    WHOLE = (30, 210)

    def row(self, y, t, *texts, across=(30, 90, 150, 210)):
        """A row of texts and numbers. Each of them can be seen as far as the row goes."""
        return b"".join(cell(x, y, r, t, text, right=text[0].isdigit(), whole=(across[0], across[-1])) for x, r, text in zip(across, across[1:], texts) if text)

    def test_rows_are_as_high_as_they_were(self):
        content = self.row(285, 300, "Name", "Remark", "Rooms") + cell(30, 270, 90, 285, "Miller and his sons and daughters") + self.row(270, 285, "", "none", "12")
        content += self.row(230, 270, "Smith", "", "7") + seen(90, 230, 150, 270, said(91.7, 257, "Two lines", "in a cell")) + self.row(218, 230, "Brown", "", "9")
        made = self.sheet(by_excel(content))
        # What was cut off is there as well.
        self.assertEqual(made.rows(), [["Name", "Remark", "Rooms"], ["Miller and his sons and daughters", "none", 12], ["Smith", "Two lines\nin a cell", 7], ["Brown", None, 9]])
        for high, most in zip(made.heights, (15, 15, 40, 12), strict=True):
            self.assertAlmostEqual(high, most, delta=1.3)
        self.assertEqual(made.look("B3")["Align"], dict(vertical="top", wrapText="1"))
        # Another program has other reasons to cut something off.
        self.assertEqual(len(self.sheet(book(content)).rows()), 5)

    def test_cells_that_are_joined(self):
        across = (30, 90, 150, 210, 230)
        row = lambda y, t, *texts: self.row(y, t, *texts, across=across)
        content = seen(30, 280, 210, 300, said(120 - wide("The whole year") / 2, 286, "The whole year")) + row(265, 280, "Month", "Plan", "Found", "x") + row(250, 265, "January", "12", "14") + row(235, 250, "February", "15", "11")
        content += seen(30, 205, 150, 235, said(31.7, 222, "A remark that goes over", "two columns and lines"))
        data = by_excel(content)
        made = self.sheet(data)
        self.assertEqual((made.rows()[0], made.merged), (["The whole year"], ["A1:C1", "A5:B5"]))
        self.assertEqual([made.look(p)["Align"] for p in ("A1", "A5")], [dict(horizontal="center", vertical="center"), dict(vertical="center", wrapText="1")])
        self.stands(data, most=2)

    def test_lines_and_spaces_stay(self):
        across = (30, 110, 210)
        content = self.row(285, 300, "Address", "Text", across=across) + cell(30, 255, 110, 285, "Street 1", "12345 Town") + cell(110, 255, 210, 285, *fill("This one goes on for as long as it wants", 96.6))
        data = by_excel(content + self.row(240, 255, "wide   room", "in   it", across=across))
        # Somebody has put a line break behind the street. The other text only needs two lines.
        self.assertEqual(self.sheet(data).texts(), ["Address", "Text", "Street 1\n12345 Town", "This one goes on for as long as it wants", "wide   room", "in   it"])
        self.stands(data, most=2.5)

    def test_numbers_of_rows_and_letters_of_columns(self):
        content = b"".join(cell(x, 300, x + 60, 312, c, whole=(10, 210)) for x, c in ((56, "A"), (116, "B"), (176, "C")))
        content += b"".join(cell(10, y, 30, y + 15, n, whole=(10, 210)) for n, y in (("1", 285), ("2", 270), ("3", 255)))
        content += self.row(285, 300, "Name", "Place", "Rooms") + self.row(270, 285, "Miller", "Rome", "4") + self.row(255, 270, "Smith", "Oslo", "12")
        made = self.sheet(by_excel(content))
        self.assertEqual([row for row in made.rows()][-3:], [[1, "Name", "Place", "Rooms"], [2, "Miller", "Rome", 4], [3, "Smith", "Oslo", 12]])
        for high in made.heights[-3:]:
            self.assertAlmostEqual(high, 15, delta=1)


def told(rows, places, top=300, step=22, roles=(b"Table", b"TR", b"TD"), more=b""):
    """A page whose tags tell the cells of a table. Each cell has a line of text or several, and nothing is drawn around them."""
    content, parts, owners = b"", {}, []
    for i, row in enumerate(rows):
        for k, lines in enumerate(row):
            own = b""
            for n, text in enumerate(lines if isinstance(lines, tuple) else (lines,)):
                content += b"/P <</MCID %d>> BDC " % len(owners) + said(places[k], top - step * i - 12 * n, text) + b"EMC\n"
                own += b"%d " % len(owners)
                owners.append(b"@cell%dx%d" % (i, k))
            parts[f"cell{i}x{k}"] = b"<< /Type /StructElem /S /%s /P @row%d /Pg @page /K [%s] >>" % (roles[2], i, own)
        parts[f"row{i}"] = b"<< /Type /StructElem /S /%s /P @table /K [%s] >>" % (roles[1], b" ".join(b"@cell%dx%d" % (i, k) for k in range(len(row))))
    parts["table"] = b"<< /Type /StructElem /S /%s /P @document /K [%s] >>" % (roles[0], b" ".join(b"@row%d" % i for i in range(len(rows))))
    parts["document"] = b"<< /Type /StructElem /S /Document /P @tree /K [@table] >>"
    parts["tree"] = b"<< /Type /StructTreeRoot /K [@document] /ParentTree << /Nums [0 [%s]] >> /ParentTreeNextKey 1 >>" % b" ".join(owners)
    return scene(content + more, parts, entries=b"/StructParents 0", catalog=b"/MarkInfo << /Marked true >> /Lang (en) /StructTreeRoot @tree")


class TestTags(Tabling):
    def test_the_document_tells_its_cells(self):
        # What stands closer to the next row than to its own one belongs where the document says.
        rows = [("Item", "Said about it"), ("Pipes", ("old and", "of lead")), ("Taps", ("new", "ones")), ("Pumps", "new")]
        made = self.sheet(told(rows, (20, 150), step=24))
        self.assertEqual([[" ".join(t.split()) for t in row] for row in made.rows()], [["Item", "Said about it"], ["Pipes", "old and of lead"], ["Taps", "new ones"], ["Pumps", "new"]])

    def test_a_table_is_not_divided(self):
        # Two columns that are so far from each other look like two texts beside each other.
        rows = [("The first of all", "This says much"), ("words that stand", "about the things"), ("in the left column", "that are on the left"), ("and go on there", "and is a line longer"), ("to the last one", "than others here"), ("which is this", "in the last row")]
        made = self.sheet(told(rows, (20, 140), step=13))
        self.assertEqual(made.rows(), [list(row) for row in rows])


A4 = b"/MediaBox [0 0 595 842]"


class TestSheets(Tabling):
    """What becomes a sheet, and how it is printed."""
    HEAD = said(60, 800, "The report of the year", font=SMALL) + said(545 - .8 * wide("Draft"), 800, "Draft", font=SMALL)

    def listed(self, first, count, top=700, across=(60, 160, 360, 535)):
        """A table with numbered rows below its titles."""
        rows = [("Number", "Name", "Amount")] + [(str(i), f"Item {i}", str(i * 12)) for i in range(first, first + count)]
        return ruled(across, [top - 18 * i for i in range(len(rows) + 1)], rows, (2,))

    def test_a_table_goes_on_on_other_pages(self):
        data = book(*((self.HEAD + self.listed(1 + 30 * n, 30) + said(302.5 - .4 * wide("Page 1 of 3"), 30, f"Page {n + 1} of 3", font=SMALL), A4) for n in range(3)))
        made = self.sheets(data)
        (sheet,) = made.sheets
        # The titles are there once and stand on each page again when somebody prints it.
        self.assertEqual((sheet.name, sheet.rows()), ("Pages 1-3", [["Number", "Name", "Amount"], *([i, f"Item {i}", i * 12] for i in range(1, 91))]))
        self.assertEqual((sheet.breaks, made.places), ([[31, 61], []], {("_xlnm.Print_Titles", 0): "'Pages 1-3'!$1:$1"}))
        self.assertEqual(sheet.headers, dict(oddHeader="&L&8The report of the year&R&8Draft", oddFooter="&C&8Page &P of &N"))
        self.assertEqual({k: v for k, v in sheet.said("pageSetup").items() if k in ("paperSize", "orientation", "scale")}, dict(paperSize="9", orientation="portrait"))
        self.stands(data, most=2.5)

    def test_a_logo_belongs_to_the_header(self):
        data = book(*((self.HEAD + drawn(60, 750, 60, 30) + self.listed(1 + 30 * n, 30), A4) for n in range(3)))
        made = self.sheets(data)
        (sheet,) = made.sheets
        self.assertEqual(sheet.headers, dict(oddHeader="&L&8The report of the year\n\n\n&G&R&8Draft"))
        self.assertEqual((sheet.drawings(), [n for n in made.names if n.startswith("xl/media/")]), ([], ["xl/media/image1.png"]))
        with pymupdf.open(stream=self.printed()) as file:
            for page in file:
                (box,) = [i["bbox"] for i in page.get_image_info()]
                # Only whole lines can be between the text and the picture.
                for own, wanted, most in zip(box, (60, 62, 120, 92), (2, 5, 2, 5)):
                    self.assertAlmostEqual(own, wanted, delta=most)

    def test_bookmarks_give_the_names(self):
        outline = dict(outline=b"<< /Type /Outlines /First @one /Last @two /Count 2 >>", one=b"<< /Title (Income: 2024) /Parent @outline /Dest [@page1 /Fit] /Next @two >>", two=b"<< /Title (Costs) /Parent @outline /Dest [@page2 /Fit] /Prev @one >>")
        data = book(table([("A", "B"), ("1", "2")], across=(20, 80, 150)), table([("C", "D", "E"), ("3", "4", "5")], across=(20, 60, 100, 220)), catalog=b"/Outlines @outline", extra=outline)
        self.assertEqual([(s.name, s.rows()) for s in self.sheets(data).sheets], [("Income 2024", [["A", "B"], [1, 2]]), ("Costs", [["C", "D", "E"], [3, 4, 5]])])

    def test_what_becomes_a_sheet(self):
        data = book((said(60, 800, "The first page") + self.listed(1, 5), A4), (ruled([60, 200, 700], [500, 480, 460], [("A", "B"), ("1", "2")]), b"/MediaBox [0 0 842 595]"), b"", (said(100, 700, "The last one"), A4))
        # An empty page needs no sheet.
        made = self.sheets(data)
        self.assertEqual([(s.name, s.said("pageSetup")["orientation"], len(s.texts())) for s in made.sheets], [("Page 1", "portrait", 19), ("Page 2", "landscape", 4), ("Page 4", "portrait", 1)])
        self.assertEqual([s.name for s in self.sheets(data, Pages=[4, 1]).sheets], ["Page 4", "Page 1"])
        # Only the tables, or all of it.
        tables = self.sheets(data, Sheets="Tables")
        self.assertEqual([(s.name, s.texts()[0], len(s.rows())) for s in tables.sheets], [("Table 1", "Number", 6), ("Table 2", "A", 2)])
        whole = self.sheet(data, Sheets="Document")
        self.assertEqual(whole.texts(), [t for s in made.sheets for t in s.texts()])
        # A workbook without any table has one sheet at least.
        self.assertEqual([(s.name, s.rows()) for s in self.sheets(book(flow(TWICE)), Sheets="Tables").sheets], [("Table 1", [])])
        self.assertEqual(len(self.sheets(book(b"")).sheets), 1)

    def test_pages_of_one_sheet_beside_each_other(self):
        high = [24 if i % 9 in (0, 5) else 15 for i in range(60)]
        def page(columns, first, last):
            x, content = 50, b""
            for k in columns:
                wide_, top = 80 if k else 120, 790
                for i in range(first, last):
                    text = f"{chr(65 + k)}{i + 1}" if i == 0 or k == 0 else str((i + 1) * (k + 2))
                    content += cell(x, top - high[i], x + wide_, top, text, right=i != 0 and k != 0)
                    top -= high[i]
                x += wide_
            return content, A4
        data = by_excel(*(page(columns, *rows) for columns in (range(5), range(5, 9)) for rows in ((0, 42), (42, 60))))
        made = self.sheet(data)
        self.assertEqual((made.name, made.breaks, len(made.rows()), {len(r) for r in made.rows()}), ("Pages 1-4", [[42], [5]], 60, {9}))
        self.assertEqual(made.rows()[59], ["A60", *(60 * (k + 2) for k in range(1, 9))])
        for own, wanted in zip(made.heights, high, strict=True):
            self.assertAlmostEqual(own, wanted, delta=1)
        self.stands(data, most=2.5)

    def test_how_a_sheet_is_printed(self):
        # Excel prints letters of 9, 10 and 14 points with 56, 62 and 88 of 600 dots on an inch at 75 percent. Nobody chooses such sizes.
        content = said(50, 780, "A title", font=b"/T 10.56 Tf") + b"".join(said(50 + 90 * k, 760 - 11.6 * i, f"{chr(65 + k)}{i}", font=b"/T 7.44 Tf") for i in range(30) for k in range(5)) + said(50, 400, "A remark", font=b"/T 6.72 Tf")
        data = by_excel((content, A4))
        made = self.sheet(data)
        self.assertEqual((made.said("pageSetup").get("scale"), [made.look(made.find(t))["Size"] for t in ("A title", "A0", "A remark")]), ("75", [14, 10, 9]))
        self.stands(data, most=2)
        margins = made.said("pageMargins")
        self.assertAlmostEqual(float(margins["left"]) * 72, 50, delta=2.5)

    def test_a_row_that_a_page_divides(self):
        # The lines of a cell go on on the next page, and only the tags know it.
        def lines(start, *texts):
            return b"".join(b"/P <</MCID %d>> BDC " % (start + i) + said(x, y, text) + b"EMC\n" for i, (x, y, text) in enumerate(texts))
        one = lines(0, (20, 60, "Pipes"), (120, 60, "old"), (20, 40, "Taps"), (120, 40, "These have"), (120, 28, "been here"))
        two = lines(0, (120, 310, "for a long"), (120, 298, "time"), (20, 280, "Pumps"), (120, 280, "new"))
        cells = [[(1, [0]), (1, [1])], [(1, [2]), (0, [(1, 3), (1, 4), (2, 0), (2, 1)])], [(2, [2]), (2, [3])]]
        parts, parents = {}, {1: [None] * 5, 2: [None] * 4}
        for i, row in enumerate(cells):
            for k, (page, own) in enumerate(row):
                places = [p if isinstance(p, tuple) else (page, p) for p in own]
                for number, place in places:
                    parents[number][place] = b"@cell%dx%d" % (i, k)
                parts[f"cell{i}x{k}"] = b"<< /Type /StructElem /S /TD /P @row%d /K [%s] >>" % (i, b" ".join(b"<< /Type /MCR /Pg @page%d /MCID %d >>" % p for p in places))
            parts[f"row{i}"] = b"<< /Type /StructElem /S /TR /P @table /K [%s] >>" % b" ".join(b"@cell%dx%d" % (i, k) for k in range(2))
        parts |= dict(table=b"<< /Type /StructElem /S /Table /P @document /K [@row0 @row1 @row2] >>", document=b"<< /Type /StructElem /S /Document /P @tree /K [@table] >>",
                      tree=b"<< /Type /StructTreeRoot /K [@document] /ParentTree << /Nums [0 [%s] 1 [%s]] >> /ParentTreeNextKey 2 >>" % tuple(b" ".join(parents[n]) for n in (1, 2)))
        data = book((one, b"/StructParents 0"), (two, b"/StructParents 1"), catalog=b"/MarkInfo << /Marked true >> /Lang (en) /StructTreeRoot @tree", extra=parts)
        made = self.sheet(data)
        self.assertEqual([[" ".join(t.split()) for t in row] for row in made.rows()], [["Pipes", "old"], ["Taps", "These have been here for a long time"], ["Pumps", "new"]])

    def test_a_sheet_from_the_right_to_the_left(self):
        ending = lambda r, y, text: said(r - sum(WIDTHS[ch] for ch in text) / 100, y, text, font=b"/H 10 Tf")
        rows = [("abc", "defg"), ("cde (ba)", 12), ("gab", 7), ("fed", 150)]
        # It is drawn from the left to the right: the letters backwards, and brackets as they look.
        looks = lambda text: text[::-1].translate(str.maketrans("()", ")("))
        content = b"".join(ending(572, 717 - 18 * i, looks(a)) + ending(492, 717 - 18 * i, looks(b) if isinstance(b, str) else str(b)) for i, (a, b) in enumerate(rows)) + grid([435, 495, 575], [730 - 18 * i for i in range(5)])
        data = scene(content, dict(hebrew=HEBREW), fonts=b"/H @hebrew", entries=b"/MediaBox [0 0 595 842]")
        made = self.sheet(data)
        self.assertEqual(made.rows(), [[v.translate(LETTERS) if isinstance(v, str) else v for v in row] for row in rows])
        self.assertEqual(made.root.find(f"{MAIN}sheetViews/{MAIN}sheetView").get("rightToLeft"), "1")
        # A bracket can be stored as it looks or as it is read.
        self.stands(data, most=2.5, same="()")

    def test_what_the_document_says_about_itself(self):
        data = book(table([("A", "B"), ("1", "2")]))
        made = self.sheets(data, dict(Do="properties", Properties=dict(Title="Income", Authors=["Ann"], Keywords="money")))
        said_ = {e.tag.split("}")[1]: e.text for e in made.part("docProps/core.xml")}
        self.assertEqual({k: said_.get(k) for k in ("title", "creator", "keywords")}, dict(title="Income", creator="Ann", keywords="money"))


class TestMarks(Tabling):
    """What lies over the cells: links, comments, fields and drawings."""
    PAGE = book(table([("Item", "Page"), ("Pipes", "see there"), ("Taps", "here"), ("A long text", "x")]) + drawn(20, 60, 60, 40), table([("C", "D"), ("Goal", "E")]))
    ANN = dict(Do="author", Text="Ann")

    def test_links_lead_where_they_did(self):
        made = self.sheets(self.PAGE, dict(Do="link", Text="Pipes", Link=dict(Target=dict(Address="https://example.org/a?x=1&y=2"))), dict(Do="link", Text="see there", Link=dict(Target=dict(Page=2, Place=[0, 40]))),
                           dict(Do="link", Text="here", Link=dict(Target=dict(Script="app.alert(1)"))), dict(Do="link", At=1, Link=dict(Area=[20, 240, 60, 40], Target=dict(Address="https://example.org/b"))))
        self.assertEqual([s.links for s in made.sheets], [{"A2": "https://example.org/a?x=1&y=2", "B2": "#'Page 2'!A2"}, {}])
        # A cell looks as the page did.
        self.assertEqual({k: v for k, v in made.sheets[0].look("A2").items() if k in ("u", "Color")}, {})
        (drawing,) = [n for n in made.names if re.match(r"xl/drawings/drawing\d+\.xml$", n)]
        (click,) = made.part(drawing).iter(DRAWING + "hlinkClick")
        self.assertEqual(made.targets(drawing)[click.get(RELATION + "id")], "https://example.org/b")

    def test_comments_belong_to_their_cells(self):
        steps = [self.ANN, dict(Do="mark", Text="Pipes", Comment=dict(Kind="Highlight", Text="Which one?", Color="FFEE00")), dict(Do="author", Text="Ben"), dict(Do="reply", At=1, Index=0, Text="The one below."),
                 dict(Do="comment", At=1, Comment=dict(Kind="Note", Place=[88, 47], Text="What does it say?")), dict(Do="mark", Text="A long text", Comment=dict(Kind="StrikeOut", Color="CC0000")),
                 dict(Do="comment", At=1, Comment=dict(Kind="Rectangle", Area=[100, 200, 80, 30], Color="CC0000", Text="Look here"))]
        made = self.sheets(self.PAGE, *steps).sheets[0]
        self.assertEqual(made.threads(), [("A2", "Ann", "Which one?", None), ("A2", "Ben", "The one below.", 0), ("B3", "Ben", "What does it say?", None), ("B4", "Ben", "Look here", None)])
        self.assertEqual((made.look("A2").get("Ground"), made.look("A4").get("strike"), len(made.drawings())), ("FFEE00", True, 2))
        without = self.sheets(self.PAGE, *steps, Comments=False).sheets[0]
        self.assertEqual((without.threads(), without.look("A2").get("Ground"), without.look("A4").get("strike"), len(without.drawings())), ([], None, None, 1))

    def test_values_of_fields(self):
        fields = [dict(Kind="Text", Name="name", Area=[84, 12, 60, 14], Value="Anna"), dict(Kind="Text", Name="sum", Area=[84, 30, 60, 14], Value="1,250.50"), dict(Kind="Check", Name="yes", Area=[20, 120, 12, 12], Checked=True)]
        data = book(table([("Name:", ""), ("Sum:", ""), ("Taps", "here")]))
        made = self.sheet(data, dict(Do="field", At=1, Fields=fields))
        self.assertEqual((made.rows(), len(made.drawings())), ([["Name:", "Anna"], ["Sum:", 1250.5], ["Taps", "here"]], 1))
        # Also those that nobody has saved yet.
        self.assertEqual(self.sheet(data, dict(Do="field", At=1, Fields=fields), dict(Do="fill", Name="name", Values=["Berta"])).rows()[0], ["Name:", "Berta"])

    def test_recognized_text(self):
        paper = picture(120, 170, b"\xf0" * 20400, b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        rows = [("Item", "Amount"), ("Pipes", "12.50"), ("Taps", "7.25")]
        made = self.sheet(scene(b"q 240 0 0 340 0 0 cm /Im Do Q 3 Tr " + b"".join(said(20, 310 - 14 * i, a) + said(120, 310 - 14 * i, b) for i, (a, b) in enumerate(rows)), dict(image=paper)))
        self.assertEqual((made.rows(), made.drawings()), ([["Item", "Amount"], ["Pipes", 12.5], ["Taps", 7.25]], []))

    def test_pictures_and_drawings(self):
        data = book(table([("Item", "Amount"), ("Pipes", "12"), ("Taps", "33")]) + drawn(20, 200, 60, 40) + b"q 1 0 0 RG 2 w 100 220 m 140 250 160 190 200 220 c S Q " + said(20, 90, "Below it"))
        made = self.sheet(data)
        photo_, curve = made.drawings()
        # A picture stays what it was, and lines stay lines.
        self.assertEqual([d[2][:4] for d in (photo_, curve)], [b"\x89PNG", b"\x01\0\0\0"])
        with Image.open(BytesIO(photo_[2])) as own:
            self.assertEqual(own.size, (40, 20))
        self.assertIn("Below it", made.texts())
        with pymupdf.open(stream=self.printed()) as file:
            (box,) = [i["bbox"] for i in file[0].get_image_info()]
            for own, wanted in zip(box, (20, 100, 80, 140)):
                self.assertAlmostEqual(own, wanted, delta=2.5)

    def test_charts_are_drawings(self):
        chart = b"q 1 g .7 G 20 120 180 120 re B .8 G " + b"".join(b"50 %d m 190 %d l S " % (y, y) for y in range(140, 221, 20)) + b"Q " + b"".join(said(46 - .8 * wide(str(10 * i)), 137 + 20 * i, str(10 * i), font=SMALL) for i in range(5))
        chart += b"".join(b"q .2 .4 .8 rg %d 140 24 %d re f Q " % (60 + 45 * i, 2 * v) + said(62 + 45 * i, 128, f"Q{i + 1}", font=SMALL) for i, v in enumerate((12, 33, 25)))
        made = self.sheet(book(table([("Item", "Amount"), ("Pipes", "12"), ("Taps", "33")]) + chart + said(20, 90, "Below it")))
        self.assertEqual([row for row in made.rows() if row], [["Item", "Amount"], ["Pipes", 12], ["Taps", 33], ["Below it"]])
        # Its words are what is said about it.
        ((place, size, file, about),) = made.drawings()
        self.assertEqual((place, round(size[0]), file[:4], sorted(about.split("; "))), ((3, 0), 171, b"\x01\0\0\0", ["0", "10", "20", "30", "40", "Q1", "Q2", "Q3"]))

    def test_bars_behind_numbers(self):
        values = [20, 80, 50, 100, 5, 60]
        bars = b"q .39 .56 .78 rg " + b"".join(b"%.2f %.2f %.2f 15 re f " % (102, 295.5 - 18 * i, .96 * v) for i, v in enumerate(values)) + b"Q "
        data = by_excel(ruled([20, 100, 200], [330 - 18 * i for i in range(8)], [("Item", "Share")] + [(f"Item {i}", "") for i in range(6)]) + bars + b"".join(said(197 - wide(str(v)), 299 - 18 * i, str(v)) for i, v in enumerate(values)))
        made = self.sheet(data)
        self.assertEqual((made.rows(), made.drawings()), ([["Item", "Share"], *([f"Item {i}", v] for i, v in enumerate(values))], []))
        (own,) = made.root.iter(MAIN + "conditionalFormatting")
        self.assertEqual((own.get("sqref"), own[0].get("type"), next(own.iter(MAIN + "color")).get("rgb")), ("B2:B7", "dataBar", "FF638FC7"))

    def test_layers_as_they_are_switched(self):
        layers = b"/OCProperties << /OCGs [@one @two] /D << /Order [@one @two] >> >>"
        parts = dict(one=b"<< /Type /OCG /Name (One) >>", two=b"<< /Type /OCG /Name (Two) >>")
        content = said(20, 300, "Always") + b"/OC /One BDC " + said(20, 280, "First") + b"EMC /OC /Two BDC " + said(20, 260, "Second") + b"EMC "
        data = scene(content, parts, catalog=layers, resources=b"/Properties << /One @one /Two @two >>")
        self.assertEqual(self.sheet(data).texts(), ["Always", "First", "Second"])
        self.assertEqual(self.sheet(data, layers={0: False}).texts(), ["Always", "Second"])


class TestRefusals(Tabling):
    def test_a_file_that_nobody_may_copy(self):
        data = encrypted(pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_PERM_PRINT, book(table([("A", "B"), ("1", "2")])))
        self.sheets(data, password="reader", fail="UnauthorizedAccessException")
        self.assertEqual(self.sheet(data, password="owner").rows(), [["A", "B"], [1, 2]])

    def test_pages_that_are_not_there(self):
        data = book(table([("A", "B"), ("1", "2")]))
        self.sheets(data, Pages=[2], fail="ArgumentOutOfRangeException")
        self.sheets(data, Pages=[1, 1], fail="ArgumentException")


if __name__ == "__main__":
    unittest.main()
