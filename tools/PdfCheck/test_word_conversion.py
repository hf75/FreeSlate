"""PDF files as documents for Word: their text, pages, tables, pictures and notes, and whether everything still stands where it was."""
from collections import defaultdict
from io import BytesIO
import json
import os
from pathlib import Path
import re
import subprocess
import unittest
from xml.etree import ElementTree
import zipfile

import numpy
from PIL import Image
import pymupdf

try:
    from fontTools import subset, ttLib
except ImportError:
    ttLib = None

import check_session
import test_pdf as core
from atlas import build
from test_access_rights import encrypted
from test_comparison import BOLD, FIRST, FOURTH, NEW, SECOND, THIRD, book, drawn, said, told
from test_content_editing import BELOW, Content, LINES, TEXT, scene, tagged
from test_redaction_editing import photo, picture, saved

SPACES = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          "a": "http://schemas.openxmlformats.org/drawingml/2006/main", "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
          "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape", "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
          "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture", "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
          "w15": "http://schemas.microsoft.com/office/word/2012/wordml", "w14": "http://schemas.microsoft.com/office/word/2010/wordml"}
SIGNS = {"tab": "\t", "br": "\n", "softHyphen": "\u00ad", "noBreakHyphen": "\u2011"}


def tag(name):
    space, name = name.split(":")
    return f"{{{SPACES[space]}}}{name}"


def local(element):
    return element.tag.split("}")[1]


def value(element, name="w:val"):
    return None if element is None else element.get(tag(name))


def wide(text, size=10):
    return pymupdf.get_text_length(text, "helv", size)


def fill(text, width, size=10, first=0, begin=0, wide=wide):
    """The lines of a text that break where they are full. The first one and the others can have less room."""
    lines, room = [""], width - first
    for word in text.split(" "):
        if lines[-1] and wide(lines[-1] + " " + word, size) > room:
            lines.append("")
            room = width - begin
        lines[-1] += (" " if lines[-1] else "") + word
    return lines


def flow(text, x=20, y=300, width=200, align="left", size=10, step=12, first=0, begin=0, font=b"/T", wide=wide, drawn=lambda line: line):
    """A paragraph from the baseline of its first line down. That and the others can begin further to the right."""
    result = b""
    for i, line in enumerate(lines := fill(text, width, size, first, begin, wide)):
        own = first if i == 0 else begin
        left, space = width - own - wide(line, size), 0
        if align == "justify":
            left, space = 0, 0 if i == len(lines) - 1 else left / line.count(" ")
        at = x + own + {"center": left / 2, "right": left}.get(align, 0)
        result += b"BT %s %g Tf %.4f Tw %.3f %.3f Td (%s) Tj ET\n" % (font, size, space, at, y - i * step, drawn(line).replace("(", "\\(").replace(")", "\\)").encode("cp1252"))
    return result


SENTENCE = "A line of text that belongs to this page and is long enough to be read as one paragraph."
TWICE = SENTENCE + " " + SENTENCE
WIDE = b"/MediaBox [0 0 300 420]"


def at(x, y, text, size=10, font=b"/T"):
    return b"BT %s %.4g Tf %.4g %.4g Td (%s) Tj ET\n" % (font, size, x, y, text if isinstance(text, bytes) else text.encode("cp1252"))


def line(x, y, r, t=None, width=.5):
    return b"%.4g w %.4g %.4g m %.4g %.4g l S\n" % (width, x, y, r, y if t is None else t)


class Word:
    """A document for Word as its parts tell it."""
    def __init__(self, data):
        self.file = zipfile.ZipFile(BytesIO(data))
        self.names = self.file.namelist()
        self.body = self.part("word/document.xml")[0]
        self.styles = {value(s, "w:styleId"): s for s in self.part("word/styles.xml").iterfind("w:style", SPACES)}

    def part(self, name):
        return ElementTree.fromstring(self.file.read(name))

    def targets(self, name="word/document.xml"):
        """What the relations of a part lead to."""
        folder, file = name.rsplit("/", 1)
        path = f"{folder}/_rels/{file}.rels"
        return {r.get("Id"): r.get("Target") for r in ElementTree.fromstring(self.file.read(path))} if path in self.names else {}

    def text(self, element):
        """What stands in an element, without what its drawings say."""
        result = ""
        for child in element:
            if child.tag in (tag("w:t"), tag("w:instrText")):
                result += (child.text or "") if child.tag == tag("w:t") else ""
            elif child.tag.startswith("{" + SPACES["w"]) and local(child) in SIGNS and element.tag == tag("w:r"):
                result += {"page": "\f", "column": "\v"}.get(value(child, "w:type"), SIGNS[local(child)])
            elif child.tag not in (tag("w:pPr"), tag("w:rPr"), tag("mc:AlternateContent"), tag("w:drawing")):
                result += self.text(child)
        return result

    def said(self, element):
        """The same with what its fields ask for."""
        return "".join("{" + t.text.strip() + "}" if t.tag == tag("w:instrText") else t.text or "" for t in element.iter() if t.tag in (tag("w:t"), tag("w:instrText")))

    def paragraphs(self, within=None):
        """The paragraphs of the text, in tables too, but not those in drawings."""
        found = []
        for child in self.body if within is None else within:
            if child.tag == tag("w:p"):
                found.append(child)
            elif child.tag not in (tag("mc:AlternateContent"), tag("w:drawing")):
                found += self.paragraphs(child)
        return found

    def texts(self, within=None):
        return [t for t in map(self.text, self.paragraphs(within)) if t]

    def find(self, text):
        """The only paragraph with a text in it."""
        found = [p for p in self.paragraphs() if text in self.text(p)]
        assert len(found) == 1, (text, len(found), self.texts())
        return found[0]

    def chain(self, name):
        """The styles from the one on which all others stand to this one."""
        found = []
        while name in self.styles:
            found.insert(0, self.styles[name])
            name = value(self.styles[name].find("w:basedOn", SPACES))
        return found

    def style(self, paragraph):
        return value(paragraph.find("w:pPr/w:pStyle", SPACES)) or "Normal"

    def shape(self, paragraph):
        """The properties of a paragraph, from its styles and its own ones."""
        result = defaultdict(dict)
        sources = [self.part("word/styles.xml").find("w:docDefaults/w:pPrDefault/w:pPr", SPACES), *(s.find("w:pPr", SPACES) for s in self.chain(self.style(paragraph))), paragraph.find("w:pPr", SPACES)]
        for source in sources:
            for child in [] if source is None else source:
                result[local(child)].update({k.split("}")[1]: v for k, v in child.attrib.items()} or {"val": "1"})
        return result

    def looks(self, paragraph):
        """The runs with text: that and the properties of its letters."""
        result = []
        basis = [self.part("word/styles.xml").find("w:docDefaults/w:rPrDefault/w:rPr", SPACES), *(s.find("w:rPr", SPACES) for s in self.chain(self.style(paragraph)))]
        for run in paragraph.iter(tag("w:r")):
            said = self.text(run)
            if not said:
                continue
            own = run.find("w:rPr", SPACES)
            name = None if own is None else value(own.find("w:rStyle", SPACES))
            look = {}
            for source in [*basis, *(s.find("w:rPr", SPACES) for s in self.chain(name)), own]:
                for child in [] if source is None else source:
                    look[local(child)] = child.get(tag("w:ascii")) if local(child) == "rFonts" else child.get(tag("w:fill")) if local(child) == "shd" else value(child) or "1"
            look = {k: v for k, v in look.items() if v not in ("0", "none", "auto") and k not in ("bCs", "iCs", "szCs", "lang", "kern", "rStyle")}
            if result and result[-1][1] == look:
                result[-1] = (result[-1][0] + said, look)
            else:
                result.append((said, look))
        return result

    def sections(self):
        return [*self.body.iter(tag("w:sectPr"))]

    def table(self, table):
        """The rows of a table: the text of each cell, and how many columns and rows it takes if it is more than one."""
        rows = []
        for row in table.iterfind("w:tr", SPACES):
            cells, at = [], 0
            for cell in row.iterfind("w:tc", SPACES):
                wide = int(value(cell.find("w:tcPr/w:gridSpan", SPACES)) or 1)
                merge = cell.find("w:tcPr/w:vMerge", SPACES)
                if merge is not None and value(merge) != "restart":
                    above = next(c for r in reversed(rows) for c in r if c["At"] == at and not c.get("Below"))
                    above["High"] = above.get("High", 1) + 1
                    cells.append(dict(At=at, Below=True))
                else:
                    ground = value(cell.find("w:tcPr/w:shd", SPACES), "w:fill")
                    cells.append(dict(At=at, Text="\n".join(self.texts(cell)), **({"Wide": wide} if wide > 1 else {}), **({"Ground": ground} if ground else {})))
                at += wide
            rows.append(cells)
        return [[{k: v for k, v in c.items() if k != "At"} for c in r if not c.get("Below")] for r in rows]

    def tables(self):
        return [self.table(t) for t in self.body.iterfind("w:tbl", SPACES)]

    def drawings(self, within=None):
        """The drawings: whether each stands in a line, its size in points, and the kinds of what it consists of."""
        result = []
        for drawing in (self.body if within is None else within).iter(tag("w:drawing")):
            place = drawing[0]
            extent = place.find("wp:extent", SPACES)
            result.append((local(place), int(extent.get("cx")) / 12700, int(extent.get("cy")) / 12700, [local(e) for e in drawing.iter() if e.tag in (tag("wps:wsp"), tag("pic:pic"))]))
        return result

    def media(self):
        """The files of the pictures."""
        return [self.file.read(n) for n in self.names if n.startswith("word/media/")]

    def notes(self, kind="footnote"):
        """The footnotes that can be read, or the notes at the end."""
        return {value(n, "w:id"): self.text(n).strip() for n in self.part(f"word/{kind}s.xml").iterfind("w:" + kind, SPACES) if value(n, "w:type") is None}

    def remarks(self):
        """The comments: who says what, to which one it is an answer, and the text it belongs to."""
        if "word/comments.xml" not in self.names:
            return []
        own, keys, result = list(self.part("word/comments.xml")), {}, []
        above = {value(e, "w15:paraId"): value(e, "w15:paraIdParent") for e in self.part("word/commentsExtended.xml")}
        for number, comment in enumerate(own):
            keys[comment[-1].get(tag("w14:paraId"))] = number
        for comment in own:
            place, within = "", False
            for element in self.body.iter():
                if element.get(tag("w:id")) == value(comment, "w:id") and local(element).startswith("commentRange"):
                    within = local(element) == "commentRangeStart"
                elif within and element.tag == tag("w:t"):
                    place += element.text
            result.append((value(comment, "w:author"), "\n".join(self.text(p) for p in comment), keys.get(above.get(comment[-1].get(tag("w14:paraId")))), place))
        return result

    def controls(self):
        """What somebody can fill out: its kind, its name, what it says, and what else is known about it."""
        result = []
        for control in self.body.iter(tag("w:sdt")):
            said = control.find("w:sdtPr", SPACES)
            kind = next(local(e) for e in said if local(e) in ("text", "comboBox", "dropDownList", "checkbox"))
            more = dict(title=value(said.find("w:alias", SPACES)))
            if said.find("w:showingPlcHdr", SPACES) is not None:
                more["empty"] = True
            if said.find("w:lock", SPACES) is not None:
                more["lock"] = value(said.find("w:lock", SPACES))
            if items := [(value(i, "w:displayText"), value(i, "w:value")) for i in said.iter(tag("w:listItem"))]:
                more["items"] = items
            if kind == "checkbox":
                more["checked"] = next(iter(said.find("w14:checkbox/w14:checked", SPACES).attrib.values())) == "1"
            if kind == "text" and value(said.find("w:text", SPACES), "w:multiLine"):
                more["lines"] = True
            result.append((kind, value(said.find("w:tag", SPACES)), self.text(control.find("w:sdtContent", SPACES)), more))
        return result

    def edges(self, cell):
        """The lines around a cell that are said for itself: their eighths of a point and colors."""
        return {local(e): (int(value(e, "w:sz")), value(e, "w:color")) for e in cell.iterfind("w:tcPr/w:tcBorders/*", SPACES)}


class Converting(Content):
    ending = "docx"

    def word(self, data, *steps, fail=None, password=None, layers=None, **options):
        """The document that a file becomes."""
        made = self.converted("word", data, steps, fail, options, password, layers)
        return made and Word(made)

    def converted(self, verb, data, steps, fail, options, password=None, layers=None):
        self.source.write_bytes(data)
        path = self.out / f"{verb}.json"
        path.write_text(json.dumps({"Steps": list(steps), "Password": password, "Layers": layers, verb.capitalize(): options}), encoding="utf-8")
        p = None if fail else check_session.revision(core.CHECK, self.source, path, timeout=60, verb="check-" + verb)
        if p is None:
            target = self.out / f"made-{len(list(self.out.glob('made-*')))}.{self.ending}"
            p = subprocess.run([*core.CHECK, verb, self.source, target, path], capture_output=True, timeout=60, env=os.environ)
        if fail:
            self.assertEqual(p.returncode, 2, p.stderr)
            self.assertIn(fail, p.stderr.decode("utf-8"))
            self.assertFalse(target.exists())
            return None
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual(self.source.read_bytes(), data)
        self.made = getattr(p, "revision", None) or target.read_bytes()
        return self.made

    def printed(self, made=None):
        """The document as a PDF file again."""
        number = len(list(self.out.glob("printed-*.pdf")))
        source, target = self.out / f"printed-{number}.{self.ending}", self.out / f"printed-{number}.pdf"
        source.write_bytes(made or self.made)
        p = subprocess.run([*core.CHECK, "office-pdf", source, target], capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        return target.read_bytes()

    def places(self, data):
        """The words of each page with the places of their first letters."""
        pages = []
        with pymupdf.open(stream=data) as file:
            for page in file:
                words = []
                # As the page is shown.
                turn = page.rotation_matrix
                for line in (line for block in page.get_text("rawdict")["blocks"] for line in block.get("lines", ())):
                    word = None
                    for letter in (c for span in line["spans"] for c in span["chars"]):
                        if letter["c"].isspace():
                            word = None
                        elif word is None:
                            words.append(word := [letter["c"], *(pymupdf.Point(letter["origin"]) * turn)])
                        else:
                            word[0] += letter["c"]
                pages.append([tuple(w) for w in words])
        return pages

    def stands(self, before, after=None, most=1.5, without=(), same=""):
        """All words of a file but some are where they were after a way to Word and back. Some characters may stand for each other."""
        alike = str.maketrans(same, same[:1] * len(same))
        old, new = self.places(before), self.places(after or self.printed())
        self.assertEqual(len(new), len(old))
        for number, pages in enumerate(zip(old, new), 1):
            a, b = ([(w[0].translate(alike), *w[1:]) for w in page if w[0] not in without] for page in pages)
            self.assertEqual(sorted(w[0] for w in a), sorted(w[0] for w in b), f"page {number}")
            for text, x, y in a:
                near = min((w for w in b if w[0] == text), key=lambda w: abs(w[1] - x) + abs(w[2] - y))
                b.remove(near)
                self.assertLessEqual(max(abs(near[1] - x), abs(near[2] - y)), most, (number, text, x, y, near))


    def alike(self, before, after=None, most=.01):
        """The pages look as they did to somebody who does not look closely."""
        with pymupdf.open(stream=before) as a, pymupdf.open(stream=after or self.printed()) as b:
            self.assertEqual(len(a), len(b))
            for number, pages in enumerate(zip(a, b), 1):
                shown = []
                for page in pages:
                    pix = page.get_pixmap(dpi=144)
                    shown.append(numpy.asarray(Image.frombytes("RGB", (pix.width, pix.height), pix.samples).resize((pix.width // 6, pix.height // 6), Image.Resampling.BOX)).astype(int))
                self.assertEqual(shown[0].shape, shown[1].shape)
                self.assertLessEqual((numpy.abs(shown[0] - shown[1]).max(2) > 64).mean(), most, f"page {number}")


RIGHT = "These lines all end at the same place on the right, and none of them begins where the one above it does, as in the head of a letter."
CENTER = "While the lines of this one stand in the middle of the page, so that there is as much room on the left as on the right of each of them, whatever they say."
INSET = "This one begins with a line that is set in a little, as in many books, and the other lines of it begin at the edge of the page."
HANGING = "Its first line stands out to the left, and all of those below it begin farther to the right of that, as in a list of books."
PLAIN = dict(rFonts="Arial", sz="20")


# Hebrew letters and two of their points have the places of small Latin ones in this font.
WIDTHS = {"a": 590, "b": 547, "c": 422, "d": 500, "e": 592, "f": 250, "g": 320, "h": 0, "i": 0, " ": 278, "(": 333, ")": 333} | {c: 556 for c in "0123456789"}
HEBREW = (b"<< /Type /Font /Subtype /TrueType /BaseFont /Arial /FirstChar 32 /LastChar 105 /Widths [" + b" ".join(b"%d" % WIDTHS.get(chr(i), 500) for i in range(32, 106)) +
          b"] /Encoding << /Type /Encoding /BaseEncoding /WinAnsiEncoding /Differences [97 /afii57664 /afii57665 /afii57666 /afii57667 /afii57668 /afii57669 /afii57670 /afii57798 /afii57807] >> "
          b"/FontDescriptor << /Type /FontDescriptor /FontName /Arial /Flags 32 /FontBBox [-665 -325 2000 1006] /ItalicAngle 0 /Ascent 905 /Descent -212 /CapHeight 716 /StemV 80 >> >>")
LETTERS = str.maketrans({c: chr(0x5d0 + i) for i, c in enumerate("abcdefg")} | {"h": "\u05b7", "i": "\u05bc"})


class TestText(Converting):
    def test_lines_become_paragraphs(self):
        data = scene(LINES + BELOW)
        made = self.word(data)
        self.assertEqual(made.texts(), ["The first line of a paragraph has several words and goes on in a second line below it.",
                                        "This paragraph follows the first one and has as many lines as that."])
        for paragraph in made.paragraphs():
            self.assertEqual([look for _, look in made.looks(paragraph)], [PLAIN])
        self.stands(data)

    def test_letters_keep_their_looks(self):
        data = scene(b"1 1 0 rg 20 296 %g 12 re f 0 g BT /T 10 Tf 20 300 Td (Some words are ) Tj /B 10 Tf 1 0 0 rg (bold) Tj /T 10 Tf 0 g (, others ) Tj /I 12 Tf (slanted) Tj /T 10 Tf ( or marked) Tj "
                     b"0 -30 Td (E = mc) Tj /T 6 Tf 4 Ts (2) Tj /T 10 Tf 0 Ts ( and H) Tj /T 6 Tf -2 Ts (2) Tj /T 10 Tf 0 Ts (O) Tj 0 -30 Td (Below) Tj ( and ) Tj (Through) Tj 0 -30 Td 2 Tc (Wide words) Tj 0 Tc ET 20 238 %g .5 re f %g 243 %g .5 re f"
                     % (wide("Some words"), wide("Below"), 20 + wide("Below and "), wide("Through")),
                     dict(bold=BOLD, slanted=TEXT.replace(b"Helvetica", b"Times-Italic")), fonts=b"/B @bold /I @slanted")
        made = self.word(data)
        looks = [[(text.strip(), {k: v for k, v in look.items() if PLAIN.get(k) != v}) for text, look in made.looks(p)] for p in made.paragraphs()]
        self.assertEqual(looks, [
            [("Some words", dict(shd="FFFF00")), ("are", {}), ("bold", dict(b="1", color="FF0000")), (", others", {}), ("slanted", dict(rFonts="Times New Roman", sz="24", i="1")), ("or marked", {})],
            [("E = mc", {}), ("2", dict(vertAlign="superscript")), ("and H", {}), ("2", dict(vertAlign="subscript")), ("O", {})],
            [("Below", dict(u="single")), ("and", {}), ("Through", dict(strike="1"))],
            [("Wide words", dict(spacing="40"))]])
        self.stands(data)

    def test_paragraphs_keep_their_edges(self):
        data = scene(flow(RIGHT, y=310, align="right") + flow(CENTER, y=250, align="center") + flow(INSET, y=190, first=15) + flow(HANGING, y=130, begin=18))
        made = self.word(data)
        self.assertEqual(made.texts(), [RIGHT, CENTER, INSET, HANGING])
        right, center, inset, hanging = map(made.shape, made.paragraphs())
        self.assertEqual([p["jc"].get("val") for p in (right, center, inset, hanging)], ["right", "center", None, None])
        self.assertEqual([dict(p["ind"]) for p in (right, center, inset, hanging)], [{}, {}, dict(left="0", firstLine="300"), dict(left="360", hanging="360")])
        self.stands(data)

    def test_justified_lines_break_where_they_did(self):
        # Programs either only widen the spaces of such lines, or also make them a little narrower for one word more.
        data = scene(flow(INSET + " " + RIGHT, y=310, align="justify") + flow(RIGHT, y=200, align="justify", first=12) + flow(CENTER, y=140, x=50, width=140, align="justify"))
        made = self.word(data)
        self.assertEqual([made.shape(p)["jc"]["val"] for p in made.paragraphs()], ["both"] * 3)
        self.assertEqual(made.shape(made.find("While"))["ind"], dict(left="600", right="600"))
        self.assertEqual(self.mode(made), "14")
        self.stands(data)

        narrow = lambda text, size=10: wide(text, size) - text.count(" ") * .55
        data = scene(flow(INSET + " " + RIGHT, y=310, align="justify", wide=narrow) + flow(CENTER + " " + INSET, y=200, align="justify", wide=narrow))
        # The spaces are as wide as each line needs them.
        made = self.word(data)
        self.assertEqual(self.mode(made), "15")

    def mode(self, made):
        """The version of Word after which a document is laid out."""
        found = [s for s in made.part("word/settings.xml").iter(tag("w:compatSetting")) if value(s, "w:name") == "compatibilityMode"]
        self.assertEqual(len(found), 1)
        return value(found[0])

    def test_headings_get_their_styles(self):
        heading = lambda y, text, size=12: b"BT /B %d Tf 20 %d Td (%s) Tj ET\n" % (size, y, text)
        data = book(heading(300, b"The report of the year", 16) + flow(INSET, y=275) + heading(220, b"Heating") + flow(RIGHT, y=202) + heading(150, b"Water") + flow(INSET, y=132),
                    heading(300, b"Costs") + flow(RIGHT, y=282) + flow(INSET, y=230))
        made = self.word(data)
        self.assertEqual([(made.style(p), made.text(p)) for p in made.paragraphs() if made.style(p) != "Normal"],
                         [("Title", "The report of the year"), ("Heading1", "Heating"), ("Heading1", "Water"), ("Heading1", "\fCosts")])
        self.assertEqual({k: made.shape(made.find("Heating"))[k]["val"] for k in ("keepNext", "outlineLvl")}, dict(keepNext="1", outlineLvl="0"))
        self.assertEqual(made.looks(made.find("Heating")), [("Heating", dict(rFonts="Arial", sz="24", b="1"))])
        self.stands(data)

    def test_bookmarks_and_tags_tell_headings(self):
        # All of the text looks the same.
        content = said(20, 300, "One of the parts") + said(20, 280, "This is what it says.") + said(20, 250, "A part of that") + said(20, 230, "This is what that says.")
        outline = dict(outline=b"<< /Type /Outlines /First @one /Last @one /Count 2 >>",
                       one=b"<< /Title (One of the parts) /Parent @outline /Dest [@page1 /XYZ 0 312 null] /First @two /Last @two /Count 1 >>",
                       two=b"<< /Title (A part of that) /Parent @one /Dest [@page1 /XYZ 0 262 null] >>")
        made = self.word(book(content, catalog=b"/Outlines @outline", extra=outline))
        self.assertEqual([(made.style(p), made.text(p)) for p in made.paragraphs()],
                         [("Heading1", "One of the parts"), ("Normal", "This is what it says."), ("Heading2", "A part of that"), ("Normal", "This is what that says.")])

        marked = lambda i, role, y, text: b"/%s << /MCID %d >> BDC " % (role, i) + said(20, y, text) + b" EMC\n"
        data = tagged(marked(0, b"H1", 300, "One of the parts") + marked(1, b"P", 280, "This is what it says.") + marked(2, b"H2", 250, "A part of that") + marked(3, b"P", 230, "This is what that says."),
                      (b"H1", b"", [0]), (b"P", b"", [1]), (b"H2", b"", [2]), (b"P", b"", [3]))
        made = self.word(data)
        self.assertEqual([(made.style(p), made.text(p)) for p in made.paragraphs()],
                         [("Heading1", "One of the parts"), ("Normal", "This is what it says."), ("Heading2", "A part of that"), ("Normal", "This is what that says.")])

    def test_signs_and_numbers_make_lists(self):
        item = lambda y, sign, text, room=18: b"BT /T 10 Tf 20 %d Td (%s) Tj %d 0 Td (%s) Tj ET\n" % (y, sign, room, text)
        data = scene(flow("What has to be done:", y=310) + item(290, b"\225", b"Buy new pipes", 15) + item(276, b"\225", b"Call the engineer", 15) + item(262, b"\225", b"Read the meters", 15) +
                     item(236, b"3.", b"Third step") + item(222, b"4.", b"Fourth step") + item(190, b"7", b"Seven is alone", 30))
        made = self.word(data)
        self.assertEqual([(made.style(p), made.text(p)) for p in made.paragraphs()], [
            ("Normal", "What has to be done:"), ("ListParagraph", "Buy new pipes"), ("ListParagraph", "Call the engineer"), ("ListParagraph", "Read the meters"),
            ("ListParagraph", "Third step"), ("ListParagraph", "Fourth step"), ("Normal", "7\tSeven is alone")])
        self.assertEqual([self.list(made, p) for p in made.paragraphs() if made.style(p) == "ListParagraph"], [("bullet", "\u2022", "1", "300")] * 3 + [("decimal", "%1.", "3", "360")] * 2)
        self.stands(data)

    def list(self, made, paragraph):
        """What stands before the paragraphs of its list: the kind, the sign, the first number and the room."""
        number, level = (value(paragraph.find(f"w:pPr/w:numPr/w:{name}", SPACES)) for name in ("numId", "ilvl"))
        lists = made.part("word/numbering.xml")
        kind = next(value(n.find("w:abstractNumId", SPACES)) for n in lists.iterfind("w:num", SPACES) if n.get(tag("w:numId")) == number)
        found = next(x for a in lists.iterfind("w:abstractNum", SPACES) if a.get(tag("w:abstractNumId")) == kind for x in a.iterfind("w:lvl", SPACES) if x.get(tag("w:ilvl")) == level)
        return tuple(value(found.find(f"w:{name}", SPACES)) for name in ("numFmt", "lvlText", "start")) + (value(found.find("w:pPr/w:ind", SPACES), "w:hanging"),)

    def test_divided_words_are_whole_again(self):
        data = book(said(20, 72, "All of the longer words of this text are di-", "vided at the ends of its lines, and that goes on", "over the page, as the last word is much too com-"),
                    said(20, 300, "plicated for the twenty-one letters of room there,", "so that it had to be divided."))
        made = self.word(data)
        self.assertEqual(made.texts(), ["All of the longer words of this text are di\u00advided at the ends of its lines, and that goes on over the page, "
                                        "as the last word is much too com\u00adplicated for the twenty-one letters of room there, so that it had to be divided."])
        # Where a line does not end there, nobody sees a hyphen.
        words = [w[0] for page in self.places(self.printed()) for w in page]
        self.assertEqual(sorted(w for w in words if w.startswith(("di", "vi", "com", "pli"))), ["complicated", "divided", "divided."])

    def test_a_space_can_keep_words_together(self):
        text = "The way is 12~km long and it takes about 3~hours on foot, but only 40~minutes by bus, and nobody who has ever been there would go on foot again."
        data = scene(flow(text, align="justify", wide=lambda t, size=10: wide(t.replace("~", " "), size), drawn=lambda line: line.replace("~", "\u00a0")))
        self.assertEqual(self.word(data).texts(), [text.replace("~", "\u00a0")])
        self.stands(data)

    def test_letters_far_from_each_other_are_words(self):
        data = scene(b"BT /T 10 Tf 4 Tc 20 300 Td (WRITTEN BY HAND) Tj 0 Tc ET BT /T 10 Tf 20 280 Td [(W) -400 (R) -400 (I) -400 (T) -400 (T) -400 (E) -400 (N) -1100 (H) -400 (E) -400 (R) -400 (E)] TJ ET " +
                     flow("The text below it has the usual spaces between its letters and its words.", y=230))
        made = self.word(data)
        spaced = dict(PLAIN, spacing="80")
        self.assertEqual([made.looks(p) for p in made.paragraphs()], [
            [("WRITTEN BY HAND", spaced)], [("WRITTEN HERE", spaced)], [("The text below it has the usual spaces between its letters and its words.", PLAIN)]])
        self.stands(data)

    def test_signs_of_the_font_symbol(self):
        data = scene(b"BT /S 10 Tf 20 300 Td (\267) Tj /T 10 Tf 15 0 Td (The first of them) Tj ET BT /S 10 Tf 20 286 Td (\267) Tj /T 10 Tf 15 0 Td (The second one) Tj ET "
                     b"BT /T 10 Tf 20 250 Td (An angle ) Tj /S 10 Tf (a) Tj /T 10 Tf ( of 90 degrees, and ) Tj /S 10 Tf (\256) Tj /T 10 Tf ( it goes on.) Tj ET",
                     dict(symbol=TEXT.replace(b"/Helvetica /Encoding /WinAnsiEncoding", b"/Symbol")), fonts=b"/S @symbol")
        made = self.word(data)
        self.assertEqual(made.texts(), ["The first of them", "The second one", "An angle \u03b1 of 90 degrees, and \u2192 it goes on."])
        first, second, text = made.paragraphs()
        # The signs of that font have numbers of their own.
        self.assertEqual([self.list(made, p) for p in (first, second)], [("bullet", "\uf0b7", "1", "300")] * 2)
        self.assertEqual({look["rFonts"] for _, look in made.looks(text)}, {"Arial"})

    def test_letters_can_be_drawn_in_any_order(self):
        # Each third letter of the line, then the next ones.
        text, x, goes = "A line whose letters come in three goes", 20, [b"", b"", b""]
        for i, letter in enumerate(text):
            if letter != " ":
                goes[i % 3] += at(x, 240, letter)
            x += wide(letter)
        self.assertEqual(self.word(scene(flow(TWICE, y=310) + b"".join(goes) + flow(TWICE, y=200))).texts(), [TWICE, text, TWICE])

    def test_empty_lines(self):
        data = tagged(b"/P << /MCID 0 >> BDC " + at(20, 300, "The first line of the address") + at(20, 288, "and the second one") + at(20, 264, "The line below the empty one") + at(20, 252, "and the last line of it") + b"EMC /P << /MCID 1 >> BDC " +
                      flow(TWICE, y=220) + b"EMC", (b"P", b"", [0]), (b"P", b"", [1]))
        self.assertEqual(self.word(data).texts(), ["The first line of the address and the second one", "The line below the empty one and the last line of it", TWICE])
        self.stands(data)

    def test_wide_gaps_become_tabs(self):
        data = scene(said(20, 300, "Name") + said(90, 300, "Anna") + said(20, 270, "Page numbers") + said(200, 270, "17") + said(20, 240, "The contents") + said(80, 240, "." * 30) + said(200, 240, "4"))
        made = self.word(data)
        self.assertEqual(made.texts(), ["Name\tAnna", "Page numbers\t17", "The contents\t\t4"])
        stops = [[(value(t), round(int(value(t, "w:pos")) / 20), value(t, "w:leader")) for t in p.iterfind("w:pPr/w:tabs/w:tab", SPACES)] for p in made.paragraphs()]
        self.assertEqual(stops[0], [("left", 70, None)])
        self.assertIn("dot", [leader for _, _, leader in stops[2]])
        self.stands(data)

    def test_a_letter_as_high_as_some_lines(self):
        text = ("nce there was a line that began with a letter as high as three of its lines, as in many old books and in some new ones. "
                "The other lines of it begin at the edge of the page as they always do.")
        room = wide("O", 48) + 2
        first = fill(text, 200 - room)[:3]
        rest = fill(text[len(" ".join(first)) + 1:], 200)
        data = scene(b"BT /T 48 Tf 20 266 Td (O) Tj ET " + said(20 + room, 290, *first) + said(20, 254, *rest))
        made = self.word(data)
        letter, below = made.paragraphs()
        self.assertEqual([made.text(letter), made.text(below)], ["O", text])
        frame = letter.find("w:pPr/w:framePr", SPACES)
        self.assertEqual([value(frame, name) for name in ("w:dropCap", "w:lines", "w:wrap", "w:vAnchor", "w:hAnchor")], ["drop", "3", "around", "text", "text"])
        self.stands(data)

    def test_columns(self):
        one = ("In the first of the two columns there is a text that has many lines, because only so it can be told from a table with two cells. It says nothing that anybody would have to know, "
               "and it goes on for a while, until the column is full and its next words have to be looked for beside it, where the second one begins at the same height as this.")
        two = "Another paragraph follows that one, with a little room between both of them, and it is not as long."
        three = "Here is what comes next. The lines of this column are as wide as those of the other one, and all of them begin at its edge, which is farther to the right."
        four = "At last there is one more of them with a few lines, so that both of the columns are about as long as each other, and nobody can take them for something else."
        data = book((b"BT /B 14 Tf 40 550 Td (Two columns of text below a line above both) Tj ET " + flow(one, x=40, y=520, width=160) + flow(two, x=40, y=380, width=160) +
                     flow(three, x=220, y=520, width=160) + flow(four, x=220, y=440, width=160), b"/MediaBox [0 0 420 595]"))
        made = self.word(data)
        self.assertEqual([t.replace("\v", "") for t in made.texts()], ["Two columns of text below a line above both", one, two, three, four])
        above, columns = made.sections()
        self.assertIsNone(value(above.find("w:cols", SPACES), "w:num"))
        self.assertEqual((value(columns.find("w:type", SPACES)), value(columns.find("w:cols", SPACES), "w:num"), value(columns.find("w:cols", SPACES), "w:space")), ("continuous", "2", "400"))
        self.stands(data)

    def test_text_from_the_right_to_the_left(self):
        room = lambda line, size=10: sum(WIDTHS[c] for c in line) * size / 1000
        text = "abc defg ab cdef gabc de fgab cde fg abc defab gfe dc bag fed cba ab cd efg abcd ef gab"
        drawn = lambda y, text, **more: flow(text, y=y, align="right", font=b"/H", wide=room, drawn=lambda line: line[::-1], **more)
        data = scene(drawn(300, text) + drawn(240, text, first=20) + drawn(180, "ab cde"), dict(hebrew=HEBREW), fonts=b"/H @hebrew")
        made = self.word(data)
        self.assertEqual(made.texts(), [text.translate(LETTERS)] * 2 + ["ab cde".translate(LETTERS)])
        for paragraph in made.paragraphs():
            shape = made.shape(paragraph)
            self.assertEqual((shape["bidi"], shape["jc"]), (dict(val="1"), dict(val="left")))
        self.stands(data)

    def test_points_and_brackets_from_the_right_to_the_left(self):
        def ending(y, *parts):
            """Letters from the left to the right, and over the middle of each the points that belong to it."""
            x, content = 220 - sum(WIDTHS[p[0]] for p in parts) / 100, b""
            for own, *points in parts:
                content += said(x, y, "\\" + own if own in "()" else own, font=b"/H 10 Tf") + b"".join(said(x + WIDTHS[own] / 200, y, p, font=b"/H 10 Tf") for p in points)
                x += WIDTHS[own] / 100
            return content
        data = scene(ending(300, "c", "bh", "a", " ", "f", "ei", "d") + ending(260, "g", " ", "(", "ch", "b", ")", " ", "a"), dict(hebrew=HEBREW), fonts=b"/H @hebrew")
        self.assertEqual(self.word(data).texts(), ["deif abhc".translate(LETTERS), "a (bch) g".translate(LETTERS)])


LONG = "A line of text that belongs to this page and is long enough to be read as one with several others below it, so that everybody can see where its edges are."
SMALL = b"/T 8 Tf"


def filled(*more, count=8):
    """A page full of paragraphs between y 500 and y 114, with something above and below them."""
    return b"".join(flow(LONG, x=60, y=500 - 50 * i, width=300) for i in range(count)) + b"".join(more), b"/MediaBox [0 0 420 595]"


FONTS = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"


def embedded(file, name, codes, said, flags=4, angle=0):
    """The font /S of a page, cut down to some letters of a font of this computer. Says how the page writes them and lets the file say what it wants about them."""
    font = ttLib.TTFont(FONTS / file)
    known = {c: g for t in font["cmap"].tables if t.platformID == 3 for c, g in t.cmap.items()}
    glyphs = [font.getGlyphID(known[c]) for c in codes]
    cutter = subset.Subsetter(subset.Options(retain_gids=True, layout_features=[], hinting=False, name_IDs=[], glyph_names=False, drop_tables=["meta", "PCLT"]))
    cutter.populate(gids=glyphs)
    cutter.subset(font)
    font.save(out := BytesIO())
    widths = b" ".join(b"%d [%.0f]" % (g, font["hmtx"][font.getGlyphName(g)][0] * 1000 / font["head"].unitsPerEm) for g in glyphs)
    pairs = b" ".join(b"<%04x> <%s>" % (g, text.encode("utf-16be").hex().encode()) for g, text in zip(glyphs, said))
    name = b"/ABCDEF+" + name
    return dict(
        font=b"<< /Type /Font /Subtype /Type0 /BaseFont %s /Encoding /Identity-H /DescendantFonts [@cid] /ToUnicode @said >>" % name,
        cid=b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont %s /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /CIDToGIDMap /Identity /W [%s] /FontDescriptor @details >>" % (name, widths),
        details=b"<< /Type /FontDescriptor /FontName %s /Flags %d /FontBBox [-200 -300 1200 1000] /ItalicAngle %d /Ascent 900 /Descent -210 /CapHeight 700 /StemV 80 /FontFile2 @program >>" % (name, flags, angle),
        program=core.stream(out.getvalue().hex().encode() + b">", b"/Filter /ASCIIHexDecode /Length1 %d" % len(out.getvalue())),
        said=core.stream(b"/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapType 2 def 1 begincodespacerange <0000> <ffff> endcodespacerange %d beginbfchar %s endbfchar endcmap end end" % (len(glyphs), pairs)),
    ), lambda x, y, text: b"BT /S 10 Tf %.4g %.4g Td <%s> Tj ET\n" % (x, y, b"".join(b"%04x" % glyphs[codes.index(ord(c))] for c in text))


@unittest.skipUnless(ttLib and all((FONTS / name).exists() for name in ("wingding.ttf", "arial.ttf", "ariali.ttf")), "needs fontTools and fonts of Windows")
class TestFonts(Converting):
    WORD = "Hidden words"

    def written(self, file, name, *more, said=None):
        letters = sorted(set(self.WORD))
        parts, write = embedded(file, name, [ord(c) for c in letters], said or letters, *more)
        made = self.word(scene(write(20, 300, self.WORD) + flow(TWICE, y=280), parts, fonts=b"/S @font"))
        return made.looks(made.paragraphs()[0])

    def test_signs_of_fonts_without_characters(self):
        # Such a font only knows their numbers. With the characters that the file tells, a program would take the signs of another font.
        parts, write = embedded("wingding.ttf", b"Wingdings", [0xf0d8, 0xf0a7], "\u27a2\u25aa")
        x = 20 + wide("A box ")
        data = scene(write(20, 300, "\uf0d8") + at(38, 300, "The first entry") + write(20, 286, "\uf0d8") + at(38, 286, "The second entry") + at(20, 250, "A box") + write(x, 250, "\uf0a7") + at(x + 7.5, 250, "in a line."), parts, fonts=b"/S @font")
        made = self.word(data)
        self.assertEqual(made.looks(made.paragraphs()[2]), [("A box ", PLAIN), ("\uf0a7", dict(rFonts="Wingdings", sz="20")), (" in a line.", PLAIN)])
        self.assertEqual({made.style(p) for p in made.paragraphs()[:2]}, {"ListParagraph"})
        (level,) = [n for n in made.part("word/numbering.xml").iter(tag("w:lvl")) if value(n, "w:ilvl") == "0"]
        self.assertEqual((value(level.find("w:lvlText", SPACES)), level.find("w:rPr/w:rFonts", SPACES).get(tag("w:ascii"))), ("\uf0d8", "Wingdings"))
        self.alike(data)

    def test_letters_without_a_character(self):
        # The file says that nobody knows them, but the font of this computer does.
        self.assertEqual(self.written("arial.ttf", b"Arial", 32, said="\0" * len(set(self.WORD))), [(self.WORD, PLAIN)])

    def test_sloped_letters_are_italic(self):
        # Also if the file does not say so in the right place.
        self.assertEqual(self.written("ariali.ttf", b"Arial,Italic", 32, -12), [(self.WORD, dict(PLAIN, i="1"))])


class TestPages(Converting):
    def margins(self, made, kind="header"):
        """What stands above or below the pages: which of them, and its paragraphs."""
        targets = made.targets()
        return [{value(r, "w:type"): [made.said(p) for p in made.part("word/" + targets[value(r, "r:id")]).iter(tag("w:p"))] for r in s.iterfind(f"w:{kind}Reference", SPACES)} for s in made.sections()]

    def sizes(self, made):
        return [tuple(int(value(s.find("w:pgSz", SPACES), name)) / 20 for name in ("w:w", "w:h")) for s in made.sections()]

    def test_what_stands_on_each_page_becomes_its_header(self):
        above = said(60, 555, "The report of the year", font=SMALL) + b".5 w 60 548 m 360 548 l S "
        data = book(*(filled(*([above] if n > 1 else []), said(200, 30, f"Page {n} of 3", font=SMALL)) for n in range(1, 4)))
        made = self.word(data)
        self.assertEqual(self.margins(made), [dict(default=["The report of the year"])])
        self.assertEqual(self.margins(made, "footer"), [dict(default=["Page {PAGE}2 of {NUMPAGES}3"], first=["Page {PAGE}1 of {NUMPAGES}3"])])
        self.assertIsNotNone(made.sections()[0].find("w:titlePg", SPACES))
        self.assertEqual(made.texts(), [LONG] * 24)
        self.stands(data)

    def test_the_pages_on_the_left_have_headers_of_their_own(self):
        left = lambda n: (said(60, 555, "The left side", font=SMALL), said(60, 30, str(n), font=SMALL))
        right = lambda n: (said(300, 555, "The right side", font=SMALL), said(350, 30, str(n), font=SMALL))
        data = book(*(filled(*(right(n) if n % 2 else left(n))) for n in range(11, 16)))
        made = self.word(data)
        self.assertEqual(self.margins(made), [dict(default=["The right side"], even=["The left side"])])
        self.assertEqual(self.margins(made, "footer"), [dict(default=["{PAGE}11"], even=["{PAGE}12"])])
        self.assertEqual(value(made.sections()[0].find("w:pgNumType", SPACES), "w:start"), "11")
        self.assertIsNotNone(made.part("word/settings.xml").find("w:evenAndOddHeaders", SPACES))
        self.stands(data)

    def test_pages_without_headers(self):
        data = book(filled(), filled())
        made = self.word(data)
        self.assertEqual([name for name in made.names if "header" in name or "footer" in name], [])
        self.assertEqual(self.sizes(made), [(420, 595)])
        self.assertEqual(made.texts(), [LONG] * 16)
        self.stands(data)

    def test_pages_of_different_sizes(self):
        data = book(filled(), (flow(LONG, x=40, y=260, width=500) + flow(LONG, x=40, y=200, width=500), b"/MediaBox [0 0 595 300]"),
                    (flow(LONG, x=40, y=300, width=150), b"/Rotate 90"), (flow(LONG, x=60, y=300, width=150), b"/CropBox [40 100 230 330]"))
        made = self.word(data)
        self.assertEqual(self.sizes(made), [(420, 595), (595, 300), (340, 240), (190, 230)])
        self.assertEqual([value(s.find("w:pgSz", SPACES), "w:orient") for s in made.sections()], [None, "landscape", "landscape", None])
        with pymupdf.open(stream=self.printed()) as file:
            self.assertEqual([(round(p.rect.width), round(p.rect.height)) for p in file], [(420, 595), (595, 300), (340, 240), (190, 230)])

    def test_empty_pages_stay(self):
        data = book(said(20, 300, "The first page"), b"", said(20, 300, "The third page"))
        self.assertEqual(self.word(data).texts(), ["The first page", "The third page"])
        self.stands(data)
        # And a document of nothing else.
        self.assertEqual(self.sizes(self.word(book(b""))), [(240, 340)])
        self.assertEqual([len(page) for page in self.places(self.printed())], [0])

    def test_text_beyond_the_edge_of_the_page(self):
        # Word sets each letter on a line of its own if the edge of the text lies outside of the page.
        made = self.word(book(at(20, 310, SENTENCE)))
        self.assertEqual(made.texts(), [SENTENCE])
        self.assertEqual([int(value(e, "w:right")) for e in made.body.iter(tag("w:pgMar"))], [0])

    def test_text_at_the_edge_of_a_small_page(self):
        data = book((flow(SENTENCE, x=6, y=104, width=188) + flow(SENTENCE, x=6, y=62, width=188) + at(6, 8, "Down here."), b"/MediaBox [0 0 200 120]"))
        self.assertEqual(self.word(data).texts(), [SENTENCE, SENTENCE, "Down here."])
        self.stands(data)

    def test_words_that_reach_beyond_the_paper(self):
        # In the text they would begin a page of their own.
        content = flow(TWICE, y=390, width=240) + flow(TWICE, y=300, width=240)
        data = book((content + at(20, 2, "Below the page"), WIDE), (content, WIDE))
        made = self.word(data)
        self.assertEqual((made.texts(made.body), [made.text(b) for b in made.body.iter(tag("w:txbxContent"))]), ([TWICE] * 4, ["Below the page"]))
        self.stands(data)

    def test_a_page_with_edges_of_its_own(self):
        content = flow(TWICE, y=310) + flow(TWICE, y=250) + flow(TWICE, y=190)
        data = book(content, flow(TWICE, x=60, y=280, width=120) + flow(TWICE, x=60, y=170, width=120), content)
        self.assertEqual([t.strip() for t in self.word(data).texts()], [TWICE] * 8)
        self.stands(data)

    def test_layers_that_are_off_stay_out(self):
        more = dict(on=b"<< /Type /OCG /Name (One) >>", off=b"<< /Type /OCG /Name (Two) >>")
        data = scene(flow(TWICE, y=310) + b"/OC /L1 BDC " + at(20, 240, "On the first layer") + b"EMC /OC /L2 BDC " + at(20, 200, "On the second layer") + b"EMC", more, resources=b"/Properties << /L1 @on /L2 @off >>",
                     catalog=b"/OCProperties << /OCGs [@on @off] /D << /OFF [@off] /Order [@on @off] >> >>")
        field = dict(Do="field", At=1, Fields=[dict(Kind="Text", Name="name", Area=[60, 241, 100, 14], Value="Anna")])
        self.assertEqual(self.word(data).texts(), [TWICE, "On the first layer"])
        # What somebody has switched since the document was opened counts, also if there are values that nobody has saved.
        self.assertEqual(self.word(data, field, dict(Do="fill", Name="name", Values=["Berta"]), layers={0: False, 1: True}).texts(), [TWICE, "On the second layer", "Berta"])

    def test_some_of_the_pages(self):
        data = book(*(said(20, 300, f"The {n} page") for n in ("first", "second", "third", "last")))
        self.assertEqual(self.word(data, Pages=[3, 1]).texts(), ["The third page", "The first page"])
        self.assertEqual([len(page) for page in self.places(self.printed())], [3, 3])
        for pages in ([5], [0]):
            self.word(data, fail="ArgumentOutOfRangeException", Pages=pages)
        self.word(data, fail="ArgumentException", Pages=[2, 2])

    def test_a_line_around_the_page(self):
        data = book(*(filled(b"1 w 30 30 m 390 30 l 390 565 l 30 565 l h S ") for _ in range(2)))
        made = self.word(data)
        borders = made.sections()[0].find("w:pgBorders", SPACES)
        self.assertEqual({local(b): (value(b), value(b, "w:sz"), value(b, "w:space")) for b in borders}, {side: ("single", "8", "30") for side in ("top", "left", "bottom", "right")})
        self.assertEqual(value(borders, "w:offsetFrom"), "page")
        self.assertEqual([*made.body.iter(tag("w:drawing"))], [])
        self.stands(data)


def grid(across, down, width=.5):
    """The lines of a table between some places from left to right and from the top down."""
    lines = [(x, down[0], x, down[-1]) for x in across] + [(across[0], y, across[-1], y) for y in down]
    return b"%g w " % width + b"".join(b"%g %g m %g %g l S " % line for line in lines)


def cells(across, top, *texts, step=12):
    """The lines of the cells of a row, each a list of them."""
    return b"".join(said(x + 4, top - step - step * i, line) for x, lines in zip(across, texts) for i, line in enumerate(lines))


class TestTables(Converting):
    def test_lines_make_a_table(self):
        across, down = [20, 90, 150, 220], [300, 280, 260, 240]
        rows = [("Year", "Heating", "Water"), ("2024", "12,450", "3,100"), ("2025", "11,020", "2,990")]
        content = said(20, 320, "The costs of each year") + b"0.8 0.9 1 rg 20 280 200 20 re f 0 g " + grid(across, down)
        for i, row in enumerate(rows):
            content += b"".join(said(x + 4, down[i] - 14, text, font=b"/T 10 Tf" if i else b"/B 10 Tf") for x, text in zip(across, row))
        made = self.word(book(content + said(20, 215, "They went down.")))
        self.assertEqual([local(e) for e in made.body], ["p", "tbl", "p", "sectPr"])
        self.assertEqual(made.tables(), [[[dict(Text=t, Ground="CCE6FF") if i == 0 else dict(Text=t) for t in row] for i, row in enumerate(rows)]])
        table = made.body.find("w:tbl", SPACES)
        self.assertEqual([value(c, "w:w") for c in table.iterfind("w:tblGrid/w:gridCol", SPACES)], ["1400", "1200", "1400"])
        style = made.styles[value(table.find("w:tblPr/w:tblStyle", SPACES))]
        self.assertEqual({local(e): value(e, "w:sz") for e in style.iterfind("w:tblPr/w:tblBorders/*", SPACES)}, dict.fromkeys(("top", "left", "bottom", "right", "insideH", "insideV"), "4"))
        self.assertEqual(made.looks(made.find("Heating")), [("Heating", PLAIN | dict(b="1"))])
        self.stands(self.source.read_bytes())

    def test_cells_can_reach_over_others(self):
        lines = b".5 w 20 300 200 -80 re S 20 280 m 220 280 l S 20 260 m 220 260 l S 100 240 m 220 240 l S 100 280 m 100 220 l S 160 280 m 160 220 l S "
        texts = ((80, 286, "Over all of them"), (24, 266, "Left"), (24, 250, "Two rows"), (104, 266, "A"), (164, 266, "B"), (104, 246, "C"), (164, 246, "D"), (104, 226, "E"), (164, 226, "F"))
        made = self.word(book(lines + b"".join(said(x, y, text) for x, y, text in texts)))
        self.assertEqual(made.tables(), [[[dict(Text="Over all of them", Wide=3)], [dict(Text="Left"), dict(Text="A"), dict(Text="B")],
                                          [dict(Text="Two rows", High=2), dict(Text="C"), dict(Text="D")], [dict(Text="E"), dict(Text="F")]]])
        self.stands(self.source.read_bytes())

    def test_tables_without_lines(self):
        rows = [("Name", "Place", "Rooms"), ("Anna Miller", "Hamburg", "4"), ("Bert Smith", "Munich", "2"), ("Cleo Brown", "Berlin", "11"), ("Dora Klein", "Cologne", "3")]
        content = said(20, 310, "Who lives where")
        for i, row in enumerate(rows):
            font, end = (b"/T 10 Tf", wide(row[2])) if i else (b"/B 10 Tf", pymupdf.get_text_length(row[2], "hebo", 10))
            content += b"".join(said(x, 280 - 16 * i, text, font=font) for x, text in ((20, row[0]), (110, row[1]), (200 - end, row[2])))
        made = self.word(book(content))
        self.assertEqual(made.tables(), [[[dict(Text=t) for t in row] for row in rows]])
        table = made.body.find("w:tbl", SPACES)
        self.assertEqual({made.shape(made.find(row[2]))["jc"].get("val") for row in rows}, {"right"})
        self.assertFalse([e for s in made.chain(value(table.find("w:tblPr/w:tblStyle", SPACES))) for e in s.iterfind("w:tblPr/w:tblBorders/*", SPACES)])
        self.assertFalse([*table.iter(tag("w:tcBorders"))])
        self.stands(self.source.read_bytes())

    def test_colors_tell_cells_and_the_lines_between_them(self):
        def colored(more=b""):
            return b"".join(b"%s rg %g %g %g 20 re f " % (b".2 .4 .7" if i == 0 else b".85 .9 .97", 20 + j * 70, 280 - 22 * i, 68) for i in range(3) for j in range(3)) + more + b"0 g "

        texts = b"".join((b"1 g " if i == 0 else b"0 g ") + said(24 + 70 * j, 286 - 22 * i, f"R{i} C{j}") for i in range(3) for j in range(3))
        rows = [[dict(Text=f"R{i} C{j}", Ground="D9E6F7" if i else "3366B2") for j in range(3)] for i in range(3)]
        # The paper or a color shows between them.
        for ground, color in ((b"", "FFFFFF"), (b".6 0 0 rg 18 234 212 68 re f ", "990000")):
            made = self.word(book(ground + colored() + texts))
            self.assertEqual(made.tables(), [rows])
            middle = [*made.body.iter(tag("w:tc"))][4]
            self.assertEqual(made.edges(middle), dict.fromkeys(("top", "left", "bottom", "right"), (16, color)))
            self.stands(self.source.read_bytes())
        # Or narrow areas of another color lie on a common ground.
        strips = b"1 g " + b"".join(b"%g 236 2 64 re f " % x for x in (88, 158)) + b"".join(b"20 %g 208 2 re f " % y for y in (278, 256))
        made = self.word(book(b".85 .9 .97 rg 20 236 208 64 re f .2 .4 .7 rg 20 280 208 20 re f " + strips + b"0 g " + texts))
        self.assertEqual(made.tables(), [rows])
        self.assertEqual(made.edges([*made.body.iter(tag("w:tc"))][4]), dict.fromkeys(("top", "left", "bottom", "right"), (16, "FFFFFF")))

    def test_tables_in_tables(self):
        content = b".5 w 20 180 200 120 re S 100 180 m 100 300 l S " + grid([110, 150, 200], [270, 250, 230])
        texts = ((24, 286, "Outside"), (104, 286, "And in it:"), (114, 256, "a"), (154, 256, "b"), (114, 236, "c"), (154, 236, "d"), (104, 200, "Below that"))
        made = self.word(book(content + b"".join(said(x, y, text) for x, y, text in texts)))
        self.assertEqual(len(made.tables()), 1)
        cell = [*made.body.find("w:tbl", SPACES).iterfind("w:tr/w:tc", SPACES)][1]
        self.assertEqual([local(e) for e in cell], ["tcPr", "p", "tbl", "p"])
        self.assertEqual(made.table(cell.find("w:tbl", SPACES)), [[dict(Text="a"), dict(Text="b")], [dict(Text="c"), dict(Text="d")]])
        self.stands(self.source.read_bytes())

    def test_tables_go_on_on_the_next_page(self):
        across = [20, 60, 220]
        a = fill("The first of the rows has a text that goes on for some lines, as those in many tables do.", 152)
        b = fill("Another one, which has a few lines as well and says nothing.", 152)
        c = fill("It goes on over the end of the page and has several lines on both of them, so that nobody could think that what stands there is another row, although a line has been drawn between both of its parts.", 152)
        down = [310, 292, 250, 220, 178]
        first = grid(across, down) + cells(across, 310, ["No"], ["What"]) + cells(across, 292, ["1"], a) + cells(across, 250, ["2"], b) + cells(across, 220, ["3"], c[:3])
        second = grid(across, [310, 292, 238, 220]) + cells(across, 310, ["No"], ["What"]) + cells(across, 292, [], c[3:]) + cells(across, 238, ["4"], ["The last one"])
        made = self.word(book(first, second + said(20, 196, "And this comes after it.")))
        rows = [("No", "What"), ("1", " ".join(a)), ("2", " ".join(b)), ("3", " ".join(c)), ("4", "The last one")]
        self.assertEqual(made.tables(), [[[dict(Text=t) for t in row] for row in rows]])
        # The first row stands on both pages, and only one of them is divided.
        properties = [[local(e) for e in row.find("w:trPr", SPACES)] for row in made.body.iter(tag("w:tr"))]
        self.assertEqual(properties, [["trHeight", "tblHeader"], ["trHeight"], ["trHeight"], [], ["trHeight"]])
        self.assertNotIn("\f", made.text(made.body))
        # On the second page the rest of a row begins right below its line.
        self.stands(self.source.read_bytes(), most=2.5)

    def test_a_frame_around_each_page(self):
        # Excel prints wider lines around the cells of a page. Between two rows of the table they are none.
        across = [20, 90, 220]
        def page(first, count):
            down = [310 - 18 * i for i in range(count + 1)]
            return grid(across, down, .25) + b"1.5 w 20 %d 200 %d re S " % (down[-1], 310 - down[-1]) + b"".join(cells(across, y, [str(first + i)], [f"The row {first + i}"], step=13) for i, y in enumerate(down[:-1]))

        made = self.word(book(page(1, 16), page(17, 16), page(33, 5)))
        (table,) = made.body.iter(tag("w:tbl"))
        sides = [made.edges(row.find("w:tc", SPACES)) for row in table.iter(tag("w:tr"))]
        self.assertEqual(len(sides), 37)
        self.assertEqual([s["top"][0] for s in sides], [12] + [2] * 36)
        self.assertEqual([s["bottom"][0] for s in sides], [2] * 36 + [12])
        self.assertEqual({(s["left"][0], s["right"][0]) for s in sides}, {(12, 2)})
        self.stands(self.source.read_bytes())

    def test_cells_whose_text_is_colored_again(self):
        # Word does so. The pieces below each other are no bars of a chart.
        across, down = [20, 120, 220], [300, 286, 272, 258]
        def ground(x, top, bottom):
            return b".7 .8 .9 rg %g %g 99.5 %g re f %g %g 88 %g re f " % (x + .25, bottom + .25, top - bottom - .5, x + 6, bottom + .25, top - bottom - .5)

        colors = ground(20, 300, 272) + ground(20, 272, 258) + b"".join(ground(120, *row) for row in zip(down, down[1:]))
        lines = b"1 g " + b"".join(b"%g %g %g .5 re f " % (x, y - .25, 220 - x) for x, y in zip([20, 120, 20, 20], down)) + b"".join(b"%g 258 .5 42 re f " % (x - .25) for x in across)
        words = b"0 g " + at(26, 282, "Both") + at(126, 290, "1") + at(126, 276, "2") + at(26, 262, "Third") + at(126, 262, "3")
        made = self.word(book(colors + lines + words + flow(TWICE, y=230)))
        (table,) = made.body.iter(tag("w:tbl"))
        rows = [[(made.text(cell), cell.find("w:tcPr/w:vMerge", SPACES) is not None) for cell in row.iter(tag("w:tc"))] for row in table.iter(tag("w:tr"))]
        self.assertEqual(rows, [[("Both", True), ("1", False)], [("", True), ("2", False)], [("Third", False), ("3", False)]])

    def test_a_drawing_behind_a_table_in_a_cell(self):
        # A place on the page would count from the cell there.
        across, down = [20, 120, 220], [300, 270, 150]
        chart = b"1 0 0 RG 1 w 30 160 m 50 200 l 70 180 l 90 230 l S 0 0 1 RG 30 230 m 50 180 l 70 210 l 90 170 l S 0 G .8 w "
        inner = grid([60, 76, 92], [190, 176, 162], .8) + at(64, 180, "3") + at(80, 180, "4") + at(64, 166, "5") + at(80, 166, "6")
        data = book(grid(across, down) + cells(across, 300, ["First"], ["Second"]) + cells([120], 270, ["Third"]) + chart + inner)
        made = self.word(data)
        (drawing,) = made.body.iter(tag("wp:anchor"))
        self.assertEqual([drawing.find(f"wp:position{way}", SPACES).get("relativeFrom") for way in "HV"], ["column", "paragraph"])
        self.alike(data)

    def test_rows_can_stay_whole(self):
        across = [20, 60, 220]
        lines = fill("Each of the rows of this table has a few lines, and none of them has ever been divided by the end of a page.", 152)
        high = 12 * len(lines) + 6
        def rows(top, first, count):
            down = [top - high * i for i in range(count + 1)]
            return grid(across, down) + b"".join(cells(across, down[i], [str(first + i)], lines) for i in range(count))

        # Two more lines would have found room below the third row.
        made = self.word(book(rows(310, 1, 4), rows(310, 5, 4), rows(310, 9, 2)))
        self.assertEqual(len(made.tables()), 1)
        self.assertEqual([r[0]["Text"] for r in made.tables()[0]], [str(i) for i in range(1, 11)])
        self.stands(self.source.read_bytes())

    def test_a_diagram_stays_together(self):
        def box(x, y, width, height, *texts):
            rows = b"".join(at(x + (width - .9 * wide(text)) / 2, y + height / 2 - 3 + 5.5 * (len(texts) - 1) - 11 * i, text, 9) for i, text in enumerate(texts))
            return b"q .8 .9 1 rg .2 .3 .6 RG .8 w %g %g %g %g re B Q " % (x, y, width, height) + rows

        def arrow(x, y, to, end):
            return b"q .2 .3 .6 RG .2 .3 .6 rg .8 w %g %g m %g %g l S %g %g m %g %g l %g %g l f Q " % (x, y, to, end, to, end, to - 3, end + 6, to + 3, end + 6)
        parts = (box(100, 300, 100, 24, "Start") + arrow(150, 300, 150, 280) + box(100, 250, 100, 30, "Read the file", "and check it") + arrow(150, 250, 80, 220) + arrow(150, 250, 220, 220) +
                 box(30, 190, 100, 30, "It is damaged") + box(170, 190, 100, 30, "It can be read") + at(88, 238, "no", 8) + at(196, 238, "yes", 8))
        data = book((flow(TWICE, y=390, width=260) + parts + flow(TWICE, y=160, width=260), WIDE))
        made = self.word(data)
        self.assertEqual(made.texts(), [TWICE, TWICE])
        (drawing,) = made.drawings()
        self.assertEqual((drawing[0], set(drawing[3])), ("inline", {"wsp"}))
        self.assertEqual(sorted(made.text(b) for b in made.body.iter(tag("w:txbxContent"))), ["It can be read", "It is damaged", "Read the file and check it", "Start", "no", "yes"])
        self.stands(data)
        self.alike(data)
        # Where everything keeps its place, each box keeps its own. Cells touch each other.
        self.assertGreater(len(self.word(data, Layout="Fixed").drawings()), 1)
        cells = b"".join(b"q %s rg %g %g 60 20 re f Q " % (b".8 .9 1" if (i + k) % 2 else b".9 .9 .9", 20 + 60 * i, 200 - 20 * k) + at(25 + 60 * i, 206 - 20 * k, f"Cell {i}{k}") for i in range(3) for k in range(3))
        self.assertEqual([len(t) for t in self.word(book((flow(TWICE, y=390, width=260) + cells, WIDE))).tables()], [3])

    def test_a_box_keeps_its_sides(self):
        made = self.word(book(flow(TWICE, y=310) + b".5 w 20 90 200 100 re S " + at(24, 176, "Only this") + at(20, 60, "And what comes after it")))
        self.assertEqual([(w, h) for _, w, h, _ in made.drawings()], [(200, 100)])
        self.assertFalse([*made.body.iter(tag("w:pBdr"))])
        self.stands(self.source.read_bytes())

    def test_empty_lines_in_cells(self):
        across, down = [20, 80, 220], [310, 292, 226]
        content = grid(across, down) + cells(across, 310, ["No"], ["What"]) + cells(across, 292, ["1"], ["One line of a text", "", "", "and one below"])
        made = self.word(book(content))
        self.assertEqual(made.tables()[0][1][1]["Text"].replace("\n", " ").split(), "One line of a text and one below".split())
        self.stands(self.source.read_bytes())

    def test_a_frame_is_no_table(self):
        text = fill("What stands in a frame of its own is a paragraph with a line around it and no table.", 188)
        content = said(20, 310, "Before the frame") + b".9 .95 .85 rg 1 w 20 250 200 46 re B 0 g " + b"".join(said(26, 284 - 12 * i, line) for i, line in enumerate(text)) + said(20, 226, "After it")
        made = self.word(book(content))
        self.assertEqual(made.tables(), [])
        shape = made.shape(made.find("frame of its own"))
        self.assertEqual({k: v["val"] for k, v in {local(e): dict(val=value(e)) for e in made.find("frame of its own").iterfind("w:pPr/w:pBdr/*", SPACES)}.items()}, dict.fromkeys(("top", "left", "bottom", "right"), "single"))
        self.assertEqual(shape["shd"]["fill"], "E6F2D9")
        self.stands(self.source.read_bytes())


def rounded(x, y, r, t, more=b"S", k=8):
    """A box with round corners."""
    return (b" %g %g m %g %g l %g %g %g %g %g %g c %g %g l %g %g %g %g %g %g c %g %g l %g %g %g %g %g %g c %g %g l %g %g %g %g %g %g c h %s "
            % (x + k, y, r - k, y, r - 3, y, r, y + 3, r, y + k, r, t - k, r, t - 3, r - 3, t, r - k, t, x + k, t, x + 3, t, x, t - 3, x, t - k, x, y + k, x, y + 3, x + 3, y, x + k, y, more))


class TestFigures(Converting):
    def test_pictures_stay_as_they_are(self):
        jpeg = saved(photo(), "JPEG", quality=85)
        seen = numpy.zeros((40, 60), numpy.uint8)
        seen[10:30, 20:50] = 255
        parts = dict(image=picture(120, 120, jpeg, b"/ColorSpace /DeviceRGB /BitsPerComponent 8", b"/DCTDecode"),
                     seen=picture(60, 40, numpy.full((40, 60, 3), (200, 60, 30), numpy.uint8).tobytes(), b"/ColorSpace /DeviceRGB /BitsPerComponent 8 /SMask @mask"),
                     mask=picture(60, 40, seen.tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8"))
        content = flow(SENTENCE, y=310) + b"q 80 0 0 80 20 200 cm /Im Do Q " + flow("Here a second one follows, with an edge nobody can see.", y=180) + b"q 120 0 0 80 60 60 cm /Seen Do Q " + said(20, 40, "And the last line")
        data = scene(content, parts, forms=b"/Seen @seen")
        made = self.word(data)
        self.assertEqual([(d[0], round(d[1]), round(d[2]), d[3]) for d in made.drawings()], [("inline", 80, 80, ["pic"]), ("inline", 64, 44, ["pic"])])
        self.assertEqual({k: v for k, v in [*made.body.iter(tag("wp:effectExtent"))][1].items()}, dict(l="482600", t="228600", r="228600", b="228600"))
        first, second = made.media()
        self.assertEqual(first, jpeg)
        # What nobody can see of the other one is cut off.
        image = Image.open(BytesIO(second))
        self.assertEqual((image.format, image.mode, image.size), ("PNG", "RGBA", (32, 22)))
        self.assertEqual(image.getpixel((16, 11)), (200, 60, 30, 255))
        self.assertEqual(image.getpixel((0, 0))[3], 0)
        out = self.printed()
        self.stands(data, out)
        self.alike(data, out)

    def test_drawings_become_shapes(self):
        triangle = b"60 220 m 140 220 l 100 280 l h "
        content = b"%s .9 .3 .1 rg 0 0 .6 RG 2 w %s 0 g 0 G " + flow("Another line of text that stands below that drawing.", y=200) + b"60 120 m 180 120 l 120 170 l h f 1 J 3 w [6 6] 0 d 40 90 m 80 110 120 70 200 90 c S"
        # Many programs draw the area and the line around it on their own.
        for shape in (triangle + b"B", triangle + b"f " + triangle + b"S"):
            data = book(content % (flow(SENTENCE, y=310), shape))
            made = self.word(data)
            self.assertEqual([(d[0], d[3]) for d in made.drawings()], [("inline", ["wsp"]), ("inline", ["wsp", "wsp"])])
            first, second = made.body.iter(tag("w:drawing"))
            shape = next(first.iter(tag("wps:spPr")))
            self.assertEqual(shape.find("a:solidFill/a:srgbClr", SPACES).get("val"), "E64C1A")
            self.assertEqual((shape.find("a:ln", SPACES).get("w"), shape.find("a:ln/a:solidFill/a:srgbClr", SPACES).get("val")), ("25400", "000099"))
            # What its line needs beyond the area.
            self.assertEqual({k: v for k, v in first.find("wp:inline/wp:effectExtent", SPACES).items()}, dict.fromkeys("ltrb", "12700"))
            dashes = next(second.iter(tag("a:custDash")))
            self.assertEqual([(d.get("d"), d.get("sp")) for d in dashes], [("200000", "200000")])
            out = self.printed()
            self.stands(data, out)
            self.alike(data, out)

    def test_colors(self):
        # 8.6.8. A path is black if nobody has said anything else. Colors can also change along the way.
        shade = dict(shade=b"<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [40 0 200 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> /Extend [true true] >>",
                     clear=b"<< /ca .5 >>")
        content = b"40 100 160 40 re f q 40 200 160 60 re W n /Sh sh Q /Half gs 1 0 0 rg 40 30 160 40 re f /Full gs 0 g " + flow(SENTENCE, y=310) + said(20, 160, "And something between them.")
        data = scene(content, shade, resources=b"/Shading << /Sh @shade >> /ExtGState << /Half @clear /Full << /ca 1 >> >>")
        made = self.word(data)
        self.assertEqual([(d[0], round(d[1]), round(d[2]), d[3]) for d in made.drawings()], [("inline", 160, 60, ["wsp"]), ("inline", 160, 40, ["wsp"]), ("inline", 160, 40, ["wsp"])])
        stops = [(s.get("pos"), s.find("a:srgbClr", SPACES).get("val")) for s in made.body.iter(tag("a:gs"))]
        self.assertEqual((stops[0], stops[-1]), (("0", "FF0000"), ("100000", "0000FF")))
        self.assertEqual([[(c.get("val"), [a.get("val") for a in c]) for c in f.iterfind("a:srgbClr", SPACES)] for f in made.body.iter(tag("a:solidFill"))], [[("000000", [])], [("FF0000", ["50000"])]])
        out = self.printed()
        self.stands(data, out)
        self.alike(data, out)

    def test_lines_of_many_pieces(self):
        # Some programs draw each dash as a narrow box, and the first piece of it apart.
        dashes = b"".join(b"%g 200 .24 .72 re f %g 200 3.4 .72 re f " % (x, x + .24) for x in range(20, 180, 8))
        data = book(flow(TWICE, y=310) + dashes + flow(TWICE, y=170))
        self.word(data)

        def dark(data):
            with pymupdf.open(stream=data) as document:
                pix = document[0].get_pixmap(dpi=288, clip=(20, 136, 180, 144))
            return (numpy.frombuffer(pix.samples, numpy.uint8).reshape(pix.height, pix.width, 3).min(2) < 160).any(0).mean()

        before, after = dark(data), dark(self.printed())
        self.assertGreater(before, .4)
        self.assertAlmostEqual(before, after, delta=.03)

    def test_text_goes_around_a_picture(self):
        text = ("This text goes around a picture that stands on the right of it, so its first lines are shorter than those below it. After a while it is as wide as the page again, "
                "because the picture has ended there and nothing else is in the way of it any more.")
        lines = fill(text, 130)
        around = b"".join(said(20, 310 - 12 * i, line) for i, line in enumerate(lines[:6])) + flow(" ".join(lines[6:]), y=238)
        data = book(around + drawn(160, 250, 60, 70) + flow(SENTENCE, y=180))
        made = self.word(data)
        self.assertEqual(made.texts(), [text, SENTENCE])
        self.assertEqual(made.drawings(), [("anchor", 60, 70, ["pic"])])
        self.assertEqual(next(made.body.iter(tag("wp:wrapSquare"))).get("wrapText"), "left")
        out = self.printed()
        self.stands(data, out)
        self.alike(data, out)

    def test_pages_with_nothing_but_a_figure(self):
        data = book(drawn(40, 120, 160, 100), b"1 0 0 rg 60 100 120 90 re f", said(20, 300, "The last page"))
        made = self.word(data)
        self.assertEqual([d[3] for d in made.drawings()], [["pic"], ["wsp"]])
        out = self.printed()
        self.stands(data, out)
        self.alike(data, out)

    def test_a_drawing_of_a_great_many_shapes_is_one_picture(self):
        many = b"".join(b"%.2f %.2f %.2f rg %d %d 6 6 re f\n" % (i % 24 / 24, i // 24 / 24, (i * 7 + 9) % 24 / 24, 60 + 5 * (i % 24), 100 + 5 * (i // 24)) for i in range(576))
        data = book(flow(SENTENCE, y=310) + many + b"1 0 0 RG 2 w 60 100 m 180 220 l S")
        made = self.word(data)
        self.assertEqual([d[3] for d in made.drawings()], [["pic"]])
        # 20.1. An enhanced metafile, which still consists of lines and areas.
        self.assertEqual([m[40:44] for m in made.media()], [b" EMF"])
        out = self.printed()
        self.stands(data, out)
        self.alike(data, out)

    def test_what_stands_on_each_page_belongs_to_the_header(self):
        page = drawn(20, 320, 40, 14) + b"0 .4 .7 RG 1 w 20 314 m 220 314 l S "
        data = book(*(page + told(lines, FIRST, SECOND, THIRD, FOURTH, NEW, top=290) for lines in (SECOND, FIRST, THIRD)))
        made = self.word(data)
        self.assertEqual(made.drawings(), [])
        header = made.part("word/header1.xml")
        self.assertEqual([d[3] for d in made.drawings(header)][:1], [["pic"]])
        self.assertEqual(len(made.media()), 1)
        out = self.printed()
        self.stands(data, out)
        self.alike(data, out)

    def test_boxes_hold_their_text(self):
        inner = said(30, 235, "A text in a box, and below it") + said(30, 223, "a picture with lines over it.") + drawn(60, 100, 80, 60) + b" 1 0 0 RG 2 w 55 95 m 145 165 l S 0 0 1 RG 55 165 m 145 95 l S 0 G " + said(30, 80, "And this goes on below it.")
        data = book(flow(SENTENCE, y=310) + b".9 .95 1 rg " + rounded(20, 40, 220, 250, b"B") + b"0 g " + inner)
        made = self.word(data)
        self.assertEqual(made.texts(), [SENTENCE])
        box = next(made.body.iter(tag("w:txbxContent")))
        self.assertEqual(made.texts(box), ["A text in a box, and below it a picture with lines over it.", "And this goes on below it."])
        # Word allows pictures in there, but no shapes, and no boxes of text at all.
        self.assertEqual([local(e) for e in box.iter() if e.tag in (tag("wps:wsp"), tag("wpg:wgp"), tag("pic:pic"), tag("w:txbxContent"))], ["txbxContent", "pic"])
        out = self.printed()
        self.stands(data, out)
        self.alike(data, out)

    def test_a_box_in_a_box(self):
        text = "What the inner box says goes on for a few lines, so that it is a text."
        around = said(30, 235, "A text in a box, and in it") + said(30, 223, "there is another one.") + rounded(40, 120, 200, 190) + said(30, 90, "And this goes on below it.")
        # The ground and the border of a box can be drawn on their own.
        ground = flow(SENTENCE, y=310) + b".9 .95 1 rg " + rounded(20, 60, 220, 250, b"f") + rounded(20, 60, 220, 250) + b"0 g "
        data = book(ground + around + flow(text, x=50, y=170, width=140))
        made = self.word(data)
        self.assertEqual([local(e) for e in made.body.iter() if e.tag in (tag("w:txbxContent"), tag("wps:wsp"), tag("pic:pic"), tag("w:tbl"))], ["wsp", "txbxContent", "tbl"])
        self.assertEqual(made.texts(next(made.body.iter(tag("w:txbxContent")))), ["A text in a box, and in it there is another one.", text, "And this goes on below it."])
        self.stands(data)
        # A single word in it is the label of a drawing, which is one picture in there.
        data = book(ground + around + said(50, 170, "A label"))
        made = self.word(data)
        self.assertEqual([local(e) for e in made.body.iter() if e.tag in (tag("w:txbxContent"), tag("wps:wsp"), tag("pic:pic"), tag("w:tbl"))], ["wsp", "txbxContent", "pic"])
        self.assertEqual(next(made.body.iter(tag("w:txbxContent"))).find(".//wp:docPr", SPACES).get("descr"), "A label")
        self.alike(data)

if __name__ == "__main__":
    unittest.main()


SYMBOL = dict(symbol=TEXT.replace(b"/Helvetica /Encoding /WinAnsiEncoding", b"/Symbol"))


def fraction(x, y, above, below, size=10):
    """A fraction in a line of text, and how wide it is."""
    a, b = wide(above, size), wide(below, size)
    room = max(a, b) + 4
    return at(x + (room - a) / 2, y + .7 * size, above, size) + line(x, y + .26 * size, x + room) + at(x + (room - b) / 2, y - .76 * size, below, size), room


MATH = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


class TestFormulas(Converting):
    def read_aloud(self, element):
        """A formula of Word in one line."""
        def part(name):
            return "".join(self.read_aloud(e) for e in element.find(MATH + name))
        kind = local(element)
        if kind == "r":
            slanted = element.find("w:rPr/w:i", SPACES) is not None
            return element.find(MATH + "t").text if slanted or not re.search("[a-z]", element.find(MATH + "t").text) else f"<{element.find(MATH + 't').text}>"
        if kind in ("sSub", "sSup", "sSubSup"):
            return part("e") + (f"_({part('sub')})" if "Sub" in kind else "") + (f"^({part('sup')})" if "Sup" in kind else "")
        sign = {e.tag.split("}")[1]: e.get(MATH + "val") for e in element.iterfind(f"{MATH}{kind}Pr/*")}
        return {"oMath": lambda: "".join(map(self.read_aloud, element)), "f": lambda: f"({part('num')})/({part('den')})", "rad": lambda: f"root[{part('deg')}]({part('e')})",
                "d": lambda: sign["begChr"] + part("e") + sign["endChr"], "nary": lambda: f"{sign['chr']}_({part('sub')})^({part('sup')})({part('e')})", "limLow": lambda: f"{part('e')}_[{part('lim')}]"}.get(kind, str)()

    def formula(self, begin, drawn, end, more=b""):
        """A line of text with a formula in it, which begins behind the first words."""
        x = 20 + wide(begin + " ")
        content, room = drawn(x)
        data = scene(flow(TWICE, y=310) + at(20, 240, begin) + content + at(x + room + 2.8, 240, end) + more + flow(TWICE, y=190), SYMBOL, fonts=b"/S @symbol")
        # What it is alone in its paragraph, where Word can show it as large as it is, and in the line.
        single = self.word(scene(flow(TWICE, y=310) + drawn(100)[0] + flow(TWICE, y=190), SYMBOL, fonts=b"/S @symbol"))
        self.read = [self.read_aloud(e) for e in single.body.iterfind(f"w:p/{MATH}oMathPara/{MATH}oMath", SPACES)]
        self.inline = [self.read_aloud(e) for e in self.word(data).body.iter(MATH + "oMath")]
        made = self.word(data, Equations=False)
        self.assertEqual(made.texts(), [TWICE, f"{begin}  {end}", TWICE])
        self.alike(data)
        (drawing,), (named,) = made.drawings(), made.body.iter(tag("wp:docPr"))
        self.assertEqual((drawing[0], set(drawing[3])), ("inline", {"wsp"}))
        return named.get("descr")

    def test_fractions(self):
        self.assertEqual(self.formula("The share is", lambda x: fraction(x, 240, "a + b", "2 c"), "of it."), "(a + b)/(2 c)")
        # In a line Word would make its letters smaller.
        self.assertEqual((self.read, self.inline), (["(<a+b>)/(<2 c>)"], []))

    def test_a_formula_stands_alone(self):
        data = scene(flow(TWICE, y=310) + fraction(100, 240, "a + b", "2 c")[0] + at(200, 240, "(1)") + flow(TWICE, y=190))
        made = self.word(data, Equations=False)
        self.assertEqual(made.texts(), [TWICE, "\t(1)", TWICE])
        self.assertEqual([d.get("descr") for d in made.body.iter(tag("wp:docPr"))], ["(a + b)/(2 c)"])
        self.alike(data)

    def test_sums(self):
        def drawn(x):
            return at(x, 238, b"\345", 16, b"/S") + at(x + 4, 252, "n", 6) + at(x, 230, "i = 1", 6) + at(x + 13, 240, "x") + at(x + 18.2, 237, "i", 6), 19.6
        self.assertEqual(self.formula("The sum of all of them is", drawn, "in the end."), "\u2211_(i = 1)^(n) x_i")
        self.assertEqual((self.read, self.inline), (["\u2211_(<i=1>)^(<n>)(<x>_(<i>))"], []))

    def test_roots(self):
        def letter(x):
            return at(x, 240, b"\326", 10, b"/S") + at(x + 5.6, 240, "a + b") + line(x + 5.4, 249, x + 6 + wide("a + b")), 6 + wide("a + b")

        def path(x):
            r = x + 8 + wide("a + b")
            return b".6 w %.4g 243 m %.4g 238 l %.4g 250 l %.4g 250 l S\n" % (x, x + 2, x + 5, r) + at(x + 6, 240, "a + b") + at(x - .6, 246, "3", 4.5), r - x
        self.assertEqual(self.formula("The way is", letter, "long."), "\u221a(a + b)")
        self.assertEqual((self.read, self.inline), (["root[](<a+b>)"],) * 2)
        self.assertEqual(self.formula("The way is", path, "long."), "^3\u221a(a + b)")
        self.assertEqual(self.read, ["root[3](<a+b>)"])

    def test_a_balloon_is_no_root(self):
        # Excel has such labels at the points of its charts.
        balloon = b"q 1 1 .8 rg .8 .2 .2 RG .8 w 60 250 m 100 250 l 100 234 l 76 234 l 50 210 l 68 234 l 60 234 l h B Q "
        made = self.word(book(flow(TWICE, y=310) + balloon + at(72, 238, "45") + flow(TWICE, y=190)))
        self.assertEqual([d.get("descr") for d in made.body.iter(tag("wp:docPr")) if "\u221a" in (d.get("descr") or "")], [])
        self.assertEqual([*made.body.iter(MATH + "oMath")], [])
        self.assertEqual([made.text(b) for b in made.body.iter(tag("w:txbxContent"))], ["45"])

    def test_a_root_in_a_fraction(self):
        def drawn(x):
            return (at(x + 13.2, 247, "1") + line(x, 242.6, x + 32) + at(x + 1, 231.5, b"\326", 10, b"/S") + line(x + 6.4, 240.6, x + 27) + at(x + 6.6, 231.5, "a") + at(x + 12.4, 235.5, "2", 6) + at(x + 17, 231.5, "b") +
                    at(x + 22.8, 229.5, "i", 6) + at(x + 22.8, 235.5, "2", 6)), 32
        self.assertEqual(self.formula("The rest is", drawn, "of it."), "(1)/(\u221a(a^2 b_i^2))")
        self.assertEqual(self.read, ["(1)/(root[](<a>^(2) <b>_(<i>)^(2)))"])

    def test_powers_of_powers(self):
        self.assertEqual(self.formula("It grows like", lambda x: (at(x, 240, "x") + at(x + 5.2, 244, "n", 6) + at(x + 8.6, 247, "2", 4.5), 11.1), "from there."), "x^(n^2)")
        self.assertEqual((self.read, self.inline), (["<x>^(<n>^(2))"],) * 2)

    def test_what_a_sum_is_of(self):
        def drawn(x):
            return (at(x, 238, b"\345", 16, b"/S") + at(x + 4, 252, "n", 6) + at(x, 230, "i = 1", 6) + at(x + 13, 240, "i =") + line(x + 24, 242.6, x + 60) + at(x + 26, 247, "n (n + 1)", 8) + at(x + 39, 234, "2", 8), 60)
        self.formula("It is", drawn, "in the end.")
        self.assertEqual(self.read, ["\u2211_(<i=1>)^(<n>)(<i>)=(<n(n+1)>)/(2)"])

        def beside(x):
            return at(x, 238, b"\362", 16, b"/S") + at(x + 4.5, 248, "1", 6) + at(x + 4, 236, "0", 6) + at(x + 9, 240, "x") + at(x + 14.2, 244, "2", 6) + at(x + 20, 240, "=") + fraction(x + 28, 240, "1", "2")[0]
        made = self.word(scene(flow(TWICE, y=310) + beside(100) + flow(TWICE, y=190), SYMBOL, fonts=b"/S @symbol"))
        self.assertEqual([self.read_aloud(e) for e in made.body.iter(MATH + "oMath")], ["\u222b_(0)^(1)(<x>^(2))=(1)/(2)"])

    def test_a_formula_that_nobody_can_read_for_sure_is_drawn(self):
        # A line above a letter can mean many things, and a number with a bracket above another one is no fraction.
        def mean(x):
            return fraction(x, 240, "a + b", "2 c")[0] + line(x + 2, 255, x + 7), fraction(x, 240, "a + b", "2 c")[1]
        self.assertTrue(self.formula("The mean is", mean, "of it.").startswith("(a + b)/(2 c)"))
        self.assertEqual(self.read, [])

    def test_what_fits_into_a_line_stays_text(self):
        x = 20 + wide("The area is x")
        data = scene(at(20, 300, "The area is x") + at(x, 304, "2", 6) + at(x + 6, 300, "and a = b + c.") + at(20, 260, "The name") + line(20, 257, 180) + at(20, 246, "The place") + line(20, 243, 180) +
                     at(60, 200, "Anna") + line(40, 196, 120) + at(60, 185, "The buyer") + at(150, 200, "12.40") + line(140, 196, 185) + at(150, 185, "24.80"))
        made = self.word(data)
        self.assertEqual([d.get("descr") for d in made.body.iter(tag("wp:docPr")) if d.get("descr")], [])
        self.assertIn([("The area is x", PLAIN), ("2", dict(PLAIN, vertAlign="superscript")), (" and a = b + c.", PLAIN)], [made.looks(p) for p in made.paragraphs()])
        self.assertEqual(sorted(re.findall(r"\S+", " ".join(made.texts()))), sorted("The area is x2 and a = b + c. The name The place Anna The buyer 12.40 24.80".split()))


def noted(first, number, *notes, more=b""):
    """A page with footnotes below a short line. The first of them belongs to the first words."""
    x, top = 20 + wide(first), 4 + 16 * len(notes)
    content = flow(TWICE, y=390, width=240) + at(20, 340, first) + at(x, 344, str(number), 6) + at(x + 4, 340, " It goes on.") + flow(TWICE, y=310, width=240) + more + line(20, top + 14, 164)
    for i, note in enumerate(notes):
        content += at(20, top - 16 * i + 3.5, str(number + i), 5) + at(25, top - 16 * i, note, 8)
    return content, WIDE


def led(first, sign, y=340):
    """Words with a raised sign and some more words."""
    x = 20 + wide(first)
    return at(20, y, first) + at(x, y + 4, sign, 6) + at(x + wide(sign, 6) + .66, y, " It goes on.")


def ending(y, *notes, size=8, apart=16):
    """Notes below each other, each with its sign."""
    return b"".join(at(20, y - apart * i + 3.5, sign, 5) + at(20 + wide(sign, 5) + .28 * size, y - apart * i, text, size) for i, (sign, text) in enumerate(notes))


class TestNotes(Converting):
    def signs(self, made, within=None, kind="footnote"):
        return [value(e, "w:id") for e in (made.body if within is None else within).iter(tag(f"w:{kind}Reference"))]

    def test_notes_at_the_end_of_the_document(self):
        data = book((flow(TWICE, y=390, width=240) + led("The first word", "i") + flow(TWICE, y=310, width=240), WIDE),
                    (flow(TWICE, y=390, width=240) + led("The second word", "ii") + line(20, 318, 164) + ending(304, ("i", "The first note."), ("ii", "The second note.")), WIDE))
        made = self.word(data)
        self.assertEqual(made.texts(), [TWICE, "The first word It goes on.", TWICE, TWICE, "The second word It goes on."])
        self.assertEqual((self.signs(made, kind="endnote"), made.notes("endnote")), (["1", "2"], {"1": "The first note.", "2": "The second note."}))
        self.assertNotIn("word/footnotes.xml", made.names)
        # Word counts them so by itself.
        settings = made.part("word/settings.xml")
        self.assertEqual([local(e) for e in settings.find("w:endnotePr", SPACES)], ["endnote", "endnote"])
        self.assertEqual({made.style(p) for p in made.part("word/endnotes.xml").iterfind("w:endnote[@w:id='1']/w:p", SPACES)}, {"EndnoteText"})
        self.stands(data)
        self.alike(data)

    def test_notes_on_pages_of_their_own(self):
        # Some programs count them with numbers, and begin a page with them.
        many = [(str(i), f"What is to be said about number {i}.") for i in range(3, 25)]
        last = f"And this is the last one of them. {TWICE}"
        data = book((flow(TWICE, y=390, width=240) + led("The first word", "1") + led("The second word", "2", 320) + b"".join(led(f"Word {i}", str(i), 300 - 13 * (i - 3)) for i in range(3, 25)), WIDE),
                    (ending(385, ("1", "The first note."), ("2", "The second note, which is longer than each of the others."), *many), WIDE), (ending(385, ("25", "One that nothing leads to.")) + flow(last, y=360, width=240, size=8), WIDE))
        made = self.word(data)
        self.assertEqual((self.signs(made, kind="endnote"), len(made.notes("endnote"))), ([str(i) for i in range(1, 25)], 24))
        self.assertEqual(made.notes("endnote")["3"], "What is to be said about number 3.")
        self.assertTrue(made.notes("endnote")["24"].endswith(last), made.notes("endnote")["24"])
        self.assertEqual([value(e.find("w:endnotePr/w:numFmt", SPACES)) for e in (made.part("word/settings.xml"), made.body.find("w:sectPr", SPACES))], ["decimal"] * 2)
        # No line is above them, and they begin a page.
        self.assertEqual([*made.part("word/endnotes.xml").iter(tag("w:separator"))], [])
        self.assertIsNotNone(made.paragraphs()[-1].find("w:pPr/w:pageBreakBefore", SPACES))
        self.stands(data)
        # With a heading above them nothing else begins the page.
        data = book((flow(TWICE, y=390, width=240) + led("The first word", "1") + led("The second word", "2", 320), WIDE), (at(20, 390, "Notes", 12, b"/B") + ending(370, ("1", "The first note."), ("2", "The second note.")), WIDE))
        made = self.word(data)
        self.assertEqual((made.texts()[-1], made.notes("endnote")), ("Notes", {"1": "The first note.", "2": "The second note."}))

    def test_notes_of_both_kinds(self):
        data = book((flow(TWICE, y=390, width=240) + led("The first word", "1") + led("Another word", "i", 320) + line(20, 34, 164) + ending(20, ("1", "At the bottom.")), WIDE),
                    (flow(TWICE, y=390, width=240) + led("The last word", "ii") + line(20, 318, 164) + ending(304, ("i", "One at the end."), ("ii", "The other one.")), WIDE))
        made = self.word(data)
        self.assertEqual((made.notes(), made.notes("endnote")), ({"1": "At the bottom."}, {"1": "One at the end.", "2": "The other one."}))
        self.assertEqual((self.signs(made), self.signs(made, kind="endnote")), (["1"], ["1", "2"]))
        self.stands(data)

    def test_notes_belong_to_their_signs(self):
        data = book(noted("The first word", 1, "The first note."), noted("The second word", 2, "The second note."))
        made = self.word(data)
        self.assertEqual(made.texts(), [TWICE, "The first word It goes on.", TWICE, TWICE, "The second word It goes on.", TWICE])
        self.assertEqual((self.signs(made), made.notes()), (["1", "2"], {"1": "The first note.", "2": "The second note."}))
        # The line above them is that of Word, and nothing of it stands in a footer although it is at the same place on both pages.
        self.assertEqual([n for n in made.names if "footer" in n], [])
        self.stands(data)
        self.alike(data)

    def test_how_notes_are_counted(self):
        def counted(*pages):
            made = self.word(book(*pages))
            return [[(local(s), value(s)) for s in e] for e in made.body.iterfind(".//w:sectPr/w:footnotePr", SPACES)], list(made.notes().values())
        notes = ["The first note.", "The second note."]
        # On each page from one, also on the last one, whose sign stands on the page before as well.
        self.assertEqual(counted(noted("The first word", 1, notes[0]), noted("The second word", 1, notes[1])), ([[("numRestart", "eachPage")]], notes))
        # Word looks at the sections, not at the settings, and each of them has to say where the numbers begin.
        other = (noted("The second word", 6, notes[1])[0], b"/MediaBox [0 0 320 420]")
        self.assertEqual(counted(noted("The first word", 5, notes[0]), other), ([[("numStart", "5")]] * 2, notes))

    def test_what_is_no_note_at_the_end(self):
        # A note at the bottom of a page with hardly any text, and one that other text follows on the last page.
        short = at(20, 390, "Ouch") + at(20 + wide("Ouch"), 394, "1", 6) + line(20, 34, 164) + ending(20, ("1", "At the bottom."))
        full = flow(TWICE, y=390, width=240) + b"".join(at(20, 340 - 13 * i, f"Line {i} of them.") for i in range(22)) + led("The last word", "1", 52) + line(20, 38, 164) + ending(24, ("1", "At the bottom."))
        for pages in ([(short, WIDE)], [(full, WIDE), (at(20, 390, "The paragraph after it"), WIDE)]):
            made = self.word(book(*pages))
            self.assertEqual((made.notes(), "word/endnotes.xml" in made.names), ({"1": "At the bottom."}, False))

    def test_small_text_below_a_line_can_be_something_else(self):
        # Nothing leads to it.
        data = book((flow(TWICE, y=390, width=240) + line(20, 40, 164) + at(20, 28, "Printed in Vienna", 8), WIDE))
        made = self.word(data)
        self.assertNotIn("word/footnotes.xml", made.names)
        self.assertEqual(made.texts(), [TWICE, "Printed in Vienna"])
        self.stands(data)

    def test_no_drawing_in_a_note_is_a_shape(self):
        # Word refuses them there, as well as in boxes.
        share, _ = fraction(72, 20, "a + b", "2 c", 8)
        data = book(noted("The first word", 1, "The share is", more=share))
        made = self.word(data)
        notes = made.part("word/footnotes.xml")
        self.assertEqual(made.notes(), {"1": "The share is"})
        self.assertEqual([(kind, kinds) for kind, _, _, kinds in made.drawings(notes)], [("inline", ["pic"])])
        self.assertEqual([d.get("descr") for d in notes.iter(tag("wp:docPr"))], ["(a + b)/(2 c)"])
        self.alike(data)

    def test_a_sign_in_a_box(self):
        # Word loses the notes to which something in a box leads.
        box = rounded(20, 200, 260, 240) + at(32, 217, "A text in a box") + at(32 + wide("A text in a box"), 221, "1", 6)
        data = book((flow(TWICE, y=390, width=240) + box + line(20, 34, 164) + at(20, 23.5, "1", 5) + at(25, 20, "The note to it.", 8), WIDE))
        made = self.word(data)
        self.assertEqual(made.notes(), {"1": "The note to it."})
        (box,) = made.body.iter(tag("w:txbxContent"))
        self.assertEqual((self.signs(made), self.signs(made, box), made.text(box)), (["1"], [], "A text in a box1"))


class TestLinks(Converting):
    def test_links_lead_where_they_did(self):
        data = book(flow(TWICE, y=310) + at(20, 250, "Look at the web page or the last page."), flow(TWICE, y=310) + at(20, 250, "Here it is."))
        made = self.word(data, dict(Do="link", Text="the web page", Link=dict(Target=dict(Address="https://example.org/a?x=1&y=2"))), dict(Do="link", Text="the last page", Link=dict(Target=dict(Page=2, Place=[0, 85]))),
                         dict(Do="link", Text="Here", Link=dict(Target=dict(Script="app.alert(1)"))))
        links = [(made.text(h), made.targets().get(value(h, "r:id")), value(h, "w:anchor")) for h in made.body.iter(tag("w:hyperlink"))]
        self.assertEqual([link[:2] for link in links], [("the web page", "https://example.org/a?x=1&y=2"), ("the last page", None)])
        # A script has nowhere to go in Word.
        (goal,) = [p for p in made.paragraphs() if p.find("w:bookmarkStart", SPACES) is not None]
        self.assertEqual((made.text(goal), goal.find("w:bookmarkStart", SPACES).get(tag("w:name"))), ("Here it is.", links[1][2]))

    def test_pictures_can_lead_somewhere(self):
        data = book(flow(TWICE, y=310) + drawn(20, 180, 60, 40) + drawn(120, 180, 60, 40) + flow(TWICE, y=140), flow(TWICE, y=310) + at(20, 240, "Here it is."))
        made = self.word(data, dict(Do="link", At=1, Link=dict(Area=[20, 120, 60, 40], Target=dict(Address="https://example.org/a"))), dict(Do="link", At=1, Link=dict(Area=[120, 120, 60, 40], Target=dict(Page=2, Place=[0, 95]))))
        (goal,) = made.body.iter(tag("w:bookmarkStart"))
        self.assertEqual([made.targets()[value(e, "r:id")] for e in made.body.iterfind(".//wp:docPr/a:hlinkClick", SPACES)], ["https://example.org/a", "#" + goal.get(tag("w:name"))])
        self.assertEqual([made.text(p) for p in made.paragraphs() if goal in list(p)], ["Here it is."])

    def test_a_table_of_contents(self):
        def entry(y, text, page, x=20):
            begin, end = x + wide(text) + 3, 220 - wide(str(page))
            return at(x, y, text) + at(begin, y, "." * int((end - 6 - begin) / wide("."))) + at(end, y, str(page))
        data = book(at(20, 310, "Contents", 14, b"/B") + entry(285, "The first part", 2) + entry(271, "A part of it", 2, x=32) + entry(257, "The second part", 3),
                    at(20, 310, "The first part", 14, b"/B") + flow(TWICE, y=290) + at(20, 230, "A part of it", 12, b"/B") + flow(TWICE, y=212), at(20, 310, "The second part", 14, b"/B") + flow(TWICE, y=290))
        made = self.word(data)
        entries = [(made.style(p), made.text(p)) for p in made.paragraphs() if made.style(p).startswith("TOC")]
        self.assertEqual(entries, [("TOC1", "The first part\t2"), ("TOC2", "A part of it\t2"), ("TOC1", "The second part\t3")])
        self.assertEqual([made.text(p) for p in made.paragraphs() if made.style(p).startswith("Heading")], ["The first part", "A part of it", "The second part"])
        # Word can renew it.
        self.assertEqual([e.text.split()[0] for e in made.body.iter(tag("w:instrText"))], ["TOC"])
        self.assertEqual([value(e, "w:fldCharType") for e in made.body.iter(tag("w:fldChar"))], ["begin", "separate", "end"])
        self.alike(data)


class TestComments(Converting):
    PAGE = book(flow(TWICE, y=310) + at(20, 250, "The second one says something."))
    ANN = dict(Do="author", Text="Ann")

    def test_comments_keep_their_places_and_answers(self):
        steps = [self.ANN, dict(Do="mark", Text="second one", Comment=dict(Kind="Highlight", Text="Which one?", Color="FFEE00")), dict(Do="author", Text="Ben"), dict(Do="reply", At=1, Index=0, Text="The one below."),
                 dict(Do="comment", At=1, Comment=dict(Kind="Note", Place=[130, 85], Text="What does it say?"))]
        made = self.word(self.PAGE, *steps)
        self.assertEqual(made.remarks(), [("Ann", "Which one?", None, "second one"), ("Ben", "The one below.", 0, "second one"), ("Ben", "What does it say?", None, "something.")])
        self.assertEqual(made.looks(made.paragraphs()[1]), [("The ", PLAIN), ("second one", dict(PLAIN, shd="FFEE00")), (" says something.", PLAIN)])
        without = self.word(self.PAGE, *steps, Comments=False)
        self.assertEqual((without.remarks(), without.looks(without.paragraphs()[1])), ([], [("The second one says something.", PLAIN)]))

    def test_drawn_comments_are_drawings(self):
        made = self.word(self.PAGE, self.ANN, dict(Do="comment", At=1, Comment=dict(Kind="Rectangle", Area=[60, 200, 80, 30], Color="CC0000", Text="Look here")))
        self.assertEqual([(kind, kinds) for kind, _, _, kinds in made.drawings()], [("anchor", ["wsp"])])
        self.assertEqual([r[:2] for r in made.remarks()], [("Ann", "Look here")])
        self.assertEqual(self.word(self.PAGE, self.ANN, dict(Do="comment", At=1, Comment=dict(Kind="Rectangle", Area=[60, 200, 80, 30])), Comments=False).drawings(), [])

    def test_a_watermark_belongs_to_the_page(self):
        data = book((flow(TWICE, y=310), b"/Annots [<< /Type /Annot /Subtype /Watermark /Rect [20 20 60 60] /F 4 /AP << /N @mark >> >>]"),
                    extra=dict(mark=core.stream(b"1 0 0 rg 0 0 40 40 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 40 40]")))
        self.assertEqual([d[:3] for d in self.word(data, Comments=False).drawings()], [("anchor", 40, 40)])
        self.alike(data)

    def test_comments_in_boxes_and_notes_go_to_the_text(self):
        # Word loses them there.
        box = rounded(20, 200, 260, 240) + at(32, 217, "A text in a box")
        data = book(noted("The first word", 1, "The first note.", more=box))
        made = self.word(data, self.ANN, dict(Do="comment", At=1, Comment=dict(Kind="Note", Place=[50, 200], Text="In a box")), dict(Do="comment", At=1, Comment=dict(Kind="Note", Place=[50, 399], Text="In a note")))
        self.assertEqual([r[:2] for r in made.remarks()], [("Ann", "In a box"), ("Ann", "In a note")])
        within = [e for part in [*made.body.iter(tag("w:txbxContent")), made.part("word/footnotes.xml")] for e in part.iter() if local(e).startswith("comment")]
        self.assertEqual(within, [])
        self.assertEqual(sorted(value(e, "w:id") for e in made.body.iter(tag("w:commentReference"))), ["0", "1"])


class TestFields(Converting):
    def test_values_of_fields_are_text(self):
        fields = [dict(Kind="Text", Name="name", Area=[60, 91, 100, 14], Value="Anna"), dict(Kind="Check", Name="yes", Area=[20, 120, 12, 12], Checked=True), dict(Kind="Combo", Name="town", Area=[60, 140, 100, 14], Choices=["Rom", "Wien"], Value="Rom")]
        data = book(flow(TWICE, y=310) + at(20, 240, "Name:"))
        made = self.word(data, dict(Do="field", At=1, Fields=fields), Controls=False)
        self.assertEqual(sorted(" ".join(made.texts()[1:]).split()), ["Anna", "Name:", "Rom"])
        self.assertEqual(([d[1:3] for d in made.drawings()], made.controls()), ([(12, 12)], []))
        # Also those that nobody has saved yet.
        for options in ({}, dict(Controls=False)):
            typed = self.word(data, dict(Do="field", At=1, Fields=fields), dict(Do="fill", Name="name", Values=["Berta"]), **options)
            self.assertEqual(sorted(w for w in " ".join(typed.texts()[1:]).split() if w.isascii()), ["Berta", "Name:", "Rom"])

    def test_fields_can_be_filled_out(self):
        long = "A first line that is long enough to be divided by the edge of the box\nand a second one"
        fields = [dict(Kind="Text", Name="person.name", Description="Your name", Area=[60, 91, 100, 14], Value="Anna Berg"), dict(Kind="Text", Name="person.town", Area=[60, 111, 100, 14], ReadOnly=True),
                  dict(Kind="Check", Name="yes", Area=[20, 135, 10, 10], Checked=True), dict(Kind="Check", Name="no", Area=[80, 135, 10, 10]),
                  dict(Kind="Combo", Name="land", Area=[60, 155, 100, 14], Choices=["Italy|it", "Austria|at", "|xx", "Austria|a"], Value="at", Editable=True), dict(Kind="Combo", Name="size", Area=[160, 155, 60, 14], Choices=["S", "M"], Value="M"),
                  dict(Kind="Text", Name="notes", Multiline=True, Area=[20, 190, 200, 50], Value=long), dict(Kind="List", Name="list", Area=[20, 250, 80, 40], Choices=["One", "Two", "Three"], Values=["Two"]),
                  dict(Kind="Radio", Name="way", Export="a", Area=[120, 255, 10, 10], Checked=True), dict(Kind="Radio", Name="way", Export="b", Area=[120, 271, 10, 10]), dict(Kind="Text", Name="secret", Password=True, Area=[160, 255, 60, 14])]
        data = book(flow(TWICE, y=310) + at(20, 240, "Name:") + at(20, 220, "Town:") + at(34, 197, "Yes") + at(94, 197, "No") + at(20, 176, "Land:") + at(20, 156, "What else is there to say:") + at(134, 76, "Small") + at(134, 60, "Large"))
        made = self.word(data, dict(Do="field", At=1, Fields=fields))
        controls = {(name, text): (kind, more) for kind, name, text, more in made.controls()}
        empty = next(text for name, text in controls if name == "person.town")
        self.assertEqual(set(empty), {"\xa0"})
        self.assertEqual(controls, {
            ("person.name", "Anna Berg"): ("text", dict(title="Your name")), ("person.town", empty): ("text", dict(title="person.town", empty=True, lock="contentLocked")),
            ("yes", "\u2611"): ("checkbox", dict(title="yes", checked=True)), ("no", "\u2610"): ("checkbox", dict(title="no", checked=False)),
            # Word opens no document with an item that says nothing.
            ("land", "Austria"): ("comboBox", dict(title="land", items=[("Italy", "it"), ("Austria", "at")])), ("size", "M"): ("dropDownList", dict(title="size", items=[("S", "S"), ("M", "M")])),
            ("notes", long): ("text", dict(title="notes", lines=True)), ("list", "Two"): ("dropDownList", dict(title="list", items=[(t, t) for t in ("One", "Two", "Three")])),
            ("way", "\u25cf"): ("checkbox", dict(title="way", checked=True)), ("way", "\u25cb"): ("checkbox", dict(title="way", checked=False))})
        ids = [value(e) for e in made.body.iterfind(".//w:sdtPr/w:id", SPACES)]
        self.assertEqual(len(set(ids)), len(ids))
        self.assertTrue({"\u2611 Yes", "\u2610 No", "\u25cb Large"} <= set(made.texts()), made.texts())

    def test_fields_stand_in_lines_and_cells(self):
        small = lambda text: wide(text) * 9 / 10
        across, down = [20, 90, 220], [300, 280, 260]
        begin = 20 + small("Signed in ")
        content = grid(across, down) + said(24, 286, "Name") + said(24, 266, "Town") + at(20, 215, "Signed in " + "_" * 16 + " on " + "_" * 8 + ".", 9)
        content += at(20, 190, "It is", 9) + b".5 w 90 188 8 8 re S " + at(101, 190, "new", 9) + b".5 w 20 90 200 70 re S " + at(20, 60, "Number", 9) + b"".join(b"%g 55 14 16 re S " % (70 + 14 * i) for i in range(6))
        nine = dict(Size=9)
        fields = [dict(Kind="Text", Name="name", Area=[92, 42, 126, 16], Value="Anna Berg", Format=nine), dict(Kind="Text", Name="town", Area=[92, 62, 126, 16], Format=nine),
                  dict(Kind="Text", Name="where", Area=[begin + 4, 115, small("_" * 16) - 8, 12], Value="Wien", Format=nine), dict(Kind="Text", Name="when", Area=[begin + small("_" * 16 + " on "), 115, small("_" * 8), 12], Format=nine),
                  dict(Kind="Check", Name="new", Area=[90, 144, 8, 8]), dict(Kind="Text", Name="remarks", Area=[22, 182, 196, 66], Multiline=True, Format=nine),
                  dict(Kind="Text", Name="number", Area=[70, 269, 84, 16], Comb=True, MaxLength=6, Value="123456", Format=nine)]
        made = self.word(book(content), dict(Do="field", At=1, Fields=fields))
        self.assertEqual([[c["Text"].strip("\xa0") for c in row] for row in made.tables()[0]], [["Name", "Anna Berg"], ["Town", ""]])
        # The line that the page has below a field belongs to it.
        texts = [t.replace("\xa0", "") for t in made.texts()]
        self.assertIn("Signed in Wien\ton .", texts)
        self.assertEqual([v["u"] for t, v in made.looks(made.find("Signed in")) if t == "Wien" or t.startswith("\xa0")], ["single", "single"])
        # Somebody can write in the whole box, and the box around a sign is the sign itself.
        self.assertEqual(len(made.tables()), 2)
        self.assertEqual([(w, h) for _, w, h, _ in made.drawings()], [(84, 16)])
        self.assertEqual(made.looks(made.find("Number"))[-1][1]["spacing"], str(round((14 - small("1")) * 20)))


class TestScans(Converting):
    def test_recognized_text_takes_the_place_of_the_scan(self):
        paper = picture(120, 170, b"\xf0" * 20400, b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        data = scene(b"q 240 0 0 340 0 0 cm /Im Do Q 3 Tr " + flow(TWICE, y=310), dict(image=paper))
        made = self.word(data)
        self.assertEqual((made.texts(), made.drawings()), ([TWICE], []))
        self.stands(data)

    def test_letters_that_are_a_picture(self):
        # As programs write letters with effects: a picture, and the text invisible over it.
        data = scene(flow(TWICE, y=310) + drawn(20, 200, 120, 40) + b"3 Tr " + at(24, 215, "Hidden words", 18))
        made = self.word(data)
        self.assertEqual((made.texts(), made.drawings()), ([TWICE, "Hidden words"], []))
        self.assertEqual(made.looks(made.paragraphs()[1]), [("Hidden words", dict(rFonts="Arial", sz="36", color="1E3CC8"))])

    def test_words_along_a_curve_stay_a_drawing(self):
        places = [(b"R", .8, .6, 40, 200), (b"o", .95, .31, 49, 206), (b"u", 1, 0, 57, 208), (b"n", .95, -.31, 65, 207), (b"d", .8, -.6, 73, 203)]
        shown = b"".join(b"q %.4f %.4f %.4f %.4f %d %d cm 9 0 0 9 -1 -1 cm /Im Do Q\n" % (c, s, -s, c, x, y) for _, c, s, x, y in places)
        letters = b"".join(b"BT /T 12 Tf %.4f %.4f %.4f %.4f %d %d Tm (%s) Tj ET\n" % (c, s, -s, c, x, y, letter) for letter, c, s, x, y in places)
        data = scene(flow(TWICE, y=310) + shown + b"3 Tr " + letters)
        made = self.word(data)
        self.assertEqual(made.texts(), [TWICE])
        self.assertEqual([d.get("descr") for d in made.body.iter(tag("wp:docPr"))], ["Round"])


SCREEN = b"/MediaBox [0 0 720 540]"


class TestLayouts(Converting):
    def slides(self):
        def slide(title, number, more):
            return at(60, 470, title, 32, b"/B") + more + at(60, 30, "Small print") + at(640, 30, str(number)), SCREEN
        return book(slide("The title of the first slide", 1, at(60, 400, "A line of text on the left", 18) + at(60, 378, "that goes on below it.", 18) + at(400, 400, "Another one beside it", 18) + drawn(400, 120, 160, 120) +
                          b"q .2 .5 .8 rg 60 100 200 120 re f 1 g " + at(110, 155, "In a box", 18) + b"Q "), slide("The title of the second slide", 2, at(60, 400, "Only a few words here", 18)))

    def test_slides_keep_everything_at_its_place(self):
        data = self.slides()
        made = self.word(data)
        # Nothing flows: each slide is a paragraph to which everything else is bound.
        self.assertEqual((len(made.paragraphs()), made.tables(), {d[0] for d in made.drawings()}), (2, [], {"anchor"}))
        texts = [made.text(b) for b in made.body.iter(tag("w:txbxContent"))]
        self.assertEqual([t for t in texts if t.startswith("The title")], ["The title of the first slide", "The title of the second slide"])
        self.assertTrue({"In a box", "Another one beside it", "Only a few words here"} <= set(texts), texts)
        self.stands(data)
        self.alike(data)

    def test_the_text_of_slides_can_flow(self):
        made = self.word(self.slides(), Layout="Flowing")
        self.assertEqual([made.text(p) for p in made.paragraphs() if made.style(p).startswith("Heading")], ["The title of the first slide", "The title of the second slide"])
        self.assertIn("Only a few words here", made.texts())
        self.assertEqual([*made.body.iter(tag("w:txbxContent"))], [])

    def test_any_page_can_keep_everything_at_its_place(self):
        data = book(flow(TWICE, y=310) + flow(SENTENCE, y=250) + drawn(20, 60, 80, 80) + said(120, 130, "Beside it") + b".6 g 120 60 60 40 re f")
        self.assertEqual(self.word(data).texts()[0], TWICE)
        made = self.word(data, Layout="Fixed")
        self.assertEqual((len(made.paragraphs()), {d[0] for d in made.drawings()}), (1, {"anchor"}))
        self.assertIn(TWICE, " ".join(made.text(b) for b in made.body.iter(tag("w:txbxContent"))))
        self.stands(data)
        self.alike(data)


class TestRefusals(Converting):
    def test_a_file_that_nobody_may_copy(self):
        data = encrypted(pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_PERM_PRINT, book(flow(TWICE, y=310)))
        self.word(data, password="reader", fail="UnauthorizedAccessException")
        self.assertEqual(self.word(data, password="owner").texts(), [TWICE])

    def test_pages_that_are_not_there(self):
        data = book(flow(TWICE, y=310))
        self.word(data, Pages=[2], fail="ArgumentOutOfRangeException")
        self.word(data, Pages=[1, 1], fail="ArgumentException")
