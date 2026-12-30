"""Text, pictures and drawings on the pages of a file: read, changed, moved, added and taken away in an editing session."""
from base64 import b64encode
from io import BytesIO
import json
import os
import re
import subprocess
import unittest

import numpy
from PIL import Image
import pymupdf
import pypdf

import test_pdf as core
from test_access_rights import encrypted
from test_comment_editing import sheet
from test_page_elements import Elements
from test_redaction_editing import letters, photo, picture, program, saved, strings
import test_signature_changes as signing
from test_timestamp_policy import OfflineTrust

LINES = b"BT /T 10 Tf 12 TL 20 300 Td (The first line of a paragraph has several words) Tj T* (and goes on in a second line below it.) Tj ET\n"
BELOW = b"BT /T 10 Tf 12 TL 20 264 Td (This paragraph follows the first one and has as) Tj T* (many lines as that.) Tj ET\n"
TEXT = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"
LOGO = numpy.zeros((20, 40, 3), numpy.uint8)
LOGO[:, :20], LOGO[:10, 20:], LOGO[10:, 20:] = (200, 30, 40), (20, 160, 60), (30, 60, 200)


def logo(**more):
    return picture(40, 20, LOGO.tobytes(), b"/ColorSpace /DeviceRGB /BitsPerComponent 8 " + more.pop("extra", b""), **more)


def scene(content, more=None, resources=b"", **options):
    """A page that can draw a picture."""
    names = b"/Font << /T @text %s >> /XObject << /Im @image %s >> " % (options.pop("fonts", b""), options.pop("forms", b""))
    return sheet(content=content, extra={"image": logo(), "text": TEXT, **(more or {})}, resources=names + resources, **options)


def png(size=(80, 40), color=(200, 120, 20), mode="RGB"):
    return b64encode(saved(Image.new(mode, size, color), "png")).decode()


class Content(Elements):
    def items(self, data, *pages, password=None):
        return [json.loads(line) for line in self.listed("items", data, *pages, password=password).splitlines()]

    def texts(self, data, *pages):
        return [i["Text"] for i in self.items(data, *pages) if i["Kind"] == "text"]

    def box(self, item):
        """Left, top, right and bottom."""
        area = item["Area"]
        return [min(area[::2]), min(area[1::2]), max(area[::2]), max(area[1::2])]

    def near(self, first, second, places=.06):
        self.assertEqual(len(first), len(second))
        self.assertLessEqual(max(abs(a - b) for a, b in zip(first, second)), places, (first, second))

    def pixels(self, data, page=1):
        """The page as both libraries draw it, without its comments."""
        with pymupdf.open(stream=data) as file:
            p = file[page - 1].get_pixmap(dpi=72, colorspace=pymupdf.csRGB, alpha=False, annots=False)
            yield numpy.frombuffer(p.samples, numpy.uint8).reshape(p.height, p.width, 3).astype(int)
        yield numpy.asarray(self.drawn(data, page, 72)).astype(int)

    def shifted(self, before, after, dx, dy, page=1, most=3):
        """Everything on the page is what it was, at another place."""
        for old, new in zip(self.pixels(before, page), self.pixels(after, page)):
            h, w = old.shape[:2]
            a = old[max(0, -dy):h - max(0, dy), max(0, -dx):w - max(0, dx)]
            b = new[max(0, dy):h - max(0, -dy), max(0, dx):w - max(0, -dx)]
            self.assertTrue((a < 250).any())
            self.assertLessEqual(numpy.abs(a - b).max(), most)

    def kept(self, before, after, *areas, page=1, most=0, around=1):
        """Nothing has changed outside of some areas, given by left, top, right and bottom."""
        for old, new in zip(self.pixels(before, page), self.pixels(after, page)):
            difference = numpy.abs(old - new).max(2)
            for x, y, r, b in areas:
                difference[max(0, int(y - around)):int(b + around) + 1, max(0, int(x - around)):int(r + around) + 1] = 0
            self.assertLessEqual(difference.max(), most, numpy.argwhere(difference > most)[:3])


GROUND = b"0.9 0.95 1 rg 10 230 220 90 re f 0 g\n"
SEAL = b"q 60 0 0 30 20 180 cm /Im Do Q\n"
RULE = b"1 0 0 RG 2 w 20 170 m 220 170 l S\n"


class TestReading(Content):
    def test_a_page_says_what_it_draws(self):
        items = self.items(scene(GROUND + LINES + BELOW + SEAL + RULE + b"3 Tr BT /F 10 Tf 20 150 Td (nobody sees this) Tj ET 1 g 20 100 50 20 re f 0 g 18 98 54 24 re f"))
        self.assertEqual([(i["Kind"], i["Index"], i["Hidden"]) for i in items], [
            ("drawing", 0, "None"), ("text", 1, "None"), ("text", 2, "None"), ("picture", 3, "None"), ("drawing", 4, "None"), ("text", 5, "HiddenText"),
            ("drawing", 6, "CoveredContent"), ("drawing", 7, "None")])
        ground, first, second, seal, rule, _, _, black = items
        self.assertEqual((ground["Area"], ground["Fill"], ground["Line"]), ([10, 20, 230, 20, 10, 110, 230, 110], 0xe6f2ff, None))
        self.assertEqual(first["Text"], "The first line of a paragraph has several words and goes on in a second line below it.")
        self.assertEqual(second["Text"], "This paragraph follows the first one and has as many lines as that.")
        self.assertEqual([len(i["Lines"]) for i in (first, second)], [2, 2])
        self.near(self.box(first), [20, 32.8, 225.6, 54.1])
        self.assertEqual(first["Runs"], [dict(Start=0, Length=86, Font="Arial", Size=10, Bold=False, Italic=False, Underline=False, StrikeOut=False, Color=0)])
        self.assertEqual((seal["Area"], seal["Width"], seal["Height"], seal["Description"]), ([20, 130, 80, 130, 20, 160, 80, 160], 40, 20, None))
        self.assertEqual((rule["Area"], rule["Fill"], rule["Line"], rule["LineWidth"]), ([19, 169, 221, 169, 19, 171, 221, 171], None, 0xff0000, 2))
        self.assertEqual(black["Fill"], 0)

    def test_areas_are_those_of_the_page_as_it_is_shown(self):
        # The same picture and the same line of text, upright on each page.
        for rotation, unit, box in ((0, 1, (10, -20, 240, 340)), (90, 1, (0, 0, 240, 340)), (180, 2, (5, 5, 240, 340)), (270, 1.5, (0, 0, 240, 340))):
            with self.subTest(rotation=rotation, unit=unit):
                x, y, w, h = box
                # From the page as it is shown, with y upwards, to the space of its content.
                turn = {0: (1, 0, 0, 1, x, y), 90: (0, 1, -1, 0, x + h / unit, y), 180: (-1, 0, 0, -1, x + w / unit, y + h / unit), 270: (0, -1, 1, 0, x, y + w / unit)}[rotation]
                content = b"%g %g %g %g %g %g cm %g 0 0 %g 0 0 cm\n" % (*turn, 1 / unit, 1 / unit) + LINES + SEAL
                text, seal = self.items(scene(content, rotation=rotation, unit=unit, box=box))
                self.near(text["Area"], [20, 32.8, 225.6, 32.8, 20, 54.1, 225.6, 54.1])
                self.near(seal["Area"], [20, 130, 80, 130, 20, 160, 80, 160])
                self.assertEqual(text["Runs"][0]["Size"], 10)

    def test_a_picture_has_corners_of_its_own(self):
        # Turned by a quarter, and in a mirror.
        turned, mirrored = self.items(scene(b"q 0 60 -30 0 100 100 cm /Im Do Q q -60 0 0 30 200 100 cm /Im Do Q"))
        self.near(turned["Area"], [70, 240, 70, 180, 100, 240, 100, 180])
        self.near(mirrored["Area"], [200, 210, 140, 210, 200, 240, 140, 240])

    def test_a_clip_path_leaves_a_part(self):
        seal, text = self.items(scene(b"q 30 170 200 25 re W n 60 0 0 30 20 180 cm /Im Do Q q 20 95 40 20 re W n BT /T 10 Tf 20 100 Td (This is cut off) Tj ET Q"))
        self.assertEqual((seal["Area"][:2], seal["Visible"]), ([20, 130], [30, 145, 50, 15]))
        self.assertEqual((text["Text"], text["Visible"][0], text["Visible"][2]), ("This is cut off", 20, 40))

    def test_words_have_their_looks(self):
        content = b"BT /T 10 Tf 20 300 Td (Some ) Tj /B 10 Tf 1 0 0 rg (bold) Tj /T 10 Tf 0 g ( and ) Tj /I 12 Tf (slanted) Tj /T 10 Tf ( words in it) Tj ET 0 g 20 298 26.1 .5 re f"
        text = self.items(scene(content, dict(bold=TEXT.replace(b"Helvetica", b"Helvetica-Bold"), slanted=TEXT.replace(b"Helvetica", b"Times-Italic")), fonts=b"/B @bold /I @slanted"))[0]
        looks = [(text["Text"][r["Start"]:r["Start"] + r["Length"]], r["Font"], r["Size"], r["Bold"], r["Italic"], r["Underline"], r["Color"]) for r in text["Runs"]]
        self.assertEqual(looks, [("Some", "Arial", 10, False, False, True, 0), (" ", "Arial", 10, False, False, False, 0), ("bold ", "Arial", 10, True, False, False, 0xff0000),
                                 ("and ", "Arial", 10, False, False, False, 0), ("slanted ", "Times New Roman", 12, False, True, False, 0), ("words in it", "Arial", 10, False, False, False, 0)])

    def test_a_picture_says_what_it_shows(self):
        data = scene(b"/Span <</Alt (A logo)>> BDC " + SEAL + b" EMC")
        self.assertEqual(self.items(data)[0]["Description"], "A logo")
        self.assertIsNone(self.items(scene(SEAL))[0]["Description"])

    def test_a_copy_of_the_text_needs_the_right_to_it(self):
        self.source.write_bytes(encrypted(5, -20, core.pdf()))
        p = subprocess.run([*core.CHECK, "items", self.source], capture_output=True, timeout=60, env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"))
        self.assertIn(b"UnauthorizedAccessException", p.stderr)


LINK = b"<< /Type /Annot /Subtype /Link /Border [0 0 0] /Rect [%g %g %g %g] /A << /S /URI /URI (http://example.org/) >> >>"
MARK = b"<< /Type /Annot /Subtype /Highlight /C [1 1 0] /Rect [%g %g %g %g] /QuadPoints [%g %g %g %g %g %g %g %g] /F 4 >>"


def marked(x, y, r, t):
    return MARK % (x, y, r, t, x, t, r, t, x, y, r, y)


def tagged(content, *elements, more=None, **options):
    """A page whose marked content belongs to elements, given by their type, other entries and the numbers of their content."""
    parts, owners = {}, {}
    for i, (role, entries, contents) in enumerate(elements):
        parts[f"e{i}"] = b"<< /Type /StructElem /S /%s /P @document /Pg @page /K [%s] %s >>" % (role, b" ".join(b"%d" % c for c in contents), entries)
        owners.update({c: b"@e%d" % i for c in contents})
    tree = b"<< /Type /StructTreeRoot /K [@document] /ParentTree << /Nums [0 [%s]] >> /ParentTreeNextKey 1 >>" % b" ".join(owners.get(c, b"null") for c in range(max(owners) + 1))
    parts.update(tree=tree, document=b"<< /Type /StructElem /S /Document /P @tree /K [%s] >>" % b" ".join(b"@e%d" % i for i in range(len(elements))))
    return scene(content, dict(parts, **(more or {})), entries=b"/StructParents 0 " + options.pop("entries", b""),
                 catalog=b"/MarkInfo << /Marked true >> /Lang (en) /StructTreeRoot @tree", **options)


def elements(data):
    """The elements below the document: their type, their entries and the numbers of their content on the page."""
    document = pypdf.PdfReader(BytesIO(data)).root_object["/StructTreeRoot"]["/K"]
    document = document[0] if isinstance(document, list) else document
    found, below = [], document.get_object()["/K"]
    for kid in below if isinstance(below, list) else [below]:
        kid = kid.get_object()
        below = kid.get("/K", [])
        found.append((kid["/S"][1:], kid, [k.get("/MCID") if isinstance(k, dict) else k for k in (below if isinstance(below, list) else [below])]))
    return found


class TestMoving(Content):
    # Text with a line below a word, a picture in a clip path, patterns, a shading, a form with a form in it and a picture without an object.
    ALL = (GROUND + LINES + b"q 0 0 1 rg 20 298 16.7 .6 re f Q " + BELOW + b"q 25 175 40 30 re W n " + SEAL + b"Q " + RULE +
           b"/Pattern cs /P scn 100 180 30 30 re f /Pattern CS /Q SCN 4 w 145 182 30 26 re S q 185 180 30 30 re W n /S sh Q\n"
           b"q 1 0 0 1 20 90 cm /Outer Do Q q 20 0 0 20 120 100 cm BI /W 2 /H 2 /CS /G /BPC 8 /F /AHx ID 00ff80c0> EI Q "
           b"q 1 0 0 1 150 100 cm 0 1 1 rg 0 0 m 30 0 l 15 25 l h W* f 1 0 1 rg 0 0 30 10 re f Q q 7 Tr BT /B 24 Tf 190 100 Td (O) Tj ET 0 .5 0 rg 190 95 40 15 re f Q")
    PARTS = dict(
        cell=core.stream(b"1 .5 0 rg 0 0 3 3 re 3 3 3 3 re f", b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 6 6] /XStep 6 /YStep 6 /Resources << >> /Matrix [1 0 0 1 2 1]"),
        fade=b"<< /Type /Pattern /PatternType 2 /Shading @shade >>", bold=TEXT.replace(b"Helvetica", b"Helvetica-Bold"),
        shade=b"<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [140 0 215 0] /Extend [true true] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> >>",
        outer=core.stream(b"0 .6 .6 rg 0 0 80 40 re f q 1 0 0 1 5 5 cm /Inner Do Q", b"/Type /XObject /Subtype /Form /BBox [0 0 78 38] /Resources << /XObject << /Inner @inner >> >>"),
        inner=core.stream(b"BT /F 10 Tf 1 g 0 18 Td (in a form) Tj ET q 20 0 0 10 45 0 cm /Im Do Q",
                          b"/Type /XObject /Subtype /Form /BBox [0 0 70 30] /Resources << /Font << /F @text >> /XObject << /Im @image >> >>"))
    NAMES = dict(forms=b"/Outer @outer", fonts=b"/B @bold", resources=b"/Pattern << /P @cell /Q @fade >> /Shading << /S @shade >>")

    def test_everything_moves(self):
        for rotation, unit, box in ((0, 1, (0, 0, 240, 340)), (90, 1, (10, -20, 240, 340)), (180, 1, (0, 0, 240, 340)), (270, 1, (0, 0, 240, 340)), (0, 2, (0, 0, 240, 340))):
            for dx, dy in ((8, -12), (-10, 14)):
                with self.subTest(rotation=rotation, unit=unit, dx=dx):
                    x, y, w, h = box
                    turn = {0: (1, 0, 0, 1, x, y), 90: (0, 1, -1, 0, x + h, y), 180: (-1, 0, 0, -1, x + w, y + h), 270: (0, -1, 1, 0, x, y + w)}[rotation]
                    data = scene(b"%g %g %g %g %g %g cm %g 0 0 %g 0 0 cm\n" % (*turn, 1 / unit, 1 / unit) + self.ALL, self.PARTS, rotation=rotation, unit=unit, box=box, **self.NAMES)
                    out = self.edit(data, dict(Do="displace", At=1, Name="*", Area=[dx, dy]))
                    self.assertEqual(self.report[0]["Steps"], ["Move items"])
                    self.shifted(data, out, dx, dy)
                    self.assertEqual(self.texts(out), self.texts(data))
                    # It can go back again.
                    self.shifted(data, self.edit(out, dict(Do="displace", At=1, Name="*", Area=[-dx, -dy])), 0, 0)

    # What goes along: the line below a word, and a drawing with the letters that it is seen through.
    ALONG = {1: {1, 2}, 15: {15, 16}, 16: {15, 16}}

    def test_one_thing_moves_and_the_rest_stays(self):
        data = scene(self.ALL, self.PARTS, **self.NAMES)
        items = self.items(data)
        self.assertEqual([i["Kind"] for i in items], ["drawing", "text", "drawing", "text", "picture"] + ["drawing"] * 5 + ["text", "picture", "picture", "drawing", "drawing", "text", "drawing"])
        dx, dy = -20, 75
        for index, item in enumerate(items):
            with self.subTest(item=(item["Kind"], index)):
                along = self.ALONG.get(index, {index})
                out = self.edit(data, dict(Do="displace", At=1, Indices=[index], Area=[dx, dy]))
                self.assertEqual(self.report[0]["Steps"], ["Move " + item["Kind"]])
                boxes = [[x, y, x + w, y + h] for x, y, w, h in (items[i]["Visible"] for i in along)]
                self.kept(data, out, *boxes, *([v + (dy if i % 2 else dx) for i, v in enumerate(box)] for box in boxes), most=3, around=2)
                # Everything has the place in the order that it had.
                found = self.items(out)
                self.assertEqual([i["Kind"] for i in found], [i["Kind"] for i in items])
                for i, (old, new) in enumerate(zip(items, found)):
                    self.near([v + (dy if k % 2 else dx) * (i in along) for k, v in enumerate(old["Area"])], new["Area"])

    def test_everything_can_go(self):
        data = scene(self.ALL, self.PARTS, **self.NAMES)
        out = self.edit(data, dict(Do="erase", At=1, Name="*"))
        self.assertEqual(self.report[0]["Steps"], ["Delete items"])
        for shown in self.pixels(out):
            self.assertEqual(shown.min(), 255)
        self.assertEqual(self.items(out), [])
        self.assertEqual(" ".join(program(out).split()), "")
        # Nothing of it is in the file any more, neither the pictures nor the letters.
        everything = b"\n".join(strings(out))
        for text in (b"/Image", b"/Form", b"/Pattern", b"/Shading", b"/Helvetica", b"in a form", b"line", b"Tj", b" re", b" rg"):
            self.assertNotIn(text, everything)

    def test_nothing_is_left_of_what_was_only_there_for_it(self):
        # Clip paths, spaces, settings and marks without a content of their own.
        text = b"q 1 0 0 1 5 5 cm /P <</MCID 0>> BDC BT /T 10 Tf 0 .5 0 rg 20 200 Td (stays) Tj ET EMC Q"
        for before, after in ((b"/Artifact BMC q 10 10 90 90 re W n 0 1 0 rg q 2 0 0 2 0 0 cm 20 20 10 10 re f Q Q EMC ", b""),
                              (b"", b" q 0 0 50 50 re W* n /Artifact <</Type /Layout>> BDC q 1 0 0 1 3 3 cm 1 0 0 RG 0 0 10 10 re S Q EMC Q"),
                              (b".5 g q 10 10 50 50 re W n Q ", b" 1 0 0 rg 20 40 30 30 re f BT /T 12 Tf 20 20 Td ET 3 w")):
            with self.subTest(before=before, after=after):
                data = tagged(before + text + after, (b"P", b"", [0]))
                self.assertEqual([i["Kind"] for i in self.items(data)].count("text"), 1)
                out = self.edit(data, dict(Do="erase", At=1, Name="drawings"))
                self.assertEqual(" ".join(program(out).split()), text.decode())
                self.assertEqual(self.texts(out), ["stays"])
        # What others need stays: the clip path, the color and the line of text before.
        text = b"q 10 10 60 90 re W n 0 0 1 rg 20 20 90 10 re f 20 40 90 10 re f BT /T 10 Tf 14 TL 20 80 Td (one) Tj T* (another) Tj ET Q"
        data = scene(text)
        out = self.edit(data, dict(Do="erase", At=1, Indices=[0]))
        self.assertEqual(" ".join(program(out).split()), text.replace(b"20 20 90 10 re f ", b"").decode())
        out = self.edit(data, dict(Do="erase", At=1, Indices=[2]))
        self.assertEqual(" ".join(program(out).split()), text.replace(b"(one) Tj ", b"").decode())
        self.assertEqual([r[1:] for r in letters(out)][:1], [r[1:] for r in letters(data)][3:4])
        out = self.edit(data, dict(Do="erase", At=1, Name="text"))
        self.assertEqual(" ".join(program(out).split()), text[:text.index(b"BT")].decode() + "Q")

    def test_one_thing_goes_and_the_rest_stays(self):
        data = scene(self.ALL, self.PARTS, **self.NAMES)
        items = self.items(data)
        for index, item in enumerate(items):
            with self.subTest(item=(item["Kind"], index)):
                along = self.ALONG.get(index, {index})
                out = self.edit(data, dict(Do="erase", At=1, Indices=[index]))
                self.assertEqual(self.report[0]["Steps"], ["Delete " + item["Kind"]])
                self.kept(data, out, *([x, y, x + w, y + h] for x, y, w, h in (items[i]["Visible"] for i in along)), around=2)
                self.assertEqual([i["Area"] for i in self.items(out)], [i["Area"] for k, i in enumerate(items) if k not in along])

    def test_a_part_without_content_has_no_clip_path(self):
        # What a part of the text sets for the text after it stands behind it when it has nothing to say any more.
        content = (b"/P <</MCID 0>> BDC q 10 100 220 220 re W n BT /T 10 Tf 20 300 Td (secret) Tj ET EMC /P <</MCID 1>> BDC BT /T 10 Tf 20 280 Td (open) Tj ET EMC Q")
        data = tagged(content, (b"P", b"", [0]), (b"P", b"", [1]))
        out = self.edit(data, dict(Do="redact", Text="secret", Most=1, Comment=dict(Kind="Redaction", Fill="none")))
        self.assertEqual(" ".join(program(out).split()), content.replace(b"BDC q 10", b"BDC EMC q 10").replace(b"BT /T 10 Tf 20 300 Td (secret) Tj ET EMC ", b"").decode())

    def test_a_form_that_is_drawn_twice_changes_in_one_place(self):
        # The same form on two places, one of them turned. A picture in it moves in one of them only.
        content = b"q 1 0 0 1 20 200 cm /Outer Do Q q 0 1 -1 0 200 60 cm /Outer Do Q"
        data = scene(content, self.PARTS, **self.NAMES)
        items = self.items(data)
        self.assertEqual([i["Kind"] for i in items], ["drawing", "text", "picture"] * 2)
        for index in (2, 5):
            for step in (dict(Do="displace", Area=[-8, 12]), dict(Do="erase")):
                with self.subTest(index=index, step=step["Do"]):
                    out = self.edit(data, dict(step, At=1, Indices=[index]))
                    box = self.box(items[index])
                    self.kept(data, out, box, [box[0] - 8, box[1] + 12, box[2] - 8, box[3] + 12], most=3)
                    self.assertEqual(len([s for s in strings(out) if b"/Subtype/Form" in s]), 4)  # Two of them and a copy of each.
                    self.assertEqual(sum(1 for _ in self.items(out)), 6 if "Area" in step else 5)

    def test_pages_share_what_only_one_of_them_changes(self):
        # Both pages draw the same form and the same picture.
        page = b"<< /Type /Page /Parent @pages /MediaBox [0 0 240 340] /Resources << /XObject << /Im @image /Outer @outer >> >> /Contents @content >>"
        data = scene(b"q 1 0 0 1 20 200 cm /Outer Do Q " + SEAL, dict(self.PARTS, other=page, pages=b"<< /Type /Pages /Kids [@page @other] /Count 2 >>"), **self.NAMES)
        out = self.edit(data, dict(Do="erase", At=1, Name="*"))
        for shown in self.pixels(out):
            self.assertEqual(shown.min(), 255)
        self.kept(data, out, page=2)
        out = self.edit(out, dict(Do="erase", At=2, Name="*"))
        self.assertNotIn(b"/Image", b"".join(strings(out)))

    def test_links_and_marks_follow(self):
        # Over "first line", over the picture, a highlight over "paragraph", a mark for redaction over the picture, and a note beside it.
        annotations = [LINK % (39, 297, 78, 309), LINK % (18, 178, 82, 212), marked(103, 297, 150, 309),
                       b"<< /Type /Annot /Subtype /Redact /Rect [20 180 80 210] /QuadPoints [20 210 80 210 20 180 80 180] /F 4 >>",
                       b"<< /Type /Annot /Subtype /Text /Contents (A note) /Rect [100 180 118 198] /F 28 >>"]
        data = scene(LINES + SEAL, {f"n{i}": a for i, a in enumerate(annotations)}, entries=b"/Annots [%s]" % b" ".join(b"@n%d" % i for i in range(5)))
        before = [list(map(float, a.get_object()["/Rect"])) for a in pypdf.PdfReader(BytesIO(data)).pages[0]["/Annots"]]
        for index, along in ((0, {0, 2}), (1, {1, 3})):
            with self.subTest(index=index):
                out = self.edit(data, dict(Do="displace", At=1, Indices=[index], Area=[10, 40]))
                after = [list(map(float, a.get_object()["/Rect"])) for a in pypdf.PdfReader(BytesIO(out)).pages[0]["/Annots"]]
                for i, (old, new) in enumerate(zip(before, after)):
                    self.near([v + (-40 if k % 2 else 10) * (i in along) for k, v in enumerate(old)], new, 2)
                out = self.edit(data, dict(Do="erase", At=1, Indices=[index]))
                left = [a.get_object()["/Subtype"] for a in pypdf.PdfReader(BytesIO(out)).pages[0]["/Annots"]]
                self.assertEqual(left, ["/Link", "/Highlight", "/Redact", "/Text"])

    def test_tags_know_what_moves_and_what_goes(self):
        content = (b"/P <</MCID 0>> BDC " + LINES + b"EMC /Figure <</MCID 1>> BDC " + SEAL + b"EMC /P <</MCID 2>> BDC " + BELOW + b"EMC /Artifact BMC " + RULE + b"EMC")
        data = tagged(content, (b"P", b"", [0]), (b"Figure", b"/Alt (A logo) /A << /O /Layout /BBox [20 180 80 210] /Placement /Block >>", [1]), (b"P", b"", [2]))
        self.assertEqual([(role, contents) for role, _, contents in elements(data)], [("P", [0]), ("Figure", [1]), ("P", [2])])
        items = self.items(data)
        self.assertEqual([(i["Kind"], i.get("Description")) for i in items], [("text", None), ("picture", "A logo"), ("text", None), ("drawing", None)])
        out = self.edit(data, dict(Do="displace", At=1, Indices=[1, 2], Area=[30, 25]))
        found = elements(out)
        self.assertEqual([(role, contents) for role, _, contents in found], [("P", [0]), ("Figure", [1]), ("P", [2])])
        self.near(list(map(float, found[1][1]["/A"]["/BBox"])), [50, 155, 110, 185])
        self.shifted(self.edit(data, dict(Do="erase", At=1, Indices=[0, 3])), self.edit(out, dict(Do="erase", At=1, Indices=[0, 3])), 30, 25)
        for index, left in ((0, [("Figure", [1]), ("P", [2])]), (1, [("P", [0]), ("P", [2])]), (3, [("P", [0]), ("Figure", [1]), ("P", [2])])):
            with self.subTest(index=index):
                out = self.edit(data, dict(Do="erase", At=1, Indices=[index]))
                self.assertEqual([(role, contents) for role, _, contents in elements(out)], left)


class TestAdding(Content):
    def test_a_text_stands_where_it_should(self):
        for rotation, unit, box in ((0, 1, (0, 0, 240, 340)), (90, 1, (10, -20, 240, 340)), (180, 2, (0, 0, 240, 340)), (270, 1.5, (0, 0, 240, 340))):
            with self.subTest(rotation=rotation, unit=unit):
                data = scene(b"", rotation=rotation, unit=unit, box=box)
                form = dict(Font="Arial", Size=12, Color=0x0000ff)
                out = self.edit(data, dict(Do="write", At=1, To="Two lines\nof text", Area=[30, 50], Format=form))
                self.assertEqual(self.report[0]["Steps"], ["Add text"])
                text, = self.items(out)
                self.assertEqual((text["Text"], text["Runs"][0]["Size"], text["Runs"][0]["Color"]), ("Two lines of text", 12, 0x0000ff))
                found = {c: (x, y) for c, x, y in letters(out)}
                self.assertEqual((found["T"][0], found["o"][0]), (30, 30))
                self.assertTrue(50 < found["T"][1] < 65 and 12 < found["o"][1] - found["T"][1] < 16, found)

    def test_a_text_fills_its_area(self):
        data = scene(LINES)
        words = "A text that is broken into lines where the area ends"
        out = self.edit(data, dict(Do="write", At=1, To=words, Area=[30, 100, 80, 100], Format=dict(Font="Arial", Size=10, Alignment="Justify")))
        lines = self.items(out)[-1]["Lines"]
        self.assertEqual((self.texts(out)[-1], len(lines)), (words, 4))
        self.assertTrue(all(29.9 < a[0] < 30.1 and a[2] < 110.2 for a in lines))
        self.kept(data, out, [30, 100, 110, 200])
        # Without a size it is as large as it can be.
        out = self.edit(data, dict(Do="write", At=1, To="Large", Area=[30, 100, 80, 100], Format=dict(Font="Arial", Size=0)))
        x, y, r, b = self.box(self.items(out)[-1])
        self.assertTrue(76 < r - x <= 80.1, (x, r))
        # In an area that is turned by 30 degrees.
        out = self.edit(data, dict(Do="write", At=1, To="Turned", Area=[60, 150, 129.28, 110, 70, 167.32, 139.28, 127.32], Format=dict(Font="Arial", Size=12)))
        area = self.items(out)[-1]["Area"]
        self.assertAlmostEqual((area[3] - area[1]) / (area[2] - area[0]), -.577, delta=.01)

    def letters_of(self, data, page=1):
        """What the codes of the embedded fonts of a page stand for."""
        found = {}
        for font in pypdf.PdfReader(BytesIO(data)).pages[page - 1]["/Resources"]["/Font"].values():
            font = font.get_object()
            if "/DescendantFonts" in font:
                codes = re.findall(r"<[0-9A-F]{4}> <([0-9A-F]+)>", font["/ToUnicode"].get_data().decode().split("beginbfchar", 1)[1])
                self.assertNotIn(font["/BaseFont"], found)
                found[font["/BaseFont"]] = "".join(sorted(bytes.fromhex(c).decode("utf-16-be") for c in codes))
        return found

    def test_new_texts_share_their_fonts(self):
        data = scene(LINES)
        form = dict(Font="Arial", Size=14)
        words = ["Hello", "Quiz", "\u00c4rger", "Hello"]
        steps = [dict(Do="write", At=1, To=w, Area=[30, 60 + 30 * i], Format=form) for i, w in enumerate(words)]
        heavy = dict(Do="write", At=1, To="Quiz", Area=[130, 60], Format=dict(form, Bold=True))
        out = self.edit(data, *steps[:2], heavy, *steps[2:])
        found = self.letters_of(out)
        self.assertCountEqual(found.values(), ["Qiuz", "".join(sorted({*"HelloQuiz\u00c4rger"}))])
        self.assertEqual(len({name[:6] for name in found}), 2)
        self.assertEqual(self.texts(out)[1:], ["Hello", "Quiz", "Quiz", "\u00c4rger", "Hello"])
        # Each looks as it does alone.
        for step in steps + [heavy]:
            x, y = step["Area"]
            for alone, shown in zip(self.pixels(self.edit(data, step)), self.pixels(out)):
                part = numpy.s_[y - 2:y + 24, x - 2:x + 60]
                self.assertTrue((alone[part] < 128).any())
                self.assertLessEqual(numpy.abs(alone[part] - shown[part]).max(), 1)

    def test_a_font_has_only_letters_that_are_still_used(self):
        data = scene(LINES)
        step = lambda text, y: dict(Do="write", At=1, To=text, Area=[30, y], Format=dict(Font="Arial", Size=14))
        hello, quiz, jam, undo = step("Hello", 60), step("Quiz", 90), step("Jam", 90), dict(Do="undo")
        for steps, expected in (([quiz, undo, hello], "Helo"), ([hello, quiz, undo, jam], "HJaelmo"), ([hello, quiz, undo, dict(Do="redo"), step("Jam", 120)], "HJQaeilmouz"),
                                ([hello, quiz, undo, undo, jam], "Jam")):
            with self.subTest(expected=expected):
                out = self.edit(data, *steps)
                self.assertEqual(list(self.letters_of(out).values()), [expected])
        # A revision has the last state of the font.
        out = self.edit(data, hello, quiz, jam, Revision=True)
        self.assertTrue(out.startswith(data))
        self.assertEqual((out.count(b"/FontFile2"), list(self.letters_of(out).values())), (1, ["HJQaeilmouz"]))
        # A file that got smaller lacks letters. They have to come again.
        steps = [hello, quiz, dict(Do="erase", At=1, Indices=[2])]
        out = self.edit(data, *steps, dict(Do="shrink"), step("Quiz", 120))
        self.assertEqual(self.texts(out)[1:], ["Hello", "Quiz"])
        for expected, shown in zip(self.pixels(self.edit(data, *steps, step("Quiz", 120))), self.pixels(out)):
            self.assertLessEqual(numpy.abs(expected - shown).max(), 1)

    def test_fonts_are_shared_over_many_steps(self):
        # A long history is written anew now and then, and all objects get other numbers.
        words = ["Hello"] * 230 + ["Quiz"]
        out = self.edit(scene(b""), *[dict(Do="write", At=1, To=w, Area=[10 + 45 * (i % 5), 5 + 7 * (i // 5)], Format=dict(Font="Arial", Size=5)) for i, w in enumerate(words)])
        self.assertEqual(list(self.letters_of(out).values()), ["HQeilouz"])
        self.assertEqual(sorted(" ".join(self.texts(out)).split()), sorted(words))
        # Back over two of these places, and on from there.
        steps = [dict(Do="write", At=1, To="Hello", Area=[10, 10], Format=dict(Font="Arial", Size=5), Times=210), dict(Do="undo", Times=205)]
        out = self.edit(scene(b""), *steps, dict(Do="write", At=1, To="Quiz", Area=[10, 30], Format=dict(Font="Arial", Size=5), Times=120), Limit=300)
        self.assertEqual(list(self.letters_of(out).values()), ["HQeilouz"])

    def test_a_picture_fits_its_area(self):
        for rotation, unit in ((0, 1), (90, 1), (180, 2), (270, 1.5)):
            data = scene(LINES, rotation=rotation, unit=unit)
            for options, box in ((None, [30, 125, 110, 165]), (dict(Stretch=True), [30, 100, 110, 190])):
                with self.subTest(rotation=rotation, options=options):
                    out = self.edit(data, dict(Do="picture", At=1, Image=png(), Area=[30, 100, 80, 90], Picture=options or {}, From=[box[0], box[1], box[2] - box[0], box[3] - box[1]]))
                    self.assertEqual(self.report[0]["Steps"], ["Add picture"])
                    for shown in self.pixels(out):
                        self.assertLessEqual(numpy.abs(shown[box[1]:box[3], box[0]:box[2]] - [200, 120, 20]).max(), 2)
                    self.kept(data, out, box, around=0)

    def test_a_picture_lies_behind_or_lets_something_through(self):
        ground = GROUND + LINES
        data = scene(ground)
        out = self.edit(data, dict(Do="picture", At=1, Image=png(), Area=[0, 20, 240, 60], Picture=dict(Behind=True, Stretch=True)))
        self.assertEqual([i["Kind"] for i in self.items(out)], ["picture", "drawing", "text"])
        self.kept(data, out, [0, 20, 10, 80], [230, 20, 240, 80], around=0)
        out = self.edit(data, dict(Do="picture", At=1, Image=png(), Area=[20, 200, 80, 40], Picture=dict(Opacity=.5)))
        for shown in self.pixels(out):
            self.assertLessEqual(numpy.abs(shown[210, 50] - [227, 187, 137]).max(), 2)

    def test_what_a_file_knows_about_its_pictures(self):
        # A photo that has been taken with the camera on its side, and one page of another document.
        image = photo().resize((60, 40))
        exif = Image.Exif()
        exif[274] = 6
        turned = b64encode(saved(image, "jpeg", exif=exif, quality=95)).decode()
        out = self.edit(scene(b""), dict(Do="picture", At=1, Image=turned, Area=[20, 20, 40, 60]))
        self.assertEqual((self.items(out)[0]["Width"], self.items(out)[0]["Height"]), (60, 40))
        self.near(self.items(out)[0]["Area"], [60, 20, 60, 80, 20, 20, 20, 80])
        for shown in self.pixels(out):
            self.assertLess(numpy.abs(shown[20:80, 20:60] - numpy.asarray(image.rotate(-90, expand=True)).astype(int)).mean(), 6)
        page = b64encode(sheet(content=b"0 .5 0 rg 0 0 240 340 re f BT /F 20 Tf 1 g 40 160 Td (inserted) Tj ET")).decode()
        out = self.edit(scene(b""), dict(Do="picture", At=1, Image=page, Area=[20, 20, 120, 170]))
        self.assertEqual(self.texts(out), ["inserted"])

    def test_new_things_have_tags(self):
        content = b"/P <</MCID 0>> BDC " + LINES + b"EMC"
        data = tagged(content, (b"P", b"", [0]))
        out = self.edit(data, dict(Do="write", At=1, To="A new text", Area=[20, 100]), dict(Do="picture", At=1, Image=png(), Area=[20, 150, 80, 40], Picture=dict(Description="An orange box")),
                        dict(Do="picture", At=1, Image=png(), Area=[120, 150, 80, 40]))
        found = elements(out)
        self.assertEqual([(role, contents) for role, _, contents in found], [("P", [0]), ("P", [1]), ("Figure", [2])])
        self.assertEqual(found[2][1]["/Alt"], "An orange box")
        self.near(list(map(float, found[2][1]["/A"]["/BBox"])), [20, 150, 100, 190])
        # One without a description is an ornament.
        self.assertIn("/Artifact", program(out))
        self.assertEqual([i["Description"] for i in self.items(out) if i["Kind"] == "picture"], ["An orange box", None])


class TestPictures(Content):
    def read(self, data, page=1):
        """The pictures of a page that have been saved."""
        self.source.write_bytes(data)
        folder = self.out / "pictures"
        folder.mkdir(exist_ok=True)
        for old in folder.iterdir():
            old.unlink()
        p = subprocess.run([*core.CHECK, "pictures", self.source, str(page), folder], capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        return [(path.suffix, path.read_bytes()) for path in sorted(folder.iterdir())]

    def test_a_picture_can_be_saved(self):
        out = self.read(scene(SEAL))
        self.assertEqual(out[0][0], ".png")
        self.assertEqual(numpy.asarray(Image.open(BytesIO(out[0][1])).convert("RGB")).tolist(), LOGO.tolist())
        # A JPEG stays what it is, and says which colors it means.
        jpeg = saved(photo(), "jpeg")
        kind, data = self.read(scene(SEAL, dict(image=picture(120, 120, jpeg, b"/ColorSpace /DeviceRGB /BitsPerComponent 8", b"/DCTDecode"))))[0]
        self.assertEqual((kind, data), (".jpg", jpeg))
        # With a mask it gets what lets something through.
        mask = picture(2, 1, bytes([255, 0]), b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        kind, data = self.read(scene(SEAL, dict(image=logo(extra=b"/SMask @mask "), mask=mask)))[0]
        self.assertEqual((kind, Image.open(BytesIO(data)).mode), (".png", "RGBA"))
        alpha = numpy.asarray(Image.open(BytesIO(data)))[:, :, 3]
        self.assertEqual((alpha[:, :10].min(), alpha[:, 30:].max()), (255, 0))
        # Black and white stays that.
        bits = numpy.packbits(numpy.tile([[0, 1], [1, 0]], (4, 8)), axis=1).tobytes()
        kind, data = self.read(scene(SEAL, dict(image=picture(16, 8, bits, b"/ColorSpace /DeviceGray /BitsPerComponent 1"))))[0]
        self.assertEqual((kind, Image.open(BytesIO(data)).mode), (".png", "1"))

    def test_a_picture_is_replaced(self):
        data = scene(LINES + SEAL)
        tall = png((30, 60))
        for options, box in ((None, [42.5, 130, 57.5, 160]), (dict(Stretch=True), [20, 130, 80, 160])):
            out = self.edit(data, dict(Do="exchange", At=1, Index=1, Image=tall, Picture=options or {}))
            self.assertEqual(self.report[0]["Steps"], ["Replace picture"])
            item = self.items(out)[1]
            self.near(self.box(item), box)
            self.assertEqual((item["Width"], item["Height"]), (30, 60))
            self.kept(data, out, [20, 130, 80, 160], around=0)
            # The other one is not in the file any more.
            self.assertEqual(sum(1 for s in strings(out) if b"/Image" in s), 1)

    def test_a_picture_is_replaced_wherever_it_is(self):
        # Two pages draw it, one of them twice, and another page draws a form with it.
        form = core.stream(b"q 40 0 0 20 0 0 cm /Im Do Q", b"/Type /XObject /Subtype /Form /BBox [0 0 40 20] /Resources << /XObject << /Im @image >> >>")
        page = lambda content: b"<< /Type /Page /Parent @pages /MediaBox [0 0 240 340] /Resources << /XObject << /Im @image /Fm @form >> >> /Contents @%s >>" % content
        data = scene(SEAL + b"q 30 0 0 15 100 180 cm /Im Do Q", dict(form=form, second=page(b"other"), other=core.stream(b"q 1 0 0 1 50 50 cm /Fm Do Q"), pages=b"<< /Type /Pages /Kids [@page @second] /Count 2 >>"))
        for size in ((80, 40), (30, 60)):
            for index in (0, 1):
                with self.subTest(size=size, index=index):
                    everywhere = self.edit(data, dict(Do="exchange", At=1, Index=index, Image=png(size), By=1))
                    self.assertEqual([(i["Width"], i["Height"]) for i in self.items(everywhere)], [size] * 3)
                    for shown in (*self.pixels(everywhere), *self.pixels(everywhere, 2)):
                        self.assertLessEqual(numpy.abs(shown - [200, 120, 20]).max(2).min(), 2)
                    self.assertEqual(sum(1 for s in strings(everywhere) if b"/Image" in s), 1)
                    once = self.edit(data, dict(Do="exchange", At=1, Index=index, Image=png(size)))
                    self.assertEqual([(i["Width"], i["Height"]) for i in self.items(once)], [size if i == index else (40, 20) for i in range(3)])

    def test_a_picture_is_cropped(self):
        data = scene(SEAL)
        out = self.edit(data, dict(Do="trim", At=1, Index=0, Area=[.5, 0, 0, .5]))
        self.assertEqual(self.report[0]["Steps"], ["Crop picture"])
        self.assertEqual(self.items(out)[0]["Visible"], [50, 130, 30, 15])
        for shown in self.pixels(out):
            self.assertEqual(shown[137, 65].tolist(), [20, 160, 60])
            self.assertEqual(shown[137, 35].tolist(), [255] * 3)
        self.kept(data, out, [20, 130, 50, 160], [50, 145, 80, 160], around=0)

    def test_a_picture_gets_another_description(self):
        for data in (scene(SEAL), tagged(b"/P <</MCID 0>> BDC " + LINES + b"EMC /Figure <</MCID 1>> BDC " + SEAL + b"EMC", (b"P", b"", [0]), (b"Figure", b"/Alt (Old)", [1])),
                     tagged(b"/P <</MCID 0>> BDC " + LINES + b"EMC /Artifact BMC " + SEAL + b"EMC", (b"P", b"", [0]))):
            index = len(self.items(data)) - 1
            out = self.edit(data, dict(Do="alt", At=1, Index=index, To="Ein Bild – schön"))
            self.assertEqual(self.report[0]["Steps"], ["Describe picture"])
            self.assertEqual(self.items(out)[index]["Description"], "Ein Bild – schön")
            self.kept(data, out)
            out = self.edit(out, dict(Do="alt", At=1, Index=index))
            self.assertIsNone(self.items(out)[index]["Description"])


class TestPlacing(Content):
    RED, GREEN, BLUE = [200, 30, 40], [20, 160, 60], [30, 60, 200]

    def colors(self, data, *places):
        """The colors at some places of the page, in both libraries."""
        found = [[shown[y, x].tolist() for x, y in places] for shown in self.pixels(data)]
        self.assertEqual(found[0], found[1])
        return found[0]

    def test_a_picture_goes_to_another_area(self):
        for rotation, unit in ((0, 1), (90, 1), (180, 2), (270, 1.5)):
            turn = {0: (1, 0, 0, 1, 0, 0), 90: (0, 1, -1, 0, 340 / unit, 0), 180: (-1, 0, 0, -1, 240 / unit, 340 / unit), 270: (0, -1, 1, 0, 0, 240 / unit)}[rotation]
            data = scene(b"%g %g %g %g %g %g cm %g 0 0 %g 0 0 cm\n" % (*turn, 1 / unit, 1 / unit) + SEAL, rotation=rotation, unit=unit)
            with self.subTest(rotation=rotation, unit=unit):
                self.assertEqual(self.colors(data, (30, 145), (70, 135), (70, 155)), [self.RED, self.GREEN, self.BLUE])
                out = self.edit(data, dict(Do="place", At=1, Index=0, Area=[100, 200, 60, 90]))
                self.assertEqual(self.report[0]["Steps"], ["Place picture"])
                self.assertEqual(self.items(out)[0]["Area"], [100, 200, 160, 200, 100, 290, 160, 290])
                self.assertEqual(self.colors(out, (110, 245), (150, 215), (150, 275), (30, 145)), [self.RED, self.GREEN, self.BLUE, [255] * 3])
                # Turned clockwise around its middle, twice as large.
                out = self.edit(data, dict(Do="place", At=1, Index=0, Turn=90, Scale=2))
                self.near(self.items(out)[0]["Area"], [80, 85, 80, 205, 20, 85, 20, 205])
                self.assertEqual(self.colors(out, (50, 100), (35, 180), (65, 180)), [self.RED, self.BLUE, self.GREEN])
                # In a mirror, and back again.
                mirrored = [80, 130, 20, 130, 80, 160, 20, 160]
                out = self.edit(data, dict(Do="place", At=1, Index=0, Area=mirrored))
                self.assertEqual(self.items(out)[0]["Area"], mirrored)
                self.assertEqual(self.colors(out, (70, 145), (30, 135), (30, 155)), [self.RED, self.GREEN, self.BLUE])
                out = self.edit(out, dict(Do="place", At=1, Index=0, Area=[20, 130, 60, 30]))
                self.assertEqual(self.items(out), self.items(data))
                self.assertEqual(self.colors(out, (30, 145), (70, 135), (70, 155)), [self.RED, self.GREEN, self.BLUE])
                self.kept(data, out, [20, 130, 80, 160])

    def test_text_gets_another_size_and_direction(self):
        data = scene(LINES + SEAL)
        first, seal = self.items(data)
        x, y, r, b = self.box(first)
        out = self.edit(data, dict(Do="place", At=1, Index=0, Area=[x, y, (r - x) / 2, (b - y) / 2]))
        moved = self.items(out)
        self.assertEqual((moved[0]["Text"], moved[0]["Runs"][0]["Size"], moved[1]), (first["Text"], 5, seal))
        for (a, x1, y1), (c, x2, y2) in zip(letters(data)[:86], letters(out)[:86]):
            self.assertEqual(a, c)
            self.near([x + (x1 - x) / 2, y + (y1 - y) / 2], [x2, y2])
        out = self.edit(data, dict(Do="place", At=1, Index=0, Turn=30, Scale=1))
        turned = self.items(out)[0]
        self.assertEqual((turned["Text"], turned["Runs"][0]["Size"]), (first["Text"], 10))
        self.assertAlmostEqual((turned["Area"][3] - turned["Area"][1]) / (turned["Area"][2] - turned["Area"][0]), .577, delta=.01)

    def test_several_things_are_placed_together(self):
        data = scene(LINES + SEAL + RULE + b"q 20 100 80 20 re W n .8 g 10 90 70 30 re f Q")
        before = self.items(data)
        out = self.edit(data, dict(Do="transfer", At=1, Indices=[1, 2, 3], From=[0, 120, 240, 120], Area=[60, 200, 120, 60]))
        after = self.items(out)
        self.assertEqual(before[0], after[0])
        for old, new in zip(before[1:], after[1:]):
            a, b = self.box(old), self.box(new)
            self.near(b, [60 + a[0] / 2, 200 + (a[1] - 120) / 2, 60 + a[2] / 2, 200 + (a[3] - 120) / 2])
        self.near(after[3]["Visible"], [70, 250, 30, 10])
        self.assertAlmostEqual(after[2]["LineWidth"], 1)

    def test_letters_that_the_file_draws_itself(self):
        # A Type 3 font: each letter is a program of its own.
        box = core.stream(b"800 0 0 0 700 700 d1 0 0 700 700 re f")
        font = b"<< /Type /Font /Subtype /Type3 /FontBBox [0 0 700 700] /FontMatrix [.001 0 0 .001 0 0] /FirstChar 65 /LastChar 65 /Widths [800] /Encoding << /Differences [65 /A] >> /CharProcs << /A @box >> /Resources << >> >>"
        data = scene(b"BT /D 20 Tf 40 280 Td (AAA) Tj ET\n" + SEAL, dict(box=box, drawn=font), fonts=b"/D @drawn")
        self.assertEqual(self.texts(data), ["AAA"])
        out = self.edit(data, dict(Do="displace", At=1, Indices=[0], Area=[50, 10]))
        self.assertEqual([(x, y) for _, x, y in letters(out)], [(90, 70), (106, 70), (122, 70)])
        self.kept(data, out, [40, 40, 140, 75])
        self.assertEqual(self.texts(self.edit(data, dict(Do="erase", At=1, Indices=[0]))), [])

    def test_undone_and_done_again(self):
        data = scene(LINES + SEAL + RULE)
        steps = [dict(Do="displace", At=1, Indices=[1], Area=[40, 40]), dict(Do="erase", At=1, Indices=[2]), dict(Do="write", At=1, To="New", Area=[20, 250])]
        self.assertEqual(self.edit(data, *steps, *[dict(Do="undo")] * 3), self.edit(data, dict(Do="undo", Fails="InvalidOperationException")))
        self.assertEqual(self.items(self.edit(data, *steps, *[dict(Do="undo")] * 2, *[dict(Do="redo")] * 2)), self.items(self.edit(data, *steps)))


class TestLimits(Content):
    STEPS = [dict(Do="substitute", Text="first", To="last", Most=1), dict(Do="retext", At=1, Text="first", To="last"), dict(Do="format", At=1, Text="first", Look=dict(Bold=True)),
             dict(Do="say", At=1, Index=0, To="Something else"), dict(Do="write", At=1, To="x", Area=[20, 20]), dict(Do="picture", At=1, Image=png(), Area=[20, 20, 10, 10]),
             dict(Do="exchange", At=1, Index=1, Image=png()), dict(Do="trim", At=1, Index=1, Area=[.1, .1, .1, .1]), dict(Do="alt", At=1, Index=1, To="x"),
             dict(Do="erase", At=1, Indices=[0]), dict(Do="displace", At=1, Indices=[0], Area=[5, 5])]

    def test_what_a_program_can_rely_on(self):
        self.source.write_bytes(scene(LINES + BELOW + SEAL + RULE))
        p = subprocess.run([*core.CHECK, "content-contract", self.source], capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual({k for k, v in json.loads(p.stdout).items() if not v}, set())

    def test_who_can_change_a_page(self):
        content = scene(LINES + SEAL)
        for step in self.STEPS:
            with self.subTest(step=step["Do"]):
                # Changing the content of the document is a right of its own (bit 4), reading it another one (bit 5).
                locked = encrypted(4, -1 & ~8, content)
                self.edit(locked, dict(step, Fails="UnauthorizedAccessException"), password="reader")
                self.assertNotEqual(self.items(self.edit(locked, step, password="owner"), password="owner"), self.items(content))
        with self.assertRaisesRegex(AssertionError, "prohibit"):
            self.items(encrypted(4, -1 & ~16, content), password="reader")

    def test_signed_documents_and_dynamic_forms_stay_as_they_are(self):
        OfflineTrust.setUpClass()
        signed = signing.initial(OfflineTrust.author, 3)
        for step in (dict(Do="write", At=1, To="x", Area=[20, 20]), dict(Do="picture", At=1, Image=png(), Area=[20, 20, 10, 10])):
            self.assertEqual(self.edit(signed, dict(step, Fails="UnauthorizedAccessException")), signed)
        dynamic = scene(LINES, dict(xfa=core.stream(b"<xdp:xdp xmlns:xdp='http://ns.adobe.com/xdp/'></xdp:xdp>")), catalog=b"/NeedsRendering true /AcroForm << /Fields [] /XFA @xfa >>")
        self.edit(dynamic, dict(Do="write", At=1, To="x", Area=[20, 20], Fails="NotSupportedException"), Revision=True)


if __name__ == "__main__":
    unittest.main()
