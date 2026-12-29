"""Text in pictures: which pages need it, what a recognizer gets to see, and the invisible text that the pages have afterwards."""
from io import BytesIO
import json
from pathlib import Path
import shutil
import subprocess
import unittest

import numpy
from PIL import Image, ImageFilter
import pymupdf
import pypdf

import test_pdf as core
from test_access_rights import encrypted
from test_content_editing import Content, TEXT, elements, scene, tagged
from test_redaction_editing import letters, picture, program, saved
import test_signature_changes as signing
from test_timestamp_policy import OfflineTrust

W, H = 240, 340
# Two pixels for a point, with a pattern that has no two parts that look the same.
SHADES = (numpy.add.outer(numpy.arange(2 * H) * 45 // H, numpy.arange(2 * W) * 35 // W) + 60).astype(numpy.uint8)
WHOLE = b"q 240 0 0 340 0 0 cm /Im Do Q\n"
HELLO = [dict(Text="Größe", Area=[40, 50, 82, 62]), dict(Text="und", Area=[88, 50, 108, 62], Confidence=.5), dict(Text="Straße", Area=[113, 50, 160, 62])]
NEXT = [dict(Text="in", Area=[40, 64, 50, 76]), dict(Text="Köln.", Area=[56, 64, 90, 76])]


def gray(pixels, extra=b""):
    return picture(pixels.shape[1], pixels.shape[0], pixels.tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8 " + extra)


def upright(rotation, unit=1, box=(0, 0, W, H)):
    """What turns the content of a page so that it stands upright when the page is shown, and the page for it."""
    x, y, w, h = box
    turn = {0: (1, 0, 0, 1, x, y), 90: (0, 1, -1, 0, x + h / unit, y), 180: (-1, 0, 0, -1, x + w / unit, y + h / unit), 270: (0, -1, 1, 0, x, y + w / unit)}[rotation]
    return b"%g %g %g %g %g %g cm %g 0 0 %g 0 0 cm\n" % (*turn, 1 / unit, 1 / unit), dict(rotation=rotation, unit=unit, box=box)


def scan(content=WHOLE, pixels=SHADES, more=None, **options):
    return scene(content, dict(image=gray(pixels), **(more or {})), **options)


def words(data, page=1):
    """The words that MuPDF reads and where they are on the page as it is shown."""
    with pymupdf.open(stream=data) as file:
        text = pymupdf.TextPage(file[page - 1].get_displaylist(annots=0).get_textpage(0)).extractWORDS()
    return [(w[4], w[:4]) for w in text]


def stands(data, page=1):
    """How far below the upper edge of the page the line of each word is, letter by letter."""
    return [y for letter, _, y in letters(data, page - 1) if letter != " "]


class Reading(Content):
    def scans(self, data):
        return json.loads(self.listed("scans", data))

    def read(self, data, *lines, **more):
        """The page after a recognizer has said these lines."""
        return self.edit(data, dict(Do="recognize", Lines=[list(line) for line in lines], **more))

    def seen(self, data, page=1, *options):
        """The picture that a recognizer gets, and what else it is told."""
        self.source.write_bytes(data)
        out = self.out / "seen.png"
        told = subprocess.run([*core.CHECK, "scan", self.source, str(page), out, *map(str, options)], capture_output=True, timeout=60, check=True).stdout
        with Image.open(out) as image:
            return numpy.asarray(image.convert("RGB")).astype(int), json.loads(told)

    def same(self, before, after, page=1):
        """The page looks the same to the last pixel."""
        for old, new in zip(self.pixels(before, page), self.pixels(after, page)):
            self.assertTrue((old == new).all())


class TestScans(Reading):
    def test_pages_that_are_pictures_are_found(self):
        half = b"q 240 0 0 %d 0 0 cm /Im Do Q\n"
        said = b"BT /T 10 Tf %d Tr 20 %d Td (%s) Tj ET\n"
        for name, content, found in (
                ("a page", WHOLE, True), ("several strips", b"q 240 0 0 170 0 0 cm /Im Do Q q 240 0 0 170 0 170 cm /Im Do Q", True),
                ("most of it", half % 180, True), ("less than half", half % 160, False),
                ("a stamp", WHOLE + said % (0, 200, b"PAID 12 May 2026"), True), ("a page number", WHOLE + said % (0, 10, b"This is the page number 17 of 20 pages"), True),
                ("an ornament", WHOLE + b"/Artifact BMC " + said % (0, 200, b"The name of the company and its address") + b"EMC", True),
                ("a page with text", WHOLE + said % (0, 200, b"This page has text of its own on a picture"), False),
                ("text that was recognized", WHOLE + said % (3, 200, b"known"), False), ("text below the picture", said % (0, 200, b"known") + WHOLE, False),
                ("nothing but text", said % (0, 200, b"Text"), False), ("beyond the page", b"q 240 0 0 340 300 0 cm /Im Do Q", False)):
            with self.subTest(name):
                self.assertEqual(self.scans(scan(content)), [1] if found else [])

    def test_a_layer_that_is_off_shows_nothing(self):
        options = dict(more=dict(layer=b"<< /Type /OCG /Name (Scan) >>"), resources=b"/Properties << /L @layer >>")
        for state, found in ((b"", [1]), (b"/OFF [@layer]", [])):
            self.assertEqual(self.scans(scan(b"/OC /L BDC " + WHOLE + b" EMC", catalog=b"/OCProperties << /OCGs [@layer] /D << %s >> >>" % state, **options)), found)


class TestPicture(Reading):
    def test_a_scan_comes_as_it_is(self):
        for rotation in (0, 90, 180, 270):
            with self.subTest(rotation=rotation):
                turn, options = upright(rotation)
                got, told = self.seen(scan(turn + WHOLE, catalog=b"/Lang (de)", **options))
                self.assertEqual(told, dict(Width=480, Height=680, Resolution=144, Languages=["de"]))
                self.assertLessEqual(numpy.abs(got - SHADES[..., None]).max(), 1)

    def test_only_what_is_on_the_page(self):
        # A picture that is cut off, and a page that shows a part of its content in a larger unit.
        got, told = self.seen(scan(b"q 100 100 60 40 re W n " + WHOLE + b"Q"))
        want = numpy.full_like(SHADES, 255).astype(int)
        want[400:480, 200:320] = SHADES[400:480, 200:320]
        self.assertLessEqual(numpy.abs(got - want[..., None]).max(), 1)
        got, told = self.seen(scan(b"q 240 0 0 340 -60 -85 cm /Im Do Q", unit=2, box=(0, 0, W, H)))
        self.assertEqual((told["Width"], told["Height"], told["Resolution"]), (240, 340, 72))
        self.assertLessEqual(numpy.abs(got - SHADES[170:510, 120:360, None]).max(), 2)

    def test_paper_and_letters_can_be_two_pictures(self):
        # A coarse picture of the paper below a fine one of the letters, which has a color and can be seen through.
        paper = numpy.full((34, 24), 230, numpy.uint8)
        letters = numpy.zeros((680, 480), numpy.uint8)
        letters[100:140, 60:200] = 1
        mask = numpy.packbits(1 - letters, axis=1).tobytes()
        more = dict(letters=picture(480, 680, mask, b"/ImageMask true /BitsPerComponent 1"), soft=gray(letters * 128),
                    ink=picture(1, 1, b"\0\0\0", b"/ColorSpace /DeviceRGB /BitsPerComponent 8 /SMask @soft"))
        for name, color in ((b"/Letters", (0, 0, 153)), (b"/Ink", (115, 115, 115))):
            with self.subTest(name):
                got, told = self.seen(scan(WHOLE + b"0 0 .6 rg q 240 0 0 340 0 0 cm %s Do Q" % name, paper, more, forms=b"/Letters @letters /Ink @ink"))
                self.assertEqual((told["Width"], told["Height"]), (480, 680))
                want = numpy.full((680, 480, 3), 230)
                want[100:140, 60:200] = color
                self.assertLessEqual(numpy.abs(got - want)[numpy.r_[0:98, 102:138, 142:680]][:, numpy.r_[0:58, 62:198, 202:480]].max(), 1)

    def test_a_resolution_can_be_wanted(self):
        for resolution, size in ((72, (240, 340)), (36, (120, 170)), (300, (1000, 1417))):
            got, told = self.seen(scan(), 1, resolution)
            self.assertEqual((told["Width"], told["Height"], told["Resolution"]), (*size, resolution))
            want = numpy.asarray(Image.fromarray(SHADES).resize(size, Image.BOX if resolution < 144 else Image.BILINEAR)).astype(int)
            self.assertLessEqual(numpy.abs(got - want[..., None]).max(), 2)

    def test_a_page_can_be_drawn(self):
        # Letters that are not there as a picture are only in the second one.
        data = scan(WHOLE + b"0 g BT /T 40 Tf 20 200 Td (Text) Tj ET")
        plain, _ = self.seen(data)
        drawn, told = self.seen(data, 1, 144, "--drawn")
        self.assertEqual((told["Width"], told["Height"]), (480, 680))
        self.assertGreater(plain[200:300].min(), 60)
        self.assertEqual(drawn[200:300].min(), 0)


class TestText(Reading):
    def test_the_text_lies_over_its_picture(self):
        for rotation, unit, box in ((0, 1, (0, 0, W, H)), (90, 1, (0, 0, W, H)), (180, 2, (5, -5, W, H)), (270, 1.5, (0, 0, W, H))):
            with self.subTest(rotation=rotation, unit=unit):
                turn, options = upright(rotation, unit, box)
                data = scan(turn + WHOLE, **options)
                out = self.read(data, HELLO, NEXT)
                self.same(data, out)
                # What it has said comes back as it stands on the page now.
                (page,), (seen,) = self.report[0]["Read"]["Pages"], self.report[0]["Read"]["Seen"]
                self.assertEqual((page["Page"], [line["Text"] for line in page["Lines"]]), (1, ["Größe und Straße", "in Köln."]))
                self.assertEqual([w["Confidence"] for w in page["Lines"][0]["Words"]], [1, .5, 1])
                self.near(page["Lines"][0]["Words"][1]["Area"], [88, 50, 108, 50, 88, 62, 108, 62])
                self.assertEqual((seen["Width"], seen["Languages"]), (480, []))
                # Both libraries read it, and MuPDF finds the words where they are.
                got = words(out)
                self.assertEqual([w for w, _ in got], ["Größe", "und", "Straße", "in", "Köln."])
                for (_, area), word in zip(got, HELLO + NEXT):
                    self.near([area[0], area[2]], [word["Area"][0], word["Area"][2]], .1)
                    self.assertTrue(word["Area"][1] - 1 < area[1] and area[3] < word["Area"][3] + 1, (area, word))
                self.assertEqual(pypdf.PdfReader(BytesIO(out)).pages[0].extract_text().split(), ["Größe", "und", "Straße", "in", "Köln."])
                (text,) = [i for i in self.items(out) if i["Kind"] == "text"]
                self.assertEqual((text["Text"], text["Hidden"]), ("Größe und Straße in Köln.", "RecognizedText"))
                self.near(text["Lines"][0], [40, 50, 160, 50, 40, 62, 160, 62])
                self.assertEqual(self.scans(out), [])

    def test_text_can_be_turned(self):
        # Along a line that goes up by a slope of one in ten, and one that goes down the page.
        line = [dict(Text="ein", Area=[20, 200, 49.85, 197.015, 21.194, 211.94, 51.044, 208.955]), dict(Text="Satz", Area=[55, 196.5, 94.8, 192.52, 56.194, 208.44, 95.994, 204.46])]
        down = [dict(Text="tief", Area=[200, 50, 200, 80, 188, 50, 188, 80]), dict(Text="unten", Area=[200, 86, 200, 126, 188, 86, 188, 126])]
        out = self.read(scan(), line, down)
        self.assertEqual([w for w, _ in words(out)], ["ein", "Satz", "tief", "unten"])
        first, second = [i for i in self.items(out) if i["Kind"] == "text"]
        self.near(first["Lines"][0], [20, 200, 94.8, 192.52, 21.194, 211.94, 95.994, 204.46], .2)
        self.near(second["Lines"][0], [200, 50, 200, 126, 188, 50, 188, 126])

    def test_all_letters_of_the_world(self):
        # The words of the third line come in the order of reading, and each of them has its place.
        lines = [[dict(Text="Zażółć", Area=[20, 20, 60, 32]), dict(Text="gęślą", Area=[66, 20, 95, 32]), dict(Text="jaźń", Area=[100, 20, 122, 32])],
                 [dict(Text="Съешь", Area=[20, 40, 60, 52]), dict(Text="人人生而自由", Area=[70, 40, 142, 52]), dict(Text="Ωμέγα", Area=[150, 40, 185, 52])],
                 [dict(Text="x²", Area=[20, 80, 30, 92]), dict(Text="🙂👍🏽", Area=[40, 80, 64, 92])], [dict(Text="שלום", Area=[90, 60, 120, 72]), dict(Text="עולם", Area=[50, 60, 84, 72])]]
        out = self.read(scan(), *lines)
        self.assertEqual(sorted(w for w, _ in words(out)), sorted(w["Text"] for line in lines for w in line))
        for word, area in words(out):
            (want,) = [w["Area"] for line in lines for w in line if w["Text"] == word]
            self.near([area[0], area[2]], [want[0], want[2]], .1)
        self.assertEqual(self.edit(out, dict(Do="recognized", At=1)), self.edit(out, dict(Do="recognized", At=1)))

    def test_what_the_page_says_itself_is_not_said_twice(self):
        # Letters of the page are drawn over the first word that has been read.
        data = scan(WHOLE + b"BT /T 12 Tf 41 280.5 Td (Stamp) Tj ET")
        out = self.read(data, HELLO)
        self.assertEqual([w for w, _ in words(out)], ["Stamp", "und", "Straße"])

    def test_text_is_read_again_only_if_somebody_wants_it(self):
        first = self.read(scan(), HELLO)
        other = [dict(Text="Neu", Area=[40, 50, 70, 62])]
        for step in (dict(Lines=[other]), dict(Lines=[other], Pages=[1])):
            self.edit(first, dict(Do="recognize", **step))
            self.assertEqual((self.report[0]["Read"]["Pages"], self.report[0]["Steps"]), ([], []))
        for step in (dict(), dict(Pages=[1])):
            out = self.edit(first, dict(Do="recognize", Lines=[other], Recognition=dict(Again=True), **step))
            self.assertEqual([w for w, _ in words(out)], ["Neu"])
            self.same(first, out)
            self.assertNotIn("Straße", " ".join(self.texts(out)))

    def test_text_can_be_corrected_and_taken_away(self):
        data = scan()
        first = self.read(data, HELLO, NEXT)
        better = [HELLO[0], dict(HELLO[1], Text="&"), HELLO[2]]
        out = self.edit(first, dict(Do="recognized", At=1, Lines=[better]))
        self.assertEqual([w for w, _ in words(out)], ["Größe", "&", "Straße"])
        self.assertEqual(self.report[0]["Steps"], ["Change recognized text"])
        gone = self.edit(out, dict(Do="recognized", At=1))
        self.assertEqual((words(gone), program(gone, 0).split()), ([], program(data, 0).split()))
        self.assertNotIn(b"RecognizedText", gone)
        self.edit(data, dict(Do="recognized", At=1))
        self.assertEqual(self.report[0]["Steps"], [])

    def test_a_step_can_be_taken_back(self):
        data = scan()
        out = self.edit(data, dict(Do="recognize", Lines=[HELLO]), dict(Do="undo"))
        self.assertEqual((words(out), self.report[1]["UndoneSteps"]), ([], ["Recognize text"]))
        out = self.edit(data, dict(Do="recognize", Lines=[HELLO]), dict(Do="undo"), dict(Do="redo"))
        self.assertEqual(len(words(out)), 3)

    def test_paragraphs_get_tags(self):
        short = [dict(Text="Ende.", Area=[40, 78, 70, 90])]
        heading = [dict(Text="Kapitel", Area=[40, 100, 120, 124])]
        data = tagged(b"/Figure <</MCID 0>> BDC " + WHOLE + b"EMC", (b"Figure", b"/Alt (A page)", [0]), more=dict(image=gray(SHADES)))
        long = [dict(NEXT[0], Area=[40, 64, 60, 76]), dict(NEXT[1], Area=[66, 64, 158, 76])]
        out = self.read(data, HELLO, long, short, heading, short)
        found = elements(out)
        self.assertEqual([(role, contents) for role, _, contents in found], [("Figure", [0]), ("P", [1]), ("P", [2]), ("P", [3])])
        self.assertEqual(program(out, 0).count("/P <</MCID"), 3)
        self.assertEqual(self.findings(out), self.findings(data))
        # Without the text there are no tags for it either.
        self.assertEqual([role for role, *_ in elements(self.edit(out, dict(Do="recognized", At=1)))], ["Figure"])

    def test_what_is_hidden_can_be_found_and_blacked_out(self):
        first = self.read(scan(), HELLO, NEXT)
        self.edit(first, dict(Do="hidden", Which="RecognizedText"))
        self.assertEqual([h["Kind"] for h in self.report[0]["Hidden"]], ["RecognizedText"])
        self.assertEqual(words(self.edit(first, dict(Do="unhide", Which="RecognizedText"))), [])
        # The word goes, and so do the pixels below it.
        out = self.edit(first, dict(Do="redact", Text="Straße", Most=1))
        self.assertEqual([w for w, _ in words(out)], ["Größe", "und", "in", "Köln."])
        pixels, _ = self.seen(out)
        self.assertEqual((pixels[104:120, 230:316].min(), pixels[104:120, 80:160].max()), (255, SHADES[104:120, 80:160].max()))

    def test_several_pages_are_one_step(self):
        book = pymupdf.open()
        for content in (WHOLE, b"BT /T 10 Tf 20 200 Td (This page has got enough text of its own already) Tj ET", WHOLE):
            with pymupdf.open(stream=scan(content)) as page:
                book.insert_pdf(page)
        out = self.read(book.tobytes(), HELLO)
        self.assertEqual(([p["Page"] for p in self.report[0]["Read"]["Pages"]], self.report[0]["Steps"]), ([1, 3], ["Recognize text"]))
        self.assertEqual([len(words(out, page)) for page in (1, 2, 3)], [3, 10, 3])
        # They share the font.
        with pymupdf.open(stream=out) as file:
            self.assertEqual({f[0] for f in file.get_page_fonts(0) if "RecognizedText" in f[3]}, {f[0] for f in file.get_page_fonts(2) if "RecognizedText" in f[3]})

    def test_nothing_changes_without_text(self):
        for lines in ([], [[]], [[dict(Text=" ", Area=[10, 10, 20, 20])]]):
            data = scan()
            self.edit(data, dict(Do="recognize", Lines=lines))
            self.assertEqual(self.report[0]["Steps"], [])

    def test_some_documents_stay_as_they_are(self):
        step = dict(Do="recognize", Pages=[1], Lines=[HELLO])
        self.edit(encrypted(5, -20 & ~8, scan()), dict(step, Fails="UnauthorizedAccessException"), password="reader")
        OfflineTrust.setUpClass()
        self.edit(signing.initial(OfflineTrust.author, 3), dict(step, Fails="UnauthorizedAccessException"))
        for wrong in (dict(Do="recognized", At=2, Lines=[HELLO], Fails="ArgumentOutOfRangeException"), dict(Do="recognized", At=1, Lines=[[dict(Text="x", Area=[10, 10, 10, 20])]], Fails="ArgumentException"),
                      dict(Do="recognize", Pages=[3], Lines=[], Fails="ArgumentOutOfRangeException"), dict(Do="recognize", Recognition=dict(Resolution=-1), Lines=[], Fails="ArgumentOutOfRangeException")):
            self.edit(scan(), wrong)


GERMAN = ["Die Texterkennung liest Seiten, die nur aus", "einem Bild bestehen. Größere Übersichten", "entstehen aus vielen kleinen Schritten,", "und Maße wie 12,5 m² gehören dazu.", "Preis: 1.234,56 € (inkl. 19 % MwSt.)"]
ENGLISH = ["Recognition reads pages that consist of", "nothing but a picture. Every word ends up", "exactly where it has been printed on the", "paper, e.g. info@example.com or 42 %."]


class TestRecognizer(Reading):
    """The recognizer that comes with the library."""

    def printed(self, lines, size=10, dpi=300, turn=0, rough=False, font="Helvetica"):
        """A page with a text, and another one that is nothing but a picture of it."""
        code = str.maketrans({"(": "\\(", ")": "\\)", "@": "\\100"})
        content = b"BT /T %g Tf %g TL 20 310 Td " % (size, 1.4 * size) + b" ".join(b"(" + line.translate(code).encode("cp1252") + b") Tj T*" for line in lines) + b" ET"
        page = scene(content, dict(text=TEXT.replace(b"Helvetica", font.encode())))
        with pymupdf.open(stream=page) as file:
            drawn = file[0].get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY, alpha=False)
            image = Image.frombytes("L", (drawn.width, drawn.height), drawn.samples)
        if turn:
            image = image.rotate(turn, expand=True, fillcolor=255, resample=Image.BICUBIC)
        if rough:
            noise = numpy.random.default_rng(1).normal(0, 12, (image.height, image.width))
            image = Image.fromarray(numpy.clip(numpy.asarray(image.filter(ImageFilter.GaussianBlur(1.2))) * .7 + 45 + noise, 0, 255).astype(numpy.uint8))
        width, height = image.width * 72 / dpi, image.height * 72 / dpi
        code = picture(image.width, image.height, saved(image, "JPEG", quality=60 if rough else 85), b"/ColorSpace /DeviceGray /BitsPerComponent 8", b"/DCTDecode")
        return page, scene(b"q %g 0 0 %g 0 0 cm /Im Do Q" % (width, height), dict(image=code), box=(0, 0, width, height))

    def recognized(self, data, *languages):
        out = self.edit(data, dict(Do="recognize", Recognition=dict(Languages=languages)))
        self.same(data, out)
        return out

    def right(self, lines, out, most=0):
        """How many letters are wrong, apart from quotation marks and spaces."""
        want, got = "".join(lines).replace(" ", ""), "".join(w for w, _ in words(out))
        before = list(range(len(got) + 1))
        for i, a in enumerate(want):
            row = [i + 1]
            for j, b in enumerate(got):
                row.append(min(before[j + 1] + 1, row[j] + 1, before[j] + (a != b)))
            before = row
        self.assertLessEqual(before[-1], most, got)

    def test_it_reads_a_page(self):
        for name, lines, options in (("German", GERMAN, {}), ("English", ENGLISH, dict(font="Times-Roman")), ("coarse", GERMAN, dict(dpi=150)), ("rough", ENGLISH, dict(rough=True)), ("bold", GERMAN, dict(font="Helvetica-Bold")),
                                     ("small", GERMAN, dict(size=5)), ("large", ["Größe 12"], dict(size=40))):
            with self.subTest(name):
                page, picture = self.printed(lines, **options)
                out = self.recognized(picture, "de", "en")
                self.right(lines, out, 1 if name == "rough" else 0)
                # Each word is where the page has it, apart from the room around its ink, and so is the line it stands on.
                want, size = words(page), options.get("size", 10)
                got = words(out)
                self.assertEqual(len(got), len(want))
                for (_, a), (_, b) in zip(got, want):
                    self.near([a[0], a[2]], [b[0], b[2]], .12 * size)
                self.near(stands(out), stands(page), .04 * size)

    def test_a_page_can_lie_in_any_direction(self):
        for turn in (90, 180, 270, 3, -5, 183):
            with self.subTest(turn=turn):
                out = self.recognized(self.printed(GERMAN, turn=turn)[1], "de")
                self.right(GERMAN, out)

    def test_columns_are_read_one_after_the_other(self):
        columns = b"".join(b"BT /T 8 Tf 11 TL %d 300 Td " % x + b" ".join(b"(%s) Tj T*" % line for line in lines) + b" ET\n" for x, lines in (
            (15, [b"The first column has a few", b"lines of its own, and they", b"are read before the other", b"column begins."]), (130, [b"Then the second one follows", b"with as many lines, which", b"stand beside those of the", b"first column."])))
        with pymupdf.open(stream=scene(b"BT /T 14 Tf 15 320 Td (A title for both of them) Tj ET\n" + columns)) as file:
            drawn = file[0].get_pixmap(dpi=300, colorspace=pymupdf.csGRAY, alpha=False)
        out = self.recognized(scan(pixels=numpy.frombuffer(drawn.samples, numpy.uint8).reshape(drawn.height, drawn.width)))
        self.assertEqual(" ".join(w for w, _ in words(out)), "A title for both of them The first column has a few lines of its own, and they are read before the other column begins. "
                         "Then the second one follows with as many lines, which stand beside those of the first column.")

    def test_other_networks_can_be_opened(self):
        # This is the one that is there, but it calls some letters by other names. It sees them from left to right, although they are
        # read from right to left.
        models, folder = Path(__file__).parents[2] / "src/FreeSlate.Ocr/Models", self.out / "network"
        folder.mkdir()
        shutil.copy(models / "latin.onnx", folder / "inference.onnx")
        names = str.maketrans("abcd", "אבגד")
        letters = (models / "latin.txt").read_text(encoding="utf-8").split("\n")
        listed = "".join("  - %s\n" % (c.translate(names) if c.isalpha() else "'%s'" % c.replace("'", "''")) for c in letters)
        (folder / "inference.yml").write_text("Global:\n  model_name: other\nPostProcess:\n  name: CTCLabelDecode\n  character_dict:\n" + listed, encoding="utf-8")
        out = self.edit(self.printed(["abc cab 125 (da)", "No other names", "THE 'QUOTED' WORD #7"], size=14)[1], dict(Do="recognize", File=str(folder)))
        want = ["(אד) 125 באג גבא", "No other nאmes", "THE 'QUOTED' WORD #7"]
        self.assertEqual([line["Text"] for line in self.report[0]["Read"]["Pages"][0]["Lines"]], want)
        self.assertEqual(" ".join(text for text in self.texts(out)), " ".join(want))
        # Files that are none.
        network = (models / "latin.onnx").read_bytes()
        for i, wrong in enumerate((b"", b"no network at all", network[:len(network) // 2])):
            other = self.out / f"wrong{i}"
            shutil.copytree(folder, other)
            (other / "inference.onnx").write_bytes(wrong)
            self.edit(scan(), dict(Do="recognize", Pages=[1], File=str(other), Fails="InvalidDataException"))

    def test_letters_that_are_drawings(self):
        with pymupdf.open(stream=scene(b"BT /T 14 Tf 20 200 Td (Outlines) Tj ET")) as file:
            shapes = pymupdf.open(stream=pymupdf.open(stream=file[0].get_svg_image(text_as_path=True).encode(), filetype="svg").convert_to_pdf()).tobytes()
        self.assertEqual(words(shapes), [])
        out = self.edit(shapes, dict(Do="recognize", Pages=[1], By=1))
        self.assertEqual([w for w, _ in words(out)], ["Outlines"])

    def test_a_picture_without_text_stays_one(self):
        noise = numpy.random.default_rng(2).normal(128, 30, (680, 480)).clip(0, 255).astype(numpy.uint8)
        for pixels in (SHADES, noise, numpy.full((680, 480), 255, numpy.uint8), numpy.zeros((1, 1), numpy.uint8)):
            self.edit(scan(pixels=pixels), dict(Do="recognize", Pages=[1]))
            self.assertEqual(self.report[0]["Steps"], [])


if __name__ == "__main__":
    unittest.main()
