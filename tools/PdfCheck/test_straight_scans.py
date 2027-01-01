"""Scanned pages that lie askew are turned straight, with everything that belongs to them."""
from io import BytesIO
import math
import unittest

import numpy
from PIL import Image, ImageDraw, ImageFont
import pypdf

import test_pdf as core
from test_comment_editing import sheet
from test_content_editing import Content
from test_redaction_editing import letters, photo, picture, saved

WIDE, HIGH, DPI = 240, 340, 200
WORDS = "The quick brown fox jumps over the lazy dog while seven wizards mix a vexing potion of jade and quartz for the king".split()


def typed(seed=1, lines=18):
    """A page of typed text, as it lies straight."""
    size = (WIDE * DPI // 72, HIGH * DPI // 72)
    page = Image.new("L", size, 245)
    draw = ImageDraw.Draw(page)
    font = ImageFont.load_default(22)
    for i in range(lines):
        text = " ".join(WORDS[(i * 7 * seed + k) % len(WORDS)] for k in range(6))
        draw.text((70, 90 + 44 * i), text[:44], 30, font=font)
    return page


def scanned(page, askew, **more):
    """It as a scanner sees it, turned clockwise by some degrees."""
    turned = page.rotate(-askew, Image.Resampling.BICUBIC, fillcolor=235)
    return picture(*turned.size, saved(turned, "JPEG", quality=85), b"/ColorSpace /DeviceGray /BitsPerComponent 8", b"/DCTDecode", **more)


def one(image, content=b"", **options):
    parts = dict(image=image, **options.pop("extra", {}))
    return sheet(content=b"q %d 0 0 %d 0 0 cm /Im Do Q " % (WIDE, HIGH) + content, extra=parts, resources=b"/XObject << /Im @image >>", **options)


class TestStraight(Content):
    def straighten(self, data, **more):
        out = self.edit(data, dict(Do="straighten", **more))
        self.found = {p["Page"]: p["Angle"] for p in self.report[0]["Read"]}
        return out

    def test_angles(self):
        page = typed()
        for askew in (-7.3, -2, -.4, .15, 1.25, 4.8):
            with self.subTest(askew=askew):
                out = self.straighten(one(scanned(page, askew)))
                self.assertEqual(list(self.found), [1])
                self.assertAlmostEqual(self.found[1], -askew, delta=.05)
                self.assertEqual(self.report[0]["Steps"], ["Straighten scans"])
                # The page looks like the paper, apart from its corners and from what turning a picture twice does to it.
                straight = numpy.asarray(page.resize((WIDE, HIGH), Image.Resampling.BOX)).astype(int)
                for before, after in zip(self.pixels(one(scanned(page, askew))), self.pixels(out)):
                    before, after = [numpy.abs(shown[:, :, 0] - straight)[40:-40, 40:-40].mean() for shown in (before, after)]
                    self.assertLess(after, 8)
                    if abs(askew) > 1: self.assertLess(after, before / 2)
                # Nothing is left to be done, and the picture is still the one that was scanned.
                self.edit(out, dict(Do="straighten"))
                self.assertEqual(self.report[0]["Read"], [])
                streams = [next(iter(pypdf.PdfReader(BytesIO(d)).pages[0]["/Resources"]["/XObject"].values())).get_object()._data for d in (one(scanned(page, askew)), out)]
                self.assertEqual(*streams)

    def test_what_stays_as_it_is(self):
        # Straight already, no text, only a photo, more askew than allowed.
        noise = Image.fromarray(numpy.random.default_rng(5).integers(0, 255, (400, 300), numpy.uint8))
        for name, data, more in (("straight", one(scanned(typed(), 0)), {}), ("empty", one(scanned(Image.new("L", (600, 850), 240), 0)), {}), ("noise", one(scanned(noise, 3)), {}),
                                 ("photo", one(picture(120, 120, saved(photo(), "JPEG"), b"/ColorSpace /DeviceRGB /BitsPerComponent 8", b"/DCTDecode")), {}), ("far", one(scanned(typed(), 8)), dict(Turn=3.0))):
            with self.subTest(name):
                self.straighten(data, **more)
                self.assertEqual((self.found, self.report[0]["Steps"]), ({}, []))
        # A page with a text of its own is no scan, unless somebody names it.
        text = b"".join(b"BT /F 8 Tf 20 %d Td (A line of the page itself that says something) Tj ET " % y for y in range(60, 300, 20))
        data = one(scanned(typed(), 2), text)
        self.straighten(data)
        self.assertEqual(self.found, {})
        self.straighten(data, Pages=[1])
        self.assertEqual(list(self.found), [1])
        for wrong in (dict(Pages=[2]), dict(Turn=21.0), dict(Turn=.01)):
            self.edit(data, dict(Do="straighten", Fails="ArgumentOutOfRangeException", **wrong))

    def test_recognized_text_goes_along(self):
        # A word that lies over its letters in the picture, a stamp of the page itself, and a link on the word.
        askew = 3
        a = math.radians(askew)
        x, y = 60 - WIDE / 2, 100 - HIGH / 2
        # Where a place of the paper is in the scan, from the upper left corner.
        px, py = x * math.cos(a) - y * math.sin(a) + WIDE / 2, x * math.sin(a) + y * math.cos(a) + HIGH / 2
        hidden = b"BT /F 8 Tf 3 Tr %g %g %g %g %g %g Tm (hidden words) Tj ET " % (math.cos(a), -math.sin(a), math.sin(a), math.cos(a), px, HIGH - py)
        link = b"<< /Type /Annot /Subtype /Link /Border [0 0 0] /Rect [%g %g %g %g] /A << /S /URI /URI (http://example.org/) >> >>" % (px, HIGH - py - 4, px + 56, HIGH - py + 8)
        data = one(scanned(typed(), askew), hidden + b"BT /F 8 Tf 0 Tr 200 10 Td (7) Tj ET ", extra=dict(link=link), entries=b"/Annots [@link]")
        out = self.straighten(data)
        self.assertAlmostEqual(self.found[1], -askew, delta=.05)
        found = letters(out)
        self.assertEqual("".join(l[0] for l in found), "hidden words7")
        self.assertEqual(found[-1], letters(data)[-1])
        first, last = found[0], found[-2]
        self.assertAlmostEqual(first[1], 60, delta=.3)
        for letter in (first, last):
            self.assertAlmostEqual(letter[2], letters(out)[0][2], delta=.3)
        rect = [float(v) for v in pypdf.PdfReader(BytesIO(out)).pages[0]["/Annots"][0].get_object()["/Rect"]]
        self.assertAlmostEqual(rect[0], 60, delta=6)

    def test_pages_on_their_side_and_turned_pages(self):
        # A page that was scanned lying, and one that says itself how it is to be turned.
        lying = scanned(typed().rotate(90, expand=True).resize((WIDE * DPI // 72, HIGH * DPI // 72)), 1.5)
        self.straighten(one(lying))
        self.assertAlmostEqual(self.found[1], -1.5, delta=.07)
        page = typed()
        turned = page.rotate(-2, Image.Resampling.BICUBIC, fillcolor=235).rotate(90, expand=True)
        image = picture(*turned.size, saved(turned, "JPEG"), b"/ColorSpace /DeviceGray /BitsPerComponent 8", b"/DCTDecode")
        data = sheet(rotation=90, content=b"q %d 0 0 %d 0 0 cm /Im Do Q" % (HIGH, WIDE), extra=dict(image=image), resources=b"/XObject << /Im @image >>")
        out = self.straighten(data)
        self.assertAlmostEqual(self.found[1], -2, delta=.05)
        straight = numpy.asarray(page.resize((WIDE, HIGH), Image.Resampling.BOX)).astype(int)
        for shown in self.pixels(out):
            self.assertLess(numpy.abs(shown[:, :, 0] - straight)[40:-40, 40:-40].mean(), 8)

    def test_several_pages_are_one_step(self):
        data = self.edit(one(scanned(typed(), 2)), dict(Do="duplicate", Pages=[1], At=2), dict(Do="duplicate", Pages=[1], At=3))
        out = self.edit(data, dict(Do="straighten"), dict(Do="undo"), dict(Do="redo"))
        self.assertEqual([p["Page"] for p in self.report[0]["Read"]], [1, 2, 3])
        self.assertEqual(self.report[0]["Steps"], ["Straighten scans"])
        self.assertEqual(len(pypdf.PdfReader(BytesIO(out)).pages), 3)


if __name__ == "__main__":
    unittest.main()
