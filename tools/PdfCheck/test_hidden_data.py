"""What a document holds and its pages do not show: found, taken out for good, and every page as it was."""
from io import BytesIO
import unittest

import numpy
from PIL import Image
import pymupdf
import pypdf

import test_pdf as core
from atlas import Facts, atlas
from test_access_rights import encrypted
from test_comment_editing import kinds, sheet
from test_flattening import LOOK
from test_page_editing import KNOWN
from test_redaction_editing import SHOWN, Redacting, letters, photo, picture, pictured, program, resourced, saved, strings
import test_signature_changes as signing
from test_signature_writing import ProviderFixtures

TEXT = b"BT /F 10 Tf 20 100 Td (Page) Tj ET "
ALL = ("Metadata", "Attachments", "Comments", "Scripts", "HiddenText", "RecognizedText", "CoveredContent", "HiddenLayers", "CroppedContent", "HiddenFields", "PrivateData", "Leftovers")
XMP = b'<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"/></x:xmpmeta><?xpacket end="r"?>'


def layer(name, more=b""):
    return b"<< /Type /OCG /Name (%s) %s >>" % (name, more)


class Hiding(Redacting):
    def seen(self, data, usage, page=1):
        """The page on the screen or on paper as both libraries draw it."""
        self.source.write_bytes(data)
        p = core.probe("render", self.source, self.out, "144", str(page), "--usage", usage, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        with Image.open(self.out / f"page-{page}.png") as image, pymupdf.open(stream=data) as file:
            m = pymupdf.mupdf
            shown = m.pdf_load_page(m.pdf_document_from_fz_document(file.this), page - 1)
            p = pymupdf.Pixmap("raw", m.pdf_new_pixmap_from_page_with_usage(shown, m.fz_scale(2, 2), m.FzColorspace(m.FzColorspace.Fixed_RGB), 0, usage, m.FZ_CROP_BOX))
            return numpy.asarray(image.convert("RGB")).astype(int), numpy.frombuffer(p.samples, numpy.uint8).reshape(p.height, p.width, 3).astype(int)

    def unhide(self, data, *which, look=True, tolerance=0, pages=(1,), steps=(), but=(), **more):
        """The file without hidden data. What has gone is in the items, and the pages look as they did."""
        kinds = which or [k for k in ALL if k not in but]
        out = self.edit(data, *steps, dict(Do="unhide", Which=", ".join(kinds)), **more)
        self.items = [(h["Kind"], h["Page"], h["Text"]) for h in self.report[-1]["Hidden"]]
        self.areas = [h["Area"] and [h["Area"][i] for i in (0, 1, 6, 7)] for h in self.report[-1]["Hidden"]]
        for page in pages if look else ():
            for usage in ("View", "Print") if b"/OCG" in data or b"/Annots" in data else ("View",):
                for before, after in zip(self.seen(data, usage, page), self.seen(out, usage, page)):
                    self.assertEqual(before.shape, after.shape)
                    self.assertLessEqual(numpy.abs(before - after).max(), tolerance, (page, usage))
        return out

    def found(self, data, *which):
        """What would go, by kind, without a change."""
        self.edit(data, dict(Do="hidden", Which=", ".join(which) or "All"))
        self.assertEqual(self.report[0]["Steps"], [])
        return [(h["Kind"], h["Page"], h["Text"]) for h in self.report[0]["Hidden"]]


class TestHiddenText(Hiding):
    def test_text_without_a_color(self):
        clear = dict(clear=b"<< /ca 0 >>")
        data = resourced(b"/ExtGState << /G @clear >>", TEXT + b"BT /F 10 Tf 3 Tr 20 200 Td (Nobody sees this) Tj 0 Tr 1 g 0 -20 Td (White words) Tj 0 g 0 -20 Td (Black words) Tj ET "
                         b"q /G gs BT /F 10 Tf 20 140 Td (Clear words) Tj ET Q", clear)
        out = self.unhide(data)
        self.assertEqual(self.items, [("HiddenText", 1, t) for t in ("Nobody sees this", "White words", "Clear words")])
        self.assertEqual(self.areas[0], [20, 132, 116, 142])
        self.gone(out, b"Nobody", b"White", b"Clear")
        self.assertEqual(letters(out), [l for l in letters(data) if l[2] in (240, 180)])
        self.assertEqual(self.found(out), [])

    def test_text_in_the_color_of_its_ground(self):
        data = sheet(content=b"0.8 0.1 0.1 rg 10 90 100 30 re f 0.8 0.1 0.1 rg BT /F 10 Tf 20 100 Td (Red on red) Tj ET 1 g BT /F 10 Tf 60 95 Td (White on red and paper) Tj ET "
                     b"0 g 10 200 100 30 re f 0 0 1 RG 2 Tr BT /F 10 Tf 20 210 Td (Outlined) Tj ET")
        out = self.unhide(data)
        # The letters that stand on the paper cannot be read, the others can.
        self.assertEqual(self.items, [("HiddenText", 1, "Red on red"), ("HiddenText", 1, "red and paper")])
        self.assertEqual("".join(c for c, _, _ in letters(out)), "White on Outlined")
        self.gone(out, b"Red on", b"paper")

    def test_text_under_something(self):
        parts = dict(image=picture(2, 2, bytes(12), b"/ColorSpace /DeviceRGB /BitsPerComponent 8"), veiled=picture(2, 2, bytes(12), b"/ColorSpace /DeviceRGB /BitsPerComponent 8 /SMask @mask"),
                     mask=picture(2, 2, bytes([0, 255, 255, 255]), b"/ColorSpace /DeviceGray /BitsPerComponent 8"), half=b"<< /ca .5 >>")
        names = b"/XObject << /Im @image /V @veiled >> /ExtGState << /H @half >>"
        line = b"BT /F 10 Tf 20 %d Td (%s) Tj ET "
        content = b"".join(line % (y, t) for y, t in ((300, b"Under a surface"), (270, b"Under a picture"), (240, b"Under a veil"), (210, b"Under a mask"), (180, b"Under half of it"), (150, b"Beside it"))) + (
            b"1 0 0 rg 15 295 100 15 re f q 100 0 0 15 15 265 cm /Im Do Q q /H gs 15 235 100 15 re f Q q 100 0 0 15 15 205 cm /V Do Q 15 175 47 15 re f 15 130 100 15 re f")
        out = self.unhide(resourced(names, content, parts))
        self.assertEqual(self.items, [("HiddenText", 1, t) for t in ("Under a surface", "Under a picture", "Under h")])
        self.assertEqual("".join(c for c, _, _ in letters(out)), "Under a veilUnder a maskalf of itBeside it")
        self.assertEqual([l for l in letters(out) if l[2] == 160][0], ("a", 62, 160))

    def test_what_covers_can_be_in_pieces(self):
        # Two surfaces together, but not two with a gap, or one that is a triangle.
        data = sheet(content=b"BT /F 10 Tf 20 300 Td (Two together) Tj 0 -30 Td (Two with a gap) Tj 0 -30 Td (A triangle) Tj ET 0 0 1 rg 15 295 50 15 re f 65 295 60 15 re f 15 265 40 15 re f 57 265 60 15 re f 15 235 m 90 235 l 15 255 l f")
        out = self.unhide(data)
        self.assertEqual(self.items, [("HiddenText", 1, t) for t in ("Two together", "Two w h a gap", "A tr")])
        self.assertEqual("".join(c for c, _, _ in letters(out)), "itiangle")

    def test_text_beyond_the_page(self):
        data = sheet(box=(0, 0, 240, 340), entries=b"/CropBox [20 20 200 300]", content=TEXT + b"BT /F 10 Tf 0 305 Td (Beyond the crop box) Tj 170 -200 Td (At the edge) Tj ET q 20 50 30 20 re W n BT /F 10 Tf 20 55 Td (Clipped away) Tj ET Q")
        out = self.unhide(data)
        self.assertEqual(self.items, [("CroppedContent", 1, t) for t in ("Beyond the crop box", "e edge", "ed away")])
        self.assertEqual("".join(c for c, _, _ in letters(out)), "PageAt thClipp")
        self.assertEqual(Facts(out).reader.pages[0]["/MediaBox"], [20, 20, 200, 300])
        back = self.edit(data, dict(Do="unhide"), dict(Do="undo"))
        self.assertEqual((letters(back), Facts(back).reader.pages[0]["/MediaBox"]), (letters(data), [0, 0, 240, 340]))

    def test_turned_pages(self):
        for rotation, at in ((90, (100, 20)), (180, (220, 100)), (270, (240, 220))):
            with self.subTest(rotation=rotation):
                turn = {90: b"0 1 -1 0", 180: b"-1 0 0 -1", 270: b"0 -1 1 0"}[rotation]
                data = sheet(rotation, content=b"q %s %d %d cm BT 3 Tr /F 10 Tf (Not to be seen) Tj 0 Tr 0 -20 Td (Seen) Tj ET Q" % (turn, *at))
                self.unhide(data)
                self.assertEqual(self.items, [("HiddenText", 1, "Not to be seen")])
                self.assertEqual(self.areas, [[20, 92, 104, 102]])

    def test_recognized_text_can_stay(self):
        scan = b"q 240 0 0 340 0 0 cm /Im Do Q "
        image = picture(120, 120, numpy.asarray(photo("L")).tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        for hidden in (b"%s BT 3 Tr /F 10 Tf 20 300 Td (First line) Tj 0 -20 Td (of two) Tj ET", b"BT /F 10 Tf 20 300 Td (First line) Tj 0 -20 Td (of two) Tj ET %s"):
            data = pictured(image, hidden % scan)
            out = self.unhide(data)
            self.assertEqual(self.items, [("RecognizedText", 1, "First line\nof two")])
            self.assertEqual(letters(out), [])
            self.assertEqual(self.found(data, *(k for k in ALL if k != "RecognizedText")), [])

    def test_a_text_that_is_a_picture(self):
        # Office programs draw some texts as a picture, and write the text over it for those who search.
        image = picture(120, 20, numpy.asarray(photo("L").crop((0, 0, 120, 20))).tobytes(), b"/ColorSpace /DeviceGray /BitsPerComponent 8")
        for size, text, kind in ((20, b"Glowing it", "RecognizedText"), (20, b"it", "HiddenText"), (48, b"Glowing it", "HiddenText")):
            with self.subTest(size=size, text=text):
                out = self.unhide(pictured(image, TEXT + b"q 60 0 0 %d 20 290 cm /Im Do Q BT 3 Tr /F 10 Tf 20 300 Td (%s) Tj ET" % (size, text)))
                self.assertEqual(self.items, [(kind, 1, text.decode())])
                self.assertEqual("".join(c for c, _, _ in letters(out)), "Page")

    def test_only_letters_that_are_hidden_everywhere(self):
        # The same form is drawn twice, once with a surface over its first word and once with one over its last two.
        form = core.stream(b"BT /F 10 Tf 0 3 Td (One two three) Tj ET", b"/Type /XObject /Subtype /Form /BBox [0 0 100 15] /Resources << /Font << /F @font >> >>")
        content = TEXT + b"q 1 0 0 1 20 300 cm /Fm Do Q q 1 0 0 1 20 250 cm /Fm Do Q 0 0 1 rg 18 299 %d 15 re f 44 249 80 15 re f"
        data = resourced(b"/XObject << /Fm @form >>", content % 49, dict(form=form))
        out = self.unhide(data)
        self.assertEqual(self.items, [("HiddenText", 1, "two")])
        self.gone(out, b"two")
        data = resourced(b"/XObject << /Fm @form >>", content % 20, dict(form=form))
        self.assertEqual(self.found(data), [])
        # Where nobody sees anything of it, it is not drawn, and stays as it is for the other place.
        data = resourced(b"/XObject << /Fm @form >>", content.replace(b"44 249 80 15 re f", b"") % 90, dict(form=form))
        out = self.unhide(data)
        self.assertEqual(self.items, [("HiddenText", 1, "One two three")])
        self.assertEqual(program(out).count("Do"), 1)
        self.assertIn(b"One two three", b"".join(strings(out)))


class TestHiddenPictures(Hiding):
    PHOTO = (b"/ColorSpace /DeviceRGB /BitsPerComponent 8", 120, 120)

    def image(self, codec=None):
        extra, w, h = self.PHOTO
        return picture(w, h, saved(photo(), "JPEG", quality=95), extra, b"/DCTDecode") if codec else picture(w, h, numpy.asarray(photo()).tobytes(), extra)

    @staticmethod
    def pixels(data, name="/Im"):
        with pymupdf.open(stream=data) as file:
            numbers = [i[0] for i in file[0].get_images()]
            p = pymupdf.Pixmap(file, numbers[0])
            return numpy.frombuffer(p.samples, numpy.uint8).reshape(p.height, p.width, -1).astype(int)

    def test_covered_pictures_and_drawings(self):
        content = TEXT + b"q 60 0 0 60 20 200 cm /Im Do Q 0 1 0 rg 100 200 20 20 re 140 200 20 20 re f 2 w 100 240 m 120 260 l S 0 0 1 rg 15 195 70 70 re f 98 198 30 24 re f 95 235 40 40 re f"
        out = self.unhide(pictured(self.image(), content))
        self.assertEqual(self.items, [("CoveredContent", 1, "")] * 2)
        self.assertEqual(self.areas, [[20, 80, 80, 140], [99, 79, 121, 140]])
        self.assertNotIn("Do", program(out))
        self.assertNotIn("100 200", program(out))
        self.assertIn("140 200", program(out))
        self.assertFalse(any(b"/Image" in s for s in strings(out)))

    def test_a_part_of_a_picture(self):
        for codec in (None, "JPEG"):
            for rotation in (0, 90):
                with self.subTest(codec=codec, rotation=rotation):
                    place = TEXT.replace(b"100 Td", b"20 Td") + b"q 120 0 0 120 40 100 cm /Im Do Q 0 0 0 rg 60 120 40 40 re f"
                    data = pictured(self.image(codec), place, rotation=rotation)
                    before = self.pixels(data)
                    out = self.unhide(data, tolerance=16 if codec else 0)
                    self.assertEqual(self.items, [("CoveredContent", 1, "")])
                    after = self.pixels(out)
                    # One pixel at the edge stays because it is mixed with its neighbor on the screen.
                    self.assertEqual((after[68:92, 28:52] != after[68, 28]).sum() if codec is None else 0, 0)
                    middle = after[66:94, 34:46]
                    self.assertLessEqual(middle.max() - middle.min(), 3)
                    changed = numpy.abs(before - after).max(axis=2) > 0
                    self.assertTrue(changed[65:95, 25:55].any())
                    changed[59:101, 19:61] = False
                    if codec:
                        # The blocks of the colors, which flow a little into the next one.
                        changed[46:114, 14:66] = False
                    self.assertFalse(changed.any())
                    self.assertEqual(self.found(out), [])

    def test_a_picture_on_several_pages(self):
        # Nobody sees the lower half on the first page, and the left half on the second.
        place = b"q 100 0 0 100 0 0 cm /Im Do Q 0 g %s re f"
        resources = b"<< /Font << /F @font >> /XObject << /Im @image >> >>"
        data = atlas(resources=resources, image=self.image(), w_first=core.stream(place % b"0 0 100 50"), w_second=core.stream(place % b"0 0 50 100"), w_third=core.stream(b""), w_fourth=core.stream(b""))
        out = self.unhide(data, "CoveredContent", pages=(1, 2))
        self.assertEqual([i[:2] for i in self.items], [("CoveredContent", 1)])
        before, after = self.pixels(data), self.pixels(out)
        changed = numpy.abs(before - after).max(axis=2) > 0
        self.assertTrue(changed[62:119, 1:58].mean() > .95)
        changed[60:, :60] = False
        self.assertFalse(changed.any())

    def test_a_picture_that_sticks_out(self):
        data = resourced(b"/XObject << /Im @image /Two @two >>", TEXT.replace(b"100 Td", b"20 Td") + b"q 120 0 0 120 -40 100 cm /Im Do Q q 100 20 50 50 re W n 120 0 0 120 80 0 cm /Two Do Q", dict(image=self.image(), two=self.image()), entries=b"/CropBox [0 0 200 300]")
        out = self.unhide(data)
        self.assertEqual({i[:2] for i in self.items}, {("CroppedContent", 1)})
        with pymupdf.open(stream=out) as file:
            for (number, *_), shown in zip(sorted(file[0].get_images()), ((slice(0, 120), slice(42, 120)), (slice(52, 98), slice(22, 68)))):
                p = pymupdf.Pixmap(file, number)
                rest = numpy.frombuffer(p.samples, numpy.uint8).reshape(p.height, p.width, 3).astype(int)
                same = (rest == numpy.asarray(photo()).astype(int)).all(axis=2)
                self.assertTrue(same[shown].all())
                same[shown] = False
                self.assertLess(same.mean(), .1)


class TestHiddenLayers(Hiding):
    SETTINGS = b"/OCProperties << /OCGs [@on @off @paper] /D << /Name (Default) /Order [@on [(Below) @off] @paper] /OFF [@off] /AS [<< /Event /Print /Category [/Print] /OCGs [@paper] >> << /Event /View /Category [/View] /OCGs [@paper] >>] >> >>"
    LAYERS = dict(on=layer(b"Shown"), off=layer(b"Draft"), paper=layer(b"Paper", b"/Usage << /Print << /PrintState /ON >> /View << /ViewState /OFF >> >>"))
    NAMES = b"/Properties << /On @on /Off @off /Paper @paper >>"

    def test_what_nobody_sees_goes_with_its_layer(self):
        content = b"/OC /On BDC BT /F 10 Tf 20 300 Td (Seen) Tj ET EMC /OC /Off BDC BT /F 10 Tf 20 280 Td (Secret plan) Tj ET 0 0 1 rg 100 100 50 50 re f EMC /OC /Paper BDC BT /F 10 Tf 20 260 Td (Printed) Tj ET EMC " + TEXT
        data = resourced(self.NAMES, content, self.LAYERS, catalog=self.SETTINGS)
        out = self.unhide(data)
        self.assertEqual(self.items, [("HiddenLayers", 1, "Draft")])
        self.assertLess(numpy.abs(numpy.array(self.areas) - [[20, 53, 150, 240]]).max(), 1)
        self.gone(out, b"Secret", b"Draft")
        settings = Facts(out).root["/OCProperties"]
        self.assertEqual([g.get_object()["/Name"] for g in settings["/OCGs"]], ["Shown", "Paper"])
        self.assertEqual([g.get_object()["/Name"] for g in settings["/D"]["/Order"]], ["Shown", "Paper"])
        self.assertNotIn("/OFF", settings["/D"])
        # Without the last of the layers there are no settings.
        data = resourced(b"/Properties << /Off @off >>", b"/OC /Off BDC BT /F 10 Tf 20 280 Td (Secret) Tj ET EMC " + TEXT, dict(off=layer(b"Draft")),
                         catalog=b"/PageMode /UseOC /OCProperties << /OCGs [@off] /D << /Name (Default) /OFF [@off] >> >>")
        root = Facts(self.unhide(data)).root
        self.assertNotIn("/OCProperties", root)
        self.assertNotIn("/PageMode", root)

    def test_forms_pictures_and_comments_on_a_layer(self):
        parts = dict(self.LAYERS, form=core.stream(b"0 0 1 rg 0 0 50 50 re f BT /F 10 Tf 0 3 Td (Inside) Tj ET", b"/Type /XObject /Subtype /Form /BBox [0 0 60 60] /OC @off /Resources << /Font << /F @font >> >>"),
                     image=picture(2, 2, bytes(12), b"/ColorSpace /DeviceRGB /BitsPerComponent 8 /OC @member"), member=b"<< /Type /OCMD /OCGs [@off] /P /AllOn >>", look=LOOK,
                     note=b"<< /Type /Annot /Subtype /Square /Rect [150 300 158 308] /F 4 /Contents (Not seen) /OC @off /AP << /N @look >> >>", link=b"<< /Type /Annot /Subtype /Link /Rect [10 10 50 20] /A << /S /SetOCGState /State [/Toggle @off] >> >>")
        data = resourced(self.NAMES + b" /XObject << /Fm @form /Im @image >>", TEXT + b"q 1 0 0 1 20 200 cm /Fm Do Q q 20 0 0 20 20 150 cm /Im Do Q", parts, catalog=self.SETTINGS, entries=b"/Annots [@note @link]")
        # MuPDF takes a layer that is off for one that is on where a membership dictionary leads to it.
        out = self.unhide(data, "HiddenLayers", look=False)
        for usage in ("View", "Print"):
            self.assertTrue((self.seen(data, usage)[0] == self.seen(out, usage)[0]).all())
        self.assertEqual(self.items, [("HiddenLayers", 1, "Draft")])
        self.gone(out, b"Inside", b"Not seen", b"Draft")
        self.assertNotIn("Do", program(out))
        annotations = [a.get_object() for a in pypdf.PdfReader(BytesIO(out)).pages[0]["/Annots"]]
        self.assertEqual([a["/Subtype"] for a in annotations], ["/Link"])
        self.assertNotIn("/A", annotations[0])

    def test_a_layer_that_somebody_could_see(self):
        zoom = dict(self.LAYERS, off=layer(b"Details", b"/Usage << /Zoom << /min 4 >> >>"))
        settings = self.SETTINGS.replace(b"/AS [", b"/AS [<< /Event /View /Category [/Zoom] /OCGs [@off] >> ")
        data = resourced(self.NAMES, b"/OC /Off BDC BT /F 10 Tf 20 280 Td (Close up) Tj ET EMC " + TEXT, zoom, catalog=settings)
        self.assertEqual(self.found(data, *(k for k in ALL if k != "Leftovers")), [])
        # A state inside of the part goes on behind it, so its text goes alone.
        data = resourced(self.NAMES, b"BT /F 10 Tf 20 300 Td (Before) Tj /OC /Off BDC 0 -20 Td (Secret) Tj EMC 0 -20 Td (Behind) Tj ET", self.LAYERS, catalog=self.SETTINGS)
        out = self.unhide(data, "HiddenLayers")
        self.assertEqual([(t, x, y) for t, x, y in letters(out) if t in "Bd"], [("B", 20, 40), ("B", 20, 80), ("d", 50, 80)])

    def test_layers_that_nothing_uses(self):
        data = resourced(self.NAMES, b"/OC /On BDC " + TEXT + b"EMC", self.LAYERS, catalog=self.SETTINGS)
        out = self.unhide(data)
        self.assertEqual(self.items, [("Leftovers", None, "Layer that nothing uses: Draft"), ("Leftovers", None, "Layer that nothing uses: Paper"), ("Leftovers", 1, "Resources that nothing uses: Off, Paper")])
        settings = Facts(out).root["/OCProperties"]
        self.assertEqual([g.get_object()["/Name"] for g in settings["/OCGs"]], ["Shown"])
        self.assertNotIn("/AS", settings["/D"])


class TestHiddenObjects(ProviderFixtures, Hiding):
    def test_properties(self):
        parts = dict(info=b"<< /Title (A title) /Author (Ann) /CreationDate (D:20250102030405Z) /Trapped /False >>", xmp=core.stream(XMP, b"/Type /Metadata /Subtype /XML"),
                     form=core.stream(b"", b"/Type /XObject /Subtype /Form /BBox [0 0 9 9] /Metadata @own"), own=core.stream(XMP + b"\n", b"/Type /Metadata /Subtype /XML"))
        data = resourced(b"/XObject << /Fm @form >>", TEXT + b"/Fm Do", parts, catalog=b"/Metadata @xmp /ViewerPreferences << /DisplayDocTitle true /HideMenubar true >>", entries=b"/LastModified (D:20250102)")
        data = data.replace(b"/Root 1 0 R", b"/Root 1 0 R /Info 6 0 R")
        out = self.unhide(data)
        self.assertEqual(self.items, [("Metadata", None, "Title: A title"), ("Metadata", None, "Author: Ann"), ("Metadata", None, "CreationDate: 2025-01-02 03:04"), ("Metadata", None, "XMP metadata"),
                                      ("Metadata", 1, "Changed: 2025-01-02"), ("Metadata", 1, "XMP metadata")])
        facts = Facts(out)
        self.assertNotIn("/Info", facts.reader.trailer)
        self.assertNotIn("/Metadata", facts.root)
        self.assertEqual(dict(facts.root["/ViewerPreferences"]), {"/HideMenubar": True})
        self.gone(out, b"A title", b"xpacket", b"20250102")
        # Nothing says from which file it came.
        given = self.edit(data, dict(Do="blank", At=2))
        self.assertNotEqual(*(Facts(d).reader.trailer["/ID"][0] for d in (given, self.unhide(given))))

    def test_remarks_in_pictures(self):
        exif = Image.Exif()
        exif[0x010F], exif[0x0110], exif[0x9003] = "Maker", "Model 5", "2025:01:02 03:04:05"
        exif.get_ifd(0x8825).update({1: "N", 2: (52.0, 30.0, 0.0), 3: "E", 4: (13.0, 24.0, 0.0)})
        shot = saved(photo(), "JPEG", exif=exif, comment=b"Taken at home")
        data = pictured(picture(120, 120, shot + b"HIDDEN TAIL", b"/ColorSpace /DeviceRGB /BitsPerComponent 8", b"/DCTDecode"), TEXT + SHOWN)
        out = self.unhide(data)
        self.assertTrue(all(i[:2] == ("Metadata", 1) for i in self.items))
        said = " | ".join(i[2] for i in self.items)
        for text in ("Maker", "Model 5", "GPS", "Taken at home"):
            self.assertIn(text, said)
        with pymupdf.open(stream=out) as file:
            rest = file.xref_stream_raw(file[0].get_images()[0][0])
            image = file.extract_image(file[0].get_images()[0][0])["image"]
        for text in (b"Maker", b"Exif", b"home", b"TAIL"):
            self.assertNotIn(text, image)
            self.assertNotIn(text, rest)
        with Image.open(BytesIO(image)) as after, Image.open(BytesIO(shot)) as before:
            self.assertEqual(after.tobytes(), before.tobytes())

    def test_attached_files(self):
        spec = b"<< /Type /Filespec /F (%s) /UF (%s) /EF << /F @%s >> /AFRelationship /Data >>"
        files = {n: core.stream(n.encode() * 9, b"/Type /EmbeddedFile") for n in ("numbers", "source", "remark")}
        data = atlas(catalog=b"/AF [@sourced] /Collection << /Type /Collection /View /D >>".replace(b"/PageMode /UseOutlines", b""), pages=dict(second=b" /AF [@sourced]"),
                     listed=spec % (b"numbers.csv", b"numbers.csv", b"numbers"), sourced=spec % (b"source.doc", b"source.doc", b"source"), **files)
        data = data.replace(b"/Names << /Dests <<", b"/Names << /EmbeddedFiles << /Names [(n) @listed] >> /Dests <<") if b"@" in data else data
        data = self.edit(data, dict(Do="comment", At=1, Comment=dict(Kind="File", Place=[20, 20], FileName="remark.txt", Data="616263", MediaType="text/plain", Text="Look")))
        out = self.unhide(data, "Attachments", look=False)
        self.assertEqual(self.items, [("Attachments", None, "source.doc"), ("Attachments", 1, "remark.txt"), ("Attachments", 2, "source.doc")])
        self.gone(out, b"sourcesource", b"remark")
        self.assertNotIn("/Collection", Facts(out).root)

    def test_comments_of_every_kind(self):
        given = [k for k in kinds(self.out) if k["Kind"] != "Redaction"]
        data = self.edit(sheet(content=TEXT), dict(Do="author", Text="Bob"), dict(Do="comment", At=1, Several=given), dict(Do="link", At=1, Link=dict(Area=[150, 300, 40, 12], Target=dict(Address="https://example.org/"))),
                         dict(Do="reply", At=1, Index=0, Text="An answer"), dict(Do="state", At=1, Index=0, Text="Accepted"))
        out = self.unhide(data, "Comments", look=False)
        said = [t for _, _, t in self.items]
        self.assertIn("An answer", said)
        self.assertIn("Bitte pr\u00fcfen\nund \u00e4ndern", said)
        self.assertEqual([a.get_object()["/Subtype"] for a in pypdf.PdfReader(BytesIO(out)).pages[0]["/Annots"]], ["/Link"])
        self.assertEqual(self.seen(out, "View")[0].tolist(), self.seen(sheet(content=TEXT), "View")[0].tolist())
        marked = self.edit(data, dict(Do="comment", At=1, Comment=dict(Kind="Redaction", Areas=[[10, 10, 50, 20]])), expected=[("ReaderWarning", "Limitation")])
        self.edit(marked, dict(Do="unhide", Which="Comments"), fail="blacked out")
        self.assertIn(("Comments", 1, "Redact"), self.found(marked, "Comments"))
        self.unhide(marked, "Metadata", "HiddenText")

    def test_scripts_and_what_happens_by_itself(self):
        script = b"<< /S /JavaScript /JS (%s) >>"
        data = atlas(catalog=b"/AA << /WC %s /DS << /S /URI /URI (http://example.org/log) >> >>" % (script % b"app.alert\\(1\\)"),
                     pages=dict(first=b" /AA << /O << /S /GoTo /D [@second /Fit] /Next [%s << /S /Launch /F (tool.exe) >>] >> >>" % (script % b"count\\(\\)"),
                                fourth=b""),
                     link3=b"<< /Type /Annot /Subtype /Link /Rect [20 5 28 13] /StructParent 6 /P @first /F 4 /Contents (link3) /A %s >>" % (script % b"this.print\\(\\)"),
                     web=b"<< /Title (Web) /Parent @outlines /Prev @four /A %s >>" % (script % b"go\\(\\)"))
        out = self.unhide(data, "Scripts", pages=(1, 2, 3, 4))
        self.assertEqual(sorted(self.items, key=str), sorted([("Scripts", None, "app.alert(1)"), ("Scripts", None, "URI: http://example.org/log"), ("Scripts", None, "go()"), ("Scripts", 1, "count()"),
                                                              ("Scripts", 1, "Launch: tool.exe"), ("Scripts", 1, "this.print()"), ("Scripts", 2, "event.value = this.getField('name').value;")], key=str))
        self.gone(out, b"JavaScript", b"tool.exe", b"example.org/log")
        facts = Facts(out)
        self.assertNotIn("/AA", facts.root)
        self.assertNotIn("/CO", facts.root["/AcroForm"])
        # What a click does stays, and so does the bookmark as a heading.
        self.assertEqual(facts.links()[0], [[2], [4, "http://example.org/"]])
        self.assertEqual(facts.outline()[-1], ["Web", None])
        self.assertEqual(facts.action(facts.reader.pages[0]["/AA"]["/O"]), [2])

    def test_fields_nobody_sees(self):
        boxes = [dict(Kind="Text", Name=view, Area=[20, 20 + 20 * i, 80, 14], Value="Value of " + view, Visibility=view) for i, view in enumerate(("Everywhere", "ScreenOnly", "PrintOnly", "Hidden"))]
        data = self.edit(sheet(content=TEXT), dict(Do="field", At=1, Fields=boxes + [dict(Kind="Text", Name="Beyond", Area=[300, 20, 80, 14], Value="far away")]))
        out = self.unhide(data)
        self.assertEqual(self.items, [("HiddenFields", 1, "Hidden: Value of Hidden"), ("HiddenFields", 1, "Beyond: far away")])
        self.assertEqual(sorted(Facts(out).fields()), ["Everywhere", "PrintOnly", "ScreenOnly"])
        self.gone(out, b"Value of Hidden", b"far away")
        # A field without a box.
        data = atlas(form=b"<< /Fields [@name @choice @only @button @loose] /CO [@only] /DA (/F 10 Tf 0 g) /DR << /Font << /F @font >> >> >>", loose=b"<< /FT /Tx /T (loose) /V (Kept value) >>")
        out = self.unhide(data, "HiddenFields", pages=(1, 2, 3, 4))
        self.assertEqual(self.items, [("HiddenFields", None, "loose: Kept value"), ("HiddenFields", 4, "button")])
        self.assertEqual(Facts(out).fields().keys(), {"name", "choice", "only"})

    def test_what_programs_keep(self):
        pieces = b"<< /Program << /LastModified (D:20250101) /Private (inner data) >> >>"
        data = resourced(b"/XObject << /Fm @form >>", b"% a remark\n" + TEXT + b"/Fm Do", dict(form=core.stream(b"0 0 5 5 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 9 9] /LastModified (D:20250101) /PieceInfo %s /PTEX.FileName (/home/ann/plot.pdf)" % pieces),
                         thumb=core.stream(b"\0" * 12, b"/Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8")), entries=b"/LastModified (D:20250101) /PieceInfo %s /Thumb @thumb /Own_Entry [1 (two)]" % pieces, catalog=b"/Own_Settings << /Path (C:/work) >>")
        out = self.unhide(data)
        self.assertEqual([i for i in self.items if i[0] == "PrivateData"], [("PrivateData", None, "Own_Settings: Path: C:/work"), ("PrivateData", 1, "Remarks in the program of the page"), ("PrivateData", 1, "Data of a program: Program"),
                                                                            ("PrivateData", 1, "Small picture of the page"), ("PrivateData", 1, "Own_Entry: 1 two"), ("PrivateData", 1, "PTEX.FileName: /home/ann/plot.pdf")])
        self.gone(out, b"inner data", b"ann/plot", b"a remark", b"C:/work", b"Own_", b"Thumb")

    def test_what_earlier_versions_left(self):
        first = sheet(content=TEXT + b"BT /F 10 Tf 20 200 Td (An old sentence) Tj ET")
        second = self.edit(first, dict(Do="redact", At=1, Several=[dict(Kind="Redaction", Areas=[[10, 120, 150, 30]])]))
        self.assertEqual(self.found(second), [])
        noted = self.edit(first, dict(Do="comment", At=1, Comment=dict(Kind="Note", Place=[20, 20], Text="Passing note")), Revision=True)
        data = self.edit(noted, dict(Do="uncomment", At=1, Indices=[0]), Revision=True)
        self.assertIn(b"Passing note", b"".join(strings(noted)))
        out = self.unhide(data)
        self.assertEqual(self.items[0], ("Leftovers", None, "Earlier version 1 of 2"))
        self.assertNotIn(b"Passing note", b"".join(strings(out)))
        self.assertEqual(out.count(b"%%EOF"), 1)
        # Nothing refers to these.
        data = resourced(b"/XObject << /A @image /B @image >>", TEXT, dict(image=picture(2, 2, bytes(12), b"/ColorSpace /DeviceRGB /BitsPerComponent 8"), lost=b"<< /Secret (Nobody asks) >>"))
        out = self.unhide(data)
        self.assertEqual(self.items, [("Leftovers", None, "1 object that nothing uses"), ("Leftovers", 1, "Resources that nothing uses: A, B")])
        self.gone(out, b"Nobody asks", b"Subtype/Image")
        self.assertEqual(self.found(data, "Metadata"), [])

    def test_tags_say_nothing_about_what_is_gone(self):
        data = self.edit(atlas(w_second=core.stream(b"/P << /MCID 0 >> BDC BT 3 Tr /F 12 Tf 20 50 Td (second page) Tj ET EMC")))
        out = self.unhide(data, "HiddenText", pages=(1, 2, 3, 4))
        self.assertEqual(self.items, [("HiddenText", 2, "second page")])
        before, after = Facts(data).tags(), Facts(out).tags()
        self.assertEqual((before[2][1], after[2][1][0]), (["P", 2], "Form"))
        self.assertEqual([t for i, t in enumerate(after) if i != 2], [t for i, t in enumerate(before) if i != 2])
        self.assertNotIn("BDC", program(out, 1))

    def test_steps_and_rights(self):
        data = sheet(content=TEXT + b"BT 3 Tr /F 10 Tf 20 200 Td (Secret) Tj ET")
        back = self.edit(data, dict(Do="unhide"), dict(Do="undo"))
        self.assertIn("Secret", program(back))
        self.assertEqual(self.report[0]["Steps"], ["Remove hidden data"])
        self.edit(sheet(content=TEXT), dict(Do="unhide"))
        self.assertEqual(self.report[0]["Steps"], [])
        # Nothing of it is left in a file that begins with the one before.
        self.edit(data, dict(Do="unhide"), Revision=True, fail="Only a complete file")
        locked = encrypted(4, -44 & ~8, data)
        self.edit(locked, dict(Do="unhide"), password="reader", fail="prohibit document changes")
        self.edit(encrypted(4, -44 & ~16, data), dict(Do="hidden"), password="reader", fail="prohibit")
        self.edit(locked, dict(Do="hidden"), password="reader")
        self.assertEqual([h["Text"] for h in self.report[0]["Hidden"]], ["Secret"])


if __name__ == "__main__":
    unittest.main()
