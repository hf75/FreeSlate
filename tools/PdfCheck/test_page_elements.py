"""Watermarks, backgrounds, headers, footers and numbers that an editing session puts on pages and takes away again."""
from base64 import b64encode
from io import BytesIO
import unittest

import numpy
from PIL import Image, ImageChops
import pymupdf
import pypdf

import test_pdf as core
from atlas import Facts, atlas
from test_access_rights import encrypted
from test_comment_editing import Commenting, sheet
from test_flattening import drawn
from test_page_editing import KNOWN
import test_signature_changes as signing
from test_signature_writing import ProviderFixtures

PLACES = ["TopLeft", "Top", "TopRight", "Left", "Center", "Right", "BottomLeft", "Bottom", "BottomRight"]
TEXT = b"BT /F 10 Tf 20 100 Td (Page) Tj ET"


def picture(color, size=(80, 40)):
    data = BytesIO()
    Image.new("RGB", size, color).save(data, "png")
    return b64encode(data.getvalue()).decode()


def patch(pixels, color, scale):
    """The box that has a color, in points: left, top, right and bottom."""
    rows, columns = numpy.nonzero(numpy.abs(pixels - numpy.array(color)).max(axis=2) <= 6)
    return [columns.min() / scale, rows.min() / scale, (columns.max() + 1) / scale, (rows.max() + 1) / scale]


class Elements(Commenting):
    def lines(self, data, page=0):
        """Each line of the page as it is displayed: its text, its box and the direction in which it is read."""
        with pymupdf.open(stream=data) as file:
            blocks = pymupdf.TextPage(file[page].get_displaylist(annots=0).get_textpage()).extractDICT()["blocks"]
        return {"".join(s["text"] for s in line["spans"]): (line["bbox"], line["dir"], line["spans"][0]) for b in blocks for line in b.get("lines", [])}

    def sections(self, data, page=0):
        """The artifacts on a page by the values of their properties."""
        reader = pypdf.PdfReader(BytesIO(data))
        content = pypdf.generic.ContentStream(reader.pages[page].get_contents(), reader)
        return [operands[1] for operands, name in content.operations if name == b"BDC" and operands[0] == "/Artifact"]

    def alike(self, before, after, page=1, most=0):
        """Both libraries draw the same page."""
        self.assertLessEqual(max(high for _, high in ImageChops.difference(self.drawn(before, page), self.drawn(after, page)).getextrema()), most)
        self.assertLessEqual(numpy.abs(drawn(before, page - 1) - drawn(after, page - 1)).max(), most)


class TestPageElements(ProviderFixtures, Elements):
    def test_a_picture_has_its_place_on_every_page(self):
        colors = [(200, 30, 20 * i) for i in range(9)]
        for rotation, unit, box in ((0, 1, (0, 0, 240, 340)), (90, 1, (10, -20, 240, 340)), (180, 2, (0, 0, 240, 340)), (270, 1, (0, 0, 240, 340))):
            for angle, (w, h), scale in ((0, (60, 30), None), (90, (30, 60), None), (0, (72, 36), .3)):
                with self.subTest(rotation=rotation, angle=angle, scale=scale):
                    out = self.edit(sheet(rotation, unit, box=box, content=TEXT), *(dict(Do="watermark", Watermark=dict(
                        Picture=picture(colors[i]), Place=place, Angle=angle, Scale=scale, OffsetX=3, OffsetY=-4)) for i, place in enumerate(PLACES)))
                    for shown in (drawn(out), numpy.asarray(self.drawn(out)).astype(int)):
                        for at, color in enumerate(colors):
                            x, y = [0, 120 - w / 2, 240 - w][at % 3] + 3, [0, 170 - h / 2, 340 - h][at // 3] - 4
                            expected = [max(x, 0), max(y, 0), min(x + w, 240), min(y + h, 340)]
                            self.assertLessEqual(max(abs(a - b) for a, b in zip(expected, patch(shown, color, 2))), .51, PLACES[at])

    def test_a_text_fits_the_page(self):
        for rotation, unit in ((0, 1), (90, 1), (180, 1.5), (270, 1)):
            for angle in (0, 45, -30, 90):
                with self.subTest(rotation=rotation, angle=angle):
                    out = self.edit(sheet(rotation, unit), dict(Do="watermark", Watermark=dict(Text="ENTWURF\nöffentlich", Angle=angle, Opacity=.4)))
                    lines = self.lines(out)
                    self.assertEqual(sorted(lines), sorted(["ENTWURF", "öffentlich"]))
                    turn = numpy.radians(angle)
                    for _, direction, _ in lines.values():
                        self.assertLess(max(abs(a - b) for a, b in zip(direction, (numpy.cos(turn), -numpy.sin(turn)))), 1e-4)
                    # In the middle, and as wide or as high as four fifths of the page.
                    middle = numpy.mean([[(b[0] + b[2]) / 2, (b[1] + b[3]) / 2] for b, _, _ in lines.values()], axis=0)
                    self.assertLess(abs(middle - (120, 170)).max(), 3)
                    x, y, r, t = map(float, self.sections(out)[0]["/BBox"])
                    size = numpy.array([r - x, t - y] if rotation % 180 == 0 else [t - y, r - x]) * unit
                    self.assertAlmostEqual((size / (240, 340)).max(), .8, places=4)

    def test_a_text_can_have_its_own_size(self):
        out = self.edit(sheet(content=TEXT), dict(Do="watermark", Watermark=dict(Text="Copy", Format=dict(Font="Times New Roman", Size=24, Bold=True, Color=0x0000CC), Place="TopRight", OffsetX=-20, OffsetY=20)))
        box, _, span = self.lines(out)["Copy"]
        self.assertLess(abs(box[2] - 220), .5)
        self.assertEqual((round(span["size"], 2), span["color"]), (24, 0x0000CC))
        self.assertIn("Times", span["font"])
        out = self.edit(sheet(), dict(Do="watermark", Watermark=dict(Text="Copy", Format=dict(Size=24), Scale=1)))
        box = self.lines(out)["Copy"][0]
        self.assertLess(max(abs(box[0]), abs(box[2] - 240)), 4)

    def test_elements_lie_in_their_order(self):
        # A page with a red square in the middle.
        data = sheet(content=b"1 0 0 rg 90 140 60 60 re f " + TEXT)
        paper, sign, stamp = (picture(c, s) for c, s in (((0, 0, 255), (120, 170)), ((0, 255, 0), (160, 160)), ((255, 0, 255), (40, 40))))
        steps = [dict(Do="background", Background=dict(Color=0xFFFFCC)), dict(Do="background", Background=dict(Picture=paper, Scale=.5)),
                 dict(Do="watermark", Watermark=dict(Picture=sign, Behind=True, Opacity=.5)), dict(Do="watermark", Watermark=dict(Picture=stamp))]
        for rotation in (0, 90):
            out = self.edit(data if rotation == 0 else sheet(90, content=b"1 0 0 rg 140 90 60 60 re f"), *steps)
            for shown in (drawn(out), numpy.asarray(self.drawn(out)).astype(int)):
                for (x, y), color in (((5, 5), (255, 255, 204)), ((235, 335), (255, 255, 204)), ((62, 90), (0, 0, 255)), ((65, 120), (0, 128, 128)), ((95, 145), (255, 0, 0)), ((120, 170), (255, 0, 255))):
                    self.assertLessEqual(abs(shown[y * 2, x * 2] - numpy.array(color)).max(), 2, (x, y))
        kinds = [(s["/Type"], s.get("/Subtype"), s.get("/Attached")) for s in self.sections(out)]
        edges = ["/Top", "/Bottom", "/Left", "/Right"]
        self.assertEqual(kinds, [("/Background", None, edges)] * 2 + [("/Pagination", "/Watermark", None)] * 2)
        self.assertEqual(self.sections(out)[0]["/BBox"], [0, 0, 340, 240])
        self.alike(sheet(90, content=b"1 0 0 rg 140 90 60 60 re f"), self.edit(out, dict(Do="plain", Most=4)))
        # A new background lies over an earlier one, but not where that moves what follows it.
        for lead, moved in ((b"q %s Q EMC", 0), (b"%s EMC", 50)):
            earlier = b"/Artifact <</Type /Background /Attached [/Top /Bottom /Left /Right]>> BDC " + lead % b"1 0 0 1 50 0 cm 0 1 0 rg 0 0 40 40 re f"
            out = self.edit(sheet(extra=dict(content=b"[@lead @rest]", lead=core.stream(earlier), rest=core.stream(b"1 0 0 rg 100 100 20 20 re f"))), dict(Do="background", Background=dict(Color=0xFFFFCC)))
            shown = drawn(out)
            self.assertEqual(patch(shown, (255, 0, 0), 2), [100 + moved, 220, 120 + moved, 240])
            self.assertEqual(shown[10, 10].tolist(), [255, 255, 204])
            self.assertEqual(shown[660, 140].tolist(), [0, 255, 0] if moved else [255, 255, 204])

    def test_letterheads_stay_what_they_are(self):
        paper = atlas(first=b"<< /Type /Page /Parent @front /Contents @w_first /Annots [@link1] /Rotate 0 /CropBox [10 10 110 90] >>", w_first=core.stream(b"0 1 0 rg 10 60 100 30 re f 0 g BT /F 12 Tf 20 70 Td (Letterhead) Tj ET 0 0 1 rg 100 100 50 50 re f"))
        given = dict(Picture=b64encode(paper).decode())
        for rotation in (0, 90, 180, 270):
            with self.subTest(rotation=rotation):
                data = sheet(rotation, content=TEXT)
                out = self.edit(data, dict(Do="background", Background=given))
                # The page of 100 x 80 points is made as wide as this one.
                self.assertEqual(patch(drawn(out), (0, 255, 0), 2), [0, 74, 240, 146])
                box, direction, span = self.lines(out)["Letterhead"]
                self.assertEqual((direction, round(span["size"], 2)), ((1, 0), 28.8))
                self.assertLess(abs(box[0] - 24), 1)
                self.assertEqual(Facts(out).links(), [[]])
                self.alike(data, self.edit(out, dict(Do="plain", Most=1)))
        out = self.edit(sheet(content=TEXT), dict(Do="watermark", Watermark=dict(given, PicturePage=3, Opacity=.5, Scale=.5)))
        self.assertIn("third page", self.lines(out))
        self.edit(sheet(), dict(Do="background", Background=dict(given, PicturePage=5)), fail="page")
        self.edit(sheet(), dict(Do="background", Background=dict(Picture=b64encode(b"nothing").decode())), fail="Expected a picture")

    def test_headers_and_footers_say_where_they_are(self):
        data = atlas(info=b"", title=b"")
        edges = dict(HeaderLeft="{title}", HeaderCenter="A {{b}}", HeaderRight="{label}", FooterLeft="{date:yyyy-MM-dd}", FooterCenter="{page} / {pages}", FooterRight="Zwei\nZeilen {page:000}",
                     Format=dict(Size=8), Margins=dict(Left=10, Top=5, Right=20, Bottom=4), Date="2026-12-29T10:00:00", Culture="de-DE")
        out = self.edit(data, dict(Do="edges", Edges=edges))
        views = Facts(data).views()
        for page, label in enumerate(Facts(data).labels()):
            turn, (x, y, r, t) = views[page]
            w, h = (t - y, r - x) if turn % 180 else (r - x, t - y)
            lines = self.lines(out, page)
            for text, side, top in (("A {b}", 1, True), (label, 2, True), ("2026-12-29", 0, False), (f"{page + 1} / 4", 1, False), (f"Zeilen 00{page + 1}", 2, False)):
                box, direction, span = lines[text]
                self.assertEqual(direction, (1, 0))
                found = [box[0] - 10, (box[0] + box[2]) / 2 - (10 + w - 20) / 2, box[2] - (w - 20)][side]
                self.assertLess(abs(found), .6, (page, text))
                self.assertLess(abs(box[1] - 5 if top else box[3] - (h - 4)), 1.2, (page, text))
            self.assertEqual([(s["/Subtype"], s["/Attached"]) for s in self.sections(out, page)], [("/Header", ["/Top"]), ("/Footer", ["/Bottom"])])
        some = self.edit(data, dict(Do="edges", Edges=dict(HeaderCenter="{page}/{pages}", FirstNumber=11, Margins=dict(Top=5)), Pages=[2, 4]))
        self.assertEqual([[t for t in self.lines(some, i) if "/" in t] for i in range(4)], [[], ["11/13"], [], ["13/13"]])
        self.assertEqual(self.sections(some, 0), [])
        named = self.edit(sheet(content=TEXT), dict(Do="edges", Edges=dict(HeaderLeft="{date:d. MMMM yyyy}", Date="2026-03-01T00:00:00", Culture="de-DE")))
        self.assertIn("1. März 2026", self.lines(named))
        for wrong in ("{pag}", "{page", "}", "{page:q}", "{}"):
            self.edit(sheet(), dict(Do="edges", Edges=dict(HeaderLeft=wrong)), fail="header or a footer")
        self.edit(sheet(), dict(Do="edges", Edges=dict(Margins=dict(Left=1))), fail="Expected a text")

    def test_numbers_go_on_in_the_next_file(self):
        first = self.edit(atlas(), dict(Do="bates", Bates=dict(First=99, Digits=5, Prefix="CASE-", Suffix="-X", Margins=dict(Left=5, Top=5, Right=5, Bottom=5)), Most=103))
        self.assertEqual([[t for t in self.lines(first, i) if t.startswith("CASE")] for i in range(4)], [[f"CASE-{99 + i:05}-X"] for i in range(4)])
        second = self.edit(sheet(modern=False, content=TEXT), dict(Do="bates", Bates=dict(First=103, Digits=5, Place="Top"), Most=104))
        self.assertLess(abs(sum(self.lines(second)["00103"][0][::2]) / 2 - 120), .5)
        self.assertEqual([(s["/Subtype"], s["/Contents"]) for s in self.sections(second)], [("/Header", "00103")])
        with pymupdf.open(stream=second) as file:
            self.assertEqual(file.xref_get_key(file.pdf_catalog(), "Version")[1] if not file.metadata["format"].endswith("1.7") else "/1.7", "/1.7")
        # In the order in which the pages are named.
        order = self.edit(atlas(), dict(Do="bates", Bates=dict(Digits=1, Prefix="N"), Pages=[3, 1]))
        self.assertEqual([[t for t in self.lines(order, i) if t.startswith("N")] for i in range(4)], [["N2"], [], ["N1"], []])
        modern = self.edit(atlas(True), dict(Do="bates", Bates=dict(Prefix="Ä")), expected=KNOWN)
        self.assertEqual([(s["/Subtype"], s["/ActualText"]) for s in self.sections(modern)], [("/Bates", "Ä000001")])
        # Each kind can go on its own.
        header = dict(Do="edges", Edges=dict(HeaderLeft="Header", Margins=dict(Left=5, Top=5)))
        both = self.edit(first, header, dict(Do="plain", Elements="BatesNumbers", Most=4))
        self.assertEqual(sorted(self.lines(both)), ["Header", "first page"])
        both = self.edit(first, header, dict(Do="plain", Elements="HeadersAndFooters, Watermarks", Pages=[1, 2], Most=2))
        self.assertEqual([sorted(self.lines(both, i)) for i in (0, 3)], [["CASE-00099-X", "first page"], ["CASE-00102-X", "Header", "fourth page"]])
        for wrong in (dict(Place="Left"), dict(Digits=0), dict(First=-1), dict(Format=dict(Size=0))):
            self.edit(sheet(), dict(Do="bates", Bates=wrong), fail="Expected" if "Place" not in wrong else "edge of its page")

    def seen(self, data, usage):
        """The page on the screen or on paper as both libraries draw it."""
        self.source.write_bytes(data)
        p = core.probe("render", self.source, self.out, "144", "1", "--usage", usage, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        with Image.open(self.out / "page-1.png") as image, pymupdf.open(stream=data) as file:
            m = pymupdf.mupdf
            page = m.pdf_load_page(m.pdf_document_from_fz_document(file.this), 0)
            p = pymupdf.Pixmap("raw", m.pdf_new_pixmap_from_page_with_usage(page, m.fz_scale(2, 2), m.FzColorspace(m.FzColorspace.Fixed_RGB), 0, usage, m.FZ_CROP_BOX))
            return numpy.asarray(image.convert("RGB")).astype(int), numpy.frombuffer(p.samples, numpy.uint8).reshape(p.height, p.width, 3).astype(int)

    def test_screen_and_paper_can_differ(self):
        layers = b"/OCProperties << /OCGs [@own] /D << /Order [@own] /AS [<< /Event /View /Category [/View] /OCGs [@own] >>] %s >> >>"
        own = dict(own=b"<< /Type /OCG /Name (Own) /Usage << /View << /ViewState /ON >> >> >>")
        red, blue = (200, 30, 30), (30, 30, 200)
        steps = [dict(Do="watermark", Watermark=dict(Picture=picture(red), Place="TopLeft", Printed=False)), dict(Do="background", Background=dict(Picture=picture(blue), Scale=None, Place="BottomRight", OnScreen=False)),
                 dict(Do="watermark", Watermark=dict(Text="Both", Format=dict(Size=12)))]
        for data in (sheet(content=TEXT), sheet(catalog=layers % b"", extra=own, content=TEXT), sheet(catalog=layers % b"/BaseState /OFF /ON [@own]", extra=own, content=TEXT)):
            out = self.edit(data, *steps)
            for usage, here, not_here in (("View", red, blue), ("Print", blue, red)):
                for shown in self.seen(out, usage):
                    self.assertGreater((numpy.abs(shown - here).max(axis=2) < 6).sum(), 7000)
                    self.assertEqual((numpy.abs(shown - not_here).max(axis=2) < 6).sum(), 0)
            groups = Facts(out).root["/OCProperties"]["/OCGs"]
            self.assertEqual([g["/Usage"]["/PageElement"]["/Subtype"] for g in groups if g["/Name"] != "Own"], ["/FG", "/BG"])
            self.assertEqual(len(Facts(out).root["/OCProperties"]["/D"].get("/Order", [])), int(b"/Order" in data))
        self.edit(sheet(), dict(Do="watermark", Watermark=dict(Text="No", Printed=False, OnScreen=False)), fail="nowhere to be seen")

    def test_elements_of_other_programs_go_as_well(self):
        properties = b"/Properties << /MC0 << /Type /Pagination /Subtype /Watermark >> /MC1 << /Type /Pagination /Subtype /BatesN /Contents (7) >> >> /XObject << /Fm0 @mark >>"
        mark = dict(mark=core.stream(b"0 1 0 rg 0 0 40 40 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 40 40] /Resources << >>"))
        # Everything that the elements paint is in braces. Some of them change what comes behind them.
        content = b"""{/Artifact <</Type /Background /Attached [/Top /Bottom /Left /Right]>> BDC q 0 0 1 rg 0 0 240 340 re f Q EMC}
            q /Artifact <</Type /Pagination /Subtype /Header /Attached [/Top]>> BDC q BT /F 8 Tf 20 320 Td {(Head) Tj }ET Q EMC Q
            /Artifact /MC0 BDC 1 0 0 1 5 0 cm 0 .5 0 rg {100 10 20 20 re f }EMC /Artifact /MC0 BDC q 1 0 0 1 100 200 cm {/Fm0 Do }Q EMC 100 40 20 20 re f
            BT /F 10 Tf 20 100 Td (Body) Tj /Artifact <</Type /Pagination /Subtype /Footer>> BDC 0 -80 Td {(Foot) Tj }EMC 0 -15 Td (After) Tj 1 0 0 1 150 60 Tm 12 TL (one) ' ET
            /Artifact /MC1 BDC BT 1 0 0 rg /F 9 Tf 14 TL 1 0 0 1 150 300 Tm {(7) Tj }T* ET EMC BT /F 9 Tf 150 250 Td (two) Tj T* (three) Tj ET
            /Artifact << /Type /Background /BBox [160 160 200 200] >> BDC .8 g 160 160 40 40 re f EMC 0 g"""
        data = sheet(content=content.replace(b"{", b"").replace(b"}", b""), resources=properties, extra=mark)
        bare = b"".join(part.split(b"{")[0] for part in content.split(b"}"))
        out = self.edit(data, dict(Do="plain", Most=6))
        self.alike(sheet(content=bare, resources=properties, extra=mark), out)
        self.assertEqual(sorted(self.lines(out)), ["After", "Body", "one", "three", "two"])
        self.assertEqual([s["/Type"] for s in self.sections(out)], ["/Background"])
        self.assertEqual(self.sections(out)[0]["/BBox"], [160, 160, 200, 200])
        self.assertEqual(sorted(pypdf.PdfReader(BytesIO(out)).pages[0]["/Resources"]), ["/Font"])
        # A text that begins where an element ends says nowhere else where that is.
        glued = sheet(content=b"BT /F 10 Tf 20 100 Td /Artifact <</Subtype /Watermark /Type /Pagination>> BDC (Mark) Tj EMC (Next) Tj ET")
        self.assertEqual(self.edit(glued, dict(Do="plain")).count(b"/Watermark") + len(self.sections(glued)), glued.count(b"/Watermark") + 1)
        self.assertEqual(self.report[0]["Changed"], False)
        notes = sheet(content=TEXT, entries=b"/Annots [<< /Type /Annot /Subtype /Watermark /Rect [20 20 60 60] /F 4 /AP << /N @mark >> >> << /Type /Annot /Subtype /Link /Rect [0 0 9 9] /Border [0 0 0] >>]", extra=mark)
        out = self.edit(notes, dict(Do="plain", Elements="Watermarks", Most=1))
        self.assertEqual([a["/Subtype"] for a in pypdf.PdfReader(BytesIO(out)).pages[0]["/Annots"]], ["/Link"])
        self.assertEqual(patch(drawn(notes), (0, 255, 0), 2), [20, 280, 60, 320])
        self.assertEqual((numpy.abs(drawn(out) - (0, 255, 0)).max(axis=2) < 6).sum(), 0)

    def test_everything_else_stays(self):
        all_of_them = [dict(Do="background", Background=dict(Color=0xEEEEFF)), dict(Do="watermark", Watermark=dict(Text="DRAFT", Opacity=.3, Angle=45, Behind=True)), dict(Do="watermark", Watermark=dict(Picture=picture((0, 99, 0)), Opacity=.5)),
                       dict(Do="edges", Edges=dict(HeaderCenter="{title}", FooterRight="{page}")), dict(Do="bates", Bates=dict(Place="BottomLeft"))]
        for modern in (False, True):
            data = atlas(modern, comments=True, pages=dict(first=b" /LastModified (D:20200101000000Z)"))
            out = self.edit(data, *all_of_them, expected=KNOWN)
            before, after = Facts(data), Facts(out)
            for what in ("labels", "names", "links", "outline", "fields", "article", "tags", "opening", "comments", "views"):
                self.assertEqual(getattr(before, what)(), getattr(after, what)(), what)
            self.assertGreater(after.reader.pages[0]["/LastModified"], "D:2026")
            for page in range(4):
                self.assertEqual(len(self.sections(out, page)), 5)
            back = self.edit(out, dict(Do="plain", Most=20), expected=KNOWN)
            self.assertEqual(Facts(back).pages(), before.pages())
            for page in range(1, 5):
                self.alike(data, back, page)
            # Nothing of them is left in the file.
            self.assertLess(len(back), len(data) + 3000)
            undone = self.edit(data, *all_of_them, dict(Do="undo", Times=5))
            self.assertFalse(self.report[-1]["Changed"])
            self.assertEqual(Facts(undone).pages(), before.pages())
            revision = self.edit(data, *all_of_them, Revision=True, expected=KNOWN)
            self.assertTrue(revision.startswith(data))
            self.alike(out, revision)
        self.edit(data, dict(Do="plain"))
        self.assertEqual(self.report[0]["Steps"], [])

    def test_versions_and_rights(self):
        old = sheet(content=TEXT).replace(b"%PDF-1.7", b"%PDF-1.4", 1)
        out = self.edit(old, dict(Do="edges", Edges=dict(HeaderLeft="x")))
        self.assertEqual(Facts(out).reader.pdf_header, "%PDF-1.7")
        out = self.edit(old, dict(Do="edges", Edges=dict(HeaderLeft="x")), Revision=True)
        self.assertEqual(Facts(out).root["/Version"], "/1.7")
        step = dict(Do="watermark", Watermark=dict(Text="No"))
        for change in (step, dict(Do="plain"), dict(Do="bates", Bates={}), dict(Do="background", Background=dict(Color=0))):
            self.edit(encrypted(4, -44 & ~8, old), change, password="reader", fail="UnauthorizedAccessException")
            self.edit(signing.initial(self.author, 3), change, fail="UnauthorizedAccessException")

    def test_pdf_pages_as_stamps_and_buttons(self):
        seal = self.out / "seal.pdf"
        seal.write_bytes(sheet(box=(0, 0, 80, 40), content=b"0 1 0 rg 0 0 80 40 re f 0 g BT /F 12 Tf 10 14 Td (Checked) Tj ET"))
        out = self.edit(sheet(content=TEXT), dict(Do="comment", At=1, Comment=dict(Kind="Stamp", Area=[20, 20, 160, 80], Picture=str(seal), Opacity=.5)),
                        dict(Do="field", At=1, Field=dict(Kind="Push", Name="go", Area=[20, 200, 80, 40], Picture=str(seal), Layout="PictureOnly", Width=0)))
        with pymupdf.open(stream=out) as file:
            self.assertEqual(sorted(w[4] for w in file[0].get_text("words")), ["Checked", "Checked", "Page"])
        shown = drawn(out)
        self.assertLessEqual(abs(shown[42, 42] - (128, 255, 128)).max(), 2)
        self.assertLessEqual(abs(shown[404, 44] - (0, 255, 0)).max(), 2)


if __name__ == "__main__":
    unittest.main()
