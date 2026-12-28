"""Links in an editing session: added to areas and to text, changed and deleted."""
from io import BytesIO
import json
import os
import subprocess
import unittest

import pymupdf
import pypdf

import test_pdf as core
from atlas import Facts, atlas
from test_access_rights import encrypted
from test_comment_editing import sheet
from test_page_editing import Editing
import test_signature_changes as signing
from test_text_areas import words
from test_timestamp_policy import OfflineTrust

# What a link can lead to, and how it is read again.
TARGETS = [
    (dict(Page=2), dict(Is="PdfPageTarget", Page=2, View=dict(Page=2, Mode="XYZ", X=0, Y=0, Zoom=None, Rectangle=None))),
    (dict(Page=3, Place=[20, 30.5], Zoom=1.5), dict(Is="PdfPageTarget", Page=3, View=dict(Page=3, Mode="XYZ", X=20, Y=30.5, Zoom=1.5, Rectangle=None))),
    (dict(Page=1, Area=[10, 20, 50, 30]), dict(Is="PdfPageTarget", Page=1, View=dict(Page=1, Mode="FitR", X=None, Y=None, Zoom=None, Rectangle=dict(Left=10, Top=20, Width=50, Height=30)))),
    (dict(Page=1, View="Fit"), dict(Is="PdfPageTarget", Page=1, View=dict(Page=1, Mode="Fit", X=None, Y=None, Zoom=None, Rectangle=None))),
    (dict(Page=1, View="FitH", Y=25), dict(Is="PdfPageTarget", Page=1, View=dict(Page=1, Mode="FitH", X=None, Y=25, Zoom=None, Rectangle=None))),
    (dict(Page=2, View="FitBV", X=15), dict(Is="PdfPageTarget", Page=2, View=dict(Page=2, Mode="FitBV", X=15, Y=None, Zoom=None, Rectangle=None))),
    (dict(Address="https://example.org/a?b=c#d"), dict(Is="PdfWebTarget", Address="https://example.org/a?b=c#d")),
    (dict(Address="https://müller.example/Straße 1"), dict(Is="PdfWebTarget", Address="https://xn--mller-kva.example/Stra%C3%9Fe%201")),
    (dict(Address="mailto:ann@example.org?subject=Hallo"), dict(Is="PdfWebTarget", Address="mailto:ann@example.org?subject=Hallo")),
    (dict(Path="../Anhänge/annex.pdf", Page=4, Window=True), dict(Is="PdfFileTarget", Path="../Anhänge/annex.pdf", Page=4, Place=None, NewWindow=True)),
    (dict(Path="annex.pdf", Named="Kapitel 2"), dict(Is="PdfFileTarget", Path="annex.pdf", Page=None, Place="Kapitel 2", NewWindow=None)),
    (dict(Path="C:\\Daten\\zahlen.xlsx"), dict(Is="PdfFileTarget", Path="/C/Daten/zahlen.xlsx", Page=None, Place=None, NewWindow=None)),
    (dict(Command="NextPage"), dict(Is="PdfCommandTarget", Name="NextPage")),
    (dict(Reset=True), dict(Is="PdfResetTarget", Fields=None, Others=False)),
    (dict(Reset=True, Fields=["name", "only"], Others=True), dict(Is="PdfResetTarget", Fields=["name", "only"], Others=True)),
    (dict(Address="https://example.org/send", Send="Xfdf", Fields=["name"]), dict(Is="PdfSubmitTarget", Address="https://example.org/send", Format="Xfdf", Fields=["name"], Others=False)),
    (dict(Hide=True, Fields=["name"]), dict(Is="PdfHideTarget", Fields=["name"], Hidden=True)),
    (dict(Hide=False, Fields=["name", "only"]), dict(Is="PdfHideTarget", Fields=["name", "only"], Hidden=False)),
    (dict(Script="app.alert('Größe');"), dict(Is="PdfScriptTarget", Script="app.alert('Größe');")),
    (dict(Address="https://example.org/send", Send="Html"), dict(Is="PdfSubmitTarget", Address="https://example.org/send", Format="Html", Fields=None, Others=False)),
]


class Linking(Editing):
    def links(self, data, password=None):
        self.source.write_bytes(data)
        env = dict(os.environ, **({"FREESLATE_PDF_PASSWORD": password} if password else {}))
        p = subprocess.run([*core.CHECK, "links", self.source], capture_output=True, timeout=60, env=env)
        self.assertEqual(p.returncode, 0, p.stderr)
        return json.loads(p.stdout)

    def notes(self, data, page=0):
        """The annotations of a page as they are stored, in their order."""
        return [a.get_object() for a in pypdf.PdfReader(BytesIO(data)).pages[page].get("/Annots", [])]


class TestLinkEditing(Linking):
    def test_links_lead_everywhere(self):
        """The pages of the document are turned, or cropped, so places on them are not the ones that are stored."""
        given = [dict(Area=[4 * i, 40, 3, 5], Target=t) for i, (t, _) in enumerate(TARGETS)]
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = self.edit(atlas(modern), dict(Do="link", At=3, Links=given), Save=dict(Version="2.0") if modern else None)
                self.assertEqual(self.report[0]["Steps"], ["Add links"])
                found = self.links(data)[2][1:]
                self.assertEqual([l["Target"] for l in found], [wanted for _, wanted in TARGETS])
                self.assertEqual([(l["Width"], l["Color"], l["Effect"], l["Page"]) for l in found], [(0, None, "Invert", 3)] * len(given))
                # One line of the names that the page had before, then the new ones, also in the tags.
                self.assertEqual(len(Facts(data).links()[2]), 1 + len(given))
                self.assertEqual([r for r, _ in self.tagged(data, 3)][-len(given):], ["/Link"] * len(given))

    def tagged(self, data, page):
        """The roles of the elements for annotations of a page with what the annotations are, in the order of the tree."""
        reader = pypdf.PdfReader(BytesIO(data))
        own = {a.idnum for a in reader.pages[page - 1]["/Annots"]}
        found = []

        def walk(element):
            kids = element.get("/K", [])
            for kid in kids if isinstance(kids, list) else [kids]:
                kid = kid.get_object()
                if not isinstance(kid, dict):
                    continue
                if kid.get("/Type") == "/OBJR":
                    if kid.raw_get("/Obj").idnum in own:
                        found.append((element["/S"], kid["/Obj"]["/Subtype"]))
                else:
                    walk(kid)
        walk(reader.trailer["/Root"]["/StructTreeRoot"])
        return found

    def test_places_are_the_ones_that_are_seen(self):
        """MuPDF finds the link where it was put and goes where it leads, on a page that is turned, moved and enlarged."""
        for rotation in (0, 90, 180, 270):
            for unit in (1, 2):
                with self.subTest(rotation=rotation, unit=unit):
                    data = self.edit(sheet(rotation, unit, box=(30, 50, 240, 340)), dict(Do="blank", At=1, Width=100, Height=100),
                                     dict(Do="link", At=2, Link=dict(Area=[20, 40, 60, 12], Target=dict(Page=2, Place=[100, 150]), Width=2, Color="CC0000", Dashes=[4, 2], Effect="Push", Description="Dorthin\nund zurück")),
                                     dict(Do="link", At=1, Link=dict(Area=[10, 10, 5, 5], Target=dict(Page=2, Area=[100, 150, 40, 20]))))
                    with pymupdf.open(stream=data) as pdf:
                        link, = pdf[1].get_links()
                        self.assertEqual([round(v, 2) for v in link["from"]], [20, 40, 80, 52])
                        self.assertEqual(link["page"], 1)
                    own = self.links(data)[1][0]
                    self.assertEqual((own["Width"], own["Color"], own["Dashes"], own["Effect"], own["Description"]), (2, 0xcc0000, [4, 2], "Push", "Dorthin\nund zurück"))
                    self.assertEqual(own["Bounds"], dict(Left=20, Top=40, Width=60, Height=12))
                    # What is stored are places in the page's own directions.
                    note, = self.notes(data, 1)
                    x, y = {0: (100, 190), 90: (150, 100), 180: (140, 150), 270: (190, 140)}[rotation]
                    self.assertEqual([str(v) for v in note["/Dest"][1:]], [str(v) for v in ("/XYZ", 30 + x // unit, 50 + y // unit, pypdf.generic.NullObject())])
                    self.assertEqual((float(note["/Border"][2]), [float(v) for v in note["/Border"][3]]), (2 / unit, [4 / unit, 2 / unit]))
                    self.assertNotIn("/QuadPoints", note)
                    box = self.notes(data, 0)[0]["/Dest"]
                    self.assertEqual(box[1], "/FitR")
                    self.assertEqual(sorted((float(box[4]) - float(box[2]), float(box[5]) - float(box[3]))), [20 / unit, 40 / unit])

    def test_words_become_links(self):
        body = words(b"(See the annex and) Tj 0 -14 Td (the annex again) Tj")
        steps = [dict(Do="link", Text="the annex", Link=dict(Target=dict(Page=1, Place=[0, 0]))), dict(Do="link", At=1, First=4, Last=20, Link=dict(Target=dict(Address="https://example.org/")))]
        data = self.edit(body, steps[0])
        self.assertEqual(self.report[0]["Steps"], ["Add links"])
        found = self.links(data)[0]
        self.assertEqual([l["Description"] for l in found], ["the annex"] * 2)
        with pymupdf.open(stream=data) as pdf:
            seen = [pymupdf.Rect(w[:4]) for w in pdf[0].get_text("words") if w[4] in ("the", "annex")]
            areas = [pymupdf.Rect(l["from"]) for l in pdf[0].get_links()]
            self.assertEqual(len(seen), 4)
            for i, word in enumerate(seen):
                middle = pymupdf.Point((word.x0 + word.x1) / 2, (word.y0 + word.y1) / 2)
                self.assertEqual([middle in a for a in areas], [i < 2, i >= 2])
        # A link that goes on in the next line has an area in both of them.
        data = self.edit(body, steps[1])
        link, = self.links(data)[0]
        self.assertEqual(len(link["Areas"]), 2)
        self.assertEqual(link["Description"], "the annex and the a")
        note, = self.notes(data)
        self.assertEqual(len(note["/QuadPoints"]), 16)
        self.assertGreaterEqual(Facts(data).root.get("/Version", "/1.7"), "/1.6")
        # What does not stand there makes no step.
        self.edit(body, dict(Do="link", Text="nothing", Link=dict(Target=dict(Page=1))))
        self.assertFalse(self.report[0]["Changed"])

    def test_addresses_lead_where_they_say(self):
        text = [b"See https://example.org/a_(b)?c=d, www.example.com.", b"Mail to ann.lee+x@mail.example.org; not a@b or http:// here.",
                b"(https://example.org/x) \\(www.example.net\\)! ftp://example.org/f.zip"]
        body = words(b"/F 4 Tf " + b" Tj 0 -14 Td ".join(b"(" + t.replace(b"(", b"\\(").replace(b")", b"\\)").replace(b"\\\\", b"\\") + b")" for t in text) + b" Tj")
        data = self.edit(body, dict(Do="addresses"), dict(Do="addresses"))
        self.assertEqual(self.report[1]["Steps"], ["Add links to addresses"])  # There are links already.
        found = self.links(data)[0]
        self.assertEqual([l["Target"]["Address"] for l in found], [
            "https://example.org/a_(b)?c=d", "http://www.example.com/", "mailto:ann.lee+x@mail.example.org", "https://example.org/x", "http://www.example.net/", "ftp://example.org/f.zip"])
        self.assertEqual([l["Description"] for l in found][:3], ["https://example.org/a_(b)?c=d", "www.example.com", "ann.lee+x@mail.example.org"])

    def test_a_change_leaves_the_rest_alone(self):
        source = atlas()
        # The second link leads to another page and to an address after that. Where it stands does not concern this.
        before = self.notes(source)[1]
        data = self.edit(source, dict(Do="relink", At=1, Index=1, Link=dict(Area=[50, 50, 20, 10])))
        self.assertEqual(self.report[0]["Steps"], ["Change link"])
        after = self.notes(data)[1]
        self.assertEqual(Facts(data).links(), Facts(source).links())
        self.assertNotEqual(after["/Rect"], before["/Rect"])
        self.assertEqual({k: str(v) for k, v in after.items() if k not in ("/Rect", "/P")}, {k: str(v) for k, v in before.items() if k not in ("/Rect", "/P")})
        self.assertEqual(self.links(data)[0][1]["Bounds"], dict(Left=50, Top=50, Width=20, Height=10))
        # Another target takes the place of all that it did.
        data = self.edit(source, dict(Do="relink", At=1, Index=1, Link=dict(Target=dict(Page=4))), dict(Do="relink", At=1, Index=0, Link=dict(Target=dict(Address="https://example.org/"), Description="Hinaus")))
        self.assertEqual(Facts(data).links()[0], [["https://example.org/"], [4], [3]])
        self.assertEqual([("/A" in n, "/Dest" in n) for n in self.notes(data)[:3]], [(True, False), (False, True), (False, True)])
        self.assertEqual(self.links(data)[0][0]["Description"], "Hinaus")
        # The same again is no change, and every step can be undone.
        self.edit(source, dict(Do="relink", At=1, Index=0, Link=dict()))
        self.assertFalse(self.report[0]["Changed"])
        back = self.edit(source, dict(Do="relink", At=1, Index=0, Link=dict(Target=dict(Command="Print"), Width=1)), dict(Do="undo"))
        self.assertEqual(self.links(back), self.links(source))

    def test_deleted_links_leave_the_text(self):
        source = atlas()
        data = self.edit(source, dict(Do="unlink", At=1), dict(Do="unlink", At=3, Indices=[0]))
        self.assertEqual(self.report[1]["Steps"], ["Delete link", "Delete links"])
        self.assertEqual(Facts(data).links(), [[], [], [], []])
        self.assertEqual(Facts(data).pages(), Facts(source).pages())
        self.assertEqual([r for r, _ in self.tagged(data, 1)], ["/Form", "/Form"])
        self.assertEqual([len(Facts(data).fields()), Facts(data).outline()], [len(Facts(source).fields()), Facts(source).outline()])
        self.assertEqual(self.links(self.edit(source, dict(Do="unlink", At=1), dict(Do="undo"))), self.links(source))

    def test_what_cannot_be_a_link(self):
        source = atlas()

        def refused(kind, link, step="link", **more):
            self.edit(source, dict(Do=step, At=1, Link=link, **more), fail=kind)
        area = dict(Area=[10, 10, 20, 20])
        for target in (dict(Address="javascript:alert(1)"), dict(Address=""), dict(Address="data:text/html,x"), dict(Path=""), dict(Path="a.pdf", Page=0), dict(Path="a.pdf", Page=1, Named="x"),
                       dict(Command="Next Page"), dict(Command=""), dict(Page=5), dict(Page=0), dict(Page=1, View="Wide"), dict(Page=1, View="FitR"), dict(Page=1, Area=[0, 0, 0, 0]),
                       dict(Page=1, Place=[1e9, 0]), dict(Page=1, Zoom=-1, Place=[0, 0]), dict(Reset=True, Fields=[""]), dict(Address="vbscript:x", Send="Html"),
                       dict(Hide=True, Fields=[]), dict(Script="")):
            with self.subTest(target=target):
                refused("ArgumentException", dict(area, Target=target))
        there = dict(Target=dict(Page=2))
        refused("ArgumentException", there)
        refused("ArgumentException", dict(area))
        for wrong in (dict(Width=-1), dict(Dashes=[0, 0], Width=1), dict(Dashes=[-1], Width=1), dict(Description="a\0b")):
            refused("ArgumentException", area | there | wrong)
        self.edit(source, dict(Do="link", At=5, Link=area | there), fail="ArgumentOutOfRangeException")
        self.edit(source, dict(Do="link", At=1, First=1, Last=0, Text=" ", Link=there), fail="ArgumentException")

    def test_links_need_the_right_to_change_the_document(self):
        step = dict(Do="link", At=1, Link=dict(Area=[10, 10, 20, 20], Target=dict(Page=1)))
        data = encrypted(pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_PERM_ANNOTATE)
        self.edit(data, step, password="reader", fail="UnauthorizedAccessException")
        self.assertEqual(len(self.links(self.edit(data, step, password="owner"), "owner")[0]), 1)
        OfflineTrust.setUpClass()
        self.edit(signing.initial(OfflineTrust.author, 3), step, fail="UnauthorizedAccessException")

    def test_a_revision_keeps_the_file_before_it(self):
        source = atlas()
        data = self.edit(source, dict(Do="link", At=2, Link=dict(Area=[10, 10, 20, 20], Target=dict(Page=1))), dict(Do="unlink", At=1), Revision=True)
        self.assertTrue(data.startswith(source))
        self.assertEqual(Facts(data).links(), [[], [[1]], [[2]], []])


if __name__ == "__main__":
    unittest.main()
