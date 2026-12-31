"""Fields and comments that become a part of their pages in an editing session."""
from io import BytesIO
import json
import unittest

import numpy
from PIL import ImageChops
import pymupdf
import pypdf

import test_pdf as core
from atlas import Facts, atlas, words
from test_access_rights import encrypted
from test_comment_editing import PENDING, Commenting, kinds, sheet
from test_form_editing import KINDS, STARS, Forming
from test_page_editing import KNOWN, section
import test_signature_changes as signing
from test_signature_writing import ProviderFixtures

LOOK = core.stream(b"0 0 1 rg 0 0 8 8 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 8 8] /Resources << >>")


def drawn(data, page=0, scale=2):
    """The page with everything on it as MuPDF shows it."""
    with pymupdf.open(stream=data) as file:
        p = file[page].get_pixmap(matrix=pymupdf.Matrix(scale, scale), colorspace=pymupdf.csRGB, alpha=False)
        return numpy.frombuffer(p.samples, numpy.uint8).reshape(p.height, p.width, 3).astype(int)


def noted(*notes, content=b"", more=None, **options):
    """A page with annotations."""
    return sheet(content=content, entries=b"/Annots [%s]" % b" ".join(b"@n%d" % i for i in range(len(notes))), extra=dict(
        {f"n{i}": b"<< /Type /Annot %s >>" % note for i, note in enumerate(notes)}, look=LOOK, **(more or {})), **options)


class Flat(Forming, Commenting):
    def flatten(self, data, tolerance=10, scale=2, **more):
        """The file with fields and comments in the pages, which look as before."""
        options = {k: more.pop(k) for k in ("Fields", "Comments", "Names", "Pages", "AsPrinted") if k in more}
        out = self.edit(data, dict(Do="flatten", Flat=options, Most=more.pop("count", 0)), **more)
        if tolerance is not None:
            for page in range(len(Facts(data).reader.pages)):
                before, after = drawn(data, page, scale), drawn(out, page, scale)
                self.assertEqual(before.shape, after.shape)
                self.assertLessEqual(numpy.abs(before - after).max(), tolerance, f"page {page + 1}")
        return out

    @staticmethod
    def annotations(data, page=0):
        return [a.get_object()["/Subtype"][1:] for a in pypdf.PdfReader(BytesIO(data)).pages[page].get("/Annots", [])]

    @staticmethod
    def text(data, page=0):
        """The words of the page itself."""
        with pymupdf.open(stream=data) as file:
            return " ".join(pymupdf.TextPage(file[page].get_displaylist(annots=0).get_textpage()).extractText().split())


class TestFlattening(ProviderFixtures, Flat):
    def test_fields_of_every_kind(self):
        # MuPDF shows a place for a signature in its own way.
        given = [f for f, _ in KINDS if f["Kind"] != "Signature"]
        for rotation, unit in ((0, 1), (90, 1), (180, 1.5), (270, 1)):
            with self.subTest(rotation=rotation, unit=unit):
                data = self.edit(sheet(rotation, unit, content=b"BT /F 10 Tf 20 5 Td (Page) Tj ET"), dict(Do="field", At=1, Fields=given), expected=STARS)
                self.assertEqual(self.text(data), "Page")
                out = self.flatten(data, count=len(given))
                self.assertEqual(self.report[0]["Steps"], ["Flatten"])
                self.assertEqual(self.annotations(out), [])
                self.assertNotIn("/AcroForm", Facts(out).root)
                shown = self.text(out)
                for said in ("Page", "J\u00f6rg", "Eins Zwei", "\u00d6sterreich", "something else", "Mo Di Mi", "Weiter", "1.234,50 \u20ac", "65,50 \u20ac", "1.300,00 \u20ac"):
                    self.assertIn(said, shown)
                back = self.edit(data, dict(Do="flatten"), dict(Do="undo"), expected=STARS)
                self.assertEqual(len(self.controls(back)[0]), len(given))
        data = self.edit(sheet(), dict(Do="field", At=1, Field=KINDS[-1][0]))
        self.assertEqual(ImageChops.difference(self.drawn(data), self.drawn(self.flatten(data, None))).getbbox(), None)

    def test_what_is_seen_and_what_is_printed(self):
        boxes = [dict(Kind="Text", Name=view, Area=[20, 20 + 20 * i, 80, 14], Value=view, Visibility=view) for i, view in enumerate(("Everywhere", "ScreenOnly", "PrintOnly", "Hidden"))]
        notes = [dict(Kind="TextBox", Area=[120, 20, 100, 14], Text="Printed"), dict(Kind="TextBox", Area=[120, 40, 100, 14], Text="Shown", Printed=False), dict(Kind="TextBox", Area=[120, 60, 100, 14], Text="Nothing", Hidden=True)]
        data = self.edit(sheet(), dict(Do="field", At=1, Fields=boxes), dict(Do="comment", At=1, Several=notes))
        for printed, seen in ((False, "Everywhere ScreenOnly Printed Shown"), (True, "Everywhere PrintOnly Printed")):
            out = self.flatten(data, None, AsPrinted=printed, count=7)
            self.assertEqual(sorted(self.text(out).split()), sorted(seen.split()))
            self.assertEqual(self.annotations(out), [])
            self.gone(out, *({"Everywhere", "ScreenOnly", "PrintOnly", "Hidden", "Printed", "Shown", "Nothing"} - set(seen.split())))

    def gone(self, data, *texts):
        with pymupdf.open(stream=data) as file:
            held = b"\n".join(file.xref_object(n, compressed=True).encode("utf-8", "replace") for n in range(1, file.xref_length()))
        for text in texts:
            for form in (text.encode(), text.encode("utf-16-be")):
                self.assertNotIn(form, held)

    def test_some_fields_or_pages(self):
        data = atlas()
        out = self.flatten(data, Fields=True, Pages=[1], count=2)
        facts = Facts(out)
        self.assertEqual(facts.fields(), {"name": ("Ann", [2]), "choice": ("/No", [3]), "only": ("one", [2]), "button": (None, [4])})
        self.assertEqual(facts.links(), Facts(data).links())
        # The box on the other page still belongs to the form.
        self.assertEqual(Facts(self.edit(out, dict(Do="fill", Name="name", Values=["Bob"]))).fields()["name"][0], "Bob")
        out = self.flatten(data, Names=["name", "button"], count=3)
        self.assertEqual(Facts(out).fields(), {"choice": ("/No", [1, 3]), "only": ("one", [2])})
        out = self.flatten(data)
        self.assertEqual([self.annotations(out, i) for i in range(4)], [["Link"] * 3, [], ["Link"], []])
        self.assertNotIn("/AcroForm", Facts(out).root)
        self.edit(data, dict(Do="flatten", Flat=dict(Names=["nobody"])), fail="no field or group with the name nobody")
        self.edit(data, dict(Do="flatten", Flat=dict(Pages=[9])), fail="Expected page numbers from 1 to 4")

    def test_comments_of_every_kind(self):
        # The text of an open note is no part of its look.
        given = [dict(k, Open=False) if k["Kind"] == "Note" else k for k in kinds(self.out) if k["Kind"] != "Redaction"]
        data = self.edit(sheet(content=b"BT /F 10 Tf 20 5 Td (Page) Tj ET"), dict(Do="author", Text="Bob"), dict(Do="comment", At=1, Several=given), dict(Do="link", At=1, Link=dict(Area=[150, 300, 40, 12], Target=dict(Address="https://example.org/"))),
                         dict(Do="reply", At=1, Index=0, Text="An answer"), dict(Do="state", At=1, Index=0, Text="Accepted"))
        out = self.flatten(data, 32, count=len(given))
        self.assertLessEqual(max(high for _, high in ImageChops.difference(self.drawn(data), self.drawn(out)).getextrema()), 2)
        self.assertEqual(self.annotations(out), ["Link"])
        for said in ("Ein Rahmen, dessen Text umbricht", "Hinweis", "12 cm", "Gepr\u00fcft"):
            self.assertIn(said, self.text(out))
        self.gone(out, "An answer", "Bitte", "Zahlen")
        # A mark is no removal yet, and it would not be one if it was a part of the page.
        marked = self.edit(data, dict(Do="comment", At=1, Comment=dict(Kind="Redaction", Areas=[[20, 320, 60, 12]])), expected={PENDING})
        self.assertEqual(self.annotations(self.flatten(marked, 32, expected={PENDING})), ["Link", "Redact"])
        fields = self.edit(data, dict(Do="field", At=1, Field=dict(Kind="Text", Name="a", Area=[150, 320, 60, 12], Value="x")))
        self.assertEqual(self.annotations(self.flatten(fields, Comments=False, count=1)), self.annotations(data))
        self.assertEqual(self.annotations(self.flatten(fields, 32, Fields=False)), ["Link", "Widget"])
        self.assertEqual(self.controls(self.flatten(fields, 32, Fields=False))[0][0]["Value"], "x")

    def test_looks_that_programs_have_to_draw(self):
        # Without a stored look, or with one that is not up to date.
        square = b"/Subtype /Square /Rect [20 20 60 50] /C [1 0 0] /IC [1 1 0] /BS << /W 2 >> /F 4"
        field = b"/Subtype /Widget /FT /Tx /T (a) /V (New) /Rect [20 60 100 80] /F 4 /DA (/F 10 Tf 0 g) %s"
        form = b"/AcroForm << /Fields [@n1] /DR << /Font << /F @font >> >> %s >>"
        for more, need in ((b"", b""), (b"/AP << /N @look >>", b"/NeedAppearances true")):
            data = noted(square, field % more, catalog=form % need)
            out = self.flatten(data, None, count=2)
            self.assertEqual(self.text(out), "New")
            shown = drawn(out, scale=1)
            self.assertEqual([shown[y, x].tolist() for x, y in ((40, 305), (21, 305), (22, 278))], [[255, 255, 0], [255, 0, 0], [255, 255, 255]])
        out = self.flatten(noted(field % b"/AP << /N @look >>", catalog=form.replace(b"@n1", b"@n0") % b""))
        self.assertEqual(drawn(out, scale=1)[270, 60].tolist(), [0, 0, 255])
        # A look may take its fonts from the form.
        poor = core.stream(b"BT /F 12 Tf 2 2 Td (Hello) Tj ET", b"/BBox [0 0 80 20]")
        out = self.flatten(noted(field % b"/AP << /N @poor >>", catalog=form.replace(b"@n1", b"@n0") % b"", more=dict(poor=poor)), None)
        self.assertEqual(self.text(out), "Hello")

    def test_layers_and_blending(self):
        note = b"/Subtype /Square /Rect [20 20 60 50] /AP << /N @look >> /F 4 "
        layers = b"/OCProperties << /OCGs [@on @off] /D << /Order [@on @off] /OFF [@off] >> >>"
        parts = dict(on=b"<< /Type /OCG /Name (On) >>", off=b"<< /Type /OCG /Name (Off) >>")
        data = noted(note + b"/OC @on", note.replace(b"[20 20 60 50]", b"[70 20 110 50]") + b"/OC @off", catalog=layers, more=parts)
        out = self.flatten(data)
        with pymupdf.open(stream=out) as file:
            file.xref_set_key(file.pdf_catalog(), "OCProperties/D/OFF", "[]")
            self.assertEqual(drawn(file.tobytes(), scale=1)[300, 90].tolist(), [0, 0, 255])
        data = noted(note + b"/BM /Multiply", content=b"1 1 0 rg 0 0 240 340 re f", modern=True)
        out = self.flatten(data, None, expected=KNOWN)
        self.assertEqual(drawn(out, scale=1)[300, 40].tolist(), [0, 0, 0])

    def test_actions_forget_what_is_gone(self):
        # An action can hide comments and fields, by their place or by the name of a field.
        note = b"/Subtype /Square /Rect [%d 20 60 50] /AP << /N @look >> /F 4"
        data = noted(note % 20, note % 30, b"/Subtype /Link /Rect [100 20 120 40] /A << /S /Hide /T @n0 >>",
                     b"/Subtype /Link /Rect [130 20 150 40] /A << /S /Hide /T [@n0 @n1] /Next << /S /GoTo /D [@page /Fit] >> >>",
                     catalog=b"/OpenAction << /S /Hide /T [@n1 @n3] >>")
        out = self.flatten(data, None, count=2)
        root = Facts(out).root
        self.assertEqual(root["/OpenAction"]["/T"], [root["/Pages"]["/Kids"][0]["/Annots"][0]])
        self.assertEqual(Facts(out).links(), [[[1]]])
        out = self.edit(data, dict(Do="uncomment", At=1, Indices=[0]))
        self.assertEqual(Facts(out).links(), [[["/Hide", 1]]])
        self.assertEqual(len(Facts(out).root["/Pages"]["/Kids"][0]["/Annots"][1]["/A"]["/T"]), 1)

    def test_notes_stand_upright(self):
        for rotation in (0, 90, 180, 270):
            data = self.edit(sheet(rotation), dict(Do="comment", At=1, Comment=dict(Kind="Note", Place=[50, 60], Text="x")))
            self.flatten(data, count=1)

    def test_tags_have_the_content(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                known = KNOWN if modern else set()
                data = self.edit(atlas(modern), dict(Do="comment", At=1, Several=[
                    dict(Kind="TextBox", Area=[20, 60, 60, 14], Text="Boxed"), dict(Kind="Stamp", Area=[20, 90, 40, 14], Label="Draft", Text="A stamp"),
                    dict(Kind="Stamp", Area=[20, 120, 40, 14], Label="Final"), dict(Kind="Highlight", Areas=[[20, 150, 30, 10]])]), expected=known)
                out = self.flatten(data, expected=known)
                facts = Facts(out)
                self.assertEqual(facts.tags(), ["Document", ["Sect", ["P", 1], ["Link", "link1"], ["Link", "link2"], ["Link", "link3"], ["Form", 1], ["Form", 1], ["P", 1], ["Figure", 1]],
                                                ["Sect", ["P", 2], ["Form", 2], ["Form", 2]], ["Sect", ["P", 3], ["Link", "link4"], ["Form", 3]], ["Sect", ["P", 4], ["Form", 4]]])
                found = {}

                def walk(node):
                    node = node.get_object()
                    if not isinstance(node, dict):
                        return
                    if node.get("/S") in ("/Form", "/Figure"):
                        self.assertEqual(node["/A"][0]["/O"] if isinstance(node["/A"], list) else node["/A"]["/O"], "/Layout")
                        found[str(node["/Alt"])] = node["/A"][1] if isinstance(node["/A"], list) else None
                    kids = node.get("/K", [])
                    for kid in kids if isinstance(kids, list) else [kids]:
                        walk(kid)
                walk(facts.root["/StructTreeRoot"]["/K"])
                checked = "/Checked" if modern else "/checked"
                self.assertEqual(found, {
                    "name1": {"/O": "/PrintField", "/Role": "/tv", "/Desc": "name"}, "name2": {"/O": "/PrintField", "/Role": "/tv", "/Desc": "name"},
                    "only": {"/O": "/PrintField", "/Role": "/tv", "/Desc": "only"}, "button": {"/O": "/PrintField", "/Role": "/pb", "/Desc": "button"},
                    "yes": {"/O": "/PrintField", "/Role": "/rb", checked: "/off", "/Desc": "choice"}, "no": {"/O": "/PrintField", "/Role": "/rb", checked: "/on", "/Desc": "choice"}, "A stamp": None})
                self.source.write_bytes(out)
                read = json.loads(core.probe("inspect", self.source, "1", timeout=30).stdout)
                self.assertIn("Boxed", json.dumps(read))

    def test_rights(self):
        data = self.edit(sheet(), dict(Do="comment", At=1, Comment=dict(Kind="Note", Place=[50, 60], Text="x")))
        step = dict(Do="flatten")
        self.edit(encrypted(4, -44 & ~8, data), step, password="reader", fail="UnauthorizedAccessException")
        self.edit(signing.initial(self.author, 3), step, fail="UnauthorizedAccessException")
        self.assertEqual(self.report[0]["Changed"], True)
        self.edit(sheet(), step)
        self.assertEqual(self.report[0]["Changed"], False)


if __name__ == "__main__":
    unittest.main()
