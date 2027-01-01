"""Layers that get other names, that go with everything on them, or that become a part of their pages."""
from io import BytesIO
import unittest

import numpy
import pypdf

import test_pdf as core
from atlas import Facts
from test_comment_editing import sheet
from test_content_editing import elements
from test_flattening import LOOK
from test_hidden_data import Hiding, layer
from test_page_editing import KNOWN
from test_redaction_editing import picture, program, resourced

LAYERS = dict(one=layer(b"One"), two=layer(b"Two"), three=layer(b"Three"))
SETTINGS = b"/OCProperties << /OCGs [@one @two @three] /D << /Name (Default) /Order [@one [(Below) @two] @three] /OFF [@two] >> >>"
NAMES = b"/Properties << /One @one /Two @two /Three @three >>"


def line(text, y, x=20):
    return b"BT /F 10 Tf %d %d Td (%s) Tj ET " % (x, y, text)


def on(name, content):
    return b"/OC /%s BDC %sEMC " % (name, content)


class Layers(Hiding):
    def layers(self, data):
        found = Facts(data).root.get("/OCProperties")
        return [g.get_object()["/Name"] for g in found["/OCGs"]] if found else []

    def words(self, data):
        """Every letter that the page has, on whatever layer."""
        return "".join(pypdf.PdfReader(BytesIO(data)).pages[0].extract_text().split())

    def alike(self, before, after, page=1):
        """Both pictures of the page look the same, on the screen and on paper."""
        for usage in ("View", "Print"):
            for a, b in zip(self.seen(before, usage, page), self.seen(after, usage, page)):
                self.assertLessEqual(numpy.abs(a - b).max(), 1, (page, usage))

    def settled(self, data):
        """Nothing in the file speaks of a layer any more."""
        root = Facts(data).root
        self.assertNotIn("/OCProperties", root)
        self.assertNotIn("BDC", program(data))


class TestLayers(Layers):
    CONTENT = on(b"One", line(b"first", 300)) + on(b"Two", line(b"second", 280) + b"0 0 1 rg 100 100 50 50 re f ") + on(b"Three", line(b"third", 260)) + line(b"always", 240)

    def data(self, content=None, names=NAMES, parts=(), settings=SETTINGS, **more):
        return resourced(names, self.CONTENT if content is None else content, dict(LAYERS, **dict(parts)), catalog=settings, **more)

    def test_names(self):
        data = self.data()
        out = self.edit(data, dict(Do="rename layer", Index=1, To="Zwei – größer"))
        self.assertEqual(self.layers(out), ["One", "Zwei – größer", "Three"])
        self.assertEqual(self.report[0]["Steps"], ["Rename layer"])
        self.assertEqual([tuple(l.values()) for l in self.report[0]["Read"]], [("One", True), ("Zwei – größer", False), ("Three", True)])
        self.alike(data, out)
        # The same name is no step.
        self.edit(data, dict(Do="rename layer", Index=0, To="One"))
        self.assertEqual(self.report[0]["Steps"], [])
        for wrong in (dict(Index=3, To="x"), dict(Index=-1, To="x")):
            self.edit(data, dict(Do="rename layer", Fails="ArgumentOutOfRangeException", **wrong))
        for name in ("", "  ", "x" * 1001):
            self.edit(data, dict(Do="rename layer", Index=0, To=name, Fails="ArgumentException"))

    def test_deleting(self):
        data = self.data()
        # Whether it is shown does not matter.
        for some, words, left in (([0], "secondthirdalways", ["Two", "Three"]), ([1], "firstthirdalways", ["One", "Three"]), ([2, 0], "secondalways", ["Two"]), ([0, 1, 2], "always", [])):
            out = self.edit(data, dict(Do="delete layers", Indices=some))
            self.assertEqual((self.words(out), self.layers(out)), (words, left))
            self.assertEqual("50 50 re" in program(out), 1 not in some)
            self.assertEqual(self.report[0]["Steps"], ["Delete layer" if len(some) == 1 else "Delete layers"])
        self.settled(out)
        # What says more about the layers goes as well. Nobody can switch this one, but it can be deleted.
        more = self.data(settings=SETTINGS.replace(b"/OFF", b"/Locked [@two] /RBGroups [[@one @two] [@one @three]] /OFF"))
        settings = Facts(self.edit(more, dict(Do="delete layers", Indices=[1]))).root["/OCProperties"]["/D"]
        self.assertEqual([g.get_object()["/Name"] for g in settings["/Order"]], ["One", "Three"])
        self.assertEqual([[g.get_object()["/Name"] for g in r] for r in settings["/RBGroups"]], [["One"], ["One", "Three"]])
        for gone in ("/OFF", "/Locked"):
            self.assertNotIn(gone, settings)
        out = self.edit(data, dict(Do="delete layers", Indices=[1]), dict(Do="undo"), dict(Do="redo"))
        self.assertEqual(self.words(out), "firstthirdalways")
        self.edit(data, dict(Do="delete layers", Indices=[0, 3], Fails="ArgumentOutOfRangeException"))
        self.edit(data, dict(Do="delete layers", Indices=[]))
        self.assertEqual(self.report[0]["Steps"], [])

    def test_flattening(self):
        data = self.data()
        out = self.edit(data, dict(Do="flatten layers"))
        self.assertEqual(self.words(out), "firstthirdalways")
        self.settled(out)
        self.alike(data, out)
        # As they are at the moment, not as the file begins.
        out = self.edit(data, dict(Do="flatten layers", Layers={0: False, 1: True}))
        self.assertEqual(self.words(out), "secondthirdalways")
        self.settled(out)
        # The others stay what they are.
        out = self.edit(data, dict(Do="flatten layers", Indices=[0]))
        self.assertEqual((self.words(out), self.layers(out)), ("firstsecondthirdalways", ["Two", "Three"]))
        self.assertEqual(program(out).count("BDC"), 2)
        self.alike(data, out)

    def test_what_depends_on_several_layers(self):
        # Shown if: one of two, all of two, one of them off, all off, an expression.
        kinds = dict(any=b"<< /Type /OCMD /OCGs [@one @two] >>", all=b"<< /Type /OCMD /OCGs [@one @two] /P /AllOn >>", some=b"<< /Type /OCMD /OCGs [@one @two] /P /AnyOff >>",
                     none=b"<< /Type /OCMD /OCGs [@one @two] /P /AllOff >>", rule=b"<< /Type /OCMD /OCGs [@one @two @three] /VE [/And [/Not @one] [/Or @two @three]] >>",
                     lone=b"<< /Type /OCMD /OCGs @one >>", empty=b"<< /Type /OCMD /OCGs [] >>")
        names = b"/Properties << " + b" ".join(b"/%s @%s" % (k.encode(), k.encode()) for k in kinds) + b" >>"
        content = b"".join(on(k.encode(), line(b"%c" % (65 + i), 300 - 15 * i)) for i, k in enumerate(kinds))
        data = self.data(content, names, kinds.items())
        cases = [  # layers that are decided and their states, letters that stay, and those of them that still depend on something
            ({0: True}, "ABCFG", "BC"), ({0: False}, "ACDEG", "ADE"), ({1: True}, "ABCEFG", "BCEF"), ({1: False}, "ACDEFG", "ADEF"),
            ({0: True, 1: True}, "ABFG", ""), ({0: False, 1: False}, "CDEG", "E"), ({0: False, 2: True}, "ACDEG", "AD"), ({0: True, 1: False, 2: True}, "ACFG", "")]
        every = [(a, b, c) for a in (True, False) for b in (True, False) for c in (True, False)]
        shown = {bits: self.shown(data, dict(enumerate(bits))) for bits in every}
        for states, stay, depend in cases:
            with self.subTest(states=states):
                out = self.edit(data, dict(Do="flatten layers", Indices=list(states), Layers=states))
                self.assertEqual(self.words(out), stay)
                self.assertEqual(program(out).count("BDC"), len(depend))
                # Whatever the other layers are, the page shows what it has shown.
                others = [i for i in range(3) if i not in states]
                for bits in every:
                    if others and all(bits[i] == s for i, s in states.items()) and len({bits[i] for i in others}) == 1:
                        self.assertEqual(self.shown(out, {n: bits[i] for n, i in enumerate(others)}), shown[bits], bits)

    def shown(self, data, states):
        """The letters of a page with some layers on and others off."""
        return self.words(self.edit(data, dict(Do="flatten layers", Layers=states)))

    def test_forms_pictures_and_comments(self):
        parts = dict(form=core.stream(b"0 0 1 rg 0 0 50 50 re f BT /F 10 Tf 0 3 Td (Inside) Tj ET " + on(b"Three", line(b"deep", 20, 0)), b"/Type /XObject /Subtype /Form /BBox [0 0 60 60] /OC @one /Resources << /Font << /F @font >> /Properties << /Three @three >> >>"),
                     image=picture(2, 2, bytes(12), b"/ColorSpace /DeviceRGB /BitsPerComponent 8 /OC @two"), look=LOOK,
                     note=b"<< /Type /Annot /Subtype /Square /Rect [150 300 158 308] /F 4 /Contents (A note) /OC @one /AP << /N @look >> >>",
                     more=b"<< /Type /Annot /Subtype /Square /Rect [170 300 178 308] /F 4 /Contents (Another) /OC @two /AP << /N @look >> >>",
                     link=b"<< /Type /Annot /Subtype /Link /Rect [10 10 50 20] /A << /S /SetOCGState /State [/Toggle @one @three] >> >>")
        data = self.data(line(b"Text", 330) + b"q 1 0 0 1 20 200 cm /Fm Do Q q 20 0 0 20 20 150 cm /Im Do Q", NAMES + b" /XObject << /Fm @form /Im @image >>", parts.items(), entries=b"/Annots [@note @more @link]")
        out = self.edit(data, dict(Do="flatten layers", Indices=[0, 1]))
        self.assertEqual((self.words(out), self.layers(out)), ("TextInsidedeep", ["Three"]))
        page = pypdf.PdfReader(BytesIO(out)).pages[0]
        self.assertEqual([a.get_object().get("/Contents") for a in page["/Annots"]], ["A note", None])
        self.assertTrue(all("/OC" not in a.get_object() for a in page["/Annots"]))
        # What a button switches is only what is left.
        self.assertEqual([getattr(s.get_object(), "get", lambda _: s)("/Name") for s in page["/Annots"][1].get_object()["/A"]["/State"]], ["/Toggle", "Three"])
        self.assertEqual(program(out).count("Do"), 1)
        self.assertNotIn("/OC", page["/Resources"]["/XObject"]["/Fm"].get_object())
        self.alike(data, out)
        out = self.edit(data, dict(Do="delete layers", Indices=[0]))
        self.assertEqual((self.words(out), self.layers(out)), ("Text", ["Two", "Three"]))
        self.assertEqual([a.get_object().get("/Contents") for a in pypdf.PdfReader(BytesIO(out)).pages[0]["/Annots"]], ["Another", None])

    def test_patterns_masks_and_looks(self):
        inner = b"/Resources << /Font << /F @font >> /Properties << /One @one /Two @two >> >>"
        draw = on(b"One", b"1 0 0 rg 0 0 5 5 re f ") + on(b"Two", b"0 0 1 rg 5 5 5 5 re f ")
        parts = dict(cell=core.stream(draw, b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 " + inner),
                     mask=core.stream(b"/OC /One BDC 1 g 20 20 60 60 re f EMC /OC /Two BDC 1 g 100 20 60 60 re f EMC", b"/Type /XObject /Subtype /Form /BBox [0 0 300 300] /Group << /S /Transparency /CS /DeviceGray >> " + inner),
                     look=core.stream(draw + on(b"Two", b"BT /F 8 Tf (Hidden) Tj ET "), b"/Type /XObject /Subtype /Form /BBox [0 0 10 10] " + inner),
                     note=b"<< /Type /Annot /Subtype /Stamp /Rect [150 300 180 330] /F 4 /Contents (A stamp) /AP << /N @look >> >>")
        data = self.data(b"/Pattern cs /P scn 20 200 60 60 re f q /G gs 0 0.5 0 rg 0 0 200 100 re f Q",
                         b"/Pattern << /P @cell >> /ExtGState << /G << /SMask << /S /Luminosity /G @mask >> >> >>", parts.items(), entries=b"/Annots [@note]")
        for some in (None, [0], [1]):
            out = self.edit(data, dict(Do="flatten layers", Indices=some))
            self.alike(data, out)
        out = self.edit(data, dict(Do="delete layers", Indices=[0, 1]))
        # Nothing of it is left, neither in the cell nor in the mask, and the comment shows nothing.
        for picture in self.seen(out, "View"):
            self.assertEqual(int(numpy.abs(picture - 255).max()), 0)

    def test_state_goes_on_behind_a_layer(self):
        # A color, a place and a font that are set on a layer hold behind it.
        content = b"BT /F 10 Tf 20 300 Td (Before) Tj /OC /Two BDC 1 0 0 rg /F 14 Tf 0 -20 Td (Hidden) Tj EMC 0 -20 Td (Behind) Tj ET /OC /Two BDC 1 0 0 1 50 0 cm 0 0 5 5 re W n EMC 0 0 1 rg 0 0 20 20 re f"
        data = self.data(content)
        for step in (dict(Do="flatten layers"), dict(Do="delete layers", Indices=[1])):
            out = self.edit(data, step)
            self.assertNotIn("Hidden", self.words(out))
            self.alike(data, out)

    def test_tags(self):
        content = on(b"One", b"/P << /MCID 0 >> BDC " + line(b"stays", 300) + b"EMC ") + b"/P << /MCID 1 >> BDC " + on(b"Two", line(b"goes", 280)) + b"EMC "
        parts = dict(tree=b"<< /Type /StructTreeRoot /K [@document] /ParentTree << /Nums [0 [@a @b]] >> /ParentTreeNextKey 1 >>", document=b"<< /Type /StructElem /S /Document /P @tree /K [@a @b] >>",
                     a=b"<< /Type /StructElem /S /P /P @document /Pg @page /K [0] >>", b=b"<< /Type /StructElem /S /P /P @document /Pg @page /K [1] >>")
        data = self.data(content, parts=parts.items(), settings=SETTINGS + b"/MarkInfo << /Marked true >> /StructTreeRoot @tree", entries=b"/StructParents 0")
        out = self.edit(data, dict(Do="flatten layers"))
        self.assertEqual(self.words(out), "stays")
        self.assertEqual(program(out).count("BDC"), 1)
        self.assertEqual([(e[0], e[2]) for e in elements(out)], [("P", [0])])

    def test_what_cannot_be(self):
        self.edit(sheet(content=line(b"x", 10)), dict(Do="flatten layers"))
        self.assertEqual(self.report[0]["Steps"], [])
        self.edit(sheet(content=line(b"x", 10)), dict(Do="delete layers", Indices=[0], Fails="ArgumentOutOfRangeException"))


if __name__ == "__main__":
    unittest.main()
