"""What lies above and what lies below on a page: to the front, to the back, and step by step."""
from collections import Counter
from io import BytesIO
import unittest

import numpy
import pypdf

import test_content_editing as contents
from test_content_editing import GROUND, LINES, SEAL, Content, elements, scene, tagged
from test_redaction_editing import letters, program, strings
import test_pdf as core

RED, GREEN, BLUE = b"1 0 0 rg 20 200 60 60 re f\n", b"0 1 0 rg 50 220 60 60 re f\n", b"0 0 1 rg 65 180 60 60 re f\n"
COLORS = {(255, 0, 0): "R", (0, 255, 0): "G", (0, 0, 255): "B", (255, 255, 255): "-"}


class Order(Content):
    def over(self, data, *points, page=1):
        """The colors at places of the page, the same for both libraries."""
        found = ["".join(COLORS.get(tuple(shown[y, x]), "?") for x, y in points) for shown in self.pixels(data, page)]
        self.assertEqual(found[0], found[1])
        return found[0]

    def alike(self, before, after, most=3):
        for old, new in zip(self.pixels(before), self.pixels(after)):
            self.assertLessEqual(numpy.abs(old - new).max(), most)

    def places(self, data):
        return [(i["Kind"], [round(v) for v in i["Area"]], i.get("Text")) for i in self.items(data)]


class TestOrder(Order):
    # Where red and green, green and blue, red and blue, and all three lie above each other.
    POINTS = ((55, 85), (100, 115), (70, 130), (70, 110))

    def test_three_boxes(self):
        data = scene(RED + GREEN + BLUE)
        self.assertEqual(self.over(data, *self.POINTS), "GBBB")
        for step, some, seen in (("front", [0], "RBRR"), ("front", [1], "GGBG"), ("front", [0, 1], "GGRG"), ("back", [2], "GGRG"), ("back", [1], "RBBB"), ("back", [1, 2], "RBRR"),
                                 ("forward", [0], "RBBB"), ("forward", [1], "GGBG"), ("backward", [2], "GGBG"), ("backward", [1], "RBBB"), ("forward", [0, 1], "GGRG"), ("backward", [1, 2], "RBRR")):
            with self.subTest(step=step, some=some):
                out = self.edit(data, dict(Do=step, At=1, Indices=some))
                self.assertEqual(self.over(out, *self.POINTS), seen)
                self.assertEqual(self.report[0]["Steps"], [("Bring" if step in ("front", "forward") else "Send") + (" drawing " if len(some) == 1 else " items ") +
                                                          dict(front="to front", back="to back", forward="forward", backward="backward")[step]])
                # Nothing is written twice.
                self.assertEqual(program(out).count(" re"), 3)
        # Two steps are as good as one to the front, and the third one is none.
        out = self.edit(data, dict(Do="forward", At=1, Indices=[0]), dict(Do="forward", At=1, Indices=[1]), dict(Do="forward", At=1, Indices=[2]))
        self.assertEqual(self.over(out, *self.POINTS), "RBRR")
        self.assertEqual(len(self.report[2]["Steps"]), 2)
        out = self.edit(data, dict(Do="front", At=1, Indices=[0]), dict(Do="undo"), dict(Do="redo"))
        self.assertEqual(self.over(out, *self.POINTS), "RBRR")

    def test_what_is_there_already_is_no_step(self):
        data = scene(RED + GREEN + BLUE + b"0 g 180 20 20 20 re f")
        for step, some in (("front", [3]), ("front", [2, 3]), ("front", [0, 1, 2, 3]), ("back", [0]), ("back", [0, 1]), ("forward", [3]), ("forward", [2]), ("backward", [0]), ("backward", [3])):
            self.edit(data, dict(Do=step, At=1, Indices=some))
            self.assertEqual(self.report[0]["Steps"], [], (step, some))

    def test_everything_to_the_front_and_back_again(self):
        data = scene(contents.TestMoving.ALL, contents.TestMoving.PARTS, **contents.TestMoving.NAMES)
        before = self.places(data)
        # A drawing that is seen through letters goes with them, and the line below a word goes with its text.
        along = {0: [0], 1: [1, 2], 3: [3], 4: [4], 7: [7], 10: [10], 11: [11], 12: [12], 15: [15, 16]}
        for index, some in along.items():
            for step, back in (("front", "front"), ("back", "back")):
                with self.subTest(item=index, step=step):
                    out = self.edit(data, dict(Do=step, At=1, Indices=[index]))
                    rest = [i for i in range(len(before)) if i not in some]
                    order = rest + some if step == "front" else some + rest
                    self.assertEqual(self.places(out), [before[i] for i in order])
                    self.assertEqual(Counter(l[0] for l in letters(out)), Counter(l[0] for l in letters(data)))
                    # Once all the others have gone the same way, everything is as it was.
                    others = [order.index(i) for i in range(len(before)) if (i > some[-1] if step == "front" else i < some[0])]
                    if others:
                        again = self.edit(out, dict(Do=back, At=1, Indices=others))
                        self.assertEqual(self.places(again), before)
                        self.alike(data, again)

    def test_states_that_are_set_far_away(self):
        # Color, line width, font, place and clip path are set once for everything.
        content = (b"2 0 0 2 0 0 cm 1 0 0 rg 0 0 1 RG 3 w BT /T 10 Tf ET 10 90 60 60 re W n 15 100 20 20 re B 0 1 0 rg 25 110 20 20 re B BT 12 120 Td (Red or green) Tj ET 1 0 0 rg 30 95 20 20 re f")
        data = scene(content)
        for index in range(4):
            out = self.edit(data, dict(Do="front", At=1, Indices=[index]))
            self.assertEqual([i[:2] for i in self.places(out)], [self.places(data)[i][:2] for i in [*(i for i in range(4) if i != index), index]])
            again = self.edit(out, dict(Do="front", At=1, Indices=list(range(index, 3))))
            self.alike(data, again)
            self.assertEqual(self.texts(again), ["Red or green"])

    def test_one_of_several_paragraphs_in_a_text(self):
        # One string shows words of two paragraphs, which stand side by side.
        content = (b"BT /T 10 Tf 12 TL 20 300 Td [(Left column) -4000 (Right column)] TJ T* [(goes on here) -3332 (goes on there)] TJ ET 0.8 1 0.8 rg 15 280 60 35 re f 1 0.8 0.8 rg 100 280 75 35 re f")
        data = scene(content)
        self.assertEqual(self.texts(data), ["Left column goes on here", "Right column goes on there"])
        out = self.edit(data, dict(Do="front", At=1, Indices=[0]))
        self.assertEqual(self.places(out)[-1][2], "Left column goes on here")
        self.assertEqual(sorted(letters(out)), sorted(letters(data)))
        # Nothing is there twice, not even out of sight.
        for both in (data, out):
            self.assertEqual(sorted("".join(pypdf.PdfReader(BytesIO(both)).pages[0].extract_text().split())), sorted("LeftcolumngoesonhereRightcolumngoesonthere"))
        for shown in self.pixels(out):
            # The left one can be read now, and the right one is still covered.
            self.assertLess(shown[28:52, 20:75].min(), 120)
            self.assertGreater(shown[28:52, 101:168].min(), 200)

    def test_parts_of_a_form(self):
        form = core.stream(RED + GREEN + b"BT /F 10 Tf 0 g 24 205 Td (In the form) Tj ET", b"/Type /XObject /Subtype /Form /BBox [0 0 240 340] /Resources << /Font << /F @text >> >>")
        data = scene(b"/Fm Do " + BLUE, dict(form=form), forms=b"/Fm @form")
        out = self.edit(data, dict(Do="front", At=1, Indices=[0]))
        self.assertEqual(self.over(out, *self.POINTS), "RBRR")
        # Two forms have taken the place of the one.
        with_forms = [x for x in pypdf.PdfReader(BytesIO(out)).pages[0]["/Resources"]["/XObject"] if x != "/Im"]
        self.assertEqual(len(with_forms), 2)
        self.assertEqual(sum(s.count(b"60 60 re") for s in strings(out)), 3)
        self.assertEqual("".join(l[0] for l in letters(out)), "In the form")
        # Another page that draws the same form keeps it.
        out = self.edit(data, dict(Do="duplicate", Pages=[1], At=2), dict(Do="front", At=1, Indices=[0]))
        self.assertEqual((self.over(out, *self.POINTS), self.over(out, *self.POINTS, page=2)), ("RBRR", "GBBB"))

    def test_tags_follow(self):
        # One piece of content is a picture with its caption, another one a form of its own.
        content = b"/Figure << /MCID 0 /Alt (Both) >> BDC " + SEAL + b"BT /T 10 Tf 20 170 Td (Caption) Tj ET EMC /P << /MCID 1 >> BDC BT /T 10 Tf 25 185 Td (Above the picture) Tj ET EMC /P << /MCID 2 >> BDC EMC"
        data = tagged(content, (b"Figure", b"/Alt (Said)", [0]), (b"P", b"", [1]), (b"P", b"", [2]))
        out = self.edit(data, dict(Do="front", At=1, Indices=[0]))
        self.assertEqual([i[0] for i in self.places(out)], ["text", "text", "picture"])
        found = elements(out)
        self.assertEqual([(e[0], e[2]) for e in found], [("Figure", [0, 3]), ("P", [1]), ("P", [2])])
        self.assertEqual(found[0][1]["/Alt"], "Said")
        text = program(out)
        self.assertEqual([text.count(f"/MCID {n}") for n in range(4)], [1, 1, 1, 1])
        self.assertNotIn("Both", text)
        root = pypdf.PdfReader(BytesIO(out)).root_object["/StructTreeRoot"]
        entries = root["/ParentTree"]["/Nums"][1].get_object()
        self.assertEqual([e.idnum for e in (entries[0], entries[3])], [root["/K"][0]["/K"][0].idnum] * 2)
        # The whole of a piece keeps its number.
        out = self.edit(data, dict(Do="front", At=1, Indices=[0, 1]))
        self.assertEqual([(e[0], e[2]) for e in elements(out)], [("Figure", [0]), ("P", [1]), ("P", [2])])

    def test_tags_within_a_form(self):
        form = core.stream(b"/P << /MCID 0 >> BDC BT /F 10 Tf 20 300 Td (One) Tj ET EMC /P << /MCID 1 >> BDC BT /F 10 Tf 20 280 Td (Two) Tj ET EMC",
                           b"/Type /XObject /Subtype /Form /StructParents 1 /BBox [0 0 240 340] /Resources << /Font << /F @text >> >>")
        parts = dict(form=form, tree=b"<< /Type /StructTreeRoot /K [@document] /ParentTree << /Nums [1 [@a @b]] >> /ParentTreeNextKey 2 >>", document=b"<< /Type /StructElem /S /Document /P @tree /K [@a @b] >>",
                     a=b"<< /Type /StructElem /S /P /P @document /Pg @page /K [<< /Type /MCR /Pg @page /Stm @form /MCID 0 >>] >>",
                     b=b"<< /Type /StructElem /S /P /P @document /Pg @page /K << /Type /MCR /Pg @page /Stm @form /MCID 1 >> >>")
        data = scene(b"/Fm Do " + RED, parts, forms=b"/Fm @form", catalog=b"/MarkInfo << /Marked true >> /Lang (en) /StructTreeRoot @tree")
        out = self.edit(data, dict(Do="front", At=1, Indices=[0]))
        reader = pypdf.PdfReader(BytesIO(out))
        said, tree = [], dict(zip(*[iter(reader.root_object["/StructTreeRoot"]["/ParentTree"]["/Nums"])] * 2))
        for element in reader.root_object["/StructTreeRoot"]["/K"][0]["/K"]:
            kids = element.get_object()["/K"]
            for kid in kids if isinstance(kids, list) else [kids]:
                stream = kid.get_object()["/Stm"].get_object()
                content = stream.get_data().decode("latin-1")
                number = kid.get_object()["/MCID"]
                self.assertEqual(tree[stream["/StructParents"]].get_object()[number].idnum, element.idnum)
                said.append((content.split(f"/MCID {number}")[1].split("(")[1].split(")")[0]))
        self.assertEqual(said, ["One", "Two"])

    def test_what_nobody_sees_stays_where_it_is(self):
        # A text without a color belongs to a drawing for who searches it. It stands in the same part of the program.
        data = scene(BLUE + b"q " + RED + b"/Clear gs BT /T 10 Tf 25 205 Td (Searched) Tj ET Q " + GREEN, dict(clear=b"<< /ca 0 >>"), resources=b"/ExtGState << /Clear @clear >>")
        for index, order in ((1, ["drawing", "Searched", "drawing", "drawing"]), (2, ["drawing", "drawing", "drawing", "Searched"])):
            out = self.edit(data, dict(Do="front", At=1, Indices=[index]))
            self.assertEqual([i[2] or i[0] for i in self.places(out)], order)
            self.assertEqual(pypdf.PdfReader(BytesIO(out)).pages[0].extract_text().split(), ["Searched"])

    def test_links_and_comments_stay(self):
        link = b"<< /Type /Annot /Subtype /Link /Border [0 0 0] /Rect [20 290 120 312] /A << /S /URI /URI (http://example.org/) >> >>"
        data = scene(GROUND + LINES, dict(link=link), entries=b"/Annots [@link]")
        out = self.edit(data, dict(Do="back", At=1, Indices=[1]))
        self.assertEqual([a.get_object()["/Rect"] for a in pypdf.PdfReader(BytesIO(out)).pages[0]["/Annots"]], [[20, 290, 120, 312]])
        self.assertEqual([i[0] for i in self.places(out)], ["text", "drawing"])

    def test_programs_that_do_not_end_well(self):
        # Something is still open at the end, or is closed more often than opened.
        for content in (b"q 2 0 0 2 0 0 cm q " + RED.replace(b"20 200 60 60", b"10 100 30 30") + GREEN.replace(b"50 220 60 60", b"25 110 30 30"), b"Q Q " + RED + b"Q " + GREEN,
                        b"/Artifact BMC " + RED + GREEN, b"EMC " + RED + GREEN + b"BT /T 10 Tf 20 20 Td (Open) Tj"):
            with self.subTest(content=content[:12]):
                data = scene(content)
                out = self.edit(data, dict(Do="front", At=1, Indices=[0]))
                self.assertEqual(self.over(out, self.POINTS[0]), "R")
                self.assertEqual(self.over(self.edit(out, dict(Do="back", At=1, Indices=[len(self.places(out)) - 1])), self.POINTS[0]), "G")

    def test_layers_and_transparency(self):
        settings = b"/OCProperties << /OCGs [@layer] /D << /Order [@layer] >> >>"
        data = scene(RED + b"/OC /L BDC " + GREEN + b"EMC q /Half gs " + BLUE + b"Q", dict(layer=b"<< /Type /OCG /Name (Layer) >>"), resources=b"/Properties << /L @layer >> /ExtGState << /Half << /ca .5 >> >>", catalog=settings)
        out = self.edit(data, dict(Do="front", At=1, Indices=[0]))
        self.assertEqual(program(out).count("BDC"), 1)
        self.alike(data, self.edit(out, dict(Do="front", At=1, Indices=[0, 1])))
        out = self.edit(data, dict(Do="front", At=1, Indices=[1]), dict(Do="flatten layers", Layers={0: False}))
        self.assertEqual(self.over(out, self.POINTS[0]), "R")

    def test_steps_go_past_what_can_be_seen(self):
        # Between both boxes there is a text that nobody sees, another box beside them, and a text that the upper one covers.
        data = scene(RED + b"BT /T 10 Tf 3 Tr 30 220 Td (Invisible) Tj 0 Tr ET 0 g 180 20 20 20 re f BT /T 10 Tf 60 235 Td (Here) Tj ET " + GREEN)
        self.assertEqual([i[0] for i in self.places(data)], ["drawing", "text", "drawing", "text", "drawing"])
        out = self.edit(data, dict(Do="backward", At=1, Indices=[4]))
        self.assertEqual([i[2] or i[0] for i in self.places(out)], ["drawing", "Invisible", "drawing", "drawing", "Here"])
        out = self.edit(data, dict(Do="backward", At=1, Indices=[4]), dict(Do="backward", At=1, Indices=[3]))
        self.assertEqual(self.over(out, self.POINTS[0]), "R")
        self.assertEqual([i[2] or i[0] for i in self.places(out)], ["drawing", "drawing", "Invisible", "drawing", "Here"])

    def test_what_is_not_there(self):
        data = scene(RED + GREEN)
        self.edit(data, dict(Do="front", At=1, Indices=[]))
        self.assertEqual(self.report[0]["Steps"], [])


if __name__ == "__main__":
    unittest.main()
