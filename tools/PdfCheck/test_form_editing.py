"""Forms in an editing session: fields that are made, changed, renamed, deleted and filled in."""
from io import BytesIO
import json
import os
import re
import subprocess
import unittest

import pymupdf
import pypdf

import test_pdf as core
from atlas import Facts, atlas
from test_access_rights import encrypted
from test_comment_editing import sheet
from test_page_editing import KNOWN, Editing
import test_signature_changes as signing
from test_signature_writing import ProviderFixtures

EURO = dict(Keystroke='AFNumber_Keystroke(2, 2, 0, 0, " \u20ac", false);', Format='AFNumber_Format(2, 2, 0, 0, " \u20ac", false);')
# Our own reader draws the stars of a password itself.
STARS = {("ReaderWarning", "Limitation")}
NONE = dict(Keystroke="", Validate="", Calculate="", Format="")

# What is asked for, and in what else the box differs from one that nothing is said about.
KINDS = [
    (dict(Kind="Text", Name="person.name", Area=[20, 20, 90, 14], Value="J\u00f6rg", Default="?", Description="Wer?", Color="0000FF", Required=True, SpellChecked=False),
     dict(Is="PdfTextField", Color=255)),
    (dict(Kind="Text", Name="person.note", Area=[20, 40, 90, 40], Multiline=True, Value="Eins\nZwei", Fill="FFFFCC", Color="808080", Border="Inset", Width=2, Scrolls=False, Exported=False,
          Format=dict(Font="Times New Roman", Size=9, Bold=True, Color=0xcc0000, Alignment="Center")),
     dict(Fill=0xffffcc, Color=0x808080, Format=dict(Font="Times", Size=9, Bold=True, Color=0xcc0000, Alignment="Center"))),
    (dict(Kind="Text", Name="code", Area=[20, 84, 90, 14], Comb=True, MaxLength=6, Value="AB12", Color="000000", Border="Dashed", Dashes=[4, 2]), dict(Color=0)),
    (dict(Kind="Text", Name="secret", Area=[20, 102, 90, 14], Password=True, Visibility="ScreenOnly", Locked=True), dict(Value="")),
    (dict(Kind="Check", Name="agree", Area=[20, 120, 12, 12], Checked=True, Preset=True, Export="ok"), dict(Is="PdfCheckBox", Color=0, CheckedByDefault=True)),
    (dict(Kind="Check", Name="other", Area=[40, 120, 12, 12], Mark="Star", Export="Gr\u00f6\u00dfe", Visibility="Hidden"), dict(Color=0)),
    (dict(Kind="Radio", Name="pay", Area=[60, 120, 12, 12], Export="card", AlwaysOne=True), dict(Is="PdfRadioButton", Selected=False, Color=0)),
    (dict(Kind="Radio", Name="pay", Area=[74, 120, 12, 12], Export="Bar", Mark="Square", Checked=True, AlwaysOne=True), dict(Selected=True, Color=0)),
    (dict(Kind="Combo", Name="land", Area=[20, 136, 90, 14], Choices=["Schweiz|ch", "Deutschland|de", "\u00d6sterreich|at"], Sorted=True, Value="at", Default="de", AtOnce=True, ReadOnly=True),
     dict(Is="PdfComboBox", Choices=[dict(Label="Deutschland", Export="de"), dict(Label="\u00d6sterreich", Export="at"), dict(Label="Schweiz", Export="ch")], CommitsAtOnce=True)),
    (dict(Kind="Combo", Name="free", Area=[20, 154, 90, 14], Choices=["a", "b"], Editable=True, Value="something else"), dict(Choices=[dict(Label="a", Export=None), dict(Label="b", Export=None)])),
    (dict(Kind="List", Name="days", Area=[20, 172, 90, 50], Choices=["Mo|1", "Di|2", "Mi|3"], Several=True, Values=["1", "3"], Defaults=["2"], Rotation=0),
     dict(Is="PdfListBox", Choices=[dict(Label="Mo", Export="1"), dict(Label="Di", Export="2"), dict(Label="Mi", Export="3")])),
    (dict(Kind="Push", Name="go", Area=[20, 226, 50, 14], Caption="Weiter", Target=dict(Page=1)), dict(Is="PdfPushButton", Color=0x808080, Fill=0xd4d0c8, Border="Beveled", Target=None)),
    (dict(Kind="Text", Name="net", Area=[120, 20, 60, 14], Value="1234.5", Scripts=dict(EURO, Validate="AFRange_Validate(true, 0, false, 0);"), Format=dict(Size=0, Alignment="Right")), {}),
    (dict(Kind="Text", Name="tax", Area=[120, 40, 60, 14], Value="65.5", Scripts=EURO), {}),
    (dict(Kind="Text", Name="sum", Area=[120, 60, 60, 14], ReadOnly=True, Scripts=dict(EURO, Calculate='AFSimple_Calculate("SUM", new Array("net", "tax"));')), dict(Value="1300")),
    (dict(Kind="Signature", Name="sign", Area=[120, 200, 60, 20], Locks=["net", "tax"], LocksOthers=True, Color="000000"), dict(Is="PdfSignatureField", Signed=False, Color=0)),
]


class Forming(Editing):
    def controls(self, data, password=None):
        self.source.write_bytes(data)
        env = dict(os.environ, **({"FREESLATE_PDF_PASSWORD": password} if password else {}))
        p = subprocess.run([*core.CHECK, "controls", self.source], capture_output=True, timeout=60, env=env)
        self.assertEqual(p.returncode, 0, p.stderr)
        return json.loads(p.stdout)

    def box(self, data, name, at=0):
        return [c for page in self.controls(data) for c in page if c["Name"] == name][at]

    @staticmethod
    def stored(data):
        """The boxes of each field as they are stored, by the full name, and the form itself."""
        form = pypdf.PdfReader(BytesIO(data)).trailer["/Root"]["/AcroForm"]
        found = {}

        def walk(reference, above):
            node = reference.get_object()
            name = ".".join(n for n in (above, node.get("/T")) if n)
            kids = node.get("/Kids")
            if kids is None:
                found.setdefault(name, []).append(node)
            for kid in kids or []:
                walk(kid, name)
        for field in form["/Fields"]:
            walk(field, "")
        return found, form

    @classmethod
    def plain(cls, value, depth=0):
        """A value with all that belongs to it, whatever numbers the objects have."""
        if depth > 9:
            return "..."
        if isinstance(value, pypdf.generic.IndirectObject):
            value = value.get_object()
        if isinstance(value, dict):
            data = value.get_data() if hasattr(value, "get_data") else None
            if value.get("/Type") in ("/Page", "/Catalog"):
                return value["/Type"]
            return data, {k: cls.plain(v, depth + 1) for k, v in value.items() if k not in ("/Kids", "/Length", "/Filter") and (k != "/Parent" or depth == 0)}
        return [cls.plain(v, depth + 1) for v in value] if isinstance(value, list) else value

    @staticmethod
    def seen(data, page=0):
        """The words of the stored looks where a page shows them, without any help of the program that reads them."""
        with pymupdf.open(stream=data) as pdf:
            pdf.bake()
            # The list for drawing has the page as it is shown, the other ways to the words turn it back.
            words = pymupdf.TextPage(pdf[page].get_displaylist().get_textpage()).extractWORDS()
            return {w[4]: tuple(round(v) for v in w[:4]) for w in words}


class TestFormEditing(ProviderFixtures, Forming):
    def test_every_kind_is_made_as_told(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = self.edit(sheet(), dict(Do="field", At=1, Fields=[given for given, _ in KINDS]), Save=dict(Version="2.0") if modern else None, expected=STARS | (KNOWN if modern else set()))
                self.assertEqual(self.report[0]["Steps"], ["Add fields"])
                found = self.controls(data)[0]
                names = dict(Checked=None, Preset=None, AtOnce=None, Kind=None, Target=None, Choices=None)
                for (given, more), control in zip(KINDS, found, strict=True):
                    with self.subTest(name=given["Name"]):
                        self.assertEqual(control["Area"], dict(zip(("Left", "Top", "Width", "Height"), given["Area"])))
                        for key, value in (given | more).items():
                            if key == "Scripts":
                                self.assertEqual(control[key], NONE | value)
                            elif key == "Format":
                                self.assertEqual({k: control[key][k] for k in value}, value)
                            elif key != "Area" and (key in more or key not in names):
                                self.assertEqual(control[key], value, key) if key != "Target" else self.assertEqual(control[key]["Is"], "PdfPageTarget")
                self.assertEqual([c["Page"] for c in found], [1] * len(KINDS))
                self.others(data)

    def others(self, data):
        """What other programs make of it."""
        fields = pypdf.PdfReader(BytesIO(data)).get_fields()
        self.assertEqual({n: f.get("/V") for n, f in fields.items() if "/FT" in f}, {
            "person.name": "J\u00f6rg", "person.note": "Eins\nZwei", "code": "AB12", "secret": None, "agree": "/ok", "other": None, "pay": "/Bar", "land": "\u00d6sterreich",
            "free": "something else", "days": ["Mo", "Mi"], "go": None, "net": "1234.5", "tax": "65.5", "sum": "1300", "sign": None})
        with pymupdf.open(stream=data) as pdf:
            widgets = list(pdf[0].widgets())
            self.assertEqual([w.field_type_string for w in widgets], ["Text"] * 4 + ["CheckBox"] * 2 + ["RadioButton"] * 2 + ["ComboBox"] * 2 + ["ListBox", "Button"] + ["Text"] * 3 + ["Signature"])
            self.assertEqual([[round(v) for v in (w.rect.x0, w.rect.y0, w.rect.width, w.rect.height)] for w in widgets], [given["Area"] for given, _ in KINDS])
        words = self.seen(data)
        # Neither the password nor the hidden box, and the number as its format has it.
        for word, (left, top, width, height) in {"J\u00f6rg": (20, 20, 90, 14), "Zwei": (20, 40, 90, 40), "B": (35, 84, 15, 14), "\u00d6sterreich": (20, 136, 90, 14), "Di": (20, 172, 90, 50),
                                                 "Weiter": (20, 226, 50, 14), "1.234,50": (120, 20, 60, 14), "1.300,00": (120, 60, 60, 14)}.items():
            x0, y0, x1, y1 = words[word]
            self.assertTrue(left <= (x0 + x1) / 2 <= left + width and top <= (y0 + y1) / 2 <= top + height, (word, words[word]))
        self.assertNotIn("Off", words)

    def test_boxes_stand_upright_where_they_are_seen(self):
        for rotation in (0, 90, 180, 270):
            for unit in (1, 2):
                with self.subTest(rotation=rotation, unit=unit):
                    data = self.edit(sheet(rotation, unit, box=(30, 50, 240, 340)), dict(Do="field", At=1, Fields=[
                        dict(Kind="Text", Name="across", Area=[20, 40, 80, 20], Value="Hello", Color="CC0000", Width=2, Format=dict(Size=10)),
                        dict(Kind="Text", Name="down", Area=[120, 40, 20, 80], Value="World", Rotation=90, Format=dict(Size=10))]))
                    words = self.seen(data)
                    x0, y0, x1, y1 = words["Hello"]
                    self.assertTrue(20 <= x0 < x1 <= 60 and 40 <= y0 < y1 <= 60 and x1 - x0 > y1 - y0 and 9 <= y1 - y0 <= 15, words)
                    x0, y0, x1, y1 = words["World"]
                    self.assertTrue(120 <= x0 < x1 <= 140 and 40 <= y0 < y1 <= 80 and y1 - y0 > x1 - x0, words)
                    first, second = self.controls(data)[0]
                    self.assertEqual((first["Area"], first["Width"], first["Rotation"], first["Format"]["Size"]), (dict(Left=20, Top=40, Width=80, Height=20), 2, 0, 10))
                    self.assertEqual((second["Area"], second["Rotation"]), (dict(Left=120, Top=40, Width=20, Height=80), 90))
                    self.assertEqual(self.stored(data)[0]["across"][0]["/BS"]["/W"], 2 / unit)

    def test_boxes_with_the_same_name_are_one_field(self):
        source = atlas()
        data = self.edit(source, dict(Do="field", At=3, Fields=[
            dict(Kind="Text", Name="name", Area=[10, 10, 60, 14], Value="ignored", ReadOnly=True), dict(Kind="Text", Name="only", Area=[10, 30, 60, 14]),
            dict(Kind="Radio", Name="choice", Area=[10, 50, 12, 12], Export="maybe", Checked=True)]))
        # The field says what it said: its value stays, and so do its rules.
        self.assertEqual(Facts(data).fields(), {"name": ("Ann", [1, 2, 3]), "choice": ("/maybe", [1, 3, 3]), "only": ("one", [2, 3]), "button": (None, [4])})
        self.assertFalse(self.box(data, "name", 2)["ReadOnly"])
        self.assertLessEqual({"Ann", "one"}, set(self.seen(data, 2)))
        boxes, form = self.stored(data)
        only = boxes["only"][0]["/Parent"]
        self.assertEqual([k in only for k in ("/FT", "/T", "/TU", "/V", "/AA", "/Rect", "/AP")], [True] * 5 + [False] * 2)
        self.assertEqual([o.idnum for o in form["/CO"]], [boxes["only"][0].raw_get("/Parent").idnum])
        self.assertEqual([b["/AS"] for b in boxes["choice"]], ["/Off", "/Off", "/maybe"])
        # All of them change together.
        data = self.edit(data, dict(Do="fill", Name="name", Values=["Bea"]))
        self.assertIn("Bea", self.seen(data, 2))
        for kind, name in (("Check", "choice"), ("Text", "choice"), ("Combo", "name"), ("Push", "choice"), ("Text", "name.first"), ("Signature", "name")):
            with self.subTest(kind=kind, name=name):
                self.edit(source, dict(Do="field", At=1, Field=dict(Kind=kind, Name=name)), fail="ArgumentException")
        data = self.edit(source, dict(Do="field", At=1, Fields=[dict(Kind="Text", Name="a.b"), dict(Kind="Text", Name="a.c")]))
        self.edit(data, dict(Do="field", At=1, Field=dict(Kind="Text", Name="a")), fail="ArgumentException")
        self.edit(data, dict(Do="field", At=1, Fields=[dict(Kind="Signature", Name="s"), dict(Kind="Signature", Name="s")]), fail="ArgumentException")

    def test_buttons_stand_for_values(self):
        def made(*boxes, **more):
            data = self.edit(sheet(), dict(Do="field", At=1, Fields=[dict(dict(Name="b", Area=[20 * i, 10, 12, 12]), **b) for i, b in enumerate(boxes)]), **more)
            boxes = self.stored(data)[0]["b"]
            return data, [next(k for k in b["/AP"]["/N"] if k != "/Off") for b in boxes], [b["/AS"] for b in boxes], boxes[0].get("/Parent", boxes[0])
        # Check boxes with the same value go on together.
        data, states, on, field = made(dict(Kind="Check", Export="a"), dict(Kind="Check", Export="b"), dict(Kind="Check", Export="a", Checked=True))
        self.assertEqual((states, on, field["/V"], "/Opt" in field), (["/a", "/b", "/a"], ["/a", "/Off", "/a"], "/a", False))
        # Radio buttons only if the field says so. The list of the values tells the others apart.
        data, states, on, field = made(dict(Kind="Radio", Export="a", InUnison=True, Checked=True), dict(Kind="Radio", Export="a"), dict(Kind="Radio", Export="b"))
        self.assertEqual((states, on, "/Opt" in field), (["/a", "/a", "/b"], ["/a", "/a", "/Off"], False))
        data, states, on, field = made(dict(Kind="Radio", Export="a", Checked=True), dict(Kind="Radio", Export="a"), dict(Kind="Radio", Export="b"))
        self.assertEqual((states, on, field["/Opt"]), (["/a", "/1", "/2"], ["/a", "/Off", "/Off"], ["a", "a", "b"]))
        self.assertEqual([c["Selected"] for c in self.controls(data)[0]], [True, False, False])
        # What cannot be a name in all programs stands in the list as well.
        data, states, on, field = made(dict(Kind="Check", Export="\u00c4", Checked=True, Preset=True), dict(Kind="Check", Export="x"))
        self.assertEqual((states, on, field["/V"], field["/DV"], field["/Opt"]), (["/0", "/1"], ["/0", "/Off"], "/0", "/0", ["\u00c4", "x"]))
        changed = self.edit(data, dict(Do="refield", At=1, Index=1, Field=dict(Export="\u00dc", Checked=True)))
        self.assertEqual([(c["Export"], c["Checked"], c["CheckedByDefault"]) for c in self.controls(changed)[0]], [("\u00c4", False, True), ("\u00dc", True, False)])
        changed = self.edit(data, dict(Do="fill", Name="b", Values=["x"]), dict(Do="refield", At=1, Index=0, Field=dict(Preset=False)))
        self.assertEqual([(c["Checked"], c["CheckedByDefault"]) for c in self.controls(changed)[0]], [(False, False), (True, False)])
        changed = self.edit(data, dict(Do="fill", Name="b", Values=["Off"]))
        self.assertEqual([c["Checked"] for c in self.controls(changed)[0]], [False, False])
        # Another value for a button that is on keeps it on.
        data = self.edit(sheet(), dict(Do="field", At=1, Fields=[dict(Kind="Radio", Export="a", Checked=True, Preset=True), dict(Kind="Radio", Export="b", Area=[40, 20, 12, 12])]),
                         dict(Do="refield", At=1, Index=0, Field=dict(Export="z")))
        field = self.stored(data)[0]["field"][0]["/Parent"]
        self.assertEqual((field["/V"], field["/DV"], sorted(self.stored(data)[0]["field"][0]["/AP"]["/N"])), ("/z", "/z", ["/Off", "/z"]))
        # The chosen one is gone.
        data = self.edit(data, dict(Do="unfield", At=1, Indices=[0]))
        field = self.stored(data)[0]["field"][0]["/Parent"]
        self.assertEqual((field["/V"], "/DV" in field), ("/Off", False))
        made(dict(Kind="Radio", Export="a", AlwaysOne=True), dict(Kind="Radio", Export="b", Checked=True))
        self.edit(sheet(), dict(Do="field", At=1, Field=dict(Kind="Radio", Export="a", AlwaysOne=True)), fail="ArgumentException")

    def test_a_change_leaves_the_rest_alone(self):
        source = atlas()
        before = self.stored(source)[0]

        def changed(name, index=0, **field):
            data = self.edit(source, dict(Do="refield", At=next(i for i, p in enumerate(self.controls(source), 1) if any(c["Name"] == name for c in p)), Name=name, Index=index, Field=field))
            self.assertEqual(self.report[0]["Steps"], ["Change field"])
            after = self.stored(data)[0]
            return data, {n: [{k for k in a.keys() | b.keys() if self.plain(a.get(k)) != self.plain(b.get(k))} for a, b in zip(before[n], after[n])] for n in before if n in after}, after
        # Only the place, so the look stays.
        data, other, after = changed("name", Area=[60, 60, 8, 8])
        self.assertEqual(other["name"], [{"/Rect"}, set()])
        self.assertEqual([other[n] for n in ("only", "button", "choice")], [[set()], [set()], [set(), set()]])
        # Another size draws this box, another value all boxes of the field.
        data, other, after = changed("name", Area=[60, 60, 30, 8])
        self.assertEqual(other["name"], [{"/Rect", "/AP"}, set()])
        self.assertIn("Ann", self.seen(data))
        data, other, after = changed("name", Value="Zoe")
        self.assertEqual(other["name"], [{"/AP", "/Parent"}, {"/AP", "/Parent"}])
        self.assertEqual((self.box(data, "name", 1)["Value"], "Zoe" in self.seen(data, 1)), ("Zoe", True))
        # Rules belong to the field and change no look.
        data, other, after = changed("name", ReadOnly=True, Required=True, Exported=False, Description="Wer?")
        field = after["name"][0]["/Parent"]
        self.assertEqual((field["/Ff"], field["/TU"], other["name"]), (7, "Wer?", [{"/Parent"}, {"/Parent"}]))
        # Scripts that stay are not touched, and the order of calculations follows.
        data, other, after = changed("only", Scripts=dict(Format="f();"))
        self.assertEqual(after["only"][0]["/AA"]["/C"], before["only"][0]["/AA"]["/C"])
        data, other, after = changed("only", Scripts=dict(Calculate=""))
        self.assertEqual(("/AA" in after["only"][0], "/CO" in self.stored(data)[1]), (False, False))
        data, other, after = changed("button", Caption="Los", Target=dict(Address="https://example.org/"))
        self.assertEqual((other["button"], after["button"][0]["/A"]["/URI"]), ([{"/MK", "/A", "/AP"}], "https://example.org/"))
        # The same again is no change, and every step can be undone.
        self.edit(source, dict(Do="refield", At=1, Name="name", Index=0, Field=dict()))
        self.assertFalse(self.report[0]["Changed"])
        back = self.edit(source, dict(Do="refield", At=1, Name="name", Index=0, Field=dict(Value="x", Fill="FF0000")), dict(Do="undo"))
        self.assertEqual(self.controls(back), self.controls(source))

    def test_the_look_follows(self):
        text = dict(Kind="Text", Name="t", Area=[20, 20, 100, 20], Value="Hello", Color="000000", Format=dict(Size=10))

        def after(*fields, first=text):
            data = self.edit(sheet(), dict(Do="field", At=1, Field=first), *(dict(Do="refield", At=1, Index=0, Field=f) for f in fields), expected=STARS if "Password" in fields[0] else ())
            box = self.stored(data)[0][first["Name"]][0]
            look = box["/AP"]["/N"]
            return data, box, look.get_data().decode("latin-1")
        data, box, look = after(dict(Format=dict(Font="Courier New", Size=10, Italic=True, Color=0xff0000)))
        self.assertEqual(str(box["/DA"]), "/CoOb 10 Tf 1 0 0 rg")
        self.assertEqual(self.stored(data)[1]["/DR"]["/Font"]["/CoOb"]["/BaseFont"], "/Courier-Oblique")
        self.assertIn("1 0 0 rg", look)
        data, box, look = after(dict(Format=dict(Size=10, Alignment="Right")))
        self.assertGreater(self.seen(data)["Hello"][0], 80)
        data, box, look = after(dict(Comb=True, MaxLength=10))
        self.assertEqual(set(self.seen(data)), set("Helo"))
        data, box, look = after(dict(MaxLength=5), dict(Unlimited=True))
        self.assertNotIn("/MaxLen", box)
        data, box, look = after(dict(Fill="00FF00"), dict(Fill="none", Color="none"))
        self.assertEqual(("/MK" in box, " re" in look or "0 1 0 rg" in look), (False, False))
        data, box, look = after(dict(Scripts=dict(Format='AFSpecial_Format(0);')), first=dict(text, Value="12345"))
        self.assertIn("12345", self.seen(data))
        data, box, look = after(dict(Password=True))
        self.assertEqual(("/V" in box, self.box(data, "t")["Value"], b"Hello" in data), (False, "", False))
        data, box, look = after(dict(Value=""))
        self.assertEqual(box["/V"], "")
        self.assertNotIn("Hello", self.seen(data))
        combo = dict(Kind="Combo", Name="t", Area=[20, 20, 100, 20], Choices=["a", "b"], Value="b")
        # A choice that there is no more is not chosen any more, unless anything can be typed.
        data, box, look = after(dict(Choices=["a", "c"]), first=combo)
        self.assertEqual((self.box(data, "t")["Value"], "b" in self.seen(data)), ("", False))
        data, box, look = after(dict(Choices=["a", "c"]), first=dict(combo, Editable=True))
        self.assertEqual((self.box(data, "t")["Value"], "b" in self.seen(data)), ("b", True))
        self.edit(sheet(), dict(Do="field", At=1, Field=text), dict(Do="refield", At=1, Index=0, Field=dict(MaxLength=3)), fail="ArgumentException")

    def test_pictures_on_buttons(self):
        from PIL import Image
        path = self.out / "red.png"
        Image.new("RGB", (30, 10), (255, 0, 0)).save(path)
        data = self.edit(sheet(), dict(Do="field", At=1, Fields=[dict(Kind="Push", Name="a", Area=[20, 20, 60, 40], Picture=str(path)),
                                                                dict(Kind="Push", Name="b", Area=[100, 20, 60, 60], Picture=str(path), Caption="Red", Layout="CaptionBelow")]))
        self.assertEqual([c["Layout"] for c in self.controls(data)[0]], ["PictureOnly", "CaptionBelow"])
        with pymupdf.open(stream=data) as pdf:
            pdf.bake()
            pixels = pdf[0].get_pixmap()
            self.assertEqual([pixels.pixel(50, 40), pixels.pixel(130, 40)], [(255, 0, 0)] * 2)
        self.assertIn("Red", self.seen(data))
        # Another caption leaves the picture that is there.
        data = self.edit(data, dict(Do="refield", At=1, Index=1, Field=dict(Caption="Rot")))
        with pymupdf.open(stream=data) as pdf:
            pdf.bake()
            self.assertEqual(pdf[0].get_pixmap().pixel(130, 40), (255, 0, 0))
        self.assertIn("Rot", self.seen(data))

    def test_another_name(self):
        source = atlas()
        data = self.edit(source, dict(Do="rename", Name="name", Text="person.name"))
        self.assertEqual(self.report[0]["Steps"], ["Rename field"])
        self.assertEqual(Facts(data).fields(), {"person.name": ("Ann", [1, 2]), "choice": ("/No", [1, 3]), "only": ("one", [2]), "button": (None, [4])})
        # Scripts, buttons and signatures speak of the new name.
        self.assertEqual(self.box(data, "only")["Scripts"]["Calculate"], 'event.value = this.getField("person.name").value;')
        data = self.edit(source, dict(Do="field", At=1, Fields=[
            dict(Kind="Text", Name="a.b", Value="2"), dict(Kind="Text", Name="a.c", Area=[20, 40, 60, 14], Value="3"),
            dict(Kind="Text", Name="s", Area=[20, 60, 60, 14], Scripts=dict(Calculate='AFSimple_Calculate("SUM", new Array("a.b", "a.c", "ab"));')),
            dict(Kind="Push", Name="p", Area=[90, 60, 20, 14], Target=dict(Hide=True, Fields=["a.b", "name"])), dict(Kind="Signature", Name="sign", Area=[90, 20, 60, 14], Locks=["a.c", "s"])]),
            dict(Do="rename", Name="a", Text="x.y"), dict(Do="rename", Name="only", Text="alone"), dict(Do="fill", Name="x.y.b", Values=["5"]))
        self.assertEqual(self.box(data, "s")["Scripts"]["Calculate"], 'AFSimple_Calculate("SUM", new Array("x.y.b", "x.y.c", "ab"));')
        self.assertEqual(self.box(data, "s")["Value"], "8")
        self.assertEqual(self.box(data, "p")["Target"]["Fields"], ["x.y.b", "name"])
        self.assertEqual(self.box(data, "sign")["Locks"], ["x.y.c", "s"])
        self.assertEqual(self.box(data, "button")["Target"]["Fields"], ["alone", "name"])
        data = self.edit(source, dict(Do="rename", Name="name", Text="name.first"))
        self.assertEqual(Facts(data).fields()["name.first"], ("Ann", [1, 2]))
        for name, other in (("name", "only"), ("name", "a..b"), ("name", ".a"), ("nobody", "x"), ("name", "only.first")):
            with self.subTest(name=name, other=other):
                self.edit(source, dict(Do="rename", Name=name, Text=other), fail="ArgumentException")
        # One box of several leaves its field with all that the field says.
        data = self.edit(source, dict(Do="refield", At=1, Name="name", Index=0, Field=dict(Name="new", Value="Eva")))
        self.assertEqual({n: Facts(data).fields()[n] for n in ("name", "new")}, {"name": ("Ann", [2]), "new": ("Eva", [1])})
        # The page is turned, but the box is not turned with it.
        self.assertEqual(self.box(source, "name")["Rotation"], 90)
        data = self.edit(source, dict(Do="refield", At=1, Name="name", Index=0, Field=dict(Name="only", Area=[10, 60, 14, 60])))
        self.assertEqual({n: Facts(data).fields()[n] for n in ("name", "only")}, {"name": ("Ann", [2]), "only": ("one", [2, 1])})
        self.assertIn("one", self.seen(data))

    def test_deleted_fields_leave_nothing(self):
        source = atlas()
        data = self.edit(source, dict(Do="unfield", Names=["name"]))
        self.assertEqual(self.report[0]["Steps"], ["Delete field"])
        self.assertEqual(sorted(Facts(data).fields()), ["button", "choice", "only"])
        self.assertEqual(Facts(data).tags()[1][1:], [["P", 1], ["Link", "link1"], ["Link", "link2"], ["Link", "link3"], ["Form", "yes"]])
        self.assertEqual(self.box(data, "button")["Target"]["Fields"], ["only"])
        self.assertEqual(Facts(data).pages(), Facts(source).pages())
        data = self.edit(source, dict(Do="unfield", At=1, Indices=[0]))
        self.assertEqual(Facts(data).fields()["name"], ("Ann", [2]))
        # A button whose fields are all gone does nothing.
        data = self.edit(source, dict(Do="unfield", Names=["name", "only"]))
        self.assertEqual(self.box(data, "button")["Target"], None)
        self.assertNotIn("/CO", self.stored(data)[1])
        data = self.edit(data, dict(Do="unfield", Names=["choice", "button"]))
        self.assertEqual((Facts(data).fields(), self.controls(data)), ({}, [[]] * 4))
        data = self.edit(source, dict(Do="field", At=1, Fields=[dict(Kind="Text", Name="g.a"), dict(Kind="Text", Name="g.h.b", Area=[20, 40, 60, 14])]), dict(Do="unfield", Names=["g"]))
        self.assertEqual(Facts(data).fields(), Facts(source).fields())
        self.edit(source, dict(Do="unfield", Names=["nobody"]), fail="ArgumentException")

    def test_filling_in(self):
        form = [dict(Kind="Text", Name="net", Area=[10, 10, 60, 14], Value="1", Default="2", Scripts=dict(EURO, Validate="AFRange_Validate(true, 0, true, 100);")),
                dict(Kind="Text", Name="sum", Area=[10, 30, 60, 14], ReadOnly=True, Scripts=dict(EURO, Calculate='AFSimple_Calculate("PRD", new Array("net", "count"));')),
                dict(Kind="Text", Name="count", Area=[10, 50, 60, 14], Value="3", Default="4"), dict(Kind="Check", Name="agree", Area=[10, 70, 12, 12], Export="yes"),
                dict(Kind="List", Name="days", Area=[10, 90, 60, 50], Choices=["Mo|1", "Di|2", "Mi|3"], Several=True, Defaults=["3"])]
        source = self.edit(sheet(), dict(Do="field", At=1, Fields=form))

        def values(data):
            return [c.get("Value", c.get("Checked", c.get("Values"))) for c in self.controls(data)[0]]
        self.assertEqual(values(source), ["1", "3", "3", False, []])
        data = self.edit(source, dict(Do="fill", Data=dict(net="7", count="2", agree="yes")), dict(Do="fill", Name="days", Values=["1", "2"]))
        self.assertEqual(self.report[1]["Steps"], ["Fill in field", "Fill in form"])
        self.assertEqual(values(data), ["7", "14", "2", True, ["1", "2"]])
        self.assertLessEqual({"7,00", "14,00"}, set(self.seen(data)))
        filled = data
        data = self.edit(filled, dict(Do="reset"))
        self.assertEqual(values(data), ["2", "8", "4", False, ["3"]])
        data = self.edit(filled, dict(Do="reset", Names=["net", "agree"]))
        self.assertEqual(values(data), ["2", "4", "2", False, ["1", "2"]])
        data = self.edit(filled, dict(Do="commit", Name="count", Values=["5"]), dict(Do="blank", At=1))
        self.assertEqual([c.get("Value") for c in self.controls(data)[1]][:3], ["7", "14", "5"])
        # Nothing of it is done if one of the values is refused.
        for step, kind in ((dict(Name="net", Values=["101"]), "ArgumentException"), (dict(Data=dict(count="9", net="-1")), "ArgumentException"), (dict(Name="sum", Values=["1"]), "InvalidOperationException"),
                           (dict(Name="days", Values=["4"]), "ArgumentException"), (dict(Name="nobody", Values=["4"]), "ArgumentException")):
            with self.subTest(step=step):
                self.edit(source, dict(step, Do="fill"), fail=kind)
                self.edit(source, dict(step, Do="fill", Fails=kind), dict(Do="blank", At=1))
        # Whoever makes the form sets all values.
        data = self.edit(source, dict(Do="refield", At=1, Name="count", Index=0, Field=dict(ReadOnly=True, Value="10")))
        self.assertEqual(values(data), ["1", "10", "10", False, []])

    def test_order_of_fields(self):
        boxes = [dict(Kind="Text", Name=n, Area=[10, 10 + 20 * i, 60, 14], Value="2") for i, n in enumerate("ab")]
        boxes += [dict(Kind="Text", Name=n, Area=[10, 60 + 20 * i, 60, 14], Scripts=dict(Calculate='AFSimple_Calculate("SUM", new Array("%s", "a"));' % other)) for i, (n, other) in enumerate((("x", "y"), ("y", "b")))]
        source = self.edit(sheet(), dict(Do="field", At=1, Fields=boxes))
        self.assertEqual([c["Value"] for c in self.controls(source)[0]][2:], ["2", "4"])
        # x needs y, which comes too late.
        data = self.edit(source, dict(Do="fill", Name="b", Values=["10"]))
        self.assertEqual([c["Value"] for c in self.controls(data)[0]][2:], ["6", "12"])
        data = self.edit(source, dict(Do="calculations", Names=["y"]), dict(Do="fill", Name="b", Values=["10"]))
        self.assertEqual([c["Value"] for c in self.controls(data)[0]][2:], ["14", "12"])
        self.edit(source, dict(Do="calculations", Names=["a"]), fail="ArgumentException")
        for modern in (False, True):
            data = self.edit(source, dict(Do="tabs", At=1, Indices=[2, 0]), Save=dict(Version="2.0") if modern else None, expected=KNOWN if modern else ())
            self.assertEqual([c["Name"] for c in self.controls(data)[0]], ["x", "a", "b", "y"])
        pages = pypdf.PdfReader(BytesIO(self.edit(source, dict(Do="tabs", Text="Rows")))).pages
        self.assertEqual([p.get("/Tabs") for p in pages], ["/R"])

    def test_a_place_for_a_signature(self):
        data = self.edit(sheet(), dict(Do="field", At=1, Fields=[dict(Kind="Signature", Name="sign", Area=[20, 20, 90, 30], Locks=["a"]), dict(Kind="Text", Name="a", Area=[20, 60, 60, 14], Value="x")]),
                         dict(Do="field", At=1, Field=dict(Kind="Text", Name="b", Area=[20, 80, 60, 14])), dict(Do="comment", At=1, Comment=dict(Kind="Note", Text="!")))
        self.assertEqual(self.stored(data)[1]["/SigFlags"], 1)
        signed = self.sign(data, field="sign")
        self.assertTrue(self.box(signed, "sign")["Signed"])
        # What the signature locks cannot be changed any more, and nothing can be added.
        self.edit(signed, dict(Do="fill", Name="a", Values=["y"]), fail="UnauthorizedAccessException")
        self.edit(signed, dict(Do="field", At=1, Field=dict(Kind="Text", Name="c")), fail="UnauthorizedAccessException")
        filled = self.edit(signed, dict(Do="fill", Name="b", Values=["y"]), Revision=True)
        self.assertTrue(filled.startswith(signed))
        self.assertEqual(self.box(filled, "b")["Value"], "y")
        # Without the last field for a signature the form does not speak of them.
        self.assertNotIn("/SigFlags", self.stored(self.edit(data, dict(Do="unfield", Names=["sign"])))[1])
        # One that is not seen has no extent.
        data = self.edit(atlas(), dict(Do="field", At=1, Field=dict(Kind="Signature", Name="sign", Area=[0, 0, 0, 0])))
        self.assertEqual(self.stored(data)[0]["sign"][0]["/Rect"], [0, 0, 0, 0])

    def test_tags_know_the_boxes(self):
        data = self.edit(atlas(), dict(Do="field", At=2, Fields=[dict(Kind="Text", Name="t", Description="Text"), dict(Kind="Check", Name="c", Area=[20, 50, 12, 12])]))
        reader = pypdf.PdfReader(BytesIO(data))
        tree = reader.trailer["/Root"]["/StructTreeRoot"]
        entries = tree["/ParentTree"]["/Nums"]
        parents = {entries[i]: entries[i + 1] for i in range(0, len(entries), 2)}
        for note in reader.pages[1]["/Annots"][-2:]:
            element = parents[note.get_object()["/StructParent"]].get_object()
            self.assertEqual((element["/S"], element["/K"]["/Obj"].get("/T") if isinstance(element["/K"], dict) else element["/K"][0]["/Obj"]["/T"]), ("/Form", note.get_object()["/T"]))

    def test_a_document_without_a_form(self):
        data = self.edit(core.pdf(), dict(Do="field", At=1, Field=dict(Kind="Text", Name="t", Area=[5, 5, 50, 14], Value="Hi")))
        form = self.stored(data)[1]
        self.assertEqual((str(form["/DA"]), form["/DR"]["/Font"]["/Helv"]["/BaseFont"]), ("/Helv 0 Tf 0 g", "/Helvetica"))
        self.assertIn("Hi", self.seen(data))
        back = self.edit(core.pdf(), dict(Do="field", At=1, Field=dict(Kind="Text", Name="t")), dict(Do="undo"))
        self.assertNotIn("/AcroForm", Facts(back).root)

    def test_what_is_odd_can_stay(self):
        """A form of another program can say what this one does not write. That is no reason to refuse other changes."""
        for odd, said in ((b"/V (two\\nlines)", dict(Value="two\nlines")), (b"/V (Ann) /MaxLen 2 /DV (longer)", dict(MaxLength=2, Default="longer")), (b"/Ff 16777216 /V (Ann)", dict(Comb=True))):
            with self.subTest(odd=odd):
                source = atlas(name=b"<< /FT /Tx /T (name) /TU (name) /Kids [@name1 @name2] " + odd + b" >>")
                data = self.edit(source, dict(Do="same"), dict(Do="refield", At=1, Name="name", Index=0, Field=dict(Description="Wer?")))
                box = self.box(data, "name", 1)
                self.assertEqual({k: box[k] for k in said}, said)
                self.assertEqual(box["Description"], "Wer?")
        # What is told anew has to be right.
        source = atlas(name=b"<< /FT /Tx /Ff 4096 /T (name) /TU (name) /Kids [@name1 @name2] /V (two\\nlines) >>")
        self.edit(source, dict(Do="refield", At=1, Name="name", Index=0, Field=dict(Multiline=False)), fail="ArgumentException")

    def test_what_cannot_be_a_field(self):
        def refused(wrong, kind="ArgumentException", **more):
            with self.subTest(wrong=wrong):
                self.edit(sheet(), dict(dict(Do="field", At=1, Field=dict(dict(Kind="Text", Name="t"), **wrong)), **more), fail=kind)
        for wrong in (dict(Name="a..b"), dict(Name="a."), dict(Name=" "), dict(Area=[1, 1, 0, 5]), dict(Area=[1, 1, -5, 5]), dict(Area=[1e9, 1, 5, 5]), dict(Color="1000000"), dict(Width=-1),
                      dict(Dashes=[0, 0]), dict(Rotation=45), dict(Value="a\nb"), dict(Value="a\0"), dict(Comb=True), dict(Comb=True, MaxLength=4, Multiline=True), dict(MaxLength=-1),
                      dict(MaxLength=2, Value="abc"), dict(MaxLength=2, Default="abc"), dict(Password=True, Value="x"), dict(Kind="Check", Export="Off"), dict(Kind="Check", Export=""),
                      dict(Kind="Combo", Choices=["a"], Value="b"), dict(Kind="Combo", Choices=["a"], Default="b"), dict(Kind="List", Choices=["a", "b"], Values=["a", "b"]),
                      dict(Kind="List", Choices=["a"], Defaults=["b"]), dict(Kind="List", Choices=["a\nb"]), dict(Format=dict(Size=-1)), dict(Scripts=dict(Format="\0")),
                      dict(Value="x", Scripts=dict(Keystroke='AFNumber_Keystroke(2, 0, 0, 0, "", false);')), dict(Kind="Push", Target=dict(Page=9)), dict(Kind="Signature", Locks=[""])):
            refused(wrong)
        refused({}, "ArgumentOutOfRangeException", At=2)
        # A picture that is none.
        path = self.out / "x.png"
        path.write_bytes(b"nothing")
        refused(dict(Kind="Push", Picture=str(path)), "InvalidDataException")

    def test_forms_need_their_rights(self):
        step = dict(Do="field", At=1, Field=dict(Kind="Text", Name="t", Area=[5, 5, 50, 14]))
        # The right to change annotations is no right to change the document.
        for permissions in (pymupdf.PDF_PERM_ANNOTATE, pymupdf.PDF_PERM_MODIFY, pymupdf.PDF_PERM_FORM):
            self.edit(encrypted(pymupdf.PDF_ENCRYPT_AES_256, permissions), step, password="reader", fail="UnauthorizedAccessException")
        data = encrypted(pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_PERM_ANNOTATE | pymupdf.PDF_PERM_MODIFY | pymupdf.PDF_PERM_COPY)
        self.assertEqual(len(self.controls(self.edit(data, step, password="reader"), "reader")[0]), 1)
        self.edit(signing.initial(self.author, 3), step, fail="UnauthorizedAccessException")
        # Filling in needs less.
        with pymupdf.open(stream=self.edit(sheet(), step)) as pdf:
            data = pdf.tobytes(encryption=pymupdf.PDF_ENCRYPT_AES_256, permissions=pymupdf.PDF_PERM_FORM | pymupdf.PDF_PERM_COPY, owner_pw="owner", user_pw="reader")
        filled = self.edit(data, dict(Do="fill", Name="t", Values=["x"]), password="reader")
        self.assertEqual(self.controls(filled, "reader")[0][0]["Value"], "x")

    def test_a_revision_keeps_the_file_before_it(self):
        source = atlas()
        data = self.edit(source, dict(Do="field", At=2, Field=dict(Kind="Text", Name="t", Area=[5, 5, 50, 14], Value="new")), dict(Do="unfield", Names=["only"]),
                         dict(Do="refield", At=1, Name="name", Index=0, Field=dict(Value="Bob")), Revision=True)
        self.assertTrue(data.startswith(source))
        self.assertEqual({n: v for n, (v, _) in Facts(data).fields().items()}, {"name": "Bob", "choice": "/No", "button": None, "t": "new"})


if __name__ == "__main__":
    unittest.main()
