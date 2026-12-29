"""Comments of all kinds in an editing session: added, changed, moved, answered and deleted."""
import hashlib
from io import BytesIO
import json
import os
import subprocess
import unittest

from PIL import Image, ImageChops
import pymupdf
import pypdf

import test_pdf as core
from atlas import Facts, atlas, build
from test_access_rights import encrypted
from test_page_editing import Editing
import test_signature_changes as signing
from test_timestamp_policy import OfflineTrust

PENDING = ("ReaderWarning", "Limitation")  # A mark for redaction says that nothing has been removed yet.


def sheet(rotation=0, unit=1, modern=False, box=(0, 0, 240, 340), content=b"", extra=None, entries=b"", catalog=b"", resources=b""):
    """A page that is 240 points wide and 340 high as it is shown. Its font has letters that are six points wide."""
    x, y, w, h = box
    if rotation % 180:
        w, h = h, w
    size = b"[%g %g %g %g]" % (x, y, x + w / unit, y + h / unit)
    parts = {
        "root": b"<< /Type /Catalog /Pages @pages " + catalog + b" >>",
        "pages": b"<< /Type /Pages /Kids [@page] /Count 1 >>",
        "page": b"<< /Type /Page /Parent @pages /MediaBox " + size + b" /Rotate %d /UserUnit %g /Resources << %s >> /Contents @content " % (rotation, unit, resourced(resources)) +
                entries + b" >>",
        "font": b"<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>",
        "content": core.stream(content)}
    parts.update(extra or {})
    return build(parts, modern)


def resourced(entries):
    """The resources of the page with its font among them."""
    return entries.replace(b"/Font <<", b"/Font << /F @font", 1) if b"/Font <<" in entries else b"/Font << /F @font >> " + entries


# One of each kind, with the values that have to be read again.
def kinds(folder):
    picture = folder / "seal.png"
    image = Image.new("RGBA", (40, 20), (0, 0, 0, 0))
    image.paste((200, 30, 30, 255), (0, 0, 20, 10))
    image.paste((30, 30, 200, 128), (20, 10, 40, 20))
    image.save(picture)
    said = dict(Text="Bitte prüfen\nund ändern", Author="Ann Müller", Subject="Betreff")
    return [
        dict(Kind="Highlight", Areas=[[20, 20, 60, 12], [20, 34, 30, 12]], Opacity=.5, **said),
        dict(Kind="Underline", Areas=[[90, 20, 60, 12]], Color="0000FF", **said),
        dict(Kind="StrikeOut", Areas=[[90, 40, 150, 45, 89, 52, 149, 57]], **said),
        dict(Kind="Squiggly", Areas=[[20, 52, 60, 10]], **said),
        dict(Kind="Note", Place=[165, 20], Icon="Help", Open=True, **said),
        dict(Kind="File", Place=[165, 45], FileName="Zahlen – ä.csv", Data="312c320a", MediaType="text/csv", Icon="Paperclip", **said),
        dict(Kind="TextBox", Area=[20, 70, 90, 40], Text="Ein Rahmen, dessen Text umbricht", Width=1, Color="0000CC", Fill="FFFFDD",
             Format=dict(Font="Times New Roman", Size=9, Bold=True, Italic=True, Underline=True, Color=0x800000, Alignment="Center", LineSpacing=1.2, LetterSpacing=.5)),
        dict(Kind="TextBox", Area=[20, 125, 60, 20], Text="Hinweis", Width=1.5, Points=[[130, 150], [100, 135], [80, 135]], Start="ClosedArrow"),
        dict(Kind="Ink", Strokes=[[[20, 160], [30, 150], [40, 165], [50, 150]], [[55, 155], [60, 160]]], Width=2),
        dict(Kind="Line", Points=[[75, 165], [130, 158]], Start="Circle", End="ReversedClosedArrow", Width=1.5, Fill="FFFF00"),
        dict(Kind="Line", Points=[[145, 165], [215, 165]], Caption=True, Text="12 cm", Dashes=[4, 2]),
        dict(Kind="Rectangle", Area=[20, 180, 50, 25], Width=2, Fill="CCFFCC"),
        dict(Kind="Ellipse", Area=[80, 180, 50, 25], Width=1, Dashes=[3, 3]),
        dict(Kind="Rectangle", Area=[150, 185, 50, 20], Cloud=1, Fill="FFEEEE", Opacity=.7),
        dict(Kind="Polygon", Points=[[20, 245], [45, 215], [70, 245]], Fill="EEEEFF", Width=3),
        dict(Kind="Polygon", Points=[[90, 240], [115, 218], [140, 240]], Cloud=.5),
        dict(Kind="PolyLine", Points=[[155, 245], [170, 220], [200, 245]], Start="Slash", End="OpenArrow"),
        dict(Kind="Stamp", Area=[20, 255, 80, 24], Label="Geprüft\nAnn, 28.12.2026", Color="008800"),
        dict(Kind="Stamp", Area=[110, 255, 80, 24], Label="NotApproved", Opacity=.5),
        dict(Kind="Stamp", Area=[20, 290, 40, 20], Picture=str(picture)),
        dict(Kind="Caret", Area=[70, 300, 8, 8]), dict(Kind="Caret", Area=[90, 295, 10, 14], Paragraph=True),
        dict(Kind="Redaction", Areas=[[110, 290, 40, 12], [110, 304, 60, 12]], Overlay="GEHEIM", Fill="000000", Repeat=True, Format=dict(Font="Helvetica", Size=8, Color=0xffffff)),
    ]


KIND = dict(Note="PdfNote", File="PdfFileComment", TextBox="PdfTextBox", Ink="PdfInk", Line="PdfLine", Rectangle="PdfShape", Ellipse="PdfShape",
            Polygon="PdfPolygon", PolyLine="PdfPolygon", Stamp="PdfStamp", Caret="PdfCaret", Redaction="PdfRedactionMark")
SUBTYPE = dict(Note="Text", File="FileAttachment", TextBox="FreeText", Rectangle="Square", Ellipse="Circle", Redaction="Redact")


def flat(value):
    """The numbers in a place, an area or a list of them."""
    if isinstance(value, (int, float)):
        return [value]
    if isinstance(value, dict):
        value = [v for k, v in value.items() if k != "Bounds"]
    return [n for v in value for n in flat(v)]


class Commenting(Editing):
    def comments(self, data, password=None):
        self.source.write_bytes(data)
        env = dict(os.environ, **({"FREESLATE_PDF_PASSWORD": password} if password else {}))
        p = subprocess.run([*core.CHECK, "comments", self.source], capture_output=True, timeout=60, env=env)
        self.assertEqual(p.returncode, 0, p.stderr)
        return json.loads(p.stdout)

    def threads(self, data, page=1):
        """What has been said about each comment: its author, text and state, with the depth."""
        self.source.write_bytes(data)
        found = json.loads(core.probe("comments", self.source, str(page), timeout=30).stdout)
        self.assertFalse(any(t["Broken"] for t in found))
        return [[(m["Depth"], m["Author"], m["Content"], m["State"]) for m in t["Messages"]] for t in found]

    def close(self, given, found, places=3):
        a, b = flat(given), flat(found)
        self.assertEqual(len(a), len(b), (given, found))
        for x, y in zip(a, b):
            self.assertAlmostEqual(x, y, places)

    def same(self, given, found):
        self.assertEqual(found["Is"], KIND.get(given["Kind"], "PdfTextMark"))
        for key, value in given.items():
            if key in ("Kind", "Picture", "Data") or key == "Start" and given["Kind"] == "TextBox":
                continue
            if key in ("Color", "Fill"):
                self.assertEqual(found[key], int(value, 16), key)
            elif key in ("Text", "Author", "Subject", "Icon", "Open", "FileName", "MediaType", "Label", "Overlay", "Repeat", "Caption", "Paragraph", "End", "Start"):
                self.assertEqual(found[key], value, key)
            elif key == "Format":
                self.assertEqual({k: found[key][k] for k in value}, value)
            elif key == "Areas":
                self.close([v if len(v) == 8 else [v[0], v[1], v[0]+v[2], v[1], v[0], v[1]+v[3], v[0]+v[2], v[1]+v[3]] for v in value], found[key])
            elif key == "Points" and given["Kind"] == "Line":
                self.close(value, [found["From"], found["To"]])
            else:
                self.close(value, found[{"Points": "Callout"}.get(key, key) if given["Kind"] == "TextBox" else key])

    def drawn(self, data, page=1, dpi=144):
        """The page as this library draws it."""
        self.source.write_bytes(data)
        p = subprocess.run([*core.CHECK, "render", self.source, self.out, str(dpi), str(page)], capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        with Image.open(self.out / f"page-{page}.png") as image:
            return image.convert("RGB")

    def entries(self, data, index=0, page=0):
        """What the file says about an annotation."""
        def plain(value):
            value = value.get_object()
            if isinstance(value, dict):
                found = {k: plain(v) for k, v in value.items() if k not in ("/P", "/M", "/Parent", "/Popup", "/IRT", "/Length", "/Filter", "/DecodeParms", "/StructParent")}
                return dict(found, data=hashlib.sha256(value.get_data()).hexdigest()) if hasattr(value, "get_data") else found
            return [plain(v) for v in value] if isinstance(value, list) else str(value)
        return plain(pypdf.PdfReader(BytesIO(data)).pages[page]["/Annots"][index])


class TestCommentEditing(Commenting):
    def test_every_kind_is_the_same_on_every_page(self):
        given = kinds(self.out)
        pictures = {}
        for modern, rotation, unit, box in ((False, 0, 1, (0, 0, 240, 340)), (True, 90, 1, (10, -20, 240, 340)),
                                            (False, 180, 1, (0, 0, 240, 340)), (True, 270, 2.5, (7.125, 3, 240, 340))):
            with self.subTest(modern=modern, rotation=rotation, unit=unit):
                # A note whose text is open covers what lies below it.
                given[4]["Open"] = unit != 1
                saved = self.edit(sheet(rotation, unit, modern, box), dict(Do="comment", At=1, Several=given), expected={PENDING})
                found = self.comments(saved)[0]
                self.assertEqual(len(found), len(given))
                for wanted, one in zip(given, found):
                    with self.subTest(kind=wanted["Kind"]):
                        self.same(wanted, one)
                        self.assertEqual((one["Printed"], one["Hidden"], one["Locked"], one["Page"]), (True, False, False, 1))
                        self.assertEqual(one["Created"], one["Modified"])
                with pymupdf.open(stream=saved) as pdf:
                    page = pdf[0]
                    self.assertEqual([a.type[1] for a in page.annots()], [SUBTYPE.get(g["Kind"], g["Kind"]) for g in given])
                    for one, annot in zip(found, page.annots()):
                        area = annot.rect * page.rotation_matrix
                        self.close(list(one["Bounds"].values()), [area.x0, area.y0, area.width, area.height], 2)
                    self.assertEqual([annot.get_text().split() for annot in page.annots()][6], "Ein Rahmen, dessen Text umbricht".split())
                    pix = page.get_pixmap(dpi=144)
                    picture = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                self.assertEqual(picture.size, (480, 680))
                if unit != 1:
                    continue  # The ends of lines and the bows of clouds are as large as the unit says.
                for name, image, limit in (("MuPDF", picture, .15), ("own", self.drawn(saved), .15), ("both", picture, 1.5)):
                    first = pictures.setdefault("own" if name == "both" else name, image)
                    difference = ImageChops.difference(first, image).convert("L")
                    self.assertLess(sum(i * n for i, n in enumerate(difference.histogram())) / (480 * 680), limit, name)

    def test_nothing_reaches_out_of_its_box(self):
        # What is drawn is cut off at the box, so an edge that touches it says that something is missing.
        given = [dict(g, Areas=[[60, 60, 40, 12]]) if "Areas" in g else g for g in (
            dict(Kind="Ink", Strokes=[[[100, 100], [140, 105], [100, 110]]], Width=9), dict(Kind="Line", Points=[[60, 60], [120, 90]], Start="OpenArrow", End="ReversedOpenArrow", Width=6),
            dict(Kind="Line", Points=[[60, 60], [120, 90]], Start="Slash", End="Butt", Width=6), dict(Kind="Line", Points=[[60, 60], [120, 90]], Start="Square", End="Diamond", Width=5, Fill="FFFF00"),
            dict(Kind="Polygon", Points=[[60, 100], [75, 40], [90, 100]], Width=8), dict(Kind="PolyLine", Points=[[60, 100], [75, 40], [90, 100]], Width=8, End="ClosedArrow", Fill="00FF00"),
            dict(Kind="PolyLine", Points=[[60, 100], [150, 95], [60, 90]], Width=6), dict(Kind="Rectangle", Area=[60, 60, 60, 40], Cloud=2, Width=4), dict(Kind="Ellipse", Area=[60, 60, 60, 40], Cloud=1, Width=3),
            dict(Kind="Polygon", Points=[[60, 100], [90, 60], [130, 100]], Cloud=2, Width=2), dict(Kind="TextBox", Area=[60, 60, 40, 20], Text="A", Width=3, Points=[[140, 120], [130, 70], [100, 70]], Start="Circle"))]
        for g in given:
            with self.subTest(kind=g):
                data = self.edit(sheet(), dict(Do="comment", At=1, Comment=dict(g, Color="000000")))
                box = self.comments(data)[0][0]["Bounds"]
                with pymupdf.open(stream=data) as pdf:
                    page = pdf[0]
                    note, = [xref for xref, *_ in page.annot_xrefs()]
                    form = int(pdf.xref_get_key(note, "AP/N")[1].split()[0])
                    whole = page.get_pixmap(dpi=144)
                    # The same drawing in a larger box: the picture has to stay the same.
                    size = [float(v) for v in pdf.xref_get_key(form, "BBox")[1].strip("[]").split()]
                    pdf.xref_set_key(form, "BBox", "[%g %g %g %g]" % (-9, -9, size[2] + 9, size[3] + 9))
                    x, y, r, t = (float(v) for v in pdf.xref_get_key(note, "Rect")[1].strip("[]").split())
                    pdf.xref_set_key(note, "Rect", "[%.4f %.4f %.4f %.4f]" % (x - 9, y - 9, r + 9, t + 9))
                    changed = pdf.tobytes()
                with pymupdf.open(stream=changed) as pdf:
                    wide = pdf[0].get_pixmap(dpi=144)
                a, b = (Image.frombytes("RGB", (p.width, p.height), p.samples).convert("L") for p in (whole, wide))
                difference = ImageChops.difference(a, b)
                self.assertLess(max(i for i, n in enumerate(difference.histogram()) if n), 90)
                ink = ImageChops.invert(b).getbbox()
                # And it is not much larger than that.
                self.assertGreater(ink[0] / 2, box["Left"] - 1)
                self.assertLess(ink[0] / 2, box["Left"] + 15)

    def test_only_the_difference_is_written(self):
        # An annotation of another program, with entries this library does not write.
        quad = b"[30 300 90 300 30 288 90 288]"
        note = (b"<< /Type /Annot /Subtype /Highlight /Rect [28 286 92 302] /QuadPoints " + quad + b" /C [0 1 0 0] /F 4 /NM (theirs) /T (Bob) /Contents (Old) "
                b"/RC (<body xmlns=\"http://www.w3.org/1999/xhtml\"><p>Old</p></body>) /AP << /N @look /D @look >> /BM /Normal /Private (kept) >>")
        look = core.stream(b"1 1 0 rg 0 0 64 16 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 64 16]")
        line = b"<< /Type /Annot /Subtype /Line /Rect [20 180 140 240] /L [30 200 130 200] /LL 20 /LLE 5 /Border [0 0 3] /C [1 0 0] /F 4 /T (Bob) /Cap true /Contents (100) /IT /LineDimension >>"
        data = sheet(entries=b"/Annots [@note @line]", extra=dict(note=note, look=look, line=line))
        first, second = self.comments(data)[0]
        self.assertEqual((first["Text"], first["Name"], first["Color"], first["Created"]), ("Old", "theirs", 0xff00ff, None))
        self.assertEqual((second["Width"], second["Caption"], second["Name"]), (3, True, ""))
        old, lined = self.entries(data), self.entries(data, 1)

        saved = self.edit(data, dict(Do="change", At=1, Index=0, Comment=dict(Text="New")))
        self.assertEqual(self.entries(saved), {k: "New" if k == "/Contents" else v for k, v in old.items() if k != "/RC"})
        saved = self.edit(data, dict(Do="change", At=1, Index=0, Comment=dict(Author="Ann", Subject="S", Printed=False)))
        self.assertEqual(self.entries(saved), dict(old, **{"/T": "Ann", "/Subj": "S", "/F": "0"}))
        # Another color is another picture. The one for a pressed button belongs to the old one.
        saved = self.edit(data, dict(Do="change", At=1, Index=0, Comment=dict(Color="0000FF")))
        found = self.entries(saved)
        self.assertEqual({k: v for k, v in found.items() if k not in ("/AP", "/C")}, {k: v for k, v in old.items() if k not in ("/AP", "/C")})
        self.assertEqual(([float(v) for v in found["/C"]], list(found["/AP"])), ([0, 0, 1], ["/N"]))
        # A place alone keeps the look and everything else.
        saved = self.edit(data, dict(Do="shift", At=1, Index=0, Area=[10, 20]))
        found = self.entries(saved)
        self.assertEqual([float(v) for v in found["/Rect"]], [38, 266, 102, 282])
        self.assertEqual([float(v) for v in found["/QuadPoints"]], [40, 280, 100, 280, 40, 268, 100, 268])
        self.assertEqual({k: v for k, v in found.items() if k not in ("/Rect", "/QuadPoints")}, {k: v for k, v in old.items() if k not in ("/Rect", "/QuadPoints")})
        self.assertEqual(found, self.entries(self.edit(data, dict(Do="change", At=1, Index=0, Comment=dict(Areas=[[40, 60, 60, 12]])))))
        # The lines that lead to what is measured stay, and there is room for them.
        saved = self.edit(data, dict(Do="change", At=1, Index=1, Comment=dict(Points=[[30, 140], [150, 140]], Width=2)))
        found = self.entries(saved, 1)
        self.assertEqual((found["/LL"], found["/LLE"], found["/IT"], found["/BS"], "/Border" in found), ("20", "5", "/LineDimension", {"/W": "2", "/S": "/S"}, False))
        self.assertLess(float(found["/Rect"][1]), 178)
        self.assertGreater(float(found["/Rect"][3]), 222)
        self.assertEqual({k: v for k, v in found.items() if k not in ("/Rect", "/L", "/BS", "/AP")},
                         {k: v for k, v in lined.items() if k not in ("/Rect", "/L", "/Border", "/AP")})
        # Nothing changed is no step.
        self.edit(data, dict(Do="change", At=1, Index=0, Comment=dict(Text="Old")))
        self.assertEqual([(r["Changed"], r["Steps"]) for r in self.report], [(False, [])])

    def test_each_value_can_be_changed(self):
        given = kinds(self.out)
        # One comment after the other becomes the next one of its kind.
        changes = {0: dict(Kind="Underline", Areas=[[30, 30, 40, 10]], Opacity=1, Color="0000FF"), 4: dict(Icon="Key", Place=[100, 100], Color="00FF00", Open=False),
                   5: dict(FileName="other.txt", MediaType="text/plain", Icon="Tag"), 6: dict(Text="Kurz", Area=[30, 80, 60, 25], Fill="none", Width=2, Format=dict(Font="Courier New", Size=10, Color=0x0000ff)),
                   7: dict(Points=[], Text="Ohne Linie"), 8: dict(Strokes=[[[30, 170], [60, 180]]], Width=4), 9: dict(Points=[[75, 170], [140, 150]], Start="None", End="Butt", Fill="none", Dashes=[2, 1]),
                   11: dict(Kind="Ellipse", Area=[25, 185, 40, 25], Cloud=1.5, Fill="none", Dashes=[]), 14: dict(Points=[[20, 245], [45, 215], [70, 245], [45, 250]], Width=1),
                   17: dict(Label="Final", Color="0000FF"), 20: dict(Area=[70, 300, 12, 12], Paragraph=True), 22: dict(Areas=[[110, 290, 40, 12]], Overlay="", Repeat=False, Fill="none", Format={})}
        data = self.edit(sheet(), dict(Do="comment", At=1, Several=given), expected={PENDING})
        saved = self.edit(data, *(dict(Do="change", At=1, Index=i, Comment=c) for i, c in changes.items()))
        found = self.comments(saved)[0]
        before = self.comments(data)[0]
        for i, (old, new) in enumerate(zip(before, found)):
            with self.subTest(index=i, kind=given[i]["Kind"]):
                self.assertEqual((old["Name"], old["Index"], old["Created"]), (new["Name"], new["Index"], new["Created"]))
                if i not in changes:
                    self.assertEqual(old, new)
                    self.assertEqual(self.entries(data, i), self.entries(saved, i))
                    continue
                wanted = dict(given[i], **changes[i])
                if "Kind" in changes[i]:
                    self.assertEqual(new["Kind"], changes[i]["Kind"])
                for key in [k for k, v in wanted.items() if v == "none" or v == [] or k == "Data"]:
                    self.assertIn(new.pop({"Points": "Callout"}.get(key, key), None), (None, []))
                    wanted.pop(key)
                self.same(wanted, new)
        # A pdf that gets its comments at once looks the same as one that gets them step by step.
        order = [{k: v for k, v in dict(g, **changes.get(i, {})).items() if v not in ("none", [], {})} for i, g in enumerate(given)]
        order[22]["Fill"] = "none"
        at_once = self.edit(sheet(), dict(Do="comment", At=1, Several=order), expected={PENDING})
        with pymupdf.open(stream=saved) as a, pymupdf.open(stream=at_once) as b:
            first, second = a[0], b[0]
            for one, other in zip(first.annots(), second.annots()):
                self.assertEqual(one.get_pixmap(dpi=100).samples, other.get_pixmap(dpi=100).samples, one)
        with pymupdf.open(stream=saved) as pdf:
            page = pdf[0]
            attached, = [a for a in page.annots() if a.type[1] == "FileAttachment"]
            self.assertEqual((attached.file_info["filename"], attached.get_file()), ("other.txt", b"1,2\n"))

    def test_open_sizes_follow_from_what_is_in_them(self):
        picture = self.out / "wide.png"
        Image.new("RGB", (300, 100), (0, 0, 255)).save(picture, dpi=(300, 300))
        data = self.edit(sheet(), dict(Do="comment", At=1, Several=[
            dict(Kind="TextBox", Area=[20, 20, 0, 0], Text="Eine Zeile"), dict(Kind="TextBox", Area=[20, 50, 70, 0], Text="Mehrere Zeilen, die umbrechen"),
            dict(Kind="Stamp", Area=[20, 120, 0, 30], Label="Entwurf"), dict(Kind="Stamp", Area=[20, 160, 90, 0], Label="Entwurf"),
            dict(Kind="Stamp", Area=[20, 200, 60, 0], Picture=str(picture)), dict(Kind="Stamp", Area=[20, 230, 0, 30], Picture=str(picture)), dict(Kind="Stamp", Area=[20, 270, 0, 0], Picture=str(picture)),
            dict(Kind="TextBox", Area=[150, 100, 60, 30], Text="Ziel", Width=1, Points=[[100, 60]])]))
        found = [c["Area"] for c in self.comments(data)[0]]
        self.assertGreater(found[0]["Width"], 55)
        self.assertLess(found[0]["Height"], 20)
        self.assertEqual(found[1]["Width"], 70)
        self.assertGreater(found[1]["Height"], 40)
        self.assertGreater(found[2]["Width"], 80)
        self.assertAlmostEqual(found[2]["Width"] / found[2]["Height"], found[3]["Width"] / found[3]["Height"], 1)
        self.assertEqual([(a["Width"], a["Height"]) for a in found[4:7]], [(60, 20), (90, 30), (72, 24)])
        with pymupdf.open(stream=data) as pdf:
            page = pdf[0]
            texts = [a.get_text().split() for a in page.annots()]
            self.assertEqual(texts[:4], ["Eine Zeile".split(), "Mehrere Zeilen, die umbrechen".split(), ["Entwurf"], ["Entwurf"]])
        # The line goes to the side that is nearest, with a bend before it.
        self.close(self.comments(data)[0][7]["Callout"], [[100, 60], [140, 115], [150, 115]])

    def test_pictures_are_the_ones_that_were_given(self):
        scene = Image.new("RGB", (48, 32), (255, 255, 255))
        scene.paste((255, 0, 0), (0, 0, 24, 16))
        scene.paste((0, 128, 0), (24, 16, 48, 32))
        paths = []

        def add(name, image, **options):
            paths.append(self.out / name)
            image.save(paths[-1], **options)
        exif = {i: Image.Exif() for i in range(1, 9)}
        for i, e in exif.items():
            e[0x112] = i
        turned = {1: None, 2: Image.Transpose.FLIP_LEFT_RIGHT, 3: Image.Transpose.ROTATE_180, 4: Image.Transpose.FLIP_TOP_BOTTOM, 5: Image.Transpose.TRANSPOSE,
                  6: Image.Transpose.ROTATE_90, 7: Image.Transpose.TRANSVERSE, 8: Image.Transpose.ROTATE_270}
        # A camera that was turned stores the picture turned the other way and says how it was held.
        for i, way in turned.items():
            add(f"turned{i}.jpg", scene if way is None else scene.transpose(way), quality=95, subsampling=0, exif=exif[i])
        add("plain.png", scene)
        add("few.png", scene.quantize(8))
        add("plain.gif", scene.quantize(8))
        add("plain.bmp", scene)
        add("plain.tif", scene)
        add("ink.jpg", scene.convert("CMYK"), quality=95, subsampling=0)
        steps = [dict(Kind="Stamp", Area=[10 + 55 * (i % 4), 10 + 40 * (i // 4), 48, 32], Picture=str(p)) for i, p in enumerate(paths)]
        # Inks mean something exact only together with a profile.
        data = self.edit(sheet(), dict(Do="comment", At=1, Several=steps), expected={PENDING})
        with pymupdf.open(stream=data) as pdf:
            for image, name in ((pdf[0].get_pixmap(dpi=72), "MuPDF"), (self.drawn(data, dpi=72), "own")):
                pixel = image.pixel if name == "MuPDF" else lambda x, y: image.getpixel((x, y))
                for step, path in zip(steps, paths):
                    x, y = step["Area"][:2]
                    for at, wanted in (((12, 8), (255, 0, 0)), ((36, 24), (0, 128, 0)), ((36, 8), (255, 255, 255)), ((12, 24), (255, 255, 255))):
                        with self.subTest(path=path.name, at=at, by=name):
                            found = pixel(x + at[0], y + at[1])[:3]
                            # Inks have no exact color on a screen.
                            self.assertLess(max(abs(a - b) for a, b in zip(found, wanted)), 80 if "ink" in path.name else 12, found)
        kinds_of = [pypdf.PdfReader(BytesIO(data)).pages[0]["/Annots"][i].get_object()["/AP"]["/N"]["/Resources"]["/XObject"]["/Im"] for i in range(len(paths))]
        self.assertEqual([im["/Filter"] for im in kinds_of], ["/DCTDecode"] * 8 + ["/FlateDecode"] * 5 + ["/DCTDecode"])
        self.assertEqual(kinds_of[0]._data, paths[0].read_bytes())

    def test_answers_and_decisions_belong_to_a_comment(self):
        data = self.edit(sheet(), dict(Do="author", Text="Ann"), dict(Do="comment", At=1, Comment=dict(Kind="Note", Place=[20, 20], Text="Warum?")),
                         dict(Do="author", Text="Bob"), dict(Do="reply", At=1, Index=0, Text="Darum."), dict(Do="reply", At=1, Index=1, Text="Aha."),
                         dict(Do="state", At=1, Index=0, Text="Accepted"), dict(Do="state", At=1, Index=0, Text="Completed"), dict(Do="check", At=1, Index=0, By=1), dict(Do="check", At=1, Index=0, By=0))
        self.assertEqual(self.report[-1]["Steps"], ["Uncheck comment", "Check comment", "Set state of comment", "Set state of comment", "Reply to comment", "Reply to comment", "Add comment"])
        self.assertEqual(self.threads(data), [[(0, "Ann", "Warum?", ""), (1, "Bob", "Darum.", ""), (2, "Bob", "Aha.", ""), (1, "Bob", "Accepted set by Bob", "Accepted"),
                                               (2, "Bob", "Completed set by Bob", "Completed"), (1, "Bob", "Marked set by Bob", "Marked"), (2, "Bob", "Unmarked set by Bob", "Unmarked")]])
        self.assertEqual([(c["Text"], c["Author"], c["ReplyTo"], c["Hidden"]) for c in self.comments(data)[0]],
                         [("Warum?", "Ann", None, False), ("Darum.", "Bob", 0, True), ("Aha.", "Bob", 1, True)])
        # They do not lie over the page. Only the first one is seen.
        alone = self.edit(sheet(), dict(Do="comment", At=1, Comment=dict(Kind="Note", Place=[20, 20], Text="Warum?")))
        with pymupdf.open(stream=data) as a, pymupdf.open(stream=alone) as b:
            self.assertEqual(a[0].get_pixmap().samples, b[0].get_pixmap().samples)
        # All of it goes with the comment, and all of it comes back.
        steps = [dict(Do="uncomment", At=1, Indices=[0]), dict(Do="undo"), dict(Do="redo")]
        gone = self.edit(data, *steps[:1])
        self.assertNotIn("/Annots", Facts(gone).reader.pages[0])
        self.assertEqual(self.threads(self.edit(data, *steps[:2])), self.threads(data))
        self.assertEqual(self.threads(self.edit(data, *steps)), [])
        # An answer alone leaves the question.
        self.assertEqual([[m[2] for m in t] for t in self.threads(self.edit(data, dict(Do="uncomment", At=1, Indices=[1])))],
                         [["Warum?", "Accepted set by Bob", "Completed set by Bob", "Marked set by Bob", "Unmarked set by Bob"]])
        self.edit(sheet(), dict(Do="comment", At=1, Comment=dict(Kind="Note", Text="x")), dict(Do="reply", At=1, Text="x", Fails="InvalidOperationException"))

    def test_text_is_marked_where_it_stands(self):
        data = sheet(content=b"BT /F 10 Tf 10 300 Td (alpha beta gamma) Tj 0 -20 Td (delta alpha) Tj 0 -20 Td (beta) Tj ET")
        saved = self.edit(data, dict(Do="mark", Text="ALPHA BETA"), dict(Do="mark", Text="Alpha", By=1), dict(Do="mark", Text="delta", Comment=dict(Kind="Redaction", Overlay="x", Format=dict(Size=0))),
                          expected={PENDING})
        self.assertEqual([len(r["Steps"]) for r in self.report], [1, 1, 2])
        found = self.comments(saved)[0]
        self.assertEqual([(c["Is"], len(c["Areas"])) for c in found], [("PdfTextMark", 1), ("PdfTextMark", 2), ("PdfRedactionMark", 1)])
        with pymupdf.open(stream=saved) as pdf:
            page = pdf[0]
            for mark, wanted in zip(page.annots(), (["alpha beta"], ["alpha", "beta"], ["delta"])):
                corners = mark.vertices
                got = [page.get_textbox(pymupdf.Quad(corners[i:i+4]).rect).strip() for i in range(0, len(corners), 4)]
                self.assertEqual(got, wanted)
        self.edit(data, dict(Do="mark", At=1, First=0, Last=5, Comment=dict(Kind="Note")), fail="Expected a mark on text")

    def test_a_suggestion_strikes_the_old_text_out(self):
        data = sheet(content=b"BT /F 10 Tf 10 300 Td (alpha beta gamma) Tj ET")
        saved = self.edit(data, dict(Do="author", Text="Ann"), dict(Do="suggest", At=1, First=6, Last=4, Text="BETA"), dict(Do="suggest", At=1, First=5, Last=0, Text=", "), dict(Do="suggest", At=1, First=0, Last=5, Text=""))
        found = self.comments(saved)[0]
        self.assertEqual([(c["Is"], c["Text"], c["ReplyTo"]) for c in found], [("PdfCaret", "BETA", None), ("PdfTextMark", "BETA", None), ("PdfCaret", ", ", None), ("PdfTextMark", "", None)])
        self.assertEqual([self.entries(saved, i).get("/IT") for i in range(4)], ["/Replace", "/StrikeOutTextEdit", None, None])
        self.assertEqual([self.entries(saved, i).get("/RT") for i in range(4)], [None, "/Group", None, None])
        self.assertEqual([len(t) for t in self.threads(saved)], [1, 1, 1])
        # The sign stands behind the word, and the two of them are one: one color, one place, one end.
        self.assertAlmostEqual(found[0]["Area"]["Left"] + found[0]["Area"]["Width"] / 2, 10 + 10 * 6, 1)
        changed = self.edit(saved, dict(Do="change", At=1, Index=1, Comment=dict(Color="00AA00", Text="Beta")))
        self.assertEqual([(c["Color"], c["Text"]) for c in self.comments(changed)[0][:2]], [(0xaa00, "Beta")] * 2)
        with pymupdf.open(stream=changed) as pdf:
            page = pdf[0]
            for annot in list(page.annots())[:2]:
                pix = annot.get_pixmap(dpi=288).samples
                colors = [pix[i:i+3] for i in range(0, len(pix), 3)]
                red, green, blue = min(colors, key=sum)
                self.assertGreater(green, max(red, blue) + 80)
        moved = self.edit(saved, dict(Do="shift", At=1, Index=1, Area=[5, 0]))
        self.close([c["Bounds"]["Left"] for c in self.comments(moved)[0]], [c["Bounds"]["Left"] + (5 if i < 2 else 0) for i, c in enumerate(found)])
        self.assertEqual(len(self.comments(self.edit(saved, dict(Do="uncomment", At=1, Indices=[1])))[0]), 2)

    def test_tags_know_the_comments(self):
        data = atlas(True)
        saved = self.edit(data, dict(Do="author", Text="Ann"), dict(Do="comment", At=2, Several=[dict(Kind="Note", Place=[20, 20], Text="a"), dict(Kind="Ink", Strokes=[[[1, 1], [9, 9]]])]),
                          dict(Do="reply", At=2, Index=-2, Text="b"))
        before, after = Facts(data).tags(), Facts(saved).tags()
        self.assertEqual(json.dumps(after).count('"Annot"'), 3)
        self.assertEqual(json.dumps(before).count('"Annot"'), 0)
        gone = self.edit(saved, dict(Do="uncomment", At=2, Indices=None))
        self.assertEqual(json.dumps(Facts(gone).tags()).count('"Annot"'), 0)

    def test_the_version_grows_with_the_kind(self):
        old = sheet().replace(b"%PDF-1.7", b"%PDF-1.4")
        for kind, version in ((dict(Kind="Highlight", Areas=[[20, 20, 60, 12]]), "1.5"), (dict(Kind="TextBox", Text="x"), "1.6"), (dict(Kind="Redaction", Areas=[[20, 20, 60, 12]]), "1.7")):
            with self.subTest(kind=kind["Kind"]):
                saved = self.edit(old, dict(Do="comment", At=1, Comment=kind), expected={PENDING, ("font.requiredMetrics", "Error")})
                self.assertTrue(saved.startswith(b"%PDF-" + version.encode()))
                appended = self.edit(old, dict(Do="comment", At=1, Comment=kind), Revision=True, expected={PENDING})
                self.assertTrue(appended.startswith(old))
                self.assertEqual(Facts(appended).root["/Version"], "/" + version)

    def test_what_cannot_be_is_refused(self):
        far = 1e7
        wrong = [dict(Kind="Highlight"), dict(Kind="Highlight", Areas=[[20, 20, 0, 12]]), dict(Kind="Highlight", Areas=[[20, 20, 10, far]]), dict(Kind="Note", Place=[far, 1]), dict(Kind="Note", Icon=""),
                 dict(Kind="Ink", Strokes=[]), dict(Kind="Ink", Strokes=[[[1, 1]]], Width=0), dict(Kind="Line", Points=[[1, 1], [1, 1]]), dict(Kind="Rectangle", Area=[1, 1, -5, 5]),
                 dict(Kind="Rectangle", Cloud=3), dict(Kind="Rectangle", Dashes=[0]), dict(Kind="Rectangle", Dashes=[-1, 1]), dict(Kind="Polygon", Points=[[1, 1], [2, 2]]), dict(Kind="Stamp"),
                 dict(Kind="Stamp", Label="x" * 128), dict(Kind="Highlight", Areas=[[20, 20, 60, 12]], Opacity=1.5), dict(Kind="Highlight", Areas=[[20, 20, 60, 12]], Color="1FFFFFF"),
                 dict(Kind="Highlight", Areas=[[20, 20, 60, 12]], Text="\0"), dict(Kind="File", Place=[1, 1]), dict(Kind="File", Place=[1, 1], Data="00", MediaType="x"), dict(Kind="File", Data="00", FileName=""),
                 dict(Kind="TextBox", Text="x", Format=dict(Size=0)), dict(Kind="TextBox", Text="x", Format=dict(Size=float("1e9"))), dict(Kind="TextBox", Text="x", Format=dict(LineSpacing=0)),
                 dict(Kind="TextBox", Text="x", Points=[[1, 1], [2, 2], [3, 3], [4, 4]])]
        self.edit(sheet(), *(dict(Do="comment", At=1, Comment=c, Fails="ArgumentException") for c in wrong))
        self.assertEqual(self.report[-1]["Steps"], [])
        broken = self.out / "broken.png"
        broken.write_bytes(b"\x89PNG\r\n\x1a\n" + bytes(40))
        self.edit(sheet(), dict(Do="comment", At=1, Comment=dict(Kind="Stamp", Picture=str(broken)), Fails="InvalidDataException"),
                  dict(Do="comment", At=2, Comment=dict(Kind="Note"), Fails="ArgumentOutOfRangeException"))

    def test_a_signature_can_leave_comments_open(self):
        OfflineTrust.setUpClass()
        note = dict(Kind="TextBox", Area=[20, 20, 60, 30], Text="Einverstanden")
        for level in (1, 2, 3):
            data = signing.initial(OfflineTrust.author, level)
            steps = dict(Do="author", Text="Ann"), dict(Do="comment", At=1, Comment=note), dict(Do="mark", Text="nothing"), dict(Do="reply", At=1, Text="Ja"), dict(Do="shift", At=1, Index=0, Area=[2, 2])
            with self.subTest(level=level):
                if level < 3:
                    self.edit(data, *steps, fail="UnauthorizedAccessException")
                    continue
                saved = self.edit(data, *steps, Revision=True, expected={("ReaderWarning", "Limitation")})
                self.assertTrue(saved.startswith(data))
                self.assertEqual([c["Text"] for c in self.comments(saved)[0]], ["Einverstanden", "Ja"])

    def test_a_password_can_leave_comments_open(self):
        note = dict(Kind="Highlight", Areas=[[20, 20, 60, 12]], Text="Geheim")
        for method in (pymupdf.PDF_ENCRYPT_RC4_128, pymupdf.PDF_ENCRYPT_AES_256):
            with self.subTest(method=method):
                data = encrypted(method, pymupdf.PDF_PERM_ANNOTATE | pymupdf.PDF_PERM_COPY, sheet())
                saved = self.edit(data, dict(Do="comment", At=1, Comment=note), password="reader")
                self.assertNotIn("Geheim".encode("utf-16-be"), saved)
                self.assertNotIn(b"Geheim", saved)
                self.assertEqual(self.comments(saved, "reader")[0][0]["Text"], "Geheim")
                self.edit(encrypted(method, pymupdf.PDF_PERM_COPY, sheet()), dict(Do="comment", At=1, Comment=note), password="reader", fail="UnauthorizedAccessException")

    def test_a_window_goes_with_its_comment(self):
        notes = dict(note=b"<< /Type /Annot /Subtype /Text /Rect [20 300 40 320] /Contents (a) /NM (a) /T (Bob) /Popup @popup /F 4 >>",
                     popup=b"<< /Type /Annot /Subtype /Popup /Rect [100 200 200 300] /Parent @note /Open true >>",
                     lone=b"<< /Type /Annot /Subtype /Text /Rect [20 260 40 280] /Contents (b) /NM (b) /T (Bob) /F 4 >>",
                     window=b"<< /Type /Annot /Subtype /Popup /Rect [100 100 200 200] /Parent @lone >>",
                     link=b"<< /Type /Annot /Subtype /Link /Rect [0 0 9 9] /Border [0 0 0] >>")
        data = sheet(entries=b"/Annots [@popup @note @link @lone @window]", extra=notes)
        self.assertEqual([(c["Index"], c["Text"]) for c in self.comments(data)[0]], [(1, "a"), (3, "b")])
        saved = self.edit(data, dict(Do="uncomment", At=1, Indices=[1]))
        self.assertEqual([self.entries(saved, i)["/Subtype"] for i in range(3)], ["/Link", "/Text", "/Popup"])
        saved = self.edit(data, dict(Do="uncomment", At=1, Indices=[1, 3]))
        self.assertEqual([a["/Subtype"] for a in map(lambda r: r.get_object(), Facts(saved).reader.pages[0]["/Annots"])], ["/Link"])

    def test_a_stamp_keeps_the_look_that_others_gave_it(self):
        look = core.stream(b"1 0 0 rg 0 0 40 20 re f 0 0 1 rg 10 0 20 20 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 40 20] /Matrix [0 1 -1 0 0 0]")
        stamp = b"<< /Type /Annot /Subtype /Stamp /Rect [100 200 120 240] /Name /SBApproved /NM (s) /T (Bob) /F 4 /AP << /N @look >> >>"
        data = sheet(entries=b"/Annots [@stamp]", extra=dict(stamp=stamp, look=look))

        def seen(saved):
            pictures = []
            with pymupdf.open(stream=saved) as pdf:
                pix = pdf[0].get_pixmap(dpi=72)
                pictures.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
            pictures.append(self.drawn(saved, dpi=72))
            return [[p.getpixel((110, y)) for y in (105, 120, 135)] for p in pictures]
        full = [(255, 0, 0), (0, 0, 255), (255, 0, 0)]
        self.assertEqual(seen(data), [full] * 2)
        paler = self.edit(data, dict(Do="change", At=1, Index=0, Comment=dict(Opacity=.5, Text="x")))
        # The blue part covers the red one before both of them are seen through.
        for colors in seen(paler):
            for found, wanted in zip(colors, [(255, 127, 127), (127, 127, 255), (255, 127, 127)]):
                self.assertLess(max(abs(a - b) for a, b in zip(found, wanted)), 3, colors)
        # What this library has veiled it can unveil. What others have veiled can only become paler.
        again = self.edit(paler, dict(Do="change", At=1, Index=0, Comment=dict(Opacity=1)))
        self.assertEqual(seen(again), [full] * 2)
        veiled = sheet(entries=b"/Annots [@stamp]", extra=dict(stamp=stamp.replace(b"/F 4", b"/F 4 /CA .5"), look=look))
        self.edit(veiled, dict(Do="change", At=1, Index=0, Comment=dict(Opacity=.8), Fails="NotSupportedException"))
        self.edit(veiled, dict(Do="change", At=1, Index=0, Comment=dict(Opacity=.2)))
        # Another size is the same picture, another label another one.
        larger = self.edit(data, dict(Do="change", At=1, Index=0, Comment=dict(Area=[100, 100, 20, 60])))
        self.assertEqual(self.entries(larger)["/AP"], self.entries(data)["/AP"])
        self.assertEqual(seen(larger)[0], [(255, 0, 0), (0, 0, 255), (0, 0, 255)])
        self.assertNotEqual(self.entries(self.edit(data, dict(Do="change", At=1, Index=0, Comment=dict(Label="Geprüft"))))["/AP"], self.entries(data)["/AP"])

    def test_text_boxes_speak_every_language(self):
        lines = ["Größe – „Zitat“ 12 € fi", "مرحبا بالعالم 123", "שלום עולם 45", "नमस्ते दुनिया क्षत्रिय", "สวัสดีชาวโลก", "日本語のテキスト、中文", "한국어 텍스트", "Привет, мир! Ελληνικά", "é ä q\u0308\u0304", "→ ∑ ∞ ☎ ✓"]
        text = "\n".join(lines)
        for modern in (False, True):
            data = self.edit(sheet(modern=modern), dict(Do="comment", At=1, Comment=dict(Kind="TextBox", Area=[10, 10, 220, 0], Text=text, Format=dict(Size=11))))
            self.assertEqual(self.comments(data)[0][0]["Text"], text)
            # The text can be read again from what is drawn, in the order in which it is written.
            look = pypdf.PdfReader(BytesIO(data)).pages[0]["/Annots"][0].get_object()["/AP"]["/N"].get_object()
            fonts = [f.get_object() for f in look["/Resources"]["/Font"].values()]
            self.assertTrue(all(f["/Subtype"] == "/Type0" and "/ToUnicode" in f for f in fonts))
            self.assertTrue(all("+" in f["/BaseFont"] for f in fonts))
            self.assertLess(len(data), 400_000)
            with pymupdf.open(stream=data) as pdf:
                page = pdf[0]
                note = next(page.annots())
                found = note.get_text()
                for line in lines[:1] + lines[4:8]:
                    self.assertIn("".join(line.split()), "".join(found.split()))
            # Nothing falls out of the page, and nothing is an empty box.
            self.assertNotIn("\ufffd", found)

    def test_a_locked_comment_stays(self):
        note = dict(Kind="Note", Place=[20, 20], Text="a")
        data = self.edit(sheet(), dict(Do="author", Text="Ann"), dict(Do="comment", At=1, Comment=dict(note, Locked=True)))
        self.assertEqual(self.entries(data)["/F"], str(4 | 8 | 16 | 128 | 512))
        self.edit(data, dict(Do="change", At=1, Index=0, Comment=dict(Text="b"), Fails="UnauthorizedAccessException"), dict(Do="shift", At=1, Index=0, Area=[1, 1], Fails="UnauthorizedAccessException"),
                  dict(Do="uncomment", At=1, Indices=[0], Fails="UnauthorizedAccessException"))
        # Answers are still possible, and it can be unlocked.
        saved = self.edit(data, dict(Do="author", Text="Ann"), dict(Do="reply", At=1, Index=0, Text="c"), dict(Do="change", At=1, Index=0, Comment=dict(Text="b", Locked=False)), dict(Do="uncomment", At=1, Indices=[0]))
        self.assertEqual(self.comments(saved), [[]])


if __name__ == "__main__":
    unittest.main()
