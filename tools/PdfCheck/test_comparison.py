"""Two versions of a document: what differs in their pages, text, pictures, drawings, links, comments and fields, and what only looks so."""
from base64 import b64encode
import json
import os
import subprocess
import unittest

import numpy
from PIL import Image
import pymupdf

import test_pdf as core
from atlas import atlas, build
from test_access_rights import encrypted
from test_content_editing import Content, LOGO, TEXT, logo, scene
from test_form_editing import STARS
from test_recognition import scan
from test_redaction_editing import picture, saved

BOLD = TEXT.replace(b"/Helvetica", b"/Helvetica-Bold")
FIRST = ("The heating of the house was planned in", "spring and carried out in summer. All", "rooms were taken into account.")
SECOND = ("What speaks for it above all are the lower", "costs. According to the engineers they go", "down by 38 percent, which is 12,450 a year.")
THIRD = ("Two inspectors looked at the work in the", "autumn, and they found nothing that had", "to be done again.")
FOURTH = ("A part of the old pipes stays in the walls", "for now, because nobody needs the room", "that they take up there.")
NEW = ("Meters have been put up in each of the", "apartments. They send what they count", "once a day, so nobody has to read them.")


def said(x, y, *lines, font=b"/T 10 Tf"):
    """Lines of text below each other. The first one has its feet at the given place."""
    return b"BT %s 12 TL %g %g Td " % (font, x, y) + b" T* ".join(b"(%s) Tj" % (line if isinstance(line, bytes) else line.encode("cp1252")) for line in lines) + b" ET\n"


def told(*paragraphs, top=300):
    """Paragraphs with a gap between them, from the top of the page on."""
    result = b""
    for lines in paragraphs:
        result += said(20, top, *lines)
        top -= 12 * len(lines) + 8
    return result


def book(*pages, catalog=b"", extra=None):
    """A document. Each page is its content, or that with more entries."""
    parts = {"root": b"<< /Type /Catalog /Pages @pages " + catalog + b" >>",
             "pages": b"<< /Type /Pages /Count %d /Kids [%s] >>" % (len(pages), b" ".join(b"@page%d" % (i + 1) for i in range(len(pages)))),
             "text": TEXT, "bold": BOLD, "image": logo(), "other": picture(40, 20, b"\x20\x90\x40" * 400 + b"\xf0\xe0\x10" * 400, b"/ColorSpace /DeviceRGB /BitsPerComponent 8")}
    for number, page in enumerate(pages, 1):
        content, entries = page if isinstance(page, tuple) else (page, b"")
        size = b"" if b"/MediaBox" in entries else b"/MediaBox [0 0 240 340] "
        parts[f"page{number}"] = b"<< /Type /Page /Parent @pages %s/Resources << /Font << /T @text /B @bold >> /XObject << /Im @image /Other @other >> >> /Contents @content%d %s >>" % (size, number, entries)
        parts[f"content{number}"] = core.stream(content)
    return build({**parts, **(extra or {})})


def drawn(x, y, width=40, height=20, name=b"Im"):
    return b"q %g 0 0 %g %g %g cm /%s Do Q\n" % (width, height, x, y, name)


class Comparing(Content):
    def compare(self, before, after, fail=None, **options):
        """What differs: its kind, what it is, and what stands there before and after."""
        files = [self.out / "before.pdf", self.out / "after.pdf"]
        for path, data in zip(files, (before, after)):
            path.write_bytes(data)
        more = [json.dumps(options)] if options else []
        if fail:
            p = subprocess.run([*core.CHECK, "versions", *files, *more], capture_output=True, timeout=60, env=os.environ)
            self.assertEqual(p.returncode, 2, p.stderr)
            self.assertIn(fail, p.stderr.decode("utf-8"))
            return None
        p = core.probe("versions", files[0], str(files[1]), *more, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.result = json.loads(p.stdout)
        self.assertEqual(self.result["Same"], not self.result["Differences"])
        self.assertEqual({(side, p[side]) for p in self.result["Pages"] if p["Changed"] for side in ("Before", "After") if p[side]} >=
                         {(side, d[side]["Page"]) for d in self.result["Differences"] for side in ("Before", "After") if d[side]}, True)
        return [(d["Kind"], d["Content"], *((d[side] or {}).get("Text") for side in ("Before", "After"))) for d in self.result["Differences"]]

    def places(self, number):
        """Where a difference stands: for each version the page, and the box around it."""
        found = self.result["Differences"][number]
        return [None if not (p := found[side]) else (p["Page"], *(round(f(v[k] for v in p["Areas"] for k in ks)) for f, ks in ((min, (0, 4)), (min, (1, 3)), (max, (2, 6)), (max, (5, 7)))))
                for side in ("Before", "After")]

    def pages(self):
        return [(p["Before"], p["After"], *(["moved"] if p["Moved"] else [])) for p in self.result["Pages"]]


class TestText(Comparing):
    def test_a_document_is_like_itself(self):
        for data in (atlas(), atlas(True), scene(told(FIRST, SECOND)), scan(), book(told(FIRST), b"", told(FIRST), b"")):
            self.assertEqual(self.compare(data, data), [])
            self.assertEqual([p[:2] for p in self.pages()], [(n, n) for n in range(1, len(self.pages()) + 1)])

    def test_words(self):
        other = [line.replace("38", "41").replace("12,450", "13,900").replace("above all are", "are").replace("engineers", "engineers of the town") for line in SECOND]
        old, new = book(told(FIRST, SECOND, THIRD)), book(told(FIRST, other, THIRD))
        self.assertEqual(self.compare(old, new), [("Deleted", "Text", "above all", ""), ("Inserted", "Text", "", "of the town"), ("Changed", "Text", "38", "41"), ("Changed", "Text", "12,450", "13,900")])
        # Something that is not there stands behind the word before it.
        (_, x, y, r, t), (_, x2, y2, r2, t2) = self.places(0)
        self.assertEqual((x2, r2, y2, t2), (x - 3, x - 3, y, t))
        self.assertGreater(r - x, 38)
        (_, x, _, r, _), (_, x2, _, r2, _) = self.places(1)
        self.assertEqual((x, x2 - 3), (r, r))
        self.assertEqual(self.compare(new, old), [("Inserted", "Text", "", "above all"), ("Deleted", "Text", "of the town", ""), ("Changed", "Text", "41", "38"), ("Changed", "Text", "13,900", "12,450")])

    def test_words_between_others_belong_together(self):
        other = ("Two inspectors looked at the work in the", "autumn, and one of them wrote that it had", "to be started anew.")
        self.assertEqual(self.compare(book(told(THIRD)), book(told(other))),
                         [("Changed", "Text", "they found nothing", "one of them wrote"), ("Inserted", "Text", "", "it"), ("Changed", "Text", "done again", "started anew")])

    def test_other_line_ends_are_no_difference(self):
        words = " ".join(FIRST).split(" ")
        for each in (4, 5, 9):
            lines = [" ".join(words[i:i + each]) for i in range(0, len(words), each)]
            self.assertEqual(self.compare(book(told(FIRST, SECOND)), book(told(lines, SECOND))), [])
        divided = ("The heating of the house was plan-", "ned in spring and carried out in summer.", "All rooms were taken into account.")
        self.assertEqual(self.compare(book(told(FIRST)), book(told(divided))), [])

    def test_other_page_ends_are_no_difference(self):
        old = book(told(FIRST, SECOND, THIRD), told(FOURTH))
        self.assertEqual(self.compare(old, book(told(FIRST, SECOND), told(THIRD, FOURTH))), [])
        # A paragraph goes on on the next page.
        self.assertEqual(self.compare(old, book(told(FIRST, SECOND, THIRD[:2]), told(THIRD[2:], FOURTH))), [])
        self.assertEqual(self.compare(old, book(told(FIRST, NEW, SECOND), told(THIRD, FOURTH))), [("Inserted", "Text", "", " ".join(NEW))])
        self.assertEqual(self.places(0)[0], (1, 20, 77, 20, 86))
        # What makes the text longer can make a page more, which has nothing new itself.
        self.assertEqual(self.compare(old, book(told(FIRST), told(NEW, SECOND), told(THIRD, FOURTH))), [("Inserted", "Text", "", " ".join(NEW))])
        self.assertEqual(len(self.pages()), 3)

    def test_paragraphs_at_another_place(self):
        old, new = book(told(FIRST, SECOND, THIRD, FOURTH)), book(told(SECOND, THIRD, FOURTH, FIRST))
        text = " ".join(FIRST)
        self.assertEqual(self.compare(old, new), [("Moved", "Text", text, text)])
        self.assertEqual([p[0:3:2] for p in self.places(0)], [(1, 33), (1, 165)])
        other = text.replace("summer", "autumn")
        lines = [FIRST[0], FIRST[1].replace("summer", "autumn"), FIRST[2]]
        self.assertEqual(self.compare(old, book(told(SECOND, THIRD, FOURTH, lines))), [("Moved", "Text", text, other), ("Changed", "Text", "summer", "autumn")])

    def test_looks(self):
        def two(second, extra=b""):
            return book(said(20, 300, "It costs") + second + extra)
        plain = two(said(62, 300, "nothing"))
        for other, look in ((said(62, 300, "nothing", font=b"/B 10 Tf"), dict(Bold=True)), (said(62, 300, "nothing", font=b"/T 12 Tf"), dict(Size=12)),
                            (b"1 0 0 rg " + said(62, 300, "nothing"), dict(Color="ff0000")), (said(62, 300, "nothing") + b"62 298 32.2 .5 re f ", dict(Underline=True))):
            self.assertEqual(self.compare(plain, two(other)), [("Changed", "Formatting", "nothing", "nothing")])
            before, after = (self.result["Differences"][0][side]["Format"] for side in ("Before", "After"))
            self.assertEqual({k: v for k, v in after.items() if before[k] != v and k != "Font"}, look)
        self.assertEqual(self.compare(plain, two(other), Content="Text, Pictures"), [])

    def test_upper_and_lower_case(self):
        old, new = book(told(FIRST)), book(told([FIRST[0].upper(), *FIRST[1:]]))
        self.assertEqual(len(self.compare(old, new)), 1)
        self.assertEqual(self.compare(old, new, MatchCase=False), [])

    def test_signs_that_look_the_same(self):
        ligature = TEXT.replace(b"/WinAnsiEncoding", b"<< /Type /Encoding /BaseEncoding /WinAnsiEncoding /Differences [1 /fi] >>")
        old = book(said(20, 300, "The first field of five"))
        new = book(said(20, 300, b"The \\001rst\\240\\001eld of \\001ve"), extra={"text": ligature})
        self.assertEqual(self.texts(new, 1)[0].replace("\u00a0", " ").replace("\ufb01", "fi"), "The first field of five")
        self.assertEqual(self.compare(old, new), [])

    def test_dots_in_a_list_of_contents(self):
        def line(title, page):
            return title + "." * (40 - 2 * (len(title) // 2)) + page
        old = book(told([line("Costs", "3")], [line("Work", "7")]))
        self.assertEqual(self.compare(old, book(told([line("Lower costs", "3")], [line("Work", "9")]))), [("Changed", "Text", "Costs", "Lower costs"), ("Changed", "Text", "7", "9")])

    def test_headers_and_page_numbers(self):
        def pages(title, *texts):
            return [said(20, 325, title) + told(text, top=290) + said(100, 12, "Page %d of %d" % (i, len(texts))) for i, text in enumerate(texts, 1)]
        texts = FIRST, SECOND, THIRD, FOURTH
        old = book(*pages("Report", *texts))
        # The pages count from one again.
        self.assertEqual(self.compare(old, book(*pages("Report", FIRST, NEW, SECOND, THIRD, FOURTH))), [("Inserted", "Pages", None, "")])
        self.assertEqual(self.compare(old, book(*pages("Final report", *texts))), [("Changed", "Text", "Report", "Final report")] * 4)
        self.assertEqual([d["Repeated"] for d in self.result["Differences"]], [False, True, True, True])

    def test_numbers_in_a_table_are_no_page_numbers(self):
        def table(*rows):
            return b"".join(said(20 + 60 * k, 60 - 14 * i, cell) for i, row in enumerate(rows) for k, cell in enumerate(row))
        rows = [("Gas", "21", "12"), ("Power", "4", "3"), ("Work", "9", "1")]
        self.assertEqual(self.compare(book(told(FIRST) + table(*rows)), book(told(FIRST) + table(*rows, ("Meters", "0", "4")))),
                         [("Inserted", "Text", "", "Meters"), ("Inserted", "Text", "", "0"), ("Inserted", "Text", "", "4")])
        # In the old version they would stand behind the last row.
        self.assertEqual([self.places(i)[0] for i in range(3)], [(1, 146, 301, 146, 310)] * 3)

    def test_recognized_text_is_compared_instead_of_the_picture(self):
        old, new = (self.edit(scan(), dict(Do="recognized", At=1, Lines=[[dict(Text=t, Area=[20 + 40 * i, 40, 55 + 40 * i, 52]) for i, t in enumerate(words)]]))
                    for words in (("It", "costs", "nothing"), ("It", "costs", "something")))
        self.assertEqual(self.compare(old, new), [("Changed", "Text", "nothing", "something")])


class TestPages(Comparing):
    PAGES = told(FIRST, SECOND), told(THIRD, FOURTH), told(NEW, FOURTH[:1]), told(SECOND[1:], THIRD[:1])

    def test_pages_come_go_and_move(self):
        one, two, three, four = self.PAGES
        old = book(one, two, three, four)
        self.assertEqual(self.compare(old, book(one, three, four)), [("Deleted", "Pages", "", None)])
        self.assertEqual(self.pages(), [(1, 1), (2, None), (3, 2), (4, 3)])
        self.assertEqual(self.compare(book(one, three, four), old), [("Inserted", "Pages", None, "")])
        self.assertEqual(self.pages(), [(1, 1), (None, 2), (2, 3), (3, 4)])
        self.assertEqual(self.compare(old, book(one, two, b"", three, four)), [("Inserted", "Pages", None, "")])
        self.assertEqual(self.places(0), [None, (3, 0, 0, 240, 340)])
        self.assertEqual(self.compare(old, book(two, three, four, one)), [("Moved", "Pages", "", "")])
        self.assertEqual(self.pages(), [(2, 1), (3, 2), (4, 3), (1, 4, "moved")])
        # What differs on a page that has been moved is still found.
        self.assertEqual(self.compare(old, book(two, three, four, one.replace(b"38", b"41"))), [("Moved", "Pages", "", ""), ("Changed", "Text", "38", "41")])
        self.assertEqual([p["Changed"] for p in self.result["Pages"]], [False, False, False, True])

    def test_a_page_of_another_size(self):
        old, new = book(self.PAGES[0], self.PAGES[1]), book((self.PAGES[0], b"/MediaBox [0 0 240 400]"), self.PAGES[1])
        self.assertEqual(self.compare(old, new), [("Changed", "Pages", "", "")])
        self.assertEqual(self.places(0), [(1, 0, 0, 240, 340), (1, 0, 0, 240, 400)])
        self.assertEqual(self.compare(old, book((self.PAGES[0], b"/Rotate 90"), self.PAGES[1])), [("Changed", "Pages", "", "")])

    def test_a_page_in_the_place_of_another_one(self):
        # Nothing of the old one is there any more.
        self.assertEqual(self.compare(book(told(FIRST), told(SECOND, THIRD), told(FOURTH)), book(told(FIRST), told(NEW), told(FOURTH)))[:1], [("Deleted", "Pages", "", None)])
        self.assertEqual(self.pages(), [(1, 1), (2, None), (None, 2), (3, 3)])

    def test_pages_that_say_the_same(self):
        # Only their look tells them apart.
        pages = [told(FIRST), told(FIRST).replace(b"/T 10", b"/B 10"), told(FIRST).replace(b"/T 10", b"/T 9"), b"0 0 1 rg " + told(FIRST), told(FIRST, top=200)]
        for gone in range(5):
            self.assertEqual(self.compare(book(*pages), book(*pages[:gone], *pages[gone + 1:])), [("Deleted", "Pages", "", None)])
            self.assertEqual(self.places(0), [(gone + 1, 0, 0, 240, 340), None])
        same = [told(FIRST)] * 6
        self.assertEqual(self.compare(book(*same), book(*same[:-1])), [("Deleted", "Pages", "", None)])

    def test_chosen_pages(self):
        one, two, three, four = self.PAGES
        self.assertEqual(self.compare(book(one, two, three), book(four, two, one), PagesBefore=[2], PagesAfter=[2]), [])
        self.assertEqual(self.pages(), [(2, 2)])
        self.compare(book(one, two), book(one, two), PagesAfter=[3], fail="ArgumentOutOfRangeException")
        self.compare(book(one, two), book(one, two), PagesAfter=[1, 1], fail="named twice")
        self.compare(book(one, two), book(one, two), Content=1024, fail="ArgumentException")

    def test_rights(self):
        # Both versions have to allow that their text is copied.
        allowed, forbidden = (encrypted(pymupdf.PDF_ENCRYPT_AES_256, p, book(told(FIRST))) for p in (pymupdf.PDF_PERM_COPY, pymupdf.PDF_PERM_PRINT))
        files = [self.out / "a.pdf", self.out / "b.pdf"]
        for data, right in (((allowed, allowed), True), ((allowed, forbidden), False), ((forbidden, allowed), False)):
            for path, one in zip(files, data):
                path.write_bytes(one)
            p = subprocess.run([*core.CHECK, "versions", *files], capture_output=True, timeout=60, env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"))
            self.assertEqual(p.returncode, 0 if right else 2)
            self.assertEqual(b"UnauthorizedAccessException" in p.stderr, not right)


class TestThings(Comparing):
    def test_pictures(self):
        text = told(FIRST)
        old = book(text + drawn(20, 200) + drawn(120, 200, name=b"Other"))
        # Stored in another way, and drawn at another time.
        self.assertEqual(self.compare(old, book(drawn(120, 200, name=b"Other") + text + drawn(20, 200))), [])
        other = book(text + drawn(20, 200) + drawn(120, 200, name=b"Other"), extra={"image": logo(extra=b"/Interpolate true ")})
        self.assertEqual(self.compare(old, other), [])
        for content, difference in ((drawn(20, 200, name=b"Other") + drawn(120, 200, name=b"Other"), "Changed"), (drawn(20, 200, 60, 30) + drawn(120, 200, name=b"Other"), "Changed"),
                                    (drawn(20, 100) + drawn(120, 200, name=b"Other"), "Moved"), (drawn(120, 200, name=b"Other"), "Deleted"), (drawn(20, 200) + drawn(120, 200, name=b"Other") + drawn(20, 20), "Inserted")):
            self.assertEqual([d[:2] for d in self.compare(old, book(text + content))], [(difference, "Pictures")])
        self.assertEqual(self.places(0), [None, (1, 20, 300, 60, 320)])
        self.assertEqual(self.compare(old, book(text + content), Content="Text, Drawings"), [])

    def test_a_picture_in_another_format(self):
        image = Image.fromarray(LOGO).resize((160, 80), Image.NEAREST)
        old, other = book(told(FIRST) + drawn(20, 200)), book(told(FIRST) + drawn(20, 200, name=b"Other"))
        # Another number of pixels, and those of a photo.
        new = self.edit(old, dict(Do="exchange", At=1, Index=1, Image=b64encode(saved(image, "jpeg", quality=80)).decode()))
        self.assertEqual(self.compare(old, new), [])
        self.assertEqual([d[:2] for d in self.compare(other, new)], [("Changed", "Pictures")])

    def test_what_goes_with_the_text_is_no_difference(self):
        old = book(told(FIRST, SECOND) + drawn(20, 180) + b"1 0 0 rg 100 180 30 20 re f ")
        new = book(told(FIRST, NEW, SECOND) + drawn(20, 136) + b"1 0 0 rg 100 136 30 20 re f ")
        self.assertEqual(self.compare(old, new), [("Inserted", "Text", "", " ".join(NEW))])
        far = book(told(FIRST, NEW, SECOND) + drawn(20, 20) + b"1 0 0 rg 100 20 30 20 re f ")
        self.assertEqual([d[:2] for d in self.compare(old, far)], [("Inserted", "Text"), ("Moved", "Pictures"), ("Moved", "Drawings")])

    def test_drawings(self):
        text = told(FIRST)
        shapes = b"q 1 0 0 rg 20 150 60 40 re f 0 0 1 RG 2 w 120 150 m 180 190 l S Q "
        old = book(text + shapes)
        self.assertEqual(self.compare(old, book(shapes + text)), [])
        for content, difference in ((shapes.replace(b"1 0 0 rg", b"0 1 0 rg"), "Changed"), (shapes.replace(b"2 w", b"4 w"), "Changed"), (shapes.replace(b"180 190 l", b"180 190 l 170 150 l"), "Changed"),
                                    (shapes.replace(b"20 150 60", b"20 90 60"), "Moved"), (shapes.replace(b"20 150 60 40 re f", b""), "Deleted"), (shapes + b"20 40 20 20 re f ", "Inserted")):
            self.assertEqual([d[:2] for d in self.compare(old, book(text + content))], [(difference, "Drawings")], content)
        # The bars of a diagram are one drawing.
        def bars(*heights):
            return b"0 .5 0 rg " + b"".join(b"%d 40 10 %d re f " % (20 + 12 * i, h) for i, h in enumerate(heights))
        self.assertEqual([d[:2] for d in self.compare(book(text + bars(20, 40, 60, 10)), book(text + bars(30, 10, 50, 20)))], [("Changed", "Drawings")])
        self.assertEqual(self.places(0), [(1, 20, 240, 66, 300), (1, 20, 250, 66, 300)])

    def test_the_lines_of_a_table_grow_with_it(self):
        def table(*rows):
            lines = b".5 w " + b"".join(b"20 %d 200 14 re S " % (196 - 14 * i) for i in range(len(rows)))
            return told(FIRST) + lines + b"".join(said(24 + 60 * k, 200 - 14 * i, cell) for i, row in enumerate(rows) for k, cell in enumerate(row))
        rows = [("Gas", "21", "12"), ("Power", "4", "3"), ("Work", "9", "1")]
        self.assertEqual({d[:2] for d in self.compare(book(table(*rows)), book(table(*rows[:2], ("Meters", "0", "4"), rows[2])))}, {("Inserted", "Text")})

    def test_links(self):
        def linked(target, text="here", **more):
            area = b"[80 298 101 308]"
            return book(told((f"Look for it {text} please",)), told(SECOND), told(THIRD, FOURTH), extra={"page1": b"<< /Type /Page /Parent @pages /MediaBox [0 0 240 340] /Resources << /Font << /T @text >> >> /Contents @content1 /Annots [" + (
                b"<< /Type /Annot /Subtype /Link /Rect " + area + b" /Border [0 0 0] " + target + b" >>" if target else b"") + b"] >>"}, **more)
        web, other, page = (b"/A << /S /URI /URI (%s) >>" % a for a in (b"https://example.org/a", b"https://example.org/b", b"x"))
        self.assertEqual(self.compare(linked(web), linked(web)), [])
        self.assertEqual(self.compare(linked(web), linked(other)), [("Changed", "Links", "https://example.org/a", "https://example.org/b")])
        self.assertEqual(self.places(0), [(1, 80, 32, 101, 42)] * 2)
        self.assertEqual(self.compare(linked(web), linked(b"")), [("Deleted", "Links", "https://example.org/a", None)])
        self.assertEqual(self.compare(linked(b""), linked(web)), [("Inserted", "Links", None, "https://example.org/a")])
        # The words of the link are another matter.
        self.assertEqual(self.compare(linked(web), linked(web, "there")), [("Changed", "Text", "here", "there")])
        self.assertEqual(self.compare(linked(b"/Dest [@page2 /Fit]"), linked(b"/Dest [@page3 /Fit]")), [("Changed", "Links", "#2", "#3")])

    def test_links_to_a_place_that_is_on_another_page_now(self):
        link = b"/Annots [<< /Type /Annot /Subtype /Link /Rect [80 298 101 308] /Border [0 0 0] /Dest [@page%d /XYZ 20 %d null] >>]"
        first = told(("Look for it here please",))
        old = book((first, link % (2, 245)), told(FIRST, SECOND, top=300), told(THIRD))
        new = book((first, link % (3, 312)), told(FIRST, NEW), told(SECOND, THIRD))
        self.assertEqual(self.compare(old, new), [("Inserted", "Text", "", " ".join(NEW))])
        # Another place on the same page is not worth a word.
        self.assertEqual(self.compare(old, book((first, link % (2, 312)), told(FIRST, SECOND), told(THIRD))), [])

    def test_comments(self):
        page = book(told(FIRST, SECOND), told(THIRD))
        old = self.edit(page, dict(Do="comment", At=1, Several=[dict(Kind="Note", Place=[200, 100], Text="Is that so?"), dict(Kind="Highlight", Areas=[[20, 77, 60, 10]], Text="The lower costs")]))
        self.assertEqual(self.compare(old, old), [])
        self.assertEqual(self.compare(old, self.edit(old, dict(Do="change", At=1, Index=0, Comment=dict(Text="It is so.")))), [("Changed", "Comments", "Is that so?", "It is so.")])
        self.assertEqual(self.compare(old, self.edit(old, dict(Do="uncomment", At=1, Indices=[1]))), [("Deleted", "Comments", "The lower costs", None)])
        self.assertEqual(self.compare(old, self.edit(old, dict(Do="comment", At=2, Comment=dict(Kind="Rectangle", Area=[20, 100, 50, 25], Text="Here")))), [("Inserted", "Comments", None, "Here")])
        self.assertEqual(self.places(0), [None, (2, 20, 100, 70, 125)])
        # Another place says nothing: text moves as well.
        self.assertEqual(self.compare(old, self.edit(old, dict(Do="shift", At=1, Index=0, Area=[10, 20]))), [])
        self.assertEqual(self.compare(old, page), [("Deleted", "Comments", "Is that so?", None), ("Deleted", "Comments", "The lower costs", None)])

    def test_fields(self):
        page = book(told(FIRST))
        old = self.edit(page, dict(Do="field", At=1, Fields=[dict(Kind="Text", Name="name", Area=[20, 100, 80, 16], Value="Ann"), dict(Kind="Check", Name="agree", Area=[20, 130, 12, 12], Export="yes")]), expected=STARS)
        self.assertEqual(self.compare(old, old), [])
        self.assertEqual(self.compare(old, self.edit(old, dict(Do="fill", Name="name", Values=["Bea"]))), [("Changed", "Fields", "Ann", "Bea")])
        self.assertEqual(self.result["Differences"][0]["Name"], "name")
        self.assertEqual(self.places(0), [(1, 20, 100, 100, 116)] * 2)
        self.assertEqual(self.compare(old, self.edit(old, dict(Do="fill", Name="agree", Values=["yes"]))), [("Changed", "Fields", "Off", "yes")])
        self.assertEqual(self.compare(old, page), [("Deleted", "Fields", "Ann", None), ("Deleted", "Fields", "Off", None)])


class TestMarks(Comparing):
    def test_marks_in_both_versions(self):
        other = [line.replace("38", "41").replace("above all ", "") for line in SECOND]
        old, new = book(told(FIRST, SECOND, THIRD) + drawn(20, 100), told(FOURTH)), book(told(FIRST, other, THIRD) + drawn(20, 100, name=b"Other"), told(FOURTH), told(NEW))
        path = self.out / "other.pdf"
        for before, data, file, expected in (
                (False, new, old, [(1, "Caret", "Text deleted: above all", (98, 83), "e02020"), (1, "Highlight", "Text changed, was: 38", (60, 101), "ffd84d"),
                                   (1, "Square", "Picture changed, was another one", (18, 218), "e0a000"), (3, "Text", "Page inserted", (8, 8), "7ddc8c")]),
                (True, old, new, [(1, "Highlight", "Text deleted", (103, 77), "f08080"), (1, "Highlight", "Text changed to: 41", (60, 101), "ffd84d"),
                                  (1, "Square", "Picture changed to another one", (18, 218), "e0a000"), (2, "Text", "Page inserted (3)", (8, 8), "7ddc8c")])):
            path.write_bytes(file)
            step = dict(Do="differences", File=str(path), Most=4, By=int(before))
            marked = self.edit(data, step)
            self.assertEqual(self.report[0]["Steps"], ["Mark differences"])
            self.assertEqual(self.marks(marked), expected)
            # The pages themselves stay as they are, and all marks go at once.
            for page in range(1, 3):
                self.assertLessEqual(numpy.abs(next(self.pixels(data, page)) - next(self.pixels(marked, page))).max(), 3)
            self.assertEqual(self.marks(self.edit(data, step, dict(Do="undo"), dict(Do="blank", At=1, Width=240, Height=340))), [])
            # The marks are no differences of the text.
            path.write_bytes(data)
            self.assertEqual(self.compare(data, marked, Content="Pages, Text, Formatting, Pictures, Drawings, Links, Fields"), [])

    def test_marks_say_what_they_are_told_to(self):
        old, new = book(told(FIRST, SECOND, THIRD)), book(told(SECOND, [line.replace("nothing", "a lot") for line in THIRD], FIRST))
        path = self.out / "other.pdf"
        path.write_bytes(old)
        # The check tool says nothing about what has moved.
        marked = self.edit(new, dict(Do="differences", File=str(path), Text="Anders", Most=1))
        self.assertEqual([m[1:3] for m in self.marks(marked)], [("Highlight", "Anders")])
        marked = self.edit(new, dict(Do="differences", File=str(path), Most=2))
        self.assertEqual([(m[2], m[4]) for m in self.marks(marked)], [("Text changed, was: nothing", "ffd84d"), ("Text moved from page 1", "b9a3f0")])
        bold = book(told(FIRST).replace(b"/T 10", b"/B 9"))
        path.write_bytes(book(told(FIRST)))
        self.assertEqual(self.marks(self.edit(bold, dict(Do="differences", File=str(path), Most=1)))[0][1:3], ("Squiggly", "Format changed, was: Arial, 10 pt"))

    def test_the_header_is_marked_once(self):
        def pages(title):
            return book(*(said(20, 325, title) + told(text, top=290) for text in (FIRST, SECOND, THIRD, FOURTH)))
        path = self.out / "other.pdf"
        path.write_bytes(pages("Report"))
        self.assertEqual([m[:3] for m in self.marks(self.edit(pages("Final report"), dict(Do="differences", File=str(path), Most=1)))], [(1, "Highlight", "Text changed, was: Report")])

    def marks(self, data):
        """The comments of a file: their page, kind, text, place and color."""
        with pymupdf.open(stream=data) as file:
            return [(page.number + 1, note.type[1], note.info["content"], (round(note.rect.x0), round(note.rect.y0)), "%02x%02x%02x" % tuple(round(255 * c) for c in note.colors["stroke"]))
                    for page in file for note in page.annots()]


class TestLooks(Comparing):
    PLAN = b"1 w 20 40 200 260 re S 120 40 m 120 300 l S 20 170 m 120 170 l S .8 .8 1 rg 40 200 30 60 re f "

    def looks(self, before, after, page=1, other=1, resolution=100, fail=None):
        files = [self.out / "before.pdf", self.out / "after.pdf"]
        for path, data in zip(files, (before, after)):
            path.write_bytes(data)
        out = self.out / "looks.png"
        p = subprocess.run([*core.CHECK, "looks", files[0], str(page), files[1], str(other), out, str(resolution)], capture_output=True, timeout=60)
        if fail:
            self.assertIn(fail, p.stderr)
            return None
        self.assertEqual(p.returncode, 0, p.stderr)
        self.picture = numpy.asarray(Image.open(out).convert("RGB")).astype(int)
        result = json.loads(p.stdout)
        self.assertEqual(result["Same"], not result["Areas"])
        self.assertEqual(result["Share"] == 0, result["Same"])
        return result["Areas"]

    def color(self, x, y, resolution=100):
        return tuple(self.picture[int(y * resolution / 72), int(x * resolution / 72)])

    def test_a_plan(self):
        old = book(self.PLAN)
        self.assertEqual(self.looks(old, old), [])
        # The wall is gray, because both have it.
        self.assertEqual({len(set(self.color(x, 200))) for x in (20, 60, 120, 220)}, {1})
        self.assertLess(min(self.picture[:, int(60 * 100 / 72)].sum(1)), 600)
        new = self.PLAN.replace(b"40 200 30 60 re", b"40 200 30 60 re 150 100 20 20 re").replace(b"20 170 m 120 170 l S", b"")
        areas = self.looks(old, book(new))
        self.assertEqual(len(areas), 2)
        # The wall that is gone, and the door that has come.
        for found, real in zip(areas, ([20.5, 169.5, 119.5, 170.5], [150, 220, 170, 240])):
            self.assertLessEqual(max(abs(a - b) for a, b in zip(found, real)), 1.5, (found, real))
        red, green = self.color(160, 230), self.color(70, 170)
        self.assertGreater(red[1], red[0])
        self.assertGreater(min(green[0] - green[1], green[0] - green[2]), 30)

    def test_what_nobody_sees_is_no_difference(self):
        # Less than a pixel, another order, and a color that is nearly the same.
        old = book(self.PLAN)
        for new in (b"1 0 0 1 .2 .2 cm " + self.PLAN, b"1 0 0 1 -.5 .5 cm " + self.PLAN, b"q .8 .8 1 rg 40 200 30 60 re f Q " + self.PLAN[:-22], self.PLAN.replace(b".8 .8 1 rg", b".78 .8 .98 rg")):
            self.assertEqual(self.looks(old, book(new)), [], new)

    def test_pages_of_other_sizes(self):
        old, new = book(self.PLAN), book((self.PLAN + b"250 100 30 30 re f ", b"/MediaBox [0 0 300 340]"))
        areas = self.looks(old, new)
        self.assertEqual(len(areas), 1)
        self.assertLessEqual(max(abs(a - b) for a, b in zip(areas[0], [250, 210, 280, 240])), 1)
        self.assertEqual(self.picture.shape, (472, 417, 3))
        # Pages of one document, and a page so large that it cannot have so many pixels.
        both = book(self.PLAN, self.PLAN + b"150 100 20 20 re f ")
        self.assertEqual(len(self.looks(both, both, 1, 2)), 1)
        huge = book((b"1 0 0 rg 1000 1000 3000 3000 re f ", b"/MediaBox [0 0 14400 14400]"))
        self.assertEqual(len(self.looks(huge, huge, resolution=72)), 0)
        self.assertLessEqual(self.picture.shape[0] * self.picture.shape[1], 41e6)
        # The walls, the door and the red area.
        self.assertEqual(len(self.looks(old, huge, resolution=72)), 3)

    def test_other_colors_are_seen(self):
        old = book(self.PLAN)
        for color in (b"1 0 0 RG ", b"0 0 1 RG ", b"0 .6 0 RG "):
            self.assertEqual(len(self.looks(old, book(color + self.PLAN))), 1)
            self.assertEqual(len(self.looks(book(color + self.PLAN), old)), 1)

    def test_comments_are_seen(self):
        old = book(self.PLAN)
        new = self.edit(old, dict(Do="comment", At=1, Comment=dict(Kind="Ellipse", Area=[150, 100, 40, 30], Text="Door?")))
        self.assertEqual(len(self.looks(old, new)), 1)

    def test_wrong_pages_and_resolutions(self):
        old = book(self.PLAN)
        self.looks(old, old, 2, 1, fail=b"ArgumentOutOfRangeException")
        self.looks(old, old, 1, 0, fail=b"ArgumentOutOfRangeException")
        self.looks(old, old, resolution=0.1, fail=b"ArgumentOutOfRangeException")


if __name__ == "__main__":
    unittest.main()
