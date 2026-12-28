"""Bookmarks in an editing session: added, changed, moved, deleted and made from the headings."""
from io import BytesIO
import json
import os
import subprocess
import unittest

import pymupdf
import pypdf

import test_pdf as core
from atlas import Facts, atlas, build
from test_access_rights import encrypted
from test_link_editing import TARGETS
from test_page_editing import Editing
import test_signature_changes as signing
from test_timestamp_policy import OfflineTrust



class TestBookmarkEditing(Editing):
    def bookmarks(self, data, password=None):
        self.source.write_bytes(data)
        env = dict(os.environ, **({"FREESLATE_PDF_PASSWORD": password} if password else {}))
        p = subprocess.run([*core.CHECK, "bookmarks", self.source], capture_output=True, timeout=60, env=env)
        self.assertEqual(p.returncode, 0, p.stderr)
        return json.loads(p.stdout)

    def shape(self, data):
        return [(b["Level"], b["Title"], b["Page"]) for b in self.bookmarks(data)]

    def test_a_list_becomes_an_outline(self):
        bare = atlas(outlines=b"<< /Type /Outlines >>")
        self.assertEqual(self.shape(bare), [])
        wanted = [dict(Title="Teil 1", Page=1, Open=True, Bold=True), dict(Title="Kapitel – α", Level=1, Page=2, Italic=True, Color="CC0000"),
                  dict(Title="zu tief", Level=5, Target=dict(Page=3, Place=[10, 20], Zoom=2)), dict(Title="wieder Kapitel", Level=1, Page=4),
                  dict(Title="Eine Überschrift", Level=0), dict(Title="Im\nNetz", Level=1, Target=dict(Address="https://example.org/"))]
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = self.edit(atlas(modern, outlines=b"<< /Type /Outlines >>"), dict(Do="bookmarks", Order=wanted))
                self.assertEqual(self.report[0]["Steps"], ["Change bookmarks"])
                self.assertEqual(Facts(data).outline(), [
                    ["Teil 1", 1, ["Kapitel – α", 2, ["zu tief", 3]], ["wieder Kapitel", 4]], ["Eine Überschrift", None, ["Im Netz", "https://example.org/"]]])
                found = self.bookmarks(data)
                self.assertEqual([b["Level"] for b in found], [0, 1, 2, 1, 0, 1])
                self.assertEqual([(b["Bold"], b["Italic"], b["Color"], b["InitiallyOpen"], b["InitiallyVisible"]) for b in found], [
                    (True, False, None, True, True), (False, True, 0xcc0000, False, True), (False, False, None, False, False),
                    (False, False, None, False, True), (False, False, None, False, True), (False, False, None, False, False)])
                self.assertEqual(found[2]["Target"]["View"], dict(Page=3, Mode="XYZ", X=10, Y=20, Zoom=2, Rectangle=None))
                with pymupdf.open(stream=data) as pdf:
                    self.assertEqual([entry[:2] for entry in pdf.get_toc()], [[1, "Teil 1"], [2, "Kapitel – α"], [3, "zu tief"], [2, "wieder Kapitel"], [1, "Eine Überschrift"], [2, "Im Netz"]])
        # Without any the document has no outline, and nobody is shown an empty one.
        empty = self.edit(data, dict(Do="bookmarks", Order=[]))
        root = Facts(empty).root
        self.assertEqual(("/Outlines" in root, "/PageMode" in root), (False, False))

    def test_bookmarks_lead_everywhere(self):
        data = self.edit(atlas(), dict(Do="bookmarks", Order=[dict(Title=str(i), Target=target) for i, (target, _) in enumerate(TARGETS)]))
        self.assertEqual([b["Target"] for b in self.bookmarks(data)], [found for _, found in TARGETS])

    def test_one_at_a_time(self):
        source = atlas()
        steps = [dict(Do="bookmark", Bookmark=dict(Title="Letztes", Page=3)), dict(Do="bookmark", Index=1, Bookmark=dict(Title="Neu", Page=4, Level=1)),
                 dict(Do="rebookmark", Bookmark=dict(Index=2, Title="Zwei", Bold=True)), dict(Do="movebookmark", Index=0, At=1, By=1),
                 dict(Do="unbookmark", Indices=[1])]
        states = [
            [["One", 1, ["Two", 2], ["Three", 3]], ["Four", 4], ["Web", "http://example.org/"], ["Letztes", 3]],
            [["One", 1, ["Neu", 4], ["Two", 2], ["Three", 3]], ["Four", 4], ["Web", "http://example.org/"], ["Letztes", 3]],
            [["One", 1, ["Neu", 4], ["Zwei", 2], ["Three", 3]], ["Four", 4], ["Web", "http://example.org/"], ["Letztes", 3]],
            [["Four", 4, ["One", 1, ["Neu", 4], ["Zwei", 2], ["Three", 3]]], ["Web", "http://example.org/"], ["Letztes", 3]],
            [["Four", 4], ["Web", "http://example.org/"], ["Letztes", 3]]]
        for count, state in enumerate(states, 1):
            data = self.edit(source, *steps[:count])
            self.assertEqual(Facts(data).outline(), state)
        self.assertEqual(self.report[-1]["Steps"], ["Delete bookmarks", "Move bookmark", "Change bookmark", "Add bookmark", "Add bookmark"])
        self.assertEqual(self.bookmarks(self.edit(source, *steps, *[dict(Do="undo")] * 5)), self.bookmarks(source))
        # What stands behind a new one with a greater level belongs to it.
        self.assertEqual(Facts(self.edit(source, dict(Do="bookmark", Index=1, Bookmark=dict(Title="Neu", Page=4)))).outline()[:2], [["One", 1], ["Neu", 4, ["Two", 2], ["Three", 3]]])

    def test_a_change_leaves_the_rest_alone(self):
        script = b"<< /Title (Web) /Parent @outlines /Prev @four /A << /S /JavaScript /JS (app.beep\\(\\);) /Next << /S /Named /N /Print >> >> /F 4 /Special (kept) >>"
        source = atlas(web=script)
        before = pypdf.PdfReader(BytesIO(source)).trailer["/Root"]["/Outlines"]["/Last"]
        self.assertEqual(self.bookmarks(source)[4]["Target"], dict(Is="PdfScriptTarget", Script="app.beep();"))
        data = self.edit(source, dict(Do="rebookmark", Bookmark=dict(Index=4, Title="Skript", Italic=True)), dict(Do="bookmarks", Order=[dict(Index=i) for i in (4, 0, 1, 2, 3)]))
        after = pypdf.PdfReader(BytesIO(data)).trailer["/Root"]["/Outlines"]["/First"]
        self.assertEqual((str(after["/A"]), after["/Special"], after["/Title"], after["/F"]), (str(before["/A"]), "kept", "Skript", 5))
        self.assertEqual(Facts(data).outline(), [["Skript", "/JavaScript", "/Named"], ["One", 1, ["Two", 2], ["Three", 3]], ["Four", 4]])
        # Its page alone is enough to say where one leads.
        data = self.edit(source, dict(Do="rebookmark", Bookmark=dict(Index=4, Page=2)), dict(Do="rebookmark", Bookmark=dict(Index=3, Nowhere=True)))
        self.assertEqual(Facts(data).outline()[1:], [["Four", None], ["Web", 2]])
        # The same list again is no change. What is listed twice is there twice.
        self.edit(source, dict(Do="bookmarks", Order=[dict(Index=i) for i in range(5)]))
        self.assertFalse(self.report[0]["Changed"])
        data = self.edit(source, dict(Do="bookmarks", Order=[dict(Index=i) for i in (0, 1, 2, 3, 3, 4)]))
        self.assertEqual(Facts(data).outline()[1:3], [["Four", 4]] * 2)

    def test_a_revision_writes_what_has_changed(self):
        source = atlas()
        data = self.edit(source, dict(Do="rebookmark", Bookmark=dict(Index=1, Title="Zwei")), Revision=True)
        self.assertTrue(data.startswith(source))
        self.assertEqual(Facts(data).outline()[0][1:], [1, ["Zwei", 2], ["Three", 3]])
        self.assertEqual(data[len(source):].count(b"/Title"), 1)

    def test_headings_become_bookmarks(self):
        """The text of a heading can stand in several pieces, in a form or in another order than it is read."""
        def element(role, parent, page, kids, extra=b""):
            return b"<< /Type /StructElem /S /%s /P @%s /Pg @%s /K %s%s >>" % (role, parent, page, kids, extra)
        body = (b"/H1 << /MCID 0 >> BDC BT /F 12 Tf 20 180 Td (First ) Tj ET EMC /P << /MCID 1 >> BDC BT /F 12 Tf 20 150 Td (Some text) Tj ET EMC "
                b"/H2 << /MCID 3 >> BDC BT /F 12 Tf 60 100 Td (part) Tj ET EMC /H2 << /MCID 2 >> BDC BT /F 12 Tf 30 100 Td (A  ) Tj ET EMC /X Do")
        form = b"/H2 << /MCID 0 >> BDC BT /F 12 Tf 40 60 Td (In a form) Tj ET EMC"
        parts = dict(
            root=b"<< /Type /Catalog /Pages @pages /MarkInfo << /Marked true >> /StructTreeRoot @tree /Lang (en) >>",
            pages=b"<< /Type /Pages /Kids [@one @two] /Count 2 /MediaBox [0 0 200 200] >>",
            one=b"<< /Type /Page /Parent @pages /Rotate 0 /Resources << /Font << /F @font >> /XObject << /X @form >> >> /Contents @body /StructParents 0 >>",
            two=b"<< /Type /Page /Parent @pages /Rotate 90 /Resources << /Font << /F @font >> >> /Contents @last /StructParents 1 >>",
            font=b"<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>", body=core.stream(body),
            form=core.stream(form, b"/Type /XObject /Subtype /Form /BBox [0 0 200 200] /Resources << /Font << /F @font >> >> /StructParents 2"),
            last=core.stream(b"/Head << /MCID 0 >> BDC BT /F 12 Tf 20 180 Td (S) Tj ET EMC /H3 << /MCID 1 >> BDC BT /F 12 Tf 20 100 Td (Deep) Tj ET EMC"),
            tree=b"<< /Type /StructTreeRoot /K @document /RoleMap << /Head /H1 >> /ParentTreeNextKey 3 /ParentTree << /Nums [0 [@h1 @p @h2 @h2] 1 [@h4 @h5] 2 [@h3]] >> >>",
            document=b"<< /Type /StructElem /S /Document /P @tree /K [@h1 @p @h2 @h3 @h4 @h5] >>",
            h1=element(b"H1", b"document", b"one", b"0"), p=element(b"P", b"document", b"one", b"1"), h2=element(b"H2", b"document", b"one", b"[2 3]"),
            h3=element(b"H2", b"document", b"one", b"<< /Type /MCR /Pg @one /Stm @form /MCID 0 >>"),
            h4=element(b"Head", b"document", b"two", b"0", b" /ActualText (Second)"), h5=element(b"H3", b"document", b"two", b"1"))
        source = build(parts)
        data = self.edit(source, dict(Do="headings"))
        self.assertEqual(self.report[0]["Steps"], ["Add bookmarks for headings"])
        self.assertEqual(self.shape(data), [(0, "First", 1), (1, "A part", 1), (1, "In a form", 1), (0, "Second", 2), (1, "Deep", 2)])
        views = [b["Target"]["View"] for b in self.bookmarks(data)]
        # On a turned page a line of text runs downwards; the place stands at its left edge.
        self.assertEqual([v["X"] for v in views], [17, 27, 37, 174.6, 94.6])
        self.assertTrue(all(v["Mode"] == "XYZ" and v["Zoom"] is None for v in views))
        for view, baseline in zip(views[:3], (180, 100, 60)):
            self.assertTrue(200 - baseline - 13 < view["Y"] < 200 - baseline - 6, view)
        self.assertEqual(self.shape(self.edit(source, dict(Do="headings", By=1))), [(0, "First", 1), (0, "Second", 2)])
        # They come behind the bookmarks that are there. A document without tags has no headings.
        self.edit(atlas(), dict(Do="headings"))
        self.assertFalse(self.report[0]["Changed"])

    def test_what_cannot_be_a_bookmark(self):
        source = atlas()
        for wrong in (dict(Title="x", Level=-1), dict(Title="x", Page=5), dict(Title="x", Page=0), dict(Title="x", Target=dict(Address="javascript:alert(1)")), dict(Title="x", Color="1000000")):
            with self.subTest(wrong=wrong):
                self.edit(source, dict(Do="bookmark", Bookmark=wrong), fail="ArgumentException")
        self.edit(source, dict(Do="bookmark", Index=6, Bookmark=dict(Title="x")), fail="ArgumentOutOfRangeException")
        self.edit(source, dict(Do="movebookmark", Index=0, At=3, By=0), fail="ArgumentOutOfRangeException")
        self.edit(source, dict(Do="movebookmark", Index=0, At=1, By=-1), fail="ArgumentOutOfRangeException")

    def test_bookmarks_belong_to_the_assembly_of_a_document(self):
        step = dict(Do="bookmark", Bookmark=dict(Title="x", Page=1))
        data = encrypted(pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_PERM_ASSEMBLE)
        saved = self.edit(data, step, password="reader")
        self.assertEqual([b["Title"] for b in self.bookmarks(saved, "reader")], ["x"])
        self.edit(encrypted(pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_PERM_ANNOTATE), step, password="reader", fail="UnauthorizedAccessException")
        OfflineTrust.setUpClass()
        self.edit(signing.initial(OfflineTrust.author, 3), step, fail="UnauthorizedAccessException")


if __name__ == "__main__":
    unittest.main()
