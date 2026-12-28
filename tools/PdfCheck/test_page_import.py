"""Pages that come from other documents, or are doubled, with everything that belongs to them."""
from io import BytesIO
import random
import unittest

import pypdf

import test_pdf as core
import test_document as doc
from atlas import Facts, atlas, build, words
from page_compare import differences
from test_form_save import FONT
from test_output_intents import material
from test_page_editing import KNOWN, Editing, section
from test_signature_changes import initial
from test_validation import base

URL = "http://example.org/"


def tabled(meaning=b"/P", spacing=3, modern=False, space=None, owner=b"@document"):
    """A line with a role and a class of its own above a table that goes on on the second page."""
    ns = b" /NS @space" if space else b""
    text = b"/%s << /MCID %d >> BDC BT /F 10 Tf 10 %d Td (%s) Tj ET EMC "
    cells = dict(
        th=b"<< /Type /StructElem /S /TH /P @r1 /Pg @p1 /K 1 /ID (h1) /A << /O /Table /Scope /Column >>%s >>" % ns,
        th2=b"<< /Type /StructElem /S /TH /P @r1 /Pg @p1 /K 2 /ID (h2) /A << /O /Table /Scope /Column >>%s >>" % ns,
        td=b"<< /Type /StructElem /S /TD /P @r2 /Pg @p1 /K 3 /A << /O /Table /Headers [(h1)] >>%s >>" % ns,
        td2=b"<< /Type /StructElem /S /TD /P @r2 /Pg @p2 /K 0 /A << /O /Table /Headers [(h2)] >>%s >>" % ns)
    return build(dict(
        catalog=b"<< /Type /Catalog /Pages @pages /StructTreeRoot @tree /MarkInfo << /Marked true >> /Lang (en) >>",
        pages=b"<< /Type /Pages /Count 2 /MediaBox [0 0 200 100] /Resources << /Font << /F @font >> >> /Kids [@p1 @p2] >>",
        p1=b"<< /Type /Page /Parent @pages /Contents @c1 /StructParents 0 >>", p2=b"<< /Type /Page /Parent @pages /Contents @c2 /StructParents 1 >>",
        font=FONT, c1=core.stream(b"".join(text % t for t in [(b"P", 0, 80, b"BODY"), (b"TH", 1, 60, b"one"), (b"TH", 2, 40, b"two"), (b"TD", 3, 20, b"three")])),
        c2=core.stream(text % (b"TD", 0, 60, b"four")),
        tree=b"<< /Type /StructTreeRoot /K @document /RoleMap << /Body %s >> /ClassMap << /Wide << /O /Layout /SpaceAfter %d >> >>"
             b" /IDTree << /Names [(h1) @th (h2) @th2] >> /ParentTree << /Nums [0 [@body @th @th2 @td] 1 [@td2]] >> /ParentTreeNextKey 2%s >>" % (
                 meaning, spacing, b" /Namespaces [@space]" if space else b""),
        document=b"<< /Type /StructElem /S /Document /P @tree /K [%s@table]%s >>" % (b"@body " if owner == b"@document" else b"", ns),
        body=b"<< /Type /StructElem /S /Body /C /Wide /P %s /Pg @p1 /K 0 >>" % owner,
        table=b"<< /Type /StructElem /S /Table /P @document /A << /O /Layout /BBox [0 0 200 100] /Placement /Block >> /K [@r1 @r2]%s >>" % ns,
        r1=b"<< /Type /StructElem /S /TR /P @table /K [@th @th2]%s >>" % ns, r2=b"<< /Type /StructElem /S /TR /P @table /K [@td @td2]%s >>" % ns,
        **cells, **(dict(space=b"<< /Type /Namespace /NS (http://iso.org/pdf2/ssn) >>") if space else {})), modern)


class Importing(Editing):
    def other(self, data, name="other.pdf"):
        path = self.out / name
        path.write_bytes(data)
        return str(path)

    def compare(self, source, saved, pairs):
        """Pairs of one-based numbers in the source and in the result."""
        self.assertEqual(differences(source, saved, [(a - 1, b - 1) for a, b in pairs], dpi=72), [])

    def streams(self, data):
        reader = pypdf.PdfReader(BytesIO(data))
        for number in range(1, len(reader.xref_objStm) + sum(len(x) for x in reader.xref.values()) + 1):
            try:
                item = reader.get_object(number)
            except Exception:
                continue
            if isinstance(item, pypdf.generic.StreamObject):
                yield item.get_data()


class TestPageImport(Importing):
    def test_inserted_pages_bring_what_belongs_to_them(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                own, other = atlas(modern), atlas(modern, b"Other ", comments=True)
                saved = self.edit(own, dict(Do="insert", At=2, Pages=[2, 3], File=self.other(other)), order=[1, 0, 0, 2, 3, 4])
                self.compare(other, saved, [(2, 2), (3, 3)])
                facts = Facts(saved)
                self.assertEqual(facts.views()[1:3], [(90, [0, 0, 200, 100]), (0, [0, 0, 200, 100])])
                self.assertEqual(facts.labels(), ["i", "ii", "A-1", "ii", "A-1", "A-2"])
                # The new link leads to the new page, the old ones to the old pages.
                self.assertEqual(facts.links(), [[[4], [6, URL], [5]], [], [[2]], [], [[4]], []])
                self.assertEqual(facts.outline(), [["One", 1, ["Two", 4], ["Three", 5]], ["One", 2, ["Two", 2], ["Three", 3]],
                                                   ["Four", 6], ["Web", URL]])
                self.assertEqual(facts.names(), {"four": 6, "two": 4, "/Third": 5})
                self.assertEqual(facts.article(), [[1, 4, 5]])
                self.assertEqual(facts.fields(), {
                    "name": ("Ann", [1, 4]), "choice": ("/No", [1, 5]), "only": ("one", [4]), "button": (None, [6]),
                    "name_2": ("Ann", [2]), "choice_2": ("/No", [3]), "only_2": ("one", [2])})
                self.assertEqual([f["/T"] for f in facts.root["/AcroForm"]["/CO"]], ["only", "only_2"])
                self.assertEqual(facts.comments(), [[], [], [["note"], ["reply", "note"]], [], [], []])
                popup = [a.get_object() for a in facts.reader.pages[2]["/Annots"] if a.get_object()["/Subtype"] == "/Popup"]
                self.assertEqual([p["/Parent"]["/Contents"] for p in popup], ["note"])
                self.assertEqual(facts.tags(), ["Document", section(1, "link1", "link2", "link3", "name1", "yes"),
                                                ["Part", section(2, "name2", "only"), [*section(3, "link4", "no"), ["Annot", "note"], ["Annot", "reply"]]],
                                                section(4, "name2", "only"), section(5, "link4", "no"), section(6, "button")])
                self.assertEqual((facts.opening(), facts.printed()), (4, [1, 4, 6, 6]))
                # Nothing of the other pages came along.
                self.assertNotIn(b"Other first page", b"".join(self.streams(saved)))

    def test_a_whole_document_brings_what_it_says_as_a_whole(self):
        for modern in (False, True):
            own, other = atlas(modern), atlas(modern, b"Other ")
            facts = Facts(self.edit(own, dict(Do="insert", At=5, File=self.other(other)), order=[1, 2, 3, 4, 0, 0, 0, 0]))
            self.assertEqual(facts.outline()[3:], [["One", 5, ["Two", 6], ["Three", 7]], ["Four", 8], ["Web", URL]])
            self.assertEqual(facts.links()[4:], [[[6], [8, URL], [7]], [], [[6]], []])
            self.assertEqual(facts.tags()[-1], ["Part", section(5, "link1", "link2", "link3", "name1", "yes"), section(6, "name2", "only"),
                                                section(7, "link4", "no"), section(8, "button")])
            # The button resets the fields it came with.
            reset = [a.get_object()["/A"] for a in facts.reader.pages[7]["/Annots"]]
            fields = [f.get_object() for f in reset[0]["/Fields"]]
            self.assertEqual([f if isinstance(f, str) else f["/T"] for f in fields], ["only_2", "name_2"])
            self.assertEqual(facts.article(), [[1, 2, 3]])

    def test_what_is_not_wanted_stays_behind(self):
        own, other = atlas(), atlas(title=b"Other ", comments=True)
        step = dict(Do="insert", At=1, Pages=[3], File=self.other(other))
        facts = Facts(self.edit(own, step | dict(Comments=False, Bookmarks=False), order=[0, 1, 2, 3, 4]))
        self.assertEqual(facts.comments(), [[]] * 5)
        self.assertEqual(facts.tags()[1], ["Part", section(1, "no")])
        self.assertEqual(facts.outline(), [["One", 2, ["Two", 3], ["Three", 4]], ["Four", 5], ["Web", URL]])
        facts = Facts(self.edit(own, step | dict(Heading="Übernommen"), order=[0, 1, 2, 3, 4]))
        self.assertEqual(facts.outline()[0], ["Übernommen", 1, ["One", 1, ["Three", 1]]])
        # The link of the page led to one that stayed behind.
        self.assertEqual(facts.links()[0], [])

    def test_doubled_pages_share_what_they_show(self):
        for modern in (False, True):
            data = atlas(modern, comments=True)
            saved = self.edit(data, dict(Do="duplicate", Pages=[1, 3], At=2), order=[1, 1, 3, 2, 3, 4], expected=[("form.radioRequired", "Error")])
            facts = Facts(saved)
            pages = facts.reader.pages
            self.assertEqual(pages[0].raw_get("/Contents"), pages[1].raw_get("/Contents"))
            self.assertEqual(pages[2].raw_get("/Contents"), pages[4].raw_get("/Contents"))
            self.assertEqual(facts.labels(), ["i", "i", "A-1", "ii", "A-1", "A-2"])
            # In the same document every link goes on leading where it led.
            self.assertEqual(facts.links(), [[[4], [6, URL], [5]], [[4], [6, URL], [5]], [[4]], [], [[4]], []])
            self.assertEqual(facts.outline(), [["One", 1, ["Two", 4], ["Three", 5]], ["Four", 6], ["Web", URL]])
            self.assertEqual(facts.fields(), {
                "name": ("Ann", [1, 4]), "choice": ("/No", [1, 5]), "only": ("one", [4]), "button": (None, [6]),
                "name_2": ("Ann", [2]), "choice_2": ("/No", [2, 3])})
            self.assertEqual(facts.comments(), [[], [], [["note"], ["reply", "note"]], [], [["note"], ["reply", "note"]], []])
            self.assertEqual(facts.tags()[2], ["Part", section(2, "link1", "link2", "link3", "name1", "yes"),
                                               [*section(3, "link4", "no"), ["Annot", "note"], ["Annot", "reply"]]])

    def test_a_doubled_calculation_goes_on_working(self):
        facts = Facts(self.edit(atlas(), dict(Do="duplicate", Pages=[2], At=5), order=[1, 2, 3, 4, 2]))
        self.assertEqual([f["/T"] for f in facts.root["/AcroForm"]["/CO"]], ["only", "only_2"])
        self.assertEqual(facts.fields()["only_2"], ("one", [5]))

    def test_an_extract_says_the_same_about_itself(self):
        info = dict(info=b"<< /Title (Atlas) /ModDate (D:20250101000000Z) >>")
        for modern in (False, True):
            data = atlas(modern, comments=True, **info).replace(b"/Root 1 0 R", b"/Root 1 0 R /Info %d 0 R" % (atlas(modern, comments=True, **info).count(b" 0 obj")))
            saved = self.edit(data, dict(Do="extract", Pages=[3, 1]), order=[3, 1])
            facts = Facts(saved)
            self.assertEqual(facts.reader.metadata["/Title"], "Atlas")
            self.assertEqual(facts.root["/Lang"], "en")
            self.assertEqual(facts.labels(), ["A-1", "i"])
            self.assertEqual(facts.links(), [[], [[URL], [1]]])
            self.assertEqual(facts.outline(), [["One", 2, ["Three", 1]]])
            self.assertEqual(facts.names(), {"Third": 1})
            self.assertEqual(facts.fields(), {"name": ("Ann", [2]), "choice": ("/No", [2, 1])})
            self.assertEqual(facts.comments(), [[["note"], ["reply", "note"]], []])
            self.assertEqual(facts.tags(), ["Document", section(2, "link2", "link3", "name1", "yes"),
                                            [*section(1, "no"), ["Annot", "note"], ["Annot", "reply"]]])
            self.assertEqual((facts.opening(), facts.article(), facts.printed()), (None, [], []))
            self.assertTrue(facts.root["/MarkInfo"]["/Marked"])
            self.assertNotIn(b"second", b"".join(self.streams(saved)))
            self.assertEqual(saved[:8], b"%PDF-2.0" if modern else b"%PDF-1.7")

    def test_documents_are_joined(self):
        for modern in (False, True):
            one, two = atlas(modern), atlas(modern, b"Other ")
            files = [dict(File=self.other(one, "one.pdf"), Pages=[1, 2], Title="A"), dict(File=self.other(two, "two.pdf"), Title="B")]
            saved = self.edit(core.pdf(), dict(Do="combine", Files=files), expected=[*KNOWN, ("form.radioRequired", "Error")])
            self.compare(one, saved, [(1, 1), (2, 2)])
            self.compare(two, saved, [(1, 3), (2, 4), (3, 5), (4, 6)])
            facts = Facts(saved)
            self.assertEqual(facts.labels(), ["i", "ii", "i", "ii", "A-1", "A-2"])
            self.assertEqual(facts.outline(), [["A", 1, ["One", 1, ["Two", 2]]],
                                               ["B", 3, ["One", 3, ["Two", 4], ["Three", 5]], ["Four", 6], ["Web", URL]]])
            self.assertEqual(facts.links(), [[[2], [URL]], [], [[4], [6, URL], [5]], [], [[4]], []])
            self.assertEqual(facts.fields(), {
                "name": ("Ann", [1, 2]), "choice": ("/Off", [1]), "only": ("one", [2]), "name_2": ("Ann", [3, 4]),
                "choice_2": ("/No", [3, 5]), "only_2": ("one", [4]), "button": (None, [6])})
            self.assertEqual(facts.tags(), ["Document", ["Part", section(1, "link1", "link2", "name1", "yes"), section(2, "name2", "only")],
                                            ["Part", section(3, "link1", "link2", "link3", "name1", "yes"), section(4, "name2", "only"),
                                             section(5, "link4", "no"), section(6, "button")]])
            self.assertTrue(facts.root["/MarkInfo"]["/Marked"])
            self.assertEqual(facts.root["/Lang"], "en")
            # A document without tags among them makes the whole one without a promise.
            files[1]["File"] = self.other(core.pdf(), "plain.pdf")
            facts = Facts(self.edit(core.pdf(), dict(Do="combine", Files=files), expected=[*KNOWN, ("form.radioRequired", "Error")]))
            self.assertNotIn("/MarkInfo", facts.root)
            self.assertEqual(facts.labels(), ["i", "ii", "1"])

    def test_a_page_shows_another_one(self):
        for modern in (False, True):
            own, other = atlas(modern, comments=True), atlas(modern, b"Other ", comments=True)
            saved = self.edit(own, dict(Do="replace", At=2, Pages=[3, 4], File=self.other(other)), order=[1, 0, 0, 4])
            self.assertEqual(differences(other, saved, [(2, 1), (3, 2)], dpi=72, annotations=False), [])
            facts = Facts(saved)
            # The old pages were turned and had no visible area of their own.
            self.assertEqual(facts.views(), [(90, [0, 0, 200, 100]), (0, [0, 0, 200, 100]), (0, [10, 10, 190, 90]), (0, [10, 10, 190, 90])])
            before = Facts(own)
            for what in ("labels", "links", "outline", "names", "fields", "article", "opening", "printed"):
                self.assertEqual(getattr(facts, what)(), getattr(before, what)(), what)
            self.assertEqual(facts.comments(), [[], [["note"], ["reply", "note"]], [["note"], ["reply", "note"]], []])
            self.assertEqual(facts.tags(), [
                "Document", section(1, "link1", "link2", "link3", "name1", "yes"),
                ["Part", ["Sect", ["P", 2], ["Annot", "note"], ["Annot", "reply"]], ["Sect", ["P", 3]]],
                ["Sect", ["Form", "name2"], ["Form", "only"]],
                ["Sect", ["Link", "link4"], ["Form", "no"], ["Annot", "note"], ["Annot", "reply"]], section(4, "button")])
            self.assertNotIn(b"(second page)", b"".join(self.streams(saved)))

    def test_pages_change_their_content_among_each_other(self):
        data = atlas()
        facts = Facts(self.edit(data, dict(Do="replace", At=1, Pages=[2, 1], File=self.other(data)), order=None))
        self.assertEqual(facts.pages()[:2], ["second page", "first page"])
        self.assertEqual(facts.links()[0], [[2], [4, URL], [3]])

    def test_the_document_is_split(self):
        data = atlas()
        self.edit(data, dict(Do="split", Split="pages", Most=3), dict(Do="split", Split="bookmarks", Most=1), dict(Do="split", Split="bookmarks", Most=2))
        parts = [[(p["First"], p["Last"], p["Title"]) for p in r["Parts"]] for r in self.report]
        self.assertEqual(parts, [[(1, 3, None), (4, 4, None)], [(1, 3, "One"), (4, 4, "Four")],
                                 [(1, 1, "One"), (2, 2, "Two"), (3, 3, "Three"), (4, 4, "Four")]])

    def test_no_part_is_larger_than_wanted(self):
        noise = random.Random(4)
        data = {n: bytes(noise.choices(range(128, 256), k=n)) for n in (500, 3000, 4000, 9000)}
        count = 14
        sizes = [noise.choice([500, 3000, 9000]) for _ in range(count)]
        parts = dict(catalog=b"<< /Type /Catalog /Pages @pages >>",
                     pages=b"<< /Type /Pages /MediaBox [0 0 200 100] /Count %d /Kids [%s] >>" % (count, b" ".join(b"@p%d" % i for i in range(count))),
                     shared=core.stream(data[4000], b"/Type /XObject /Subtype /Image /Width 40 /Height 100 /BitsPerComponent 8 /ColorSpace /DeviceGray"))
        for i, size in enumerate(sizes):
            parts[f"p{i}"] = b"<< /Type /Page /Parent @pages /Resources << /XObject << /A @shared /B @x%d >> >> /Contents @c%d >>" % (i, i)
            parts[f"c{i}"] = core.stream(b"q 80 0 0 80 0 0 cm /A Do Q q 80 0 0 80 90 0 cm /B Do Q")
            parts[f"x{i}"] = core.stream(data[size][i:] + data[size][:i], b"/Type /XObject /Subtype /Image /Width 10 /Height %d /BitsPerComponent 8 /ColorSpace /DeviceGray" % (size // 10))
        data = build(parts)
        for limit in (10_000, 40_000, 10_000_000):
            self.edit(data, dict(Do="split", Split="size", Most=limit))
            found = [(p["First"], p["Last"]) for p in self.report[0]["Parts"]]
            self.assertEqual([n for a, b in found for n in range(a, b + 1)], list(range(1, count + 1)))
            for first, last in found:
                part = self.edit(data, dict(Do="extract", Pages=list(range(first, last + 1))))
                if last > first:
                    self.assertLessEqual(len(part), limit)
                elif last < count:
                    self.assertGreater(sum(sizes[first - 1:first + 1]) + 4000 + 1500, limit)
            if limit == 10_000_000:
                self.assertEqual(found, [(1, count)])


class TestImportedNames(Importing):
    """Both documents call different things by the same name."""

    def tree(self, data):
        return Facts(data).root["/StructTreeRoot"]

    def test_roles_and_classes_go_on_meaning_the_same(self):
        for modern in (False, True):
            own = tabled(modern=modern)
            for meaning, spacing, role, look in [(b"/P", 3, "/Body", "/Wide"), (b"/H1", 7, "/Body_2", "/Wide_2")]:
                with self.subTest(modern=modern, meaning=meaning):
                    self.assertLessEqual(self.findings(own), KNOWN)
                    saved = self.edit(own, dict(Do="insert", At=3, File=self.other(tabled(meaning, spacing, modern))), order=[1, 2, 0, 0])
                    tree = self.tree(saved)
                    self.assertEqual(Facts(saved).tags(), ["Document", ["Body", 1], ["Table", ["TR", ["TH", 1], ["TH", 1]], ["TR", ["TD", 1], ["TD", 2]]],
                                                           ["Part", [role[1:], 3], ["Table", ["TR", ["TH", 3], ["TH", 3]], ["TR", ["TD", 3], ["TD", 4]]]]])
                    part = tree["/K"]["/K"][2].get_object()
                    body = part["/K"][0].get_object()
                    self.assertEqual((body["/S"], body["/C"]), (role, look))
                    self.assertEqual(tree["/RoleMap"][role], meaning.decode())
                    self.assertEqual(tree["/ClassMap"][look]["/SpaceAfter"], spacing)
                    self.assertEqual((tree["/RoleMap"]["/Body"], tree["/ClassMap"]["/Wide"]["/SpaceAfter"]), ("/P", 3))
                    # Every cell finds the headers of its own table.
                    rows = [r.get_object()["/K"] for r in part["/K"][1].get_object()["/K"]]
                    names = [c.get_object()["/ID"] for c in rows[0]]
                    self.assertEqual(names, ["h1_2", "h2_2"])
                    self.assertEqual([list(c.get_object()["/A"]["/Headers"]) for c in rows[1]], [[n] for n in names])
                    pairs = tree["/IDTree"]["/Names"]
                    self.assertEqual(list(pairs[::2]), ["h1", "h1_2", "h2", "h2_2"])
                    self.assertEqual([p.idnum for p in pairs[1::2]][1::2], [c.idnum for c in rows[0]])

    def test_a_row_keeps_its_columns(self):
        for modern in (False, True):
            saved = self.edit(tabled(modern=modern), dict(Do="insert", At=1, Pages=[2], File=self.other(tabled(modern=modern))), order=[0, 1, 2])
            facts = Facts(saved)
            self.assertEqual(facts.tags()[1], ["Part", ["Table", ["TR", ["TD"], ["TD", 1]]]])
            # The headers are on the page that stayed behind.
            row = self.tree(saved)["/K"]["/K"][0]["/K"]["/K"]["/K"]
            self.assertTrue(all("/Headers" not in c.get_object()["/A"] for c in row))

    def test_an_element_outside_of_the_tree_leads_nowhere(self):
        data = tabled(owner=b"<< /Type /StructElem /S /Sect >>")
        # The table goes on on the second page and stays together.
        for at, first in [(1, "Part"), (2, "Table"), (3, "Table")]:
            facts = Facts(self.edit(data, dict(Do="duplicate", Pages=[2], At=at), order=None))
            kind, *kids = facts.tags()
            self.assertEqual((kind, sorted(k[0] for k in kids), kids[0][0]), ("Document", ["Part", "Table"], first))

    def test_tags_come_to_a_document_without_any(self):
        for modern in (False, True):
            plain = base(b"0 1 0 rg 0 0 50 50 re f", v20=modern)
            facts = Facts(self.edit(plain, dict(Do="insert", At=2, Pages=[1], File=self.other(tabled(modern=modern))), order=[1, 0], expected=KNOWN))
            self.assertEqual(facts.tags(), ["Document", ["Part", ["Body", 2], ["Table", ["TR", ["TH", 2], ["TH", 2]], ["TR", ["TD", 2], ["TD"]]]]])
            # It does not claim to be a tagged one for it.
            self.assertNotIn("/MarkInfo", facts.root)

    def test_namespaces_are_shared(self):
        own, other = tabled(modern=True, space=True), tabled(modern=True, space=True)
        for source, count in [(other, 1), (tabled(modern=True), 1)]:
            saved = self.edit(own, dict(Do="insert", At=3, File=self.other(source)), order=[1, 2, 0, 0])
            tree = self.tree(saved)
            self.assertEqual(len(tree["/Namespaces"]), count)
            part = tree["/K"]["/K"][2].get_object()
            self.assertEqual(part.raw_get("/NS"), tree["/Namespaces"][0])
        saved = self.edit(tabled(modern=True), dict(Do="insert", At=3, File=self.other(own)), order=[1, 2, 0, 0])
        table = self.tree(saved)["/K"]["/K"][2]["/K"][1].get_object()
        self.assertEqual(table["/NS"]["/NS"], "http://iso.org/pdf2/ssn")

    def test_layers_stay_as_they_were_shown(self):
        def layered(off, base_state=b"", order=b"", color=b"1 0 0"):
            return build(dict(
                catalog=b"<< /Type /Catalog /Pages @pages /OCProperties << /OCGs [@a @b @c] /D << /Name (Default) /OFF [%s] %s /Order [%s] /Locked [@b] >> >> >>" % (
                    off, base_state, order or b"@a @b @c"),
                pages=b"<< /Type /Pages /Count 2 /MediaBox [0 0 200 100] /Kids [@p1 @p2] >>",
                p1=b"<< /Type /Page /Parent @pages /Contents @c1 /Resources << /Properties << /A @a /B @b >> >> >>",
                p2=b"<< /Type /Page /Parent @pages /Contents @c2 /Resources << /Properties << /C @c >> >> >>",
                a=b"<< /Type /OCG /Name (Same) >>", b=b"<< /Type /OCG /Name (Other) >>", c=b"<< /Type /OCG /Name (Third) >>",
                c1=core.stream(b"%s rg /OC /A BDC 0 0 50 50 re f EMC /OC /B BDC 60 0 50 50 re f EMC" % color),
                c2=core.stream(b"/OC /C BDC 0 0 1 rg 10 10 30 30 re f EMC")))
        own = layered(b"@a")
        for source in (layered(b"@b", color=b"0 1 0"), layered(b"", b"/BaseState /OFF /ON [@a]", b"[(Heading) @c [@a @b]]", b"0 1 0"),
                       layered(b"@a", b"", b"(Heading) @c [@a @b]")):
            for target in (own, layered(b"", b"/BaseState /OFF /ON [@a]"), base()):
                saved = self.edit(target, dict(Do="insert", At=1, Pages=[1], File=self.other(source)))
                self.compare(source, saved, [(1, 1)])
                self.compare(target, saved, [(1, 2)])
                groups = [g.get_object()["/Name"] for g in Facts(saved).root["/OCProperties"]["/OCGs"]]
                self.assertEqual(groups[-2:], ["Same", "Other"])
        # The heading of a layer that stayed behind.
        saved = self.edit(own, dict(Do="insert", At=1, Pages=[1], File=self.other(source)))
        order = Facts(saved).root["/OCProperties"]["/D"]["/Order"]
        self.assertEqual((order[-1][0], [x if isinstance(x, str) else x.get_object()["/Name"] for x in order[-1][1]]), ("Heading", ["Third", "Same", "Other"]))

    def test_fields_keep_the_look_of_their_text(self):
        def form(face, more=b""):
            return build(dict(
                catalog=b"<< /Type /Catalog /Pages @pages /AcroForm << /Fields [@field] /DA (/F 9 Tf 0 g) /Q 1 /DR << /Font << /F @face >> >> %s >> >>" % more,
                pages=b"<< /Type /Pages /Count 1 /MediaBox [0 0 200 100] /Kids [@p1] >>",
                p1=b"<< /Type /Page /Parent @pages /Contents @c1 /Resources << >> /Annots [@field] >>", c1=core.stream(b""),
                field=b"<< /Type /Annot /Subtype /Widget /Rect [5 5 90 30] /P @p1 /F 4 /FT /Tx /T (given) /TU (name) /V (Ann) /AP << /N @look >> >>",
                look=core.stream(b"/Tx BMC BT /F 9 Tf 2 5 Td (Ann) Tj ET EMC", b"/Type /XObject /Subtype /Form /BBox [0 0 85 25] /Resources << /Font << /F @face >> >>"),
                face=FONT.replace(b"Helvetica", face)))
        own = form(b"Courier")
        facts = Facts(self.edit(own, dict(Do="insert", At=2, File=self.other(form(b"Helvetica", b"/NeedAppearances true"))),
                                expected=[("ReaderWarning", "Limitation")]))
        here, there = [f.get_object() for f in facts.root["/AcroForm"]["/Fields"]]
        self.assertEqual((there["/DA"], there.get("/Q")), ("/F_2 9 Tf 0 g", None))
        self.assertEqual(facts.root["/AcroForm"]["/DR"]["/Font"]["/F_2"]["/BaseFont"], "/Helvetica")
        self.assertEqual(facts.root["/AcroForm"]["/NeedAppearances"], True)
        # In a document without a form what the other one said about all of its fields is said by each.
        facts = Facts(self.edit(base(), dict(Do="insert", At=2, File=self.other(own))))
        field = facts.root["/AcroForm"]["/Fields"][0].get_object()
        self.assertEqual((field["/DA"], field["/Q"], field["/V"]), ("/F 9 Tf 0 g", 1, "Ann"))

    def test_scripts_and_files_come_along_when_they_are_needed(self):
        script = b"<< /S /JavaScript /JS (function twice\\(x\\) { return %s; }) >>"

        def scripted(body, more=b""):
            return build(dict(
                catalog=b"<< /Type /Catalog /Pages @pages /AcroForm << /Fields [@field] /CO [@field] /DA (/F 9 Tf 0 g) /DR << /Font << /F @face >> >> >>"
                        b" /Names << /JavaScript << /Names [(tools) @tools] >> /EmbeddedFiles << /Names [(note.txt) @file] >> >> /URI << /Base (http://example.org/a/) >> >>",
                pages=b"<< /Type /Pages /Count 2 /MediaBox [0 0 200 100] /Kids [@p1 @p2] >>",
                p1=b"<< /Type /Page /Parent @pages /Contents @c1 /Resources << >> /Annots [@field] >>", c1=core.stream(b""),
                p2=b"<< /Type /Page /Parent @pages /Contents @c1 /Resources << >> /Annots [@link] >>",
                link=b"<< /Type /Annot /Subtype /Link /Rect [0 0 9 9] /P @p2 /F 4 /A << /S /URI /URI (b.html) >> >>",
                field=b"<< /Type /Annot /Subtype /Widget /Rect [5 5 90 30] /P @p1 /F 4 /FT /Tx /T (sum) /TU (sum) /AP << /N @look >>"
                      b" /AA << /C << /S /JavaScript /JS (event.value = twice\\(1\\);) >> >> >>",
                look=core.stream(b"", b"/Type /XObject /Subtype /Form /BBox [0 0 85 25] /Resources << >>"), face=FONT,
                tools=script % body, file=b"<< /Type /Filespec /F (note.txt) /UF (note.txt) /EF << /F @data >> >>",
                data=core.stream(b"attached", b"/Type /EmbeddedFile")))

        def names(saved, key):
            pairs = Facts(saved).root.get("/Names", {}).get(key, {}).get("/Names", [])
            return list(pairs[::2])
        own, same, other = scripted(b"2*x"), scripted(b"2*x"), scripted(b"x+x")
        for source, found in [(same, ["tools"]), (other, ["tools", "tools_2"])]:
            step = dict(Do="insert", At=1, Pages=[1], File=self.other(source))
            self.assertEqual(names(self.edit(own, step, order=[0, 1, 2]), "/JavaScript"), found)
            self.assertEqual(names(self.edit(own, step | dict(Scripts=False), order=[0, 1, 2]), "/JavaScript"), ["tools"])
            # A page without scripts brings none, and the files belong to the whole document.
            self.assertEqual(names(self.edit(own, step | dict(Pages=[2]), order=[0, 1, 2]), "/JavaScript"), ["tools"])
            self.assertEqual(names(self.edit(own, step, order=[0, 1, 2]), "/EmbeddedFiles"), ["note.txt"])
            saved = self.edit(own, step | dict(Pages=None), order=[0, 0, 1, 2])
            self.assertEqual(names(saved, "/EmbeddedFiles"), ["note.txt", "note.txt_2"])
            self.assertEqual(names(self.edit(own, step | dict(Pages=None, Attachments=False), order=[0, 0, 1, 2]), "/EmbeddedFiles"), ["note.txt"])
            # An address in relation to another one leads to the same place without it.
            links = [a.get_object()["/A"]["/URI"] for p in Facts(saved).reader.pages for a in p["/Annots"] if "/A" in a.get_object()]
            self.assertEqual(links, ["http://example.org/a/b.html", "b.html"])

    def test_a_signature_becomes_a_picture_of_itself(self):
        from test_signature_algorithms import certificate
        from cryptography.hazmat.primitives.asymmetric import rsa
        key = rsa.generate_private_key(65537, 2048)
        look = core.stream(b"0 0 1 rg 0 0 40 20 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 40 20] /Resources << >>")
        signed = initial((certificate(key), key), objects={
            3: doc.page(b"/Resources << >> /Annots [5 0 R]"), 9: look,
            5: b"<< /T (approval) /FT /Sig /V 6 0 R /Type /Annot /Subtype /Widget /Rect [20 20 60 40] /P 3 0 R /F 132 /AP << /N 9 0 R >> >>"})
        for steps in ([dict(Do="insert", At=1, File=self.other(signed))], [dict(Do="combine", Files=[dict(File=self.other(signed))])]):
            saved = self.edit(core.pdf(), *steps)
            self.compare(signed, saved, [(1, 1)])
            facts = Facts(saved)
            self.assertNotIn("/Annots", facts.reader.pages[0])
            self.assertNotIn("approval", facts.fields())
            self.assertNotIn(b"/ByteRange", saved)

    def test_the_colours_are_meant_for_the_same_device(self):
        def meant(name, modern=True):
            entry = b"/OutputIntents [<< /Type /OutputIntent /S /GTS_PDFX /OutputConditionIdentifier (%s) /DestOutputProfile 5 0 R >>]" % name
            return base(b"0 1 1 0 k 0 0 50 50 re f", {1: doc.catalog(entry), 5: material(.5)}, v20=modern)

        def intents(where):
            return [i.get_object()["/OutputConditionIdentifier"] for i in where.get("/OutputIntents", [])]
        for modern in (False, True):
            for name, own in [(b"First", []), (b"Second", ["Second"] if modern else [])]:
                facts = Facts(self.edit(meant(b"First", modern), dict(Do="insert", At=2, File=self.other(meant(name, modern)))))
                self.assertEqual((intents(facts.root), [intents(p) for p in facts.reader.pages]), (["First"], [[], own]))
                # A new document says it for all of its pages, if they agree.
                files = [dict(File=self.other(meant(n, modern), f"{i}.pdf")) for i, n in enumerate([b"First", name])]
                same = name == b"First"
                # Before PDF 2.0 a page cannot say it alone. Its colours have no profile then.
                known = [] if same or modern else [("ReaderWarning", "Limitation")]
                facts = Facts(self.edit(core.pdf(), dict(Do="combine", Files=files), expected=known))
                self.assertEqual(intents(facts.root), ["First"] if same else [])
                self.assertEqual([intents(p) for p in facts.reader.pages], [[], []] if same or not modern else [["First"], ["Second"]])

    def test_the_source_can_be_damaged_or_protected(self):
        import pymupdf as mu
        from test_access_rights import encrypted
        source = atlas(title=b"Other ")
        broken = source[:source.rindex(b"xref\n")]
        locked = encrypted(mu.PDF_ENCRYPT_AES_256, mu.PDF_PERM_COPY, source)
        for data, password in [(broken, None), (locked, "owner"), (locked, "reader")]:
            saved = self.edit(core.pdf(), dict(Do="insert", At=1, Pages=[1, 3], File=self.other(data), FilePassword=password), order=[0, 0, 1])
            self.compare(source, saved, [(1, 1), (3, 2)])
            self.assertNotIn(b"/Encrypt", saved)
        silent = encrypted(mu.PDF_ENCRYPT_AES_256, mu.PDF_PERM_PRINT, source)
        self.edit(core.pdf(), dict(Do="insert", At=1, File=self.other(silent), FilePassword="reader", Fails="UnauthorizedAccessException"))


if __name__ == "__main__":
    unittest.main()
