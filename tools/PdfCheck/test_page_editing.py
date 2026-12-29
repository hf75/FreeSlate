"""Pages that are deleted, moved, added and numbered, and all that leads to them."""
import json
import os
import subprocess
import unittest

import check_session
import test_pdf as core
from atlas import Facts, atlas
from page_compare import differences


# The font of the fixture has no widths of its own, which PDF 2.0 asks for.
KNOWN = {("font.requiredMetrics", "Error")}


class Editing(unittest.TestCase):
    setUp = core.TestImport.setUp

    def edit(self, data, *steps, fail=None, password=None, order=None, expected=(), **request):
        """The saved file. With an order, the page that each page of it came from, all others have to be new."""
        self.source.write_bytes(data)
        path = self.out / "edit.json"
        path.write_text(json.dumps(dict(request, Steps=list(steps), Password=password)), encoding="utf-8")
        p = None if fail else check_session.revision(core.CHECK, self.source, path, timeout=60, verb="check-edit")
        if p is None:
            target = self.out / f"edited-{len(list(self.out.glob('edited-*.pdf')))}.pdf"
            p = subprocess.run([*core.CHECK, "edit", self.source, target, path], capture_output=True, timeout=60, env=os.environ)
        self.assertEqual(self.source.read_bytes(), data)
        if fail:
            self.assertEqual(p.returncode, 2, p.stderr)
            self.assertIn(fail, p.stderr.decode("utf-8"))
            self.assertFalse(target.exists())
            return None
        self.assertEqual(p.returncode, 0, p.stderr)
        self.report = json.loads(p.stdout)
        saved = getattr(p, "revision", None) or target.read_bytes()
        if order is not None:
            pages = [(n - 1, i) for i, n in enumerate(order) if n]
            self.assertEqual(differences(data, saved, pages, passwords=(password or "", password or ""), dpi=72), [])
            self.assertEqual(len(Facts(saved, password).reader.pages), len(order))
        self.assertLessEqual(self.findings(saved) - set(expected), self.findings(data))
        return saved

    def listed(self, what, data, *pages, password=None):
        """What the library finds in a file, as the check tool prints it."""
        self.source.write_bytes(data)
        if password is None:
            p = core.probe(what, self.source, *map(str, pages), timeout=60)
        else:
            p = subprocess.run([*core.CHECK, what, self.source, *map(str, pages)], capture_output=True, timeout=60, env=dict(os.environ, FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(p.returncode, 0, p.stderr)
        return p.stdout

    def findings(self, data):
        self.source.write_bytes(data)
        report = json.loads(core.probe("validate", self.source, timeout=30).stdout)
        return {(i["Code"], i["Severity"]) for i in report["Issues"]}


def section(page, *notes, name=None):
    return ["Sect", ["P", page], *([("Link" if n.startswith("link") else "Form"), n] for n in notes)]


class TestPageEditing(Editing):
    def test_the_document_is_sound(self):
        for modern in (False, True):
            data = atlas(modern)
            self.assertEqual(self.findings(data), KNOWN if modern else set())
            facts = Facts(data)
            self.assertEqual(facts.outline(), [["One", 1, ["Two", 2], ["Three", 3]], ["Four", 4], ["Web", "http://example.org/"]])
            self.assertEqual(facts.links(), [[[2], [4, "http://example.org/"], [3]], [], [[2]], []])
            self.assertEqual(facts.fields(), {"name": ("Ann", [1, 2]), "choice": ("/No", [1, 3]), "only": ("one", [2]), "button": (None, [4])})
            self.assertEqual(facts.tags(), ["Document", section(1, "link1", "link2", "link3", "name1", "yes"), section(2, "name2", "only"),
                                            section(3, "link4", "no"), section(4, "button")])

    def test_a_deleted_page_leaves_nothing_behind(self):
        for modern in (False, True):
            for revision in (False, True):
                with self.subTest(modern=modern, revision=revision):
                    data = atlas(modern)
                    saved = self.edit(data, dict(Do="delete", Pages=[2]), order=[1, 3, 4], Revision=revision)
                    self.assertEqual(saved.startswith(data), revision)
                    facts = Facts(saved)
                    self.assertEqual(facts.labels(), ["i", "A-1", "A-2"])
                    self.assertEqual(facts.views(), [(90, [0, 0, 200, 100]), (0, [0, 0, 200, 100]), (0, [10, 10, 190, 90])])
                    self.assertEqual(facts.outline(), [["One", 1, ["Three", 2]], ["Four", 3], ["Web", "http://example.org/"]])
                    # The link to the page is gone, and the one that leads to another page is not.
                    self.assertEqual(facts.links(), [[[3, "http://example.org/"], [2]], [], []])
                    self.assertEqual(facts.names(), {"four": 3, "/Third": 2})
                    self.assertEqual(facts.article(), [[1, 2]])
                    self.assertEqual(facts.fields(), {"name": ("Ann", [1]), "choice": ("/No", [1, 2]), "button": (None, [3])})
                    self.assertNotIn("/CO", facts.root["/AcroForm"])
                    # Of the two fields to reset one is left.
                    self.assertEqual([f.get_object()["/T"] for f in facts.reader.pages[2]["/Annots"][0].get_object()["/A"]["/Fields"]], ["name"])
                    self.assertEqual(facts.tags(), ["Document", section(1, "link2", "link3", "name1", "yes"), section(2, "no"), section(3, "button")])
                    self.assertIsNone(facts.opening())
                    self.assertEqual(facts.printed(), [1, 1, 3, 3])
                    if not revision:
                        self.assertNotIn(b"second", b"".join(p.get_contents().get_data() for p in facts.reader.pages))

    def test_a_heading_stays_with_the_bookmarks_below_it(self):
        facts = Facts(self.edit(atlas(), dict(Do="delete", Pages=[1]), order=[2, 3, 4]))
        self.assertEqual(facts.outline(), [["One", 1, ["Two", 1], ["Three", 2]], ["Four", 3], ["Web", "http://example.org/"]])
        self.assertEqual(facts.opening(), 1)
        self.assertEqual(facts.article(), [[1, 2]])
        # The chosen button is still there.
        self.assertEqual(facts.fields()["choice"], ("/No", [2]))
        facts = Facts(self.edit(atlas(), dict(Do="delete", Pages=[3, 1]), order=[2, 4]))
        self.assertNotIn("choice", facts.fields())
        self.assertEqual(facts.outline(), [["One", 1, ["Two", 1]], ["Four", 2], ["Web", "http://example.org/"]])
        self.assertEqual(facts.labels(), ["ii", "A-2"])

    def test_a_choice_goes_with_its_page(self):
        facts = Facts(self.edit(atlas(), dict(Do="delete", Pages=[3]), order=[1, 2, 4], expected=[("form.radioRequired", "Error")]))
        self.assertEqual(facts.fields()["choice"], ("/Off", [1]))

    def test_moved_pages_keep_what_they_are(self):
        for modern in (False, True):
            data = atlas(modern)
            for steps, order in [([dict(Do="move", Pages=[4], At=1)], [4, 1, 2, 3]), ([dict(Do="move", Pages=[3, 1], At=3)], [2, 4, 3, 1]),
                                 ([dict(Do="arrange", Pages=[4, 3, 2, 1])], [4, 3, 2, 1])]:
                with self.subTest(modern=modern, order=order):
                    facts = Facts(self.edit(data, *steps, order=order))
                    before = Facts(data)
                    self.assertEqual(facts.views(), [before.views()[n - 1] for n in order])
                    self.assertEqual(facts.labels(), [before.labels()[n - 1] for n in order])
                    now = {n: order.index(n) + 1 for n in order}
                    self.assertEqual(facts.names(), {k: now[v] for k, v in before.names().items()})
                    self.assertEqual(facts.links()[now[1] - 1], [[now[2]], [now[4], "http://example.org/"], [now[3]]])
                    self.assertEqual(facts.fields(), {k: (v, [now[p] for p in pages]) for k, (v, pages) in before.fields().items()})
                    self.assertEqual(facts.article(), [[now[1], now[2], now[3]]])
                    self.assertEqual(sorted(p for a, b in zip(facts.printed()[::2], facts.printed()[1::2]) for p in range(a, b + 1)),
                                     sorted(now[n] for n in (1, 2, 4)))
                    # The order of reading is the one of the tags.
                    self.assertEqual([s[1][1] for s in facts.tags()[1:]], [now[n] for n in (1, 2, 3, 4)])

    def test_nothing_changes_without_a_change(self):
        data = atlas()
        for steps in ([], [dict(Do="move", Pages=[2], At=2)], [dict(Do="delete", Pages=[])], [dict(Do="arrange", Pages=[1, 2, 3, 4])]):
            self.assertEqual(self.edit(data, *steps, Revision=True), data)
            self.assertFalse(any(r["Changed"] for r in self.report))

    def test_a_blank_page_belongs_to_nothing(self):
        saved = self.edit(atlas(), dict(Do="blank", At=2, Width=300, Height=150), order=[1, 0, 2, 3, 4], expected=[("structure.page", "Error")])
        facts = Facts(saved)
        self.assertEqual([float(x) for x in facts.reader.pages[1].mediabox], [0, 0, 300, 150])
        self.assertEqual(facts.views()[1][0], 0)
        self.assertEqual(facts.labels(), ["i", "", "ii", "A-1", "A-2"])
        self.assertEqual(facts.links()[0], [[3], [5, "http://example.org/"], [4]])
        # At the end and in a file without labels.
        facts = Facts(self.edit(core.pdf(), dict(Do="blank", At=2), order=[1, 0]))
        self.assertNotIn("/PageLabels", facts.root)
        self.assertEqual([round(float(x), 2) for x in facts.reader.pages[1].mediabox], [0, 0, 595.28, 841.89])

    def test_pages_are_turned_cropped_and_numbered(self):
        data = atlas()
        saved = self.edit(data, dict(Do="rotate", Pages=[1, 3], By=-90), dict(Do="crop", Pages=[2], Area=[20, 10, 100, 60]),
                          dict(Do="label", First=2, Last=3, Style="UpperRoman", Prefix="B", Start=4))
        facts = Facts(saved)
        self.assertEqual(facts.views(), [(0, [0, 0, 200, 100]), (90, [20, 10, 100, 60]), (270, [0, 0, 200, 100]), (0, [10, 10, 190, 90])])
        self.assertEqual(facts.labels(), ["i", "BIV", "BV", "A-2"])
        facts = Facts(self.edit(data, dict(Do="unlabel")))
        self.assertNotIn("/PageLabels", facts.root)
        facts = Facts(self.edit(core.pdf(), dict(Do="label", First=1, Last=1, Style="None", Prefix="Cover")))
        self.assertEqual(facts.labels(), ["Cover"])

    def test_parts_of_a_document_follow_their_pages(self):
        part = b"<< /Type /DPart /Parent @top /Start @%s /End @%s >>"
        data = atlas(True, catalog=b" /DPartRoot @root", pages={n: b" /DPart @part%d" % (i // 2 + 1) for i, n in enumerate(["first", "second", "third", "fourth"])},
                     root=b"<< /Type /DPartRoot /DPartRootNode @top >>", top=b"<< /Type /DPart /Parent @root /DParts [[@part1 @part2]] >>",
                     part1=part % (b"first", b"second"), part2=part % (b"third", b"fourth"))

        def parts(saved):
            facts = Facts(saved)
            if "/DPartRoot" not in facts.root:
                return None
            found = []
            for group in facts.root["/DPartRoot"]["/DPartRootNode"]["/DParts"]:
                for node in group:
                    first = facts.page(node.get_object().raw_get("/Start"))
                    last = facts.page(node.get_object().raw_get("/End")) if "/End" in node.get_object() else first
                    found.append((first, last))
                    self.assertTrue(all(p.raw_get("/DPart") == node for p in facts.reader.pages[first - 1:last]))
            return found
        self.assertEqual(self.findings(data), KNOWN)
        self.assertEqual(parts(data), [(1, 2), (3, 4)])
        self.assertEqual(parts(self.edit(data, dict(Do="delete", Pages=[2]))), [(1, 1), (2, 3)])
        self.assertEqual(parts(self.edit(data, dict(Do="delete", Pages=[3, 4]), expected=[("form.radioRequired", "Error")])), [(1, 2)])
        # A page that is moved belongs to the part it comes to.
        self.assertEqual(parts(self.edit(data, dict(Do="move", Pages=[1], At=3))), [(1, 1), (2, 4)])
        self.assertEqual(parts(self.edit(data, dict(Do="blank", At=3), expected=[("structure.page", "Error")])), [(1, 3), (4, 5)])


if __name__ == "__main__":
    unittest.main()
