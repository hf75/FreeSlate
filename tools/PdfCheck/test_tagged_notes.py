"""Comments in tagged documents: every new annotation gets an element where a reader of the tags expects it."""
import unittest

import pypdf

import test_pdf as core
import test_document as doc
import test_fdf_annotation_revision as fdf
import test_incremental_copy as updates
import test_note_revision as notes
from test_note_revision import note
from test_validation import base


def body(*ids):
    return b" ".join(b"/P << /MCID %d >> BDC 1 1 2 2 re f EMC" % i for i in ids)


SPACE = b"<< /Type /Namespace /NS (http://iso.org/pdf2/ssn) >>"


def book(modern=False, *, tree=b"<< /Nums [0 [8 0 R 8 0 R] 1 [11 0 R]] >>", more=None, following=2):
    """Three pages: two paragraphs, no tags at all, and a span in a paragraph of a section."""
    space = b" /NS 15 0 R" if modern else b""
    return base(body(0, 1), {
        1: doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >> /Lang (en)"),
        2: b"<< /Type /Pages /Count 3 /MediaBox [0 0 120 90] /Kids [3 0 R 12 0 R 13 0 R] >>",
        3: doc.page(b"/Resources << >> /StructParents 0"),
        5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree " + tree + b" /ParentTreeNextKey %d%s >>" %
           (following, b" /Namespaces [15 0 R]" if modern else b""),
        6: b"<< /P 5 0 R /S /Document /K [7 0 R 9 0 R]" + space + b" >>",
        7: b"<< /P 6 0 R /S /Sect /K [8 0 R]" + space + b" >>",
        8: b"<< /P 7 0 R /S /P /Pg 3 0 R /K [0 1]" + space + b" >>",
        9: b"<< /P 6 0 R /S /Sect /K 10 0 R" + space + b" >>",
        10: b"<< /P 9 0 R /S /P /K 11 0 R" + space + b" >>",
        11: b"<< /P 10 0 R /S /Span /Pg 13 0 R /K 0" + space + b" >>",
        12: b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 14 0 R >>",
        13: b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 16 0 R /StructParents 1 >>",
        14: core.stream(b"q Q"), 15: SPACE if modern else b"null",
        16: core.stream(b"/Span << /MCID 0 >> BDC 1 1 2 2 re f EMC"), **(more or {})}, modern)


class TestTaggedNotes(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = updates.TestIncrementalCopy.amend
    read = updates.TestIncrementalCopy.read
    validate = updates.TestIncrementalCopy.validate

    def tree(self, data):
        """The elements by role. An annotation is shown by its contents."""
        reader = self.read(data)

        def show(item):
            item = item.get_object()
            if isinstance(item, int):
                return item
            if item.get("/Type") == "/OBJR":
                return item["/Obj"]["/Contents"]
            kids = item.get("/K", [])
            return [str(item["/S"])[1:], *map(show, kids if isinstance(kids, list) else [kids])]
        return show(reader.root_object["/StructTreeRoot"]["/K"])

    def linked(self, data):
        """Every annotation and its element refer to each other."""
        reader = self.read(data)
        root = reader.root_object["/StructTreeRoot"]
        entries = {}

        def collect(node, inner):
            for kid in node.get("/Kids", []):
                collect(kid.get_object(), True)
            pairs = node.get("/Nums", [])
            if inner and pairs:
                self.assertEqual(list(node["/Limits"]), [pairs[0], pairs[-2]])
            self.assertEqual(list(pairs[::2]), sorted(pairs[::2]))
            entries.update(zip(pairs[::2], pairs[1::2]))
        collect(root["/ParentTree"], False)
        count = 0
        for page in reader.pages:
            for raw in page.get("/Annots", []):
                item = raw.get_object()
                if "/StructParent" not in item:
                    continue
                count += 1
                element = entries[item["/StructParent"]].get_object()
                self.assertEqual((element["/S"], element["/K"]["/Type"]), ("/Annot", "/OBJR"))
                self.assertEqual(element["/K"].raw_get("/Obj"), raw)
                self.assertEqual(element.raw_get("/Pg"), page.indirect_reference)
                parent = element["/P"]
                self.assertIn(element.indirect_reference, parent["/K"])
        self.assertGreater(root["/ParentTreeNextKey"], max(entries))
        return count

    def clean(self, data):
        report = self.validate(data)
        self.assertEqual(report["Outcome"], "NoViolationsDetected", report["Issues"])

    def test_a_note_stands_behind_the_content_of_its_page(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = book(modern)
                self.clean(data)
                saved = self.amend(data, dict(Notes=[note("one"), note("two") | dict(Page=2), note("three") | dict(Page=3)]))
                # A page without tags continues the one before it.
                self.assertEqual(self.tree(saved), ["Document", ["Sect", ["P", 0, 1], ["Annot", "two"], ["Annot", "one"]],
                                                    ["Sect", ["P", ["Span", 0]], ["Annot", "three"]]])
                self.assertEqual(self.linked(saved), 3)
                self.clean(saved)
                spaces = [k.get_object().get("/NS") for k in self.read(saved).root_object["/StructTreeRoot"]["/K"]["/K"][0]["/K"]]
                self.assertEqual([s is not None for s in spaces], [modern] * 3)

    def test_an_answer_stands_behind_its_comment(self):
        for modern in (False, True):
            data = self.amend(book(modern), dict(Notes=[note("first"), note("second")]))
            saved = self.amend(data, dict(Notes=[note("answer", ReplyTo=0), note("", ReplyTo=0, State="Accepted")]))
            self.assertEqual(self.tree(saved)[1], ["Sect", ["P", 0, 1], ["Annot", "second"], ["Annot", "first"], ["Annot", "answer"]])
            # A change of state says nothing on the page and has no element.
            self.assertEqual(self.linked(saved), 3)
            self.assertEqual(len(self.read(saved).pages[0]["/Annots"]), 4)
            self.clean(saved)

    def test_a_deleted_note_leaves_no_element(self):
        for modern in (False, True):
            data = book(modern)
            noted = self.amend(data, dict(Notes=[note("one"), note("three") | dict(Page=3)]))
            saved = self.amend(noted, dict(NoteChanges=[dict(Page=3, Index=0, Delete=True)]))
            self.assertEqual(self.tree(saved)[2], ["Sect", ["P", ["Span", 0]]])
            self.assertEqual(self.linked(saved), 1)
            self.clean(saved)
            last = self.amend(saved, dict(NoteChanges=[dict(Page=1, Index=0, Delete=True)]))
            self.assertEqual(self.tree(last), self.tree(data))
            self.assertEqual(self.linked(last), 0)
            self.clean(last)

    def test_only_the_leaf_with_the_new_key_is_written(self):
        leaves = {n: b"<< /Limits [%d %d] /Nums [%s] >>" % (first, last, b" ".join(b"%d %s" % (k, v) for k, v in pairs))
                  for n, first, last, pairs in [(17, 0, 1, [(0, b"[8 0 R 8 0 R]"), (1, b"[11 0 R]")]), (18, 5, 6, [(5, b"[]"), (6, b"[]")]),
                                                (19, 8, 9, [(8, b"[]"), (9, b"[]")])]}
        data = book(tree=b"<< /Kids [17 0 R 18 0 R 19 0 R] >>", more=leaves, following=10)
        saved = self.amend(data, dict(Notes=[note("one")]))
        tail = saved[len(data):]
        self.assertIn(b"19 0 obj", tail)
        for untouched in (b"17 0 obj", b"18 0 obj"):
            self.assertNotIn(untouched, tail)
        self.assertEqual(self.linked(saved), 1)
        gone = self.amend(saved, dict(NoteChanges=[dict(Page=1, Index=0, Delete=True)]))
        self.assertEqual(self.linked(gone), 0)
        self.assertEqual(self.read(gone).root_object["/StructTreeRoot"]["/ParentTree"]["/Kids"][2].get_object()["/Limits"], [8, 9])

    def test_a_tree_in_disorder_is_replaced(self):
        for tree in (b"<< /Nums [1 [11 0 R] 0 [8 0 R 8 0 R]] >>", b"<< /Nums [0 [8 0 R 8 0 R] 1 [11 0 R] 1 [8 0 R]] >>",
                     b"<< /Kids [<< /Limits [0 1] /Nums [0 [8 0 R 8 0 R] 1 [11 0 R]] >>] >>"):
            saved = self.amend(book(tree=tree), dict(Notes=[note("one") | dict(Page=3)]))
            self.assertEqual(self.linked(saved), 1)
            self.assertEqual(self.tree(saved)[2], ["Sect", ["P", ["Span", 0]], ["Annot", "one"]])
            self.clean(saved)

    def test_a_full_leaf_is_divided(self):
        pairs = b" ".join(b"%d []" % k for k in range(2, 260))
        saved = self.amend(book(tree=b"<< /Nums [0 [8 0 R 8 0 R] 1 [11 0 R] " + pairs + b"] >>", following=260), dict(Notes=[note("one")]))
        self.assertEqual(self.linked(saved), 1)
        self.assertGreater(len(self.read(saved).root_object["/StructTreeRoot"]["/ParentTree"]["/Kids"]), 3)

    def test_marked_document_without_a_tree(self):
        saved = self.amend(base(extra={1: doc.catalog(b"/MarkInfo << /Marked true >>")}), dict(Notes=[note()]))
        self.assertNotIn("/StructParent", notes.TestNoteRevision.records(self, saved)[0])


class TestTaggedMarkup(unittest.TestCase):
    setUp = core.TestImport.setUp
    apply = fdf.TestFdfAnnotationRevision.apply
    validate = updates.TestIncrementalCopy.validate
    amend = updates.TestIncrementalCopy.amend
    read = updates.TestIncrementalCopy.read
    tree = TestTaggedNotes.tree
    linked = TestTaggedNotes.linked
    clean = TestTaggedNotes.clean

    def test_markup_from_a_form_data_file(self):
        items = [fdf.note(b"a", extra=b"/Contents (one)"), fdf.note(b"b", extra=b"/Contents (answer) /IRT (a)"),
                 fdf.note(b"c", b"2", b"Square", b"/Contents (square)")]
        for modern in (False, True):
            saved = self.apply(book(modern), fdf.package(*items))
            self.assertEqual(self.tree(saved), ["Document", ["Sect", ["P", 0, 1], ["Annot", "one"], ["Annot", "answer"]],
                                                ["Sect", ["P", ["Span", 0]], ["Annot", "square"]]])
            self.assertEqual(self.linked(saved), 3)
            self.clean(saved)


if __name__ == "__main__":
    unittest.main()
