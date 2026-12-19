"""Annex O. Process PDF fragment identifiers in their original order."""
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
from test_associated import attachment, spec, version2


def pages():
    return version2({
        1: doc.catalog(b"/Names << /Dests << /Names [(a&b+c) [5 0 R /FitH 74]] >> >> "
                       b"/Dests << /Legacy [3 0 R /Fit] >> /StructTreeRoot 7 0 R"),
        2: b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 120 90] >>",
        5: doc.page(b"/Annots [6 0 R] /Resources << >>"),
        6: b"<< /Subtype /Text /NM (note) /Rect [0 0 8 8] >>",
        7: b"<< /Type /StructTreeRoot /K [8 0 R 9 0 R] >>",
        8: b"<< /Type /StructElem /P 7 0 R /S /P /ID <8000> /Pg 5 0 R /K 0 >>",
        9: b"<< /Type /StructElem /P 7 0 R /S /P /ID (empty) /Pg 5 0 R >>"
    })


class TestFragments(unittest.TestCase):
    setUp = core.TestImport.setUp

    def resolve(self, fragment, data=None, invalid=False):
        self.source.write_bytes(data or pages())
        proc = subprocess.run([*core.CHECK, "fragment", self.source, fragment], capture_output=True, timeout=20)
        self.assertEqual(proc.returncode, 2 if invalid else 0, proc.stderr)
        if not invalid:
            return json.loads(proc.stdout)

    def test_fragment_order_and_page_scoped_comments(self):
        steps = self.resolve("#comment=note&page=1&comment=note&page=2&comment=note")
        self.assertEqual([s["Resolved"] for s in steps], [False, True, False, True, True])
        self.assertEqual(steps[-1]["AnnotationIndex"], 0)
        self.assertEqual(steps[-1]["Page"], 2)
        self.assertFalse(self.resolve("page=3")[0]["Resolved"])

    def test_fragment_byte_names_and_percent_separators(self):
        steps = self.resolve("nameddest=a%26b+c&comment=note&nameddest=Legacy")
        self.assertEqual([s["Page"] for s in steps], [2, 2, 1])
        self.assertEqual(steps[0]["Destination"]["Top"], 74)
        self.assertTrue(steps[1]["Resolved"])
        self.assertEqual(steps[2]["Destination"]["Mode"], "Fit")

    def test_fragment_structure_first_content_and_fallback(self):
        steps = self.resolve("structelem=%80%00&structelem=empty&structelem=missing")
        self.assertEqual([s["Page"] for s in steps], [2, 1, 1])

    def test_fragment_embedded_target_ends_outer_scope(self):
        data = version2({1: doc.catalog(b"/Names << /EmbeddedFiles << /Names [<8026> 5 0 R] >> >>"),
                         5: spec(b"other.pdf", 6), 6: attachment(b"never opened")})
        steps = self.resolve("page=1&ef=%80%26&page=2&nameddest=a%26b", data)
        self.assertEqual(len(steps), 2)
        self.assertEqual(steps[1]["AttachmentIndex"], 0)
        self.assertEqual(steps[1]["EmbeddedFragment"], "page=2&nameddest=a%26b")
        self.assertFalse(self.resolve("ef=other.pdf&page=2", data)[0]["Resolved"])

    def test_fragment_zoom_view_rectangles_and_highlights(self):
        steps = self.resolve("page=2&zoom=125.5,-1,20&view=FitR,10,20,30,40&viewrect=3,4,50,60&highlight=2,6,9,10")
        self.assertEqual(steps[1]["Values"], [125.5, -1, 20])
        view = steps[2]["Destination"]
        self.assertEqual([view[k] for k in ("Page", "Left", "Bottom", "Right", "Top")], [2, 10, 20, 30, 40])
        self.assertEqual(steps[3]["Values"], [3, 4, 50, 60])
        self.assertEqual(steps[4]["Values"], [2, 6, 9, 10])
        self.assertIsNone(self.resolve("view=XYZ,null,80,2")[0]["Destination"]["Left"])

    def test_fragment_search_document_order_and_inert_form_data(self):
        data = version2({}, b"/Span << /ActualText (alpha beta) >> BDC EMC")
        search, form = self.resolve('search=%22beta%20alpha%22&fdf=relative%20data.xfdf', data)
        self.assertEqual((search["Page"], search["MatchStart"], search["MatchLength"]), (1, 0, 5))
        self.assertEqual(form["FormDataUri"], "relative data.xfdf")
        self.assertFalse(form["Resolved"])

    def test_fragment_invalid_coordinates_and_escapes(self):
        for fragment in ("page=0", "page=1.5", "view=Foo", "zoom=50,20", "zoom=NaN", "viewrect=2,3,4",
                         "highlight=1,2,,3", "search=unquoted", "structelem=%XZ", "nameddest=%"):
            with self.subTest(fragment=fragment):
                self.resolve(fragment, invalid=True)
