"""Annex O. Match raw destination keys and page-scoped text identifiers."""
import unittest
from urllib.parse import quote

import test_pdf as core
import test_document as doc
import test_fragments as fragments
from test_associated import version2


class TestAnnexTargets(unittest.TestCase):
    setUp = core.TestImport.setUp
    resolve = fragments.TestFragments.resolve

    def test_fragment_binary_destination_and_repeated_unicode_comment_names(self):
        # The same name is legal on two pages. Match the decoded text string
        # while preserving the original index within the selected Annots array.
        name = "Prüf+,&=𝄞"
        value = quote(name, safe="").replace("%2B", "+")
        note = b"<< /Subtype /Text /Rect [2 3 8 9] /NM <"
        data = version2({
            1: doc.catalog(b"/Names << /Dests << /Names [<FF00262C3D2B> [5 0 R /Fit]] >> >>"),
            2: b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 120 90] >>",
            3: doc.page(b"/Resources << >> /Annots [6 0 R]"),
            5: doc.page(b"/Resources << >> /Annots [7 0 R 8 0 R]"),
            6: note + b"FEFF" + name.encode("utf-16-be").hex().encode() + b"> >>",
            7: note + b"61> >>",
            8: note + b"EFBBBF" + name.encode("utf-8").hex().encode() + b"> >>",
        })
        seq = ("#view=Fit&comment=" + value + "&nameddest=%FF%00%26%2C%3D%2B&comment=" +
               value + "&page=1&comment=" + value)
        view, unscoped, target, second, first, again = self.resolve(seq, data)
        self.assertEqual(view["Target"]["Page"], 1)
        self.assertFalse(unscoped["Resolved"])
        self.assertEqual((target["Page"], second["Page"], second["AnnotationIndex"]), (2, 2, 1))
        self.assertEqual((first["Page"], again["Page"], again["AnnotationIndex"]), (1, 1, 0))

    def test_fragment_numeric_delimiters_precede_percent_decoding(self):
        for fragment in ("zoom=125%2C10%2C20", "view=FitH%2C1", "page=1%26page%3D2",
                         "viewrect=0,0,10%2C12", "highlight=1,2,3%2C4"):
            with self.subTest(fragment=fragment):
                self.resolve(fragment, invalid=True)
        page, zoom, view = self.resolve("p%61ge=2&zoom=125%2E5,%2B1,-%2E5&view=FitH,%32")
        self.assertEqual(page["Page"], 2)
        self.assertEqual(zoom["Values"], [125.5, 1, -0.5])
        self.assertEqual((view["Destination"]["Page"], view["Destination"]["Top"]), (2, 2))
