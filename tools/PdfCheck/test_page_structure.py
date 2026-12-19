"""Independent file inspection with invalid pages and inherited attributes."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_revisions import update


class TestPageStructure(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def test_syntax_damaged_tree_keeps_other_checks(self):
        for modern in (False, True):
            invalid = b"/Names << /Pages << /Names [(b) 3 0 R (a) 3 0 R] >> >>"
            data = diag.base(extra={1: doc.catalog(invalid),
                                    2: core.PAGES.replace(b"3 0 R", b"2 0 R"),
                                    5: core.stream(b"", b"/DL -1")}, v20=modern)
            root = b"/Root 1 0 R"
            if modern:
                root += b" /ID " + data.split(b"/ID ")[1].split(b" >>")[0]
            self.validate(update(data, size=6, trailer=root), "InvalidPageNode", "TreeOrder", "StreamDecodedLength")
            self.assertEqual(self.report["ObjectsExamined"],5)
            self.assertEqual(self.report["RevisionCount"],2)
            self.assertEqual(len(self.report["HistoricalFiles"]),1)
            self.assertIn("PageTreeUnavailable", {i["Code"] for i in self.report["Issues"] if i["Severity"]=="Limitation"})
            self.assertFalse(self.report["Completed"])

    def test_syntax_inheritance_replaces_entire_dictionary_and_ignores_null(self):
        for modern in (False, True):
            def pages(res):
                return diag.base(b"/F Do", extra={
                    2: core.PAGES[:-2] + b"/Rotate 90 /CropBox [0 0 110 75] /Resources << /XObject << /F 5 0 R >> >> >>",
                    3: doc.page(b"/Kids 200 0 R /MediaBox 201 0 R /Rotate 202 0 R /CropBox null /UserUnit 1 " + res),
                    5: core.stream(core.RED, b"/Subtype /Form /BBox [0 0 120 90] /Resources << >>")},v20=modern)
            source = pages(b"/Resources 6 0 R")
            self.validate(source)
            self.assertEqual(self.render(source), (255,0,0))
            self.assertEqual(self.rgb.size,(75,110))
            self.validate(pages(b"/Resources << >>"), "content.resource")

    def test_syntax_linearized_page_local_attributes(self):
        from test_more import linearized
        from test_linearization_hints import linear
        # The decoder fixture optionally locates a nonexistent thumbnail.
        # Test that mismatch separately from valid, local page attributes.
        self.validate(linear(modern=False), "LinearThumbnailHint")
        for modern in (False,True):
            self.validate(linear(modern=modern,auxiliary=False))
            self.validate(linear(modern=modern,auxiliary=False,inherited=True),"LinearizedInheritance")
            self.assertEqual({(i["Code"],i["ObjectNumber"]) for i in self.report["Issues"] if i["Severity"]=="Error"},
                             {(code,i) for i in (1,3,9) for code in ("LinearizedInheritance","LinearPageAttribute")})
        data,_ = linearized()
        issues = self.validate(data,"LinearizedInheritance")
        self.assertEqual(issues["LinearizedInheritance"]["ObjectNumber"],2)
        self.assertIn("/MediaBox", issues["LinearizedInheritance"]["Message"])

    def test_syntax_page_nodes_direct_duplicate_missing_and_empty_children(self):
        for modern in (False, True):
            for kids, code in ((b"3 0 R 3 0 R", "InvalidPageNode"), (b"3 0 R null", "InvalidPageNode"),
                               (b"3 0 R 15 0 R", "InvalidPageNode"),(core.PAGE, "DirectPageNode")):
                data = diag.base(extra={2:core.PAGES.replace(b"3 0 R",kids)},v20=modern)
                self.validate(data,code)
        data = diag.base(extra={2:core.PAGES.replace(b"3 0 R",b"").replace(b"Count 1", b"Count 0")},v20=True)
        self.validate(data,"PageCount")
