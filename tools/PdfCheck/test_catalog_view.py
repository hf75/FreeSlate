"""Catalog presentation modes and reference corrections in clauses 7.7.2 and 12.2."""
import unittest
import test_pdf as core
import test_document as base
import test_validation as checks
import test_incremental_copy as copies


MODES=("UseNone","UseThumbs","UseOutlines","UseOC","UseAttachments","FullScreen")
LAYOUTS=("SinglePage","OneColumn","TwoColumnLeft","TwoColumnRight","TwoPageLeft","TwoPageRight")


def panel(mode="UseNone",layout="SinglePage",modern=True,*,title=False,zoom=False):
    catalog=(b"/PageMode /"+mode.encode()+b" /PageLayout /"+layout.encode()+
        b" /ViewerPreferences << /DisplayDocTitle true /NonFullScreenPageMode /UseOutlines >>"
        b" /Outlines 6 0 R /Names << /EmbeddedFiles << /Names [(item.pdf) 9 0 R] >> >>"
        b" /OCProperties << /OCGs [8 0 R] /D << /Order [8 0 R] /BaseState /ON >> >>"
        b" /PageLabels << /Nums [0 << /S /D /P (Part ) >>] >>")
    extra={
        1:base.catalog(catalog),
        2:b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 425 760] /Resources << /Properties << /A 8 0 R >> >> >>",
        5:b"<< /Type /Page /Parent 2 0 R /Contents 11 0 R >>",
        6:b"<< /Type /Outlines /First 7 0 R /Last 7 0 R >>",
        7:b"<< /Parent 6 0 R /Title (Second page) /Dest [5 0 R /Fit] >>",
        8:b"<< /Type /OCG /Name (Highlight) >>",
        9:b"<< /Type /Filespec /F (note.txt) /UF (note.txt) /EF << /F 10 0 R /UF 10 0 R >> >>",
        10:core.stream(b"note",b"/Type /EmbeddedFile /Subtype /text#2Fplain /Params << /ModDate (D:20260611) >>"),
        11:core.stream(b"0 0 1 rg 0 0 300 180 re f")
    }
    if zoom:extra[5]=extra[5].replace(b"/Contents",b"/PZ 1.375 /Contents")
    if title:extra[12]=b"<< /Title (Catalog title) >>"
    data=core.pdf(b"/OC /A BDC 1 0 0 rg 10 10 300 660 re f EMC",extra)
    if modern:
        data=data.replace(b"%PDF-1.7",b"%PDF-2.0",1)
        data=data.replace(b"/Root 1 0 R >>",b"/Root 1 0 R /ID [<11223344556677889900aabbccddeeff> <11223344556677889900aabbccddeeff>] >>")
    if title:data=data.replace(b"/Root 1 0 R",b"/Root 1 0 R /Info 12 0 R")
    return data


class TestCatalogView(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=base.TestDocument.inspect
    validate=checks.TestValidation.validate
    report_for=copies.TestIncrementalCopy.validate

    def test_six_page_modes_layouts_and_initial_selection(self):
        for modern in (False,True):
            for mode,layout in zip(MODES,LAYOUTS):
                data=panel(mode,layout,modern)
                info=self.inspect(data)
                options=info["ViewerPreferences"]
                self.assertEqual((options["PageMode"],options["PageLayout"]),(mode,layout))
                self.assertTrue(options["DisplayDocTitle"])
                self.assertEqual(options["NonFullScreenPageMode"],"UseOutlines")
                self.assertIsNone(info.get("OpenAction"))
                self.validate(data)
        for data in (checks.base(),checks.base(v20=True)):
            p=self.inspect(data)["ViewerPreferences"]
            self.assertEqual((p["PageMode"],p["PageLayout"]),("UseNone","SinglePage"))
            self.assertFalse(p["DisplayDocTitle"])

    def test_direct_catalog_navigation_entries_depend_on_edition(self):
        entries=b"/Dests << /Overview [3 0 R /Fit] >> /Outlines << /Type /Outlines >> /Threads []"
        for modern in (False,True):
            data=checks.base(extra={1:base.catalog(entries)},v20=modern)
            report=self.report_for(data)
            codes={i["Code"] for i in report["Issues"]}
            for suffix in ("DestinationMap","OutlineRoot","ThreadArray"):
                self.assertEqual(any(s.endswith(suffix) for s in codes),not modern,codes)
            if modern:self.assertEqual(report["Outcome"],"NoViolationsDetected",report["Issues"])

    def test_malformed_presentation_declarations_leave_safe_defaults(self):
        for modern in (False,True):
            data=checks.base(extra={1:base.catalog(b"/PageMode /Secret /PageLayout /Sideways /ViewerPreferences << /DisplayDocTitle /Wrong >>")},v20=modern)
            settings=self.inspect(data)["ViewerPreferences"]
            self.assertEqual((settings["PageMode"],settings["PageLayout"]),("UseNone","SinglePage"))
            self.assertFalse(settings["DisplayDocTitle"])
            issues=self.report_for(data)["Issues"]
            for key in ("PageMode","PageLayout"):
                self.assertTrue(any(i["Code"].endswith(key) for i in issues),issues)
            self.assertTrue(any(i["Clause"].startswith("12.2") for i in issues),issues)

    def test_preferred_web_zoom_is_local_and_never_implicit(self):
        for modern in (False,True):
            source=panel("UseThumbs",modern=modern,zoom=True)
            self.assertIsNone(self.inspect(source)["Page"]["PreferredZoom"])
            self.assertEqual(self.inspect(source,"2")["Page"]["PreferredZoom"],1.375)
            self.validate(source)
            for value in (b"0.000",b"-1.00",b"(1.0)"):
                damaged=source.replace(b"/PZ 1.375",b"/PZ "+value)
                self.assertIsNone(self.inspect(damaged,"2")["Page"]["PreferredZoom"])
            parent=checks.base(extra={2:core.PAGES.replace(b"/Count",b"/PZ 2 /Count")},v20=modern)
            self.assertIsNone(self.inspect(parent)["Page"]["PreferredZoom"])
