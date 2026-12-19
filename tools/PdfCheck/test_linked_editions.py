"""Version thresholds on typed edges, scoped overrides and advisory deprecations."""
import json
import unittest

import test_pdf as core
import test_document as doc
from test_editions import example


ADOBE=b"/Extensions << /ADBE << /Type /DeveloperExtensions /BaseVersion /1.7 /ExtensionLevel 3 >> >>"


def descriptor(version):
    return example(version, page=b"/Resources << /Font << /A 5 0 R >> >>",extra={
        5: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /FontDescriptor 6 0 R >>",
        6: b"<< /Type /FontDescriptor /FontName /Helvetica /Flags 32 /FontBBox [-1 -100 600 700] "
           b"/ItalicAngle 0 /Ascent 750 /Descent -250 /CapHeight 710 /StemV 70 "
           b"/FontFamily (Test) /FontWeight 400 /FontStretch /Normal >>"})


def file_thumb(version=b"1.7",extension=b""):
    return example(version,extension,b"/Resources << >> /Annots [5 0 R]",extra={
        5:b"<< /Type /Annot /Subtype /FileAttachment /Rect [1 1 1 1] /FS 6 0 R >>",
        6:b"<< /Type /Filespec /F (external) /Thumb 7 0 R >>",
        7:core.stream(b"\x00",b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /Width 1 /Height 1 /BitsPerComponent 8")})


class TestLinkedEditions(unittest.TestCase):
    setUp=core.TestImport.setUp

    def audit(self, source):
        self.source.write_bytes(source)
        proc=core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode,(0,1,3),proc.stderr)
        self.report=json.loads(proc.stdout)
        self.assertGreater(self.report["VersionRolesExamined"],2)
        self.assertGreater(self.report["VersionEntriesExamined"],8)
        return {(row["Code"],row["Message"].split(" ")[0],row["ObjectNumber"])
                for row in self.report["Issues"] if row["Code"] in ("FeatureVersion","VersionExtension")}

    def deprecated(self):
        return {(v["Role"],v["Key"],v["Value"]):v for v in self.report["DeprecatedFeatures"]}

    def test_graph_minimum_version_follows_descriptor(self):
        features=self.audit(descriptor(b"1.4"))
        self.assertEqual(features,{("FeatureVersion","/"+key,6) for key in ("FontWeight","FontStretch","FontFamily")})
        self.assertFalse(self.audit(descriptor(b"1.5")))
        self.assertFalse(self.audit(example(b"1.4",b"/Private << /FontWeight 400 /FontStretch /Normal >>",
                                         extra={5:b"<< /Type /FontDescriptor /FontFamily (unused) >>"})))

    def test_graph_scoped_adobe_and_profile_features(self):
        error=("FeatureVersion","/Thumb",6)
        self.assertIn(error,self.audit(file_thumb()))
        self.assertIn(error,self.audit(file_thumb(extension=ADOBE.replace(b"ADBE",b"ABCD"))))
        self.assertIn(error,self.audit(file_thumb(extension=ADOBE.replace(b"Level 3",b"Level 2"))))
        self.assertIn(("VersionExtension","/Thumb",6),self.audit(file_thumb(extension=ADOBE)))
        observed,=self.report["ExtensionFeatures"]
        self.assertEqual((observed["Key"],observed["Profile"],observed["FirstPage"]),("Thumb","ADBE_Extn3",1))
        self.assertFalse(self.audit(file_thumb(b"2.0")))
        self.assertEqual(self.report["ExtensionFeatures"],[])
        data=example(b"1.7",ADOBE,b"/Resources << /ExtGState << /G << /UseBlackPtComp /ON >> >> >>")
        self.assertIn(("FeatureVersion","/UseBlackPtComp",3),self.audit(data))

    def test_graph_appearance_and_nested_graphics_branches(self):
        ap=core.stream(b"/G gs",b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] "
                                b"/Resources << /ExtGState << /G 7 0 R >> >>")
        for version in (b"1.3",b"1.4"):
            source=example(version,page=b"/Resources << >> /Annots [5 0 R]",extra={
                5:b"<< /Type /Annot /Subtype /Square /Rect [1 1 5 5] /AP << /N 6 0 R >> >>",
                6:ap,7:b"<< /Type /ExtGState /ca .8 >>"})
            self.assertEqual(("FeatureVersion","/ca",7) in self.audit(source),version==b"1.3")
        # A pattern's own Resources entry is independent of page resources.
        pattern=core.stream(b"/Gs gs",b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 1 1] "
                            b"/XStep 1 /YStep 1 /Resources << /ExtGState << /Gs 6 0 R >> >>")
        page=b"/Resources << /Pattern << /P 5 0 R >> >>"
        self.assertIn(("FeatureVersion","/ca",6),self.audit(example(b"1.3",page=page,extra={5:pattern,6:b"<< /ca .8 >>"})))

    def test_graph_form_field_and_linked_outline_action(self):
        def old(version):
            return example(version,b"/AcroForm << /Fields [5 0 R] >> /Outlines 7 0 R",extra={
                5:b"<< /T (base) /FT /Tx /Kids [6 0 R] >>",
                6:b"<< /Parent 5 0 R /T (terminal) /TU (help) >>",
                7:b"<< /Type /Outlines /First 8 0 R /Last 8 0 R /Count 1 >>",
                8:b"<< /Parent 7 0 R /Title (chapter) /A 9 0 R >>",
                9:b"<< /S /JavaScript /JS (passive) >>"})
        features=self.audit(old(b"1.2"))
        self.assertIn(("FeatureVersion","/TU",6),features)
        self.assertIn(("FeatureVersion","/JavaScript",9),features)
        self.assertFalse(self.audit(old(b"1.3")))

    def test_graph_deprecations_do_not_reject_supported_files(self):
        for version in (b"1.7",b"2.0"):
            source=example(version,b"/NeedsRendering false /MarkInfo << /Suspects false >> "
                     b"/ViewerPreferences << /ViewArea /CropBox >> /AcroForm << /Fields [] /NeedAppearances false >>",
                     b"/Resources << /ProcSet [/PDF] >>")
            self.assertFalse(self.audit(source))
            expected={("Catalog","NeedsRendering",None),("ViewerPreferences","ViewArea",None),
                      ("MarkInfo","Suspects",None),("Resource","ProcSet",None),("InteractiveForm","NeedAppearances",None)}
            self.assertEqual(set(self.deprecated()), expected if version==b"2.0" else set())
            self.assertTrue(self.report["Completed"])
            self.assertEqual(self.report["Outcome"],"NoViolationsDetected")
        self.assertIn(("FeatureVersion","/NeedsRendering",1),self.audit(example(b"1.6",b"/NeedsRendering false")))

    def test_graph_ec3_deprecation_edges_and_advisory_identity(self):
        source=example(b"2.0",b"/Names << /IDS << /Names [] >> /URLS << /Names [] >> >> /SpiderInfo << /V 1 >>",
                       b"/Resources << >> /ID (web)")
        self.audit(source)
        expected={("Catalog","SpiderInfo",None),("Name","IDS",None),("Name","URLS",None),("PageObject","ID",None)}
        self.assertTrue(expected.issubset(self.deprecated()))
        value=self.deprecated()["PageObject","ID",None]
        self.assertEqual((value["FirstPage"],value["FirstObject"],value["Since"]),(1,3,"2.0"))
        self.audit(example(b"2.0",b"/Custom << /SpiderInfo << >> /NeedAppearances true >>",
                           b"/Resources << >> /Private << /ID (custom) /ProcSet [] >>"))
        self.assertEqual(self.deprecated(),{})

    def test_graph_repeated_deprecations_and_shared_resource(self):
        source=example(b"2.0",extra={
            2:core.PAGES.replace(b"[3 0 R]",b"[3 0 R 5 0 R]").replace(b"/Count 1",b"/Count 2"),
            3:doc.page(b"/Resources 6 0 R /ID (first)"),
            5:doc.page(b"/Resources 6 0 R /ID (second)"),
            6:b"<< /ProcSet [/PDF] /ExtGState << /G 7 0 R >> >>",
            7:b"<< /Type /ExtGState /BM /Compatible >>"})
        self.audit(source)
        rows=self.deprecated()
        self.assertEqual(rows["PageObject","ID",None]["Occurrences"],2)
        self.assertEqual(rows["Resource","ProcSet",None]["Occurrences"],1)
        self.assertEqual(rows["GraphicsStateParameter","BM","Compatible"]["Since"],"1.4")
