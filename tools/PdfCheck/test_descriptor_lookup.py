"""Resolver for core font defaults and per-class CID font metrics."""
import json
import subprocess
import unittest

import test_pdf as core
import test_validation as checks
import test_document as doc
import test_text_dictionaries as fonts
import test_cid_classes as classes


def descriptor(path,data,*args):
    path.write_bytes(data)
    result = subprocess.run([*core.CHECK,"font-metrics",path,*args],capture_output=True,timeout=25)
    if path.read_bytes()!=data:
        raise AssertionError("Descriptor reading modified the input")
    if result.returncode:
        raise RuntimeError(result.stderr[:240])
    return json.loads(result.stdout)


class TestDescriptorLookup(unittest.TestCase):
    setUp = core.TestImport.setUp

    def test_standard_fonts_share_advances_but_not_bounds(self):
        for face,extent,slope in [
                ("Helvetica",[-166,-225,1000,931],0),("Helvetica-Oblique",[-170,-225,1116,931],-12),
                ("Times-Italic",[-169,-217,1010,883],-15.5),("Symbol",[-180,-293,1090,1010],0),
                ("Courier-Bold",[-113,-250,749,801],0),("ZapfDingbats",[-1,-143,981,820],0)]:
            data = fonts.font(fonts.SIMPLE.replace(b"Helvetica",face.encode()),False)
            result = descriptor(self.source,data,"5")
            self.assertTrue(result["StandardMetrics"])
            self.assertEqual((result["FontName"],result["FontBBox"],result["ItalicAngle"]),(face,extent,slope))
        self.assertIsNone(descriptor(self.source,fonts.font(fonts.SIMPLE,True),"5"))
        self.assertIsNone(descriptor(self.source,fonts.font(fonts.SIMPLE.replace(b"Helvetica",b"ABCDEF+Helvetica"),False),"5"))

    def test_real_descriptor_precedes_standard_font_metrics(self):
        for modern in (False,True):
            source = fonts.font(fonts.SIMPLE+b" /FirstChar 65 /LastChar 65 /Widths [617] /FontDescriptor 6 0 R",
                                modern,{6:fonts.details()})
            result = descriptor(self.source,source,"5")
            self.assertEqual(result["Ascent"],720)
            self.assertFalse(result["StandardMetrics"])
            self.assertEqual(result,descriptor(self.source,source,"--page","1","F"))
        direct = doc.page(b"/Resources << /Font << /Inline << /Type /Font "+fonts.SIMPLE+b" >> >> >>")
        result = descriptor(self.source,checks.base(b"q Q",{3:direct}),"--page","1","Inline")
        self.assertEqual(result["Ascent"],718)
        with self.assertRaises(RuntimeError):
            descriptor(self.source,source,"5","Other")

    def test_cid_descriptor_partial_overrides_preserve_other_classes(self):
        for modern in (False,True):
            source = classes.font(b"/Lang /ja /FD << /Ruby 9 0 R /HKana << /Leading 20 >> /Other 10 0 R >>",modern,
                                  extra={9:b"<< /Ascent 610 /AvgWidth 604 /Descent 10 0 R /Flags 2 >>",10:b"null"})
            default = descriptor(self.source,source,"5")
            ruby = descriptor(self.source,source,"6","Ruby")
            kana = descriptor(self.source,source,"--page","1","F","HKana")
            generic = descriptor(self.source,source,"5","Generic")
            self.assertEqual(default["AvailableClasses"],["HKana","Ruby"])
            self.assertEqual((ruby["Ascent"],ruby["AvgWidth"],ruby["Descent"]),(610,604,-200))
            self.assertTrue(ruby["Characteristics"]["Serifed"])
            for item in (default,kana,generic):
                self.assertEqual((item["Ascent"],item["AvgWidth"],item["Descent"]),(720,0,-200))
                self.assertEqual(item["Language"],"ja")
                self.assertFalse(item["Characteristics"]["Serifed"])
            self.assertTrue(ruby["ClassApplied"] and kana["ClassApplied"])
            self.assertFalse(default["ClassApplied"] or generic["ClassApplied"])
            self.assertEqual((default["Leading"],ruby["Leading"],kana["Leading"]),(0,0,20))
            self.assertIsNone(descriptor(self.source,classes.font(b"",modern),"5")["Language"])
