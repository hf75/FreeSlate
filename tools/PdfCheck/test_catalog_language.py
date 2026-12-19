"""Descriptive metadata is not the document-wide text language of 7.7.2."""
import unittest
import test_pdf as core
import test_document as doc
import test_validation as checks
from test_tagged_reading import simple
from test_tagged_flow import lines


class TestCatalogLanguage(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate

    def test_reading_default_is_unknown_without_a_valid_language(self):
        xmp=b"""<x xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
              <dc:language><rdf:Bag><rdf:li>es</rdf:li></rdf:Bag></dc:language></x>"""
        for modern in (False,True):
            for entry,language,descriptive in ((b"","","es"),(b"/Lang null","","es"),(b"/Lang ()","",""),
                    (b"/Lang (de_QZ)","",""),(b"/Lang /en","",""),(b"/Lang <FEFF00660072>","fr","fr")):
                data=simple(modern=modern,leaf=b"/ActualText (Hello)",more={
                    1:doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >> /Metadata 8 0 R "+entry),
                    8:core.stream(xmp,b"/Type /Metadata /Subtype /XML")})
                info=self.inspect(data,"--assistive")
                self.assertEqual(info["CatalogLanguage"],language)
                self.assertEqual(info["Language"],descriptive)
                self.assertEqual(info["Structure"][0]["Language"],language)
                self.assertEqual(info["AssistiveContent"]["Languages"],[{"Start":0,"Length":5,"Language":language}])
                if b"de_QZ" in entry:self.validate(data,"CatalogLanguage")
                if b"/en" in entry:self.validate(data,"CatalogEntry")

    def test_invalid_span_and_structure_overrides_do_not_propagate(self):
        for modern in (False,True):
            source=lines(b"(A) Tj /Span << /Lang (en-Abcd) >> BDC (B) Tj EMC (A) Tj",modern=modern)
            info=self.inspect(source,"--assistive")
            self.assertEqual(info["CatalogLanguage"],"en")
            ranges=info["AssistiveContent"]["Languages"]
            self.assertEqual([(r["Start"],r["Length"],r["Language"]) for r in ranges],
                             [(0,1,"en"),(1,1,""),(2,1,"en")])
            source=simple(leaf=b"/Lang (de_QZ) /ActualText (Hello)",modern=modern)
            info=self.inspect(source,"--assistive")
            self.assertEqual(info["Structure"][0]["Language"],"en")
            self.assertEqual(info["Structure"][0]["Children"][0]["Language"],"")
            self.assertEqual(info["AssistiveContent"]["Languages"],[{"Start":0,"Length":5,"Language":""}])
