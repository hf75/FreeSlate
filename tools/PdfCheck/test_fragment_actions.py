"""PDF 2.0 Annex O. Distinguish resolution from explicit, local fulfillment."""
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
from test_associated import version2,attachment,spec
import test_fragments as fragments
from test_fragments import pages
from test_fdf import fdf
from test_form_save import textbox


class TestFragmentActions(unittest.TestCase):
    setUp = core.TestImport.setUp
    resolve = fragments.TestFragments.resolve

    def request(self,source,fragment,*args,invalid=False):
        self.source.write_bytes(source)
        before = set(self.out.iterdir())
        p = subprocess.run([*core.CHECK,"fragment",self.source,fragment,*args],capture_output=True,timeout=60)
        self.assertEqual(p.returncode,2 if invalid else 0,p.stderr[:270])
        self.assertEqual(self.source.read_bytes(),source)
        self.assertEqual(before,set(self.out.iterdir()))
        if invalid:
            self.assertFalse(p.stdout)
            return
        return json.loads(p.stdout)

    def test_fragment_absolute_destination_and_top_left_offsets_on_rotated_page(self):
        data = version2({3:doc.page(b"/Resources << >> /Rotate 90 /UserUnit 2 /CropBox [10 10 110 85]")})
        steps = self.resolve("page=1&zoom=125.5,-1,20&view=XYZ,%6Eull,80,2&"
                             "viewrect=3,4,50,60&highlight=6,2,9,10&zoom=250",data)
        origin,zoom,explicit,rect,highlight,again = steps
        self.assertEqual((origin["Target"]["X"],origin["Target"]["Y"]),(0,0))
        self.assertEqual([zoom["Target"][n] for n in ("Page","X","Y","Zoom")],[1,-2,40,1.255])
        self.assertEqual([explicit["Target"][n] for n in ("Page","X","Y","Zoom")],[1,140,None,2])
        self.assertEqual(rect["Target"]["Mode"],"FitR")
        self.assertEqual(rect["Target"]["Rectangle"],dict(Left=6,Top=8,Width=100,Height=120))
        self.assertEqual(highlight["Highlight"],dict(Left=4,Top=18,Width=8,Height=2))
        self.assertEqual([again["Target"][n] for n in ("X","Y","Zoom")],[None,None,2.5])

    def test_fragment_whole_words_and_document_order(self):
        data = version2({}, b"/Span << /ActualText (alphabets Alphabet soup alpha) >> BDC EMC")
        first, = self.resolve("search=%22alpha%20soup%22",data)
        self.assertEqual((first["Page"],first["MatchStart"],first["MatchLength"]),(1,19,4))
        miss, = self.resolve("search=%22ALPH%22",data)
        self.assertFalse(miss["Resolved"])
        for word,value in [("alpha","ALPHA"),("e","E"),("b","b")]:
            original = word+"\u0301 "+"_"+word+" "+value
            stream = b"/Span << /ActualText <FEFF"+original.encode("utf-16-be").hex().encode()+b"> >> BDC EMC"
            hit, = self.resolve("search=%22"+word+"%22",version2({},stream))
            self.assertEqual(hit["MatchStart"],len(original)-len(value))

    def test_fragment_cannot_smuggle_nuls_or_degenerate_regions(self):
        for fragment in ("page=1%00","zoom=100%00","view=FitH,1%00","%00=1","fdf=bad%0Auri",
                         "viewrect=0,0,1,-1","viewrect=1,2,0,3","highlight=1,1,2,4"):
            with self.subTest(fragment=fragment):
                self.resolve(fragment,invalid=True)

    def test_fragment_file_inputs_are_exact_local_bindings_and_ordered(self):
        source = textbox(modern=True)
        a,b = self.out/"example.fdf",self.out/"example.xml"
        a.write_bytes(fdf(b"/Fields [<< /T (given) /V (FDF-Data) >>]"))
        b.write_bytes(b'<xfdf xmlns="http://ns.adobe.com/xfdf/"><fields><field name="given">'
                      b'<value>XFDF-Value</value></field></fields></xfdf>')
        first = "fdf=item%201.fdf"
        second = "fdf=https%3A%2F%2Fexample.invalid%2Fa%26b.xfdf"
        args = ["--xfdf","https://example.invalid/a&b.xfdf",b,"--fdf","item 1.fdf",a]
        for fragment,value in [(first+"&"+second,"XFDF-Value"),(second+"&"+first,"FDF-Data")]:
            data = self.request(source,fragment,*args)
            self.assertTrue(all(x["Resolved"] for x in data["Steps"]))
            self.assertEqual(data["Fields"],[dict(Name="given",Values=[value])])
        steps = self.resolve(first+"&"+second,source)
        self.assertTrue(all(not step["Resolved"] for step in steps))
        self.request(source,"fdf=Item%201.fdf",*args,invalid=True)
        self.request(source,first,*args,*args,invalid=True)
        self.request(source,first+"&fdf=other.fdf",*args,invalid=True)
        b.write_bytes(b'<!DOCTYPE x [<!ENTITY file SYSTEM "file:///nowhere">]><x>&file;</x>')
        self.request(source,first+"&"+second,*args,invalid=True)

    def test_fragment_embedded_document_has_its_own_scope(self):
        def holder(content):
            return version2({1:doc.catalog(b"/Names << /EmbeddedFiles << /Names [<8026> 5 0 R] >> >>"),
                             5:spec(b"child.pdf",6),6:attachment(content)})
        result = self.request(holder(pages()),"page=1&ef=%80%26&page=2&comment=note","--embedded")
        self.assertEqual(result["PageCount"],2)
        self.assertEqual([(x["Parameter"],x["Page"],x["Resolved"]) for x in result["Steps"]],
                         [("page",2,True),("comment",2,True)])
        self.assertEqual(result["Steps"][1]["AnnotationIndex"],0)
        another = self.request(holder(holder(pages())),"ef=%80%26&ef=%80%26&page=2","--embedded")
        self.assertEqual(another["PageCount"],1)
        self.assertEqual(another["Steps"][0]["EmbeddedFragment"],"page=2")
        for payload,fragment in [(b"plain text","ef=%80%26"),(pages(),"ef=child.pdf"),
                                 (pages(),"page=1"),(pages(),"ef=%80%26&page=invalid")]:
            self.request(holder(payload),fragment,"--embedded",invalid=True)
