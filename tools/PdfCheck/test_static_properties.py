"""Document properties supplied for a new static copy."""
from io import BytesIO
import json
import subprocess
import unittest
from xml.etree import ElementTree

import pypdf

import test_pdf as core
from static_compare import inspect_xref


NS = dict(pdf="http://ns.adobe.com/pdf/1.3/", xmp="http://ns.adobe.com/xap/1.0/",
          rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#", dc="http://purl.org/dc/elements/1.1/")


class TestVisualProperties(unittest.TestCase):
    setUp = core.TestImport.setUp

    def metadata(self, modern, data, fail=False):
        self.source.write_bytes(core.pdf())
        path = self.out / f"new-{len(list(self.out.glob('new-*.pdf')))}.pdf"
        result = subprocess.run([*core.CHECK,"static-metadata",self.source,path,*(["--pdf20"] if modern else [])],
                                input=json.dumps(data).encode(),capture_output=True,timeout=60)
        if fail:
            self.assertEqual(result.returncode,2,result.stderr)
            self.assertFalse(path.exists())
            return
        self.assertEqual(result.returncode,0,result.stderr)
        raw = path.read_bytes()
        self.assertIsInstance(inspect_xref(raw,"2.0" if modern else "1.7"),int)
        read = pypdf.PdfReader(BytesIO(raw),strict=True)
        validation = core.probe("validate", path, timeout=60)
        self.assertEqual(validation.returncode,0,validation.stdout[:400])
        self.assertEqual(json.loads(validation.stdout)["Outcome"],"NoViolationsDetected")
        root = read.trailer["/Root"]
        if not modern:
            self.assertNotIn("/Metadata",root)
            return read.metadata
        self.assertNotIn("/Info",read.trailer)
        metadata = root["/Metadata"]
        self.assertEqual(metadata["/Type"],"/Metadata")
        self.assertEqual(metadata["/Subtype"],"/XML")
        packet = metadata.get_data()
        self.assertIn(b'<?xpacket begin="\xef\xbb\xbf"',packet)
        self.assertIn(b'<?xpacket end="w"?>',packet)
        return ElementTree.fromstring(packet)

    def test_explicit_visual_copy_times_are_absolute_in_both_editions(self):
        dates = dict(creation="2024-02-29T21:15:18Z",modified="2025-08-03T22:17:23-07:00")
        old = self.metadata(False,dates)
        self.assertEqual(old["/CreationDate"],"D:20240229211518Z")
        self.assertEqual(old["/ModDate"],"D:20250804051723Z")
        new = self.metadata(True,dates)
        self.assertEqual(new.findtext(".//xmp:CreateDate",namespaces=NS),"2024-02-29T21:15:18Z")
        self.assertEqual(new.findtext(".//xmp:ModifyDate",namespaces=NS),"2025-08-04T05:17:23Z")

    def test_unspecified_time_and_fractional_seconds_in_a_new_copy(self):
        dates = dict(modified="2000-01-01T00:01:02.321")
        old = self.metadata(False,dates)
        self.assertEqual(old["/ModDate"],"D:20000101000102Z")
        self.assertNotIn("/CreationDate",old)
        new = self.metadata(True,dates)
        self.assertEqual(new.findtext(".//xmp:ModifyDate",namespaces=NS),"2000-01-01T00:01:02Z")
        self.assertIsNone(new.find(".//xmp:CreateDate",NS))

    def test_unicode_properties_and_escaped_line_boundaries_in_a_new_copy(self):
        data = dict(title="(标题) \U0001f54a \\ \r\n <a>&b",author="München ℵ 🕊",subject="€$£ \r 1 0 obj\nendobj",
                    creator="אד",producer="Writer 🎆",keywords="№,ß\t]]> </rdf:RDF>")
        old = self.metadata(False,data)
        for k,v in data.items():
            self.assertEqual(old["/"+k.title()],v)
        new = self.metadata(True,data)
        for k,query in [("title","dc:title/rdf:Alt/rdf:li"),("author","dc:creator/rdf:Seq/rdf:li"),
                        ("subject","dc:description/rdf:Alt/rdf:li"),("creator","xmp:CreatorTool"),
                        ("producer","pdf:Producer"),("keywords","pdf:Keywords")]:
            item, = new.findall(".//"+query,NS)
            self.assertEqual(item.text,data[k])
            if "Alt" in query:
                self.assertEqual(item.get("{http://www.w3.org/XML/1998/namespace}lang"),"x-default")
        self.assertEqual(new.findtext(".//dc:format",namespaces=NS),"application/pdf")
        self.assertEqual(new.findtext(".//pdf:PDFVersion",namespaces=NS),"2.0")

    def test_properties_reject_undefined_controls_before_creating_a_file(self):
        for modern in (False,True):
            for value in ["embedded\0end","unused\1byte","a\uffffb"]:
                self.metadata(modern,dict(title=value),fail=True)

    def test_no_hidden_default_timestamps_or_author_on_visual_copies(self):
        data = dict(author="",title="",subject="",producer="")
        self.assertEqual(self.metadata(False,data),{"/Producer":"FreeSlate"})
        new = self.metadata(True,data)
        self.assertEqual(new.findtext(".//pdf:Producer",namespaces=NS),"FreeSlate")
        self.assertIsNone(new.find(".//xmp:CreateDate",NS))
        self.assertIsNone(new.find(".//dc:creator",NS))
        self.assertIsNone(new.find(".//xmp:ModifyDate",NS))
