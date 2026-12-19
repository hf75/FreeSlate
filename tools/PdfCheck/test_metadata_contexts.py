"""Metadata placement, PieceInfo and separately preserved clocks in 14.3-14.5."""
from io import BytesIO
import unittest
from xml.etree import ElementTree
from datetime import datetime, timezone
from pypdf import PdfReader

import test_pdf as core
import test_document as doc
import test_validation as diag
import test_xmp_revision as revision
import test_xmp_resources as resources
from test_pdf_metadata import metadata,packet
from test_program_marks import sample


class TestMetadataContexts(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate
    graph = resources.TestXmpResources.graph
    change = revision.TestXmpRevision.change

    def advice(self,source):
        self.validate(source)
        return {r["Code"]:r for r in self.report["PortabilityAdvice"]}

    def test_metadata_named_properties_only(self):
        for v20 in (False,True):
            for op in (b"DP",b"BDC EMC"):
                for entry in (b"<</Type/Metadata /Subtype/XML>>",b"/NamedStream"):
                    self.validate(sample(b"/P << /Metadata "+entry+b" >> "+op,modern=v20),
                        "content.marked.metadata")
                self.validate(sample(b"/P << /Metadata null >> "+op,modern=v20))
                data=sample(b"/P /M "+op,b"/Properties << /M << /Metadata 5 0 R >> >>",
                    {5:core.stream(packet(),resources.TYPE)},modern=v20)
                self.validate(data)
                item,=self.graph(data,-1)["Sources"]
                self.assertEqual((item["OwnerObject"],item["Scope"],item["StreamObject"]),
                                 (3,"MarkedContentProperty",5))

    def test_closest_metadata_subject_is_advisory(self):
        shading = (b"/ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 1 1] /Function << "
                   b"/FunctionType 2 /Domain [0 1] /C0 [0 0 1] /C1 [1 0 0] /N 1 >>")
        for v20 in (False,True):
            for place in ("resources","pattern","shading"):
                def entry(name):
                    return b" /Metadata 7 0 R" if name==place else b""
                info=core.stream(packet(),resources.TYPE)
                source=sample(b"/Pattern cs /P scn 0 0 5 5 re f",
                    b"/Pattern << /P 5 0 R >>"+entry("resources"),
                    {5:b"<< /Type /Pattern /PatternType 2 /Shading 6 0 R"+entry("pattern")+b" >>",
                     6:b"<< "+shading+entry("shading")+b" >>", 7:info},modern=v20)
                with self.subTest(v20=v20,place=place):
                    advice=self.advice(source)
                    self.assertEqual("MetadataPlacement" in advice,place!="shading")
                    item,=self.graph(source,-1)["Sources"]
                    self.assertEqual(item["OwnerObject"],dict(resources=3,pattern=5,shading=6)[place])
                    self.assertEqual(item["StreamObject"],7)
                    self.assertEqual(item["Page"],1)

    def test_legacy_and_recommended_piece_keys(self):
        for v20 in (False,True):
            for name in (b"Product",b"ABCD_Piece"):
                contents = (b"/Resources << >> /LastModified (D:20010101) /PieceInfo << /"+name+
                    b" << /LastModified (D:20001231233000-00'30) /Private 5 0 R >> /Absent 5 0 R >>")
                source = diag.base(extra={3:doc.page(contents),5:b"null"},v20=v20)
                advice = self.advice(source)
                self.assertEqual("PieceKey" in advice,v20 and name==b"Product")
                item,=self.graph(source,-1)["Pieces"]
                self.assertEqual(item["Application"],name.decode())
                self.assertIs(item["MatchesModification"],True)
                self.assertIsNone(item["PrivateType"])
                self.assertIsNone(item["PrivateObject"])

    def test_metadata_edit_resolves_indirect_null(self):
        for v20 in (False,True):
            for info in (b"5 0 R",b"6 0 R"):
                objects={5:b"null",6:b"<< /Title 5 0 R /ModDate (D:2005) >>"}
                source=diag.base(extra=objects,v20=v20).replace(b"/Root 1 0 R",
                    b"/Root 1 0 R /Info "+info)
                self.validate(source)
                changed=self.change(source,dict(Titles={"x-default":"After"}))
                self.validate(changed)
                values=self.inspect(changed)
                self.assertEqual(values["Title"],"After")
                self.assertEqual("Title" in values["DocumentInfo"],not v20)

    def test_creation_conflict_survives_modification(self):
        # Distinguish machine-generated metadata history and explicit creation edits.
        for initial in ("xmp","info","both"):
            xmp=b'xmp:CreateDate="2001-02-03T00:00:00Z"' if initial!="info" else b""
            info=b"/CreationDate (D:20040102)" if initial!="xmp" else b""
            original=metadata(packet(attrs=xmp),info,True)
            saved=self.change(original,dict(Titles={"x-default":"Version"}))
            self.validate(saved)
            reader=PdfReader(BytesIO(saved),strict=True)
            dictionary=reader.trailer["/Info"]
            data=reader.root_object["/Metadata"].get_data()
            parsed=ElementTree.fromstring(data)
            def value(key):
                k="{http://ns.adobe.com/xap/1.0/}"+key
                return next((e.get(k) for e in parsed.iter() if k in e.attrib),parsed.findtext(".//"+k))
            self.assertEqual(dictionary.get("/CreationDate"),"D:20040102" if info else None)
            self.assertEqual(value("CreateDate"),"2001-02-03T00:00:00Z" if xmp else None)
            self.assertEqual(datetime.strptime(dictionary["/ModDate"],"D:%Y%m%d%H%M%SZ").replace(tzinfo=timezone.utc),
                             datetime.fromisoformat(value("ModifyDate")))
            if b"<?xpacket" in data:
                self.assertIn(b'begin="\xef\xbb\xbf"',data)
