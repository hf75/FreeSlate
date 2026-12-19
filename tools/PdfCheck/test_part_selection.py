"""Document part record selections and local associated file ownership, PDF 2.0."""
from hashlib import md5
import json
import subprocess
import unittest
import zlib

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_part_actions as actions
from test_associated import version2


def file_pair(data,number,name,role,body,media=b"text#2Fplain"):
    label=b"("+name+b")"
    data[number]=b"<< /Type /Filespec /F "+label+b" /UF "+label+b" /AFRelationship /"+role+\
                 b" /EF << /F %d 0 R >> >>"%(number+1)
    params=b"/Params << /CheckSum <"+md5(body).hexdigest().encode()+b"> /Size %d /ModDate (D:20250101) >>"%len(body)
    data[number+1]=core.stream(zlib.compress(body),b"/Type /EmbeddedFile /Filter /FlateDecode /Subtype /"+media+b" "+params)


def record_file():
    def page(leaf):
        return doc.page(b"/Resources << >> /DPart %d 0 R"%leaf)
    data={
        1:doc.catalog(b"/DPartRoot 7 0 R /Names << /EmbeddedFiles << /Names [(items.txt) 15 0 R (section.txt) 17 0 R] >> >>"),
        2:b"<< /Type /Pages /Kids [3 0 R 5 0 R 6 0 R 14 0 R] /Count 4 /MediaBox [0 0 120 90] >>",
        3:page(11),5:page(12),6:page(13),14:page(13),
        7:b"<< /Type /DPartRoot /DPartRootNode 8 0 R /RecordLevel 1 /NodeNameList [/Batch /Record /Section] >>",
        8:b"<< /Parent 7 0 R /DParts [[9 0 R 10 0 R]] /DPM << /Label (top) /Batch 23 >> >>",
        9:b"<< /Parent 8 0 R /DParts [[11 0 R] [12 0 R]] /DPM << /Label (first) >> /AF [15 0 R] >>",
        10:b"<< /Parent 8 0 R /DParts [[13 0 R]] /DPM << /Label (second) >> >>",
        11:b"<< /Parent 9 0 R /Start 3 0 R /DPM << /Role /Front >> >>",
        12:b"<< /Parent 9 0 R /Start 5 0 R /DPM << /Role /R#C3#BCckseite >> /AF [17 0 R] >>",
        13:b"<< /Parent 10 0 R /Start 6 0 R /End 14 0 R >>"}
    file_pair(data,15,b"items.txt",b"Data",b"record 1")
    file_pair(data,17,b"section.txt",b"Supplement",b"section 2")
    return version2(data)


def example(legacy_property=False):
    data={
        1:doc.catalog(b"/AF [7 0 R] /Names << /EmbeddedFiles << /Names [(catalog.txt) 7 0 R "
                      b"(figure.xml) 11 0 R (graph.csv) 9 0 R] >> >>"),
        3:doc.page(b"/Resources << /Properties << /Material 6 0 R >> /XObject << /Graph 5 0 R >> >>"),
        5:core.stream(b"0 g 2 2 20 20 re f",b"/Type /XObject /Subtype /Form /BBox [0 0 100 80] /Resources << >> /AF [11 0 R]"),
        6:b"[9 0 R]" if legacy_property else b"<< /MCAF [9 0 R] >>"}
    file_pair(data,7,b"catalog.txt",b"Source",b"local authoring source")
    file_pair(data,9,b"graph.csv",b"Data",b"x,y\n1,2\n",b"text#2Fcsv")
    file_pair(data,11,b"figure.xml",b"Supplement",b"<math/>",b"application#2Fmathml+xml")
    return version2(data,b"/AF /Material BDC /Graph Do EMC")


class TestPartSelection(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate

    def select(self,data,page,*groups,reject=None):
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"part-pages",self.source,str(page),*groups],capture_output=True,timeout=30)
        self.assertEqual(self.source.read_bytes(),data)
        if reject:
            self.assertNotEqual(proc.returncode,0)
            self.assertIn(reject,proc.stderr.decode())
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        return json.loads(proc.stdout)

    def test_resolve_record_and_all_descendant_page_ranges(self):
        data=record_file()
        self.validate(data)
        for page,path,numbers in [(1,[8,9,11],[1,2]),(2,[8,9,12],[1,2]),(3,[8,10,13],[3,4]),(4,[8,10,13],[3,4])]:
            result=self.select(data,page)
            self.assertEqual([x["ObjectNumber"] for x in result["Path"]],path)
            self.assertEqual([x["Record"] for x in result["Path"]],[False,True,False])
            self.assertEqual(result["Pages"],numbers)

    def test_production_order_with_repeated_and_nested_components(self):
        data=record_file()
        self.assertEqual(self.select(data,4,"10,11,9,8,12,12")["Pages"],[3,4,1,1,2,1,2,3,4,2,2])
        self.assertEqual(self.select(data,1,"")["Pages"],[])
        self.select(data,1,"99",reject="Unknown document part")
        self.select(actions.data([(9,b"/Parent 8",b"/Parent 7")]),1,"8",reject="Invalid document part hierarchy")
        self.assertEqual(self.select(core.pdf(),1),dict(Path=[],Pages=[],Associated=[]))

    def test_metadata_and_associated_files_are_owned_by_their_specific_nodes(self):
        data=record_file()
        r=self.select(data,2)
        root,record,section=r["Path"]
        self.assertEqual(set(root["Metadata"]),{"Label","Batch"})
        self.assertEqual(set(record["Metadata"]),{"Label"})
        self.assertEqual(record["Metadata"]["Label"]["Text"],"first")
        self.assertEqual(set(section["Metadata"]),{"Role"})
        self.assertEqual(section["Metadata"]["Role"]["Name"],"Rückseite")
        def owners(result):
            return {f["Name"]:[s["ObjectNumber"] for s in f["Sources"] if s["Scope"]=="DocumentPart"]
                    for f in result["Associated"]}
        self.assertEqual(owners(r),{"items.txt":[9],"section.txt":[12]})
        self.assertEqual(owners(self.select(data,1)),{"items.txt":[9]})
        self.assertEqual(owners(self.select(data,4)),{})

    def test_catalog_graphics_and_xobject_examples_keep_separate_relationships(self):
        data=example()
        self.validate(data)
        info=self.inspect(data)
        actual={f["Name"]:(f["Relationship"],[s["Scope"] for s in f["Sources"]]) for f in info["AssociatedFiles"]}
        self.assertEqual(actual,{"catalog.txt":("Source",["Catalog"]),"graph.csv":("Data",["MarkedContentProperty"]),
                                 "figure.xml":("Supplement",["Form"])})
        self.assertEqual([len(f["AttachmentIndices"]) for f in info["AssociatedFiles"]],[1]*3)
        media={f["Info"]["Name"]:f["Info"]["MediaType"] for f in info["Attachments"]}
        self.assertEqual(media,{"catalog.txt":"text/plain","figure.xml":"application/mathml+xml","graph.csv":"text/csv"})


    def test_ec3_marked_file_list_requires_mcaf_property_dictionary(self):
        self.validate(example(True),"content.resource")
        self.validate(example(False))
        record=self.inspect(example(False))
        marked=next(x for x in record["AssociatedFiles"] if x["Relationship"]=="Data")
        source,=marked["Sources"]
        self.assertEqual((source["Page"],source["Property"]),(1,"Material"))
        self.assertIsNotNone(source["Range"])
