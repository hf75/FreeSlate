"""PDF 2.0 associated files on components and graphics, including EC3 issue 374."""
import base64
import json
import os
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
import test_document as doc
import test_validation as diag
import test_association_marks as marks
import test_part_selection as selection
import test_incremental_copy as incremental
from test_associated import version2
from test_access_rights import encrypted
from test_pdf_metadata import packet
from test_structure_layout_scope import marked_table


def target(scope, number=None, page=None, prop=None):
    return dict(Scope=scope, ObjectNumber=number, Page=page, Property=prop)


def local(*targets, data=b"source bytes", **options):
    return {**dict(Name="rätsel.txt", Relationship="Data", Content=base64.b64encode(data).decode(),
                   SourceModified="2025-03-14T05:30:45+05:30", Targets=targets), **options}


def external(*targets, name="source.txt", **options):
    return dict(Name=name, Relationship="Source", Targets=targets, **options)


def graphics():
    payload = b"/P << /MCID 0 >> BDC /Logo Do /Chart Do EMC"
    return version2({
        1:doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >> /Lang (en)"),
        3:doc.page(b"/StructParents 0 /Annots [11 0 R] /Resources << /Properties << /AFSource0 << >> >> "
                   b"/XObject << /Logo 9 0 R /Chart 10 0 R >> >>"),
        5:b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree 8 0 R /ParentTreeNextKey 1 >>",
        6:b"<< /Type /StructElem /S /Document /P 5 0 R /K 7 0 R >>",
        7:b"<< /Type /StructElem /S /P /Pg 3 0 R /P 6 0 R /K 0 >>",
        8:b"<< /Nums [0 [7 0 R]] >>",
        9:core.stream(b"\x88", b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /Width 1 /Height 1 /BitsPerComponent 8"),
        10:core.stream(b"", b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>"),
        11:b"<< /Type /Annot /Subtype /Text /Rect [0 0 0 0] /P 3 0 R >>"}, payload)


def with_metadata(shared):
    return version2({
        1:doc.catalog(b"/Metadata 5 0 R"),
        3:doc.page(b"/Resources << >>" + (b" /Metadata 5 0 R" if shared else b"")),
        5:core.stream(packet(b"<dc:format>application/pdf</dc:format>"), b"/Type /Metadata /Subtype /XML")})


class TestAssociationRevision(unittest.TestCase):
    setUp = core.TestImport.setUp
    read = incremental.TestIncrementalCopy.read
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate
    trace = marks.TestAssociationMarks.trace

    def write(self, source, *edits, fail=False, compress=True, password=""):
        self.source.write_bytes(source)
        request, output = self.out / "files.json", self.out / "associations.pdf"
        request.write_text(json.dumps(edits), encoding="utf-8")
        output.unlink(missing_ok=True)
        args = [*core.CHECK, "associate-files", self.source, request, output]
        if compress:
            args.append("--compress")
        proc = subprocess.run(args,capture_output=True,timeout=60,env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(),source)
        if fail:
            self.assertNotEqual(proc.returncode,0)
            self.assertFalse(output.exists())
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        saved = output.read_bytes()
        self.assertTrue(saved.startswith(source))
        with mu.open(stream=saved,filetype="pdf") as handle:
            if handle.needs_pass:
                self.assertTrue(handle.authenticate(password))
            self.assertFalse(handle.is_repaired)
        return saved

    def test_components_and_nested_page_sequence_share_one_embedded_file(self):
        source = graphics()
        self.validate(source)
        data = self.write(source, local(target("StructureElement",7),target("Image",9),target("Form",10),
                          target("Annotation",11),target("MarkedContent",page=1)))
        self.validate(data)
        reader = self.read(data)
        self.assertNotIn("/Names", reader.root_object)
        page = reader.pages[0]
        self.assertEqual(page["/Contents"][1].idnum,4)
        own = page["/Resources"]["/Properties"]["/AFSource1"]
        file_id = own["/MCAF"][0].idnum
        for n in (7,9,10,11):
            self.assertEqual(reader.get_object(n)["/AF"][0].idnum, file_id)
        self.assertEqual(reader.get_object(9).get_data(), b"\x88")
        self.assertEqual(reader.get_object(10).get_data(), b"")
        self.assertEqual(reader.get_object(7)["/K"], 0)
        item, = self.inspect(data)["AssociatedFiles"]
        self.assertEqual(item["Name"], "rätsel.txt")
        self.assertEqual(item["AttachmentIndices"], [0])
        owners = {s["Scope"]:s for s in item["Sources"]}
        self.assertEqual(set(owners), {"StructureElement","Image","Form","Annotation","MarkedContentProperty"})
        marked = owners["MarkedContentProperty"]
        self.assertEqual((marked["Property"],marked["Range"]["Depth"]),("AFSource1",0))
        self.assertEqual(marked["Range"]["MarkedContentIds"],[0])
        stream = reader.get_object(file_id)["/EF"]["/F"]
        self.assertEqual(stream.get_data(), b"source bytes")
        self.assertEqual(stream["/Params"]["/ModDate"],"D:20250314000045Z")
        self.assertEqual(stream["/Subtype"],"/application/octet-stream")

    def test_direct_and_indirect_specs_and_independent_shared_arrays(self):
        source = version2({
            1:doc.catalog(b"/AF 5 0 R"),
            3:doc.page(b"/Resources << >> /AF 5 0 R"),
            5:b"[<< /F (previous) /AFRelationship /Supplement >>]"})
        data = self.write(source,external(target("Catalog"),name="../outside.tif",Direct=True),
                          external(target("Page",page=1),name="server.txt"),compress=False)
        self.validate(data)
        result = self.read(data)
        page, catalog = result.pages[0], result.root_object
        self.assertNotEqual(catalog.raw_get("/AF").idnum, page.raw_get("/AF").idnum)
        self.assertEqual(catalog["/AF"][0]["/F"], "previous")
        self.assertEqual(page["/AF"][0]["/F"], "previous")
        self.assertEqual(catalog["/AF"][1]["/F"], "../outside.tif")
        self.assertFalse(hasattr(catalog["/AF"][1],"idnum"))
        existing = page["/AF"][1].idnum
        again = self.write(data,dict(ExistingSpecification=existing, Targets=[target("Catalog")]))
        self.validate(again)
        self.assertEqual(self.read(again).root_object["/AF"][-1].idnum, existing)
        linked, = [f for f in self.inspect(again)["AssociatedFiles"] if f["Name"]=="server.txt"]
        self.assertEqual({s["Scope"] for s in linked["Sources"]},{"Catalog","Page"})
        self.assertEqual(linked["AttachmentIndices"],[])

    def test_active_named_property_extends_a_local_copy(self):
        source = selection.example()
        original = self.read(source)
        files = target("MarkedContent",page=1,prop="Material")
        payload = local(files,Name="equation.xml",Relationship="Supplement",data=b"<math/>",MediaType="application/mathml+xml")
        data = self.write(source,payload,dict(ExistingSpecification=7, Targets=[files]))
        self.validate(data)
        reader = self.read(data)
        active = reader.pages[0]["/Resources"]["/Properties"]["/Material"]
        refs = active["/MCAF"]
        self.assertEqual((len(refs),refs[0].idnum,refs[2].idnum),(3,9,7))
        self.assertEqual(reader.get_object(6)["/MCAF"][0].idnum,9)
        self.assertEqual(reader.get_object(4).get_data(),original.get_object(4).get_data())
        self.assertEqual(refs[1].get_object()["/EF"]["/UF"]["/Subtype"],"/application/mathml+xml")
        self.assertEqual(self.trace(data)["Properties"][0]["AssociatedFileCount"],3)

    def test_document_part_and_metadata_stream_ownership(self):
        source = selection.record_file()
        data = self.write(source,local(target("DocumentPart",10)))
        self.validate(data)
        added, = [f for f in self.inspect(data)["AssociatedFiles"] if f["Name"]=="rätsel.txt"]
        self.assertEqual([(s["Scope"],s["ObjectNumber"]) for s in added["Sources"]],[("DocumentPart",10)])
        for shared in (False,True):
            source = with_metadata(shared)
            data = self.write(source,local(target("Metadata",5)))
            self.validate(data)
            reader = self.read(data)
            document = reader.root_object["/Metadata"]
            self.assertIn(b"application/pdf", document.get_data())
            self.assertIn(b"ModifyDate", document.get_data())
            self.assertEqual(document["/AF"][0].get_object()["/UF"], "rätsel.txt")
            if shared:
                self.assertNotEqual(reader.root_object.raw_get("/Metadata").idnum,5)
                page_packet = reader.pages[0]["/Metadata"]
                self.assertNotIn(b"ModifyDate",page_packet.get_data())
                self.assertEqual(page_packet["/AF"][0].idnum,document["/AF"][0].idnum)

    def test_invalid_owner_dates_and_metadata_are_rejected(self):
        source = graphics()
        for bad in (local(target("Image",10)),local(target("Annotation",9)),local(target("Catalog"),Direct=True),
                    local(target("Page",page=1),SourceModified=None),local(target("Catalog"),MediaType="text/plain;encoding=utf-8"),
                    local(target("Catalog"),target("Catalog")),local(target("DocumentPart",7)),
                    dict(ExistingSpecification=9,Targets=[target("Catalog")])):
            self.write(source,bad,fail=True)
        for program in (b"/AF /MF DP", b"/AF /MF BDC q Q", b"/Other /MF BDC EMC"):
            self.write(marks.named(program),local(target("MarkedContent",page=1,prop="MF")),fail=True)
        self.validate(version2({1:doc.catalog(b"/AF []")}),"associated-empty")
        self.write(core.pdf(),external(target("Catalog")),fail=True)

    def test_encrypted_and_protected_histories(self):
        self.write(version2({1:doc.catalog(b"/AcroForm << /SigFlags 1 /Fields [] >>")}),
                   local(target("Catalog")),fail=True)
        source = encrypted(mu.PDF_ENCRYPT_AES_256,0,graphics())
        edit = local(target("Image",9),target("Catalog"))
        self.write(source,edit,fail=True,password="reader")
        data = self.write(source,edit,password="owner")
        result = self.read(data,"owner")
        self.assertEqual(result.get_object(9).get_data(),b"\x88")
        self.assertEqual(result.root_object["/AF"][0].get_object()["/EF"]["/F"].get_data(),b"source bytes")

    def test_multi_page_table_links_to_the_logical_element(self):
        source = marked_table(True, second=True)
        data = self.write(source,local(target("StructureElement",7)))
        self.validate(data)
        item, = self.inspect(data)["AssociatedFiles"]
        self.assertEqual([(o["Scope"],o["ObjectNumber"]) for o in item["Sources"]],[("StructureElement",7)])
        reader = self.read(data)
        self.assertEqual([p.raw_get("/Contents").idnum for p in reader.pages],[4,11])
        self.assertEqual(reader.get_object(7)["/AF"][0].get_object()["/AFRelationship"],"/Data")
