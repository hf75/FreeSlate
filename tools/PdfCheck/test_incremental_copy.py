"""Atomic, policy-aware combinations of operations in a single PDF revision."""
from io import BytesIO
import json
import os
import re
import subprocess
import unittest

import pypdf
import pymupdf as mu

import test_pdf as core
import test_document as doc
from test_access_rights import encrypted
from test_collection_binding import bound
from test_form_save import textbox
from test_more import linearized
from test_revisions import update
from test_rotation_revision import packed_page, startxref
from test_validation import base


def rect(left=0,bottom=0,right=80,top=45):
    return dict(Left=left,Bottom=bottom,Right=right,Top=top)


def xref_table(data):
    """Expand the last classic table and verify its physical offsets and generations."""
    i = startxref(data)
    if data[i:i+5]!=b"xref\n":
        raise ValueError("Expected a table")
    i += 5
    offsets = {}
    while data[i:i+7]!=b"trailer":
        line = data[i:data.index(b"\n",i)]
        first,count = map(int,line.split())
        i += len(line)+1
        for n in range(first,first+count):
            row = data[i:i+20]
            if n in offsets or not re.fullmatch(rb"\d{10} \d{5} n \n",row):
                raise ValueError("Duplicate or malformed xref row")
            at,gen = int(row[:10]),int(row[11:16])
            if not data.startswith(b"%d %d obj\n"%(n,gen),at):
                raise ValueError("Wrong xref address")
            offsets[n] = at,gen
            i += 20
    return offsets

def mixed(modern=True):
    from test_form_save import FONT
    layers = (b"/OCProperties << /OCGs [7 0 R 8 0 R 9 0 R] /D 10 0 R /Configs [11 0 R] >>")
    fields = b"/AcroForm << /Fields [5 0 R] /DA (/F 12 Tf 0 g) /DR << /Font << /F 6 0 R >> >> >> "
    info = b"/Resources << /Properties << /a 7 0 R /b 8 0 R >> >> /Annots [5 0 R] "
    return base(b"/OC /a BDC 1 0 0 rg 0 0 120 90 re f EMC /OC /b BDC 0 1 0 rg 0 0 120 90 re f EMC",
                {1:doc.catalog(fields+layers), 3:doc.page(info+b"/Custom << /Data (keep) >>"),
                 5:b"<< /Type /Annot /Subtype /Widget /Rect [20 20 100 50] /FT /Tx /T (given) /V (OLD) "
                   b"/AP << /N 12 0 R >> >>",
                 6:FONT,
                 7:b"<< /Type /OCG /Name (red) >>",
                 8:b"<< /Type /OCG /Name (green) >>",
                 9:b"<< /Type /OCG /Name (locked) >>",
                 10:b"<< /Name (default) /RBGroups [[7 0 R 8 0 R]] /OFF [8 0 R] /Locked [9 0 R] "
                    b"/Order [7 0 R 8 0 R 9 0 R] /Private 51 >>",
                 11:b"<< /Name (second) /BaseState /Unchanged /ON [7 0 R] /OFF [8 0 R] /Private 52 >>",
                 12:core.stream(b"q Q",b"/Type /XObject /Subtype /Form /BBox [0 0 80 30] /Resources << >>")},
                v20=modern)


class TestIncrementalCopy(unittest.TestCase):
    setUp = core.TestImport.setUp

    def amend(self, data, changes, fail=False, password=""):
        self.source.write_bytes(data)
        target = self.out / f"save-{len(list(self.out.glob('save-*.pdf')))}.pdf"
        request = self.out / "amend.json"
        request.write_text(json.dumps(changes) if isinstance(changes,dict) else changes,encoding="utf-8")
        p = None if password or fail or target.exists() else core.check_session.revision(
            core.CHECK, self.source, request, timeout=90)
        if p is None:
            p = subprocess.run([*core.CHECK,"amend",self.source,target,request],timeout=90,capture_output=True,
                               env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        else:
            with target.open("xb") as file:
                file.write(p.revision)
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(p.returncode,2 if fail else 0,p.stderr[:200])
        if fail:
            self.assertFalse(target.exists())
            return
        saved = target.read_bytes()
        self.assertEqual(saved[:len(data)],data)
        if saved!=data:
            self.assertEqual(saved[len(data):].count(b"startxref\n"),1)
            latest = startxref(saved)
            self.assertGreaterEqual(latest,len(data))
            self.assertRegex(saved[latest:],rb"/Prev\s+%d\b"%startxref(data))
            if saved[latest:].startswith(b"xref"):
                for offset,gen in xref_table(saved).values():
                    self.assertGreaterEqual(offset,len(data))
            else:
                self.assertIn(b"/Type /XRef",saved[latest:])
        with mu.open(stream=saved,filetype="pdf") as out:
            if out.needs_pass: self.assertTrue(out.authenticate(password))
            self.assertFalse(out.is_repaired)
            self.assertGreater(out.page_count,0)
        return saved

    def read(self,saved,password=""):
        reader = pypdf.PdfReader(BytesIO(saved),strict=True)
        if reader.is_encrypted:
            self.assertTrue(reader.decrypt(password))
        return reader

    def validate(self,data,password=""):
        path = self.out / "check.pdf"
        path.write_bytes(data)
        p = subprocess.run([*core.CHECK,"validate",path],timeout=90,capture_output=True,
                           env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertTrue(p.stdout,p.stderr)
        return json.loads(p.stdout)

    def test_edit_when_cancelled_or_invalid_keeps_the_destination_empty(self):
        self.source.write_bytes(base(v20=True))
        p = subprocess.run([*core.CHECK,"amend-contract",self.source],timeout=60,capture_output=True)
        self.assertEqual(p.returncode,0,p.stderr)
        actual = json.loads(p.stdout)
        self.assertEqual(set(actual),{"Canceled","LateInvalidPage","DifferentDocument","NonFinite",
                                      "InvalidMetadata","NonSeekable","NotEmpty","Unchanged"})
        self.assertTrue(all(actual.values()))

    def test_one_save_updates_page_boxes_visible_content_fields_and_metadata(self):
        for modern in (False,True):
            source = mixed(modern)
            data = self.amend(source,dict(
                Pages=[dict(Page=1,Rotation=-90,UserUnit=2,CropBox=rect(5,10,110,85),
                            BleedBox=rect(2,5,115,87),TrimBox=rect(6,11,101,80),ArtBox=rect(10,12,100,75))],
                Fields={"given":["Updated"]},Layers={"1":True},
                Metadata=dict(Titles={"x-default":"Résumé","de":"Übersicht"},Authors=["S. Example"],
                              CreationTime="2024-01-02T03:04:05+01:00")))
            r = self.read(data)
            self.assertEqual(len(r.pages),1)
            p = r.pages[0]
            self.assertEqual(p.rotation,270)
            self.assertEqual(p["/UserUnit"],2)
            self.assertEqual(p["/Custom"]["/Data"],"keep")
            for attr,values in [("mediabox",(0,0,120,90)),("cropbox",(5,10,110,85)),("bleedbox",(2,5,115,87)),
                                ("trimbox",(6,11,101,80)),("artbox",(10,12,100,75))]:
                self.assertEqual(tuple(getattr(p,attr)),values)
            form = r.get_fields()
            self.assertEqual(form["given"]["/V"],"Updated")
            self.assertNotEqual(p["/Annots"][0].get_object()["/AP"].raw_get("/N").idnum,12)
            oc = r.root_object["/OCProperties"]
            default = oc["/D"]
            self.assertEqual([x.idnum for x in default["/OFF"]],[7])
            self.assertNotIn("/ON",default)
            self.assertEqual(default["/Private"],51)
            self.assertEqual(r.metadata["/CreationDate"],"D:20240102020405Z")
            meta = r.xmp_metadata
            self.assertEqual(meta.dc_title["de"],"Übersicht")
            self.assertEqual(meta.dc_creator,["S. Example"])
            self.assertEqual(r.trailer["/Prev"],startxref(source))
            with mu.open(stream=data,filetype="pdf") as out:
                self.assertEqual(tuple(out[0].rect),(0,0,150,210))
                self.assertEqual(out[0].get_pixmap().pixel(1,1),(0,255,0))
            report = self.validate(data)
            self.assertEqual(report["RevisionCount"],2)
            self.assertFalse(report["Recovered"])
            prior = self.validate(source)
            old = {i["Code"] for i in prior["Issues"]}
            # The widget references an unembedded standard font. Its first
            # text-bearing appearance can report a platform font substitution.
            for finding in report["Issues"]:
                if finding["Code"] not in old:
                    self.assertEqual((finding["Code"],finding["Severity"]),("ReaderWarning","Limitation"))
                    self.assertIn("Substituted font Helvetica",finding["Message"])

    def test_alternate_configuration_persists_only_its_explicit_switches(self):
        data = self.amend(mixed(),dict(Configuration=1,Layers={"1":True}))
        oc = self.read(data).root_object["/OCProperties"]
        other = oc["/Configs"][0].get_object()
        self.assertEqual(oc.raw_get("/D").idnum,10)
        self.assertEqual(oc["/D"]["/OFF"][0].idnum,8)
        self.assertEqual(other["/Private"],52)
        self.assertEqual(other["/BaseState"],"/Unchanged")
        self.assertEqual([x.idnum for x in other["/ON"]],[8])
        self.assertEqual([x.idnum for x in other["/OFF"]],[7])

    def test_empty_or_equivalent_edit_does_not_create_history(self):
        data = mixed()
        for changes in [{}, dict(Pages=[dict(Page=1,Rotation=-360,UserUnit=1,MediaBox=rect(0,0,120,90))]),
                        dict(Layers={"0":True}),dict(Fields={}),dict(Metadata={})]:
            self.assertEqual(self.amend(data,changes),data)

    def test_reject_invalid_geometry_or_repeated_assignment_before_commit(self):
        data = mixed()
        for changes in [dict(Pages=[dict(Page=2,Rotation=0)]),dict(Pages=[dict(Page=1,Rotation=45)]),
                        dict(Pages=[dict(Page=1,Rotation=90),dict(Page=1,Rotation=0)]),
                        dict(Pages=[dict(Page=1,UserUnit=0)]),dict(Pages=[dict(Page=1,UserUnit=100000)]),
                        dict(Pages=[dict(Page=1,ArtBox=rect(2,3,2,7))]),dict(Pages=[dict(Page=1,CropBox=rect(130,20,180,60))]),
                        dict(Layers={"0":False,"2":False}),dict(Layers={"8":True}),
                        dict(Fields={"unknown":["bad"]},Pages=[dict(Page=1,Rotation=90)]),
                        dict(Metadata={"Producer":"bad\0value"},Pages=[dict(Page=1,Rotation=180)]),
                        '{"Pages":[{"Page":1,"Rotation":90,"Rotation":0}]}']:
            with self.subTest(changes=changes):
                self.amend(data,changes,fail=True)

    def test_paper_follows_media_default_and_preserves_a_real_inherited_crop(self):
        for inherited in (False,True):
            flags = b"/CropBox [12 8 103 83] " if inherited else b""
            pages = b"<< /Type /Pages /Count 2 /MediaBox [0 0 120 90] /Kids [3 0 R 5 0 R] "+flags+b">>"
            data = base(extra={2:pages,5:doc.page(b"/Resources << >>")})
            revised = self.amend(data,dict(Pages=[dict(Page=1,MediaBox=rect(-20,-10,150,130),Rotation=450)]))
            old = self.read(data)
            final = self.read(revised)
            self.assertEqual(set(xref_table(revised)),{3})
            self.assertEqual(tuple(final.pages[1].mediabox),tuple(old.pages[1].mediabox))
            self.assertEqual(tuple(final.pages[1].cropbox),tuple(old.pages[1].cropbox))
            self.assertEqual(final.pages[0].rotation,90)
            self.assertEqual(tuple(final.pages[0].cropbox),(12,8,103,83) if inherited else (-20,-10,150,130))
            with mu.open(stream=revised,filetype="pdf") as out:
                self.assertEqual(tuple(out[0].rect),(0,0,75,91) if inherited else (0,0,140,170))
            self.assertEqual(self.validate(revised)["Outcome"],"NoViolationsDetected")

    def test_paper_changes_keep_piece_dates_metadata_and_identity_consistent(self):
        data = base(extra={3:doc.page(b"/Resources << >> /PieceInfo << /AA << /LastModified (D:201901) >> >> "
                                      b"/LastModified (D:201902)")},v20=True)
        a = self.amend(data,dict(Pages=[dict(Page=1,CropBox=rect())],
                                 Metadata=dict(Producer="Writer",CreationTime="2001-01-01T04:05:06Z")))
        b = self.amend(a,dict(Pages=[dict(Page=1,Rotation=180,UserUnit=.5)]))
        old = self.read(data)
        before = self.read(a)
        after = self.read(b)
        self.assertEqual(after.pages[0]["/LastModified"],after.metadata["/ModDate"])
        self.assertEqual(after.metadata["/CreationDate"],"D:20010101040506Z")
        self.assertEqual(after.pages[0]["/PieceInfo"]["/AA"]["/LastModified"],"D:201901")
        ids = [[s.original_bytes for s in r.trailer["/ID"]] for r in (old,before,after)]
        self.assertEqual(len({p[0] for p in ids}),1)
        self.assertEqual(len({p[1] for p in ids}),3)
        self.assertEqual(after.pages[0].rotation,180)
        self.assertEqual(after.pages[0]["/UserUnit"],.5)
        self.assertEqual(tuple(after.pages[0].cropbox),(0,0,80,45))
        self.assertEqual(self.validate(b)["RevisionCount"],3)

    def test_stream_hybrid_and_linearized_sources_keep_their_earlier_saves(self):
        table = update(base(),value=core.stream(core.RED),hybrid=True)
        for source,page in [(packed_page(),1),(table,1),(linearized()[0],2)]:
            data = self.amend(source,dict(Pages=[dict(Page=page,Rotation=90)],
                                          Metadata=dict(Titles={"x-default":"Second save"})))
            if b"/Type /XRef" in data[startxref(data):]:
                self.assertIn(b"/Vendor (keep me)",data[startxref(data):])
                self.assertIn(b"/Private (unchanged)",data[len(source):])
            self.assertNotIn(b"/XRefStm",data[startxref(data):])
            with mu.open(stream=data,filetype="pdf") as out:
                self.assertEqual(out[page-1].rotation,90)
                self.assertEqual(out.metadata["title"],"Second save")
            report = self.validate(data)
            self.assertFalse(report["Recovered"])
            self.assertEqual(report["RevisionCount"],self.validate(source)["RevisionCount"]+1)
            if page==2:
                (self.out/"check.pdf").write_bytes(data)
                p = core.probe("inspect", self.out / 'check.pdf', timeout=60)
                self.assertIsNone(json.loads(p.stdout)["Linearization"])

    def test_encrypted_components_require_the_union_of_individual_permissions(self):
        permissions = mu.PDF_PERM_ASSEMBLE | mu.PDF_PERM_FORM
        edit = dict(Pages=[dict(Page=1,Rotation=90)],Fields={"given":["New text"]})
        for method in (mu.PDF_ENCRYPT_AES_128,mu.PDF_ENCRYPT_AES_256):
            private = encrypted(method,permissions,mixed(False))
            final = self.amend(private,edit,password="reader")
            self.assertNotIn(b"New text",final[len(private):])
            for change in (dict(Metadata={"Producer":"Secret"}),dict(Layers={"1":True}),
                           dict(Pages=[dict(Page=1,Rotation=90,CropBox=rect())])):
                self.amend(private,{**edit,**change},password="reader",fail=True)
            with mu.open(stream=final,filetype="pdf") as out:
                self.assertTrue(out.authenticate("reader"))
                self.assertEqual(out[0].rotation,90)
                self.assertEqual(next(out[0].widgets()).field_value,"New text")
            owner = self.amend(private,{**edit,"Layers":{"1":True},"Metadata":{"Producer":"Secret"}},password="owner")
            self.assertNotIn(b"Secret",owner[len(private):])
            a,b = self.read(private,"reader"),self.read(owner,"reader")
            self.assertEqual(a.trailer["/ID"][0].original_bytes,b.trailer["/ID"][0].original_bytes)
            self.assertEqual(b.metadata["/Producer"],"Secret")
            self.assertEqual(b.get_fields()["given"]["/V"],"New text")

    def test_portfolio_and_geometry_share_one_catalog_update(self):
        for modern in (False,True):
            data = bound(modern)
            saved = self.amend(data,dict(CollectionLayout="T",Metadata=dict(Creator="Example"),
                                          Pages=[dict(Page=1,Rotation=180)]))
            r = self.read(saved)
            self.assertEqual(r.root_object["/Collection"]["/View"],"/T")
            self.assertEqual(r.pages[0].rotation,180)
            self.assertEqual(r.xmp_metadata.xmp_creator_tool,"Example")
            self.assertEqual(r.get_object(6).get_data(),self.read(data).get_object(6).get_data())
            self.assertEqual(self.validate(saved)["RevisionCount"],2)

    def test_legacy_restrictions_and_incomplete_chains_are_enforced_for_combined_updates(self):
        data = base()
        self.amend(data.replace(b"%PDF-1.7",b"%PDF-1.2"),dict(Pages=[dict(Page=1,ArtBox=rect())]),fail=True)
        self.amend(data.replace(b"%PDF-1.7",b"%PDF-1.5"),dict(Pages=[dict(Page=1,UserUnit=2)]),fail=True)
        for raw in (data+b"trailing",update(data,trailer=b""),data.replace(b"/Size 5",b"/Size 7")):
            self.amend(raw,dict(Pages=[dict(Page=1,Rotation=90)],Metadata=dict(Creator="Unwritten")),fail=True)

    def test_removed_signature_never_restores_unrestricted_page_edits(self):
        import test_signature_changes as signing
        from test_timestamp_policy import OfflineTrust
        OfflineTrust.setUpClass()
        for modern in (False,True):
            source = signing.initial(OfflineTrust.author,3,modern=modern)
            hidden = signing.append(source,{1:signing.catalog(fields=b"7 0 R 8 0 R",permission=b"")})
            for raw in (source,hidden):
                self.amend(raw,dict(Pages=[dict(Page=1,Rotation=90)]),fail=True)
                self.amend(raw,dict(Metadata={"Creator":"Unwritten"}),fail=True)
                self.source.write_bytes(raw)
                target = self.out / "refused.pdf"
                p = subprocess.run([*core.CHECK,"rotate",self.source,target,"1","90"],capture_output=True,timeout=60)
                self.assertEqual(p.returncode,2)
                self.assertFalse(target.exists())
            self.amend(hidden,dict(Fields={"order.qty":["Second"]}),fail=True)

    def test_signed_field_save_cannot_carry_unrelated_document_changes(self):
        import test_signature_changes as signing
        from test_timestamp_policy import OfflineTrust
        OfflineTrust.setUpClass()
        for modern in (False,True):
            fields = dict(Fields={"order.qty":["new"]})
            for level in (1,2,3):
                data = signing.initial(OfflineTrust.author,level,modern=modern)
                self.amend(data,{**fields,"Metadata":{"Title":"Not allowed"}},fail=True)
                self.amend(data,{**fields,"Metadata":{"Producer":"Not allowed"}},fail=True)
                self.amend(data,{**fields,"Pages":[dict(Page=1,Rotation=90)]},fail=True)
                saved = self.amend(data,fields,fail=level==1)
                if level==1:
                    continue
                self.assertNotIn(b"/ModDate",saved[len(data):])
                self.assertNotIn(b"/Metadata",saved[len(data):])
                self.source.write_bytes(saved)
                p = subprocess.run([*core.CHECK,"changes",self.source],capture_output=True,timeout=60)
                self.assertEqual(p.returncode,0,p.stdout or p.stderr)
                result = json.loads(p.stdout)
                self.assertEqual(result["Status"],"Permitted",result)
                self.assertEqual([x["Kind"] for x in result["Changes"]],["Form.FillIn"])

    def test_literal_byte_range_in_a_stream_does_not_make_signed_history(self):
        for modern in (False,True):
            source = base(b"% /ByteRange [0 8 13 10] and /By#74eRange are plain comment text\nq Q",v20=modern)
            earlier = self.amend(source,dict(Pages=[dict(Page=1,Rotation=90)]))
            latest = self.amend(earlier,dict(Pages=[dict(Page=1,Rotation=180)],Metadata={"Creator":"Explicit"}))
            report = self.validate(latest)
            self.assertEqual(report["Outcome"],"NoViolationsDetected",report)
            self.assertEqual(self.read(latest).pages[0].rotation,180)
            self.assertEqual(report["RevisionCount"],3)

    def test_standalone_authentication_survives_more_than_one_combined_update(self):
        import test_pdf_mac as mac
        import test_note_revision as notes
        source = mac.case()[0]
        earlier = self.amend(source,dict(Pages=[dict(Page=1,Rotation=90)],Notes=[notes.note()]),password="reader")
        latest = self.amend(earlier,dict(Metadata={"Creator":"Explicit"},Notes=[notes.note(ReplyTo=0)]),password="reader")
        self.assertNotIn(b"Explicit",latest[len(earlier):])
        self.assertNotIn(b"First",latest[len(source):])
        self.source.write_bytes(latest)
        result = subprocess.run([*core.CHECK,"inspect",self.source],capture_output=True,timeout=60,
                                env=dict(os.environ,FREESLATE_PDF_PASSWORD="reader"))
        self.assertEqual(result.returncode,0,result.stderr)
        output = json.loads(result.stdout)
        self.assertEqual(output["DocumentIntegrity"]["RevisionsVerified"],3)
        self.assertEqual(output["DocumentIntegrity"]["Location"],"Standalone")
