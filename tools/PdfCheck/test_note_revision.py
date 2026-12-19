"""Write passive notes into existing PDFs, including signed and encrypted revisions."""
import json
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
import test_document as doc
import test_incremental_copy as updates
import test_comment_threads as discussions
from test_access_rights import encrypted
from test_validation import base


def note(text="First",author="Ada",**kw):
    return dict(Page=1,Rectangle=updates.rect(20,30,40,50),Author=author,Contents=text,**kw)


class TestNoteRevision(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = updates.TestIncrementalCopy.amend
    read = updates.TestIncrementalCopy.read
    validate = updates.TestIncrementalCopy.validate
    comments = discussions.TestCommentThreads.comments

    def records(self,data,password=""):
        page = self.read(data,password).pages[0]
        return [r.get_object() for r in page["/Annots"]]

    def test_save_annotations_with_vector_appearance_and_original_page_owner(self):
        for modern in (False,True):
            source = base(b"q Q",v20=modern)
            edit = [note("Öffnen\r\nZwei\nDrei 🐢",author="李",Subject="Größe"),
                    note("A (B) ©")]
            data = self.amend(source,dict(Notes=edit))
            a,b = self.records(data)
            self.assertEqual(a["/Contents"],"Öffnen\rZwei\rDrei 🐢")
            self.assertEqual((a["/T"],a["/Subj"]),("李","Größe"))
            self.assertEqual(a["/M"],a["/CreationDate"])
            self.assertEqual((a["/P"].indirect_reference.idnum,int(a["/F"])),(3,24))
            self.assertNotEqual(a["/NM"],b["/NM"])
            self.assertEqual(a["/AP"].raw_get("/N"),b["/AP"].raw_get("/N"))
            for entry in [a,b]:
                self.assertEqual(entry["/Subtype"],"/Text")
                self.assertNotIn("/A",entry)
                self.assertNotIn("/AA",entry)
                self.assertEqual(entry["/AP"]["/N"]["/Subtype"],"/Form")
                self.assertEqual(entry["/AP"]["/N"]["/BBox"],[0,0,20,20])
            with mu.open(stream=data,filetype="pdf") as out:
                pg = out[0]
                anns = list(pg.annots())
                self.assertEqual(len(anns),2)
                self.assertEqual(anns[0].info["title"],"李")
                self.assertEqual(anns[0].info["subject"],"Größe")
                color = pg.get_pixmap().pixel(31,49)
                self.assertGreater(color[0]-color[2],100,color)
                self.assertEqual(pg.get_pixmap(annots=False).pixel(31,49),(255,255,255))
            report = self.validate(data)
            self.assertEqual(report["Outcome"],"NoViolationsDetected",report)

    def test_follow_each_review_history_across_distinct_saves(self):
        for modern in (False,True):
            source = self.amend(base(v20=modern),dict(Notes=[note()]))
            def state(label,person="Ada"):
                return note("",author=person,ReplyTo=0,State=label)
            saved = self.amend(source,dict(Notes=[note("Reply",ReplyTo=0),state("Marked"),
                                                 state("Accepted"),state("Rejected","Nils"),state("Completed")]))
            final = self.amend(saved,dict(Notes=[state("Unmarked"),state("Cancelled","Nils"),state("None"),
                                                 note("Nested",ReplyTo=1)]))
            read = self.records(final)
            self.assertEqual(len(set(d["/NM"] for d in read)),10)
            parent = [0,0,0,0,3,2,4,5,1]
            for i,expected in enumerate(parent,1):
                self.assertEqual(read[i].raw_get("/IRT"),read[expected].indirect_reference)
                self.assertEqual(read[i]["/RT"],"/R")
            thread, = self.comments(final)
            self.assertFalse(thread["Broken"])
            rows = sorted(thread["Messages"],key=lambda x:x["Index"])
            self.assertEqual([r["ReplyTo"] for r in rows],[None]+parent)
            self.assertEqual([r["StateModel"] for r in rows],["","","Marked","Review","Review","Review",
                                                               "Marked","Review","Review",""])
            report = self.validate(final)
            self.assertEqual(report["Outcome"],"NoViolationsDetected",report)

    def test_authenticated_notes_respect_docmdp_and_removed_signatures(self):
        from test_timestamp_policy import OfflineTrust
        import test_signature_changes as signing
        OfflineTrust.setUpClass()
        for modern in (False,True):
            for level in (1,2,3):
                source = signing.initial(OfflineTrust.author,level,modern=modern)
                data = self.amend(source,dict(Notes=[note()]),fail=level!=3)
                if data:
                    data = self.amend(data,dict(Notes=[note(ReplyTo=0)],Fields={"order.qty":["New"]}))
                    self.assertNotIn(b"/ModDate",data[len(source):])
                    self.source.write_bytes(data)
                    p = subprocess.run([*core.CHECK,"changes",self.source],capture_output=True,timeout=60)
                    self.assertEqual(p.returncode,0,p.stdout or p.stderr)
                    result = json.loads(p.stdout)
                    self.assertEqual(result["Status"],"Permitted",result)
                    self.assertEqual(sorted(x["Kind"] for x in result["Changes"]),
                                     ["Annots.Create","Annots.Create","Form.FillIn"])
                    self.amend(data,dict(Notes=[note()],Metadata={"Creator":"Other"}),fail=True)
                hidden = signing.append(source,{1:signing.catalog(fields=b"7 0 R 8 0 R",permission=b"")})
                self.amend(hidden,dict(Notes=[note()]),fail=True)

    def test_encrypted_new_notes_use_annotation_permission_and_object_keys(self):
        for method in (mu.PDF_ENCRYPT_AES_128,mu.PDF_ENCRYPT_AES_256):
            allowed = encrypted(method,mu.PDF_PERM_ANNOTATE,base())
            denied = encrypted(method,mu.PDF_PERM_MODIFY|mu.PDF_PERM_FORM,base())
            edit = dict(Notes=[note("Sensitive subject",author="Confidential user")])
            self.amend(denied,edit,password="reader",fail=True)
            self.amend(allowed,{**edit,"Metadata":{"Producer":"Other"}},password="reader",fail=True)
            saved = self.amend(allowed,edit,password="reader")
            self.assertNotIn(b"Sensitive subject",saved)
            self.assertNotIn(b"Confidential user",saved)
            self.assertNotIn(b"1 .89 .32 rg",saved)
            item, = self.records(saved,"reader")
            self.assertEqual(item["/Contents"],"Sensitive subject")
            self.assertIn(b"1 .89 .32 rg",item["/AP"]["/N"].get_data())
            with mu.open(stream=saved,filetype="pdf") as out:
                self.assertTrue(out.authenticate("reader"))
                page = out[0]
                self.assertEqual(page.first_annot.info["content"],"Sensitive subject")
            self.assertEqual(self.validate(saved,"reader")["Outcome"],"NoViolationsDetected")

    def test_bad_reply_or_inconsistent_owner_rejects_complete_operation(self):
        original = discussions.discussion()
        # Slot 4 belongs to the group headed by object 6. The saved
        # reply must address the primary annotation of that group.
        saved = self.amend(original,dict(Notes=[note(),note(ReplyTo=4)]))
        self.assertEqual(self.records(saved)[-1].raw_get("/IRT").idnum,6)
        for index in (-1,2,7,9):
            self.amend(original,dict(Notes=[note(),note(ReplyTo=index)]),fail=True)
        for edit in (note(""),note(author=" "),note(author="a\nb"),note("bad\x00comment"),
                     note("雪"*16383),note(ReplyTo=1,State="Accept"),note(State="Completed"),
                     note(ReplyTo=3,State="Accepted"),{**note(),"Page":2},
                     {**note(),"Rectangle":updates.rect(1,1,1,2)}):
            self.amend(original,dict(Notes=[edit],Pages=[dict(Page=1,Rotation=90)]),fail=True)
        for extra in (b"/P 1 0 R",b"/IRT 5 0 R"):
            source = base(extra={3:doc.page(b"/Annots [5 0 R]"),5:discussions.annot(data=extra)})
            self.amend(source,dict(Notes=[note(ReplyTo=0)]),fail=True)
        pages = core.PAGES.replace(b"[3 0 R] /Count 1",b"[3 0 R 6 0 R] /Count 2")
        page = doc.page(b"/Annots 7 0 R")
        shared = base(extra={2:pages,3:page,5:discussions.annot(),6:page,7:b"[5 0 R]"})
        self.amend(shared,dict(Notes=[note(ReplyTo=0)]),fail=True)

    def test_indirect_list_is_replaced_only_on_the_edited_leaf(self):
        pages = core.PAGES.replace(b"[3 0 R] /Count 1",b"[3 0 R 5 0 R] /Count 2")
        page = doc.page(b"/Annots 6 0 R /Resources << >>")
        source = base(extra={2:pages,3:page,5:page,6:b"[]"})
        data = self.amend(source,dict(Notes=[note()],Pages=[dict(Page=1,Rotation=90)]))
        first,last = self.read(data).pages
        self.assertEqual(len(first["/Annots"]),1)
        self.assertEqual(first["/Rotate"],90)
        self.assertEqual(last["/Annots"],[])
        self.assertEqual(last.raw_get("/Annots").idnum,6)
        self.assertEqual(self.validate(data)["Outcome"],"NoViolationsDetected")

    def test_decline_notes_when_the_page_requires_other_updates(self):
        for source in (base(extra={1:doc.catalog(b"/MarkInfo << /Marked true >>")}),
                       base().replace(b"%PDF-1.7",b"%PDF-1.4"),
                       base(extra={3:doc.page(b"/Annots [5 0 R]"),5:discussions.annot(b"TrapNet")}),
                       base(extra={3:doc.page(b"/Annots true")})):
            self.amend(source,dict(Notes=[note()]),fail=True)

    def test_promote_a_direct_reply_target_only_once_and_keep_typed_siblings(self):
        for modern in (False,True):
            link = discussions.annot(b"Link",b"/Dest [3 0 R /Fit] /Border [0 0 0]")
            target = discussions.annot(data=b"/Contents (Prior) /T (Ada) /Private (unchanged) /AP << /N 5 0 R >>")
            brush = core.stream(b"0 1 0 rg 0 0 1 1 re f",b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>")
            source = base(extra={3:doc.page(b"/Resources << >> /Annots ["+link+target+b"]"),5:brush},v20=modern)
            edit = [note("One",ReplyTo=1),note("Two",ReplyTo=1),note("",ReplyTo=1,State="Accepted")]
            final = self.amend(source,dict(Notes=edit))
            page = self.read(final).pages[0]
            kept,first,*replies = page["/Annots"]
            self.assertEqual(kept["/Subtype"],"/Link")
            self.assertEqual(kept["/Dest"][0].idnum,3)
            self.assertEqual(first.get_object()["/Private"],"unchanged")
            self.assertEqual(first.get_object()["/AP"].raw_get("/N").idnum,5)
            self.assertTrue(all(x.get_object().raw_get("/IRT")==first for x in replies))
            self.assertEqual(len(self.comments(final)[0]["Messages"]),4)
            self.assertEqual(self.validate(final)["Outcome"],"NoViolationsDetected")

    def test_unknown_reference_does_not_discard_a_prior_annotation_list(self):
        for raw in (b"99 0 R",b"[99 0 R]",b"[<< /Subtype /Square /NM 35 >>]"):
            source = base(extra={3:doc.page(b"/Annots "+raw)})
            self.amend(source,dict(Notes=[note()]),fail=True)
