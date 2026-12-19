"""Annex H.7, four incremental saves with real free and reused numbers."""
from io import BytesIO
import json
import os
import re
import struct
import subprocess
import unittest

import pymupdf as mu
import pypdf

import test_pdf as core
import test_document as doc
import test_incremental_copy as updates
import test_revisions as revisions
from test_note_revision import note
from test_validation import base
from test_rotation_revision import packed_page, startxref
from test_access_rights import encrypted


def change(slot,text=None,**extra):
    return dict(Page=1,Index=slot,Contents=text,Delete=text is None,**extra)


def rows(data):
    """Expand just the most recent section independently of either reader."""
    at = startxref(data)
    if data[at:at+5]==b"xref\n":
        i = at+5
        while data[i:i+7]!=b"trailer":
            j = data.index(b"\n",i)
            first,count = map(int,data[i:j].split())
            i = j+1
            for n in range(first,first+count):
                row = data[i:i+20]
                if not re.fullmatch(rb"\d{10} \d{5} [nf] \n",row):
                    raise ValueError("Malformed xref row")
                yield n,(int(row[17:18]==b"n"),int(row[:10]),int(row[11:16]))
                i += 20
    else:
        header,body = data[at:].split(b"\nstream\n",1)
        if b"/W [1 4 2]" not in header: raise ValueError("Unexpected xref widths")
        intervals = list(map(int,re.search(rb"/Index\s*\[([^\]]+)\]",header)[1].split()))
        size = int(re.search(rb"/Length\s+(\d+)",header)[1])
        if size!=sum(intervals[1::2])*7: raise ValueError("Mismatched xref length")
        i = 0
        for first,count in zip(intervals[::2],intervals[1::2],strict=True):
            for n in range(first,first+count):
                yield n,struct.unpack_from(">BIH",body,i)
                i += 7


def notes(data,password=""):
    reader = pypdf.PdfReader(BytesIO(data),strict=True)
    if reader.is_encrypted and not reader.decrypt(password):
        raise ValueError("Unexpected document credentials")
    return [(r.idnum,r.generation,r.get_object()) for r in reader.pages[0]["/Annots"]] if "/Annots" in reader.pages[0] else []


class TestAnnexUpdates(unittest.TestCase):
    setUp = core.TestImport.setUp
    history = revisions.TestRevisions.history
    validate = updates.TestIncrementalCopy.validate

    def amend(self,source,request,*,password="",fail=False):
        target = self.out / f"notes-{len(list(self.out.glob('notes-*.pdf')))}.pdf"
        self.source.write_bytes(source)
        path = self.out/"notes.json"
        path.write_text(json.dumps(request),encoding="utf-8")
        p = subprocess.run([*core.CHECK,"amend",self.source,target,path],capture_output=True,timeout=60,
                           env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(),source)
        self.assertEqual(p.returncode,2 if fail else 0,p.stderr[:200])
        if fail:
            self.assertFalse(target.exists())
            return
        saved = target.read_bytes()
        self.assertTrue(saved.startswith(source))
        self.assertEqual(saved[len(source):].count(b"startxref\n"),1)
        self.assertRegex(saved[startxref(saved):],rb"/Prev\s+%d\b"%startxref(source))
        listed = list(rows(saved))
        self.assertEqual(len(listed),len(dict(listed)))
        for number,(kind,offset,generation) in listed:
            if kind:
                self.assertGreaterEqual(offset,len(source))
                self.assertTrue(saved.startswith(b"%d %d obj\n"%(number,generation),offset),number)
        with mu.open(stream=saved,filetype="pdf") as out:
            if out.needs_pass: self.assertTrue(out.authenticate(password))
            self.assertFalse(out.is_repaired)
        return saved

    def sequence(self,source,modern=False,password=""):
        def save(data,**options):
            return self.amend(data,options,password=password)
        one = save(source,Notes=[note(f"Note {i}") for i in range(1,5)])
        records = notes(one,password)
        self.assertEqual(len(records),4)
        ids = [r[0] for r in records]
        a,b,c,d = ids
        self.assertEqual([r[2]["/Contents"] for r in records],["Note 1","Note 2","Note 3","Note 4"])
        two = save(one,NoteChanges=[change(2,"Third corrected",ExpectedName=records[2][2]["/NM"])])
        self.assertIn(c,dict(rows(two)))
        self.assertFalse({a,b,d}&dict(rows(two)).keys())
        corrected = notes(two,password)
        self.assertEqual([r[0] for r in corrected],ids)
        self.assertEqual(corrected[2][2]["/Contents"],"Third corrected")
        for key in ["/NM","/CreationDate","/T","/Name"]:
            self.assertEqual(corrected[2][2][key],records[2][2][key])
        three = save(two,NoteChanges=[change(1),change(0)])
        entries = dict(rows(three))
        self.assertEqual([entries[k] for k in [0,a,b]],[(0,a,65535),(0,b,1),(0,0,1)])
        self.assertEqual([r[0] for r in notes(three,password)],[c,d])
        meta = {"Titles":{"x-default":"Last stage"},"Creator":"Fixture"} if modern else None
        four = save(three,Notes=[note("New …"),note("New B"),note("New C")],Metadata=meta)
        final = notes(four,password)
        self.assertEqual([(i,g) for i,g,_ in final[:4]],[(c,0),(d,0),(a,1),(b,1)])
        self.assertGreater(final[4][0],d)
        self.assertEqual(final[4][1],0)
        self.assertEqual([r[2]["/Contents"] for r in final],["Third corrected","Note 4","New …","New B","New C"])
        entries = dict(rows(four))
        self.assertEqual(entries[0],(0,0,65535))
        self.assertEqual([entries[k][2] for k in (a,b)],[1,1])
        with mu.open(stream=four,filetype="pdf") as pdf:
            if pdf.needs_pass: self.assertTrue(pdf.authenticate(password))
            pg = pdf[0]
            self.assertEqual([x.info["content"] for x in pg.annots()],[item[2]["/Contents"] for item in final])
            if modern:
                self.assertIn("Last stage",pdf.get_xml_metadata())
        return [source,one,two,three,four]

    def test_table_four_stages_and_history(self):
        for modern in (False,True):
            versions = self.sequence(base(v20=modern),modern)
            history = self.history(versions[-1],"--validate")
            self.assertEqual([v["ByteLength"] for v in history["Revisions"]],list(map(len,versions)))
            self.assertEqual([v["RevisionCount"] for v in history["Validations"]],list(range(1,6)))
            for report in history["Validations"]:
                self.assertEqual(report["Outcome"],"NoViolationsDetected",report["Issues"][:3])

    def test_stream_four_stages_and_recycled_numbers(self):
        versions = self.sequence(packed_page())
        self.assertTrue(all(b"/Type /XRef" in v[startxref(v):] for v in versions))
        report = self.validate(versions[-1])
        self.assertEqual(report["RevisionCount"],5)
        self.assertEqual(report["Outcome"],"NoViolationsDetected",report["Issues"][:3])

    def test_password_change_delete_and_reuse(self):
        for method in (mu.PDF_ENCRYPT_AES_128,mu.PDF_ENCRYPT_AES_256):
            allowed = encrypted(method,mu.PDF_PERM_ANNOTATE,base())
            versions = self.sequence(allowed,password="reader")
            for version in versions:
                self.assertNotIn(b"Third corrected",version)
                self.assertNotIn(b"New B",version)
            report = self.validate(versions[-1],"owner")
            self.assertEqual(report["RevisionCount"],5)
            self.assertEqual(report["Outcome"],"NoViolationsDetected",report["Issues"][:3])
            restricted = encrypted(method,mu.PDF_PERM_MODIFY|mu.PDF_PERM_FORM,base())
            initial = self.amend(restricted,dict(Notes=[note()]),password="owner")
            for operation in (change(0,"Edited"),change(0)):
                self.amend(initial,dict(NoteChanges=[operation]),password="reader",fail=True)

    def test_locked_wrong_target_and_atomic_rejection(self):
        for flag,update,remove in [(64,False,False),(128,True,False),(512,False,True),(640,False,False)]:
            obj = (b"<< /Type /Annot /Subtype /Text /Rect [20 30 40 50] /NM (n) "
                   b"/Contents (before) /T (Ada) /F %d /Private (keep) >>"%flag)
            src = base(extra={3:doc.page(b"/Resources << >> /Annots [5 0 R]"),5:obj})
            data = self.amend(src,dict(NoteChanges=[change(0,"new")]),fail=not update)
            if update:
                self.assertEqual(notes(data)[0][2]["/Private"],"keep")
            self.amend(src,dict(NoteChanges=[change(0)]),fail=not remove)
        original = self.amend(base(),dict(Notes=[note(),note("Other")]))
        for changes in [[change(0),change(0,"x")],[change(-1)],[change(2)],
                        [change(0,"a\x00b")],[change(0,ExpectedName="wrong")],
                        [dict(Page=1,Index=0)],[dict(Page=1,Delete=True)],
                        [dict(Page=1,Index=0,Contents="text",Delete=True)]]:
            self.amend(original,dict(NoteChanges=changes,Notes=[note()]),fail=True)
        other = base(extra={3:doc.page(b"/Resources << >> /Annots [5 0 R]"),
                            5:b"<< /Type /Annot /Subtype /Square /Rect [0 0 10 10] >>"})
        self.amend(other,dict(NoteChanges=[change(0)]),fail=True)

    def test_dependent_replies_and_popups(self):
        first = self.amend(base(),dict(Notes=[note(),note("retained")]))
        self.amend(first,dict(NoteChanges=[change(0)],Notes=[note("reply",ReplyTo=0)]),fail=True)
        second = self.amend(first,dict(Notes=[note("reply",ReplyTo=0)]))
        self.amend(second,dict(NoteChanges=[change(0)]),fail=True)
        third = self.amend(second,dict(NoteChanges=[change(0),change(2)],Notes=[note("third")]))
        self.assertEqual([x["/Contents"] for _,_,x in notes(third)],["retained","third"])
        popup = base(extra={3:doc.page(b"/Resources << >> /Annots [5 0 R 6 0 R]"),
            5:b"<< /Subtype /Text /Rect [0 0 10 10] /Contents (Hi) /Popup 6 0 R >>",
            6:b"<< /Subtype /Popup /Rect [10 10 50 50] /Parent 5 0 R >>"})
        cleared = self.amend(popup,dict(NoteChanges=[change(0)]))
        self.assertEqual(notes(cleared),[])
        self.assertEqual(dict(rows(cleared))[5],(0,6,1))
        self.assertEqual(dict(rows(cleared))[6],(0,0,1))
        self.assertEqual(self.validate(cleared)["Outcome"],"NoViolationsDetected")

    def test_shared_array_preserved_and_no_accidental_retarget(self):
        # Deleting from one list must leave other references intact.
        src = base(extra={1:doc.catalog(b"/Other 6 0 R"),3:doc.page(b"/Resources << >> /Annots 6 0 R"),
                         5:b"<< /Type /Annot /Subtype /Text /Rect [5 10 30 45] /Contents (before) >>",
                         6:b"[5 0 R]"})
        data = self.amend(src,dict(NoteChanges=[change(0)]))
        self.assertEqual(notes(data),[])
        self.assertNotIn(5,dict(rows(data)))
        reader = pypdf.PdfReader(BytesIO(data),strict=True)
        self.assertEqual(reader.trailer["/Root"]["/Other"][0].get_object()["/Contents"],"before")

        # An original undefined reference with generation 1 must not
        # become live when slot 5 is freed, then a different note added.
        src = base(extra={1:doc.catalog(b"/Other 5 1 R"),3:doc.page(b"/Resources << >> /Annots [5 0 R]"),
                         5:b"<< /Subtype /Text /Rect [0 0 5 5] /Contents (first) >>"})
        data = self.amend(src,dict(NoteChanges=[change(0)]))
        self.assertEqual(dict(rows(data))[5],(0,0,1))
        final = self.amend(data,dict(Notes=[note("new")]))
        self.assertNotIn(5,dict(rows(final)))
        self.assertNotEqual(notes(final)[0][0],5)

    def test_retirement_and_stable_original_indices(self):
        src = base(extra={3:doc.page(b"/Resources << >> /Annots [5 65534 R]"),
                         5:b"<< /Subtype /Text /Rect [0 0 5 5] /Contents (old) >>"})
        src = (src.replace(b"5 0 obj",b"5 65534 obj")
               .replace(b"00000 n \ntrailer",b"65534 n \ntrailer"))
        src = re.sub(rb"startxref\n\d+",b"startxref\n%d"%(startxref(src)+4),src)
        deleted = self.amend(src,dict(NoteChanges=[change(0)]))
        self.assertEqual(dict(rows(deleted))[5],(0,0,65535))
        new = self.amend(deleted,dict(Notes=[note()]))
        self.assertNotIn(5,dict(rows(new)))
        self.assertEqual(self.validate(new)["Outcome"],"NoViolationsDetected")

        src = self.amend(base(),dict(Notes=[note("left"),note("middle"),note("right")]))
        saved = self.amend(src,dict(Notes=[note("new")],NoteChanges=[change(0),change(2,"keep")]))
        self.assertEqual([x["/Contents"] for _,_,x in notes(saved)],["middle","keep","new"])

    def test_signed_changes_require_annotation_permission(self):
        from test_timestamp_policy import OfflineTrust
        import test_signature_changes as signing
        OfflineTrust.setUpClass()
        ann = b"<< /Type /Annot /Subtype /Text /Rect [20 30 40 50] /NM (n) /Contents (before) /T (Ada) >>"
        objects = {3:doc.page(b"/Resources << >> /Annots [10 0 R]"),10:ann}
        for modern in (False,True):
            for level in (1,2,3):
                src = signing.initial(OfflineTrust.author,level,modern=modern,objects=objects)
                for command,want in [(change(0,"revision"),"Annots.Modify"),(change(0),"Annots.Delete")]:
                    data = self.amend(src,dict(NoteChanges=[command]),fail=level!=3)
                    if data is None: continue
                    self.assertNotIn(b"/ModDate",data[len(src):])
                    self.source.write_bytes(data)
                    p = subprocess.run([*core.CHECK,"changes",self.source],capture_output=True,timeout=60)
                    self.assertEqual(p.returncode,0,p.stderr or p.stdout[:300])
                    changes = json.loads(p.stdout)
                    self.assertEqual(changes["Status"],"Permitted",changes)
                    self.assertEqual([x["Kind"] for x in changes["Changes"]],[want])
