"""Independent checks for compressed object production and all three stream entry types."""
import json
import re
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
import test_document as doc
import test_incremental_copy as updates
from test_access_rights import encrypted
from test_editions import example
from test_note_revision import note
from test_pdf_origin import stream_index
from test_raster_writing import page
from test_rotation_revision import startxref
from test_validation import base


class TestObjectWriting(unittest.TestCase):
    setUp=core.TestImport.setUp
    amend=updates.TestIncrementalCopy.amend
    validate=updates.TestIncrementalCopy.validate
    read=updates.TestIncrementalCopy.read
    inspect=doc.TestDocument.inspect

    def scan(self,count,modern):
        pages=[page(bytes([i%256])*4,2,2) for i in range(count)]
        target=self.out/f"scans-{count}-{int(modern)}.pdf"
        p=subprocess.run([*core.CHECK,"raster-pages",target,"--object-streams",*(["--pdf20"] if modern else [])],
                         input=json.dumps(pages).encode(),capture_output=True,timeout=60)
        self.assertEqual(p.returncode,0,p.stderr)
        return target.read_bytes()

    def checked(self,data,original=b"",password=""):
        report=self.validate(data,password)
        self.assertEqual(report["Outcome"],"NoViolationsDetected",report["Issues"][:4])
        reader=self.read(data,password)
        body=data[len(original):]
        position=startxref(data)
        self.assertGreaterEqual(position,len(original))
        self.assertNotIn(b"\nxref\n",body)
        self.assertNotIn(b"\ntrailer\n",body)
        current=int(data[position:].split(None,1)[0])
        xref=reader.get_object(current)
        self.assertEqual(xref["/Type"],"/XRef")
        self.assertEqual(xref["/W"],[1,4,2])
        size=xref["/Size"]
        self.assertEqual(size,current+1)
        fields=xref.get_data()
        ranges=xref.get("/Index",[0,size])
        ids=[n for start,count in zip(ranges[::2],ranges[1::2]) for n in range(start,start+count)]
        self.assertEqual(sorted(set(ids)),ids)
        self.assertEqual(len(fields),len(ids)*7)
        addresses={}
        for i,n in enumerate(ids):
            row=fields[i*7:i*7+7]
            kind,a,b=row[0],int.from_bytes(row[1:5],"big"),int.from_bytes(row[5:],"big")
            addresses[n]=kind,a,b
            if kind==1:
                self.assertGreaterEqual(a,len(original))
                self.assertTrue(data[a:].startswith(b"%d %d obj"%(n,b)))
            elif kind==2:
                self.assertEqual(reader.xref_objStm[n],(a,b))
                self.assertNotRegex(body,rb"(?m)^%d 0 obj\b"%n)
            else:
                self.assertEqual((n,kind,a,b),(0,0,0,65535))
        self.assertEqual(addresses[current],(1,position,0))
        members={n:(a,b) for n,(kind,a,b) in addresses.items() if kind==2}
        containers=sorted({a for a,_ in members.values()})
        previous=None
        seen={}
        for id in containers:
            obj=reader.get_object(id)
            self.assertEqual(obj["/Type"],"/ObjStm")
            self.assertEqual(obj["/Filter"],"/FlateDecode")
            self.assertEqual(addresses[id][0::2],(1,0))
            if previous is not None:
                self.assertEqual(obj.raw_get("/Extends").idnum,previous)
            else:self.assertNotIn("/Extends",obj)
            previous=id
            content=obj.get_data()
            count,first=obj["/N"],obj["/First"]
            self.assertTrue(0<count<=100)
            header=list(map(int,content[:first].split()))
            self.assertEqual(len(header),count*2)
            self.assertEqual(header[1],0)
            offsets=header[1::2]+[len(content)-first]
            self.assertEqual(sorted(set(offsets)),offsets)
            for i,n in enumerate(header[::2]):
                self.assertEqual(members[n],(id,i))
                self.assertNotIn(n,seen)
                raw=content[first+offsets[i]:first+offsets[i+1]]
                self.assertFalse(raw[0:1].isspace())
                self.assertFalse(raw.startswith(b"obj"))
                self.assertNotIn(b"endobj",raw)
                seen[n]=raw
        self.assertEqual(set(seen),set(members))
        return reader,seen,containers

    def test_initial_object_stream_directory_and_collections(self):
        for modern in (False,True):
            for count in (1,100,202):
                with self.subTest(modern=modern,count=count):
                    data=self.scan(count,modern)
                    reader,members,containers=self.checked(data)
                    self.assertEqual(len(members),count+1)
                    self.assertEqual(len(containers),1+count//100)
                    self.assertNotIn(reader.trailer.raw_get("/Root").idnum,members)
                    self.assertEqual(len(reader.pages),count)
                    with mu.open(stream=data,filetype="pdf") as out:
                        self.assertFalse(out.is_repaired)
                        self.assertEqual(out.page_count,count)
                        for i,p in enumerate(out):
                            self.assertEqual(p.get_pixmap(colorspace=mu.csGRAY).samples,bytes([i%256])*4)

    def test_append_compressed_notes_to_both_directory_representations(self):
        for source in (base(),base(v20=True),stream_index(),self.scan(1,True)):
            with self.subTest(length=len(source)):
                before=self.read(source)
                n=before.trailer["/Size"]
                data=self.amend(source,dict(CompressObjects=True,Notes=[note(),note("Second")]))
                reader,members,containers=self.checked(data,source)
                self.assertTrue(members)
                self.assertGreaterEqual(min(members),n)
                self.assertGreaterEqual(min(containers),n)
                refs=reader.pages[0]["/Annots"]
                self.assertEqual([x.get_object()["/Contents"] for x in refs],["First","Second"])
                self.assertTrue(all(x.idnum in members for x in refs))
                self.assertEqual(len(self.inspect(data)["Revisions"]),2)
                again=self.amend(data,dict(Pages=[dict(Page=1,Rotation=90)]))
                self.assertEqual(self.read(again).pages[0].rotation,90)
                self.assertEqual(self.validate(again)["Outcome"],"NoViolationsDetected")

    def test_object_stream_cipher_applied_once(self):
        for cipher in (mu.PDF_ENCRYPT_AES_128,mu.PDF_ENCRYPT_AES_256):
            data=encrypted(cipher,mu.PDF_PERM_ANNOTATE|mu.PDF_PERM_COPY,base())
            text="Sensitive preflight"
            saved=self.amend(data,dict(CompressObjects=True,Notes=[note(text)]),password="reader")
            reader,members,containers=self.checked(saved,data,"reader")
            ref=reader.pages[0]["/Annots"][0]
            self.assertIn(ref.idnum,members)
            self.assertEqual(ref.get_object()["/Contents"],text)
            self.assertNotIn(text.encode(),saved)
            self.assertNotIn(text.encode().hex().encode().upper(),saved)
            for id in containers:
                offset=reader.xref[0][id]
                raw=saved[offset:].split(b"stream\n",1)[1]
                self.assertNotEqual(raw[:16],reader.get_object(id)._data[:16])
            with mu.open(stream=saved,filetype="pdf") as out:
                self.assertTrue(out.authenticate("reader"))
                self.assertEqual(next(out[0].annots()).info["content"],text)

    def test_stream_storage_requires_version_15_and_new_objects(self):
        old=example(b"1.4")
        self.amend(old,dict(CompressObjects=True,Notes=[note()]),fail=True)
        self.assertEqual(self.amend(old,dict(CompressObjects=True)),old)
        data=self.amend(old,dict(TargetVersion="1.5",CompressObjects=True,Notes=[note()]))
        reader,members,containers=self.checked(data,old)
        self.assertTrue(members)
        self.assertEqual(reader.trailer["/Root"]["/Version"],"/1.5")
        self.assertNotIn(reader.trailer.raw_get("/Root").idnum,members)
