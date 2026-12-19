"""Annex G.7. Exercise changed and unaffected hints without trusting a stale tree."""
import json
import re
import struct
import subprocess
import unittest

from PIL import Image
import pymupdf

import test_pdf as core
import test_linear_writing as writing
import test_rotation_revision as rotation
from test_linear_directories import split
from test_linear_auxiliary_graph import package
from test_annex_interoperation import packed_shared
from test_linear_layout import layout, obj
from test_revisions import update


def appended(base, number=10, value=None, **options):
    return update(base, item=number, value=value, size=12, trailer=b"/Root 8 0 R", **options)


def binary_update(base):
    # The base has objects 1..10. Add xref stream 11 and replace program 9.
    front=int(base.rsplit(b"startxref",1)[1].split()[0])
    body=base+obj(9,core.stream(b"0 0 1 rg 0 0 120 90 re f"))
    directory=len(body)
    rows=b"".join(struct.pack(">BIH",1,pos,0) for pos in (len(base),directory))
    fields=(b"/Type /XRef /Size 12 /Root 7 0 R /W [1 4 2] /Index [9 1 11 1] /Prev %d"%front)
    return body+obj(11,core.stream(rows,fields))+b"startxref\n%d\n%%%%EOF\n"%directory


class TestLinearUpdates(unittest.TestCase):
    setUp=core.TestImport.setUp
    write=writing.TestLinearWriting.write
    rotate=rotation.TestRotationRevision.rotate

    def revised(self,data,pages="2",*,offset=0,status=0):
        self.source.write_bytes(b" "*offset+data)
        out=self.out/str(len(list(self.out.glob("*"))))
        result=subprocess.run([*core.CHECK,"revised-session",self.source,out,pages,f"--offset={offset}"],
                              capture_output=True,timeout=60)
        self.assertEqual(result.returncode,status,result.stderr or result.stdout[:100])
        self.assertEqual(self.source.read_bytes(),b" "*offset+data)
        if status:
            self.assertFalse(out.exists())
            return
        r=json.loads(result.stdout)
        self.assertEqual(r["BytesRead"],sum(x["Length"] for x in r["Reads"]))
        self.assertEqual(len(r["Reads"]),r["RangeRequests"])
        n=r["OriginalHeader"]["FileLength"]
        self.assertIn({"Offset":n,"Length":len(data)-n},r["Reads"])
        self.assertEqual(r["Update"]["AppendedLength"],len(data)-n)
        with pymupdf.open(stream=data,filetype="pdf") as control:
            self.assertFalse(control.is_repaired)
            self.assertEqual(r["PageCount"],len(control))
            for i,record in enumerate(r["pages"]):
                with Image.open(out/f"step-{i}.png") as im:
                    want=control[record["number"]-1].get_pixmap().samples
                    self.assertTrue(im.convert("RGB").tobytes()==want,(i,im.size))
        return r

    def test_linearized_update_after_generated_rotation(self):
        for modern in (False,True):
            base=self.write(core.pdf(),*(["--pdf20"] if modern else []))
            data=self.rotate(base,1,90)
            r=self.revised(data,"1")
            self.assertEqual(r["OriginalHeader"]["FileLength"],len(base))
            self.assertTrue(r["Update"]["FirstPageAffected"])
            self.assertFalse(r["Update"]["PageOrderChanged"])
            self.assertEqual(r["Update"]["Revisions"],1)
            self.assertGreater(r["pages"][0]["Height"],r["pages"][0]["Width"])

    def test_linearized_update_redirects_only_changed_groups(self):
        for modern in (False,True):
            base=layout(modern=modern,large=True)
            data=appended(base)
            r=self.revised(data,"2,1,2",offset=9)
            self.assertEqual(r["Update"]["ChangedObjects"],[10])
            self.assertEqual(r["Update"]["ChangedHintPages"],[2])
            self.assertTrue(r["Update"]["FirstPageAffected"])
            self.assertFalse(r["Update"]["PageOrderChanged"])
            self.assertEqual(r["Update"]["Revisions"],1)
            self.assertLess(r["BytesRead"],len(base)-60000)
            self.assertEqual(r["pages"][1]["BytesRead"],r["pages"][2]["BytesRead"])
            # Changing form 5 affects both pages that share it. The new
            # program contains a misleading footer inside the stream.
            form=core.stream(b"1 0 1 rg 0 0 120 90 re f\n% startxref\n% 0\n%%EOF",
                             b"/Subtype /Form /BBox [0 0 120 90] /Resources << >>")
            r=self.revised(appended(base,5,form),"1,2,3")
            self.assertEqual(r["Update"]["ChangedHintPages"],[1,3])
            self.assertFalse(r["Update"]["FirstPageAffected"])
            self.assertLess(r["pages"][1]["BytesRead"],len(base)+r["Update"]["AppendedLength"]-60000)

    def test_linearized_update_rebuilds_tree_and_merges_latest_first(self):
        for modern in (False,True):
            base=layout(modern=modern,large=True)
            first=appended(base)
            newest=appended(first,value=core.stream(b"0 0 1 rg 0 0 120 90 re f"))
            tree=b"<< /Type /Pages /Count 2 /Kids [9 0 R 1 0 R] >>"
            r=self.revised(appended(newest,6,tree),"1,2")
            self.assertEqual(r["Update"]["Revisions"],3)
            self.assertEqual(r["Update"]["ChangedObjects"],[6,10])
            self.assertTrue(r["Update"]["PageOrderChanged"])
            self.assertEqual(r["PageCount"],2)
            self.assertLess(r["BytesRead"],len(base)-60000)
            r=self.revised(appended(base,6,tree),"1,2")
            self.assertEqual(r["Update"]["ChangedHintPages"],[])
            self.assertTrue(r["Update"]["PageOrderChanged"])

    def test_linearized_update_reads_binary_directories(self):
        for modern in (False,True):
            r=self.revised(binary_update(split(modern)),"1,2")
            self.assertEqual(r["Update"]["ChangedObjects"],[9,11])
            self.assertEqual(r["Update"]["ChangedHintPages"],[1])
            self.assertTrue(r["Update"]["FirstPageAffected"])

    def test_linearized_update_replaced_container_and_loose_member(self):
        for modern in (False,True):
            base=packed_shared(modern)
            data=b"<< /ColorSpace << /C /DeviceRGB >> /ProcSet [/PDF] >>"
            container=core.stream(b"8 0 "+data,b"/Type /ObjStm /N 1 /First 4")
            for number,value,expected in ((5,container,[5,8]),(8,data,[8])):
                current=update(base,item=number,value=value,size=15,trailer=b"/Root 11 0 R")
                change=self.revised(current,"1,2,3")["Update"]
                self.assertEqual(change["ChangedObjects"],expected)
                self.assertEqual(change["ChangedHintPages"],[2,3])
                self.assertFalse(change["FirstPageAffected"])

    def test_linearized_update_free_entry_hides_earlier_program(self):
        base=layout(large=True)
        front=int(base.rsplit(b"startxref",1)[1].split()[0])
        body=base+(b"xref\n0 1\n0000000010 65535 f \n10 1\n0000000000 00001 f \n"
                   b"trailer\n<< /Size 12 /Root 8 0 R /Prev %d >>\nstartxref\n%d\n%%%%EOF\n"%(front,len(base)))
        r=self.revised(body)
        self.assertEqual(r["Update"]["ChangedObjects"],[10])
        self.assertTrue(r["Update"]["FirstPageAffected"])

    def test_linearized_update_reports_changed_auxiliary_targets(self):
        for shared in (False,True):
            base=package(True,shared=shared)
            def revise(data,item):
                value=base.split(b"\n%d 0 obj\n"%item,1)[1].split(b"\nendobj",1)[0]
                return update(data,item=item,value=value,size=19,trailer=b"/Root 15 0 R")
            # Move only the second thumbnail and one filter parameter into
            # the update. The shared palette remains at its old address.
            current=revise(revise(base,9 if shared else 5),6 if shared else 12)
            summary=self.revised(current,"1,2")["Update"]
            self.assertEqual(summary["ChangedThumbnailPages"],[2])
            self.assertEqual(summary["ChangedEmbeddedFiles"],[3 if shared else 9])
            self.assertEqual(summary["ChangedDocumentGroups"],[])
            self.assertFalse(summary["ChangedHintPages"])
            self.assertFalse(summary["HintStreamsChanged"])
            # Moving the palette hits the shared T group of both thumbnails.
            current=revise(revise(current,11 if shared else 7),18)
            summary=self.revised(current,"1,2")["Update"]
            self.assertEqual(summary["ChangedThumbnailPages"],[1,2])
            self.assertEqual(summary["ChangedDocumentGroups"],["T"])
            self.assertTrue(summary["HintStreamsChanged"])

    def test_linearized_update_declines_ambiguous_chains(self):
        base=layout()
        data=appended(base)
        wrong=base+re.sub(rb"/Prev \d+",b"/Prev 0",data[len(base):])
        missing=base+data[len(base):].replace(b"/Root",b"/Rooo")
        bad_size=base+data[len(base):].replace(b"/Size 12",b"/Size 10")
        for invalid in (base,base[:-1],data[:-9],data+b"junk",wrong,missing,bad_size,
                        appended(base,hybrid=True),appended(wrong),
                        update(base,10,size=12,trailer=b"/Root 8 0 R /Encrypt 5 0 R"),
                        update(base,10,size=12,trailer=b"/Root 8 0 R /AuthCode << >>")):
            self.revised(invalid,status=3)
