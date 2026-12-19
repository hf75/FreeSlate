"""12.5.6.2. Export IRT as parent name, including author filtering and groups."""
import unittest

import test_pdf as core
import test_fdf as fdf
from test_fdf_catalog import alternate
from test_field_events import forms,field


def source(modern,name=b"/NM (first)",child=b"/NM (reply)",relation=b"/R"):
    return forms([field("amount","2")],widgets=b"6 0 R 7 0 R 8 0 R",modern=modern,other={
        6:b"<< /Subtype /Text /T (Ada) /IRT 7 0 R /RT "+relation+b" /Contents (answer) "+child+b" /Rect [10 10 30 30] >>",
        7:b"<< /Subtype /Text /T (Guest) /Contents (main) "+name+b" /Rect [40 10 60 30] >>",
        8:b"<< /Subtype /Square /T (Guest) /NM (FreeSlate-1-1) /Rect [60 20 80 40] >>"})


class TestFdfReplies(unittest.TestCase):
    setUp=core.TestImport.setUp
    send=fdf.TestFdf.send
    read=fdf.TestFdf.read

    def test_text_replies_survive_filter(self):
        for modern in (False,True):
            for name,text in ((b"/NM (first)","first"),(b"/NM <feff674e002d00dc>","李-Ü")):
                data=source(modern,name)
                for flags,args,count in [(128,(),3),(128|1024,("--user","Ada"),1)]:
                    payload=self.send(data,flags,*args)
                    self.assertRegex(payload,rb"/IRT\s*[<(]")
                    rows=self.read(payload)["Annotations"]
                    self.assertEqual(len(rows),count)
                    self.assertEqual((rows[0]["ReplyTo"],rows[0]["ReplyType"]),(text,"R"))
                    if count==1:
                        self.assertNotIn(b"main",payload)
                    else:
                        self.assertEqual(rows[1]["Name"],text)

    def test_transient_parent_name(self):
        for modern in (False,True):
            data=source(modern,b"")
            value=self.send(data,128)
            self.assertNotRegex(value,rb"/IRT\s+\d+\s+\d+\s+R")
            reply,parent,other=self.read(value)["Annotations"]
            self.assertEqual(reply["ReplyTo"],parent["Name"])
            self.assertTrue(parent["Name"])
            self.assertNotEqual(parent["Name"],other["Name"])
            self.send(data,128|1024,"--user","Ada",error=b"existing NM")
            self.send(source(modern,b"/NM (reply)"),128,error=b"Duplicate annotation name")

    def test_group_export_keeps_primary_author(self):
        for modern in (False,True):
            data=source(modern,relation=b"/Group")
            only=self.read(self.send(data,128|1024,"--user","Ada"))
            self.assertEqual(only["Annotations"],[])
            result=self.send(data,128|1024,"--user","Guest")
            group,main,other=self.read(result)["Annotations"]
            self.assertEqual((group["ReplyTo"],group["ReplyType"]),(main["Name"],"Group"))
            self.assertNotIn(b"answer",result)
            self.assertEqual(main["Contents"],"main")

    def test_incoming_fdf_reply_types(self):
        for modern in (False,True):
            def packet(entry,ref):
                item=b"<< /Subtype /Text /Page 0 /Rect [0 0 1 1] "+entry+b" >>"
                return alternate(b"/Annots ["+item+b"]",[ref],modern=modern)
            [row]=self.read(packet(b"/IRT 2 0 R",b"(target)"))["Annotations"]
            self.assertEqual((row["ReplyTo"],row["ReplyType"]),("target","R"))
            self.read(packet(b"/IRT 2 0 R",b"<< /NM (target) >>"),b"IRT string")
            self.read(packet(b"/RT /Group",b"null"),b"reply type")
            self.read(packet(b"/IRT (target) /RT /Other",b"null"),b"reply type")
