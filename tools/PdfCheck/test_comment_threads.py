"""Reply graphs, grouping, popup rendering, state history and bounded extraction."""
import json
import os
import subprocess
import unittest
import zlib

from PIL import Image

import test_pdf as core
from test_annotation_validation import annot, document
from test_field_rich import BODY


def discussion():
    return document(annot(data=b"/IRT 6 0 R /Contents (First reply) /T (Ada)"),
                    annot(data=b"/T (Tim) /Subj (Idea) /Popup 7 0 R /Contents (Main) /CreationDate (D:20230101)"),
                    annot(b"Popup", b"/Parent 6 0 R", b"6 6 114 84"),
                    annot(data=b"/T (Lin) /IRT 5 0 R /State (Accepted) /StateModel (Review)"),
                    annot(b"Square", b"/IRT 6 0 R /RT /Group /Contents (Ignored) /T (Subordinate)", b"100 70 115 85"),
                    annot(data=b"/IRT 9 0 R /Contents (Reply to member)"),
                    annot(data=b"/T (Lin) /IRT 8 0 R /StateModel (Marked)"),
                    annot(b"Link", b"/Dest [3 0 R /Fit]"),
                    annot(data=b"/Contents (Separate)"))


class TestCommentThreads(unittest.TestCase):
    setUp = core.TestImport.setUp

    def comments(self, data, page="1"):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "comments", self.source, page], capture_output=True, timeout=30)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(self.source.read_bytes(), data)
        return json.loads(proc.stdout)

    def shown(self, data, *options):
        self.source.write_bytes(data)
        cmd = [*core.CHECK, "render", self.source, self.out, "72", "1", "--areas", "1", *map(str,options)]
        proc = subprocess.run(cmd, capture_output=True, timeout=30)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        with Image.open(self.out/"page-1.png") as im:
            self.rgb=im.convert("RGB")
        self.page=json.loads((self.out/"page-1.json").read_bytes())
        self.areas=json.loads(proc.stdout)["Areas"]

    def test_reverse_targets_groups_and_popups(self):
        first,last=self.comments(discussion())
        self.assertEqual((first["Root"],last["Root"],first["Page"]),(1,8,1))
        self.assertFalse(first["Broken"])
        items=first["Messages"]
        self.assertEqual([(i["Index"],i["ReplyTo"],i["Depth"]) for i in items],
                         [(1,None,0),(0,1,1),(3,0,2),(6,3,3),(5,4,1)])
        self.assertEqual(items[0]["GroupMembers"],[4])
        self.assertEqual((items[0]["PopupIndex"],items[0]["ObjectNumber"]),(2,6))
        self.assertEqual((items[0]["Author"],items[0]["Subject"],items[0]["Created"]),("Tim","Idea","D:20230101"))
        self.assertEqual((items[2]["State"],items[3]["State"]),("Accepted","Unmarked"))
        self.assertEqual(items[4]["Content"],"Reply to member")
        self.assertEqual(last["Messages"][0]["Content"],"Separate")

    def test_rich_string_and_deflated_stream(self):
        markup=BODY.replace("<p>A</p>","<p>First &#x26; next</p><p>B<br/>C</p>")
        stored=b"/Contents (fallback) /RC <feff"+markup.encode("utf-16be").hex().encode()+b">"
        data=document(annot(data=stored),annot(data=b"/IRT 5 0 R /RC 7 0 R"),more={
            7:core.stream(zlib.compress(markup.encode()),b"/Filter /FlateDecode")})
        items=self.comments(data)[0]["Messages"]
        self.assertEqual([i["Content"] for i in items],["First & next\rB\rC"]*2)
        fragment=document(annot(data=b"/RC (<p>One</p><p>Two</p>)"),modern=True)
        self.assertEqual(self.comments(fragment)[0]["Messages"][0]["Content"],"One\rTwo")

    def test_broken_target_cycles_and_missing_parent(self):
        data=document(annot(data=b"/IRT 6 0 R"), annot(data=b"/IRT 7 0 R"),
                      annot(data=b"/IRT 5 0 R"), annot(data=b"/IRT 9 0 R"),
                      annot(b"Popup"), annot(data=b"/IRT 10 0 R"))
        items=self.comments(data)
        self.assertEqual([i["Root"] for i in items],[0,3,5])
        self.assertTrue(all(i["Broken"] for i in items))
        self.assertEqual([i["Index"] for i in items[0]["Messages"]],[0,2,1])
        other=document(annot(data=b"/IRT 6 0 R"),more={6:annot()},second=b"6 0 R")
        self.assertTrue(self.comments(other)[0]["Broken"])
        self.assertFalse(self.comments(other,"2")[0]["Broken"])

    def test_long_reverse_chain_is_iterative(self):
        count=4096
        data=document(*(annot(data=b"/IRT %d 0 R"%(i+6)) for i in range(count-1)),annot())
        records=self.comments(data)[0]["Messages"]
        self.assertEqual(len(records),count)
        self.assertEqual((records[-1]["Depth"],records[-1]["Index"]),(count-1,0))

    def test_passive_rich_text_fallback(self):
        for rc in (b'<!DOCTYPE body [<!ENTITY x SYSTEM "file:///ignored">]><body>&x;</body>',
                   b'<body><script>1</script></body>',b'<body onclick="ignored">Data</body>',b'<body>'):
            item=annot(data=b"/Contents (original) /RC ("+rc+b")")
            self.assertEqual(self.comments(document(item))[0]["Messages"][0]["Content"],"original")

    def test_only_the_open_parent_shows_a_discussion(self):
        data=discussion()
        self.shown(data)
        self.assertNotIn("First",self.page["Text"])
        self.assertNotIn(0,[i["Index"] for i in self.areas])
        self.assertNotIn(3,[i["Index"] for i in self.areas])
        self.shown(data,"--note",1,1,"open")
        opened=self.rgb.tobytes()
        self.assertIn("Main",self.page["Text"])
        self.assertIn("Ada",self.page["Text"])
        self.assertIn("First",self.page["Text"])
        self.assertNotIn("Ignored",self.page["Text"])
        self.shown(data,"--note",1,4,"open")
        self.assertEqual(opened,self.rgb.tobytes())
        self.shown(data,"--note",1,3,"open","--note",1,1,"default")
        self.assertNotIn("First",self.page["Text"])
        self.assertNotEqual(opened,self.rgb.tobytes())

    def test_hidden_branch_not_drawn(self):
        data=document(annot(data=b"/Open true /Contents (Root)"),
                      annot(data=b"/F 2 /IRT 5 0 R /Contents (Hidden)"),
                      annot(data=b"/IRT 6 0 R /Contents (Child)"),
                      annot(data=b"/IRT 5 0 R /Contents (Visible)"),
                      annot(data=b"/IRT 5 0 R /F 32 /Contents (NoView)"))
        self.shown(data)
        self.assertEqual(self.page["Text"].splitlines(),["Root","Visible"])
        self.assertEqual([x["Content"] for x in self.comments(data)[0]["Messages"]],
                         ["Root","Hidden","Child","Visible","NoView"])

    def test_group_color_and_click_follow_primary(self):
        item=annot(b"Square", b"/IC [1 1 1] /C [0 0 1] /Contents (One) /BS << /W 4 >>",b"10 10 40 40")
        member=annot(b"Square",b"/IRT 5 0 R /RT /Group /C [1 0 0] /IC [1 1 1] /Contents (Two) /BS << /W 4 >>",b"70 10 100 40")
        data=document(item,member)
        self.shown(data)
        self.assertEqual(self.rgb.getpixel((72,65)),(0,0,255))
        self.shown(data,"--input","Press",1,1,"--input","Release",1,1)
        self.assertIn("One",self.page["Text"])
        self.assertNotIn("Two",self.page["Text"])

    def test_popup_entries_without_parent_and_explicit_override(self):
        for parent,expected in [(b"", "Own"),(b"/Parent 5 0 R","Primary")]:
            data=document(annot(data=b"/Contents (Primary) /Popup 6 0 R"),
                          annot(b"Popup",parent+b" /Open true /Contents (Own)",b"10 10 110 80"))
            self.shown(data)
            self.assertEqual(self.page["Text"],expected)
            self.shown(data,"--note",1,0,"closed")
            self.assertNotIn(expected,self.page["Text"])

    def test_plain_markup_extraction_requires_copy_permission(self):
        from test_access_rights import encrypted
        import pymupdf as mu
        for flag,role,allowed in ((mu.PDF_PERM_ANNOTATE,"reader",False),(mu.PDF_PERM_COPY,"reader",True),
                                  (mu.PDF_PERM_PRINT,"owner",True)):
            data=encrypted(mu.PDF_ENCRYPT_AES_256,flag,discussion())
            self.source.write_bytes(data)
            proc=subprocess.run([*core.CHECK,"comments",self.source,"1"],capture_output=True,timeout=30,
                                env=dict(os.environ,FREESLATE_PDF_PASSWORD=role))
            self.assertEqual(proc.returncode,0 if allowed else 1,proc.stderr)
            if allowed:
                self.assertEqual(json.loads(proc.stdout)[0]["Messages"][0]["Content"],"Main")
            else:
                self.assertNotIn(b"Main",proc.stdout+proc.stderr)
                self.assertNotIn(b"First reply",proc.stdout+proc.stderr)
            self.assertEqual(self.source.read_bytes(),data)

if __name__ == "__main__":
    unittest.main()
