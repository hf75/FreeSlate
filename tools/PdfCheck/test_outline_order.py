"""ISO 32000 12.3.2 and 12.3.3. Inspect the graph before and after projection."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_navigation_copy as copies
import test_navigation_validation as nav


def chain(count,modern,closed=-1):
    top = closed+1 if closed >= 0 else count
    objects={5:b"<< /Type /Outlines /First 6 0 R /Last 6 0 R /Count %d >>"%top}
    for depth in range(count):
        obj = depth+6
        visible = count-depth-1
        if depth == closed:
            visible = -visible
        elif depth < closed:
            visible = closed-depth
        child = (b"/First %d 0 R /Last %d 0 R /Count %d"%(obj+1,obj+1,visible)
                 if depth+1<count else b"/Dest [3 0 R /XYZ null 14 0]")
        objects[obj]=b"<< /Parent %d 0 R /Title (H%d) "%(obj-1,depth)+child+b" >>"
    return nav.pdf(b"/Outlines 5 0 R",extra=objects,v20=modern)


class TestOutlineOrder(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate
    export = copies.TestNavigationCopy.export

    def test_deep_outline_read_audit_rewrite(self):
        n = 2049
        for modern in (False,True):
            source=chain(n,modern)
            with self.subTest(modern=modern):
                entries=self.inspect(source)["Bookmarks"]
                self.assertEqual(len(entries),n)
                self.assertEqual([x["Level"] for x in entries],list(range(n)))
                self.assertEqual([x["ParentIndex"] for x in entries],[None]+list(range(n-1)))
                self.assertEqual(entries[-1]["Page"],1)
                self.assertTrue(all(x["InitiallyVisible"] for x in entries))
                self.validate(source)
                read=self.export(source,modern=modern)
                owner=read.root_object["/Outlines"]
                for i in range(n):
                    self.assertEqual(owner["/Count"],n-i)
                    self.assertEqual(owner.raw_get("/Last"),owner.raw_get("/First"))
                    entry=owner["/First"]
                    self.assertEqual(entry.raw_get("/Parent"),owner.indirect_reference)
                    self.assertEqual(entry["/Title"],f"H{i}")
                    owner=entry
                self.assertNotIn("/Count",owner)
                self.assertEqual(copies.resolved(read,owner["/Dest"]),[1,"XYZ",None,14,0])

    def test_closed_heading_keeps_open_descendants(self):
        for modern in (False,True):
            for depth in (0,1,7):
                source=chain(16,modern,depth)
                with self.subTest(modern=modern,depth=depth):
                    self.validate(source)
                    entries=self.inspect(source)["Bookmarks"]
                    self.assertEqual([i for i,x in enumerate(entries) if x["InitiallyVisible"]], list(range(depth+1)))
                    self.assertTrue(entries[depth+1]["InitiallyOpen"])
                    read=self.export(source,modern=modern)
                    node=read.root_object["/Outlines"]
                    self.assertEqual(node["/Count"],depth+1)
                    for i in range(depth+1):
                        node=node["/First"]
                    self.assertEqual(node["/Count"],depth-15)
                    self.assertEqual(node["/First"]["/Count"],14-depth)

    def test_outline_endpoints_and_absent_indirect_keys(self):
        for modern in (False,True):
            def make(first=b"",last=b"",root=b"",child=b""):
                return nav.pdf(b"/Outlines 5 0 R",extra={
                    5:b"<< /First 6 0 R /Last 7 0 R "+root+b" >>",
                    6:b"<< /Title (first) /Parent 5 0 R /Next 7 0 R /Dest [3 0 R /Fit] "+first+b" >>",
                    7:b"<< /Title (last) /Parent 5 0 R /Prev 6 0 R /First 8 0 R /Last 8 0 R /Count -1 "+last+b" >>",
                    8:b"<< /Parent 7 0 R /Title (child) "+child+b" >>",9:b"null"},v20=modern)
            self.validate(make(first=b"/A 9 0 R /Prev 9 0 R /First 9 0 R /Last 9 0 R",
                               last=b"/SE 9 0 R /Next 9 0 R",child=b"/Dest 9 0 R",root=b"/Count 9 0 R"))
            self.validate(make(first=b"/Prev 7 0 R"),"OutlineSibling")
            self.validate(make(last=b"/Next 6 0 R"),"OutlineSibling","OutlineCycle")
            self.validate(make(child=b"/Next 6 0 R"),"OutlineSibling","OutlineCycle")
            self.validate(make(root=b"/Count 2"),"OutlineCount")
            self.validate(make(first=b"/Count 1"),"OutlineCount")
