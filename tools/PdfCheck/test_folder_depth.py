"""12.3.5.2. Deep collection hierarchies, indirect nulls, and stable member binding."""
import io
import unittest

import pypdf
import test_collection as col
import test_document as doc
import test_pdf as core
import test_validation as checks


def nested(n,with_null=False,initial=True):
    key=b"(<%d>file.txt)"%(n-1)
    parts={1:doc.catalog(b"/Names << /EmbeddedFiles << /Names [" + key + b" 5 0 R] >> >> "
        b"/Collection << /Type /Collection /View /C /Navigator 7 0 R /Folders 9 0 R "+(b"/D "+key if initial else b"")+b" >>"),
        3:doc.page(b"/Resources << >>"),5:col.spec(b"file.txt",6),6:col.attachment(b"abc"),
        7:b"<< /Type /Navigator /Layout /Tree >>",8:b"null"}
    for i in range(n):
        node = b"/Type /Folder /ID %d /Name (group-%d) "%(i,i)
        node += b"/Parent %d 0 R "%(i+8) if i else b"/Free [%d %d] "%(n,n+2)
        if i+1 < n:
            node += b"/Child %d 0 R "%(i+10)
        if with_null:
            node+=b"/Next 8 0 R "
            if i==0: node+=b"/Parent 8 0 R "
            if i==n-1: node+=b"/Child 8 0 R "
        parts[i+9]=b"<< "+node+b">>"
    return col.version2(parts)


class TestFolderDepth(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate
    execute = col.TestCollection.execute

    def test_collection_tree_beyond_recursion_depth(self):
        n = 1229
        source = nested(n)
        self.validate(source)
        before=self.inspect(source)["Collection"]
        self.assertEqual(len(before["Folders"]),n)
        self.assertEqual(before["Items"][0]["FolderId"],n-1)
        op=col.action
        listing,error,new=self.execute(source, op("go"),op("list",recursive=True),
            op("move-folder",id=2,parent=n-1,catch=True),op("folder",name="Extra",parent=n-1),
            op("move",id=0,parent=n),op("move-folder",id=2,parent=0),save=True)
        self.assertEqual(len(listing["Folders"]),n-1)
        self.assertEqual(error["Error"],"ArgumentException")
        self.assertEqual(new,n)
        self.validate(self.saved)
        after=self.inspect(self.saved)["Collection"]
        self.assertEqual(after["InitialDocument"],f"<{n}>file.txt")
        self.assertEqual(after["Items"][0]["FolderId"],n)
        self.assertEqual(len(after["Folders"]),n+1)
        pdf=pypdf.PdfReader(io.BytesIO(self.saved),strict=True)
        root=pdf.root_object["/Collection"]["/Folders"]
        self.assertEqual(list(root["/Free"]),[n+1,n+2])
        first=root["/Child"]
        self.assertEqual(first["/ID"],1)
        self.assertNotIn("/Child",first)
        node=first["/Next"]
        for index in range(2,n+1):
            self.assertEqual(node["/ID"],index)
            self.assertEqual(node["/Parent"]["/ID"],0 if index==2 else index-1)
            self.assertNotIn("/Next",node)
            if index<n:
                node=node["/Child"]
        self.assertEqual(node["/Name"],"Extra")
        self.assertNotIn("/Child",node)

    def test_folder_endpoints_indirect_null(self):
        source=nested(3,True)
        self.validate(source)
        result=self.execute(source,col.action("folder",name="New",parent=2),save=True)
        self.assertEqual(result,[3])
        self.validate(self.saved)
        self.assertEqual([x["Id"] for x in self.inspect(self.saved)["Collection"]["Folders"]],[0,1,2,3])
