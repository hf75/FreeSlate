"""PDF 2.0 catalog and page associations, relationship names and source dates."""
import base64
import io
import unittest
from pypdf import PdfReader

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_collection as portfolio
from test_collection import action, value


def link(name,role,**options):
    return action("associate",name=name,bytes=base64.b64encode(name.encode()).decode(),
                  relationship=role,modified="2024-02-29T05:30:01+05:30",**options)


class TestAssociationOutput(unittest.TestCase):
    setUp=core.TestImport.setUp
    execute=portfolio.TestCollection.execute
    validate=checks.TestValidation.validate
    inspect=portfolio.TestCollection.inspect

    def read(self):
        return PdfReader(io.BytesIO(self.saved),strict=True)

    def test_write_attachment_relationships_and_original_dates(self):
        source=checks.base(v20=True,extra={1:doc.catalog(b"/AcroForm << /Fields [] >>")})
        roles=["Source","Data","Alternative","Supplement","FormData","Schema","Unspecified","pdfa_Local"]
        self.execute(source,action("add-column",key="stamp",name="Changed",type="ModDate",id=0),
                     *(link(role+".txt",role,description="Original "+role) for role in roles),
                     create=True,save=True)
        self.validate(self.saved)
        self.assertFalse(any(i["Code"] in ("AssociatedRelationshipName","EmbeddedDescription")
                             for i in self.report["PortabilityAdvice"]))
        pdf=self.read()
        owners=pdf.root_object["/AF"]
        self.assertEqual(len(owners),len(roles))
        named=pdf.root_object["/Names"]["/EmbeddedFiles"]["/Names"]
        self.assertEqual({entry.idnum for entry in owners},{entry.idnum for entry in named[1::2]})
        for entry,name in zip(owners,roles):
            spec=entry.get_object()
            self.assertEqual(spec["/AFRelationship"],"/"+name)
            self.assertEqual(spec["/Desc"],"Original "+name)
            embedded=spec["/EF"]["/UF"]
            self.assertEqual(embedded["/Subtype"],"/application/octet-stream")
            self.assertEqual(embedded["/Params"]["/ModDate"],"D:20240229000001Z")
            self.assertEqual(embedded.get_data(),(name+".txt").encode())
        details=self.inspect(self.saved)
        self.assertEqual({a["Relationship"] for a in details["AssociatedFiles"]},set(roles))
        row,listing=self.execute(self.saved,value("stamp",None,catch=True),action("list"))
        self.assertIn("Error",row)
        self.assertFalse(listing["Modified"])
        self.assertTrue(all(i["Values"]["stamp"]["Text"]=="D:20240229000001Z" for i in listing["Items"]))

    def test_write_page_and_catalog_associations_copy_shared_arrays_once(self):
        source=checks.base(v20=True,extra={1:doc.catalog(b"/AF 5 0 R"),
                3:doc.page(b"/Resources << >> /AF 5 0 R /LastModified (D:20010101)"),
                5:b"[6 0 R]",6:b"<< /Type /Filespec /F (external) /AFRelationship /Unspecified >>"})
        self.execute(source,link("both.csv","Data",pages=[1],type="text/csv",filters=[{"name":"FlateDecode"}]),
                     link("sound.wav","Alternative",type="audio/wav",catalog=False,pages=[1]),
                     link("source.md","Source",type="text/markdown"),create=True,save=True)
        self.validate(self.saved)
        pdf=self.read()
        catalog=pdf.root_object["/AF"]
        page=pdf.pages[0]["/AF"]
        self.assertEqual([x.get_object()["/F"] for x in catalog],["external","both.csv","source.md"])
        self.assertEqual([x.get_object()["/F"] for x in page],["external","both.csv","sound.wav"])
        self.assertEqual(page[0].idnum,6)
        self.assertEqual(catalog[1].idnum,page[1].idnum)
        self.assertNotEqual(pdf.pages[0]["/LastModified"],"D:20010101")
        self.assertEqual(page[1].get_object()["/EF"]["/F"].get_data(),b"both.csv")
        actual={r["Name"]:{(s["Scope"],s["Page"]) for s in r["Sources"]}
                for r in self.inspect(self.saved)["AssociatedFiles"]}
        self.assertEqual(actual["both.csv"],{("Catalog",None),("Page",1)})
        self.assertEqual(actual["source.md"],{("Catalog",None)})
        self.assertEqual(actual["sound.wav"],{("Page",1)})
        self.execute(self.saved,link("other","Supplement",catalog=False,pages=[1]),save=True)
        self.validate(self.saved)
        self.assertEqual(len(self.read().pages[0]["/AF"]),4)
        self.assertEqual(len(self.read().root_object["/AF"]),3)

    def test_reject_ambiguous_relationships_or_targets_without_staging(self):
        source=checks.base(v20=True,extra={1:doc.catalog(b"/Collection << >>")})
        rejected=[link("secret",k,catch=True) for k in ("EncryptedPayload","FormData","Private","XXDemo","",None)]
        rejected.extend(link("secret","Data",catalog=False,pages=v,catch=True) for v in ([],[0],[1,1],[2]))
        rejected.extend([link("secret","Source",type="text/plain;charset=utf-8",catch=True)])
        *errors,state=self.execute(source,*rejected,action("list"))
        self.assertTrue(all("Error" in row for row in errors),errors)
        self.assertFalse(state["Modified"])
        self.execute(source,link("secret","Source",pages=[1]),action("remove",id=0),
                     link("public","Data"),save=True)
        self.assertNotIn(b"secret",self.saved)
        self.assertNotIn("/AF",self.read().pages[0])
        self.assertEqual(len(self.read().root_object["/AF"]),1)
        self.validate(self.saved)
        malformed=checks.base(v20=True,extra={1:doc.catalog(b"/AF [8]")})
        self.execute(malformed,link("secret","Data"),create=True,save=True,fail=True)
        self.execute(checks.base(),link("secret","Data"),create=True,save=True,fail=True)

    def test_custom_relationship_and_missing_description_advice(self):
        for role,expected in [(b"PrivateName",True),(b"XXPrivate",True),(b"pdfa_Custom",False),(b"Data",False)]:
            data=portfolio.flat(extra=b"/AFRelationship /"+role)
            self.validate(data)
            codes={i["Code"] for i in self.report["PortabilityAdvice"]}
            self.assertEqual("AssociatedRelationshipName" in codes,expected)
            self.assertIn("EmbeddedDescription",codes)
            self.assertNotIn("PrivateName",str(self.report["PortabilityAdvice"]))
