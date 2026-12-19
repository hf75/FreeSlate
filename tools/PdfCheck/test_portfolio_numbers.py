import io
import unittest
from decimal import Decimal
import pypdf

import test_pdf as core
import test_collection as col
import test_document as doc
import test_validation as checks


def exact(values,modern=True):
    obj = {3:doc.page(b"/Resources << >>")}
    names=[]
    for i,value in enumerate(values):
        n = 5+3*i
        name=b"record-%02d"%i
        names.append(b"("+name+b") %d 0 R"%n)
        obj[n]=col.spec(name,n+1,b"/CI %d 0 R"%(n+2))
        obj[n+2]=b"<< /value << /P (v) /D "+value+b" >> >>"
        obj[n+1]=col.attachment(b"x")
    fields=(b"/value << /Subtype /N /E true /N (Value) /O 9007199254740993 >> "
            b"/title << /Subtype /S /E true /N (Title) /O 9007199254740992 >> "
            b"/file << /Subtype /F /N (File) /O -9007199254740993 >>")
    obj[1]=doc.catalog(b"/Names << /EmbeddedFiles << /Names [" + b" ".join(names)+b"] >> >> "
        b"/Collection << /Schema << "+fields+b" >> /Sort << /S /value >> >>")
    return col.version2(obj) if modern else core.pdf(extra=obj)


class TestPortfolioNumbers(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate
    execute=col.TestCollection.execute

    def check_cells(self,items,values,reverse=False):
        order=sorted(range(len(values)),key=lambda i:Decimal(values[i].decode()),reverse=reverse)
        self.assertEqual([x["Id"] for x in items],order)
        for item,i in zip(items,order):
            text=item["Values"]["value"]["Text"]
            self.assertEqual(Decimal(text),Decimal(values[i].decode()))

    def test_numeric_columns_keep_decimal_order(self):
        for modern in (False,True):
            vals=[b"9007199254740993",b"9007199254740992",b".50000000000000000001",b".5",b"-888888888888888888888",
                  b"-888888888888888888889",b"-0.50000000000000000001",b"-.5",b"-00.50000000000000000002",b"0",
                  b"1.000000000000000000000000000000001",b"1",b"1.000000000000000000000000000000009",
                  b"000123.000",b"+.0",b"0."+b"0"*342+b"9",b"-0."+b"0"*340+b"2",
                  b"9007199254740992.9",b"9007199254740991.999999999999999999998"]
            with self.subTest(modern=modern):
                data=exact(vals,modern)
                self.validate(data)
                coll=self.inspect(data)["Collection"]
                self.assertEqual([x["Key"] for x in coll["Fields"]],["file","title","value"])
                self.assertEqual([int(x["WideOrder"]) for x in coll["Fields"]],[-9007199254740993,9007199254740992,9007199254740993])
                self.check_cells(coll["Items"],vals)
                listing,=self.execute(data,col.action("order",keys=[["value",False]]),col.action("list"))
                self.check_cells(listing["Items"],vals,True)

    def test_exact_numeric_edit_keeps_other_column_ranks(self):
        raw=[b"9007199254740992",b"1",b"1234",b"-9007199254740992"]
        for modern in (False,True):
            data=exact(raw,modern)
            vals=[b"9007199254740993",b"1.000000000000000000001",b"1.0000000000000000000009",b"-9007199254740993"]
            listing,=self.execute(data,*(col.value("value",v.decode(),i,prefix="USD ") for i,v in enumerate(vals)),
                                  col.action("column",key="file",name="Document",id=4),col.action("list"),save=True)
            self.check_cells(listing["Items"],vals)
            self.validate(self.saved)
            self.check_cells(self.inspect(self.saved)["Collection"]["Items"],vals)
            catalog=pypdf.PdfReader(io.BytesIO(self.saved),strict=True).root_object
            schema=catalog["/Collection"]["/Schema"]
            self.assertEqual([int(schema["/"+key]["/O"]) for key in ("file","value","title")],
                             [4,9007199254740993,9007199254740992])
            for value in vals:
                self.assertIn(value,self.saved[len(data):])
            for text in ("1e3","--4","1.2.3","1,5","1"*1025,"7\0","NaN",""):
                self.assertIn("FormatException",self.execute(data,col.value("value",text,catch=True))[0]["Error"])
