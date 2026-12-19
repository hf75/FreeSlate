"""An explicitly supplied private filter. The labelled input is test data only."""
import hashlib
import json
import subprocess
import unittest
import zlib

import test_pdf as core
from test_security_iso import secure,string

CONTENT=b"deferred file"


def fixture(modern=True,*,handler=b"XXFixture",method=b"/None",explicit=True,
            name=b"XXPages",clear=False,format=b"XXEnvelope",default_event=b"EFOpen"):
    def labelled(obj,data):
        return bytes((33,obj,0))+data[::-1]
    cf=(b"/XXPages << /Type /CryptFilter "+(b"/CFM "+method if method else b"")+
        b" /AuthEvent /"+default_event+b" /XXEntry 1 >> "
        b"/XXStrings << /CFM /None /XXEntry 2 >> "
        b"/XXFiles << /AuthEvent /EFOpen /XXEntry 3 >> "
        b"/Identity << /CFM /Unknown >>")
    settings=(b"<< /Filter /"+handler+b" /SubFilter /"+format+
              b" /V "+(b"5" if modern else b"4")+
              b" /StmF /XXPages /StrF /XXStrings /EFF /XXFiles "
              b"/XXOwner <30313233> /CF << "+cf+b" >> >>")
    contents=zlib.compress(core.RED)
    fields=b"/Filter /FlateDecode"
    if explicit:
        fields=(b"/Filter [/Crypt /FlateDecode] /DecodeParms [<< /Name /"+name+
                b" /XXParameter 11 >> null]")
    data=secure(contents if clear else labelled(4,contents),{
        1:core.CATALOG[:-2]+b"/Names << /EmbeddedFiles << /Names ["+string(labelled(1,b"item"))+b" 7 0 R] >> >> >>",
        5:settings,
        6:b"<< /Title "+string(labelled(6,b"Synthetic title"))+b" >>",
        7:b"<< /Type /Filespec /F "+string(labelled(7,b"f.txt"))+b" /EF << /F 8 0 R >> >>",
        8:core.stream(labelled(8,zlib.compress(CONTENT)),b"/Type /EmbeddedFile /Filter /FlateDecode ")
    },fields,rev=6 if modern else 4)
    return data.replace(b"/Root 1 0 R /Encrypt",b"/Root 1 0 R /Info 6 0 R /Encrypt")


class TestPrivateFilter(unittest.TestCase):
    setUp=core.TestImport.setUp

    def contract(self,data,mode="normal",error=None):
        self.source.write_bytes(data)
        p=subprocess.run([*core.CHECK,"private-filter-contract",self.source,mode],
                         timeout=30,capture_output=True)
        self.assertEqual(p.returncode,2 if error else 0,(p.stdout,p.stderr[:290]))
        self.assertEqual(self.source.read_bytes(),data)
        result=json.loads(p.stdout)
        self.assertEqual(result.get("Error"),error,result)
        self.assertEqual(result["Bytes"],0)
        return result

    def test_handler_owned_decryption_and_event_order(self):
        for modern in False,True:
            for explicit in False,True:
                report=self.contract(fixture(modern,explicit=explicit,method=b"/None" if explicit else b""))
                self.assertTrue(report["Title"])
                self.assertTrue(report["Readable"])
                self.assertEqual(report["AccessRights"]["Principal"],"PrivateHandler")
                self.assertEqual(report["Revision"],"NotSupportedException")
                requests=report["Requests"]
                self.assertEqual([(i["Filter"],i["AuthEvent"]) for i in requests],
                    [("XXPages","DocOpen"),("XXStrings","DocOpen")]+[("XXFiles","EFOpen")]*3)
                for request in requests:
                    self.assertTrue(request["Private"] and request["Format"] and request["HasId"])
                    self.assertEqual(request["Version"],5 if modern else 4)
                streams=[r for r in report["Objects"] if r["IsStream"]]
                self.assertEqual([r["ObjectNumber"] for r in streams],[4,8,8])
                self.assertEqual([r["IsEmbeddedFile"] for r in streams],[False,True,True])
                self.assertEqual([r["HasParameter"] for r in streams],[explicit,False,False])
                expected=hashlib.sha256(CONTENT).hexdigest().upper()
                self.assertEqual(report["Attempts"],[expected,"denied",expected])

    def test_private_grants_intersect_and_identity_is_always_builtin(self):
        report=self.contract(fixture(),"restrict")
        self.assertFalse(report["AccessRights"]["CanCopy"])
        self.assertEqual(report["Attempts"],["denied"]*3)
        self.assertEqual(len(report["Requests"]),2)
        report=self.contract(fixture(),"noexport")
        self.assertTrue(report["AccessRights"]["CanCopy"])
        self.assertEqual(report["Attempts"],["denied"]*3)
        self.assertFalse(any(o["IsEmbeddedFile"] for o in report["Objects"]))
        clear=self.contract(fixture(name=b"Identity",clear=True))
        self.assertTrue(clear["Readable"])
        self.assertFalse(any(o["ObjectNumber"]==4 for o in clear["Objects"]))

    def test_private_handler_selection_and_refusal(self):
        report=self.contract(fixture(),"deny","UnauthorizedAccessException")
        self.assertEqual((len(report["Requests"]),report["Objects"]),(1,[]))
        for data,error in ((core.pdf(),"InvalidDataException"),
                (fixture(handler=b"Other"),"NotSupportedException"),
                (fixture(handler=b"Standard"),"NotSupportedException"),
                (fixture(handler=b"Adobe.PubSec"),"NotSupportedException"),
                (fixture(format=b"adbe.pkcs7.s5"),"NotSupportedException"),
                (fixture(method=b"/Unknown"),"NotSupportedException"),
                (fixture(method=b"/AESV3"),"NotSupportedException"),
                (fixture(default_event=b"Wrong"),"InvalidDataException")):
            result=self.contract(data,error=error)
            self.assertEqual((result["Requests"],result["Objects"]),([],[]))
