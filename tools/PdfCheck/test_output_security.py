"""Create new protected visual copies from synthetic pages in both editions."""
from io import BytesIO
import json
import os
import subprocess
import unittest

import pypdf
import pymupdf as mu

import test_pdf as core
import test_validation as checks
import test_static_output as output
import test_access_rights as access
from viewer_fixtures import destinations


def encode(entry, key):
    return entry.raw_get(key).original_bytes


def settings(data):
    reader = pypdf.PdfReader(BytesIO(data), strict=True)
    return reader.trailer["/Encrypt"]


class TestProtectedOutput(unittest.TestCase):
    setUp = core.TestImport.setUp

    def write(self, version, user="ExampleUser", owner="ExampleOwner", grants=None, source=None,
              password="", extra=(), fail=False, request=None):
        data = checks.base() if source is None else source
        self.source.write_bytes(data)
        target = self.out / ("protected-%d.pdf" % len(list(self.out.glob("protected-*.pdf"))))
        parameters = dict(user=user,owner=owner)
        if grants is not None:
            parameters["permissions"] = grants
        args = [*core.CHECK,"static-copy",self.source,target,"--protect",*extra]
        if version=="2.0":
            args.append("--pdf20")
        proc = subprocess.run(args,capture_output=True,timeout=60,env=dict(os.environ,FREESLATE_PDF_PASSWORD=password),
            input=json.dumps(parameters).encode() if request is None else request)
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(proc.returncode,2 if fail else 0,proc.stderr)
        self.assertEqual(target.exists(),not fail)
        if fail:
            self.assertNotIn(b"ExampleOwner",proc.stderr+proc.stdout)
        else:
            return target.read_bytes()

    def verify(self, data, password, code=0):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK,"validate",self.source],capture_output=True,timeout=45,
                              env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(proc.returncode,code,proc.stdout[:480]+proc.stderr[:150])
        report = json.loads(proc.stdout)
        if code==0:
            self.assertTrue(report["Completed"])
            self.assertFalse(report["Recovered"])
            self.assertEqual(report["Issues"],[])
        return report

    def test_password_copy_authorized_readers_and_permissions(self):
        for v in ("1.7","2.0"):
            with self.subTest(v=v):
                data = self.write(v,grants=4)
                self.assertTrue(data.startswith(b"%PDF-"+v.encode()))
                self.assertNotIn(b"ExampleOwner",data)
                self.assertNotIn(b"ExampleUser",data)
                self.assertNotIn(b"xpacket",data)
                self.assertEqual(data.count(b"startxref"),1)
                entry = settings(data)
                self.assertEqual(entry["/Filter"],"/Standard")
                self.assertEqual(entry["/P"],-3388)
                self.assertEqual(entry["/StrF"],"/StdCF")
                self.assertEqual(entry["/StmF"],"/StdCF")
                cf = entry["/CF"]["/StdCF"]
                self.assertNotIn("/Length",entry)
                self.assertEqual((entry["/R"],entry["/V"],cf["/CFM"],cf["/Length"]),
                    (4,4,"/AESV2",16) if v=="1.7" else (6,5,"/AESV3",32))
                for password,role in (("ExampleUser",1),("ExampleOwner",2)):
                    self.verify(data,password)
                    read = pypdf.PdfReader(BytesIO(data),strict=True)
                    self.assertTrue(read.is_encrypted)
                    self.assertEqual(int(read.decrypt("not the password")),0)
                    self.assertEqual(int(read.decrypt(password)),role)
                    self.assertEqual(len(read.pages),1)
                    self.assertTrue(read.pages[0].get_contents().get_data())
                    if v=="2.0":
                        self.assertIn(b"xpacket",read.root_object["/Metadata"].get_data())
                    with mu.open(stream=data,filetype="pdf") as doc:
                        self.assertTrue(doc.needs_pass)
                        self.assertFalse(doc.authenticate("not the password"))
                        self.assertEqual(doc.authenticate(password),role*2)
                        self.assertFalse(doc.is_repaired)
                        self.assertEqual(doc[0].get_pixmap().pixel(60,45),(255,0,0))
                self.source.write_bytes(data)
                for secret,principal in (("ExampleOwner","Owner"),("ExampleUser","User")):
                    info = subprocess.run([*core.CHECK,"render",self.source,self.out,"72","1","--check-view"],
                         env=dict(os.environ,FREESLATE_PDF_PASSWORD=secret),capture_output=True,check=True,timeout=45)
                    rights = json.loads(info.stdout)["AccessRights"]
                    self.assertEqual(rights["Principal"],principal)
                    self.assertTrue(rights["CanPrint"] and rights["CanExtractForAccessibility"])
                    for name in ("CanPrintHighQuality","CanCopy","CanModify","CanChangeEncryption","CanFillForms"):
                        self.assertEqual(rights[name],principal=="Owner",name)

    def test_new_revisions_have_fresh_material(self):
        for v in ("1.7","2.0"):
            left,right = [self.write(v) for _ in range(2)]
            a,b = settings(left),settings(right)
            self.assertNotEqual(encode(a,"/U"),encode(b,"/U"))
            for payload in (left,right):
                ref = pypdf.PdfReader(BytesIO(payload),strict=True)
                first,second = ref.trailer["/ID"]
                self.assertEqual(first.original_bytes,second.original_bytes)
                self.assertEqual(len(first.original_bytes),16)
                self.assertEqual(ref.trailer["/Encrypt"]["/P"],-4)
            self.assertNotEqual(pypdf.PdfReader(BytesIO(left)).trailer["/ID"][0].original_bytes,
                                pypdf.PdfReader(BytesIO(right)).trailer["/ID"][0].original_bytes)
            if v=="2.0":
                for key in ("/UE","/OE","/O","/Perms"):
                    self.assertNotEqual(encode(a,key),encode(b,key))
                self.assertNotEqual(encode(a,"/O")[32:],encode(a,"/U")[32:])

    def test_password_preparation_and_nonempty_owner_on_write(self):
        for v,user,stored,owner in [("2.0","I\u00adX\u00a0\u00aa","IX a","Own\u00a0er"),
                                   ("1.7","Straße","Straße","Tür")]:
            data = self.write(v,user,owner)
            self.verify(data,stored)
            self.verify(data,owner)
            self.verify(self.write(v,user=""),"")
            self.write(v,owner="",fail=True)
            self.write(v,user=user,owner=stored,fail=True)
        for value in ("\u0001","\u0221","\u00ad","\u0627abc","\u00e4"*64):
            self.write("2.0",user=value,fail=True)
        for value in ("\u4e00","x"*33):
            self.write("1.7",user=value,fail=True)
        self.verify(self.write("2.0",user="x"*127),"x"*127)
        self.verify(self.write("1.7",user="x"*32),"x"*32)

    def test_password_copy_rejects_malformed_requests_and_reserved_bits(self):
        for request in (b"",b"{}",b'{"user":null,"owner":"ExampleOwner"}',
                        b'{"user":"a","owner":"ExampleOwner","owner":"duplicate"}',
                        b'{"user":"a","owner":"ExampleOwner","permision":4}'):
            self.write("2.0",request=request,fail=True)
        for word in (-1,1,2,64,128,512,2048,4096):
            self.write("2.0",grants=word,fail=True)

    def test_password_copy_respects_source_grant_and_navigation(self):
        original = destinations()
        for v in ("1.7","2.0"):
            data = self.write(v,source=original,extra=("--navigation","--pages","2,1"))
            self.verify(data,"ExampleOwner")
            self.assertNotIn(b"Detail",data)
            self.assertNotIn(b"Detail".hex().upper().encode(),data)
            read = pypdf.PdfReader(BytesIO(data),strict=True,password="ExampleUser")
            self.assertEqual(read.outline[0].title,"Detail")
            self.assertEqual(read.get_destination_page_number(read.outline[0]),0)
            self.assertEqual(len(read.pages[1]["/Annots"]),12)
            self.assertEqual(read.get_destination_page_number(read.named_destinations["end"]),0)
            with mu.open(stream=data,filetype="pdf") as doc:
                self.assertTrue(doc.authenticate("ExampleUser"))
                self.assertEqual(doc.get_toc(),[[1,"Detail",1]])
                self.assertFalse(doc.is_repaired)
        restricted = access.encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_PRINT,checks.base())
        self.write("2.0",source=restricted,password="reader",fail=True)
        self.verify(self.write("2.0",source=restricted,password="owner"),"ExampleOwner")

    def test_password_copy_permissions_are_bound_to_the_file_key_for_both_roles(self):
        encrypted = self.write("2.0",grants=4)
        self.assertEqual(encrypted.count(b"/P -3388"),1)
        # Both masks have the right reserved bits. The ciphertext only authenticates
        # the original mask; adding the copy bit must not silently elevate privileges.
        altered = encrypted.replace(b"/P -3388",b"/P -3372",1)
        for password in ("ExampleUser","ExampleOwner"):
            core.TestImport.render(self,altered,password=password,fail="Invalid PDF permissions")

    def test_protected_new_file_and_subsequent_authorized_revision(self):
        import test_incremental_copy as updates
        change = dict(Pages=[dict(Page=1,Rotation=90)],
                      Metadata=dict(Titles={"x-default":"Second protected title"}))
        for v in ("1.7","2.0"):
            original = self.write(v,grants=4)
            updates.TestIncrementalCopy.amend(self,original,change,password="ExampleUser",fail=True)
            saved = updates.TestIncrementalCopy.amend(self,original,change,password="ExampleOwner")
            self.assertNotIn(b"Second protected title",saved)
            self.assertNotIn("Second protected title".encode("utf-16be"),saved)
            self.assertEqual(saved.count(b"startxref"),2)
            for password in ("ExampleUser","ExampleOwner"):
                self.verify(saved,password)
                reader = pypdf.PdfReader(BytesIO(saved),strict=True,password=password)
                self.assertEqual(reader.pages[0].rotation,90)
                self.assertIn(b"Second protected title",reader.root_object["/Metadata"].get_data())
                self.assertEqual(reader.trailer["/Encrypt"]["/P"],-3388)
                for key in ("/U","/O","/UE","/OE","/Perms") if v=="2.0" else ("/U","/O"):
                    self.assertEqual(encode(settings(original),key),encode(reader.trailer["/Encrypt"],key))

    def test_legacy_revisions_are_readable_independently_of_effective_edition(self):
        for method,revision in ((mu.PDF_ENCRYPT_RC4_40,2),(mu.PDF_ENCRYPT_RC4_128,3),
                                (mu.PDF_ENCRYPT_AES_128,4)):
            with mu.open(stream=checks.base(),filetype="pdf") as plain:
                legacy = plain.tobytes(encryption=method,owner_pw="LegacyOwner",user_pw="LegacyUser",
                                      permissions=mu.PDF_PERM_PRINT)
            self.assertEqual(settings(legacy)["/R"],revision)
            for version in (b"1.7",b"2.0"):
                data = b"%PDF-" + version + legacy[8:]
                for password,expected in [("LegacyUser","User"),("LegacyOwner","Owner")]:
                    sample = core.TestImport.render(self,data,password=password)
                    self.assertEqual(sample,(255,0,0))
                    self.assertEqual(self.info["AccessRights"]["Principal"],expected)
                core.TestImport.render(self,data,password="unrelated",fail="PdfPasswordException")
