"""Unencrypted wrappers for declared standard and custom handlers."""
import hashlib
from io import BytesIO
import re
import subprocess
import unittest

import pymupdf as mu
from pypdf import PdfReader

import test_pdf as core
import test_incremental_copy as copies
import test_validation as checks
import test_embedded_documents as nested
import test_recipient_output as writer
from test_access_rights import encrypted
from test_recipient import identity


class TestPayloadWrapper(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=copies.TestIncrementalCopy.validate
    audit=nested.TestEmbeddedDocuments.audit
    write=writer.TestRecipientOutput.write

    def wrap(self,data,*args,fail=False):
        self.source.write_bytes(data)
        target=self.out/("public-%d.pdf"%len(list(self.out.glob("public-*.pdf"))))
        p=subprocess.run([*core.CHECK,"payload-wrapper",self.source,target,*args],
                         capture_output=True,timeout=60)
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(p.returncode,2 if fail else 0,p.stderr[:345])
        self.assertEqual(target.exists(),not fail)
        if not fail:return target.read_bytes()

    def inspect_wrapper(self,wrapper,payload,handler,name="payload.pdf",version=None):
        doc=PdfReader(BytesIO(wrapper),strict=True)
        self.assertFalse(doc.is_encrypted)
        self.assertEqual(doc.pdf_header,"%PDF-2.0")
        root=doc.root_object
        self.assertNotIn("/OpenAction",root)
        self.assertNotIn("/AA",root)
        self.assertEqual(root["/Collection"]["/View"],"/H")
        directory=root["/Names"]["/EmbeddedFiles"]["/Names"]
        self.assertEqual(len(directory),2)
        self.assertEqual(directory[0].original_bytes,root["/Collection"]["/D"].original_bytes)
        self.assertEqual(directory[0],name)
        self.assertEqual(root["/AF"][0].idnum,directory[1].idnum)
        spec=directory[1].get_object()
        self.assertEqual(spec["/UF"],name)
        self.assertEqual(spec["/AFRelationship"],"/EncryptedPayload")
        self.assertEqual(spec["/EP"]["/Type"],"/EncryptedPayload")
        self.assertEqual(spec["/EP"]["/Subtype"],"/"+handler)
        self.assertEqual(spec["/EP"].get("/Version"),"/"+version if version else None)
        files=spec["/EF"]
        self.assertEqual(files.raw_get("/F").idnum,files.raw_get("/UF").idnum)
        entry=files["/UF"]
        self.assertEqual(entry["/Subtype"],"/application/pdf")
        self.assertEqual(entry.get_data(),payload)
        self.assertEqual(entry["/Params"]["/Size"],len(payload))
        self.assertEqual(entry["/Params"]["/CheckSum"].original_bytes,hashlib.md5(payload).digest())
        self.assertEqual(len(doc.pages),1)
        with mu.open(stream=wrapper,filetype="pdf") as control:
            self.assertTrue(control.is_pdf)
            self.assertFalse(control.needs_pass)
            self.assertEqual(control.embfile_count(),1)
            self.assertEqual(control.embfile_get(0),payload)
            text=control[0].get_text()
            self.assertIn("Encrypted PDF attachment",text)
            self.assertIn("security handler",text)
            self.assertIn("/"+handler.replace(" ","#20").replace(")","#29"),text)
            if version:self.assertIn("Version "+version,text)
            self.assertFalse(control[0].get_links())
            self.assertFalse(any(x<0 or y<0 or u>612 or v>792 for x,y,u,v,*_ in control[0].get_text("words")))
        report=self.validate(wrapper)
        self.assertEqual(report["Outcome"],"NoViolationsDetected",report["Issues"][:5])

    def test_password_payload_remains_encrypted_until_selected(self):
        for method in (mu.PDF_ENCRYPT_AES_128,mu.PDF_ENCRYPT_AES_256):
            data=encrypted(method,mu.PDF_PERM_COPY,checks.base())
            wrapper=self.wrap(data)
            self.inspect_wrapper(wrapper,data,"Standard")
            doc,=self.audit(wrapper,status=3)["Documents"]
            self.assertIn("CredentialsRequired",doc["Codes"])
            doc,=self.audit(wrapper,"--password-for",0,inner="reader")["Documents"]
            self.assertTrue(doc["Payload"])
            self.assertEqual(doc["PagesExamined"],1)
            self.assertTrue(doc["Encrypted"])

    def test_unknown_handler_escaped_as_text_and_mapped_only_from_active_encrypt(self):
        # The cover need not understand or install a private handler.
        data=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_COPY,checks.base())
        pos=data.index(b"/Standard")
        data=data[:pos]+b"/X#29#20Y"+data[pos+9:]
        wrapper=self.wrap(data,"Prüfung.pdf","1.10")
        self.inspect_wrapper(wrapper,data,"X) Y","Prüfung.pdf","1.10")
        doc,=self.audit(wrapper,status=3)["Documents"]
        self.assertEqual(doc["PagesExamined"],0)
        self.assertIn("ProcessingLimit",doc["Codes"])

    def test_certificate_payload_and_opaque_original_bytes(self):
        pair=identity(241)
        data=self.write([writer.recipient(pair,4)])
        wrapper=self.wrap(data,"notice.pdf")
        self.inspect_wrapper(wrapper,data,"Adobe.PubSec","notice.pdf")
        self.assertNotIn(b"/Adobe.PubSec",wrapper.replace(data,b"",1).split(b"/EP",1)[0])
        doc,=self.audit(wrapper,status=3)["Documents"]
        self.assertIn("CredentialsRequired",doc["Codes"])

    def test_wrapper_rejects_plain_and_damaged_sources_and_overwrite(self):
        data=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_COPY,checks.base())
        for wrong in (b"",checks.base(),checks.base(b"% /Encrypt << /Filter /Standard >>\n"),data[:-17],
                      data.replace(b"/Standard",b"123456789",1),re.sub(rb"startxref\s+\d+",b"startxref\n0",data)):
            self.wrap(wrong,fail=True)
        for args in (("",),("../file.pdf",),("file.txt",),("file.pdf","v1"),("file.pdf","2."),
                     ("file.pdf","1.2.3"),("file.pdf","2 0"),("a\u202eb.pdf",)):
            self.wrap(data,*args,fail=True)
        target=self.out/"existing.pdf"
        target.write_bytes(b"keep")
        p=subprocess.run([*core.CHECK,"payload-wrapper",self.source,target],capture_output=True,timeout=45)
        self.assertEqual(p.returncode,2)
        self.assertEqual(target.read_bytes(),b"keep")
