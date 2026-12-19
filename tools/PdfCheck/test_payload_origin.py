"""Table 32. Separate private payload identity from all public wrapper keys."""
from base64 import b64encode, urlsafe_b64encode
from io import BytesIO
import json
import subprocess
import unittest
from urllib.parse import quote

import pymupdf as mu
from pypdf import PdfReader

import test_pdf as core
import test_validation as checks
from test_access_rights import encrypted


class TestPayloadOrigin(unittest.TestCase):
    def setUp(self):
        core.TestImport.setUp(self)
        self.data=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_COPY,checks.base())

    def cover(self,mode,original=None,alias=None,*,file="staged.pdf",nameless=False,
              legacy=False,cancel=False,error=None):
        source=self.out/file
        source.write_bytes(self.data)
        target=self.out/("public-%d.pdf"%len(list(self.out.glob("public-*.pdf"))))
        entered=dict(Original=original,Nameless=nameless,Alias=alias,Legacy=legacy,Cancel=cancel)
        result=subprocess.run([*core.CHECK,"--test-payload-source",source,target,mode],
                              input=json.dumps(entered).encode("ascii"),capture_output=True,timeout=45)
        self.assertEqual(source.read_bytes(),self.data)
        self.assertEqual(result.returncode,2 if error else 0,result.stderr[:216])
        self.assertEqual(result.stdout,b"")
        self.assertEqual(target.exists(),error is None)
        if error:
            self.assertEqual(result.stderr.strip(),error.encode())
            return
        self.assertEqual(result.stderr,b"")
        wrapper=target.read_bytes()
        doc=PdfReader(BytesIO(wrapper),strict=True)
        self.assertFalse(doc.is_encrypted)
        root=doc.root_object
        key,ref=root["/Names"]["/EmbeddedFiles"]["/Names"]
        spec=ref.get_object()
        self.assertEqual(key,root["/Collection"]["/D"])
        self.assertEqual(key,spec["/UF"])
        self.assertEqual(ref.idnum,root["/AF"][0].idnum)
        self.assertEqual(spec["/EP"]["/Version"],"/1.7")
        for field in ("/F","/UF"):
            self.assertEqual(spec["/EF"][field].get_data(),self.data)
        if original:
            cover=wrapper.replace(self.data,b"")
            for encoding in ("utf-8","utf-16-be"):
                text=original.encode(encoding)
                self.assertNotIn(text,cover)
                self.assertNotIn(text.hex().upper().encode(),cover.upper())
        return str(key),str(spec["/F"])

    def test_all_observable_payload_basenames_constrain_public_keys(self):
        for alias in ("Staged.pdf","Copy-Original.PDF","Stäged-1.pdf"):
            self.cover("file","Original.pdf",alias,error="ArgumentException")
        self.cover("file",alias="staged.pdf",nameless=True,error="ArgumentException")
        self.assertEqual(self.cover("file","Original.pdf","Public.pdf"),("Public.pdf","Public.pdf"))
        for mode in ("buffered","memory","forward"):
            self.cover(mode,"Original.pdf","original.pdf",error="ArgumentException")
            self.assertEqual(self.cover(mode,"Original.pdf","Öffentlich.pdf"),
                             ("Öffentlich.pdf","_ffentlich.pdf"))

    def test_payload_alias_normalization_and_encoded_source_copies(self):
        for private,alias in (("Prüfung.pdf","Pr_fung.pdf"),
                              ("Pru\u0308fung.pdf","Pr_fung.pdf"),
                              ("Étude-42.pdf","Et_u.de 42.pdf"),
                              ("Case_2026.pdf","case-20-26-summary.pdf"),
                              ("Straße.pdf","STR%41SSE.pdf"),
                              ("Résumé.pdf",quote("Résumé.pdf"))):
            self.cover("file",alias=alias,file=private,legacy=True,error="ArgumentException")
        stem="Série-東京"
        for value in (stem,stem+".pdf"):
            data=value.encode()
            for alias in {data.hex().upper(),b64encode(data).decode(),
                          urlsafe_b64encode(data).decode().rstrip("=")}:
                self.cover("forward",stem+".pdf","copy-"+alias+".pdf",error="ArgumentException")
        self.assertEqual(self.cover("memory",stem+".pdf","Independent.pdf"),("Independent.pdf",)*2)

    def test_anonymous_wrapper_defaults_are_independent_and_explicit_aliases_survive(self):
        generated=set()
        for mode,legacy in (("memory",True),("forward",True),("buffered",True),("memory",False)):
            key,fallback=self.cover(mode,nameless=not legacy,legacy=legacy)
            self.assertRegex(key,r"^[0-9a-f]{24}\.pdf$")
            self.assertEqual(fallback,key[:-4]+".Standard.pdf")
            generated.add(key)
            self.assertEqual(self.cover(mode,alias="Public.pdf",nameless=not legacy,legacy=legacy),
                             ("Public.pdf",)*2)
        self.assertEqual(len(generated),4)

    def test_declared_name_also_protects_handler_hint_and_automatic_alias(self):
        self.assertEqual(self.cover("forward","Ständard.pdf"),("payload.pdf",)*2)
        self.assertEqual(self.cover("buffered","payload.Standard.pdf"),("payload.pdf",)*2)
        key,fallback=self.cover("memory","Pay-load.pdf")
        self.assertRegex(key,r"^[0-9a-f]{24}\.pdf$")
        self.assertEqual(fallback,key[:-4]+".Standard.pdf")

    def test_origin_requires_one_valid_declaration_and_cancellation_preserves_output(self):
        self.cover("forward",error="ArgumentNullException")
        for private in (""," ","..",r"a\b.pdf","a/b.pdf","\x00.pdf","x\n.pdf"):
            self.cover("memory",private,error="ArgumentException")
        self.cover("forward","Secret.pdf",nameless=True,error="ArgumentException")
        for mode in ("file","forward"):
            self.cover(mode,"Secret.pdf",cancel=True,error="OperationCanceledException")
