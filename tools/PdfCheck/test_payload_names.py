"""7.11.3. Public byte and Unicode names on an encrypted payload wrapper."""
from io import BytesIO
import subprocess
import unittest

import pymupdf as mu
from pypdf import PdfReader

import test_pdf as core
import test_validation as checks
import test_payload_wrapper as covers
from test_access_rights import encrypted


class TestPayloadNames(unittest.TestCase):
    setUp=core.TestImport.setUp
    wrap=covers.TestPayloadWrapper.wrap
    validate=checks.TestValidation.validate

    def test_handler_hint_in_public_f_with_protected_source_and_utf_fallback(self):
        data=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_COPY,checks.base())
        for original,hint in (("Plan.pdf",True),("Standard.pdf",False),("payload.Standard.pdf",False),
                              ("PDF",True),("Payload.pdf",True)):
            self.source=self.out/original
            public=self.wrap(data)
            self.validate(public)
            d=PdfReader(BytesIO(public),strict=True).root_object
            key,ref=d["/Names"]["/EmbeddedFiles"]["/Names"]
            spec=ref.get_object()
            self.assertEqual(key,spec["/UF"])
            self.assertEqual(key,d["/Collection"]["/D"])
            self.assertEqual(spec["/F"],str(key)[:-4]+".Standard.pdf" if hint else key)
            self.assertNotEqual(original.upper(),str(spec["/F"]).upper())
            self.assertNotEqual(original.upper(),str(spec["/UF"]).upper())
            self.assertEqual(spec["/EF"]["/F"].get_data(),data)

    def test_public_f_bytes_are_checked_separately_and_private_handlers_are_never_names(self):
        data=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_COPY,checks.base())
        for original,alias in (("Pr_fung.pdf","Prüfung.pdf"),("AB.pdf","Backup-AB.pdf")):
            self.source=self.out/original
            self.source.write_bytes(data)
            target=self.out/"public.pdf"
            result=subprocess.run([*core.CHECK,"payload-wrapper",self.source,target,alias],
                                  timeout=30,capture_output=True)
            self.assertEqual((result.returncode,result.stderr.strip()),(2,b"ArgumentException"))
            self.assertFalse(target.exists())
        unknown=data.replace(b"/Standard",b"/DemoName",1)
        public=self.wrap(unknown)
        self.validate(public)
        spec=PdfReader(BytesIO(public),strict=True).root_object["/AF"][0].get_object()
        self.assertEqual(spec["/EP"]["/Subtype"],"/DemoName")
        self.assertEqual(spec["/F"],"payload.pdf")
        self.assertEqual(spec["/UF"],"payload.pdf")
