"""Public embedded-file keys, optional alias checks and hidden collection selection."""
from io import BytesIO
import json
import subprocess
import unittest

import pymupdf as mu
from pypdf import PdfReader

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_payload_wrapper as covers
from test_access_rights import encrypted


class TestPublicNames(unittest.TestCase):
    setUp=core.TestImport.setUp
    wrap=covers.TestPayloadWrapper.wrap
    validate=checks.TestValidation.validate

    def test_explicit_alias_cannot_expose_the_source_filename(self):
        data=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_COPY,checks.base())
        for original,alias in (("Plan.pdf","Plan.pdf"),("Plan.pdf","Copy-PLAN.pdf"),
                               ("Straße.pdf","STRASSE.PDF"),("Bo\u0308rse.pdf","Börse_Final.pdf"),
                               ("AB.pdf","AB.pdf.backup.pdf")):
            self.source=self.out/original
            target=self.out/"public.pdf"
            self.source.write_bytes(data)
            result=subprocess.run([*core.CHECK,"payload-wrapper",self.source,target,alias],
                                  capture_output=True,timeout=30)
            self.assertEqual(result.returncode,2)
            self.assertFalse(target.exists())
            self.assertEqual(result.stderr.strip(),b"ArgumentException")
            for name in (original,alias):
                self.assertNotIn(name.encode(),result.stdout+result.stderr)
            self.assertEqual(self.source.read_bytes(),data)
        public=self.wrap(data,"Enclosure.pdf")
        self.validate(public)
        self.assertNotIn("EmbeddedFileKey",{a["Code"] for a in self.report["PortabilityAdvice"]})

    def test_generated_alias_does_not_repeat_the_private_name(self):
        data=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_COPY,checks.base())
        self.source=self.out/"Payload.PDF"
        keys=set()
        for _ in range(2):
            public=self.wrap(data)
            self.validate(public)
            d=PdfReader(BytesIO(public),strict=True).root_object
            key,ref=d["/Names"]["/EmbeddedFiles"]["/Names"]
            self.assertRegex(str(key),r"^[0-9a-f]{24}\.pdf$")
            self.assertEqual(key,d["/Collection"]["/D"])
            self.assertEqual(key,ref.get_object()["/UF"])
            self.assertEqual(data,ref.get_object()["/EF"]["/F"].get_data())
            keys.add(str(key))
        self.assertEqual(len(keys),2)

    def test_public_key_advice_keeps_names_private(self):
        for modern in (False,True):
            for key,match in ((b"(alias.pdf)",True),(b"(alt.pdf)",True),
                              (b"<FEFF0061006C0074002E007000640066>",True),(b"(separate.pdf)",False)):
                directory=b"/Names << /EmbeddedFiles << /Names ["+key+b" 5 0 R] >> >>"
                data=checks.base(extra={
                    1:doc.catalog(directory),
                    5:b"<< /Type /Filespec /F (alias.pdf) /UF (alt.pdf) /EF << /F 6 0 R /UF 6 0 R >> >>",
                    6:core.stream(b"abc",b"/Type /EmbeddedFile /Subtype /text#2Fplain /Params << /ModDate (D:20260405) >>")
                    },v20=modern)
                self.validate(data)
                advice=[a for a in self.report["PortabilityAdvice"] if a["Code"]=="EmbeddedFileKey"]
                self.assertEqual(len(advice),int(modern and not match))
                if advice:
                    self.assertEqual((advice[0]["Clause"],advice[0]["ObjectNumber"]),("7.7.4",5))
                    for name in ("alias.pdf","alt.pdf","separate.pdf"):
                        self.assertNotIn(name,json.dumps(advice))
