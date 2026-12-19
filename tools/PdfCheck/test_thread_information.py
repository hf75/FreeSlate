"""Verify thread information and XMP ownership without merging article and document fields."""
import hashlib
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_navigation_validation as nav
from test_pdf_metadata import packet


def article(values=b"", modern=False, xmp=None, kind=b"/Type /Metadata /Subtype /XML"):
    meta=b" /Metadata 9 0 R" if xmp is not None else b""
    items={5:b"[6 0 R]",6:b"<< /I 8 0 R /F 7 0 R"+meta+b" >>",
        7:b"<< /Type /Bead /T 6 0 R /P 3 0 R /V 7 0 R /N 7 0 R /R [1 2 3 4] >>",
        8:b"<< /Title (A) /Author (Ada) "+values+b" >>"}
    if xmp is not None:
        items[9]=core.stream(xmp,kind)
    return nav.pdf(b"/Threads 5 0 R /OpenAction << /S /Thread /D (A) /B 0 >>",
                   b"/B [7 0 R]",extra=items,v20=modern)


class TestThreadInformation(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate

    def test_information_values_checked_on_thread(self):
        for modern in (False,True):
            source=article(b"/Trapped /False /Custom (editor) /ModDate (D:202401) /Producer (local) /Metadata (value)",modern)
            self.validate(source)
            info=self.inspect(source)["Articles"][0]
            self.assertTrue(info["IsClosed"])
            self.assertEqual(info["ObjectNumber"],6)
            self.assertIsNone(info["MetadataObjectNumber"])
            self.assertEqual(info["Information"],dict(Title="A",Author="Ada",Producer="local",Trapped="False",
                Custom="editor",ModDate="D:202401",Metadata="value"))
            for bad in (b"/Trapped true",b"/Trapped /Yes",b"/Custom 42",b"/Custom /Name",
                        b"/ModDate (D:202413)",b"/Keywords [(title)]"):
                with self.subTest(modern=modern,bad=bad):
                    err=self.validate(article(bad,modern),"ThreadInfo")["ThreadInfo"]
                    self.assertEqual((err["Clause"],err["ObjectNumber"]),("12.4.3",8))

    def test_indirect_thread_metadata_without_type(self):
        content=packet(b'<custom:label>Article</custom:label>')
        source=article(modern=True,xmp=content)
        self.validate(source)
        row=self.inspect(source)["Articles"][0]
        self.assertEqual(row["MetadataObjectNumber"],9)
        self.assertEqual(row["Title"],"A")
        proc=subprocess.run([*core.CHECK,"metadata",self.source,"0"],capture_output=True,timeout=60)
        self.assertEqual(proc.returncode,0,proc.stderr[:224])
        data=json.loads(proc.stdout)
        self.assertEqual(data["Digest"],hashlib.sha256(content).hexdigest().upper())
        owner,=data["Sources"]
        self.assertEqual((owner["Scope"],owner["OwnerObject"],owner["StreamObject"]),("Thread",6,9))
        self.validate(article(modern=True,xmp=content,kind=b"/Subtype /XML"),"MetadataType")
