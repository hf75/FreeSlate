"""Cumulative FDF Differences and independent inspection of the signed PDF bytes."""
import base64
import hashlib
import json
import os
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
from test_form_save import BG,textbox
from test_fdf import fdf
from test_access_rights import encrypted
from test_signature_writing import ProviderFixtures,blank


def box(modern=True,identified=True):
    data=textbox(BG,modern=modern)
    if identified:
        value=b"<00112233445566778899aabbccddeeff>"
        data=data.replace(b"/Root 1 0 R >>",b"/Root 1 0 R /ID ["+value+value+b"] >>")
    return data


class TestFdfHistory(ProviderFixtures,unittest.TestCase):
    def command(self,original,op,*args,password=None,error=None):
        self.source.write_bytes(original)
        env=os.environ.copy()
        if password: env["FREESLATE_PDF_PASSWORD"]=password
        proc=subprocess.run([*core.CHECK,"fdf-"+op,self.source,*args],capture_output=True,env=env,timeout=45)
        self.assertEqual(self.source.read_bytes(),original)
        if error is not None:
            self.assertNotEqual(proc.returncode,0)
            self.assertEqual(proc.stdout,b"")
            self.assertIn(error,proc.stderr)
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        return json.loads(proc.stdout)

    def series(self,original,password=None):
        info=self.command(original,"series","given","First","Second",password=password)
        self.assertTrue(info["Repeated"])
        self.assertFalse(info["Stripped"])
        self.assertEqual(info["FirstCount"],info["PrefixCount"]+1)
        self.assertEqual(info["LastCount"],info["PrefixCount"]+2)
        self.assertEqual(info["Origin"],hashlib.sha256(original).hexdigest().upper())
        self.assertEqual(info["Current"],info["Opened"])
        self.assertEqual((info["FirstValue"],info["LastValue"]),("First","Second"))
        first,last=[base64.b64decode(info[k]) for k in ("First","Last")]
        self.assertTrue(first and last.startswith(first) and len(last)>len(first))
        for key,diff,value in [("FirstSaved",first,"First"),("LastSaved",last,"Second")]:
            saved=base64.b64decode(info[key])
            self.assertEqual(saved,original+diff)
            with mu.open(stream=saved,filetype="pdf") as out:
                if password:self.assertTrue(out.authenticate(password))
                self.assertFalse(out.is_repaired)
                self.assertEqual(next(out[0].widgets()).field_value,value)
        return first,last

    def test_submit_fdf_accumulates_only_since_opening(self):
        for modern,identified in ((False,False),(False,True),(True,True)):
            original=box(modern,identified)
            first,last=self.series(original)
            self.assertEqual(last.count(b"startxref"),2)
            fresh=original+first
            self.assertEqual(self.series(fresh)[1].count(b"startxref"),2)

    def test_submit_protected_fdf_exact_delta_and_access(self):
        source=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_COPY|mu.PDF_PERM_FORM,box(False))
        first,last=self.series(source,"reader")
        self.assertNotIn(b"First",first)
        self.assertNotIn(b"Second",last)
        locked=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_FORM,box(False))
        self.command(locked,"series","given","First","Second",password="reader",error=b"UnauthorizedAccessException")

    def test_fdf_signed_history_excludes_untrusted_fields(self):
        for modern in (False,True):
            source=blank(modern)
            signed=self.sign(source)
            expanded=self.sign(signed,field="second")
            path=self.out/"approved.pdf"
            path.write_bytes(expanded)
            later=self.command(source,"advance",path)
            self.assertEqual(later["Integrity"],["Match","Match"])
            self.assertEqual(base64.b64decode(later["Differences"]),expanded[len(source):])
            request=self.out/"response.fdf"
            request.write_bytes(fdf(b"/Differences 2 0 R /Fields [<< /T (approval) /V (untrusted) >>]",
                                    [core.stream(expanded[len(source):])]))
            opened=self.command(source,"revision",request)
            self.assertEqual(opened["Opened"],hashlib.sha256(expanded).hexdigest().upper())
            self.assertNotIn("untrusted",str(opened["Fields"]))
            self.assertEqual(opened["Integrity"],["Match","Match"])
            self.assertEqual(opened["Count"],3)

    def test_fdf_history_rejects_unrelated_or_incomplete_suffix(self):
        source=box()
        path=self.out/"request.fdf"
        def apply(diff,extra=b"",error=b"InvalidDataException"):
            path.write_bytes(fdf(b"/Differences 2 0 R "+extra,[core.stream(diff)]))
            return self.command(source,"revision",path,error=error)
        for diff in (b"not a revision",box(False),b"\n%%EOF\n"):
            apply(diff)
        apply(b"",b"/ID [<aa> <bb>]")
        original=apply(b"",error=None)
        self.assertEqual(original["Original"],original["Opened"])
        for raw in (source,source.replace(b"(OLD)",b"(BAD)"),box(False)):
            path.write_bytes(raw)
            self.command(source,"advance",path,error=b"InvalidDataException")
