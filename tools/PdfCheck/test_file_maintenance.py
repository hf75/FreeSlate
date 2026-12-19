"""File specification maintenance, ISO 32000-1 clause 7.11.7."""
import json
import os
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
from test_associated import attachment
from test_revisions import update


class TestMaintenance(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def find(self,data,key,raw,*system,fail=False,password=""):
        self.source.write_bytes(data)
        result=subprocess.run([*core.CHECK,"file-specs",self.source,"--candidates",key,raw.hex(),*system],
                              capture_output=True,timeout=30,env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(),data)
        if fail:
            self.assertEqual(result.returncode,2)
            self.assertNotIn(b"secret",result.stderr)
            return
        self.assertEqual(result.returncode,0,result.stderr)
        rows=json.loads(result.stdout)
        self.assertTrue(all(set(r)=={"ObjectNumber","Generation"} for r in rows))
        return sorted((r["ObjectNumber"],r["Generation"]) for r in rows)

    def test_find_only_unembedded_names_under_the_same_key_and_system(self):
        obj={5:b"<< /Type /Filespec /F (secret) /UF <FEFF0078> >>",
             6:b"<< /Type /Filespec /F (secret) /EF << /F 8 0 R >> >>",
             7:b"<< /Type /Filespec /F (Secret) /DOS (secret) >>",8:attachment(b"secret"),
             9:b"<< /Type /Filespec /F (secret) /FS /Custom >>",
             10:b"<< /F (secret) >>",11:b"<< /Type /Filespec /F <FF00> /UF (x) >>",
             12:b"<< /Type /Filespec /F (secret) /UF (x) /EF << /UF 8 0 R >> >>",
             13:b"<< /Type /Filespec /F 14 0 R >>",14:b"(secret)"}
        for modern in (False,True):
            data=checks.base(extra=obj,v20=modern)
            self.assertEqual(self.find(data,"F",b"secret"),[(5,0),(13,0)])
            self.assertEqual(self.find(data,"F",b"secret","Custom"),[(9,0)])
            self.assertEqual(self.find(data,"DOS",b"secret"),[(7,0)])
            self.assertEqual(self.find(data,"F",b"\xff\x00"),[(11,0)])
            self.assertEqual(self.find(data,"UF",b"x"),[(11,0)])
            self.assertEqual(self.find(data,"UF",b"\xfe\xff\x00x"),[(5,0)])
            self.find(data,"Desc",b"secret",fail=True)

    def test_file_name_candidates_use_the_active_revision_and_copy_grant(self):
        from test_security_iso import standard,secure,aes_stream
        data=checks.base(extra={5:b"<< /Type /Filespec /F (secret) >>"})
        revised=update(data,item=5,size=6,value=b"<< /Type /Filespec /F (updated) >>")
        self.assertEqual(self.find(revised,"F",b"secret"),[])
        self.assertEqual(self.find(revised,"F",b"updated"),[(5,0)])
        encryption,key=standard("reader",permissions=-20)
        enc=secure(aes_stream(key,core.RED),{5:encryption})
        self.find(enc,"F",b"secret",fail=True,password="reader")
        self.assertEqual(self.find(enc,"F",b"secret",password="owner"),[])

    def test_indexed_file_advice_applies_only_to_legacy_references(self):
        for modern in (False,True):
            for value in (b"(secret)",b"<< /Type /Filespec /F (secret) >>",b"5 0 R"):
                data=checks.base(extra={1:doc.catalog(b"/OpenAction << /S /GoToR /D [0 /Fit] /F "+value+b" >>"),
                                        5:b"<< /Type /Filespec /F (secret) >>"},v20=modern)
                self.validate(data)
                hits=[r for r in self.report["PortabilityAdvice"] if r["Code"]=="IndexedFileSpecification"]
                self.assertEqual([r["Clause"] for r in hits],[] if modern or value==b"5 0 R" else ["7.11.7"])
                self.assertNotIn("secret",str(hits))
