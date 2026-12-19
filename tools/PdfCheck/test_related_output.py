"""ISO 32000-1/-2, 7.11.3 and 7.11.4.2. Shared EF/RF representations."""
import base64
import hashlib
import io
import json
import os
import subprocess
import unittest

from pypdf import PdfReader

import test_pdf as core
import test_validation as checks
import test_collection as portfolio
from test_collection import action, add, flat, value


def related(extension, content, id=0, **options):
    return action("related", id=id, extension=extension, bytes=base64.b64encode(content).decode(), **options)


class TestCompanions(unittest.TestCase):
    setUp = core.TestImport.setUp
    execute = portfolio.TestCollection.execute
    validate = checks.TestValidation.validate
    inspect = portfolio.TestCollection.inspect

    def filespec(self):
        pdf = PdfReader(io.BytesIO(self.saved),strict=True)
        members = pdf.root_object["/Names"]["/EmbeddedFiles"]["/Names"]
        self.assertEqual(len(members),2)
        return members[1].get_object()

    def test_related_output_pairs_and_shared_streams(self):
        primary = b"%!PS-Adobe-3.0 EPSF-3.0\n%%EOF\n"
        plates = {key:(key.encode()+b" plate\x00\xff")*83 for key in "CMYK"}
        for modern in (False,True):
            source=checks.base(v20=modern)
            answer=self.execute(source,add("proof.eps",primary,type="application/postscript"),
                                *(related(key,data,filters=[{"name":"FlateDecode"}])
                                  for key,data in plates.items()),create=True,save=True)
            self.assertEqual(answer,[0]+["proof."+key for key in plates])
            self.validate(self.saved)
            spec=self.filespec()
            for group in ("/EF","/RF"):
                self.assertEqual(spec[group].raw_get("/F").idnum,spec[group].raw_get("/UF").idnum)
            self.assertEqual(spec["/EF"]["/F"].get_data(),primary)
            pairs=spec["/RF"]["/UF"]
            self.assertEqual(len(pairs),2*len(plates))
            for i,(key,data) in enumerate(plates.items()):
                self.assertEqual(pairs[2*i],"proof."+key)
                stream=pairs[2*i+1].get_object()
                self.assertEqual(stream["/Type"],"/EmbeddedFile")
                self.assertEqual(stream["/Filter"],"/FlateDecode")
                self.assertEqual(stream.get_data(),data)
                self.assertEqual(stream["/Params"]["/Size"],len(data))
                self.assertEqual(stream["/Params"]["/CheckSum"].original_bytes,
                                 hashlib.md5(data,usedforsecurity=False).digest())
            details=self.inspect(self.saved)
            self.assertEqual(len(details["Collection"]["Items"]),1)
            owner,*others=details["Attachments"]
            self.assertEqual(len(others),4)
            self.assertEqual({(r["Key"],r["Name"],r["AttachmentIndex"]) for r in owner["Info"]["RelatedFiles"]},
                             {(k,"proof."+s,i) for k in ("F","UF") for i,s in enumerate(plates,1)})
            for row,data in zip(others,plates.values()):
                self.assertEqual(row["Info"]["RelatedTo"],0)
                self.assertEqual(row["Hash"],hashlib.sha256(data).hexdigest().upper())
                self.assertEqual(row["Verification"],{"SizeMatches":True,"ChecksumMatches":True})

    def test_related_names_follow_renames_and_reopened_groups(self):
        for modern in (False,True):
            source=checks.base(v20=modern)
            column=action("add-column",key="name",name="Name",type="F",id=0)
            self.execute(source,column,add("archive.v1.dat",b"data"),related("idx",b"one"),
                         value("name","series.v2.dat"),create=True,save=True)
            self.validate(self.saved)
            first=self.filespec()["/RF"]["/F"]
            self.assertEqual(first[0],"series.v2.idx")
            self.execute(self.saved,related("meta",b"two"),value("name","édition.bin"),save=True)
            self.validate(self.saved)
            changed=self.filespec()
            self.assertEqual(changed["/UF"],"édition.bin")
            self.assertEqual(changed["/F"],"_dition.bin")
            self.assertEqual(changed["/RF"]["/UF"][0::2],["_dition.idx","_dition.meta"])
            self.assertEqual(first[1].idnum,changed["/RF"]["/UF"][1].idnum)
            self.execute(self.saved,related("txt",b"third"),save=True)
            self.validate(self.saved)
            self.assertEqual(self.filespec()["/RF"]["/F"][5].get_object().get_data(),b"third")

    def test_related_rejections_and_removal_leave_no_orphans(self):
        source=checks.base(v20=True)
        failed=[related(ext,b"excluded",catch=True) for ext in
                ("eps","C","../cut","M\\part","Y K","Y.K",".","",None)]
        failed.extend([related("Y",b"excluded",filters=[{"name":"NoSuchFilter"}],catch=True),
                       related("K",b"excluded",type="bad",catch=True),
                       value("name","renamed.C",catch=True)])
        answer=self.execute(source,action("add-column",key="name",name="Name",type="F",id=0),
                            add("a.eps"),related("c",b"keep"),*failed,create=True,save=True)
        self.assertTrue(all("Error" in row for row in answer[2:]),answer)
        self.validate(self.saved)
        self.assertNotIn(b"excluded",self.saved)
        self.assertEqual(self.filespec()["/RF"]["/F"][0::2],["a.c"])
        self.execute(source,add("a.eps"),related("C",b"excluded"),action("remove",id=0),
                     add("b.eps"),related("C",b"kept",id=1),create=True,save=True)
        self.validate(self.saved)
        self.assertNotIn(b"excluded",self.saved)
        self.assertEqual(self.filespec()["/RF"]["/F"][0::2],["b.C"])
        incompatible=flat(extra=b"/RF << /F [(x-other) 6 0 R] >>")
        answer=self.execute(incompatible,related("Y",b"two",catch=True),action("list"))
        self.assertIn("Error",answer[0])
        self.assertFalse(answer[1]["Modified"])

    def test_existing_f_only_group_has_no_spurious_unicode_key(self):
        for modern in (False,True):
            self.execute(flat(modern),related("idx",b"index"),save=True)
            self.validate(self.saved)
            spec=self.filespec()
            self.assertEqual(set(spec["/RF"]),{"/F"})
            self.assertEqual(spec["/RF"]["/F"][0],"x.idx")
            self.assertEqual(spec["/RF"]["/F"][1].get_object().get_data(),b"index")

    def test_related_output_obeys_embedded_encryption(self):
        from test_security_iso import standard, secure, aes_stream
        primary=b"COMPANION-MAIN-ONLY-TEST"
        other=b"COMPANION-DATA-ONLY-TEST"
        more=b"COMPANION-PLATE-ONLY-TEST"
        full,key=standard("reader")
        files,_=standard("reader",fields=b"/StmF /Identity /StrF /Identity /EFF /StdCF")
        for source in (secure(aes_stream(key,core.RED),{5:full}),secure(core.RED,{5:files})):
            self.execute(source,add("proof.eps",primary),related("C",other),create=True,password="reader",save=True)
            self.execute(self.saved,related("K",more),password="reader",save=True)
            for raw in (primary,other,more): self.assertNotIn(raw,self.saved)
            self.source.write_bytes(self.saved)
            info=subprocess.run([*core.CHECK,"inspect",self.source],capture_output=True,timeout=40,
                                env=dict(os.environ,FREESLATE_PDF_PASSWORD="reader"))
            self.assertEqual(info.returncode,0,info.stderr)
            members=json.loads(info.stdout)["Attachments"]
            self.assertEqual([x["Hash"] for x in members],
                             [hashlib.sha256(data).hexdigest().upper() for data in (primary,other,more)])
