"""ISO 32000-2 Table 32. Provenance with independently issued names."""
import base64
from io import BytesIO
import json
import subprocess
import unittest

from pypdf import PdfReader

import test_pdf as core
import test_payload_origin as origin
import test_payload_privacy as privacy


class TestIndependentPayload(unittest.TestCase):
    setUp=origin.TestPayloadOrigin.setUp
    audit=privacy.TestPayloadPrivacy.audit
    cover=origin.TestPayloadOrigin.cover

    def test_receipt_requires_exact_wrapper_and_no_caller_alias(self):
        names=set()
        self.source.write_bytes(self.data)
        for i,mode in enumerate(("memory","file","forward","buffered","memory","file")):
            name=["Confidential.pdf","payload.pdf","pdf","A","Staged.pdf",None][i]
            output=self.out/f"issued-{i}.pdf"
            request=dict(Independent=True,Original=name,Nameless=name is None)
            proc=subprocess.run([*core.CHECK,"--test-payload-source",self.source,output,mode],
                                input=json.dumps(request).encode(),capture_output=True,timeout=35)
            self.assertEqual((proc.returncode,proc.stdout,proc.stderr),(0,b"",b""))
            document=PdfReader(BytesIO(output.read_bytes()),strict=True)
            catalog=document.root_object
            key,ref=catalog["/Names"]["/EmbeddedFiles"]["/Names"]
            self.assertRegex(key,r"^[0-9a-z]{32}(\.pdf)?$")
            self.assertEqual(catalog["/Collection"]["/D"],key)
            self.assertEqual([ref.get_object()[s] for s in ("/F","/UF")],[key,key])
            self.assertEqual(ref.get_object()["/EF"]["/F"].get_data(),self.data)
            if name:
                self.assertNotIn(name.casefold(),key.casefold())
            self.assertNotIn(key,names)
            names.add(key)
        for bad in ({},{"Original":"x.pdf","Alias":"accepted.pdf"},{"Nameless":True,"Legacy":True},
                    {"Original":"y.pdf","Cancel":True}):
            output=self.out/"refused.pdf"
            proc=subprocess.run([*core.CHECK,"--test-payload-source",self.source,output,"memory"],
                                input=json.dumps(dict(bad,Independent=True)).encode(),capture_output=True,timeout=35)
            self.assertEqual(proc.returncode,2,proc.stderr)
            self.assertFalse(output.exists())
        self.assertEqual(self.source.read_bytes(),self.data)

    def test_independent_publication_does_not_replace_an_existing_file(self):
        self.source.write_bytes(self.data)
        result=self.out/"wrapper.pdf"
        for attempt in range(2):
            proc=subprocess.run([*core.CHECK,"payload-independent",self.source,result],
                                capture_output=True,timeout=35)
            if not attempt:
                self.assertEqual(proc.returncode,0,proc.stderr)
                wrapper=result.read_bytes()
                self.assertIn(self.data,wrapper)
            else:
                self.assertEqual(proc.returncode,2)
                self.assertEqual(result.read_bytes(),wrapper)

    def test_mismatched_subtree_bounds_cannot_hide_a_private_key(self):
        # Alter only Limits and keep the original byte offsets intact.
        for bad in (b"/Limits [(Private) (ABC.pdf)]",b"/Limits [(ABC.pdf) (Private)]",
                    b"/OtherX [(ABC.pdf) (ABC.pdf)]"):
            data=privacy.sample().replace(b"/Limits [(ABC.pdf) (ABC.pdf)]",bad)
            self.audit(data,2,Original="Private",Independent=[b"ABC.pdf".hex(),b"z".hex()])
        self.audit(privacy.sample(b"0"),2,Nameless=True)
        self.audit(privacy.sample(),0,Nameless=True)

    def test_companion_key_utf16_encodings_and_nested_escapes(self):
        encoded=["%"+("25"*n)+"43onfidential" for n in (5,16,24)]
        for codec in ("utf-16-be","utf-16-le"):
            raw="Confidential".encode(codec)
            encoded.extend([raw.hex(),base64.b64encode(raw).decode().rstrip("=")])
        for candidate in encoded:
            with self.subTest(candidate=candidate[:12]):
                public=("z-"+candidate+".pdf").encode()
                report=self.audit(privacy.sample(public),1,Original="Confidential.pdf",
                                  Independent=[b"ABC.pdf".hex(),public.hex()])
                self.assertEqual(report["SuspectedCopies"],1)
                self.cover("memory","Confidential.pdf",public.decode(),error="ArgumentException")
