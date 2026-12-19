"""Table 32. Offline provenance for every public key, with no payload decryption."""
import json
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
import test_payload_wrapper as create
from test_access_rights import encrypted
from test_editions import example


def sample(second=b"z", *, bad=b"", version=b"2.0"):
    public=b"ABC.pdf"
    key=b"<"+second.hex().encode()+b">"
    return example(version, b"/Collection << /D (ABC.pdf) /View /H >> /Names << /EmbeddedFiles "
                   b"<< /Kids [5 0 R 6 0 R "+bad+b"] >> >> /AF [7 0 R]", extra={
        5: b"<< /Names [(ABC.pdf) 7 0 R] /Limits [(ABC.pdf) (ABC.pdf)] >>",
        6: b"<< /Names ["+key+b" 8 0 R] /Limits ["+key+b" "+key+b"] >>",
        7: b"<< /Type /Filespec /F ("+public+b") /EP << /Subtype /Standard >> "
           b"/AFRelationship /EncryptedPayload /EF << /F 9 0 R >> >>",
        8: b"<< /Type /Filespec /F (Other) /EF << /F 10 0 R >> >>",
        9: core.stream(b"opaque",b"/Type /EmbeddedFile"),
        10: core.stream(b"companion",b"/Type /EmbeddedFile")})


class TestPayloadPrivacy(unittest.TestCase):
    setUp = core.TestImport.setUp
    wrap = create.TestPayloadWrapper.wrap

    def audit(self, source, status, **request):
        self.source.write_bytes(source)
        result = subprocess.run([*core.CHECK,"payload-privacy",self.source],
            input=json.dumps(request).encode(),capture_output=True,timeout=30)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertNotIn(b"Confidential",result.stderr+result.stdout)
        self.assertNotIn(b"ABC.pdf",result.stderr+result.stdout)
        self.assertEqual(result.returncode,status,result.stderr[:180])
        if status==2:
            self.assertFalse(result.stdout)
            return
        report=json.loads(result.stdout)
        self.assertEqual(report["AllAccountedFor"],status==0)
        self.assertEqual(sum(report[k] for k in ["Derived","SuspectedCopies","Independent",
                                                "Unknown","WithoutSourceName"]),report["Inspected"])
        return report

    def test_existing_payload_exact_key_evidence_and_unconfirmed_aliases(self):
        a,b = b"ABC.pdf".hex(), b"z".hex()
        data = sample()
        private = "Confidential.pdf"
        for known,unknown in [([],2),([a],1),([b,a],0)]:
            report=self.audit(data,3 if unknown else 0,Original=private,Independent=known)
            self.assertEqual((report["Independent"],report["Unknown"]),(2-unknown,unknown))
        report=self.audit(data,1,Original=private,Independent=[a],Derived=[b])
        self.assertEqual(report["Derived"],1)
        self.assertEqual(self.audit(data,0,Nameless=True)["WithoutSourceName"],2)
        for args in (dict(Independent=[b,b]),dict(Independent=[a],Derived=[a]),
                     dict(Derived=["AA"]),dict(Derived=["not-a-key"]),dict(Nameless=True)):
            self.audit(data,2,Original=private,**args)

    def test_payload_companions_check_text_and_bytes_separately(self):
        for other in (b"other-Confidential.pdf", b"prefix-cOn%2566idential", b"prefix-Con_fi-den.tial",
                      b"\xfe\xff"+"Confidential".encode("utf-16-be")):
            result=self.audit(sample(other),1,Original="Confidential.pdf",
                              Independent=[b"ABC.pdf".hex(),other.hex()])
            self.assertEqual((result["SuspectedCopies"],result["Independent"]),(1,1))
        self.audit(sample(b"\xfe\xff\x00z"),2,Original="Confidential.pdf",Independent=[b"z".hex()])

    def test_wrapper_provenance_requires_unambiguous_name_tree(self):
        for data in (sample(b"ABC.pdf"),sample(bad=b"5 0 R"),sample(version=b"1.7"),
                     example(b"2.0"),sample().replace(b"/D (ABC.pdf)",b"/D (foo.pdf)")):
            self.audit(data,2,Original="Confidential.pdf")

    def test_encrypted_payload_checked_without_opening_inner_pdf(self):
        data=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_PRINT,example(b"2.0"))
        wrapped=self.wrap(data,"ABC.pdf")
        report=self.audit(wrapped,0,Original="Confidential.pdf",Independent=[b"ABC.pdf".hex()])
        self.assertEqual(report["Independent"],1)
        self.assertEqual(self.audit(wrapped,1,Original="ABC.pdf")["SuspectedCopies"],1)
