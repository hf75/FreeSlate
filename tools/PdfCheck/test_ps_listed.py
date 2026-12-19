"""ISO 32000-1 8.8.2. The optional checked read never executes PostScript."""
import json
import os
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
from test_ps_resources import sample
from test_access_rights import encrypted
import test_ps_resources as support


class TestListedFonts(unittest.TestCase):
    setUp = core.TestImport.setUp
    scan = support.TestPostScriptResources.scan

    def checked(self,data,accept,*path,level=2,password=""):
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"ps-listed",self.source,"1",str(level),*(path or ("Direct",))],
                            capture_output=True,timeout=35,env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(),data)
        self.assertNotIn(b"Secret",proc.stdout+proc.stderr)
        self.assertEqual(proc.returncode,0 if accept else 2,proc.stderr)
        if accept:
            return json.loads(proc.stdout)
        self.assertFalse(proc.stdout)

    def test_checked_ps_selects_and_binds_the_exact_program(self):
        drawing=(b"% /SecretComposite findfont\n/SecretOne findfont 10 scalefont setfont "
                 b"1 5 moveto (SecretComposite findfont) show (text) stringwidth rmoveto "
                 b"(SecretTrue) cvn dup findfont exch pop setfont (abc) show")
        alternate=b"<53656372657454727565> cvn findfont pop"
        data=sample(drawing,alternate)
        self.scan(data)
        self.assertTrue(self.report["MatchesListedFontPolicy"])
        self.assertEqual(self.checked(data,True),dict(ProgramObjectNumber=5,Length=len(drawing)))
        self.checked(data,False,"Outer","Inner")
        self.assertEqual(self.checked(data,True,"Outer","Inner",level=1),
                         dict(ProgramObjectNumber=6,Length=len(alternate)))
        self.checked(data,True,"Outer","Fall","Direct")
        self.checked(sample(drawing,b"/SecretComposite findfont"),False,level=1)

    def test_checked_ps_refuses_unknown_dataflow_and_other_fonts(self):
        for body in (b"/SecretComposite findfont",b"/SecretConflict findfont",b"/A findfont",
                     b"/SecretUnknown findfont",b"{ /SecretComposite findfont }",b"//exec",
                     b"currentfile",b"<~z~> cvn findfont",b"%%BeginData: 5\nhello",
                     b"/findfont {} def /SecretOne findfont",b"(SecretOne) cvx exec",
                     b"<2f> exec",b"/SecretOne 14 selectfont",b"/SecretOne /Font findresource",
                     b"/SecretOne setfont",b"(text) show",b"findfont",b"1 "+b"dup "*128,
                     b"/SecretOne findfont pop "*2049):
            with self.subTest(start=body[:20]):
                self.checked(sample(body),False)
        self.checked(sample(b"1 0 moveto 1 1 lineto stroke"),True)
        self.checked(sample(b"/SecretOne findfont",modern=True),False)
        secured=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_PRINT,sample(b"/SecretOne findfont"))
        self.checked(secured,False,password="reader")
        self.checked(secured,True,password="owner")

    def test_ps_slice_and_rotation_are_candidates_only(self):
        data=sample(b"(PrefixSecretComposite!) 6 15 getinterval cvn findfont pop "
                    b"/SecretOne /SecretTrue /SecretComposite 3 -1 roll findfont pop "
                    b"3 4 getinterval findfont")
        self.scan(data)
        refs=self.report["DerivedReferences"]
        self.assertEqual([x["FontObjectNumber"] for x in refs],[9,7])
        self.assertEqual(refs[0]["Match"],"OtherListedFont")
        self.assertFalse(self.report["MatchesListedFontPolicy"])
        self.checked(data,False)
