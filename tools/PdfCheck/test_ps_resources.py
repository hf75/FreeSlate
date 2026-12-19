"""ISO 32000-1 clause 8.8.2. Lexical evidence only, without interpreting a fragment."""
import json
import os
import subprocess
import unittest
import zlib

import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_ps_fragments as ps
from test_access_rights import encrypted


def sample(program, alternate=b"/SecretTrue findfont", spelling=ps.PS, modern=False):
    types = {7:(b"Type1",b"SecretOne"), 8:(b"TrueType",b"SecretTrue"),
             9:(b"Type0",b"SecretComposite"), 10:(b"Type1",b"SecretConflict"),
             11:(b"Type0",b"SecretConflict")}
    fonts = {number:b"<< /Type /Font /Subtype /"+sub+b" /BaseFont /"+base+b" >>"
             for number,(sub,base) in types.items()}
    terminal = core.stream(zlib.compress(program),spelling+b" /Level1 6 0 R /Filter /FlateDecode")
    form = b"/Type /XObject /Subtype /Form /BBox [0 0 1 1]"
    path = b"/XObject << /Direct 5 0 R /Outer 12 0 R /Empty 13 0 R >>"
    local = b"/Resources << /XObject << /Inner 5 0 R /Back 12 0 R /Fall 14 0 R >> /Font << /A 8 0 R >> >>"
    scope = b"/Font << /A 7 0 R /B 8 0 R /Alias 7 0 R /C 9 0 R /D 10 0 R /E 11 0 R >>"
    page = doc.page(b"/Resources << "+path+b" "+scope+b" /ProcSet [/PDF /Text] >>")
    return checks.base(b"q Q",{3:page,5:terminal,6:core.stream(alternate),**fonts,
                        12:core.stream(b"/Inner Do",form+b" "+local),
                        13:core.stream(b"",form+b" /Resources << >>"),
                        14:core.stream(b"/Direct Do",form)},modern)


class TestPostScriptResources(unittest.TestCase):
    setUp = core.TestImport.setUp

    def scan(self,data,*path,level=2,password="",fail=False,coverage="TextScanned"):
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"ps-resources",self.source,"1",str(level),*(path or ("Direct",))],
                            env=dict(os.environ,FREESLATE_PDF_PASSWORD=password),capture_output=True,timeout=30)
        self.assertEqual(self.source.read_bytes(),data)
        self.assertNotIn(b"Secret",proc.stdout+proc.stderr)
        if fail:
            self.assertEqual(proc.returncode,2)
            self.assertEqual(proc.stdout,b"")
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.report=json.loads(proc.stdout)
        self.assertEqual(self.report["Coverage"],coverage)
        self.assertIn("Static token matches",self.report["Scope"])
        return self.report["References"]

    def test_ps_lexical_basefont_and_resource_aliases(self):
        data=sample(b"/SecretOne findfont /SecretTrue 12 selectfont "
                    b"/SecretComposite /Font findresource /A findfont "
                    b"/SecretConflict findfont /SecretOutside findfont")
        hits=self.scan(data)
        self.assertEqual([r["Match"] for r in hits],["AllowedBaseFont","AllowedBaseFont","OtherListedFont",
                         "ResourceKeyOnly","AmbiguousBaseFont","NoListedBaseFont"])
        self.assertEqual([r["FontObjectNumber"] for r in hits],[7,8,9,None,None,None])
        self.assertEqual([r["FontSubtype"] for r in hits[:3]],["Type1","TrueType","Type0"])
        self.assertEqual([r["Operator"] for r in hits[:3]],["findfont","selectfont","findresource"])
        self.assertEqual((self.report["ObjectNumber"],self.report["ProgramObjectNumber"]),(5,5))

    def test_ps_lexical_form_scopes_and_selected_alternative(self):
        data=sample(b"/SecretOne findfont",spelling=ps.FORM)
        self.assertEqual(self.scan(data,"Outer","Inner")[0]["Match"],"NoListedBaseFont")
        self.assertTrue(self.report["UsesFormSubtype"])
        self.assertFalse(self.report["UsesLevel1"])
        self.assertEqual(self.scan(data,"Outer","Inner",level=1)[0]["FontObjectNumber"],8)
        self.assertEqual((self.report["ProgramObjectNumber"],self.report["UsesLevel1"]),(6,True))
        self.assertEqual(self.scan(data,"Outer","Fall","Direct")[0]["FontObjectNumber"],7)
        for path in (("Empty","Direct"),("Outer","Back","Inner"),("Direct","Direct"),("Outer",)):
            with self.subTest(path=path):
                self.scan(data,*path,fail=True)

    def test_ps_lexical_delimiters_and_computed_operands(self):
        body=(b"% /SecretComposite findfont\r\n(escaped (nested) \\) findfont) pop "
              b"<2f5365637265742066696e64666f6e74> pop <~findfont~> pop "
              b"(Secret\\117ne) % comment\nfindfont "
              b"<53656372657454727565>findfont /Secret#4Fne findfont "
              b"{ /SecretComposite findfont } /SecretOne cvn findfont //SecretOne findfont "
              b"/SecretTrue [1 0 0 1 0 0] selectfont")
        hits=self.scan(sample(body))
        self.assertEqual([r["Match"] for r in hits],["AllowedBaseFont","AllowedBaseFont","NoListedBaseFont",
                         "OtherListedFont","IndirectOperand","IndirectOperand","IndirectOperand"])
        self.assertEqual(hits[0]["Offset"],body.index(b"\nfindfont")+1)
        self.assertEqual([r["ProcedureDepth"] for r in hits],[0,0,0,1,0,0,0])

    def test_ps_lexical_procset_references(self):
        hits=self.scan(sample(b"/Text /ProcSet findresource /ImageB /ProcSet resourcestatus "
                              b"/SecretProc /ProcSet findresource /PDF where /Text load "
                              b"/SecretProc cvn /ProcSet findresource key cat findresource"))
        self.assertEqual([r["Match"] for r in hits],["PdfProcedureSetName","PdfProcedureSetName",
                         "OtherProcedureSet","PdfProcedureSetName","PdfProcedureSetName",
                         "IndirectOperand","IndirectCategory"])
        self.assertEqual([r["DeclaredProcedureSet"] for r in hits],[True,False,False,True,True,None,None])
        self.assertEqual(hits[-1]["Category"],"Resource")

    def test_ps_lexical_stops_at_opaque_data_and_limits(self):
        for barrier,status in ((b"\x80","OpaqueInput"),(b"currentfile","OpaqueInput"),
                               (b"%%BeginData: 42\n","OpaqueInput"),(b"%%BeginBinary: 42\n","OpaqueInput"),
                               (b"(","UnterminatedLiteral"),(b"<~","UnterminatedLiteral"),
                               (b"<03!","InvalidHexString"),(b"}","UnbalancedProcedure"),
                               (b"/"+b"x"*4097,"InspectionLimit")):
            with self.subTest(status=status):
                hits=self.scan(sample(b"/SecretTrue findfont "+barrier+b" /SecretComposite findfont"),coverage=status)
                self.assertEqual([r["FontObjectNumber"] for r in hits],[8])
        hits=self.scan(sample(b"/A findfont "*2049),coverage="InspectionLimit")
        self.assertEqual(len(hits),2048)

    def test_ps_resource_rights_and_edition_boundaries(self):
        data=sample(b"/SecretOne findfont")
        self.scan(sample(b"",modern=True),fail=True)
        self.scan(data,level=4,fail=True)
        secured=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_PRINT,data)
        for level in (1,3):
            self.scan(secured,level=level,password="reader",fail=True)
            self.assertEqual(self.scan(secured,level=level,password="owner")[0]["Match"],"AllowedBaseFont")
