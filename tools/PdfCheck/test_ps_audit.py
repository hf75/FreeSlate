"""ISO 32000-1, 8.8.2. Check both language-level sources without execution."""
import json
import os
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
from test_access_rights import encrypted
from test_validation import base
import test_document as doc


def programs(source, other=None, *, two_scopes=False, many=False, modern=False):
    a=b"/XObject 5 0 R /Font << /F 6 0 R >> /ProcSet [/Text]"
    page=doc.page(b"/Resources << "+a+b" >>")
    resource=b"<< /P 7 0 R >>"
    if many:
        resource=b"<< "+b" ".join(b"/P%d %d 0 R"%(n,n) for n in range(10,76))+b" >>"
    attrs=b"/Type /XObject /Subtype /PS"+(b" /Level1 8 0 R" if other is not None else b"")
    items={3:page,5:resource,6:b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
           7:core.stream(source,attrs)}
    if other is not None:
        items[8]=core.stream(other)
    if two_scopes or many:
        items.setdefault(8,b"null")
        # A second form references the SAME XObject map under a new font scope.
        items[9]=core.stream(b"",b"/Subtype /Form /BBox [0 0 1 1] /Resources << /XObject 5 0 R >>")
    if many:
        for i in range(10,76):
            items[i]=core.stream(source,attrs)
    return base(b"q Q",items,modern)


class TestPostScriptAudit(unittest.TestCase):
    setUp=core.TestImport.setUp

    def findings(self,data,password=""):
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"validate",self.source],capture_output=True,timeout=35,
                            env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertIn(proc.returncode,(0,1))
        self.assertEqual(self.source.read_bytes(),data)
        self.assertNotIn(b"Confidential",proc.stdout+proc.stderr)
        self.report=json.loads(proc.stdout)
        return {r["Code"]:r["ObjectNumber"] for r in self.report["PortabilityAdvice"]
                if r["Clause"]=="8.8.2" and r["Code"].startswith("PostScript")}

    def test_static_program_policy_distinguishes_level_and_procedure_set(self):
        clean=b"/Helvetica dup findfont pop 22 selectfont"
        self.assertEqual(self.findings(programs(clean)),{})
        findings=self.findings(programs(clean,b"(Text) cvn /ProcSet findresource"))
        self.assertEqual(findings,{"PostScriptProcedureSet":8})
        self.assertEqual(self.findings(programs(b"currentfile /Text load")),{"PostScriptUnresolved":7})
        self.assertEqual(self.findings(programs(b"/Confidential findfont")),{"PostScriptUnresolved":7})
        self.assertIn("PostScriptUnresolved",self.findings(programs(clean,two_scopes=True)))

    def test_static_program_policy_other_font_kinds_are_advisory(self):
        # The Type0 declaration is a minimal fixture, independently of any
        # font dictionary diagnostics. The lookup is in an unevaluated body.
        source=programs(b"{ /Helvetica dup findfont }").replace(b"/Subtype /Type1",b"/Subtype /Type0")
        self.assertEqual(self.findings(source),{"PostScriptFontKind":7})
        self.assertNotIn("PostScriptFontKind",{r["Code"] for r in self.report["Issues"]})
        self.assertFalse(self.findings(programs(b"/Text load",modern=True)))
        self.assertIn("xobject.postscript",{r["Code"] for r in self.report["Issues"]})

    def test_static_program_audit_respects_permissions_and_budget(self):
        source=programs(b"(Text) cvn load")
        secured=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_PRINT,source)
        self.assertEqual(set(self.findings(secured,"reader")),{"PostScriptScanRights"})
        self.assertEqual(set(self.findings(secured,"owner")),{"PostScriptProcedureSet"})
        self.assertIn("PostScriptScanLimit",self.findings(programs(b"/Helvetica findfont",many=True)))
