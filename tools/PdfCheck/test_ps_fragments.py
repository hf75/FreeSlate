"""Legacy XObject selection without passing any program to an interpreter."""
import base64
import json
import os
import subprocess
import unittest
import zlib

import pymupdf as mu
import test_pdf as core
import test_graphics_resources as resources
from test_access_rights import encrypted

MAIN=b"% not a PDF content stream\r\n\x00\xff\x80(\r\n) pop\n"+bytes(range(256))
FIRST=b"% language level one\n\x00\r\x1a\xff%%EOF\r"
PS=b"/Type /XObject /Subtype /PS"
FORM=b"/Subtype /Form /Subtype2 /PS"


def program(kind=PS,alternate=b"6 0 R",modern=False,main=MAIN,level1=FIRST):
    entry=core.stream(zlib.compress(main),kind+b" /Filter /FlateDecode /Level1 "+alternate)
    stream=core.stream(level1.hex().encode()+b">",b"/Filter /ASCIIHexDecode")
    return resources.resource(entry,modern=modern,extra={6:stream})


class TestPostScriptFragments(unittest.TestCase):
    setUp=core.TestImport.setUp

    def fragment(self,data,target,fail=False,password="",index=5):
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"ps-fragment",self.source,str(index),str(target)],
                            env=dict(os.environ,FREESLATE_PDF_PASSWORD=password),capture_output=True,timeout=30)
        self.assertEqual(self.source.read_bytes(),data)
        if fail:
            self.assertNotEqual(proc.returncode,0)
            self.assertEqual(proc.stdout,b"")
            self.assertNotIn(MAIN,proc.stderr)
            return proc.stderr
        self.assertEqual(proc.returncode,0,proc.stderr)
        result=json.loads(proc.stdout)
        self.assertEqual(result["ObjectNumber"],index)
        return (result["ProgramObjectNumber"],result["UsesFormSubtype"],result["UsesLevel1"],
                base64.b64decode(result["Bytes"],validate=True))

    def test_select_postscript_xobject_and_level_one_bytes_without_interpretation(self):
        for kind in (PS,FORM):
            for target in (1,2,3):
                prefer=target==1
                self.assertEqual(self.fragment(program(kind),target),
                                 (6 if prefer else 5,kind==FORM,prefer,FIRST if prefer else MAIN))
            self.assertEqual(self.fragment(program(kind,b"null"),1),(5,kind==FORM,False,MAIN))

    def test_postscript_is_not_a_form_program_or_a_pdf20_xobject(self):
        for bad in (b"/Subtype /Form",b"/Type /Other /Subtype /PS",b"/Subtype /Image"):
            self.fragment(program(bad),2,True)
        for level in (0,4):
            self.fragment(program(),level,True)
        self.fragment(program(modern=True),3,True)
        self.fragment(program(),3,True,index=6)
        self.fragment(program(alternate=b"(bad)"),1,True)
        self.assertEqual(self.fragment(program(alternate=b"(bad)"),2)[3],MAIN)
        # Neither an unsupported filter nor corrupt data on the unselected
        # branch should lead to interpreting the other program.
        item=core.stream(b"",PS+b" /Filter /Unknown /Level1 6 0 R")
        data=resources.resource(item,extra={6:core.stream(FIRST)})
        self.assertEqual(self.fragment(data,1)[3],FIRST)
        self.fragment(data,2,True)

    def test_postscript_fragment_respects_extraction_rights_on_both_branches(self):
        data=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_PRINT,program())
        for target in (1,3):
            self.fragment(data,target,True,"reader")
            self.assertEqual(self.fragment(data,target,password="owner")[3],FIRST if target==1 else MAIN)
