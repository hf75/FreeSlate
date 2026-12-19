"""Annex I.2 and I.3. Alert once, preserve page indices and leave other errors visible."""
import json
import os
import subprocess
import unittest

import test_pdf as core
import test_document as doc


def future_pages(version=b"2.1",*,catalog=b"",second=None,third=None,external=False,xobject=False):
    catalog=doc.catalog(catalog)
    pages=b"<< /Type /Pages /Kids [3 0 R 5 0 R 7 0 R 9 0 R] /Count 4 /MediaBox [0 0 120 90] >>"
    page=b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents %d 0 R >>"
    first=core.stream(b"BX 87 NewInstruction EX "+core.RED)
    unknown=core.stream(b"unknown",b"/Filter /ProprietaryCodec")
    last=core.stream(b"0 1 1 rg 0 0 120 90 re f",
                     b"/F << /Type /Filespec /F (external.bin) /V true >>" if external else b"")
    items={1:catalog,2:pages,3:page%4,4:first,5:page%6,6:second or unknown,
           7:page%8,8:third or unknown,9:page%10,10:last}
    if xobject:
        items[7]=items[7].replace(b"/Resources << >>",b"/Resources << /XObject << /F 11 0 R >> >>")
        items[8]=core.stream(b"/F Do "+core.RED)
        items[11]=core.stream(b"",b"/Type /XObject /Subtype /NewImage")
    return core.pdf(extra=items).replace(b"%PDF-1.7",b"%PDF-"+version,1)


class TestCompatibilityReader(unittest.TestCase):
    setUp=core.TestImport.setUp

    def read(self,data,*args,error=None,password=""):
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"--test-compatibility-read",self.source,*args],capture_output=True,
                            timeout=30,env={**os.environ,"FREESLATE_PDF_PASSWORD":password})
        self.assertEqual(self.source.read_bytes(),data)
        self.assertNotIn(b"ProprietaryCodec",proc.stdout+proc.stderr)
        if error is not None:
            self.assertEqual(proc.returncode,1,proc.stderr)
            self.assertEqual(proc.stdout,b"")
            self.assertIn(error,proc.stderr)
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        return json.loads(proc.stdout)

    def test_future_versions_only_report_first_unsupported_page(self):
        for version,catalog in [(b"2.1",b""),(b"3.0",b""),(b"1.7",b"/Version /3.0")]:
            result=self.read(future_pages(version,catalog=catalog))
            self.assertEqual(result["OpeningNotice"]["Reason"],"Version")
            self.assertEqual(result["FirstError"],dict(Reason="UnsupportedFeature",Page=2,Feature="Filter"))
            self.assertEqual(result["IncompletePageCount"],2)
            self.assertEqual([i["Rendered"] for i in result["Pages"]],[1,None,None,4,None])
            self.assertEqual([i["Complete"] for i in result["Pages"]],[True,False,False,True,False])
            self.assertEqual([i["Notice"] for i in result["Pages"]],[None,result["FirstError"],None,None,None])
        self.read(future_pages(), "--ordinary",error=b"NotSupportedException after 5 pages")
        self.read(future_pages(b"2.0"),error=b"NotSupportedException after 1 pages")

    def test_readable_parts_unknown_operator_and_compatibility_section(self):
        ignored=core.stream(b"BX BX 10 NewInstruction EX EX "+core.RED)
        partial=core.stream(b"NewInstruction "+core.RED)
        result=self.read(future_pages(second=ignored,third=partial))
        self.assertEqual(result["FirstError"],dict(Reason="UnsupportedFeature",Page=3,Feature="Operator"))
        self.assertEqual(result["IncompletePageCount"],1)
        self.assertEqual([p["Rendered"] for p in result["Pages"]],[1,2,3,4,2])
        self.assertEqual([p["Complete"] for p in result["Pages"]],[True,True,False,True,True])
        self.assertIsNone(self.read(future_pages(second=ignored,third=ignored))["FirstError"])
        unknown=self.read(future_pages(second=ignored,xobject=True))
        self.assertEqual(unknown["FirstError"],dict(Reason="UnsupportedFeature",Page=3,Feature="XObject"))

    def test_deferred_feature_notice_keeps_other_failures_visible(self):
        external=future_pages(external=True)
        for flag,kind in [("--io","IOException"),("--memory","OutOfMemoryException"),
                          ("--cancel","OperationCanceledException"),("--policy","NotSupportedException")]:
            self.read(external,flag,error=(kind+" after 3 pages").encode())
        self.read(future_pages(third=core.stream(b"wrong",b"/Filter /FlateDecode")),
                  error=b"InvalidDataException after 2 pages")
        self.read(future_pages(third=core.stream(b"x",b"/Filter /Crypt /DecodeParms << /Name /Private >>")),
                  error=b"NotSupportedException after 2 pages")

    def test_compatibility_notice_does_not_override_requirements_or_permissions(self):
        req=b"/Requirements [<< /S /EnableJavaScripts /Penalty 20 >>]"
        for version,kind in [(b"2.0","Requirements"),(b"2.1","VersionAndRequirements")]:
            result=self.read(future_pages(version,catalog=req))
            self.assertEqual(result["OpeningNotice"]["Reason"],kind)
            self.assertEqual(result["FirstError"]["Feature"],"Filter")
        blocked=req[:-1]+b" << /S /Unknown /Penalty 100 >>]"
        self.read(future_pages(b"2.0",catalog=blocked),error=b"NotSupportedException after 0 pages")
        import pymupdf as mu
        from test_access_rights import encrypted
        limited=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_PRINT,core.pdf())
        self.read(limited,password="reader",error=b"UnauthorizedAccessException after 0 pages")
