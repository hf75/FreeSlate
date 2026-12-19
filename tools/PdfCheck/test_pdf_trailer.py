"""Table 15 and the different rules for PDF 1.7 and 2.0 trailer dictionaries."""
import re
import unittest

import test_pdf as core
import test_security_iso as secure
import test_incremental_copy as copies
import test_validation as diag
import test_revisions as revisions
from test_file_syntax import appendix
from test_pdf_origin import stream_index
from test_rotation_revision import startxref


def local_prev(modern=False,value=None):
    original=diag.base(v20=modern)
    location=startxref(original)
    update=appendix(original,[(4,core.stream(b"0 1 0 rg 0 0 120 90 re f")),
                              (5,str(location).encode() if value is None else value)])
    return update.replace(b"/Prev %d"%location,b"/Prev 5 0 R")


class TestPdfTrailer(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=diag.TestValidation.validate
    history=revisions.TestRevisions.history

    def test_local_previous_offset_is_resolved_in_its_own_table(self):
        for modern in (False,True):
            source=local_prev(modern)
            self.validate(source,*(["TrailerOffset"] if modern else []))
            self.assertFalse(self.report["Recovered"])
            self.assertEqual(self.render(source),(0,255,0))
            before,after=self.history(source)["Revisions"]
            self.assertEqual(before["CrossReferenceOffset"],startxref(diag.base(v20=modern)))
            self.assertEqual(after["CrossReferenceOffset"],startxref(source))
        # Change the integer in the newest revision. The intermediate
        # directory still has its own independent definition of object 5.
        latest=appendix(local_prev(),[(5,b"0")])
        self.validate(latest)
        self.assertEqual(len(self.history(latest)["Revisions"]),3)
        self.assertEqual(self.render(latest),(0,255,0))

    def test_previous_offset_requires_a_local_integer(self):
        for bad in (b"[]",b"1.0",b"6 0 R",b"-1",b"(123)"):
            with self.subTest(value=bad):
                self.validate(local_prev(value=bad),"TrailerOffset")
        self.validate(local_prev().replace(b"/Prev 5 0 R",b"/Prev 5 1 R"),"TrailerOffset")
        self.validate(local_prev().replace(b"/Prev 5 0 R",b"/Prev 8 0 R"),"TrailerOffset")

    def test_second_class_trailer_exception_is_edition_specific(self):
        for modern in (False,True):
            data=diag.base(v20=modern)
            entry=lambda key:data.replace(b"/Root 1 0 R",b"/Root 1 0 R /"+key+b" (text)")
            self.validate(entry(b"XXPrivate"),"DeveloperTrailerKey")
            for key in ([b"pdfa_Document",b"pdfa:Document"] if modern else [b"pdfa_Document"]):
                with self.subTest(key=key,modern=modern):
                    self.validate(entry(key),*([] if modern else ["DeveloperTrailerKey"]))
                    issues=[i for i in self.report["Issues"]+self.report["PortabilityAdvice"] if i["Code"]=="DeveloperTrailerKey"]
                    self.assertEqual([x["Severity"] for x in issues],["Advice"] if modern else ["Error"])
                    name,=self.report["DeveloperNames"]
                    self.assertEqual((name["Role"],name["Class"]),("FileTrailer","Second"))
        mixed=entry(b"pdfa_Document").replace(b"/Root 1 0 R",b"/Root 1 0 R /XXMore 1")
        self.validate(mixed,"DeveloperTrailerKey")

    def test_end_marker_and_startxref_lines(self):
        for data in (diag.base(),diag.base(v20=True),stream_index()):
            at=startxref(data)
            head=data[:data.rindex(b"startxref")]
            tail=b"startxref\n%d\n%%%%EOF"%at
            for line,end in [(b"\r",b""),(b"\r\n",b"\r\n"),(b"\n",b"\r")]:
                self.validate(head+tail.replace(b"\n",line)+end)
            for changed in (tail.replace(b"\n",b"\n\n",1),tail.replace(b"\n",b"\n ",1),
                            tail.replace(b"\n",b" \n",1),tail.replace(b"\n%%",b" \n%%")):
                self.validate(head+changed,"StartXrefLines")
            self.validate(head+tail+b"\n\n","EndOfFile")
            self.validate(head+tail+b"x","EndOfFile")
            self.validate(head+re.sub(b"[0-9]+",str(at-1).encode(),tail),"StartXrefOffset")

    def test_trailer_direct_size_and_indirect_root(self):
        for modern in (False,True):
            source=diag.base(extra={5:b"6"},v20=modern)
            self.validate(source)
            self.validate(source.replace(b"/Size 6",b"/Size 5 0 R"),"TrailerSize")
            self.validate(source.replace(b"/Root 1 0 R",b"/Root "+core.CATALOG),"TrailerRoot")
            self.validate(source.replace(b"/Root 1 0 R",b"/Root 1 0 R /XRefStm 5 0 R"),"TrailerOffset")

    def test_encrypted_trailer_id_errors_survive_failed_authentication(self):
        cfg,key=secure.standard("reader")
        identifier=secure.string(b"test-security-id")
        pair=b"/ID ["+identifier+b" "+identifier+b"]"
        for data in (secure.legacy(b"reader",b"owner"),secure.secure(secure.aes_stream(key,core.RED),{5:cfg})):
            self.assertIn(pair,data)
            report=copies.TestIncrementalCopy.validate(self,data,"reader")
            self.assertEqual(report["Outcome"],"NoViolationsDetected")
            for replacement,code in [(b"","MissingFileId"),(b"/ID 6 0 R","IndirectFileId"),
                    (b"/ID [6 0 R "+identifier+b"]","IndirectFileId"),
                    (b"/ID ["+identifier+b" 6 0 R]","IndirectFileId"),
                    (b"/ID ["+identifier+b"]","FileId"),(b"/ID [/A /B]","FileId")]:
                with self.subTest(data=data[:8],replacement=replacement):
                    broken=data.replace(pair,replacement)
                    report=copies.TestIncrementalCopy.validate(self,broken,"wrong")
                    findings={i["Code"] for i in report["Issues"]}
                    self.assertIn(code,findings)
                    self.assertIn("CredentialsRequired",findings)
                    self.assertEqual(report["PagesExamined"],0)

    def test_file_id_storage_and_shape_on_clear_documents(self):
        ident=secure.string(b"0123456789abcdef")
        pair=b"["+ident+b" "+ident+b"]"
        for modern in (False,True):
            data=diag.base(extra={5:pair,6:ident})
            if modern:data=data.replace(b"%PDF-1.7",b"%PDF-2.0")
            for value in (pair,b"5 0 R",b"[6 0 R "+ident+b"]"):
                self.validate(data.replace(b"/Root 1 0 R",b"/Root 1 0 R /ID "+value))
            self.validate(data.replace(b"/Root 1 0 R",b"/Root 1 0 R /ID [<abcd> 8]"),"FileId")
