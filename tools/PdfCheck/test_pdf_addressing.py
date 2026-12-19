"""Sections 7.5.2, 7.5.4 and 7.5.5, byte accounting and object visibility."""
import json
import struct
import subprocess
import unittest

from PIL import Image
import pymupdf as mu
import test_document as doc
import test_embedded_documents as embedded
import test_pdf as core
import test_validation as diag
from test_file_syntax import IDS, appendix, edition
from test_linear_session import article
from test_pdf_origin import stream_index


def beyond_size(modern, stream=False):
    items = {3:doc.page(b"/Resources << >>").replace(b"/Contents 4",b"/Contents 7"),
             5:b"null",6:b"<< /Title (Recorded) >>",7:core.stream(b"0 1 0 rg 0 0 120 90 re f")}
    if not stream:
        return diag.base(extra=items,v20=modern).replace(b"/Root 1 0 R",b"/Root 1 0 R /Info 6 0 R")
    body,pos = core.objects({1:core.CATALOG,2:core.PAGES,4:core.stream(core.RED),**items})
    pos[8] = len(body)
    rows = struct.pack(">BIH",0,0,65535)+b"".join(struct.pack(">BIH",1,pos[n],0) for n in range(1,9))
    head = b"/Type /XRef /Size 9 /Index [0 9] /Root 1 0 R /Info 6 0 R /W [1 4 2] "+(IDS if modern else b"")
    body += b"8 0 obj\n"+core.stream(rows,head)+b"\nendobj\nstartxref\n%d\n%%%%EOF\n"%pos[8]
    return edition(bytes(body),modern)


class TestPdfAddressing(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate
    audit = embedded.TestEmbeddedDocuments.audit

    def test_exact_row_start_and_line_lengths(self):
        for modern in (False,True):
            data = diag.base(v20=modern)
            # All three legal representations maintain 20 bytes per row.
            for eol in (b" \n",b" \r",b"\r\n"):
                rows = data.replace(b" n \n",b" n"+eol).replace(b" f \n",b" f"+eol)
                self.validate(rows)
            for space in (b" ",b"\t"):
                self.validate(data.replace(b"0 5\n",b"0 5"+space+b"\r",1),"XrefSubsection")
                self.assertNotIn("XrefRow",{e["Code"] for e in self.report["Issues"]})
            for before,after,code in [(b"0 5\n",b" 0 5\n","XrefSubsection"),
                    (b"0 5\n",b"0  5\n","XrefSubsection"),
                    (b"0 5\n",b"0\t5\n","XrefSubsection"),
                    (b"0 5\n",b"0 5\n ","XrefRow"),
                    (b" f \n",b" f \n\t","XrefRow"),
                    (b" n \n",b" n \n\n","XrefRow"),
                    (b" 00000 n ",b"\t00000 n ","XrefRow"),
                    (b" 65535 f ",b" 65535\tf ","XrefRow"),
                    (b" 00000 n ",b" 00000 n\t","XrefRow")]:
                with self.subTest(modern=modern,change=after):
                    self.validate(data.replace(before,after,1),code)
                    self.assertFalse(self.report["Recovered"])

    def test_reordered_ranges_zero_length_and_collision(self):
        for modern in (False,True):
            data = appendix(diag.base(v20=modern),[(5,b"(one)"),(6,b"(two)")],size=7)
            head,tail = data.rsplit(b"\nxref\n",1)
            rows,trailer = tail.split(b"trailer",1)
            a,b = rows[:24],rows[24:]
            self.assertEqual(len(b),24)
            build = lambda body:head+b"\nxref\n"+body+b"trailer"+trailer
            self.validate(build(b+a))
            self.validate(build(b+b"0 0\n"+a))
            self.validate(build(b+a+a),"DuplicateIndexEntry")
            self.validate(build(b+a.replace(b"5 1\n",b"5 1 \n")),"XrefSubsection")

    def test_above_declared_size_is_missing(self):
        for modern in (False,True):
            for stream in (False,True):
                data = beyond_size(modern,stream)
                key = b"/Size 9" if stream else b"/Size 8"
                broken = data.replace(key,b"/Size 5")
                with self.subTest(modern=modern,stream=stream):
                    self.assertEqual(self.inspect(data)["Title"],"Recorded")
                    self.assertEqual(self.render(data),(0,255,0))
                    self.validate(broken,"TrailerSize")
                    self.assertFalse(self.report["Recovered"])
                    self.assertFalse(self.inspect(broken)["Title"])
                    self.assertEqual(self.render(broken),(255,255,255))
                    # The definition is invalid even at equality. The explicit
                    # missing-object instruction in Table 15 uses 'greater'.
                    equal = data.replace(key,b"/Size 7")
                    self.validate(equal,"TrailerSize")
                    self.assertEqual(self.render(equal),(0,255,0))

    def test_smaller_trailer_does_not_restore_an_old_definition(self):
        for modern in (False,True):
            data = beyond_size(modern)
            revised = appendix(data,[(7,core.stream(core.RED))],extra=b"/Info 6 0 R",size=5)
            self.validate(revised,"RevisionSize","TrailerSize")
            self.assertFalse(self.inspect(revised)["Title"])
            self.assertEqual(self.render(revised),(255,255,255))

    def test_nested_pdf_after_long_preamble(self):
        children = [b"\x00"*12000+diag.base(v20=True),b"wrapper"*2000+stream_index()]
        report = self.audit(embedded.envelope(*children))
        self.assertEqual([d["Version"] for d in report["Documents"]],["2.0","2.0"])
        self.assertEqual([d["Bytes"] for d in report["Documents"]],list(map(len,children)))
        self.assertTrue(all(d["Outcome"]=="NoViolationsDetected" for d in report["Documents"]))

    def test_linearized_addresses_respect_stream_position(self):
        data = article(True)
        def read(prefix,name,offset):
            self.source.write_bytes(b"*"*offset+prefix+data)
            folder=self.out/name
            p=subprocess.run([*core.CHECK,"preview-session",self.source,folder,"3,3",f"--offset={offset}"],
                             capture_output=True,timeout=60)
            self.assertEqual(p.returncode,0,p.stderr)
            actual=json.loads(p.stdout)
            self.assertEqual(actual["Position"],offset)
            self.assertEqual(actual["Header"]["HeaderByteOffset"],len(prefix))
            self.assertEqual(actual["Header"]["FileLength"],len(data))
            reads=actual["Reads"]
            self.assertEqual((len(reads),sum(r["Length"] for r in reads)),
                             (actual["RangeRequests"],actual["BytesRead"]))
            end=0
            for r in sorted(reads,key=lambda x:x["Offset"]):
                self.assertGreaterEqual(r["Offset"],end)
                end=r["Offset"]+r["Length"]
            self.assertLessEqual(end,len(prefix)+len(data))
            first,last=actual["Results"]
            self.assertEqual(first["BytesRead"],last["BytesRead"])
            self.assertEqual(last["Plan"],[])
            with Image.open(folder/first["Image"]) as im,mu.open(stream=data,filetype="pdf") as control:
                self.assertTrue(im.convert("RGB").tobytes()==control[2].get_pixmap().samples)
            return actual
        reference=read(b"","ordinary",0)
        for length in (1,1020,1023,1024,1025,7169):
            prefix=b"!"*length
            self.validate(prefix+data)
            actual=read(prefix,str(length),311)
            self.assertEqual(actual["BytesRead"],reference["BytesRead"]+length)
            self.assertEqual(actual["Results"][0]["Plan"],
                 [dict(t,Offset=t["Offset"]+length) for t in reference["Results"][0]["Plan"]])
            self.source.write_bytes(prefix+data)
            p=subprocess.run([*core.CHECK,"preview",self.source,self.out/f"page-{length}.png","3"],capture_output=True,timeout=60)
            self.assertEqual(p.returncode,0,p.stderr)
            self.assertEqual(json.loads(p.stdout)["Header"]["HeaderByteOffset"],length)
