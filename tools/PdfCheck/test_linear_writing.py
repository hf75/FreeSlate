"""Write new static linearized revisions. Check bytes independently of hint decoding."""
import json
import os
import re
import struct
import subprocess
import unittest

import pymupdf

import test_pdf as core
import test_linear_layout as layout
import test_validation as diag


def late_shared_source():
    def page(contents):
        return (b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 120 90] "
                b"/Resources << /ExtGState << /G << /ca 0.375 >> >> >> "
                b"/Contents %d 0 R >>"%contents)
    return core.pdf(extra={2:b"<< /Type /Pages /Count 3 /Kids [3 0 R 5 0 R 7 0 R] >>",
                           3:page(4),5:page(6),6:core.stream(b"/G gs 0 1 0 rg 0 0 120 90 re f"),
                           7:page(8),8:core.stream(b"/G gs 0 0 1 rg 0 0 120 90 re f")})


class TestLinearWriting(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    preview = layout.TestLinearLayout.preview

    def write(self, data, *options):
        self.source.write_bytes(data)
        target = self.out / f"new-{len(list(self.out.glob('new-*.pdf')))}.pdf"
        result = subprocess.run([*core.CHECK,"linear-copy",self.source,target,*options],
                                capture_output=True,timeout=60)
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(result.returncode,0,result.stderr)
        self.target = target
        return target.read_bytes()

    def positions(self, data, first, count):
        match = re.search(rb"(\d+) 0 obj\n<< /Linearized 1\.0 /L (\d+) /H \[(\d+) (\d+)\] "
                          rb"/O (\d+) /E (\d+) /N (\d+) /T (\d+) /P (\d+) >>\nendobj\n",data[:1024])
        self.assertIsNotNone(match)
        split,size,hint,length,opening,end,n,table,p = map(int,match.groups())
        self.assertEqual((size,n,p),(len(data),count,first-1))
        front = match.end()
        self.assertTrue(data.endswith(b"startxref\n%d\n%%%%EOF\n"%front))
        main = int(re.search(rb"/Prev (\d+)",data[front:hint])[1])
        self.assertEqual(data[main:table+1],b"xref\n0 %d\n"%split)
        self.assertEqual(data[table+1:table+21],b"0000000000 65535 f \n")
        rows = {}
        for at,begin in ((front,split),(main,0)):
            header,subsection,_ = data[at:].split(b"\n",2)
            self.assertEqual(header,b"xref")
            a,b = map(int,subsection.split())
            self.assertEqual(a,begin)
            start = at+len(header)+len(subsection)+2
            for i in range(b):
                row = data[start+i*20:start+i*20+20]
                if a+i==0:
                    continue
                self.assertEqual(row[10:],b" 00000 n \n")
                pos = int(row[:10])
                self.assertTrue(data[pos:].startswith(b"%d 0 obj\n"%(a+i)))
                rows[a+i] = pos
            self.assertTrue(data[start+b*20:].startswith(b"trailer\n"))
        self.assertEqual(sorted(rows),list(range(1,len(rows)+1)))
        self.assertEqual((rows[len(rows)],rows[opening],rows[1]),(hint,hint+length,end))
        primary = data[hint:hint+length]
        self.assertTrue(primary.endswith(b"\nendstream\nendobj\n"))
        head,body = primary.split(b"\nstream\n")
        self.assertEqual(struct.unpack_from(">I",body,4)[0],hint)
        s = int(re.search(rb"/S (\d+)",head)[1])
        shared,position,entries,total = struct.unpack_from(">IIII",body,s)
        self.assertGreaterEqual(entries,1)
        self.assertGreaterEqual(total,entries)
        if shared:
            self.assertEqual(position+length,rows[shared])
        return rows

    def test_linearized_static_prefix_and_main_index(self):
        for options in ((),("--pdf20",)):
            data = self.write(core.pdf(),*options)
            self.assertTrue(data.startswith(b"%PDF-2.0" if options else b"%PDF-1.7"))
            self.positions(data,1,1)
            self.validate(data)
            self.assertEqual(self.report["RevisionCount"],1)
            self.assertFalse(self.report["Recovered"])
            with pymupdf.open(stream=data,filetype="pdf") as control:
                self.assertFalse(control.is_repaired)
                self.assertEqual(control[0].get_pixmap().pixel(50,40),(255,0,0))

    def test_linearized_static_noninitial_page_and_dependencies(self):
        original = layout.layout()
        for modern in (False,True):
            data = self.write(original,"--open","2","--pages","3,2,1,3",*(["--pdf20"] if modern else []))
            rows = self.positions(data,2,4)
            self.validate(data)
            result = subprocess.run([*core.CHECK,"hints",self.target],capture_output=True,timeout=30)
            self.assertEqual(result.returncode,0,result.stderr)
            hints = json.loads(result.stdout)
            self.assertEqual(len(hints["Pages"]),4)
            self.assertEqual("I" in hints["DocumentGroups"],not modern)
            self.assertFalse(hints["Pages"][1]["Group"]["SharedIds"])
            self.assertTrue(any(p["Group"]["SharedIds"] for p in hints["Pages"]))
            for page in hints["Pages"]:
                group = page["Group"]
                self.assertEqual(group["Offset"],rows[group["FirstObject"]])
                start = group["Offset"]+page["ContentOffset"]
                payload = data[start:start+page["ContentLength"]]
                self.assertIn(b"\nstream\n",payload)
                self.assertTrue(payload.endswith(b"\nendstream\nendobj\n"))
                self.assertEqual(page["Numerators"],[0]*len(group["SharedIds"]))
            with pymupdf.open(stream=original,filetype="pdf") as source, \
                    pymupdf.open(stream=data,filetype="pdf") as control:
                self.assertFalse(control.is_repaired)
                for target,initial in enumerate((3,2,1,3),1):
                    self.assertEqual(control[target-1].get_pixmap().samples,source[initial-1].get_pixmap().samples)
                for page in (None,1,4):
                    self.assertEqual(self.preview(data,page)["Number"],page or 2)
                    self.assertEqual(self.samples,control[(page or 2)-1].get_pixmap().samples)

    def test_linearized_static_shared_section(self):
        for options in ((),("--pdf20",)):
            data = self.write(late_shared_source(),*options)
            self.positions(data,1,3)
            self.validate(data)
            result = subprocess.run([*core.CHECK,"hints",self.target],capture_output=True,timeout=30)
            self.assertEqual(result.returncode,0,result.stderr)
            hints = json.loads(result.stdout)
            first = hints["FirstPageGroupCount"]
            self.assertLess(first,len(hints["SharedGroups"]))
            self.assertGreaterEqual(first,1)
            for page in hints["Pages"][1:]:
                self.assertIn(first,page["Group"]["SharedIds"])
                self.assertTrue(any(i<first for i in page["Group"]["SharedIds"]))
            self.assertEqual(self.preview(data,3)["Number"],3)
            with pymupdf.open(stream=data,filetype="pdf") as control:
                expected = control[2].get_pixmap().pixel(50,40)
            actual = self.samples[(40*120+50)*3:][:3]
            self.assertLessEqual(max(abs(a-b) for a,b in zip(actual,expected)),1)

    def test_linearized_static_deferred_image(self):
        import random
        pixels = random.Random(137).randbytes(120*90*3)
        source = core.pdf(extra={
            2:b"<< /Type /Pages /Count 2 /Kids [3 0 R 5 0 R] /MediaBox [0 0 120 90] >>",
            5:b"<< /Type /Page /Parent 2 0 R /Resources << /XObject << /Tile 7 0 R >> >> /Contents 6 0 R >>",
            6:core.stream(b"q 120 0 0 90 0 0 cm /Tile Do Q"),
            7:core.stream(pixels,b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB "
                                  b"/Width 120 /Height 90 /BitsPerComponent 8")})
        data = self.write(source,"--pdf20")
        self.positions(data,1,2)
        self.validate(data)
        self.assertLess(self.preview(data)["BytesRead"],len(data)//3)
        result = subprocess.run([*core.CHECK,"hints",self.target],capture_output=True,timeout=30)
        self.assertEqual(result.returncode,0,result.stderr)
        page = json.loads(result.stdout)["Pages"][1]
        group = page["Group"]
        start = page["ContentOffset"]+page["ContentLength"]
        suffix = data[group["Offset"]+start:group["Offset"]+group["Length"]]
        self.assertIn(b"/Subtype /Image",suffix)
        self.assertEqual(self.preview(data,2)["Number"],2)
        with pymupdf.open(stream=data,filetype="pdf") as control:
            expected = control[1].get_pixmap().samples
        self.assertEqual(len(self.samples),len(expected))
        self.assertLessEqual(sum(abs(a-b) for a,b in zip(self.samples,expected))/len(expected),1)

    def test_linearized_static_destination_contract(self):
        self.source.write_bytes(core.pdf())
        destination = self.out / "existing.pdf"
        for number in ("0","2"):
            result = subprocess.run([*core.CHECK,"linear-copy",self.source,destination,"--open",number],
                                    capture_output=True,timeout=30)
            self.assertEqual(result.returncode,1)
            self.assertFalse(destination.exists())
        destination.write_bytes(b"Keep")
        result = subprocess.run([*core.CHECK,"linear-copy",self.source,destination],
                                capture_output=True,timeout=30)
        self.assertEqual(result.returncode,1)
        self.assertEqual(destination.read_bytes(),b"Keep")
        self.assertEqual(self.source.read_bytes(),core.pdf())

    def test_linearized_static_extraction_access(self):
        with pymupdf.open(stream=core.pdf(),filetype="pdf") as plain:
            data = plain.tobytes(encryption=pymupdf.PDF_ENCRYPT_AES_128,permissions=pymupdf.PDF_PERM_PRINT,
                                 owner_pw="owner",user_pw="reader")
        self.source.write_bytes(data)
        target = self.out / "restricted.pdf"
        for name,expected in [("reader",1),("owner",0)]:
            env = dict(os.environ,FREESLATE_PDF_PASSWORD=name)
            result = subprocess.run([*core.CHECK,"linear-copy",self.source,target],env=env,
                                    capture_output=True,timeout=30)
            self.assertEqual(result.returncode,expected,result.stderr)
            self.assertEqual(target.exists(),name=="owner")
            self.assertEqual(self.source.read_bytes(),data)
        self.positions(target.read_bytes(),1,1)
