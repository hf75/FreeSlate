"""7.3.8.1. Stream a public attachment without loading the complete PDF."""
from io import BytesIO
import json
import struct
import subprocess
import unittest

import pymupdf as mu
from pypdf import PdfReader

import test_pdf as core
import test_validation as checks
from test_access_rights import encrypted
from test_annex_large import ensure_sparse


class TestClearAttachment(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def transfer(self,mode,data,*,error=None,sparse=False,existing=b"",**changes):
        request=dict(FileName="Mesure-東京.bin",Modified="2025-01-02T03:04:05.67+01:00",
                     MediaType="application/octet-stream",Version="2.0",Maximum=2**63-1,
                     Skip=0,Forward=False,Chunk=65536,CancelAt=0,FailAt=0)
        request.update(changes)
        if isinstance(data,bytes):
            self.source.write_bytes(data)
            source=self.source
        else:
            source=data
        target=self.out/("sink-%d"%len(list(self.out.glob("sink-*"))))
        with target.open("xb") as file:
            if sparse:
                ensure_sparse(file)
            file.write(existing)
        proc=subprocess.run([*core.CHECK,"--test-attachment-stream",mode,source,target],
                            input=json.dumps(request).encode(),capture_output=True,timeout=180)
        if isinstance(data,bytes):
            self.assertEqual(source.read_bytes(),data)
        self.assertEqual(proc.returncode,2 if error else 0,proc.stderr[:250])
        if error:
            self.assertEqual(proc.stderr.strip(),error.encode())
            self.assertEqual(proc.stdout,b"")
            self.assertEqual(target.read_bytes(),existing)
            return
        self.assertEqual(proc.stderr,b"")
        report=json.loads(proc.stdout)
        self.assertLessEqual(report["Largest"],65536)
        self.assertLess(report["allocated"],8 << 20)
        return report,target if sparse else target.read_bytes()

    def test_attachment_stream_roundtrip_and_embedded_delimiters(self):
        for version in ("1.7","2.0"):
            for forward,data in ((False,b""),(True,bytes(range(256))*781+b"\nendstream\nendobj\n%%EOF\0\r\n")):
                report,pdf=self.transfer("write",b"prefix"+data,Version=version,Forward=forward,
                                         Chunk=953,Skip=6,Maximum=len(data))
                info=report["info"]
                self.assertEqual(report["Count"],len(data))
                self.assertEqual(info,dict(FileName="Mesure-東京.bin",MediaType="application/octet-stream",
                                           Modified="2025-01-02T02:04:05+00:00",Length=len(data),Version=version))
                inspected,empty=self.transfer("inspect",pdf)
                self.assertEqual((inspected["info"],empty),(info,b""))
                self.assertLessEqual(inspected["Count"],16384)
                copied,raw=self.transfer("copy",b"skipped"+pdf,Skip=7,Chunk=211,Maximum=len(data))
                self.assertEqual((copied["info"],raw),(info,data))
                self.validate(pdf)
                doc=PdfReader(BytesIO(pdf),strict=True)
                root=doc.root_object
                self.assertEqual(doc.pdf_header,"%PDF-"+version)
                self.assertFalse(doc.is_encrypted)
                self.assertEqual(root["/PageMode"],"/UseAttachments")
                self.assertNotIn("/OpenAction",root)
                key,ref=root["/Names"]["/EmbeddedFiles"]["/Names"]
                spec=ref.get_object()
                self.assertEqual((key,spec["/UF"],spec["/F"]),
                                 (info["FileName"],info["FileName"],"MESURE___.BIN"))
                self.assertEqual(spec["/Desc"],"Attached file (application/octet-stream)")
                self.assertNotIn("EmbeddedDescription",{a["Code"] for a in self.report["PortabilityAdvice"]})
                self.assertNotIn("PortableFileCharacters",{a["Code"] for a in self.report["PortabilityAdvice"]})
                stream=spec["/EF"]["/F"]
                self.assertEqual(stream.get_data(),data)
                self.assertEqual(stream["/Params"]["/Size"],len(data))
                self.assertEqual(stream["/Params"]["/ModDate"],"D:20250102020405Z")
                for entry in ("/Filter","/DecodeParms","/F","/FFilter","/FDecodeParms"):
                    self.assertNotIn(entry,stream)
                with mu.open(stream=pdf,filetype="pdf") as control:
                    self.assertFalse(control.is_repaired)
                    self.assertEqual(len(control),1)
                    self.assertEqual(control.embfile_count(),1)
                    self.assertEqual(control.embfile_get(0),data)
                    self.assertIn(b"attachments pane",control[0].read_contents())

    def test_attachment_stream_refuses_filters_alternate_sources_revisions_and_permissions(self):
        payload=b"abc"*100
        _,pdf=self.transfer("write",payload,FileName="A.pdf")
        def patch(old,new):
            self.assertIn(old,pdf)
            return pdf.replace(old,new,1)
        damaged=[
            patch(b"/Type /EmbeddedFile",b"/Filter /Crypt /Type /EmbeddedFile"),
            patch(b"/Params <<",b"/DecodeParms << >> /Params <<"),
            patch(b"/Subtype /application",b"/F (other.bin) /Subtype /application"),
            patch(b"/Size 2 0 R",b"/Size 1 0 R"),
            patch(b"/Length 2 0 R",b"/Length 1 0 R"),
            patch(b"\nendstream",b"Xendstream"),
            patch(b"/Root 4 0 R",b"/Root 1 0 R"),
            patch(b"/Type /XRef",b"/Encrypt 1 0 R /Type /XRef"),
            patch(b"/W [1 8 2]",b"/W [1 7 3]"),
            pdf+b"\nstartxref\n0\n%%EOF\n",pdf[:-1],
            encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_PRINT,pdf)]
        for changed in damaged:
            self.transfer("copy",changed,error="InvalidDataException")
        # No digest is advertised for this format. The payload is opaque.
        _,copied=self.transfer("copy",patch(payload,b"def"*100),Maximum=300)
        self.assertEqual(copied,b"def"*100)

    def test_attachment_stream_budget_cancellation_rollback_and_short_reads(self):
        payload=b"\0"*130000+b"tail"
        _,pdf=self.transfer("write",payload)
        for operation,source in (("write",payload),("copy",pdf)):
            self.transfer(operation,source,Maximum=len(payload)-1,error="InvalidDataException")
            self.transfer(operation,source,Maximum=-1,error="ArgumentOutOfRangeException")
            self.transfer(operation,source,CancelAt=80000,error="OperationCanceledException")
            self.transfer(operation,source,FailAt=60000,error="IOException")
            self.transfer(operation,source,existing=b"untouched",error="ArgumentException")
        self.transfer("write",payload,Maximum=66000,Forward=True,Chunk=193,error="InvalidDataException")
        self.transfer("write",payload,Forward=True,CancelAt=80000,error="OperationCanceledException")
        self.transfer("copy",pdf,Forward=True,error="ArgumentException")
        for options in (dict(FileName="../bad.bin"),dict(Version="1.6"),dict(MediaType="*/*")):
            self.transfer("write",b"x",error="ArgumentException",**options)

    def test_attachment_stream_sparse_file_exceeds_complete_reader_and_classic_directory(self):
        for version,size in (("2.0",(256 << 20)+19),("1.7",10_000_000_017)):
            with self.source.open("wb") as file:
                ensure_sparse(file)
                file.write(b"head")
                file.seek(size//2)
                file.write(b"middle")
                file.seek(size-4)
                file.write(b"tail")
            report,wrapped=self.transfer("write",self.source,sparse=True,Version=version,Maximum=size)
            self.assertEqual(report["Count"],size)
            self.assertEqual(report["info"]["Length"],size)
            self.assertLess(wrapped.stat().st_size-size,16384)
            observed,_=self.transfer("inspect",wrapped)
            self.assertLessEqual(observed["Count"],16384)
            self.assertEqual(observed["info"],report["info"])
            with wrapped.open("rb") as file:
                file.seek(-128,2)
                start=int(file.read(128).split(b"startxref\n")[1].splitlines()[0])
                self.assertGreater(start,size)
                file.seek(start)
                xref=file.read(2048)
                self.assertTrue(xref.startswith(b"8 0 obj\n"))
                data=xref.split(b"\nstream\n")[1][:99]
                self.assertEqual(struct.unpack_from(">BQH",data,8*11),(1,start,0))
                # Parse only the directory and catalog with an independent reader.
                file.seek(0)
                reader=PdfReader(file,strict=True)
                self.assertEqual(reader.xref[0][8],start)
                self.assertEqual(reader.root_object["/Type"],"/Catalog")
            copied,out=self.transfer("copy",wrapped,sparse=True,Maximum=size)
            self.assertEqual(copied["info"],report["info"])
            self.assertEqual(out.stat().st_size,size)
            with out.open("rb") as file:
                self.assertEqual(file.read(4),b"head")
                file.seek(size//2-2)
                self.assertEqual(file.read(10),b"\0\0middle\0\0")
                file.seek(size-4)
                self.assertEqual(file.read(4),b"tail")
            full=core.probe("validate",wrapped,timeout=20)
            self.assertEqual(full.returncode,3)
            self.assertEqual([i["Code"] for i in json.loads(full.stdout)["Issues"]],["ProcessingLimit"])
