"""Conformance across a writer/reader boundary and physically shared object streams."""
import json
import struct
import unittest

import pymupdf

import test_pdf as core
from test_editions import example
from test_file_syntax import IDS
from test_linear_layout import layout, obj
import test_linear_layout as layouts
import test_linear_writing as writing
from test_linearization_hints import column
import test_rotation_revision as rotation
import test_validation as diag


def packed_shared(modern, fault=None):
    """Opening page (12) is followed by two pages whose colour spaces live in one object stream."""
    member,index=(7,8) if fault=="order" else (8,7)
    positions=[0]*15
    def page(i,program):
        resources=b"<< >>" if i==12 else b"%d 0 R"%member
        p=b"<< /Type /Page /Parent 6 0 R /MediaBox [0 0 120 90] /Resources "+resources+b" /Contents %d 0 R >>"%(i+1)
        return obj(i,p),obj(i+1,core.stream(program))
    segments=[page(12,core.RED+b" "*1300),page(1,b"/C cs 0 1 0 sc 0 0 120 90 re f"),
              page(3,b"/C cs 0 0 1 sc 0 0 120 90 re f")]
    lengths=[len(a)+len(b) for a,b in segments]
    packed=obj(5,core.stream(b"%d 0 << /ColorSpace << /C /DeviceRGB >> >>"%member,
                             b"/Type /ObjStm /N 1 /First 4"))
    total=main=boundary=length=0
    for _ in range(4):
        body=bytearray(core.HEADER.replace(b"1.7",b"2.0") if modern else core.HEADER)
        def put(i,b):
            positions[i]=len(body)
            body.extend(b)
        def directory(i,first,end,extra=b""):
            positions[i]=len(body)
            def row(n):
                if not n:return (0,0,65535)
                if n==member:return (2,5,0)
                return (1,positions[n],0)
            rows=b"".join(struct.pack(">BIH",*row(n)) for n in range(first,end))
            fields=b"/Type /XRef /Size %d /W [1 4 2] /Index [%d %d] "%(end,first,end-first)
            put(i,obj(i,core.stream(rows,fields+extra)))
        params=b"<< /Linearized 1 /L %010d /H [%010d %010d] /O 12 /E %010d /N 3 /T %010d >>"%(
                total,positions[14],length,boundary,main)
        put(9,obj(9,params))
        front=len(body)
        directory(10,9,15,b"/Root 11 0 R /Prev %010d "%main+IDS)
        body+=b"startxref\n0\n%%EOF\n"
        put(11,obj(11,b"<< /Type /Catalog /Pages 6 0 R >>"))
        first=len(body)
        pages=struct.pack(">IIHIHIHIHHHHH",2,first,0,min(lengths),16,0,16,0,16,1,2,0,1)
        pages+=column(16,[n-min(lengths) for n in lengths])+column(1,[0,1,1])
        pages+=column(2,[1 if fault=="omitted" else 2,2])
        pages+=column(16,[len(a) for a,b in segments])+column(16,[len(b) for a,b in segments])
        shared=struct.pack(">IIIIHIH",member if fault=="member" else 5,first+sum(lengths),2,3,0,0,16)
        shared+=column(16,[len(segments[0][0]),len(segments[0][1]),len(packed)])+column(1,[0,0,0])
        hint=obj(14,core.stream(pages+shared,b"/S %d"%len(pages)))
        length=len(hint)
        put(14,hint)
        for i,(a,b) in zip((12,1,3),segments):
            put(i,a)
            put(i+1,b)
            if i==12:boundary=len(body)
        put(5,packed)
        put(6,obj(6,b"<< /Type /Pages /Count 3 /Kids [12 0 R 1 0 R 3 0 R] >>"))
        main=len(body)
        directory(index,0,9)
        body+=b"startxref\n%d\n%%%%EOF\n"%front
        total=len(body)
    return bytes(body)


class TestAnnexInteroperation(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=diag.TestValidation.validate
    write=writing.TestLinearWriting.write
    rotate=rotation.TestRotationRevision.rotate
    preview=layouts.TestLinearLayout.preview

    def test_linearized_shared_object_stream_targets(self):
        for modern in (False,True):
            data=packed_shared(modern)
            self.validate(data)
            with pymupdf.open(stream=data,filetype="pdf") as check:
                self.assertFalse(check.is_repaired)
                for number in (2,3):
                    self.assertEqual(self.preview(data,number)["Number"],number)
                    self.assertTrue(self.samples==check[number-1].get_pixmap().samples)
            for fault,issue in (("order","LinearCompressedRange"),("member","LinearGroupObject"),
                                ("omitted","LinearDependency")):
                with self.subTest(fault=fault,modern=modern):
                    found=self.validate(packed_shared(modern,fault),issue)
                    self.assertEqual(found[issue]["ObjectNumber"],7 if fault=="order" else 8)

    def test_linearized_header_threshold_by_effective_edition(self):
        opening=b"/OpenAction [9 0 R /Fit]"
        source=layout(modern=False)
        self.assertIn(opening,source)
        for version in (b"1.0",b"1.1",b"1.2",b"1.7"):
            base=source.replace(b"%PDF-1.7",b"%PDF-"+version)
            for upgrade in (False,True):
                data=base.replace(opening,b"/Version /2.0".ljust(len(opening))) if upgrade else base
                self.source.write_bytes(data)
                result=core.probe("validate",self.source,timeout=30)
                issues=json.loads(result.stdout)["Issues"]
                codes={i["Code"] for i in issues}
                self.assertEqual("LinearHeader" in codes,version<(b"1.2" if upgrade else b"1.1"),(version,upgrade,codes))

    def test_annex_c_static_copy_letter_and_a4(self):
        for width,height in ((612,792),(595,842)):
            media=b"0 0 %d %d"%(width,height)
            data=self.write(example(extra={2:core.PAGES.replace(b"0 0 120 90",media)}))
            self.assertTrue(data.startswith(b"%PDF-1.7"))
            self.validate(data)
            self.assertFalse(self.report["PortabilityAdvice"])
            self.assertFalse(self.report["DeveloperNames"])
            self.assertEqual(self.preview(data,1)["Number"],1)
            with pymupdf.open(stream=data,filetype="pdf") as check:
                self.assertFalse(check.is_repaired)
                pixels=check[0].get_pixmap()
                self.assertEqual((pixels.width,pixels.height),(width,height))
                self.assertTrue(self.samples==pixels.samples)

    def test_annex_e_public_writer_and_preserved_extensions(self):
        for version in (b"1.7",b"2.0"):
            extension=b"/pdfa_Example (private value)" if version==b"1.7" else b"/pdfa:Example (private value)"
            data=example(version,page=b"/Resources << >> "+extension)
            self.validate(data)
            name,=self.report["DeveloperNames"]
            self.assertEqual((name["Role"],name["Class"],name["Prefix"]),("PageObject","Second","pdfa"))
            amended=self.rotate(data,1,90)
            self.validate(amended)
            self.assertEqual(self.report["DeveloperNames"],[name])
            self.assertNotIn("private value",json.dumps(self.report))
            static=self.write(amended,*(["--pdf20"] if version==b"2.0" else []))
            self.validate(static)
            self.assertFalse(self.report["DeveloperNames"])
            self.assertNotIn(b"private value",static)
            # Check actual public output keys independently. An arbitrary
            # unclassified addition would not appear in DeveloperNames.
            with pymupdf.open(stream=static,filetype="pdf") as check:
                self.assertFalse(check.is_repaired)
                self.assertLessEqual(set(check.xref_get_keys(-1)),{"Size","Root","Info","ID","Prev"})
                self.assertLessEqual(set(check.xref_get_keys(check.pdf_catalog())),{"Type","Pages","Metadata"})
                self.assertEqual(set(check.xref_get_keys(check.page_xref(0))),
                                 {"Type","Resources","MediaBox","Contents","Parent"})
