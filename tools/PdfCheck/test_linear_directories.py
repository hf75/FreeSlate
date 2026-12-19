"""Independent linearized files with two binary indexes and page hints."""
import pymupdf
import struct
import unittest
import test_pdf as core
import test_validation as diag
import test_linear_layout as layout
from test_linearization_hints import column
from test_file_syntax import IDS
from test_linear_layout import obj


def split(modern,hidden=None):
    places=[0]*(12 if hidden else 11)
    total=main=boundary=hints=0
    def page(i,draw):
        return (obj(i,b"<< /Type /Page /Parent 3 0 R /MediaBox [0 0 120 90] /Resources << >> "
                       b"/Contents %d 0 R >>"%(i+1)),obj(i+1,core.stream(draw)))
    first=page(8,core.RED+b" "*1300)
    second=page(1,b"0 1 0 rg 0 0 120 90 re f")
    lengths=[sum(map(len,p)) for p in (first,second)]
    for _ in range(4):
        body=bytearray(core.HEADER.replace(b"1.7",b"2.0") if modern else core.HEADER)
        def put(i,b):
            places[i]=len(body)
            body.extend(b)
        def index(i,start,stop,extra=b""):
            places[i]=len(body)
            fields=b"/Type /XRef /Size %d /W [1 4 2] /Index [%d %d] "%(stop,start,stop-start)
            def row(n):
                if n==0:return (0,0,65535)
                if n==hidden:return (2,11,0)
                return (1,places[n],0)
            rows=b"".join(struct.pack(">BIH",*row(n)) for n in range(start,stop))
            put(i,obj(i,core.stream(rows,fields+extra)))
        params=b"<< /Linearized 1 /L %010d /H [%010d %010d] /O 8 /E %010d /N 2 /T %010d >>"%(
                total,places[10],hints,boundary,main)
        put(5,obj(5,params))
        front=len(body)
        index(6,5,len(places),b"/Root 7 0 R /Prev %010d "%main+IDS)
        body+=b"startxref\n0\n%%EOF\n"
        catalog=b"<< /Type /Catalog /Pages 3 0 R >>"
        if hidden:
            value={5:params,7:catalog,8:first[0].split(b"obj\n",1)[1].split(b"\nendobj",1)[0]}[hidden]
            put(11,obj(11,core.stream(b"%d 0 "%hidden+value,b"/Type /ObjStm /N 1 /First 4")))
        if hidden!=7:put(7,obj(7,catalog))
        page_hints=struct.pack(">IIHIHIHIHHHHH",2,len(body),0,min(lengths),16,0,16,0,16,1,1,0,1)
        page_hints+=column(16,[n-min(lengths) for n in lengths])+column(1,[0,0])
        page_hints+=column(16,[len(first[0]),len(second[0])])+column(16,[len(first[1]),len(second[1])])
        shared=struct.pack(">IIIIHIH",0,0,2,2,0,0,16)+column(16,list(map(len,first)))+column(1,[0,0])
        hint=obj(10,core.stream(page_hints+shared,b"/S %d"%len(page_hints)))
        hints=len(hint)
        put(10,hint)
        if hidden!=8:put(8,first[0])
        put(9,first[1])
        boundary=len(body)
        put(1,second[0])
        put(2,second[1])
        put(3,obj(3,b"<< /Type /Pages /Count 2 /Kids [8 0 R 1 0 R] >>"))
        main=len(body)
        index(4,0,5)
        body+=b"startxref\n%d\n%%%%EOF\n"%front
        total=len(body)
    return bytes(body)


class TestLinearDirectories(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=diag.TestValidation.validate
    preview=layout.TestLinearLayout.preview

    def test_paired_streams_and_main_position(self):
        for modern in (False,True):
            with self.subTest(modern=modern):
                data=split(modern)
                self.validate(data)
                self.assertEqual(self.report["RevisionCount"],1)
                self.assertEqual(self.render(data),(255,0,0))
                with pymupdf.open(stream=data,filetype="pdf") as check:
                    self.assertFalse(check.is_repaired)
                    for number in (1,2):
                        preview=self.preview(data,number)
                        self.assertEqual(preview["Number"],number)
                        self.assertEqual(preview["Header"]["FirstPageObject"],8)
                        self.assertEqual(self.samples,check[number-1].get_pixmap().samples)

    def test_linearized_pages_catalog_and_parameters_are_loose(self):
        for modern in (False,True):
            for number,issue in ((8,"CompressedPage"),(7,"CompressedCatalog"),(5,"CompressedLinearization")):
                with self.subTest(modern=modern,id=number):
                    self.validate(split(modern,number),issue)
