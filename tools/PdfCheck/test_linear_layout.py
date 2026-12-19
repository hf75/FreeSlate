"""Independent three-page layout for Annex F. The second page opens first."""
import json
from pathlib import Path
import struct
import subprocess
import unittest

from PIL import Image

import test_pdf as core
import test_validation as diag
import test_document as doc
from test_linearization_hints import column


def obj(i,value):
    return b"%d 0 obj\n" % i + value + b"\nendobj\n"


def layout(*,modern=True,order="between",marker=0,indirect=False,fault="",version=b"1.0",large=False,zero=False):
    # The first page in the file is page 2. Pages 1 and 3 need form 5.
    # Parameters, first index, catalog, page 2 and hints use the high IDs.
    primary = 12 if indirect else 11
    size = primary + 1
    pos = [0]*size
    total = length = main = boundary = 0

    def page(i, commands):
        resources = b"<< >>" if i==9 else b"<< /XObject << /F 5 0 R >> >>"
        extra = b""
        if i==9 and fault=="dependency":
            resources = b"<< /XObject << /F 5 0 R >> >>"
        if i==9 and fault=="hintref":
            extra = b"/User 11 0 R "
        if i==3 and fault=="paramref":
            extra = b"/User 7 0 R "
        record = (b"<< /Type /Page /Parent 6 0 R /MediaBox [0 0 120 90] /Resources " +
                  resources + b" /Contents %d 0 R " % (i+1) + extra + b">>")
        return obj(i,record), obj(i+1,core.stream(commands))

    sections = [page(9,core.RED+b" "*1300), page(1,b"/F Do"),
                page(3,(b" "*60000 if large else b"")+b"/F Do 0 0 1 rg 0 0 60 90 re f")]
    lengths = [len(a)+len(b) for a,b in sections]
    form = obj(5,core.stream(b"0 1 0 rg 0 0 120 90 re f", b"/Subtype /Form /BBox [0 0 120 90] /Resources << >>"))
    tree = obj(6,b"<< /Type /Pages /Count 3 /Kids [1 0 R 9 0 R 3 0 R] >>")
    # Keep offsets and the number of characters per xref row invariant.
    for _ in range(5):
        body = bytearray(core.HEADER if not modern else core.HEADER.replace(b"1.7",b"2.0"))
        def put(i,b):
            pos[i] = len(body)
            body.extend(b)
        def xref(start,count):
            return b"".join(b"%010d %05d n \n" % (pos[i],1 if fault=="generation" and i==5 else 0)
                            for i in range(start,start+count))
        params = (b"/Linearized " + version + b" /L %010d /H [%010d %010d] /O %d /E %010d /N %s /T %010d /P 1 " %
                  (total+(fault=="stale"),pos[primary],length+(fault=="overlap"),1 if fault=="first" else 9,
                   boundary+(fault=="end"),b"3.0" if fault=="real" else b"3",main+(7 if fault=="main" else 8)))
        if fault=="direct":
            params += b"/Extra [<< /X 5 0 R >>] "
        if fault=="oversized":
            params += b"/Padding (" + b"."*1024 + b") "
        put(7,obj(7,b"<< "+params+b">>"))
        front = len(body)
        if fault=="splitfront":
            body += b"xref\n7 2\n"+xref(7,2)+b"9 %d\n"%(size-9)+xref(9,size-9)
        else:
            body += b"xref\n7 %d\n"%(size-7)+xref(7,size-7)
        body += b"trailer\n<< /Size %d /Root 8 0 R /ID [<0123456789abcdef0123456789abcdef> <0123456789abcdef0123456789abcdef>] /Prev %010d >>\n"%(size,main)
        if marker is not None:
            body += b"startxref\n%d\n%%%%EOF\n"%marker
        extra = { "startup":b"/ViewerPreferences 6 0 R ", "missing":b"/AcroForm << /Fields [] >> ",
                  "late":b"/Names 10 0 R " }.get(fault,b"")
        catalog = obj(8,b"<< /Type /Catalog /Pages 6 0 R /OpenAction [%d 0 R /Fit] "%
                      (3 if fault=="open" else 9)+extra+b">>")
        # Offsets in all tables omit the primary hint stream.
        first = len(body)+len(catalog)
        shared = first+sum(lengths)
        page_hints = struct.pack(">IIHIHIHIHHHHH", 2, first, 0, min(lengths),16,0,16,0,16,1,2,3,4)
        page_hints += column(16,[v-min(lengths) for v in lengths])+column(1,[0,1,1])
        page_hints += column(2,[0 if fault=="shared" else 2,2])+column(3,[0,1])
        page_hints += column(16,[len(a) for a,b in sections])+column(16,[len(b) for a,b in sections])
        shared_hints = struct.pack(">IIIIHIH", 5, shared, 2,3,0,0,16)
        shared_hints += column(16,[len(sections[0][0]),len(sections[0][1]),len(form)-(fault=="group")*3])
        shared_hints += column(1,[0,0,0])
        packet = page_hints+shared_hints
        attributes = b"/S %d "%len(page_hints)
        if fault=="hintdirect":
            attributes += b"/User << /A [5 0 R] >> "
        if indirect:
            hint = obj(primary,b"<< "+attributes+b"/Length 11 0 R >>\nstream\n"+packet+b"\nendstream")
            number = obj(11,str(len(packet)).encode())
        else:
            hint = obj(primary,core.stream(packet,attributes))
            number = b""
        length = len(hint)+(0 if fault=="shortlength" else len(number))
        def hints():
            put(primary,hint)
            if indirect:
                put(11,number)
        if order=="before":
            hints()
        put(8,catalog)
        if order=="between":
            hints()
        put(9,sections[0][0])
        put(10,sections[0][1])
        boundary = len(body)
        if order=="after":
            hints()
        for k in (1,2):
            put(2*k-1,sections[k][0])
            put(2*k,sections[k][1])
        put(5,form)
        put(6,tree)
        main = len(body)
        if fault=="splitmain":
            body += b"xref\n0 4\n0000000000 65535 f \n"+xref(1,3)+b"4 3\n"+xref(4,3)
        else:
            body += b"xref\n0 7\n0000000000 65535 f \n"+xref(1,6)
        body += b"trailer\n<< /Size 7 "+(b"/User true " if fault=="trailer" else b"")+b">>\n"
        body += b"startxref\n%d\n%%%%EOF\n"%front
        total = len(body)
    if zero:
        body = body.replace(b"/P 1 ", b"/P 0 ",1).replace(b"/Kids [1 0 R 9 0 R",b"/Kids [9 0 R 1 0 R")
    if fault=="generation":
        body = body.replace(b"5 0 obj",b"5 1 obj").replace(b"/F 5 0 R",b"/F 5 1 R")
    return bytes(body)


class TestLinearLayout(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    inspect = doc.TestDocument.inspect

    def preview(self,data,number=None):
        self.source.write_bytes(data)
        png = self.out / f"linear-{len(list(self.out.glob('linear-*.png')))}.png"
        result = subprocess.run([*core.CHECK,"preview",self.source,png,*([str(number)] if number else [])],
                                capture_output=True,timeout=30)
        if result.returncode==3:
            return None
        self.assertEqual(result.returncode,0,result.stderr)
        with Image.open(png) as image:
            self.samples = image.convert("RGB").tobytes()
        return json.loads(result.stdout)

    def errors(self, faults, **options):
        for fault,code in faults.items():
            with self.subTest(fault=fault):
                issue = self.validate(layout(fault=fault,**options),code)[code]
                self.assertTrue(issue["Clause"].startswith("F."),issue)

    def test_orders_and_designated_page(self):
        import pymupdf
        for modern,order in [(False,"between"),(False,"after"),(True,"between"),(True,"after"),(True,"before")]:
            with self.subTest(modern=modern,order=order):
                data = layout(modern=modern,order=order,large=True)
                self.validate(data)
                self.assertEqual(self.report["RevisionCount"],1)
                with pymupdf.open(stream=data,filetype="pdf") as control:
                    self.assertFalse(control.is_repaired)
                    for number in [None,1,3]:
                        result = self.preview(data,number)
                        self.assertEqual(result["Number"],number or 2)
                        self.assertEqual(result["Header"]["FirstPageObject"],9)
                        if number!=3:
                            self.assertLess(result["BytesRead"],len(data)//10)
                        self.assertEqual(self.samples,control[(number or 2)-1].get_pixmap().samples)
        self.validate(layout(modern=False,order="before"),"LinearHintOrder")

    def test_optional_intermediate_trailer(self):
        for marker in (0,None,1234567):
            for modern in (False,True):
                data = layout(modern=modern,marker=marker)
                self.validate(data)
                self.assertEqual(self.report["RevisionCount"],1)
                self.assertEqual(self.inspect(data)["Linearization"]["FirstPage"],2)

    def test_version_header_and_forward_compatible_parameters(self):
        self.validate(layout(modern=False).replace(b"%PDF-1.7",b"%PDF-1.0"),"LinearHeader")
        for version in (b"1",b"1.0",b"1.1"):
            data = layout(version=version,zero=True)
            self.validate(data)
            self.assertEqual(self.preview(data)["Number"],1)
        self.assertIsNone(self.preview(layout(version=b"2.0")))

    def test_parameter_shape_and_byte_offsets(self):
        self.errors({"direct":"LinearDirect","oversized":"LinearPrefix","real":"LinearParameters",
                     "first":"LinearParameters","end":"LinearPageBoundary","main":"LinearMainPosition"})
        for fault in ("direct","oversized","real"):
            self.assertIsNone(self.preview(layout(fault=fault)))

    def test_no_references_to_transport_objects(self):
        self.errors({"paramref":"LinearParameterReference","hintref":"LinearHintReference",
                     "hintdirect":"LinearHintDirect"})

    def test_one_subsection_per_index_and_zero_generations(self):
        self.errors({"splitfront":"LinearFirstIndex","splitmain":"LinearMainIndex","generation":"LinearGeneration"})
        self.validate(layout(modern=False,fault="trailer"),"LinearMainTrailer")
        self.validate(layout(modern=True,fault="trailer"))

    def test_indirect_hint_length_extent(self):
        for modern in (False,True):
            self.validate(layout(modern=modern,indirect=True))
            self.errors({"shortlength":"LinearHintLength"},modern=modern,indirect=True)
        self.errors({"overlap":"LinearHintExtent"})

    def test_opening_and_document_groups(self):
        self.errors({"open":"LinearOpenPage","startup":"LinearStartupObject",
                     "missing":"LinearMissingTable","late":"LinearOtherObject"})

    def test_first_and_later_dependencies(self):
        self.errors({"dependency":"LinearDependency","shared":"LinearDependency","group":"LinearGroupObject"})

    def test_mismatched_length_uses_ordinary_reader(self):
        for modern in (False,True):
            data = layout(modern=modern,fault="stale")
            self.validate(data)
            self.assertEqual(self.report["RevisionCount"],1)
            self.assertEqual(self.report["PagesExamined"],3)
            self.assertIsNone(self.preview(data))
            self.assertIsNone(self.inspect(data)["Linearization"])
