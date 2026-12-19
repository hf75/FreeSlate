"""Static visual writer, output ownership, program resources and graphic fidelity."""
from io import BytesIO
import json
import os
import subprocess
import unittest
from xml.etree import ElementTree

import pypdf
import pymupdf as mu

import test_pdf as core
import test_document as doc
from static_compare import inspect_xref
from test_access_rights import encrypted
from test_export_navigation import fixture
from test_navigation import two_pages
from test_validation import base


def gradient(step=False, repetitions=1, radial=False):
    first = b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 0 0] /C1 [0 0 1] >>"
    if step:
        second = b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [0 1 0] /C1 [1 0 0] >>"
        fn = (b"<< /FunctionType 3 /Domain [0 1] /Encode [0 1 0 1] /Bounds [.37] /Functions [" +
              first + second + b"] >>")
    else:
        fn = first
    extent = (b"/ShadingType 3 /Coords [60 45 0 60 45 60] " if radial else
              b"/ShadingType 2 /Coords [0 0 120 0] ")
    obj = b"<< /ColorSpace /DeviceRGB /Extend [true true] " + extent + b"/Function 6 0 R >>"
    content = b"".join(b"q 0 %d 120 3 re W n /S sh Q " % (n*3) for n in range(repetitions))
    if repetitions == 1:
        content = b"/S sh"
    return core.pdf(content, {3: doc.page(b"/Resources << /Shading << /S 5 0 R >> >>"), 5: obj, 6: fn})


def all_functions(reader):
    for number in reader.xref[0]:
        item = reader.get_object(number)
        if isinstance(item, dict) and "/FunctionType" in item:
            yield item


def colours(data):
    with mu.open(stream=data,filetype="pdf") as source:
        return [page.get_pixmap().pixel(5,5) for page in source]


class TestStaticCopy(unittest.TestCase):
    setUp = core.TestImport.setUp

    def copy(self, data, *options, modern=False, password="", fail=False):
        self.source.write_bytes(data)
        target = self.out / f"result-{len(list(self.out.glob('result-*.pdf')))}.pdf"
        p = subprocess.run([*core.CHECK,"static-copy",self.source,target,*options,*(["--pdf20"] if modern else [])],
                           capture_output=True, timeout=60, env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(), data)
        self.assertEqual(p.returncode, 2 if fail else 0, p.stderr)
        if fail:
            self.assertFalse(target.exists())
            return
        raw = target.read_bytes()
        version = "2.0" if modern else "1.7"
        self.assertIsInstance(inspect_xref(raw,version), int)
        validation = core.probe("validate", target, timeout=60)
        report = json.loads(validation.stdout)
        self.assertEqual(validation.returncode, 0, report["Issues"][:4])
        self.assertEqual(report["Outcome"], "NoViolationsDetected")
        self.assertEqual((report["HeaderVersion"],report["EffectiveVersion"],report["RevisionCount"]),
                         (version,version,1))
        self.assertEqual(report["DeprecatedFeatures"], [])
        self.assertTrue(report["Completed"])
        self.assertFalse(report["Recovered"])
        return raw

    def test_static_copy_stages_commit_and_rejects_unrelated_scenes(self):
        self.source.write_bytes(fixture())
        result = subprocess.run([*core.CHECK,"static-contract",self.source],capture_output=True,timeout=60)
        status = json.loads(result.stdout)
        self.assertEqual(result.returncode,0,status)
        self.assertEqual(set(status), {"Empty","Version","First","Last","RepeatTarget","DifferentDocument",
                                       "During","Before","NonSeekable","NotEmpty","Unchanged"})
        self.assertTrue(all(status.values()))

    def test_chosen_order_and_repeat_without_interactivity(self):
        data = two_pages(b"",b"/Resources << >>",{
            5: b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 6 0 R >>",
            6: core.stream(b"0 1 0 rg 0 0 120 90 re f")})
        for modern in (False,True):
            raw = self.copy(data,"--pages","2,1,2",modern=modern)
            self.assertEqual(colours(raw),[(0,255,0),(255,0,0),(0,255,0)])
            read = pypdf.PdfReader(BytesIO(raw),strict=True)
            self.assertEqual(len({p.indirect_reference.idnum for p in read.pages}),3)
        for indices in ("0","-1","1,3","4","1,","a"):
            self.copy(data,"--pages",indices,fail=True)
        self.copy(data,"--pages","1,1","--navigation",fail=True)

    def test_copy_permission_and_no_credential_or_source_transfer(self):
        for permission in (mu.PDF_PERM_PRINT,mu.PDF_PERM_COPY):
            data = encrypted(mu.PDF_ENCRYPT_AES_256,permission,fixture())
            if permission == mu.PDF_PERM_PRINT:
                self.copy(data,password="reader",fail=True)
            else:
                raw = self.copy(data,password="reader")
                self.assertFalse(pypdf.PdfReader(BytesIO(raw)).is_encrypted)
            raw = self.copy(data,password="owner",modern=True)
            self.assertNotIn(b"/Encrypt", raw)
            self.assertNotIn(b"DO_NOT_EXPORT",raw)
            self.assertNotIn(b"/StructTreeRoot",raw)

    def test_output_target_is_never_an_input_or_existing_file(self):
        data = base()
        self.source.write_bytes(data)
        other = self.out/"existing.pdf"
        other.write_bytes(b"untouched")
        for path in (other,self.source):
            p = subprocess.run([*core.CHECK,"static-copy",self.source,path],capture_output=True,timeout=30)
            self.assertEqual(p.returncode,2)
            self.assertEqual(self.source.read_bytes(),data)
            self.assertEqual(other.read_bytes(),b"untouched")

    def test_fresh_identity_no_old_actions_names_tags_or_signatures(self):
        from test_revisions import update
        data = update(fixture(),item=10,value=b"<< /Type /Sig /Contents (private-state) >>",size=14)
        ids = set()
        for modern in (False,True):
            for _ in range(2):
                result = self.copy(data,modern=modern)
                self.assertNotIn(b"private-state",result)
                self.assertNotIn(b"DO_NOT_EXPORT",result)
                read = pypdf.PdfReader(BytesIO(result),strict=True)
                first,second = (v.original_bytes for v in read.trailer["/ID"])
                self.assertEqual(first,second)
                self.assertNotIn(first,ids)
                ids.add(first)
                self.assertNotIn("/Prev",read.trailer)
                self.assertFalse({"/Outlines","/OpenAction","/StructTreeRoot","/Dests","/AcroForm",
                                  "/Perms","/Names","/AF","/AA","/Collection"} & read.root_object.keys())
                for page in read.pages:
                    self.assertNotIn("/Annots",page)
                    self.assertNotIn("/StructParents",page)
                    self.assertIn("/Resources",page)
                    if modern:
                        self.assertNotIn("/ProcSet",page["/Resources"])
                if modern:
                    self.assertNotIn("/Info", read.trailer)
                    stream = read.root_object["/Metadata"]
                    self.assertEqual((stream["/Type"],stream["/Subtype"]),("/Metadata","/XML"))
                    metadata = ElementTree.fromstring(stream.get_data())
                    self.assertEqual(metadata.findtext(".//{http://purl.org/dc/elements/1.1/}format"),"application/pdf")
                    self.assertEqual(metadata.findtext(".//{http://ns.adobe.com/pdf/1.3/}PDFVersion"),"2.0")
                else:
                    self.assertEqual(read.metadata.producer,"FreeSlate")

    def test_selected_cropped_rotated_pages_with_nonintegral_sizes(self):
        shapes = [(w,h,r,u) for w,h in ((30.001,74.78921),(14400.125,120.125))
                  for r in (0,90,180,270) for u in (0.25,1.75)]
        pages = [b"%d 0 R"%(i+5) for i in range(len(shapes))]
        items = {2:b"<< /Type /Pages /Kids ["+b" ".join(pages)+b"] /Count %d >>"%len(pages),
                 3:b"null"}
        for n,(w,h,r,u) in enumerate(shapes,5):
            items[n]=doc.page((f"/Resources << >> /MediaBox [-100 -200 {w+50} {h+60}] "
                               f"/CropBox [-7 -10 {w-7} {h-10}] /Rotate {r} /UserUnit {u}").encode())
        for modern in (False, True):
            raw=self.copy(core.pdf(extra=items),modern=modern)
            read=pypdf.PdfReader(BytesIO(raw),strict=True)
            for page,(w,h,r,u) in zip(read.pages,shapes,strict=True):
                x,y = (h,w) if r%180 else (w,h)
                units=float(page.get("/UserUnit",1))
                self.assertAlmostEqual(float(page.mediabox.width)*units,x*u,places=4)
                self.assertAlmostEqual(float(page.mediabox.height)*units,y*u,places=4)
                self.assertLessEqual(max(float(page.mediabox.width),float(page.mediabox.height)),14400.00001)
                self.assertEqual(page.rotation,0)

    def test_tiny_paper_retains_positive_dimensions(self):
        for modern in (False,True):
            data = core.pdf(extra={3:doc.page(b"/MediaBox [0 0 0.00001 0.000003] /Resources << >>")})
            raw = self.copy(data,modern=modern)
            page = pypdf.PdfReader(BytesIO(raw),strict=True).pages[0]
            self.assertAlmostEqual(float(page.mediabox.width),1e-5,places=10)
            self.assertAlmostEqual(float(page.mediabox.height),3e-6,places=10)

    def test_uniform_colour_nodes_are_preserved_in_sample_streams(self):
        for radial in (False,True):
            for modern in (False,True):
                data = gradient(radial=radial)
                raw = self.copy(data,modern=modern)
                reader = pypdf.PdfReader(BytesIO(raw),strict=True)
                fn, = all_functions(reader)
                self.assertEqual((fn["/FunctionType"],fn["/BitsPerSample"],fn["/Size"]), (0,16,[257]))
                self.assertEqual(fn["/Range"], [0,1]*3)
                body = fn.get_data()
                self.assertEqual(len(body),257*6)
                limit = float(fn["/Decode"][1])
                for i in range(257):
                    triple = [int.from_bytes(body[i*6+j:i*6+j+2],"big")*limit/65535 for j in (0,2,4)]
                    for actual,wanted in zip(triple,(1-i/256,0,i/256),strict=True):
                        self.assertLessEqual(abs(actual-wanted),0.0025)
                with mu.open(stream=raw,filetype="pdf") as out, mu.open(stream=data,filetype="pdf") as src:
                    # The radial function starts at (60,45). Column 59 is
                    # already on the slope, one point away from the centre.
                    for dpi in (72,144,288):
                        scale = dpi//72
                        raster = out[0].get_pixmap(dpi=dpi)
                        ref = src[0].get_pixmap(dpi=dpi)
                        self.assertEqual((raster.width,raster.height),(ref.width,ref.height))
                        self.assertGreater(raster.pixel((60 if radial else 0)*scale,45*scale)[0],250)
                        self.assertGreater(raster.pixel(120*scale-1,45*scale)[2],248)
                        peak = max(abs(a-b) for a,b in zip(raster.samples,ref.samples,strict=True))
                        self.assertLessEqual(peak,1,(modern,radial,dpi))

    def test_partitioned_stitching_preserves_both_sides_of_each_jump(self):
        for radial in (False,True):
            for modern in (False,True):
                raw = self.copy(gradient(step=True,radial=radial),modern=modern)
                fn, = all_functions(pypdf.PdfReader(BytesIO(raw),strict=True))
                self.assertEqual(fn["/FunctionType"],3)
                domains = [0,*fn["/Bounds"],1]
                for i,child in enumerate(fn["/Functions"]):
                    self.assertEqual(child["/Domain"],domains[i:i+2])
                    self.assertEqual(child["/Domain"],fn["/Encode"][2*i:2*i+2])
                    self.assertEqual(child["/FunctionType"],3)
                    self.assertLessEqual(len(child["/Functions"]),64)
                    self.assertEqual(len(child["/Bounds"])+1,len(child["/Functions"]))
                mu.TOOLS.mupdf_warnings(reset=True)
                with mu.open(stream=raw,filetype="pdf") as out:
                    raster = out[0].get_pixmap()
                    self.assertGreater(raster.pixel(81 if radial else 43,45)[2],225)
                    self.assertGreater(raster.pixel(84 if radial else 46,45)[1],225)
                self.assertNotIn("stitching function",mu.TOOLS.mupdf_warnings(reset=True))

    def test_repeated_functions_keep_pattern_placement_outside_the_pool(self):
        for step in (False,True):
            raw = self.copy(gradient(step=step,repetitions=30),modern=True)
            reader = pypdf.PdfReader(BytesIO(raw),strict=True)
            functions = list(all_functions(reader))
            self.assertEqual(len(functions),1)
            patterns = reader.pages[0]["/Resources"]["/Pattern"]
            ids = {pat.get_object()["/Shading"].raw_get("/Function").idnum for pat in patterns.values()}
            self.assertEqual(ids, {functions[0].indirect_reference.idnum})
            with mu.open(stream=raw,filetype="pdf") as doc:
                page = doc[0].get_pixmap()
                for y in range(1,90,3):
                    # A different sample phase in the clipped strip can
                    # shift the value by half a pixel along the gradient.
                    slope = 255/(120*(.37 if step else 1))
                    r,g,b = page.pixel(32,y)
                    self.assertEqual(g,0)
                    self.assertLessEqual(abs(r+b-255),1)
                    self.assertLessEqual(abs(b-32.5*slope),0.5*slope+1)

    def test_static_copy_has_no_reachable_source_payload_or_raw_properties(self):
        from test_attachment_validation import member
        data = member(b"/Desc (unpublished-note) /AFRelationship /Supplement",config=b"/AF [5 0 R]")
        for modern in (False,True):
            raw = self.copy(data,modern=modern)
            read = pypdf.PdfReader(BytesIO(raw),strict=True)
            for key in read.xref[0]:
                item = read.get_object(key)
                if isinstance(item,dict):
                    self.assertNotIn(item.get("/Type"),("/EmbeddedFile","/Filespec"))
                    self.assertFalse({"/MCAF","/AF","/EF","/RF","/OpenAction","/JavaScript"} & item.keys())
            self.assertNotIn(b"unpublished-note",raw)
