"""Import exactly one referenced page. All targets are generated locally."""
from io import BytesIO
import json
import subprocess
import unittest
import zlib

import pypdf
from PIL import Image

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_program_resources as program


WHITE = (255,255,255)
GREEN = (0,255,0)
BLUE = (0,0,255)
RED = (255,0,0)
PERMANENT = b"<00112233445566778899aabbccddeeff>"
OTHER = b"<11112222333344445555666677778888>"


def host(page=b"0", modern=True, embedded=None, ids=b"", extra=b"", path=b"not-fetched.pdf", layers=False):
    items = {}
    spec = b"(" + path + b")"
    if embedded is not None:
        items[6] = b"<< /Type /Filespec /F (source.pdf) /UF (source.pdf) /EF << /F 7 0 R /UF 7 0 R >> >>"
        items[7] = core.stream(zlib.compress(embedded),b"/Type /EmbeddedFile /Filter /FlateDecode /Subtype /application#2Fpdf")
        spec = b"6 0 R"
    if layers:
        items[1] = doc.catalog(b"/OCProperties << /OCGs [6 0 R] /D << /OFF [6 0 R] >> "
                               b"/Configs [<< /Name (alt) /BaseState /OFF >>] >>")
        items[6] = b"<< /Type /OCG /Name (Original) >>"
    description = (b"/Type /XObject /Subtype /Form /BBox [0 0 80 50] /Matrix [1 0 0 1 10 20] "
                   b"/Group << /S /Transparency /I true >> /Resources << >> /Filter /FlateDecode "
                   b"/Ref << /F " + spec + b" /Page " + page + ids + b" >> " + extra)
    return checks.base(b"/Link Do",{3:doc.page(b"/Resources << /XObject << /Link 5 0 R >> >>"),
                        5:core.stream(zlib.compress(core.RED),description),**items}, modern)


def pages(modern=True, ambiguous=False):
    label = b"/P (part)" if ambiguous else b"/S /r /St 3"
    return checks.base(core.RED,{
        1:doc.catalog(b"/PageLabels << /Nums [0 << "+label+b" >>] >>"),
        2:b"<< /Type /Pages /Count 2 /Kids [3 0 R 5 0 R] /MediaBox [0 0 120 90] >>",
        5:(b"<< /Type /Page /Parent 2 0 R /CropBox [90 0 120 50] /Rotate 90 "
           b"/Resources << /XObject << /JS 8 0 R >> >> /Contents [6 0 R 7 0 R] >>"),
        6:core.stream(b"/JS Do 0 0"),
        7:core.stream(zlib.compress(b"1 rg 20 20 20 20 re f"),b"/Filter /FlateDecode"),
        8:program.block(b"0 1 0")
    },modern)


def annotated(modern=True):
    def item(x,flags,extras=b"",kind=b"Square"):
        return (b"<< /Type /Annot /Subtype /"+kind+b" /Rect [%d 0 %d 20] /F %d "%(x,x+10,flags)+
                b"/AS /On /AP << /N << /Off 6 0 R /On 5 0 R >> >> "+extras+b" >>")
    return checks.base(core.RED,{
        3:doc.page(b"/Resources << >> /Annots [7 0 R 8 0 R 9 0 R 10 0 R 11 0 R 12 0 R 13 0 R 14 0 R]"),
        5:core.stream(b"0 1 0 rg 10 10 10 14 re f",b"/Type /XObject /Subtype /Form /BBox [10 10 20 24] "
                      b"/Matrix [0 1 -1 0 25 8] /Resources << >>"),
        6:program.block(b"0 0 1"),
        7:item(0,4,b"/AA << /D << /S /JavaScript /JS (NEVER-IMPORT) >> >>"),
        8:item(10,6),
        9:item(20,0),
        10:item(30,36),
        11:item(40,5,kind=b"Unknown"),
        12:item(50,5),
        13:item(60,4,kind=b"Popup"),
        14:item(70,4).replace(b"/AS /On",b"/AS /Off")
    },modern)


class TestReferencePages(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def apply(self, data, target=None, save=False, fail=None):
        output = self.out / ("revision.pdf" if save else "preview.png")
        output.unlink(missing_ok=True)
        self.source.write_bytes(data)
        args = [*core.CHECK, "refresh-reference" if save else "reference-view", self.source,output,"5"]
        path = self.out / "selected.pdf"
        if target is not None:
            path.write_bytes(target)
            args.append(path)
        res = subprocess.run(args,capture_output=True,timeout=45)
        self.assertEqual(self.source.read_bytes(),data)
        if target is not None:
            self.assertEqual(path.read_bytes(),target)
        if fail:
            self.assertEqual(res.returncode,2,res.stdout)
            self.assertIn(fail,res.stderr)
            self.assertFalse(output.exists())
            return
        self.assertEqual(res.returncode,0,res.stderr)
        self.warnings = " ".join(json.loads(res.stdout)["Warnings"])
        if save:
            copied = output.read_bytes()
            self.assertTrue(copied.startswith(data))
            reader = pypdf.PdfReader(BytesIO(copied),strict=True)
            self.proxy = reader.pages[0]["/Resources"]["/XObject"]["/Link"]
            self.document = reader
            return copied
        with Image.open(output) as raster:
            return raster.convert("RGB")

    def compare(self, data, target, points):
        preview = self.apply(data,target)
        self.assertNotIn("unavailable",self.warnings)
        copied = self.apply(data,target,True)
        self.validate(copied)
        self.assertEqual(self.report["RevisionCount"],2)
        self.render(copied)
        for xy,color in points.items():
            self.assertEqual(preview.getpixel(xy),color,xy)
            self.assertEqual(self.rgb.getpixel(xy),color,xy)
        self.assertEqual(preview.tobytes(), self.rgb.tobytes())
        return copied

    def test_reference_page_selection_and_proxy_coordinates(self):
        for modern in (False, True):
            for page in (b"1",b"(iv)"):
                self.compare(host(page,modern),pages(modern),
                             {(5,60):WHITE,(11,21):GREEN,(40,40):BLUE,(89,69):GREEN,(91,65):WHITE,(60,73):WHITE})
                self.assertEqual(self.proxy["/Matrix"],[1,0,0,1,10,20])
                self.assertEqual(self.proxy["/BBox"],[0,0,80,50])
                self.assertEqual(self.proxy["/Group"]["/S"],"/Transparency")
                self.assertEqual(self.proxy["/Ref"]["/Page"],1 if page==b"1" else "iv")
                self.assertNotIn("/Filter",self.proxy)

    def test_reference_appearance_selection(self):
        for modern in (False,True):
            colors = [GREEN,RED,RED,GREEN,RED,GREEN,RED,BLUE]
            data = self.compare(host(modern=modern),annotated(modern),
                                {(15+10*i,60):color for i,color in enumerate(colors)})
            self.assertNotIn(b"NEVER-IMPORT",data)
            names = self.proxy["/Resources"]["/XObject"]
            self.assertEqual(len(names),5)
            self.assertEqual(names.raw_get("/AP1"),names.raw_get("/AP2"))
            self.assertEqual(names["/AP1"]["/Group"]["/S"],"/Transparency")
            self.assertNotIn("/Annots",self.document.pages[0])

    def test_reference_embedded_identifier_and_changed_revision(self):
        data = host(b"1",embedded=pages(),ids=b" /ID ["+PERMANENT+OTHER+b"]")
        self.compare(data,None,{(16,60):GREEN,(36,39):BLUE})
        self.assertIn("changed",self.warnings)
        ids = self.proxy["/Ref"]["/ID"]
        self.assertEqual(ids[0].original_bytes,ids[1].original_bytes)
        self.assertEqual(self.proxy["/Ref"]["/F"]["/EF"]["/F"].get_data(),pages())

    def test_reference_failure_falls_back_without_snapshot(self):
        (self.out / "selected.pdf").write_bytes(pages())
        for data,target,error in (
                (host(b"1",path=b"selected.pdf"),None,b"Select a target"),
                (host(b"1",ids=b" /ID ["+OTHER+OTHER+b"]"),pages(),b"identifier"),
                (host(b"(part)"),pages(ambiguous=True),b"Ambiguous"),
                (host(b"2"),pages(),b"unavailable"),
                (host(b"(IV)"),pages(),b"unavailable"),
                (host(b"1",embedded=b"unreadable"),None,b"PDF")):
            self.assertEqual(self.apply(data,target).getpixel((11,30)),RED)
            self.assertIn("Using its local proxy",self.warnings)
            self.apply(data,target,True,fail=error)

    def test_reference_layer_snapshot_preserves_host_settings(self):
        source = checks.base(b"0 1 0 rg 0 0 120 90 re f /OC /Hidden BDC "+core.RED+
                             b" EMC /OC /Shown BDC 0 0 1 rg 0 0 10 20 re f EMC",{
            1:doc.catalog(b"/OCProperties << /OCGs [5 0 R 6 0 R] /D << /OFF [5 0 R] >> >>"),
            3:doc.page(b"/Resources << /Properties << /Hidden 5 0 R /Shown 6 0 R >> >>"),
            5:b"<< /Type /OCG /Name (hidden) >>", 6:b"<< /Type /OCG /Name (shown) >>"},True)
        for layers in (False,True):
            self.compare(host(layers=layers),source,{(15,60):BLUE,(25,60):GREEN})
            settings = self.document.trailer["/Root"]["/OCProperties"]
            self.assertEqual(len(settings["/OCGs"]),3 if layers else 2)
            self.assertEqual(len(settings["/D"]["/OFF"]),2 if layers else 1)
            if layers:
                self.assertEqual(len(settings["/Configs"][0].get_object()["/ON"]),1)

    def test_reference_permissions_are_independent(self):
        import os
        import pymupdf as mu
        from test_access_rights import encrypted
        target = self.out / "target-secure.pdf"
        method = mu.PDF_ENCRYPT_AES_256
        original = pages()
        plain = host(b"1")
        for denied in ("host", "target", "neither"):
            with self.subTest(denied=denied):
                saved = self.out / f"secure-{denied}.pdf"
                target.write_bytes(encrypted(method,mu.PDF_PERM_PRINT if denied=="target" else mu.PDF_PERM_COPY,original))
                protected = encrypted(method,mu.PDF_PERM_COPY if denied=="host" else mu.PDF_PERM_MODIFY,plain)
                self.source.write_bytes(protected)
                proc = subprocess.run([*core.CHECK,"refresh-reference",self.source,saved,"5",target],
                                      env=dict(os.environ,FREESLATE_PDF_PASSWORD="reader",FREESLATE_REFERENCE_PASSWORD="reader"),
                                      capture_output=True,timeout=45)
                self.assertEqual(self.source.read_bytes(),protected)
                if denied != "neither":
                    self.assertEqual(proc.returncode,2,proc.stdout)
                    self.assertIn(b"permissions",proc.stderr)
                    self.assertFalse(saved.exists())
                    continue
                self.assertEqual(proc.returncode,0,proc.stderr)
                data = saved.read_bytes()
                self.assertTrue(data.startswith(protected))
                self.assertNotIn(b"/Body Do",data[len(protected):])
                with mu.open(saved) as docview:
                    self.assertTrue(docview.authenticate("owner"))
                    self.assertFalse(docview.is_repaired)
                    raster = docview[0].get_pixmap()
                    self.assertEqual(raster.pixel(12,31),GREEN)
                    self.assertEqual(raster.pixel(40,40),BLUE)

    def test_independent_view_of_stored_reference(self):
        import pymupdf as mu
        for modern in (False,True):
            for source,link in ((pages(modern),host(b"(iv)",modern)),(annotated(modern),host(b"0",modern))):
                preview = self.apply(link,source)
                saved = self.apply(link,source,True)
                with mu.open(stream=saved,filetype="pdf") as docview:
                    self.assertFalse(docview.is_repaired)
                    self.assertEqual(docview.page_count,1)
                    pix = docview[0].get_pixmap()
                    self.assertEqual(preview.size,(pix.width,pix.height))
                    if source == pages(modern):
                        self.assertEqual(preview.tobytes(),pix.samples)
                        continue
                    # A 10/14 scale is not exact in either rasterizer. Check
                    # every interior sample exactly and bound subpixel coverage
                    # on the vertical edges of the placed annotations only.
                    for y in range(pix.height):
                        for x in range(pix.width):
                            rgb = preview.getpixel((x,y))
                            actual = pix.pixel(x,y)
                            if actual != rgb:
                                self.assertTrue(50 <= y < 70 and 9 <= x <= 90 and x%10 in (0,9),(x,y))
                                self.assertLessEqual(max(abs(a-b) for a,b in zip(actual,rgb)),16,(x,y))
                    # A second, subpixel geometry check is independent of the
                    # coverage threshold used by either rasterizer.
                    drawings = docview[0].get_drawings()
                    self.assertEqual(len(drawings),5)
                    for x,shape in zip((10,40,60,80),drawings[1:],strict=True):
                        for actual,expected in zip(shape["rect"],(x,50,x+10,70),strict=True):
                            self.assertAlmostEqual(actual,expected,delta=1e-5)
