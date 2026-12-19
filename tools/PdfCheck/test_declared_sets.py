"""Both ISO 32000 editions, 14.2 and correction 367. Explicit declarations only."""
import unittest
import io
import json
from pypdf import PdfReader
import test_raster_writing as raster
import test_pdf as core
import test_validation as checks
import test_postscript as printer
from test_program_marks import sample, FORM
from test_text_contracts import text


class TestDeclaredSets(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate
    write = printer.TestPostScript.write

    def test_explicit_graphics_and_empty_programs(self):
        for v20 in (False,True):
            for program in (b"",b"/Span BMC EMC"):
                self.validate(sample(program,b"/ProcSet []",modern=v20))
                seen = [(f["Role"],f["Key"]) for f in self.report["DeprecatedFeatures"]]
                self.assertEqual(("Resource","ProcSet") in seen,v20)
            data = sample(core.RED,b"/ProcSet []",modern=v20)
            self.validate(data,"content.procSet.pdf")
            self.assertEqual(self.render(data),(255,0,0))
            self.validate(sample(b"q Q",b"/ProcSet [ /ImageB /Text ]",modern=v20),"content.procSet.pdf")
            body = b"BT /F 10 Tf 5 5 Td (abc) Tj ET"
            self.validate(text(body,v20,b"/ProcSet [/Text]"))
            self.validate(text(body+b" "+core.RED,v20,b"/ProcSet [/Text]"),"content.procSet.pdf")
            self.validate(text(body,v20,b"/ProcSet []"),"content.procSet.text")

    def test_forms_use_local_declarations(self):
        for v20 in (False, True):
            def form(outer,inner):
                proc = core.stream(b"0 g 0 0 4 5 re f",FORM+b"<< /ProcSet ["+inner+b"] >>")
                return sample(b"/Box Do",b"/XObject << /Box 5 0 R >> /ProcSet ["+outer+b"]",{5:proc},v20)
            for outer,inner,owner in ((b"/Text",b"/PDF",4),(b"/PDF",b"/Text",5)):
                source = form(outer,inner)
                issue = self.validate(source,"content.procSet.pdf")
                self.assertEqual(issue["content.procSet.pdf"]["ObjectNumber"],owner)
            self.validate(form(b"/PDF",b"/PDF"))

    def test_image_procedure_sets_and_indirect_values(self):
        for v20 in (False,True):
            for space,raw,want in (
                (b"/DeviceGray",b"z",b"/ImageB"),
                (b"/DeviceRGB",b"abc",b"/ImageC"),
                (b"/DeviceCMYK",b"abcd",b"/ImageC"),
                (b"[/Indexed /DeviceRGB 1 <FF00000000FF>]",b"\x01",b"/ImageI"),
                (None,b"\x00",b"/ImageB")):
                options = b"/ImageMask true" if space is None else b"/ColorSpace "+space+b" /BitsPerComponent 8"
                image = core.stream(raw,b"/Type /XObject /Subtype /Image /Width 1 /Height 1 "+options)
                resource = b"/XObject << /A 5 0 R >> /ProcSet 6 0 R"
                objects = {5:image,6:b"[7 0 R]",7:want}
                with self.subTest(v20=v20,space=space):
                    valid = sample(b"/A Do",resource,objects,v20)
                    if space == b"/DeviceCMYK":
                        # This fixture deliberately does not install an output profile.
                        self.source.write_bytes(valid)
                        p = core.probe("validate", self.source, timeout=60)
                        self.assertEqual(p.returncode,3,p.stderr[:100])
                        self.assertEqual({(r["Code"],r["Message"],r["Severity"]) for r in json.loads(p.stdout)["Issues"]},
                            {("ReaderWarning","DeviceCMYK converted without output profile","Limitation")})
                    else:
                        self.validate(valid)
                    self.validate(sample(b"/A Do",resource,{**objects,7:b"/Text"},v20),
                                  "content.procSet.image"+chr(want[-1]))

    def test_inline_images_use_named_or_abbreviated_spaces(self):
        for v20 in (False,True):
            for name,raw,other,expect in (
                (b"/G",b"z",b"",b"ImageB"),
                (b"/RGB",b"abc",b"",b"ImageC"),
                (b"/Any",b"\x01",b"/ColorSpace << /Any [/Indexed /DeviceGray 1 <00FF>] >>",b"ImageI")):
                program=(b"BI /W 1 /H 1 /BPC 8 /CS "+name+(b" /L %d"%len(raw) if v20 else b"")+
                         b" ID "+raw+b" EI")
                resources=other+b" /ProcSet [/"
                with self.subTest(v20=v20,name=name):
                    self.validate(sample(program,resources+expect+b"]",modern=v20))
                    self.validate(sample(program,resources+b"PDF]",modern=v20),
                                  "content.procSet.image"+chr(expect[-1]))

    def test_postscript_interprets_graphics_locally(self):
        for v20 in (False,True):
            for item in (b"",b"/ProcSet [/PDF]",b"/ProcSet [/PrivateOperator]"):
                self.write(sample(core.RED,item,modern=v20))
                self.assertNotIn(b"/PrivateOperator",self.ps)
                self.assertNotIn(b"/ProcSet",self.ps)
                page,=printer.unpack(self.ps)
                self.assertEqual(page.tobytes(),bytes((255,0,0))*(120*90))

    def test_writer_emits_only_legacy_categories_for_scans(self):
        for v20 in (False,True):
            source=[raster.page(raw,1,1,name) for raw,name in
                    ((b"\x07","DeviceGray"),(b"\x07\x19\x70","DeviceRGB"))]
            data,_=raster.TestRasterWriting.write(self,v20,source)
            pages=PdfReader(io.BytesIO(data),strict=True).pages
            for page,image in zip(pages,("/ImageB","/ImageC"),strict=True):
                resources=page["/Resources"]
                if v20:
                    self.assertNotIn("/ProcSet",resources)
                else:
                    self.assertEqual(list(resources["/ProcSet"]),["/PDF",image])
