"""Definition checks for graphics resources, including resources never painted."""
import unittest

from PIL import Image

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_jpx


FORM = b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources << >> "
ONE = b"<< /FunctionType 2 /Domain [0 1] /N 1 >>"
AXIAL = b"/ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 120 0] /Function "
MESH = b"/ColorSpace /DeviceGray /BitsPerCoordinate 8 /BitsPerComponent 8 /Decode [0 120 0 90 0 1] "


def resource(item, kind=b"XObject", modern=False, content=b"q Q", extra=None):
    page = doc.page(b"/Resources << /" + kind + b" << /R 5 0 R >> >>")
    return checks.base(content, {3: page, 5: item, **(extra or {})}, modern)


class TestGraphicsResources(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def test_tiling_pattern_type_codes_are_integers(self):
        pattern = (b"/PatternType 1 /PaintType 1 /TilingType 3 /BBox [0 0 10 10] "
                   b"/XStep 10 /YStep 10 /Resources << >>")
        for modern in (False, True):
            self.validate(resource(core.stream(b"", pattern), b"Pattern", modern))
            bad = pattern.replace(b"Type 1", b"Type 1.0").replace(b"Type 3", b"Type 3.0")
            self.validate(resource(core.stream(b"", bad), b"Pattern", modern),
                          "pattern.type", "pattern.paint", "pattern.tiling")

    def test_unpainted_shading_function_dimensions(self):
        good = b"<< " + AXIAL + b"[" + b" ".join([ONE] * 3) + b"] /AntiAlias true >>"
        for modern in (False, True):
            self.validate(resource(good, b"Shading", modern))
            invalid = b"<< " + AXIAL.replace(b"Type 2", b"Type 2.0") + ONE + b" /AntiAlias 0 >>"
            self.validate(resource(invalid, b"Shading", modern),
                          "shading.type", "shading.dimensions", "shading.antialias")
            pattern = b"<< /PatternType 2 /Shading " + invalid + b" >>"
            self.validate(resource(pattern, b"Pattern", modern), "shading.dimensions")
            self.validate(resource(b"<< /ShadingType 1 /ColorSpace /DeviceGray /Function " + ONE + b" >>",
                                   b"Shading", modern), "shading.dimensions")

    def test_function_must_cover_all_shading_inputs(self):
        narrow = ONE.replace(b"[0 1]",b"[.1 .99]")
        for modern in (False,True):
            for interval in (b"", b"/Domain [1 0]"):
                invalid = b"<< "+interval+b" "+AXIAL+b"["+ONE+narrow+ONE+b"] >>"
                self.validate(resource(invalid,b"Shading",modern),"shading.coverage")
                self.validate(resource(invalid.replace(narrow,ONE),b"Shading",modern))
            fn = core.stream(b"{ pop }",b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1]")
            surface = b"<< /ShadingType 1 /ColorSpace /DeviceGray /Domain [0 1 -1 1] /Function 6 0 R >>"
            self.validate(resource(surface,b"Shading",modern,extra={6:fn}),"shading.coverage")
            mesh = core.stream(bytes(12), b"/ShadingType 5 /VerticesPerRow 2 "+MESH+b"/Function "+narrow)
            self.validate(resource(mesh,b"Shading",modern),"shading.coverage")

    def test_unpainted_mesh_fields_by_type(self):
        for kind in (4, 5, 6, 7):
            params = b"/ShadingType %d " % kind + MESH
            if kind == 5:
                self.validate(resource(core.stream(bytes(12), params + b"/VerticesPerRow 2"), b"Shading"))
                self.validate(resource(core.stream(bytes(12), params + b"/VerticesPerRow 2.0"), b"Shading"),
                              "shading.columns")
            else:
                params += b"/BitsPerFlag 2.0"
            bad = params.replace(b"Coordinate 8", b"Coordinate 8.0").replace(b"0 1]", b"0]")
            result = self.validate(resource(core.stream(b"", bad), b"Shading", True), "shading.bits", "shading.decode")
            self.assertEqual(result["shading.bits"]["Clause"], f"8.7.4.5.{kind+1}")

    def test_postscript_variants_never_paint_pdf_operators(self):
        for subtype in (b"/Subtype /PS", b"/Subtype /Form /Subtype2 /PS"):
            item = core.stream(core.RED, b"/Type /XObject " + subtype)
            self.validate(resource(item))
            self.validate(resource(item, modern=True), "xobject.postscript")
            self.validate(resource(core.stream(b"", subtype + b" /Level1 (bad)")), "xobject.level1")
            self.assertEqual(self.render(resource(item, content=b"/R Do")), (255, 255, 255))

    def test_xobject_stream_and_form_type(self):
        for modern in (False, True):
            self.validate(resource(b"<< /Type /XObject /Subtype /Image >>", modern=modern), "xobject.definition")
            self.validate(resource(core.stream(b"", b"/Subtype /Unknown"), modern=modern), "xobject.definition")
            self.validate(resource(core.stream(b"", FORM + b"/FormType 1.0"), modern=modern), "content.form.type")

    def test_jpx_embedded_mask_mode_type(self):
        encoded = test_jpx.encode(Image.new("RGB", (4, 4), "red"))
        definition = b"/Subtype /Image /Width 4 /Height 4 /Filter /JPXDecode /SMaskInData "
        for modern in (False, True):
            self.validate(resource(core.stream(encoded, definition + b"0"), modern=modern))
            self.validate(resource(core.stream(encoded, definition + b"0.0"), modern=modern), "image.embeddedMask")

    def test_reference_xobject_proxy_and_target(self):
        for modern in (False, True):
            for page in (b"0", b"(iv)"):
                ref = b"/Ref << /F (unavailable.pdf) /Page " + page + b" /ID [<1122> <3344>] >>"
                data = resource(core.stream(core.RED, FORM + ref), modern=modern, content=b"/R Do")
                self.assertEqual(self.render(data), (255, 0, 0))
                self.validate(data)
            bad = FORM + b"/Ref << /Page 1.0 /ID [(only)] >>"
            self.validate(resource(core.stream(b"", bad), modern=modern), "xobject.file", "xobject.page", "xobject.id")
            spec = FORM + b"/Ref << /F << /FS /URL /F (broken) >> /Page 0 >>"
            self.validate(resource(core.stream(b"", spec), modern=modern), "attachment.url")

    def test_xobject_optional_content_membership(self):
        catalog = doc.catalog(b"/OCProperties << /OCGs [6 0 R] /D << /OFF [6 0 R] >> >>")
        group = b"<< /Type /OCG /Name (Example) >>"
        for modern in (False, True):
            item = core.stream(core.RED, FORM + b"/OC 6 0 R")
            data = resource(item, modern=modern, content=b"/R Do", extra={1: catalog, 6: group})
            self.validate(data)
            self.assertEqual(self.render(data), (255, 255, 255))
            self.validate(resource(item, modern=modern, extra={6: group}), "oc.xobject")
            self.validate(resource(core.stream(b"", FORM + b"/OC 12"), modern=modern), "oc.xobject")
