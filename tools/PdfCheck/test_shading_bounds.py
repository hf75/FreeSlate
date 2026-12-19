"""Colour intervals and invisible inks through all seven shading families."""
import unittest
import test_graphics_resources as resources
import test_groups as groups
import test_pdf as core
import test_validation as checks

SPOT=(b"[/Separation /Azure /DeviceGray << /FunctionType 2 /Domain [0 2]"
      b" /C0 [0] /C1 [.25] /N 2 >>]")
OVER=b"<< /FunctionType 2 /Domain [0 1] /C0 [2] /C1 [2] /N 1 >>"
DOMAIN=b"/Domain [0 1 0 1] /Range [0 2] /FunctionType 4"


def field(kind, space=SPOT, direct=False):
    base=b"/ShadingType %d /ColorSpace " % kind+space
    if kind==1:
        return b"<< "+base+b" /Matrix [120 0 0 90 0 0] /Function [6 0 R] >>",core.stream(b"{ pop pop 2 }",DOMAIN)
    if kind in (2,3):
        coords=b"[0 0 120 0]" if kind==2 else b"[60 45 0 60 45 80]"
        return b"<< "+base+b" /Coords "+coords+b" /Function [6 0 R] >>",OVER
    header=base+b" /BitsPerCoordinate 8 /BitsPerComponent 8 /Function 6 0 R /Decode [0 120 0 90 "
    header+=b"0 2] " if direct else b"0 1] "
    header+=b"/VerticesPerRow 2" if kind==5 else b"/BitsPerFlag 8"
    if kind in (4,5):
        body=b"".join((bytes((i==3,)) if kind==4 else b"")+bytes((x,y,255))
                      for i,(x,y) in enumerate(((0,0),(255,0),(0,255),(255,255))))
    else:
        points=[(0,0),(0,85),(0,170),(0,255),(85,255),(170,255),(255,255),(255,170),
                (255,85),(255,0),(170,0),(85,0)]
        if kind==7:
            points.extend([(85,85),(85,170),(170,170),(170,85)])
        body=b"\0"+b"".join(bytes(p) for p in points)+b"\xff"*4
    return core.stream(body,header),b"null" if direct else OVER


def data(kind,modern,direct=False):
    entry,fn=field(kind,direct=direct)
    return resources.resource(entry,b"Shading",modern,b"/R sh",{6:fn})


class TestShadingBounds(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate

    def test_limit_shading_function_values_before_the_tint_transform(self):
        for modern in (False,True):
            for kind in range(1,8):
                with self.subTest(modern=modern,kind=kind):
                    sample=data(kind,modern)
                    self.validate(sample)
                    self.assertEqual(self.render(sample),(64,)*3)
                    for x in (20,60,100):
                        self.assertEqual(self.rgb.getpixel((x,45)),(64,)*3)

    def test_null_mesh_transform_direct_colour_and_declared_decode(self):
        for modern in (False,True):
            for kind in range(4,8):
                sample=data(kind,modern,True)
                self.validate(sample)
                self.assertEqual(self.render(sample),(64,)*3)

    def test_invisible_shading_has_no_shape_in_a_native_group(self):
        base=b"1 0 0 0 k 0 0 120 90 re f "
        for modern in (False,True):
            def display(contents,resources=b"",objects=None):
                doc=groups.grouped(contents,b"/I true /CS /DeviceCMYK",resources=resources,extra=objects)
                if modern:
                    doc=doc.replace(b"%PDF-1.7",b"%PDF-2.0")
                self.render(doc)
                return self.rgb.tobytes()
            ref=display(base)
            for space in (SPOT.replace(b"/Azure",b"/None"),
                          b"[/DeviceN [/None] /DeviceGray << /FunctionType 2 /Domain [0 1] /N 1 >>]"):
                for kind in (2,5):
                    shade,fn=field(kind,space)
                    result=display(base+b"/S sh",b"/Shading << /S 7 0 R >>",{6:fn,7:shade})
                    self.assertEqual(result==ref,True,(modern,kind,space))

    def test_shading_dictionary_shape_checked_without_invocation(self):
        for modern in (False,True):
            for key,code in [(b"/Background [0 0]", "background"),(b"/BBox [0 0 (x) 5]", "bbox"),
                             (b"/Matrix [1 0 1]", "matrix"),(b"/Domain [0 1]", "domain")]:
                shape=b"<< /ShadingType 1 /ColorSpace /DeviceGray /Function [6 0 R] "+key+b" >>"
                sample=resources.resource(shape,b"Shading",modern,extra={6:field(1)[1]})
                self.validate(sample,"shading."+code)
