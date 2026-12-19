"""Cross-clause controls for 7.3.7, 7.3.8, 7.3.10 and Table 6."""
from base64 import a85encode
import unittest
import zlib

import pymupdf as mu
import test_pdf as core
import test_document as doc
import test_jbig as jb
from test_filter_pipelines import gray, painted
from test_type_extra import TYPE3, COLOR, STENCIL
from test_filter_validation import lzw
from test_validation import base
import test_validation as checks


def image_graph(modern, indirect=False, fault=""):
    objects={6:core.stream(COLOR),7:core.stream(STENCIL+b' 10 0 60 70 re f')}
    def ref(data):
        if not indirect:
            return data
        i=6+len(objects)-(5 in objects)
        objects[i]=data
        return b"%d 0 R"%i
    def pairs(raw):
        return b"<< "+raw+b" >>"
    # The font, image, graphics state and resource name /Type deliberately
    # occur in one scope. Only real discriminators constrain the spelling.
    font=TYPE3.replace(b"/Type /Font",b"" if fault=="font" else b"/Type "+ref(b"/Font"))
    font=font.replace(b"/MacRomanEncoding",b"<< /Differences [65 /A /B] >>")
    state=pairs((b"/Type "+ref(b"/Image") if fault=="state" else b"")+b" /ca "+ref(b"1"))
    resources=pairs(b"/XObject "+ref(pairs(b"/Type 5 0 R"))+b" /ExtGState "+
                    ref(pairs(b"/Type "+ref(state)))+b" /Font "+ref(pairs(b"/F "+ref(font))))
    attributes=((b"/Type "+ref(b"/Image") if fault=="image" else b"")+
                b" /Subtype "+ref(b"/Image")+b" /Width "+ref(b"1")+b" /Height "+ref(b"1")+
                b" /BitsPerComponent "+ref(b"8")+b" /ColorSpace "+ref(b"/DeviceRGB")+
                b" /Filter "+ref(b"["+ref(b"/ASCIIHexDecode")+b" "+ref(b"/FlateDecode")+b"]")+
                b" /DecodeParms "+ref(b"[null "+ref(pairs(b"/Predictor "+ref(b"1")))+b"]"))
    image=zlib.compress(b"\x00\xff\x00").hex().encode()+b">"
    objects[5]=pairs(attributes) if fault=="missing" else core.stream(image,attributes)
    contents=b"q /Type gs 120 0 0 90 0 0 cm /Type Do Q"
    page=doc.page(b"/Resources "+ref(resources))
    switch={"text":b"(not a stream)", "array":b"[4 0 R (not a stream)]"}
    page=page.replace(b"/Contents 4 0 R",b"/Contents "+ref(switch.get(fault,b"[4 0 R]")))
    objects[3]=page
    return base(contents,objects,v20=modern)


def table6():
    # One opaque white row per filter. A compressed raster and a page
    # program have the same encoded stream grammar but different consumers.
    yield "ASCIIHexDecode", b"FF>", None, 1, 8
    yield "ASCII85Decode", a85encode(b"\xff")+b"~>", None, 1, 8
    yield "LZWDecode", lzw([256,255,257]), b"/EarlyChange 1", 1, 8
    yield "FlateDecode", zlib.compress(b"\x00\xff"), b"/Predictor 15 /Columns 1", 1, 8
    yield "RunLengthDecode", b"\x00\xff\x80", None, 1, 8
    yield "CCITTFaxDecode", jb.pack("1"+"000000000001"*2), b"/Columns 8 /K -1 /Rows 1", 8, 1
    yield "JBIG2Decode", jb.page(8,1), None, 8, 1
    yield "DCTDecode", gray(b"\xff","JPEG"), b"/ColorTransform 0", 1, 8
    yield "JPXDecode", gray(b"\xff","JPEG2000"), None, 1, 8
    yield "Crypt", b"\xff", b"/Type /CryptFilterDecodeParms /Name /Identity", 1, 8


class TestStreamRoles(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate

    def test_role_selectors_and_indirect_values_preserve_pixels(self):
        for modern in False,True:
            for indirect in False,True:
                source=image_graph(modern,indirect)
                self.validate(source)
                self.assertEqual(self.report["Filters"]["Stages"],{"ASCIIHexDecode":1,"FlateDecode":1})
                self.assertEqual(self.render(source),(0,255,0))
                with mu.open(stream=source,filetype="pdf") as reference:
                    self.assertFalse(reference.is_repaired)
                    self.assertEqual(reference[0].get_pixmap().pixel(60,45),(0,255,0))
                for kind in ("image","state","font"):
                    with self.subTest(modern=modern,indirect=indirect,kind=kind):
                        self.validate(image_graph(modern,indirect,kind),
                                      "font.definition" if kind=="font" else "DictionaryType")

    def test_page_and_raster_objects_require_a_stream_body(self):
        for modern in False,True:
            for fault,code in (("text","PageEntry"),("array","content.array.stream"),("missing","xobject.definition")):
                with self.subTest(modern=modern,fault=fault):
                    self.validate(image_graph(modern,True,fault),code)

    def test_filter_table_each_declared_stage_must_deliver_the_raster(self):
        for modern in False,True:
            observed=set()
            for name,data,params,width,depth in table6():
                with self.subTest(modern=modern,codec=name):
                    attrs=b"/Filter /"+name.encode()
                    if params:
                        attrs+=b" /DecodeParms << "+params+b" >>"
                    source=painted(modern,data,attrs,width=width,depth=depth,
                                   background=b"0 g 0 0 120 90 re f ")
                    self.validate(source)
                    self.assertEqual(self.report["Filters"]["Stages"],{name:1})
                    self.assertEqual(self.render(source),(255,255,255))
                    self.assertEqual(self.report["Images"]["Images"],1)
                    observed.add(name)
            self.assertEqual(len(observed),10)
