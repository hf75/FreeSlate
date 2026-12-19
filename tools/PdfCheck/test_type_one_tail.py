"""Type 1 fixed portion, filter boundaries, and PDF paint selection."""
import struct
import unittest
import zlib

import test_fonts as fonts
import test_pdf as core
import test_programs as face
import test_document as doc
import test_validation as diag
from test_text_dictionaries import details


def normal(tail,modern,paint=0,mode=0,filtered=False):
    data,entries=fonts.type1()
    data=data.replace(b"/PaintType 0",b"/PaintType %d"%paint)+tail
    entries=entries.replace(b"/Length3 0",b"/Length3 %d"%len(tail))
    if filtered:
        data=zlib.compress(data)
        entries+=b" /Filter /FlateDecode"
    return drawing(data,entries,modern,mode)


def compact(paint,modern,mode):
    data=fonts.cff()
    n=len(data)
    # The DICT has room for two additional operators when encoding
    # the zero-size private dictionary and encoding offset compactly.
    start=data.index(b"\x1d")
    top=(data[start:start+12]+fonts.num(paint)+b"\x0c\x05"+fonts.num(42)+b"\x0c\x08"+
         fonts.num(0)+fonts.num(n)+b"\x12"+struct.pack(">BhB",28,n-4,16))
    assert len(top)==25
    return drawing(data[:start]+top+data[start+25:],b"/Subtype /Type1C",modern,mode,b"FontFile3")


def drawing(data,entries,modern,mode,key=b"FontFile"):
    page=doc.page(b"/Resources << /Font << /F 5 0 R >> >>")
    font=(b"<< /Type /Font /Subtype /Type1 /BaseFont /Shapes /FirstChar 65 /LastChar 66 "
          b"/Widths 8 0 R /FontDescriptor 6 0 R >>")
    descriptor=details(b"Shapes")[:-2]+b"/"+key+b" 7 0 R >>"
    return diag.base(b"BT /F 50 Tf 1 10 Td %d Tr (B) Tj ET"%mode,
                     {3:page,5:font,6:descriptor,7:core.stream(data,entries),8:b"[800 800]"},modern)


class TestTypeOneTail(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=diag.TestValidation.validate

    def pixels(self,source):
        self.validate(source)
        self.render(source)
        self.assertEqual(self.page["Text"],"B")
        return self.rgb.tobytes()

    def test_present_and_reconstructed_fixed_portions(self):
        for modern in False,True:
            expected=self.pixels(normal(b"",modern))
            for tail in (b"0"*512+b" cleartomark",b"\r\n"+(b"0"*64+b"\r\n")*8+b"cleartomark\n",
                         b"0\t"*512+b"% End\ncleartomark\nrestore\n"):
                self.assertEqual(self.pixels(normal(tail,modern,filtered=True)),expected)

    def test_fixed_portion_size_and_operator_boundary(self):
        for modern in False,True:
            for n,ending in ((511,b" cleartomark"),(513,b" cleartomark"),(512,b"cleartomark"),
                             (512,b" cleartomarkExtra"),(512,b"\n"),(512,b"\nclear\n")):
                data=normal(b"0"*n+ending,modern)
                self.validate(data,"font.type1Trailer")
                self.render(data)
                self.assertEqual(self.page["Text"],"B")

    def test_font_paint_type_never_overrides_pdf_rendering_mode(self):
        for modern in False,True:
            for make in (lambda paint,m,mode:normal(b"",m,paint,mode),compact):
                images=[self.pixels(make(0,modern,mode)) for mode in (0,1)]
                self.assertNotEqual(*images)
                for mode in (0,1):
                    self.assertEqual(self.pixels(make(2,modern,mode)),images[mode])


if __name__=="__main__":
    unittest.main()
