"""Colour dodge and burn have different endpoint conventions in the two editions."""
import base64
import io
import re
import unittest

import pymupdf as mu
from PIL import Image

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_plates as plate
import test_static_output as output


def bars(modern,space=None,alpha=1,backdrop=1,link=False):
    defs=(b"/Resources << /ExtGState << /D << /BM /ColorDodge /ca %.4f >> "
          b"/B << /BM /ColorBurn /ca %.4f >> /A << /ca %.4f >> >> "%(alpha,alpha,backdrop))
    if link:
        defs+=b"/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> "
    defs+=b">>"
    if space:
        defs+=b" /Group << /S /Transparency /CS /"+space+b" >>"
    if link:
        defs+=b" /Annots [5 0 R]"
    data=(b"q /A gs 0 g 0 0 60 90 re f 1 g 60 0 60 90 re f Q "
          b"q /D gs 1 g 0 0 60 90 re f Q q /B gs 0 g 60 0 60 90 re f Q")
    extras={3:doc.page(defs)}
    if link:
        extras[5]=b"<< /Type /Annot /Subtype /Link /Rect [5 3 19 14] /Border [0 0 0] /Dest [3 0 R /Fit] >>"
        data+=b" BT /F1 8 Tf 6 5 Td (X) Tj ET"
    return checks.base(data,extras,v20=modern)


def corners(modern):
    return [0,255] if modern else [255,0]


class TestBlendEndpoints(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    plate=plate.TestPlateRendering.plate
    copy=output.TestStaticCopy.copy

    def test_dodge_and_burn_source_endpoints_on_each_device(self):
        for modern in (False,True):
            for space in (None,b"DeviceRGB",b"DeviceGray",b"DeviceCMYK"):
                with self.subTest(modern=modern,space=space):
                    data=bars(modern,space)
                    self.render(data)
                    self.assertEqual([self.rgb.getpixel((x,45)) for x in (20,80)],
                                     [(k,)*3 for k in corners(modern)])
                    for ink in ("Black","Gray"):
                        image=self.plate(data,ink)
                        self.assertEqual([image.getpixel((x,45)) for x in (20,80)],corners(modern))

    def test_backdrop_and_source_alpha_are_independent(self):
        for modern in (False,True):
            for ab,a in ((0,0),(0,1),(1,0),(.5,.75),(1,.5)):
                for space in (None,b"DeviceCMYK"):
                    data=bars(modern,space,a,ab)
                    self.render(data)
                    for x,b,s,edge in zip((25,95),(0,1),(1,0),corners(modern)):
                        # Remove the white paper only at the final composite.
                        expected=(1-a)*(1-ab)+a*(1-ab)*s+ab*(1-a)*b+ab*a*edge/255
                        self.assertAlmostEqual(self.rgb.getpixel((x,42))[0],255*expected,delta=2,
                                               msg=(modern,ab,a,space,x))

    def test_html_retains_label_and_internal_link_on_legacy_screen(self):
        self.render(bars(False,link=True))
        self.assertIn('aria-label="X"',self.html)
        self.assertIn('data-pdf-view=',self.html)
        self.assertIn('X',self.page["Text"])
        raw=re.search(r'data:image/png;base64,([^"]+)',self.html).group(1)
        with Image.open(io.BytesIO(base64.b64decode(raw))) as image:
            self.assertEqual([image.convert("RGB").getpixel((k*image.width//4,image.height//2))
                              for k in (1,3)],[(255,255,255),(0,0,0)])
        self.render(bars(True))
        self.assertIn("mix-blend-mode:color-dodge",self.html)
        self.assertIn("mix-blend-mode:color-burn",self.html)

    def test_copy_preserves_original_blending_when_output_edition_changes(self):
        for modern in (False,True):
            for target in (False,True):
                raw=self.copy(bars(modern,link=True),"--navigation",modern=target)
                with mu.open(stream=raw,filetype="pdf") as reader:
                    self.assertFalse(reader.is_repaired)
                    page=reader[0]
                    self.assertTrue(any(l.get("page")==0 for l in page.get_links()))
                    frame=page.get_pixmap()
                    for x,expected in zip((20,90),corners(modern)):
                        for v in frame.pixel(x,45):
                            self.assertAlmostEqual(v,expected,delta=2,msg=(modern,target,x))
                self.render(raw)
                for x,expected in zip((20,90),corners(modern)):
                    self.assertAlmostEqual(self.rgb.getpixel((x,45))[0],expected,delta=2)

    def test_compatible_is_read_as_normal_and_omitted_from_new_files(self):
        for modern in (False,True):
            source=plate.proof(b"1 0 0 rg 0 0 120 90 re f /C gs 0 1 0 rg 0 0 120 90 re f",
                               b"/C << /Type /ExtGState /BM /Compatible >>",modern=modern)
            self.assertEqual(self.render(source),(0,255,0))
            target=self.copy(source,modern=modern)
            self.assertNotIn(b"/Compatible",target)
            self.assertEqual(self.render(target),(0,255,0))
