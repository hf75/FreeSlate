"""11.7.3, 11.7.4. Compare process and named overprints on all paint sources."""
import unittest

import test_pdf as core
import test_linked_editions as linked
import test_plates as printing
import test_document as doc
import test_validation as checks
from test_image_extra import image

BOX=b"0 0 120 90 re f "
TINT=b"<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0 0] /C1 [1 0 0 0] /N 1 >>"
CYAN=b"[/Separation /Cyan /DeviceCMYK "+TINT+b"]"
RED=b"[/Separation /RedInk /DeviceRGB "+printing.DOT+b"]"
FIXED=b"<< /FunctionType 2 /Domain [0 1] /C0 [.75] /C1 [.75] /N 1 >>"


def source(modern,spot=False,explicit=False,bitmap=False,stencil=False,mode=b"Screen"):
    background=b"/R cs .6 scn " if spot else b".6 0 0 0 k "
    front=CYAN if spot else RED
    op=(b"/C cs .75 scn " if spot else b"/R cs .75 scn ")
    # Reuse the image while toggling overprint. The cache stores pixels,
    # whereas a particular invocation determines which plates are retained.
    paint=b""
    for i,control in enumerate([b"/A",b"/B",b"/C"]):
        commands=op+BOX
        if bitmap:
            commands=(op if stencil else b"")+b"120 0 0 90 0 0 cm /Pic Do "
        paint+=b"q %d 0 40 90 re W n "%(40*i)+control+b" gs "+commands+b"Q "
    if bitmap and not stencil:
        paint+=b"q 0 70 120 20 re W n /N gs /Band sh Q "
    raw=(b"/Resources << /ColorSpace << /C "+CYAN+b" /R "+RED+b" >> "
         b"/ExtGState << /A << /op true >> /B << /BM /"+mode+b" /op true /ca .5 >> /C << /op false >> "
         b"/N << /op true /BM /"+mode+b" >> >> /Shading << /Band << /ShadingType 2 /ColorSpace "+front+
         b" /Coords [0 0 120 0] /Function "+FIXED+b" >> >> /XObject << /Pic 5 0 R >> >>")
    if explicit:
        raw+=b"/Group << /S /Transparency /CS /DeviceCMYK >>"
    pic=image(b"\0",b"/ImageMask true",bits=1) if stencil else image(b"\xbf",b"/ColorSpace "+front)
    return checks.base(background+BOX+paint,{3:doc.page(raw),5:pic},modern)


def process(modern,explicit):
    states=b"/ExtGState << /Op << /BM /Screen /op true /OPM 1 >> /Half << /ca .5 >> >>"
    page=b"/Resources << "+states+b" >>"
    if explicit: page+=b"/Group << /S /Transparency /CS /DeviceCMYK >>"
    content=(b".6 .4 0 0 k "+BOX+b"/Op gs 0 .75 0 0 k 0 0 40 90 re f /Half gs 40 0 40 90 re f")
    return checks.base(content,{3:doc.page(page)},modern)


class TestCompatiblePlates(unittest.TestCase):
    setUp=core.TestImport.setUp
    plate=printing.TestPlateRendering.plate
    audit=linked.TestLinkedEditions.audit

    def audit_preview(self,data):
        # The independent device plates above have no limitations. A screen
        # preview without a CMYK profile reports the approximation explicitly.
        self.audit(data)
        self.assertEqual(self.report["PagesExamined"],1)
        self.assertEqual(self.report["Outcome"],"Incomplete")
        problems=self.report["Issues"]
        self.assertTrue(problems)
        for issue in problems:
            self.assertEqual((issue["Code"],issue["Severity"]),("ReaderWarning","Limitation"))
            self.assertIn(issue["Message"],{"DeviceCMYK converted without output profile",
                                             "Overprint approximated on complex page"})

    def coverage(self,data,name,expected,extra=None):
        plane=self.plate(data,name)
        for x,e in zip([20,60,100],expected):
            self.assertAlmostEqual(255-plane.getpixel((x,45)),255*e,delta=1.5,msg=(name,x,e))
        if extra is not None:
            for x,e in zip([20,60,100],extra):
                self.assertAlmostEqual(255-plane.getpixel((x,10)),255*e,delta=1.5)

    def test_device_group_and_explicit_cmyk_use_same_overprint_blend(self):
        for modern in (False,True):
            for explicit in (False,True):
                data=process(modern,explicit)
                with self.subTest(modern=modern,explicit=explicit):
                    self.coverage(data,"Cyan",[.36,.48,.6])
                    self.coverage(data,"Magenta",[.30,.35,.4])

    def test_retain_spot_or_process_before_blending_paths(self):
        for modern in (False,True):
            for spot,channel in [(True,"RedInk"),(False,"Cyan")]:
                with self.subTest(modern=modern,spot=spot):
                    data=source(modern,spot)
                    self.coverage(data,channel,[.6,.48,0])
                    self.audit_preview(data)

    def test_computed_and_stencil_overprint_follow_current_colourants(self):
        for modern in (False,True):
            for spot,channel in [(True,"RedInk"),(False,"Cyan")]:
                for stencil in (False,True):
                    with self.subTest(modern=modern,spot=spot,stencil=stencil):
                        data=source(modern,spot,True,True,stencil)
                        self.coverage(data,channel,[.6,.48,0],None if stencil else [.6**2,.48**2,0])
                        self.audit_preview(data)
