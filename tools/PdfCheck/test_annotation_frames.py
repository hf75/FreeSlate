"""12.5.4 and 12.5.5. Frame boundaries and appearance resolution."""
import unittest
from PIL import Image,ImageChops
import test_pdf as core
import test_document as doc
import test_validation as checks
from test_appearance_iso import RED,GREEN,BLUE,WHITE,paint,modern
import test_appearance_iso as stored
from test_annotations import annotations


def frame(options,kind=b"Square"):
    return annotations(b"/Subtype /"+kind+b" /Rect [25 30 95 60] /C [1 0 0] "+options,
                       more={6:b"null"},page=b"/Resources << >>")


class TestAnnotationFrames(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    mode=stored.TestStoredAppearance.mode
    validate=checks.TestValidation.validate

    def test_confined_frames(self):
        for kind,settings in (
            (b"Square",b"/Border [0 0 1000]"),
            (b"Circle",b"/BS << /W 105 >>"),
            (b"Square",b"/BS << /W 62 /S /U >>"),
            (b"Square",b"/BS << /W 4 >> /BE << /S /C /I 2 >> /RD [1 1 1 1]"),
            (b"Circle",b"/BS << /W 4 >> /BE << /S /C /I 2 >> /RD [1 1 1 1]")):
            with self.subTest(kind=kind,settings=settings):
                source=frame(settings,kind)
                self.validate(source)
                self.render(source)
                diff=ImageChops.difference(Image.new("RGB",(120,90),WHITE),self.rgb)
                self.assertIsNotNone(diff.getbbox())
                diff.paste(0,(25,30,95,60))
                self.assertIsNone(diff.getbbox())
                if b"/BE" not in settings:
                    self.assertEqual(self.rgb.getpixel((60,45)),RED)
                if kind==b"Square" and b"/BE" not in settings:
                    self.assertEqual(self.rgb.crop((25,30,95,60)).tobytes(),bytes(RED)*(70*30))

    def test_dash_default_and_style_precedence(self):
        def pixels(properties):
            self.render(frame(properties))
            return self.rgb.tobytes()
        explicit=pixels(b"/BS << /S /D /D [3 3] /W 2 >>")
        self.assertEqual(explicit,pixels(b"/Border [0 0 2 [3]]"))
        self.assertEqual(explicit,pixels(b"/BS << /S /D /W 2 >>"))
        self.assertEqual(explicit,pixels(b"/Border [5 5 0] /BS << /S /D /D 6 0 R /W 2 >>"))
        solid=pixels(b"/BS << /S /S /W 2 >>")
        self.assertNotEqual(explicit,solid)
        self.assertEqual(solid,pixels(b"/BS << /S /Unexpected /W 2 >>"))
        self.assertEqual(pixels(b"/BE << /S /C /I 2 >>"),pixels(b"/BE << /S /C /I 2 >> /RD 6 0 R"))

    def test_explicit_empty_selection(self):
        for v20 in (False,True):
            for selected in (b"/ ",b"9 0 R",b"/Yes",b"/Off"):
                source=annotations(b"/Subtype /Widget /Rect [25 30 95 60] /FT /Btn /T (Item) /V /Yes "
                    b"/AP << /N << / 6 0 R /Yes 7 0 R /Off 8 0 R >> >> /AS "+selected,
                    more={6:paint(b"1 0 0"),7:paint(b"0 1 0"),8:paint(b"0 0 1"),9:b"/ "},
                    page=b"/Resources << >>",acro=b"/Fields [5 0 R]")
                with self.subTest(v20=v20,selected=selected):
                    got=self.render(modern(source) if v20 else source)
                    self.assertEqual(got,GREEN if selected==b"/Yes" else BLUE if selected==b"/Off" else RED)

    def test_appearance_directory_requires_forms(self):
        for v20 in (False,True):
            def directory(value):
                return checks.base(extra={1:doc.catalog(b"/Names << /AP 5 0 R >>"),
                    5:b"<< /Names [(item) 6 0 R] >>",6:value},v20=v20)
            self.validate(directory(paint(b"1 0 0")))
            self.validate(directory(core.stream(b"",b"/Subtype /Image /BBox [0 0 20 20]")),"annotation.appearanceForm")
            self.validate(directory(core.stream(b"",b"/Subtype /Form /BBox [0 0 20 20] /Matrix [1 0]")),
                          "annotation.appearanceForm")
            # A matching AP directory string cannot stand in for the actual stream reference.
            source=annotations(b"/Subtype /Square /Rect [0 0 120 90] /AP << /N (item) >>",
                page=b"/Resources << >>",more={1:doc.catalog(b"/Names << /AP 6 0 R >>"),
                6:b"<< /Names [(item) 7 0 R] >>",7:paint(b"1 0 0")})
            self.validate(modern(source) if v20 else source,"NormalAppearance")

    def test_unknown_uses_normal_only(self):
        source=annotations(b"/Subtype /Future /Rect [25 30 95 60] /AP << /N 6 0 R /R 7 0 R /D 8 0 R >>",
            more={6:paint(b"1 0 0"),7:paint(b"0 1 0"),8:paint(b"0 0 1")},page=b"/Resources << >>")
        for value in (source,modern(source)):
            for mode in ("Normal","Rollover","Down"):
                self.assertEqual(self.mode(value,mode),RED)
