"""12.5.6.5–9. Annotation borders, captions, insets and endpoint orientation."""
import unittest
from PIL import Image,ImageChops
import test_pdf as core
import test_validation as checks
from test_appearance_iso import RED,GREEN,BLUE,WHITE,paint,modern
from test_annotations import annotations

BLACK=(0,0,0)
RES=b"/Resources << >>"


class TestCalloutAppearance(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate

    def test_corrected_link_border_version(self):
        for version in (b"1.2",b"1.3",b"1.4",b"1.5",b"1.6",b"1.7",b"2.0"):
            link=b"/Subtype /Link /Rect [20 10 100 80] /Dest [3 0 R /Fit] /C [1 0 0] "
            data=annotations(link+b"/BS << /W 4 >>",page=RES)
            data=modern(data) if version==b"2.0" else data.replace(b"%PDF-1.7",b"%PDF-"+version)
            with self.subTest(version=version):
                self.validate(data,*(["FeatureVersion"] if version==b"1.2" else []))
                self.render(data)
                self.assertEqual(self.rgb.getpixel((21,41)),RED)
                self.assertEqual(self.rgb.getpixel((29,41)),WHITE)

    def test_conditional_callout_and_insets(self):
        # The inner rectangle is x=55..105 and y=30..70 in default user space.
        head=(b"/Subtype /FreeText /Rect [5 5 115 85] /RD [50 15 10 25] /DA (0 g) "
              b"/C [1 0 0] /BS << /W 2 >> /LE /Square ")
        for intent in (b"",b"/IT /FreeText",b"/IT /FreeTextTypeWriter",b"/IT /FreeTextCallout"):
            for coords in (b"[20 50 55 50]",b"[20 50 40 50 55 63]"):
                data=annotations(head+b"/CL "+coords+intent)
                with self.subTest(intent=intent,coords=coords):
                    self.render(data)
                    at=self.rgb.getpixel
                    self.assertEqual(at((35,40)),BLACK if intent.endswith(b"Callout") else WHITE)
                    self.assertEqual(at((20,36)),RED if intent.endswith(b"Callout") else WHITE)
                    self.assertEqual(at((55,35)),BLACK)
                    self.assertEqual(at((77,40)),RED)
                    for outside in [(80,19),(80,60),(105,30),(54,25)]:
                        self.assertEqual(at(outside),WHITE)
        self.render(modern(annotations(head+b"/IT /FreeTextCallout /CL [20 50 55 50] /AP << /N 6 0 R >>",
                                        more={6:paint(b"0 0 1")})))
        self.assertEqual(self.rgb.getpixel((35,40)),BLUE)

    def test_slash_orientation_and_reverse_closed_fill(self):
        for points in (b"[30 45 90 45]",b"[90 45 30 45]"):
            opts=b"/Subtype /Line /Rect [0 0 120 90] /C [1 0 0] /BS << /W 4 >> /L "+points
            self.render(annotations(opts+b" /LE [/Slash /Slash]"))
            for end in (30,90):
                # Rotate the normal 30 degrees clockwise. In the top-down
                # output a point above the endpoint is to its right.
                self.assertEqual(self.rgb.getpixel((end+4,37)),RED)
                self.assertEqual(self.rgb.getpixel((end-5,37)),WHITE)
                self.assertEqual(self.rgb.getpixel((end-5,52)),RED)
        data=annotations(opts+b" /IC [0 1 0] /LE [/RClosedArrow /RClosedArrow]")
        self.render(data)
        for x in (14,106):
            self.assertEqual(self.rgb.getpixel((x,45)),GREEN)

    def test_caption_independent_of_zero_width(self):
        base=(b"/Subtype /Line /Rect [0 0 120 90] /L [10 45 110 45] /BS << /W 0 >> "
              b"/C [1 0 0] /Contents (SIZE) /CO [0 4] ")
        for cap in (b"false",b"true"):
            self.render(annotations(base+b"/Cap "+cap))
            diff=ImageChops.difference(Image.new("RGB",(120,90),WHITE),self.rgb).getbbox()
            if cap==b"false":
                self.assertIsNone(diff)
            else:
                self.assertEqual(self.page["Text"],"SIZE")
                self.assertIsNotNone(diff)
                left,top,right,bottom=diff
                self.assertGreater(left,30)
                self.assertLess(right,90)
                self.assertGreater(top,28)
                self.assertLess(bottom,54)
