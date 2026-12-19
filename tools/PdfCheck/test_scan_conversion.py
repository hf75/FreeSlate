"""ISO 32000-1 10.6.4 and -2 10.7.4, device pixels of the press proof."""
import unittest
import test_pdf as core
import test_plates as plates

# Make test coordinates coincide with the top-left origin of the device.
DEVICE = b"1 0 0 -1 0 90 cm 0 g "


def box(x0,y0,x1,y1):
    return {(x,y) for x in range(x0,x1) for y in range(y0,y1)}


def black(image):
    return {(i % image.width,i // image.width) for i,v in enumerate(image.getdata()) if v < 255}


class TestScanConversion(unittest.TestCase):
    setUp = core.TestImport.setUp
    plate = plates.TestPlateRendering.plate

    def scan(self,content,*flags,dpi=72,**resources):
        data = plates.proof(DEVICE+content,**resources)
        return self.plate(data,"Black","--scan",*flags,dpi=dpi)

    def pixels(self,image,expected,ink=0):
        points = black(image)
        self.assertEqual(len(points-expected),0,("extra",sorted(points-expected)[:10]))
        self.assertEqual(len(expected-points),0,("missing",sorted(expected-points)[:10]))
        self.assertEqual({image.getpixel(p) for p in points},{ink} if expected else set())

    def test_fractional_slivers_and_integral_ceilings(self):
        drawing = (b"3 4 2 3 re f 15.98 7.99 .03 .02 re f 22.01 10 .001 1 re f "
                   b"31.5 15.5 -1.5 -1.5 re f 119.99 89.99 .03 .03 re f -5 -5 3 3 re f")
        expected = box(3,4,5,7)|box(15,7,17,9)|{(22,10),(119,89)}|box(30,14,32,16)
        for modern in (False,True):
            self.pixels(self.scan(drawing,modern=modern),expected)
            self.pixels(self.scan(drawing,"--dots",modern=modern),expected)

    def test_zero_extent_fills_open_contours_and_points(self):
        data = (b"1 2 0 8 re f 4.5 4 6 0 re f 14 2 m 14 7 l f 21 3 m 21 3 l f "
                b"22 30 m f 24.9 6.9 0 0 re f 30 3 m 39 3 l 39 3.02 l f")
        self.pixels(self.scan(data),box(1,2,2,10)|box(4,4,11,5)|box(14,2,15,7)|
                    {(21,3),(24,6)}|box(30,3,39,4))

    def test_clips_intersect_after_conversion_and_restore(self):
        data = (b"q 4.01 2.01 .1 .1 re W n 4.85 2.86 .01 .01 re f "
                b"5.01 2.01 .1 .1 re f Q 6.01 2.01 .1 .1 re f "
                b"q 12 4 0 3 re W n 12.99 4.2 .005 .1 re f Q "
                b"q 1 1 0 0 re W n 1.99 1.99 .02 .02 re f Q")
        self.pixels(self.scan(data),{(4,2),(6,2),(12,4),(1,1)})

    def test_winding_even_odd_and_composite_only_once(self):
        drawing = (b"/A gs 2 2 9 9 re 4 4 5 5 re f* 12 2 9 9 re 14 4 5 5 re f "
                   b"22 2 9 9 re 24 9 5 -5 re f 50.1 3.2 .2 .2 re 50.6 3.6 .1 .1 re f")
        expected = (box(2,2,11,11)-box(4,4,9,9))|box(12,2,21,11)|(box(22,2,31,11)-box(24,4,29,9))|{(50,3)}
        image = self.scan(drawing,states=b"/A << /ca 0.5 >>")
        ink = image.getpixel((3,3))
        self.assertLessEqual(abs(ink-127.5),.5)
        self.pixels(image,expected,ink)

    def test_pen_width_cap_dash_and_device_transform(self):
        data = (b".1 w 1 4 m 11 4 l S 2 J 20 4 m 26 4 l S 0 J [1 2] 0 d "
                b"30 4.1 m 38 4.1 l S [] 0 d 0 2 -1 0 60 0 cm 1 4 m 5 4 l S")
        self.pixels(self.scan(data), box(1,3,11,5)|box(19,3,27,5)|{(30,4),(33,4),(36,4)}|box(55,2,57,10))
        self.pixels(self.scan(b".001 w 4 4 m 7 4 l S",dpi=144),box(8,7,14,9))

    def test_closed_cubic_and_round_pen(self):
        drawing = (b"5 5 m 5 9 9 9 9 5 c h f 1 J 2 w 15 6 m 18 6 l S")
        self.pixels(self.scan(drawing),box(5,5,9,8)|box(14,5,19,7))

    def test_image_uses_inverse_center_samples_and_half_open_bounds(self):
        image = core.stream(b"\x00\xff\x00",b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray "
                            b"/Width 3 /Height 1 /BitsPerComponent 8")
        drawing = (b"q 3 0 0 1 2.5 1.5 cm /I Do Q q .2 0 0 .2 6.75 4.75 cm /I Do Q "
                   b"q 0 3 -1 0 9 1 cm /I Do Q q -6 0 0 2 20 2 cm /I Do Q")
        self.pixels(self.scan(drawing,extra=b"/XObject << /I 5 0 R >>",objects={5:image}),
                    {(2,1),(4,1),(8,1),(8,3)}|box(14,2,16,4)|box(18,2,20,4))

    def test_screen_selector_tracks_partial_device_pixel(self):
        state = b"/H << /HT << /HalftoneType 5 /Default 5 0 R >> >>"
        drawing = b".5 g q /H gs 1.1 1.1 .01 .01 re f Q 2.1 1.1 .01 .01 re f"
        ht = core.stream(b"\xff",b"/HalftoneType 6 /Width 1 /Height 1")
        self.pixels(self.scan(drawing,"--dots","--threshold","1",states=state,objects={5:ht}),{(1,1)})

    def test_fractional_repeat_grid_recomputes_each_cell(self):
        pattern = core.stream(b"0 g .01 .01 .1 .1 re f",b"/Type /Pattern /PatternType 1 /PaintType 1 "
            b"/TilingType 2 /BBox [0 0 1 1] /XStep 2.5 /YStep 3.25 /Resources << >>")
        drawing = b"/Pattern cs /P scn 0 0 14 12 re f"
        # The default pattern matrix uses page space, so the first painted
        # row from the top is floor(90 - 27*3.25 - .01).
        self.pixels(self.scan(drawing,extra=b"/Pattern << /P 5 0 R >>",objects={5:pattern}),
                    {(x,y) for x in (0,2,5,7,10,12) for y in (2,5,8,11)})
