"""ISO 32000 chapter 8. Paired page programs, raster geometry and print behaviour."""
import math
import subprocess
import unittest

import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_content_validation as programs
import test_validation as checks
import test_graphics_resources as resources


def page(body, modern, dictionary=b"", extra=None):
    properties = doc.page(b"/Resources << " + dictionary + b" >>")
    return checks.base(body, {3:properties, **(extra or {})}, modern)


class TestGraphicsRules(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def pixels(self, data, probes, independent=True):
        self.render(data)
        self.assertEqual(self.rgb.size, (120, 90))
        with mu.open(stream=data, filetype="pdf") as source:
            image = source[0].get_pixmap() if independent else None
            for (x,y), color in probes.items():
                target = (color,) * 3 if isinstance(color,int) else color
                self.assertEqual(self.rgb.getpixel((x,89-y)),target,(x,y))
                if image:
                    self.assertEqual(image.pixel(x,89-y),target,("MuPDF",x,y))

    def test_user_width_transforms_perpendicular_to_each_path_and_restores(self):
        drawing = (b"q 2 0 0 3 6 9 cm 4 w 4 9 m 28 9 l S 40 4 m 40 22 l S Q "
                   b"1 0 0 RG 2 w 10 60 m 50 60 l S")
        probes = {}
        for j in range(25,48):
            probes[32,j] = 0 if 30<=j<42 else 255
        for i in range(76,96):
            probes[i,47] = 0 if 82<=i<90 else 255
        for j in range(54,66):
            probes[32,j] = (255,0,0) if 59<=j<61 else 255
        for modern in (False, True):
            data = page(drawing,modern)
            self.pixels(data,probes)
            self.validate(data)

    def test_width_clips_in_state_and_invalid_source_stays_reportable(self):
        program = b"q -12 w 15 18.5 m 105 18.5 l S Q q /N gs 15 48.5 m 105 48.5 l S Q"
        ext = b"/ExtGState << /N << /LW -12 >> >>"
        for modern in (False, True):
            data = page(program,modern,ext)
            self.validate(data,"content.width","graphics.width")
            self.render(data)
            self.assertEqual(self.html.count('vector-effect="non-scaling-stroke"'),2)
            actual = self.rgb.tobytes()
            zero = page(program.replace(b"-12",b"0"),modern,ext.replace(b"-12",b"0"))
            self.validate(zero)
            self.render(zero)
            self.assertEqual(actual,self.rgb.tobytes())
            self.assertEqual([y for y in range(90) if self.rgb.getpixel((45,89-y))[0]<128],[18,48])

    def test_join_shapes_and_miter_boundary_are_local_to_a_subpath(self):
        # A right angle has a miter ratio of sqrt(2). Probe the regions
        # separating square, circular and diagonal outer corners.
        shapes = []
        probes = {}
        for i,(kind,limit) in enumerate([(0,b"1.415"),(0,b"1.414"),(1,b"10"),(2,b"10")]):
            x = i*30
            shapes.append(b"q 1 0 0 1 %d 0 cm 16 w %d j %s M 10 8 m 10 32 l 23 32 l S Q" % (x,kind,limit))
            probes[x+3,38] = 0 if i==0 else 255
            probes[x+5,36] = 0 if i in (0,2) else 255
            probes[x+8,33] = 0
        self.assertTrue(1.414 < math.sqrt(2) < 1.415)
        # Intersecting endpoints of separate subpaths never get a miter.
        shapes.append(b"16 w 0 j 10 M 10 53 m 10 72 l 10 72 m 28 72 l S")
        probes[5,76] = 255
        for modern in (False, True):
            self.pixels(page(b" ".join(shapes),modern),probes)

    def test_winding_parity_and_fill_stroke_close_variants(self):
        # Outer and inner contours have the same winding in the left half.
        # The second inner contour winds in the opposite direction.
        path = (b"4 10 52 70 re 12 20 36 50 re "
                b"64 10 52 70 re 108 20 -36 50 re ")
        for modern in (False,True):
            for op in (b"f",b"F",b"f*",b"B",b"B*",b"b",b"b*",b"W n",b"W* n"):
                with self.subTest(modern=modern,op=op):
                    drawing = b"1 0 0 rg 0 0 1 RG 4 w "+path+op
                    if op.startswith(b"W"):
                        drawing += b" 0 0 120 90 re f"
                    probes = {(28,45):255 if b"*" in op else (255,0,0),
                              (93,45):255, (5,45):(0,0,255) if op[:1] in (b"B",b"b") else (255,0,0),
                              (68,45):(255,0,0), (59,45):255}
                    self.pixels(page(drawing,modern),probes)

    def test_open_fill_and_curve_shortcuts_use_the_current_point(self):
        a = b"9 10 m 9 10 25 75 55 74 c 80 72 109 10 109 10 c"
        b = b"9 10 m 25 75 55 74 v 80 72 109 10 y"
        for modern in (False, True):
            for original,short in [(a+b" h S",b+b" s"),(a+b" h f",b+b" f"),
                                    (a+b" h B*",b+b" b*")]:
                self.render(page(b"4 w "+original,modern))
                full = self.rgb.tobytes()
                self.render(page(b"4 w "+short,modern))
                self.assertEqual(full,self.rgb.tobytes())
                self.assertGreater(full.count(0),100)

    def test_printed_reference_uses_local_form_and_flattened_appearance(self):
        # The snapshot includes a subsidiary form for a printable appearance.
        # No resolver or neighbouring target PDF is required.
        detail = core.stream(b"0 0 1 rg 50 35 20 20 re f",resources.FORM)
        ref = (b"/Subtype /Form /BBox [10 10 110 80] /Group << /S /Transparency /I true >> "
               b"/Resources << /XObject << /Note 6 0 R >> >> "
               b"/Ref << /F (unavailable.pdf) /Page 0 >>")
        proxy = core.stream(core.RED + b" /Note Do",ref)
        for modern in (False,True):
            data = resources.resource(proxy,modern=modern,content=b"/R Do",extra={6:detail})
            self.validate(data)
            self.assertEqual(self.render(data),(0,0,255))
            target = self.out / ("proxy-%d.pdf" % modern)
            subprocess.run([*core.CHECK,"print-copy",self.source,target],capture_output=True,check=True,timeout=45)
            with mu.open(target) as copy:
                self.assertFalse(copy.is_repaired)
                pic = copy[0].get_pixmap()
                self.assertEqual(pic.pixel(60,45),(0,0,255))
                self.assertEqual(pic.pixel(30,40),(255,0,0))
                self.assertEqual(pic.pixel(5,45),(255,255,255))

    def test_undefined_paint_is_ignored_in_pdf20_with_ec3(self):
        bare = b"S s f F f* B B* b b* n"
        program = bare + b" 1 0 0 rg 10 5 100 80 re f " + bare
        self.validate(page(program,False),"content.path.empty")
        data = page(program,True)
        self.validate(data)
        self.assertEqual(self.render(data),(255,0,0))
        self.assertFalse(self.info["Warnings"])
        self.validate(page(b"W* n",True),"content.path.empty")
        self.validate(page(b"BT S ET",True),"content.text.object")

    def test_device_colors_reset_and_keep_distinct_paint_parameters(self):
        program = (
            b"0 G 1 g 0 0 120 90 re f "
            b".2 g 0 0 20 90 re f /DeviceGray cs 20 0 20 90 re f "
            b"0 1 0 rg 40 0 20 90 re f /DeviceRGB cs 60 0 20 90 re f "
            b"1 0 0 0 k 80 0 20 90 re f /DeviceCMYK cs 100 0 20 90 re f "
            b"1 0 0 RG 8 w 0 45 m 120 45 l S "
            b"q 0 0 1 rg 0 67 120 10 re f Q 0 80 120 10 re f")
        probes = {(10,10):51,(30,10):0,(50,10):(0,255,0),(70,10):0,(90,10):(0,255,255),
                  (110,10):0,(50,45):(255,0,0),(50,70):(0,0,255),(50,85):0}
        alt = (program.replace(b".2 g",b"/DeviceGray cs .2 sc")
               .replace(b"0 1 0 rg",b"/DeviceRGB cs 0 1 0 scn")
               .replace(b"1 0 0 0 k",b"/DeviceCMYK cs 1 0 0 0 sc")
               .replace(b"1 0 0 RG",b"/DeviceRGB CS 1 0 0 SC"))
        for modern in (False,True):
            self.pixels(page(program,modern),probes,independent=False)
            image = self.rgb.tobytes()
            self.render(page(alt,modern))
            self.assertEqual(image,self.rgb.tobytes())
            issues = programs.TestContentValidation.report(self,page(alt,modern))
            self.assertEqual([(i["Severity"],i["Message"]) for i in issues],
                             [("Limitation","DeviceCMYK converted without output profile")])

    def test_operands_clipped_before_tint_conversion_and_reported(self):
        # The tint transform domain extends beyond the valid tint interval.
        # Clipping the final grey level would give visibly different values.
        space = (b"/ColorSpace << /Spot [/Separation /Ochre /DeviceGray "
                 b"<< /FunctionType 2 /Domain [0 2] /C0 [0] /C1 [.4] /N 1 >>] >>")
        drawing = (b"/DeviceGray cs 2 sc 0 0 30 90 re f /DeviceRGB cs 2 -1 .2 scn 30 0 30 90 re f "
                   b"/Spot cs 2 scn 60 0 30 90 re f /Saturation ri 90 0 30 90 re f")
        for modern in (False,True):
            data = page(drawing,modern,space)
            self.validate(data,"content.color.range")
            errors = [i for i in self.report["Issues"] if i["Code"]=="content.color.range"]
            self.assertEqual(len(errors),3)
            self.pixels(data,{(15,35):255,(45,35):(255,0,51),(75,35):102,(105,35):102},False)

    def test_indexed_lookup_rounds_half_up_then_clips_and_can_use_a_stream(self):
        data = bytes.fromhex("ff0000 00ff00 0000ff")
        expected = [(255,0,0)]*3 + [(0,255,0)]*2 + [(0,0,255)]*3
        drawing = b"/C cs " + b" ".join((value + b" " if value else b"") + b"%d 0 15 90 re f" % (i*15)
                                      for i,value in enumerate([b"",b"-2 sc",b".49 sc",b".5 sc",b"1.49 sc",
                                                                b"1.5 sc",b"2 sc",b"300 scn"]))
        for modern in (False,True):
            def indexed(table):
                return b"/ColorSpace << /C [/Indexed /DeviceRGB 2 " + table + b"] >>"
            for table,extra in [(b"<"+data.hex().encode()+b">",{}),(b"5 0 R",{5:core.stream(data)})]:
                pdf = page(drawing,modern,indexed(table),extra)
                self.validate(pdf)
                self.pixels(pdf,{(i*15+7,40):v for i,v in enumerate(expected)},False)
            self.validate(page(drawing,modern,indexed(b"<ff0000>")),"color.indexed.lookup")

    def test_image_origin_decode_and_reversed_decode_endpoints(self):
        # The first stored row is at the top even though page user-space y grows upwards.
        raw = bytes([0,85,170,255])
        params = b"/Subtype /Image /ColorSpace /DeviceGray /Width 2 /Height 2 /BitsPerComponent 8 "
        program = b"q 80 0 0 60 20 15 cm /R Do Q"
        for modern in (False,True):
            for decode,levels in ((b"",[0,85,170,255]),(b"/Decode [1 0]",[255,170,85,0]),
                                  (b"/Decode [-1 2]",[0,0,255,255])):
                data = resources.resource(core.stream(raw,params+decode),modern=modern,content=program)
                self.validate(data)
                grid = dict(zip([(40,60),(80,60),(40,30),(80,30)],levels))
                grid.update({(12,40):255,(50,76):255})
                self.pixels(data,grid)

    def test_explicit_mask_has_independent_grid_and_polarity(self):
        color = b"/Subtype /Image /ColorSpace /DeviceRGB /Width 1 /Height 1 /BitsPerComponent 8 /Mask 6 0 R"
        mask = b"/Subtype /Image /ImageMask true /Width 4 /Height 2 /BitsPerComponent 1 "
        program = b"0 0 1 rg 0 0 120 90 re f 120 0 0 90 0 0 cm /R Do"
        for modern in (False,True):
            for reverse in (False,True):
                extra = {6:core.stream(b"\x50\xa0",mask+(b"/Decode [1 0]" if reverse else b""))}
                data = resources.resource(core.stream(b"\xff\x00\x00",color),modern=modern,content=program,extra=extra)
                self.validate(data)
                self.pixels(data,{(x*30+15,y*45+22): (255,0,0) if (x+y+reverse)%2 else (0,0,255)
                                  for x in range(4) for y in range(2)})

    def test_interpolation_only_smooths_the_requested_image(self):
        params = b"/Subtype /Image /Width 2 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8"
        program = (b"q 120 0 0 30 0 60 cm /A Do Q q 120 0 0 30 0 30 cm /B Do Q "
                   b"q 120 0 0 30 0 0 cm /C Do Q")
        objects = {i:core.stream(b"\0\xff",params+flag)
                   for i,flag in enumerate([b"",b" /Interpolate true",b" /Interpolate false"],5)}
        for modern in (False,True):
            data = page(program,modern,b"/XObject << /A 5 0 R /B 6 0 R /C 7 0 R >>",objects)
            self.render(data)
            row = lambda y: [self.rgb.getpixel((x,y))[0] for x in range(120)]
            self.assertEqual(row(15),[0]*60+[255]*60)
            self.assertEqual(row(15),row(75))
            values = row(45)
            self.assertEqual((values[0],values[-1]),(0,255))
            self.assertEqual(values,sorted(values))
            self.assertGreater(len(set(values)),20)
            self.assertLess(abs(values[59]-128),7)

    def test_indexed_duotone_preserves_independent_ink_values_on_plates(self):
        import test_plates as plates
        space = (b"/ColorSpace << /Ink [/Indexed [/DeviceN [/Cyan /Black] /DeviceCMYK 5 0 R] "
                 b"3 <0000 ff00 00ff 8040>] >>")
        transform = core.stream(b"{ 0 0 3 -1 roll }",
                                b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1 0 1]")
        body = b"/Ink cs " + b" ".join(b"%d sc %d 0 30 90 re f" % (x,x*30) for x in range(4))
        for modern in (False,True):
            data = page(body,modern,space,{5:transform})
            for channel,wanted in (("Cyan",[255,0,255,127]),("Black",[255,255,0,191]),
                                   ("Magenta",[255]*4),("Yellow",[255]*4)):
                sheet = plates.TestPlateRendering.plate(self,data,channel)
                self.assertEqual([sheet.getpixel((x,45)) for x in range(15,120,30)],wanted,channel)

    def test_pattern_reset_paints_nothing_then_uses_its_base_color(self):
        tile = core.stream(b"0 0 6 10 re f",
                           b"/PatternType 1 /PaintType 2 /TilingType 1 /BBox [0 0 10 10] "
                           b"/XStep 10 /YStep 10 /Resources << >>")
        colors = b"/ColorSpace << /Tiles [/Pattern /DeviceRGB] >> /Pattern << /Part 5 0 R >>"
        content = (b"0 0 1 rg 0 0 120 90 re f /Tiles cs 0 0 120 90 re f "
                   b"1 0 0 /Part scn 40 0 40 90 re f 0 1 0 /Part scn 80 0 40 90 re f")
        for modern in (False,True):
            data = page(content,modern,colors,{5:tile})
            self.validate(data)
            self.pixels(data,{(23,45):(0,0,255),(43,45):(255,0,0),(48,45):(0,0,255),
                              (83,45):(0,255,0),(88,45):(0,0,255)},False)
