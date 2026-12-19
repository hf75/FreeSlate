"""Follow the last DeviceN component through every consumer (8.6.6.5)."""
import unittest

import test_content_validation as validation
import test_pdf as core
import test_plates as printing
import test_validation as checks


def mapped(count):
    names=b" ".join(b"/Ink%d" % index for index in range(count))
    # One sample along every axis except the last. The alternate is exactly
    # the last tint. No exponential sample grid or calculator stack involved.
    function=core.stream(b"\x00\xff", b"/FunctionType 0 /Domain [" + b"0 1 "*count +
                         b"] /Size [" + b"1 "*(count-1)+b"2] /Range [0 1] /BitsPerSample 8")
    return b"[/DeviceN ["+names+b"] /DeviceGray 5 0 R]", function


def samples(count):
    return b"\x99" + b"\x00"*(count-2) + b"\x33"


def tile(space, count):
    return core.stream(samples(count), b"/Type /XObject /Subtype /Image /ColorSpace "+space+
                       b" /Width 1 /Height 1 /BitsPerComponent 8")


def paint(space, fn, content, modern, extra=b"", objects=None):
    return printing.proof(content, extra=b"/ColorSpace << /C "+space+b" >> "+extra,
                          objects={5:fn, **(objects or {})}, modern=modern)


class TestInkDomains(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    plate=printing.TestPlateRendering.plate
    inks=printing.TestPlateRendering.inks
    validate=checks.TestValidation.validate

    def wide(self, data):
        self.validate(data)
        self.assertIn("DeviceNChannels", [issue["Code"] for issue in self.report["PortabilityAdvice"]])

    def test_many_native_tints_initial_reset_and_last_ink(self):
        for modern in (False,True):
            for count in (33,65,1024):
                with self.subTest(modern=modern,count=count):
                    space,fn=mapped(count)
                    marks=(b"/C cs 0 0 40 90 re f .6 "+b"0 "*(count-2)+
                           b".2 scn 40 0 40 90 re f /C cs 80 0 40 90 re f")
                    data=paint(space,fn,marks,modern)
                    self.wide(data)
                    self.assertEqual(self.render(data),(51,)*3)
                    self.assertEqual([self.rgb.getpixel((x,45)) for x in (20,100)],[(255,)*3]*2)
                    self.assertEqual(self.inks(data,[20,60,100],names=["Ink0",f"Ink{count-1}"]),
                                     [(255,153,255),(255,51,255)])

    def test_many_image_samples_and_indexed_colourant_lookup(self):
        for modern in (False,True):
            for count in (65,257):
                with self.subTest(modern=modern,count=count):
                    space,fn=mapped(count)
                    table=(b"[/Indexed "+space+b" 1 <"+(bytes(count)+samples(count)).hex().encode()+b">]")
                    for model,marks,resources,objects in (
                        (space,b"120 0 0 90 0 0 cm /Tile Do",b"/XObject << /Tile 6 0 R >>",{6:tile(space,count)}),
                        (table,b"/C cs 1 sc 0 0 120 90 re f",b"",{}),
                        (space,b"120 0 0 90 0 0 cm BI /W 1 /H 1 /CS /C /BPC 8 "+
                         (b"/L %d " % count if modern else b"")+b"ID "+samples(count)+b" EI",b"",{})
                    ):
                        data=paint(model,fn,marks,modern,resources,objects)
                        self.wide(data)
                        self.assertEqual(self.render(data),(51,)*3)
                        self.assertEqual(self.inks(data,[60],names=[f"Ink{count-1}"]),[(51,)])

    def test_many_lattice_components_and_record_boundaries(self):
        count=65
        space,fn=mapped(count)
        header=(b"/ShadingType 5 /ColorSpace "+space+b" /BitsPerCoordinate 8 /BitsPerComponent 8 "
                b"/VerticesPerRow 2 /Decode [0 120 0 90 "+b"0 1 "*count+b"]")
        grid=b"".join(bytes((x,y))+samples(count) for y in (0,255) for x in (0,255))
        for modern in (False,True):
            data=printing.proof(b"/L sh",extra=b"/Shading << /L 6 0 R >>",
                                objects={5:fn,6:core.stream(grid,header)},modern=modern)
            self.wide(data)
            self.assertEqual(self.render(data),(51,)*3)
            self.assertEqual(self.inks(data,[60],names=["Ink64"]),[(51,)])
            unused=printing.proof(b"",extra=b"/Shading << /L 6 0 R >>",
                                  objects={5:fn,6:core.stream(grid[:-1],header)},modern=modern)
            self.validate(unused,"shading.vertex")

    def test_reserved_cmyk_names_without_process_and_arbitrary_order(self):
        for modern in (False,True):
            # The deliberately black approximation must not replace the real inks.
            transform=core.stream(b"{ pop pop 0 }",b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1]")
            marks=b"/C cs 1 0 scn 0 0 120 90 re f"
            for process in (b"", b"/Process << /ColorSpace /DeviceCMYK /Components [/Cyan /Magenta /Yellow /Black] >>"):
                space=b"[/DeviceN [/Magenta /Cyan] /DeviceGray 5 0 R << /Subtype /NChannel "+process+b" >>]"
                data=paint(space,transform,marks,modern)
                issues=validation.TestContentValidation.report(self,data)
                self.assertEqual([(i["Severity"],i["Message"]) for i in issues],
                                 [("Limitation","DeviceCMYK converted without output profile")])
                self.assertEqual(self.render(data),(255,0,255))
                self.assertEqual(self.inks(data,[60]),[(0,),(255,),(0,),(0,)])

    def test_process_names_identify_distinct_channels_in_one_model(self):
        for modern in (False,True):
            for family,order,inks in (
                (b"DeviceCMYK",b"/Cyan /Magenta /Yellow /Cyan",b"/Magenta"),
                (b"DeviceCMYK",b"/Black /Magenta /Yellow /Cyan",b"/Cyan"),
                (b"DeviceCMYK",b"/Cyan /Magenta /None /Black",b"/Cyan"),
                (b"DeviceRGB",b"/R /G /B",b"/R /G /B /Cyan"),
                (b"DeviceGray",b"/Black",b"/Black"),
            ):
                count=inks.count(b"/")
                space=(b"[/DeviceN ["+inks+b"] /DeviceGray 5 0 R << /Subtype /NChannel /Process << "
                       b"/ColorSpace /"+family+b" /Components ["+order+b"] >> >>]")
                self.validate(paint(space,mapped(count)[1],b"",modern),"color.devicen.model")
