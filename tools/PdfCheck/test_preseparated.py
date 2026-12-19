"""ISO 32000 14.11.4. Physical colourants stored on separate pages."""
import unittest
import test_pdf as core
import test_document as doc
import test_validation as checks
import test_plates as printing
import test_simulated_press as sim
from test_associated import version2

PAGES=b"[5 0 R 3 0 R]"
INK=b"Deep#20Blue"
RED=b"<< /FunctionType 2 /Domain [0 1] /C0 [1 1 1] /C1 [1 0 0] /N 2 >>"
SPACE=b"[/Separation /"+INK+b" /DeviceRGB "+RED+b"]"
BARS=b"0 g 40 0 20 90 re f .5 g 60 0 20 90 re f 1 g 80 0 20 90 re f"
FIRST=b"0 g 0 0 20 90 re f .5 g 20 0 20 90 re f"


def separated(modern=True,edits=(),first=FIRST,second=BARS,profile=False):
    fix=b"/Resources << /XObject << /Chip 10 0 R >> >> /SeparationInfo "
    sep1=b"<< /Pages 8 0 R /DeviceColorant /Cyan >>"
    sep2=b"<< /Pages "+PAGES+b" /DeviceColorant (Deep Blue) /ColorSpace "+SPACE+b" >>"
    base={
        2:b"<< /Type /Pages /MediaBox [0 0 120 90] /Count 2 /Kids [3 0 R 5 0 R] >>",
        3:doc.page(fix+sep1),
        5:doc.page(fix+b"7 0 R").replace(b"/Contents 4 0 R",b"/Contents 6 0 R"),
        6:core.stream(second),7:sep2,8:PAGES,
        9:core.stream(b"{ exch pop 1 exch sub dup 1 exch }",
                      b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1]"),
        10:core.stream(b"\x00\x80\xff",b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray "
                       b"/BitsPerComponent 8 /Width 3 /Height 1")}
    if profile:
        import test_output_intents as outputs
        base[1]=doc.catalog(b"/OutputIntents ["+outputs.direct(11)+b"]")
        base[11]=outputs.material(.75)
    for number,old,new in edits:
        if old not in base[number]:raise AssertionError((number,old))
        base[number]=base[number].replace(old,new,1)
    return version2(base,first) if modern else core.pdf(first,base)


class TestPreseparated(unittest.TestCase):
    setUp=core.TestImport.setUp
    simulate=sim.TestSimulatedPress.simulate
    color=sim.TestSimulatedPress.color
    plate=printing.TestPlateRendering.plate
    inks=printing.TestPlateRendering.inks
    validate=checks.TestValidation.validate

    def test_group_order_device_colorant_name_or_string_and_pdf20_notice(self):
        for modern in False,True:
            pdf=separated(modern)
            self.validate(pdf)
            deprecated=[d for d in self.report["DeprecatedFeatures"] if d["Key"]=="SeparationInfo"]
            self.assertEqual([d["Occurrences"] for d in deprecated],[2] if modern else [])
            self.simulate(pdf)
            self.assertEqual(self.info["Colorants"],["Deep Blue","Cyan"])
            self.assertEqual(self.info["Separations"],[
                dict(Page=2,Pages=[2,1],DeviceColorant="Deep Blue",ColorSpace="Separation",Component=0),
                dict(Page=1,Pages=[2,1],DeviceColorant="Cyan",ColorSpace=None,Component=None)])

    def test_gray_values_use_only_the_named_physical_inks(self):
        for modern in False,True:
            pdf=separated(modern)
            actual=self.inks(pdf,[10,30,50,70,90],names=["Cyan","Deep Blue"])
            self.assertEqual(actual,[(255,127,0,0,0),(0,0,255,127,0)])
            self.assertEqual(self.info["SpotNames"],["Deep Blue"])
            self.plate(pdf,"Black",reject="one stored separation")
            self.plate(pdf,"Deep Blue","--spots","-","--dots",reject="stored spot")

    def test_gray_image_and_screen_coverage_of_a_stored_spot(self):
        for modern in False,True:
            pdf=separated(modern,second=b"q 120 0 0 90 0 0 cm /Chip Do Q")
            self.validate(pdf)
            values=self.inks(pdf,[20,60,100],names=["Deep Blue"])
            self.assertEqual(values,[(255,127,0)])
            dots=self.inks(pdf,[20,60,100],names=["Deep Blue"],options=("--threshold","48000"))
            self.assertEqual(dots,[(255,255,0)])

    def test_preview_uses_nonlinear_alternate_or_supplied_physical_solid(self):
        for modern in False,True:
            pdf=separated(modern)
            proof=self.simulate(pdf)
            for x,expected in [(10,(0,255,255)),(30,(128,255,255)),(50,(255,0,0)),(70,(255,192,192)),(95,(255,255,255))]:
                self.color(proof,x,expected)
            self.assertFalse(self.info["Limitations"])
            self.color(self.simulate(pdf,"--spot-color","Deep Blue","0000ff"),50,(0,0,255))

    def test_devicen_component_is_selected_by_name(self):
        space=b"[/DeviceN [/Green /Deep#20Blue] /DeviceRGB 9 0 R]"
        for modern in False,True:
            data=separated(modern,[(7,SPACE,space)])
            self.validate(data)
            proof=self.simulate(data)
            self.assertEqual(self.info["Separations"][0]["Component"],1)
            self.color(proof,50,(0,255,0))
            self.color(proof,70,(128,255,128))
            self.color(proof,90,(255,255,255))

    def test_unavailable_alternate_and_incompatible_page_sizes_are_explicit(self):
        pdf=separated(edits=[(7,b"/ColorSpace "+SPACE,b"")])
        self.validate(pdf)
        image=self.simulate(pdf)
        self.color(image,50,(0,0,0))
        self.assertIn("no alternate",self.info["Limitations"][0])
        self.simulate(separated(edits=[(5,b"/Resources",b"/CropBox [0 0 95 90] /Resources")]),
                      fail="dimensions do not match")

    def test_order_membership_space_and_missing_separation_entries(self):
        for number,old,new,key in (
            (3,b"/SeparationInfo",b"/Other","group"),
            (3,b"/Pages 8 0 R",b"/Pages [5 0 R]","self"),
            (7,PAGES,b"[3 0 R 5 0 R]","group"),
            (7,PAGES,b"[5 0 R 7 0 R]","page"),
            (7,PAGES,b"[3 0 R << >> 5 0 R]","page"),
            (7,PAGES,b"[3 0 R 5 0 R 3 0 R]","duplicate"),
            (7,PAGES,b"[]","pages"),
            (3,b"/Cyan",b"123","colorant"),
            (7,SPACE,b"/DeviceGray","space"),
            (7,SPACE,b"[/DeviceRGB]","space"),
            (7,b"(Deep Blue)",b"/DeepBlue","match"),
            (7,SPACE,b"[/DeviceN [/Blue /Green] /DeviceRGB 9 0 R]","match")
        ):
            with self.subTest(key=key):
                self.validate(separated(edits=[(number,old,new)]),"separation."+key)
        self.validate(separated(edits=[(7,RED,b"<< /FunctionType 2 /Domain [0 1] /N 1 >>")]),
                      "color.tint.outputs")


    def test_multiple_ink_marks_detected_only_when_used(self):
        for modern in False,True:
            for paint in (b"0 1 0 0 k",b".3 0 0 .1 k",b"/Bad cs 1 scn"):
                defs=b"/ColorSpace << /Bad [/Separation /Magenta /DeviceRGB "+RED+b"] >> "
                edits=[(3,b"/XObject",defs+b"/XObject")]
                self.validate(separated(modern,edits,first=b"q "+paint+b" Q .9 0 0 0 k 0 0 40 40 re f",profile=True))
                self.validate(separated(modern,edits,first=paint+b" 0 0 40 40 re f",profile=True),"separation.paint")
                self.assertIn(1,[v["Page"] for v in self.report["Issues"] if v["Code"]=="separation.paint"])

    def test_incompatible_ink_in_actual_image_and_shading_samples(self):
        program=b"q 120 0 0 90 0 0 cm /Chip Do Q"
        for modern in False,True:
            for raw,bad in ((b"\xff\x00\x00\x00",False),(b"\xff\xff\x00\x00",True)):
                edits=[(10,b"/Width 3",b"/Width 1"),(10,b"/DeviceGray",b"/DeviceCMYK"),
                       (10,b"/Length 3",b"/Length 4"),(10,b"\x00\x80\xff",raw)]
                self.validate(separated(modern,edits,first=program,profile=True),*(["separation.paint"] if bad else []))
            shading=b"/Shading << /Grad << /ShadingType 2 /ColorSpace /DeviceCMYK /Coords [0 0 120 0] "+\
                    b"/Function << /FunctionType 2 /Domain [0 1] /N 1 /C0 [0 0 0 0] /C1 [1 0 0 .2] >> >> >> "
            self.validate(separated(modern,[(3,b"/XObject",shading+b"/XObject")],first=b"/Grad sh",profile=True),"separation.paint")
