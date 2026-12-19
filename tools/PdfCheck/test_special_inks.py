"""Special colourants and operand substitution in 8.6.6.4 and 8.6.6.5."""
import unittest
import test_pdf as core
import test_plates as printing
import test_validation as checks


class TestSpecialInks(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    plate=printing.TestPlateRendering.plate
    inks=printing.TestPlateRendering.inks
    validate=checks.TestValidation.validate

    def test_all_and_none_complement_or_discard_without_using_alternate(self):
        # The alternate is always black, even where paper should show.
        channels=(b"/ColorSpace << /A [/Separation /All /DeviceGray "+printing.ZERO+
                  b"] /N [/Separation /None /DeviceGray "+printing.ZERO+
                  b"] /D [/DeviceN [/None /None] /DeviceGray 5 0 R] >>")
        tint=core.stream(b"{ pop pop 0 }",b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1]")
        body=(b"/A cs 0 0 30 90 re f .2 scn 30 0 90 90 re f /N cs 60 0 30 90 re f "
              b"/D cs .9 .3 scn 90 0 30 90 re f")
        for modern in (False,True):
            data=printing.proof(body,extra=channels,objects={5:tint},modern=modern)
            self.validate(data)
            self.render(data)
            xs=(15,45,75,105)
            self.assertEqual([self.rgb.getpixel((x,45)) for x in xs],[(0,)*3]+[(204,)*3]*3)
            self.assertEqual(self.inks(data,xs,names=(*printing.PROCESS,"Gold")),[(255,51,51,51)]*5)

    def test_none_is_an_input_only_during_collective_fallback(self):
        channels=b"/ColorSpace << /D [/DeviceN [/None /Gold /None] /DeviceGray 5 0 R] >>"
        tint=core.stream(b"{ pop pop }",b"/FunctionType 4 /Domain [0 1 0 1 0 1] /Range [0 1]")
        body=b"/D cs .2 .6 .8 scn 0 0 60 90 re f .8 .6 .2 scn 60 0 60 90 re f"
        for modern in (False,True):
            data=printing.proof(body,extra=channels,objects={5:tint},modern=modern)
            self.validate(data)
            self.render(data)
            self.assertEqual([self.rgb.getpixel((x,45)) for x in (20,100)],[(51,)*3,(204,)*3])
            self.assertEqual(self.inks(data,[20,100],names=["Black","Gold"]),[(0,0),(153,153)])
            self.assertEqual(self.inks(data,[20,100],names=["Black","Gold"],options=("--spots","")),
                             [(204,51),(0,0)])

    def test_special_names_do_not_excuse_missing_transform(self):
        for modern in (False,True):
            for name in (b"/All",b"/None"):
                for entry in (b"null",b"<< /FunctionType 2 /Domain [0 1 0 1] /N 1 >>"):
                    channels=b"/ColorSpace << /A [/Separation "+name+b" /DeviceGray "+entry+b"] >>"
                    self.validate(printing.proof(b"",extra=channels,modern=modern),"color.tint.inputs")
