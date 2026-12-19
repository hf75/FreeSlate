"""Local and inherited graphics state in pattern cells (8.6.8 and 8.7.3.1)."""
import unittest
import test_pattern_transparency as tiles
import test_validation as checks
import test_content_validation as validation
import test_pdf as core
import test_plates as printing


def cell(settings=b"", uncoloured=False, use=True, modern=True, body=b"/Local gs"):
    resources=b"/ExtGState << /Local << "+settings+b" >> >>"
    stream=tiles.tile(body+b" 0 0 30 30 re f",resources,uncoloured)
    paint=b"/PC cs 1 0 0 /P scn "+tiles.AREA if uncoloured else tiles.PATTERN
    return tiles.pattern(paint if use else b"q Q",stream,tiles.STENCIL if uncoloured else b"",modern=modern)


class TestPatternDevice(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate

    def test_device_parameters_in_active_and_unused_cells_by_edition(self):
        for modern in (False,True):
            for use in (False,True):
                for settings,program in ((b"/LW 2",b".75 i"),(b"/FL 4 /SM .2",b"/Local gs"),
                                           (b"/OP false /op true /OPM 1",b"/Local gs"),
                                           (b"/BG2 /Default /UCR2 /Default",b"/Local gs")):
                    with self.subTest(modern=modern,use=use,settings=settings):
                        data=cell(settings,use=use,modern=modern,body=program)
                        if modern:
                            issue=self.validate(data,"content.pattern.device")["content.pattern.device"]
                            self.assertEqual((issue["Clause"],issue["ObjectNumber"]),("8.7.3.1",5))
                        else:
                            self.validate(data)
                            self.assertTrue(any(note["Code"]=="PatternDevice" and note["ObjectNumber"]==5
                                                for note in self.report["PortabilityAdvice"]))

    def test_device_restriction_excludes_page_settings_null_and_independent_entries(self):
        for modern in (False,True):
            for settings in (b"/OP null /TR null /SM null /SA true /ca .8",b"/LW 3 /RI /Saturation /BM /Multiply"):
                self.validate(cell(settings,modern=modern))
            template=tiles.tile(b"0 0 30 30 re f",b"/ExtGState << /S << /OP true >> >>")
            self.validate(printing.proof(b"1 i /PG gs "+tiles.PATTERN,b"/PG << /OP true >>",
                                         b"/Pattern << /P 5 0 R >>",{5:template},modern=modern))
        self.validate(cell(b"/HTO [3 5]"),"content.pattern.device")

    def test_uncoloured_transfer_is_ignored_while_opacity_still_applies(self):
        for modern in (False,True):
            data=cell(b"/TR "+printing.INVERT+b" /ca .5",True,modern=modern)
            issues=validation.TestContentValidation.report(self,data)
            want="content.pattern.device" if modern else "content.stencil.parameters"
            self.assertIn(want,[i["Code"] for i in issues])
            result=self.render(data)
            self.assertEqual(result[0],255)
            self.assertIn(result[1],(127,128))
            self.assertEqual(result[1],result[2])
