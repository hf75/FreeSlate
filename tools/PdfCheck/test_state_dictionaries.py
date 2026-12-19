"""ISO 32000-1 Table 58 and ISO 32000-2 Table 57 graphics state dictionaries."""
import unittest

import test_pdf as core
import test_validation as checks
import test_plates as printing
from test_path_semantics import state


class TestStateDictionaries(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate
    plate=printing.TestPlateRendering.plate
    inks=printing.TestPlateRendering.inks

    def test_numeric_phase_distinguishes_dictionary_from_operator(self):
        for modern in (False,True):
            self.validate(checks.base(b"[2 4] .5 d [4] 1.0 d",v20=modern))
            self.validate(state(b"/D [[4] 1]",modern=modern))
            for phase in (b"1.0",b"-.5",b"5 0 R"):
                data=state(b"/D [[2 4] "+phase+b"]",b"q Q",modern,{5:b".125"})
                errors=self.validate(data,*(() if modern else ("graphics.dash.integer",)))
                if not modern:
                    self.assertEqual(errors["graphics.dash.integer"]["Clause"],"8.4.5")

    def test_device_width_advice_distinguishes_zero_from_thin(self):
        for modern in (False,True):
            for entries,body,want in [(b"/LW 0",b"q Q",True),(b"/LW .0001",b"0 w 0.0 w",True),
                                      (b"/LW .0001",b".00001 w",False)]:
                self.validate(state(entries,body,modern))
                entries=[x["Clause"] for x in self.report["PortabilityAdvice"] if x["Code"]=="DeviceHairline"]
                self.assertEqual(entries,["8.4.3.2"] if want else [])

    def test_unused_black_point_modes_and_halftone_origin(self):
        for mode in (b"/ON",b"/OFF",b"/Default"):
            self.validate(state(b"/UseBlackPtComp "+mode+b" /HTO [3.75 -1]",b"q Q",True))
        for mode in (b"true",b"/On",b"(ON)"):
            errors=self.validate(state(b"/UseBlackPtComp "+mode+b" /HTO [3]",b"q Q",True),
                                 "color.bpc","graphics.origin")
            self.assertEqual(errors["color.bpc"]["Clause"],"8.6.5.9")

    def test_cumulative_extgstate_preserves_unmentioned_entries_and_restores(self):
        states=(b"/Base << /LW 12 /CA .5 >> /Cap << /LC 2 >> "
                b"/Narrow << /LW 2 /CA 1 >> /Dash << /D [[8 10] 3] >>")
        body=(b"/Base gs /Cap gs q /Narrow gs 20 60 m 80 60 l S Q "
              b"20 40 m 80 40 l S /Dash gs 20 18 m 100 18 l S")
        for modern in (False,True):
            data=printing.proof(body,states,modern=modern)
            self.validate(data)
            self.render(data)
            for x,y,want in [(19,60,0),(18,60,255),(40,62,255),(14,40,127),(13,40,255),
                             (40,35,127),(40,46,255),(14,18,127),(31,18,127),(45,18,127)]:
                self.assertAlmostEqual(self.rgb.getpixel((x,89-y))[0],want,delta=1,msg=(x,y))

    def test_overprint_pair_respects_individual_override_and_null(self):
        states=(b"/Both << /OP true /OPM 1 >> /OnlyStroke << /op false /OP true >> "
                b"/OnlyFill << /OP false /op true >> /Keep << /OPM 5 0 R >>")
        body=(b"1 0 0 0 k 0 0 120 90 re f 0 1 0 0 k 0 1 0 0 K 10 w /Both gs /Keep gs "
              b"0 0 40 40 re f 0 65 m 40 65 l S /OnlyStroke gs "
              b"40 0 40 40 re f 40 65 m 80 65 l S /OnlyFill gs 80 0 40 40 re f 80 65 m 120 65 l S")
        for modern in (False,True):
            data=printing.proof(body,states,objects={5:b"null"},modern=modern)
            image=self.plate(data,"Cyan")
            self.assertEqual([255-image.getpixel((x,y)) for y in (70,25) for x in (20,60,100)],
                             [255,0,255,255,255,0])

    def test_device_function_precedence_after_resolving_null(self):
        base=b" /BG "+printing.ZERO+b" /UCR "+printing.ZERO
        states=(b"/Missing <<"+base+b" /BG2 5 0 R /UCR2 5 0 R >> "
                b"/Back << /BG2 /Default /UCR2 /Default "+base+b" >> "
                b"/Curve << /TR "+printing.INVERT+b" /TR2 5 0 R >> "
                b"/Plain << /TR2 /Identity /TR "+printing.INVERT+b" >>")
        body=(b".8 .4 .2 rg /Missing gs 0 0 30 90 re f /Back gs 30 0 30 90 re f "
              b".25 .25 .25 .25 k /Curve gs 60 0 30 90 re f /Plain gs 90 0 30 90 re f")
        for modern in (False,True):
            data=printing.proof(body,states,objects={5:b"null"},modern=modern)
            self.assertEqual(self.inks(data,[15,45,75,105],names=("Cyan","Black")),
                             [(51,0,191,64),(0,51,191,64)])

    def test_blend_preference_skips_unknown_names_and_stops_at_first_match(self):
        for modern in (False,True):
            for candidates,want in [(b"/NewMode /Multiply /Normal",(0,255,0)),
                                    (b"/Normal /Multiply",(0,255,255)),
                                    (b"/NewMode /Screen /Multiply",(255,255,255)),
                                    (b"/NewMode /NewStyle",(0,255,255)),
                                    (b"/Compatible /Multiply",(0,255,255))]:
                body=b"1 1 0 rg 0 0 120 90 re f /G gs 0 1 1 rg 0 0 120 90 re f"
                self.assertEqual(self.render(state(b"/BM [ "+candidates+b" ]",body,modern)),want)
