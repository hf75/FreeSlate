"""Transfer function range and selection in clauses 10.4 and 10.5."""
import unittest

import test_pdf as core
import test_validation as diag
import test_plates as plate
from test_path_semantics import state


CURVE=b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [-.25] /C1 [1.25] >>"
CLIPPED=CURVE.replace(b" >>",b" /Range [0 1] >>")


class TestDeviceTransfer(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=diag.TestValidation.validate

    def test_graphics_state_and_halftone_transfer_ranges(self):
        for modern in False,True:
            for entry in (b"/TR 5 0 R",b"/TR2 [/Identity /Identity /Identity 5 0 R]",b"/HT 6 0 R"):
                for curve in (CURVE,CLIPPED,plate.INVERT):
                    extra={5:curve,6:plate.screen(b"\x90",1,b"/TransferFunction 5 0 R")}
                    if entry!=b"/HT 6 0 R":
                        del extra[6]
                    errors=self.validate(state(entry,b"q Q",modern,extra),*(("transfer.output",) if curve==CURVE else ()))
                    if errors:
                        self.assertEqual(errors["transfer.output"]["Clause"],"10.5" if modern else "10.4")
                        self.assertEqual(errors["transfer.output"]["ObjectNumber"],5)
                    advice=[note for note in self.report["PortabilityAdvice"] if note["Code"]=="DeviceTransfer"]
                    self.assertEqual(len(advice),1)
            self.validate(state(b"/TR /Identity /TR2 /Default",b"q Q",modern))
            self.assertNotIn("DeviceTransfer",{n["Code"] for n in self.report["PortabilityAdvice"]})

    def test_interior_sample_and_declared_range_are_evaluated(self):
        # Both endpoints lie in the interval. Abrupt branch occurs
        # only at 1/2, in between the two middle byte input values.
        for modern in False,True:
            for body,err in ((b"{ dup .5 eq { pop 1.1 } if }",True),(b"{ dup .5 eq { pop .9 } if }",False)):
                fn=core.stream(body,b"/FunctionType 4 /Domain [0 1] /Range [-1 2]")
                self.validate(state(b"/TR2 5 0 R",b"/G gs",modern,{5:fn}),*(("transfer.output",) if err else ()))

    def test_transfer_range_does_not_apply_to_undercolor_removal(self):
        for modern in False,True:
            self.validate(state(b"/UCR 5 0 R /BG 5 0 R",b"q Q",modern,{5:CURVE}))
            self.assertNotIn("DeviceTransfer",{n["Code"] for n in self.report["PortabilityAdvice"]})
            self.validate(state(b"/UCR 5 0 R /TR2 5 0 R",b"q Q",modern,{5:CURVE}),"transfer.output")


if __name__=="__main__":
    unittest.main()
