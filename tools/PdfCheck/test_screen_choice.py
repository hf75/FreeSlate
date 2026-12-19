"""ISO 32000-1/-2 halftone choices and component validation."""
import unittest

import test_pdf as core
import test_halftones as screens
import test_plates as plates
import test_validation as checks


def sample(definition,modern,extra=None,drawing=b".25 g 0 0 60 90 re f .75 g 60 0 60 90 re f"):
    return plates.proof(b"/H gs " + drawing,b"/H << /HT " + definition + b" >>",objects=extra,modern=modern)


class TestScreenChoice(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate
    proof = screens.TestHalftones.proof
    plate = plates.TestPlateRendering.plate

    def test_pdf20_spot_preference_is_first_understood_name_in_document_order(self):
        for first,last in ((b"/LineX",b"/LineY"),(b"/LineY",b"/LineX")):
            fallback = screens.spot(b"[/Foreign 5 0 R "+last+b" /Other]")
            data = sample(fallback,True,{5:first})
            self.validate(data)
            chosen = self.proof(sample(screens.spot(first),True)).tobytes()
            self.assertEqual(self.proof(data).tobytes(),chosen)
            self.assertNotEqual(self.proof(sample(screens.spot(last),True)).tobytes(),chosen)
            self.assertEqual(self.plate(data,"Black","--dots").tobytes(),chosen)
            self.assertEqual(self.info["Screens"],1)
        self.validate(sample(screens.spot(b"[/LineX /LineY]"),False),"halftone.spot")
        self.validate(sample(screens.spot(b"[/LineY 1]"),True),"halftone.spot")
        self.validate(sample(screens.spot(b"[(LineX)]"),True),"halftone.spot")

    def test_unknown_pdf20_spot_uses_device_default_including_plate_threshold(self):
        expected = self.proof(sample(b"/Default",True)).tobytes()
        for request in (b"/Unfamiliar", b"[/Other /Unfamiliar]"):
            data = sample(screens.spot(request),True)
            self.validate(data)
            self.assertEqual(self.proof(data).tobytes(),expected)
            self.assertEqual(self.plate(data,"Black","--dots").tobytes(),expected)
            self.assertEqual(self.info["Screens"],0)
            custom = self.plate(data,"Black","--dots","--threshold","60000")
            self.assertEqual(custom.getextrema(),(0,0))
        self.validate(sample(screens.spot(b"/Unfamiliar"),False),"halftone.spot")

    def test_named_halftone_prefers_explicit_parameters_or_device_default(self):
        name = b"/HalftoneName (DeviceScreen)"
        for modern in (False,True):
            default = self.proof(sample(b"/Default",modern))
            named = sample(b"<< /Type /Halftone "+name+b" >>",modern)
            self.validate(named)
            self.assertEqual(self.proof(named).tobytes(),default.tobytes())
            secondary = sample(screens.spot(more=name),modern)
            self.validate(secondary)
            normal = self.proof(sample(screens.spot(),modern)).tobytes()
            self.assertNotEqual(normal,default.tobytes())
            self.assertEqual(self.proof(secondary).tobytes(),normal)
            self.validate(sample(b"<< /HalftoneName /Screen >>",modern),"halftone.dictionary")

    def test_type5_nonprimary_transfer_requirement_includes_all_component_types(self):
        entries = [(b"1 /Frequency 18 /Angle 0 /SpotFunction /Round",None),
                   (b"6 /Width 1 /Height 1",b"\xf0"),
                   (b"10 /Xsquare 1 /Ysquare 1",b"\xf0\x70"),
                   (b"16 /Width 1 /Height 1",b"\xf0\0")]
        definition = b"<< /HalftoneType 5 /Default 5 0 R /Violet 6 0 R >>"
        for modern in (False,True):
            for spec,raw in entries:
                def component(transfer):
                    keys = b"/HalftoneType "+spec+(b" /TransferFunction /Identity" if transfer else b"")
                    return b"<< "+keys+b" >>" if raw is None else core.stream(raw,keys)
                a,b = component(True),component(False)
                self.validate(sample(definition,modern,{5:a,6:a}))
                self.validate(sample(definition,modern,{5:a,6:b}),"halftone.spot.transfer")
                self.validate(sample(definition,modern,{5:b,6:a}),"halftone.default.transfer")
                self.validate(sample(definition.replace(b"/Violet",b"/Black"),modern,{5:b,6:b}))

    def test_typed_screen_shape_and_storage_are_checked_even_when_unused(self):
        for modern in (False,True):
            for kind,body in [(6,b"/Width 3 /Height 2"),(10,b"/Xsquare 2 /Ysquare 1"),
                              (16,b"/Width 2 /Height 1 /Width2 1 /Height2 3")]:
                keys = b"/HalftoneType %d " % kind+body
                n = {6:6,10:5,16:10}[kind]
                for delta in (-1,0,1):
                    data = sample(b"5 0 R",modern,{5:core.stream(bytes(n+delta),keys)},drawing=b"q Q")
                    self.validate(data,*(["halftone.length"] if delta else []))
                self.validate(sample(b"<< "+keys+b" >>",modern,drawing=b"q Q"),"halftone.storage")

    def test_partial_named_screen_still_checks_supplied_values(self):
        for modern in (False,True):
            for ht in (b"1 /Frequency -1",b"1 /Angle /Oblique",b"1 /AccurateScreens 1"):
                self.validate(sample(b"<< /HalftoneName (Office) /HalftoneType "+ht+b" >>",modern),"halftone.screen")
            for ht in (b"6 /Width -1",b"6 /Height 1.0",b"10 /Xsquare (2)",b"16 /Width2 3",
                       b"16 /Width2 3 /Height2 -1"):
                obj = core.stream(b"",b"/HalftoneName (Office) /HalftoneType "+ht)
                self.validate(sample(b"5 0 R",modern,{5:obj}),"halftone.dimensions")
            good = core.stream(b"",b"/HalftoneName (Letter) /HalftoneType 16 /Height 2")
            pdf = sample(b"5 0 R",modern,{5:good})
            self.validate(pdf)
            self.assertEqual(self.proof(pdf).tobytes(),self.proof(sample(b"/Default",modern)).tobytes())
