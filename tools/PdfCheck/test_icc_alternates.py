"""ICCBased fallback is component substitution, including null entries (8.6.5.5)."""
import unittest

import test_pdf as core
import test_icc as icc
import test_plates as printing
import test_validation as checks


class TestProfileAlternates(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    plate=printing.TestPlateRendering.plate
    inks=printing.TestPlateRendering.inks
    validate=checks.TestValidation.validate

    def colour(self, components, program, entries, modern, profile=b"unknown", sample=None, obj=b"null"):
        resources=b"/ColorSpace << /C [/ICCBased 5 0 R] >>"
        objects={5:core.stream(profile,b"/N %d " % components + entries),6:obj}
        if sample is not None:
            resources+=b" /XObject << /Tile 7 0 R >>"
            objects[7]=core.stream(sample,b"/Type /XObject /Subtype /Image /ColorSpace [/ICCBased 5 0 R]"
                                     b" /BitsPerComponent 8 /Width 1 /Height 1")
        return printing.proof(program,extra=resources,objects=objects,modern=modern)

    def test_icc_null_alternate_uses_declared_component_count(self):
        for modern in (False,True):
            for values,sample,colour in (
                (b".2",b"\x33",(51,51,51)),
                (b"0 1 0",b"\x00\xff\x00",(0,255,0)),
                (b"0 1 0 0",b"\x00\xff\x00\x00",(255,0,255)),
            ):
                for program,raw in ((icc.swatch(values),None),(icc.TILE,sample)):
                    data=self.colour(len(sample),program,b"/Alternate 6 0 R",modern,sample=raw)
                    self.assertEqual(self.render(data),colour)
                    self.assertFalse(any("Unknown color space" in w for w in self.info["Warnings"]))

    def test_icc_fallback_clips_before_named_ink_and_prints_that_plate(self):
        # The alternate sees one unit of ink, neither the original two nor a
        # rescaled fraction. Its own tint transform is for preview only.
        alt=(b"[/Separation /Azure /DeviceGray << /FunctionType 2 /Domain [0 2]"
             b" /C0 [0] /C1 [.5] /N 1 >>]")
        for modern in (False,True):
            for program,raw in ((icc.swatch(b"3"),None),(icc.TILE,b"\xff")):
                data=self.colour(1,program,b"/Range [0 2] /Alternate 6 0 R",modern,sample=raw,obj=alt)
                self.assertIn(self.render(data),((127,)*3,(128,)*3))
                self.assertEqual(self.inks(data,[60],names=["Azure"]),[(255,)])

    def test_icc_metadata_entry_is_a_stream_or_absent(self):
        for modern in (False,True):
            for obj in (b"null",b"<< /Type /Metadata /Subtype /XML >>",b"(metadata)"):
                data=self.colour(3,icc.swatch(b"1 0 0"),b"/Metadata 6 0 R",modern,icc.swapped_rgb(),obj=obj)
                if obj==b"null":
                    self.validate(data)
                else:
                    found=self.validate(data,"color.icc.metadata")
                    self.assertEqual(found["color.icc.metadata"]["ObjectNumber"],5)
