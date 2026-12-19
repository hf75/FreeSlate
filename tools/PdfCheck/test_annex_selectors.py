"""Annex E. Typed extension selectors and private dictionary boundaries."""
import unittest

import test_pdf as core
import test_output_intents as outputs
from test_editions import example
import test_version_compatibility as versions


class TestTypedDeveloperNames(unittest.TestCase):
    setUp = core.TestImport.setUp
    audit = versions.TestVersions.audit

    def selectors(self,source):
        names = self.audit(source)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertFalse(self.report["Recovered"])
        return {(r["Role"],r["Position"],r["Prefix"]): (r["Class"],r["Occurrences"]) for r in names}

    def test_selectors_in_structure_types_and_attributes(self):
        for version in (b"1.7",b"2.0"):
            source = example(version,b"/StructTreeRoot 5 0 R /XXData << /S /pdfa_Private /FS /XXInside >>",
                extra={5:b"<< /Type /StructTreeRoot /K [6 0 R 7 0 R] /RoleMap << /pdfa_Heading /H1 >> >>",
                       6:b"<< /Type /StructElem /S /pdfa_Heading /P 5 0 R /A << /O /XXAttached /S /XXIgnored >> >>",
                       7:b"<< /Type /StructElem /S /pdfa_Heading /P 5 0 R >>"})
            self.assertEqual(self.selectors(source), {
                ("Catalog","Key","XX"):("Third",1),
                ("StructElem","S","pdfa"):("Second",2),
                ("StructureAttributesDict","O","XX"):("Third",1)})

    def test_selectors_in_file_specs_and_signature_seeds(self):
        for version in (b"1.7",b"2.0"):
            source = example(version,b"/AcroForm << /Fields [5 0 R] >> /OpenAction 6 0 R",
                extra={5:b"<< /FT /Sig /T (Signing) /SV << /Filter /pdfa_Handler "
                         b"/SubFilter [/pdfa_First /XXSecond /pdfa_Third /adbe.pkcs7.detached] >> >>",
                       6:b"<< /S /GoToR /D [0 /Fit] /F << /Type /Filespec /FS /XXDevice /F (unused.pdf) >> >>"})
            self.assertEqual(self.selectors(source), {
                ("FileSpecification","FS","XX"):("Third",1),
                ("SigFieldSeedValue","Filter","pdfa"):("Second",1),
                ("SigFieldSeedValue","SubFilter","pdfa"):("Second",2),
                ("SigFieldSeedValue","SubFilter","XX"):("Third",1)})

    def test_output_intents_exempt_standard_names(self):
        for modern in (False,True):
            source = outputs.example(b" ".join(outputs.entry().replace(b"GTS_PDFX",name) for name in (
                b"GTS_PDFX",b"GTS_PDFA1",b"ISO_PDFE1",b"XXHome",b"pdfa_Device",
                b"pdfa#3aDevice",b"ISO_Future",b"ab:cType")),modern=modern)
            expected = {("OutputIntents","S","XX"):("Third",1),
                        ("OutputIntents","S","pdfa"):("Second",2 if modern else 1)}
            if modern:
                expected.update({("OutputIntents","S","ISO_"):("Second",1),
                                 ("OutputIntents","S","ab:c"):("Second",1)})
            self.assertEqual(self.selectors(source),expected)
