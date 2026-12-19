"""Static evidence for ISO 32000-1, 8.8.2. No program is executed."""
import unittest

import test_ps_resources as support
from test_ps_resources import sample


class TestPostScriptOperands(unittest.TestCase):
    setUp = support.TestPostScriptResources.setUp
    scan = support.TestPostScriptResources.scan

    def trace(self, body, *path, coverage="TextScanned", **options):
        direct = self.scan(sample(body, **options), *path, coverage=coverage)
        self.direct = direct
        return self.report["DerivedReferences"]

    def test_ps_derived_stack_operations_and_real_font_matrix(self):
        body = (b"/SecretOne dup findfont pop 24 selectfont "
                b"12 /SecretTrue exch selectfont "
                b"/SecretComposite [1 0 0 .5 0 0] selectfont "
                b"/SecretOne /SecretTrue 1 index findfont pop 2 copy pop findfont")
        hits = self.trace(body)
        self.assertEqual([x["Match"] for x in self.direct], ["IndirectOperand"] * 6)
        self.assertEqual([x["FontObjectNumber"] for x in hits], [7, 7, 8, 9, 7, 7])
        self.assertEqual(hits[3]["Match"], "OtherListedFont")
        for hit in hits:
            self.assertTrue(body[hit["Offset"]:].startswith(hit["Operator"].encode("ascii")))

    def test_ps_named_constants_and_literal_name_conversion(self):
        body = (b"/f (Secret\\117ne) cvn def f findfont pop "
                b"/f <53656372657454727565> def /f load findfont pop "
                b"/g /SecretConflict def g findfont pop "
                b"(A) cvn findfont pop /SecretTrue findfont")
        hits = self.trace(body)
        self.assertEqual([x["Match"] for x in hits], ["AllowedBaseFont", "AllowedBaseFont",
                         "AmbiguousBaseFont", "ResourceKeyOnly"])
        self.assertEqual([x["FontObjectNumber"] for x in hits], [7, 8, None, None])
        self.assertEqual(self.direct[-1]["FontObjectNumber"], 8)
        self.assertNotIn(self.direct[-1]["Offset"], [x["Offset"] for x in hits])
        hits = self.trace(body, "Outer", "Inner")
        self.assertEqual([x["Match"] for x in hits], ["NoListedBaseFont", "AllowedBaseFont",
                         "NoListedBaseFont", "ResourceKeyOnly"])

    def test_ps_derived_categories_and_procset_membership(self):
        body = (b"/cat /ProcSet def (Text) cvn cat findresource pop "
                b"/ImageI cat resourcestatus "
                b"(PDF) cvn where (ImageB) cvn load "
                b"/SecretTrue (Font) cvn findresource "
                b"(Secret) cvn where (Secret) cvn load "
                b"/Text (ColorSpace) cvn findresource")
        hits = self.trace(body)
        self.assertEqual([x["Category"] for x in hits], ["ProcSet"] * 4 + ["Font"])
        self.assertEqual([x["DeclaredProcedureSet"] for x in hits], [True, False, True, False, None])
        self.assertEqual(hits[-1]["FontObjectNumber"], 8)
        self.assertEqual(self.direct[-1]["Match"], "IndirectCategory")

    def test_ps_derived_candidates_stop_at_boundaries_and_opaque_input(self):
        body = (b"/f /SecretOne def { f findfont (SecretTrue) cvn findfont } f findfont "
                b"/g /SecretOne def unknown g findfont /SecretOne //unknown findfont "
                b"/SecretTrue [1 0 0 1] selectfont /SecretComposite [0 0 1 (1) 0 0] selectfont "
                b"/SecretOne cvn findfont /SecretTrue 4294967296 index findfont "
                b"currentfile /SecretComposite dup findfont")
        hits = self.trace(body, coverage="OpaqueInput")
        self.assertEqual([(x["FontObjectNumber"], x["ProcedureDepth"]) for x in hits], [(8, 1)])
        self.assertEqual(self.report["Coverage"], "OpaqueInput")
        self.assertEqual([x["Match"] for x in self.direct], ["IndirectOperand"] * 9)
        self.assertEqual(self.trace(b"/a /SecretOne def " + b"/b " * 129 + b"a findfont"), [])
        self.assertEqual(self.trace(b"/SecretOne exch findfont (SecretTrue) cvn exec findfont"), [])
        self.assertEqual(self.trace(b"/SecretOne dup currentfile findfont", coverage="OpaqueInput"), [])

    def test_ps_derived_resource_limits(self):
        hits = self.trace(b"(ImageB) cvn where " * 2049, coverage="InspectionLimit")
        self.assertEqual(len(hits), 2048)
        self.assertEqual(self.direct, [])
        # A long copy sequence cannot multiply the tracing work without limit.
        copies = b"/a 1 copy 2 copy 4 copy 8 copy 16 copy 32 copy 64 copy clear "
        self.assertEqual(self.trace(copies * 7200, coverage="InspectionLimit"), [])
        body = b"/a pop " * 125000 + b"/SecretTrue dup findfont"
        # The token ceiling applies independently of the stack budget.
        self.assertEqual(self.trace(body, coverage="InspectionLimit"), [])
