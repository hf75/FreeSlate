"""11.6.3. File conformance and selection of readable blend preferences."""
import unittest

import test_pdf as core
import test_linked_editions as linked
import test_validation as checks
from test_path_semantics import state

PAINT=b"1 0 1 rg 0 0 120 90 re f /G gs 0 1 1 rg 0 0 120 90 re f"


class TestBlendPreferences(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate
    audit=linked.TestLinkedEditions.audit
    deprecated=linked.TestLinkedEditions.deprecated

    def test_blend_list_retirement_does_not_retire_scalar_modes(self):
        for modern in (False,True):
            for expression in (b"/Multiply",b"[/Multiply /Normal]",b"[]",b"5 0 R"):
                nested=expression==b"5 0 R"
                objects={5:b"[/Multiply 6 0 R /Compatible]",6:b"/Compatible"} if nested else {}
                data=state(b"/BM "+expression,PAINT,modern,objects)
                self.audit(data)
                self.assertEqual(self.report["Outcome"],"NoViolationsDetected")
                found=self.deprecated()
                key=("GraphicsStateParameter","BM",None)
                self.assertEqual(key in found,modern and expression!=b"/Multiply")
                if key in found:
                    self.assertEqual(found[key]["Since"],"2.0")
                    self.assertEqual(found[key]["Occurrences"],1)
                old=("GraphicsStateParameter","BM","Compatible")
                self.assertEqual(old in found,nested)
                if nested:
                    self.assertEqual(found[old]["Since"],"1.4")
                    self.assertEqual(found[old]["Occurrences"],2)

    def test_novel_modes_do_not_block_reader_fallback(self):
        for modern in (False,True):
            for expr,want in [(b"/NewMode",(0,255,255)),(b"[/NewMode /Multiply /Normal]",(0,0,255)),
                              (b"[/NewMode /Other]",(0,255,255)),(b"[/Screen /Other]",(255,255,255))]:
                data=state(b"/BM "+expr,PAINT,modern)
                self.assertEqual(self.render(data),want)
                result=self.validate(data,"graphics.blend.name")
                self.assertEqual(result["graphics.blend.name"]["Clause"],"11.6.3")
