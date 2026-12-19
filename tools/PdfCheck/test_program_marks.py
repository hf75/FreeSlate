"""Procedure sets and marked clipping sequences in ISO 32000 chapter 14."""
import json
import subprocess
import unittest

import test_pdf as core
import test_validation as checks
import test_document as doc
from test_associated import version2

CLIP = b" 0 0 60 60 re W n "
FILL = b" 0 0 20 20 re f "
FORM = b"/Type /XObject /Subtype /Form /BBox [0 0 20 20] /Resources "


def sample(body,resources=b"",extras=None,modern=False):
    items = {3:doc.page(b"/Resources << "+resources+b" >>"),**(extras or {})}
    return version2(items,body) if modern else core.pdf(body,items)


class TestProgramMarks(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def trace(self,data):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK,"marked-content",self.source,"1"],capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertEqual(self.source.read_bytes(),data)
        return json.loads(proc.stdout)

    def test_procedure_set_names_and_unaffected_rendering(self):
        for modern in (False,True):
            self.validate(sample(core.RED,b"/ProcSet [/PDF /Text /ImageB /ImageC /ImageI]",modern=modern))
            self.validate(sample(core.RED,b"/ProcSet 5 0 R",{5:b"[6 0 R]",6:b"/PDF"},modern=modern))
            for invalid in [b"[/Image]",b"[/PDF (Text)]",b"[null]",b"/PDF"]:
                with self.subTest(value=invalid,modern=modern):
                    data = sample(core.RED,b"/ProcSet "+invalid,modern=modern)
                    self.validate(data,"resource.procSet")
                    self.assertEqual(self.render(data),(255,0,0))

    def test_procedure_set_checks_only_linked_resources(self):
        form = core.stream(b"",FORM+b"<< /ProcSet [/PrivateOperator] >>")
        for modern in (False,True):
            self.validate(sample(b"",b"/XObject << /F 5 0 R >>",{5:form},modern),"resource.procSet")
            self.validate(sample(b"",b"/Private << /ProcSet [/Other] >>",modern=modern))

    def test_marked_properties_allow_indirect_values_only_via_resources(self):
        for modern in (False,True):
            for op in (b"DP",b"BDC EMC"):
                self.validate(sample(b"/P /M "+op,b"/Properties << /M 5 0 R >>",
                                     {5:b"<< /User [6 0 R] >>",6:b"(text)"},modern))
                self.validate(sample(b"/P << /User [1 (5 0 R)] >> "+op,modern=modern))
                for operand in (b"5 0 R",b"[<< /K [5 0 R] >>]"):
                    self.validate(sample(b"/P << /User "+operand+b" >> "+op,extras={5:b"(text)"},
                                         modern=modern),"content.indirect")

    def test_clipping_sequence_state_rule_only_applies_in_17(self):
        for clip in (CLIP,CLIP.replace(b"W",b"W*")):
            program = b"/Parent BMC q /Inner BMC "+clip+b" EMC Q EMC"
            self.validate(sample(program),"content.marked.clipState")
            self.validate(sample(program,modern=True))
            self.validate(sample(b"q /Clip BMC "+clip+b" EMC Q"))
            self.validate(sample(b"/Mixed BMC q "+clip+b" Q "+FILL+b" EMC"))
        mixed = b"/Outer BMC /Inner BMC q "+CLIP+b" Q EMC "+FILL+b" EMC"
        self.validate(sample(mixed),"content.marked.clipState")

    def test_marked_clipping_membership_in_nested_sequences(self):
        program = (b"/Page BMC /Path << /K /V >> BDC "+CLIP+b" /Point MP /Empty BMC EMC "
                   b"/Invisible BMC 1 1 m n EMC EMC /Paint BMC "+FILL+b" EMC EMC")
        for modern in (False,True):
            items = self.trace(sample(program,modern=modern))
            self.assertEqual([x["Tag"] for x in items],["Page","Path","Point","Empty","Invisible","Paint"])
            parent,child,point,empty,hidden,paint = items
            self.assertIsNone(parent["MemberOfParent"])
            self.assertEqual((parent["Visible"],parent["Invisible"],parent["Clips"]),(1,1,1))
            self.assertEqual(child["ClippingSequence"],not modern)
            self.assertEqual(child["MemberOfParent"],modern)
            self.assertEqual(parent["IncludedClips"],int(modern))
            self.assertTrue(point["Point"] and empty["Empty"] and not hidden["Empty"])
            self.assertEqual(hidden["Invisible"],1)
            for inner in (point,empty,hidden):
                self.assertTrue(inner["MemberOfParent"])
                self.assertEqual(inner["ParentIndex"],child["Start"]["OperatorIndex"])
            self.assertTrue(paint["MemberOfParent"])

    def test_marked_clipping_nested_empty_and_text_modes(self):
        text = (b"/Root BMC /First BMC "+CLIP+b" /Leaf /M DP EMC "
                b"BT 3 Tr /Hidden BMC (a) Tj EMC 7 Tr /Text BMC [(b) 12 (c)] TJ EMC ET EMC")
        root,path,point,hidden,text = self.trace(sample(text,b"/Properties << /M << >> >>"))
        self.assertEqual((root["Clips"],root["IncludedClips"],root["Invisible"],root["Visible"]),(2,2,1,0))
        self.assertTrue(root["ClippingSequence"] and path["ClippingSequence"] and text["ClippingSequence"])
        self.assertTrue(all(x["MemberOfParent"] for x in (path,point,hidden,text)))
        self.assertEqual(hidden["Invisible"],1)
        self.assertEqual(text["Clips"],1)

    def test_marked_clipping_modes_are_local_to_each_form_call(self):
        form = core.stream(b"/Form BMC BT (x) Tj ET EMC",FORM+b"<< >>")
        data = sample(b"/Caller BMC q 7 Tr /F Do Q /F Do EMC",b"/XObject << /F 5 0 R >>",{5:form})
        caller,a,b = self.trace(data)
        self.assertEqual(caller["Visible"],2)
        self.assertTrue(a["ClippingSequence"])
        self.assertEqual(b["Visible"],1)
        self.assertIsNone(a["ParentIndex"])
        self.assertNotEqual(a["Program"]["Instance"],b["Program"]["Instance"])
        self.assertEqual(a["Program"]["ObjectNumber"],5)
