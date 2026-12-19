"""ISO 32000, 14.6.1 and 14.6.2. EC3 issues 302, 334 and 335."""
import unittest
import test_pdf as core
import test_document as doc
import test_validation as diag
import test_program_marks as marks
import test_tagged_reading as tagged


class TestMarkedTags(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    trace = marks.TestProgramMarks.trace

    def advice(self,data):
        self.validate(data)
        return {r["Code"] for r in self.report["PortabilityAdvice"]}

    def test_reserved_and_structure_defined_tags(self):
        for v20 in (False,True):
            source=marks.sample(b"/Artifact BMC EMC /OC MP /ReversedChars MP /Span MP /Tx MP /P MP",modern=v20)
            self.assertNotIn("MarkedTagName",self.advice(source))
            source=tagged.simple(b"/Revision << /MCID 0 >> BDC 1 1 2 2 re f EMC",
                                  role=b"Revision",root=b"/RoleMap << /Revision /P >>",modern=v20)
            self.assertNotIn("MarkedTagName",self.advice(source))
            self.assertIn("MarkedTagName",self.advice(marks.sample(b"/Unlisted BMC EMC",modern=v20)))
        for tag in (b"AF",b"ABCD_X",b"H123",b"Aside",b"DocumentFragment"):
            with self.subTest(tag=tag):
                self.assertNotIn("MarkedTagName",self.advice(marks.sample(b"/"+tag+b" MP",modern=True)))
        self.assertIn("MarkedTagName",self.advice(marks.sample(b"/TagSuspect MP",modern=True)))

    def test_property_type_changes_are_advisory(self):
        for v20 in (False,True):
            body=b"/ABCD_A << /Item 1 >> DP /ABCD_A /List BDC EMC /ABCD_B << /Item (x) >> DP"
            for value,changed in ((b"2.4",False),(b"null",False),(b"(text)",True),(b"[2.4]",True)):
                data=marks.sample(body,b"/Properties << /List << /Item 5 0 R >> >>",{5:value},v20)
                self.assertEqual("MarkedPropertyTypes" in self.advice(data),changed)
                self.assertEqual([x["Point"] for x in self.trace(data)],[True,False,True])

    def test_marked_scopes_cross_stream_boundaries_only_within_page(self):
        for v20 in (False,True):
            first=b"/Span BMC BT /P BMC /P MP"
            second=b" EMC ET EMC"
            same=diag.base(first,{3:b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents [4 0 R 5 0 R] >>",
                                  5:core.stream(second)},v20)
            self.validate(same)
            outer,inner,point=self.trace(same)
            self.assertEqual([r["Tag"] for r in (outer,inner,point)],["Span","P","P"])
            self.assertIsNotNone(outer["End"])
            self.assertIsNotNone(inner["End"])
            self.assertIsNone(point["End"])
            split=diag.base(first,{2:b"<< /Type /Pages /Count 2 /MediaBox [0 0 120 90] /Kids [3 0 R 6 0 R] >>",
                                  5:core.stream(second),
                                  6:b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 5 0 R >>"},v20)
            self.validate(split,"content.marked.open","content.marked.end")
            self.validate(marks.sample(b"0 0 m /Span MP 10 5 l S",modern=v20),"content.path.interrupted")
            self.validate(marks.sample(b"BT /Span BMC ET EMC",modern=v20),"content.nesting")
            for left,right in ((b"q",b"Q"),(b"BX",b"EX")):
                crossed=marks.sample(left+b" /Span BMC "+right+b" EMC",modern=v20)
                self.validate(crossed,*(["content.nesting"] if v20 else []))
