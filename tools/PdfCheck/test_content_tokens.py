"""Content stream boundaries, reserved syntax and operator versions."""
import json
import unittest

import test_pdf as core
import test_document as doc
from test_editions import example


def split(*chunks,version=b"1.7"):
    content=b"/Contents ["+b" ".join(b"%d 0 R"%(i+4) for i in range(len(chunks)))+b"]"
    return example(version,extra={3:doc.page(b"/Resources << >>").replace(b"/Contents 4 0 R",content),
                                  **{4+i:core.stream(v) for i,v in enumerate(chunks)}})


class TestContentTokens(unittest.TestCase):
    setUp=core.TestImport.setUp

    def audit(self, source):
        self.source.write_bytes(source)
        proc=core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode,(0,1,3),proc.stderr)
        self.report=json.loads(proc.stdout)
        self.assertEqual(self.source.read_bytes(),source)
        return {(e["Page"],e["ObjectNumber"],e["Code"]) for e in self.report["Issues"]}

    def test_string_lexical_boundary_inside_composite_operands(self):
        for version in (b"1.7",b"2.0"):
            for first,last in [(b"(abc",b"def)"),(b"<4142",b"4344>"),
                               (b"(a\\",b"b)"),(b"(a(b",b")c)")]:
                data=split(b"q",b"/Span << /ActualText "+first,last+b" >> BDC EMC Q",version=version)
                self.assertIn((1,5,"content.array.token"),self.audit(data))
            for items in [(b"/Span <<",b"/ActualText",b"(ok)",b">> BDC",b"EMC"),
                          (b"[1",b"2]",b"0 d"),(b"1 0",b"0 rg",b"%trailing",b"q",b"Q")]:
                self.assertFalse(self.audit(split(*items,version=version)),items)
                self.assertEqual(self.report["ContentPrograms"][0]["DistinctStreams"],len(items))

    def test_inline_payload_boundaries_and_delimiters(self):
        for version in (b"1.7",b"2.0"):
            d=b"/W 3 /H 1 /BPC 8 /CS /G " + (b"/L 3 " if version==b"2.0" else b"") + b"ID "
            self.assertIn((1,4,"content.array.token"),self.audit(split(b"BI "+d+b"x",b"y EI",version=version)))
            self.assertFalse(self.audit(split(b"BI",d+b"x y",b"EI",version=version)))
            self.assertEqual(self.report["ContentOperators"],{"BI":1,"ID":1,"EI":1})
            if version==b"2.0":
                missing=split(b"BI",d.replace(b"/L 3 ",b"")+b"x y",b"EI",version=version)
                self.assertIn((1,4,"content.inline.missingLength"),self.audit(missing))

    def test_indirect_objects_in_compatibility_section(self):
        for version in (b"1.7",b"2.0"):
            for item in (b"5 0 R",b"3 0 obj 2 endobj",b"stream endstream"):
                self.assertIn((1,4,"content.indirect"),self.audit(example(version,content=b"BX "+item+b" EX")))
            source=example(version,content=b"BX (1 0 R) /literal 1.5 0 FutureOp EX")
            self.assertFalse(self.audit(source))
            self.assertNotIn("FutureOp",self.report["ContentOperators"])

    def test_operator_versions_inside_and_outside_compatibility(self):
        cases=[(b"1.0",b"1.1",b"/DeviceRGB CS /DeviceRGB cs 1 1 1 SC 0 0 0 sc BX EX"),
               (b"1.1",b"1.2",b"/A BMC EMC /A << >> BDC EMC /A MP /A << >> DP 0 SCN 0 scn"),
               (b"1.1",b"1.2",b"/G gs"),(b"1.2",b"1.3",b"/Shade sh")]
        for old,new,ops in cases:
            self.assertIn((1,4,"content.operator.version"),self.audit(example(old,content=ops)))
            self.assertNotIn((1,4,"content.operator.version"),self.audit(example(new,content=ops)))
            if old != b"1.0":
                self.assertNotIn((1,4,"content.operator.version"),self.audit(example(old,content=b"BX "+ops+b" EX")))
                self.assertNotIn((1,4,"content.operator.version"),self.audit(example(old,b"/Version /1.7",content=ops)))

    def test_obsolete_fill_advisory_and_source_location(self):
        for version in (b"1.7",b"2.0"):
            data=split(b"q",b"0 0 10 10 re F",b"0 0 20 20 re F Q",version=version)
            self.assertFalse(self.audit(data))
            self.assertEqual(self.report["ContentOperators"],{"q":1,"re":2,"F":2,"Q":1})
            expected=[dict(Role="ContentOperator",Key="F",Value=None,Since="2.0",
                           FirstObject=5,FirstPage=1,Occurrences=2)]
            self.assertEqual(self.report["DeprecatedFeatures"],expected if version==b"2.0" else [])
