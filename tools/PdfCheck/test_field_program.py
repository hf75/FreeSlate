"""Default appearance strings share the content grammar without painting."""
import unittest
import json

from test_form_validation import FONT, form
import test_pdf as core


class TestFieldProgram(unittest.TestCase):
    setUp = core.TestImport.setUp

    def inspect(self, data, *expected):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode, (0, 1, 3), proc.stderr)
        report = json.loads(proc.stdout)
        self.assertFalse(report["Recovered"], report)
        errors = {i["Code"][5:] for i in report["Issues"] if i["Code"].startswith("form.")}
        self.assertEqual(errors, set(expected), report["Issues"])
        if expected:
            self.assertEqual(proc.returncode, 1)
        self.assertNotIn(b"hidden-sequence", proc.stdout)
        self.assertEqual(self.source.read_bytes(), data)

    def program(self, code, modern):
        return form(b"/FT /Tx /DA <" + code.hex().encode() + b">", defaults=FONT[:-3] +
                    b" /ExtGState << /Ink << /CA .3 >> /TK << /TK true >> >> "
                    b"/ColorSpace << /Paint [/Pattern /DeviceRGB] /Lab [/Lab << /WhitePoint [.95 1 1.09] >>] >> "
                    b"/Pattern << /Brush << /PatternType 1 /PaintType 2 >> >> >>", modern=modern)

    def test_operator_whitelist_and_operand_grammar(self):
        for modern in (False, True):
            font = b"/F0 9 Tf "
            def check(tail, *expected):
                self.inspect(self.program(font + tail, modern), *expected)
            check(b"/Ink gs 0 0 1 rg 1 Tc 2 Tw 90 Tz 12 TL 1 Tr 2 Ts 1 0 0 1 0 0 Tm")
            check(b"1 J 2 j [] 0 d %BT garbage\n /RelativeColorimetric ri .5 w")
            check(b"1 0 /name 1 0 0 Tm", "appearanceMatrix")
            for bad in (b"3.0 Tr", b"2.0 J", b"-1 w", b"0 1 rg", b"1 2 0 rg", b"[0 0] 0 d",
                        b"1 /name Td", b"[/notText] TJ", b"5 Tr 2 Tr", b"1 2 Tw"):
                check(bad, "appearanceOperand")
            check(b"BT /F0 0 Tf ET", "appearanceOperator")
            check(b"hidden-sequence", "appearanceOperator")
            check(b"1 0 R", "appearanceOperator")
            check(b"BX 1 2 hidden-sequence EX")
            check(b"/hidden-sequence gs", "appearanceResource")
            check(b"/TK gs", *(() if modern else ("appearanceOperand",)))
            check(b"[] 1 d", *(("appearanceOperand",) if modern else ()))

    def test_resources_colours_and_nesting(self):
        for modern in (False, True):
            def check(tail, *expected):
                self.inspect(self.program(b"/F0 0 Tf " + tail, modern), *expected)
            check(b"/Lab cs 40 -1 1 sc /DeviceCMYK CS 0 0 1 0 SC")
            check(b"/Paint cs 1 0 0 /Brush scn")
            check(b"/Paint cs 1 0 0 /absent scn", "appearanceResource")
            check(b"/Pattern cs /Brush scn", "appearanceOperand")
            check(b"/absent cs", "appearanceResource")
            check(b"0 0 0 rg 1 sc", "appearanceOperand")
            # A DA uses the text object grammar. Only PDF 2.0 allows
            # save and restore there. Check the restored colour space too.
            special = () if modern else ("appearanceOperator",)
            check(b"/DeviceGray cs q /DeviceRGB cs 1 0 0 sc Q 0 sc", *special)
            check(b"/DeviceGray cs q /DeviceRGB cs Q 1 0 0 sc", "appearanceOperand", *special)
            check(b"/Tx BMC /Ink gs EMC")
            for invalid in [b"q", b"Q", b"BX", b"EX", b"/Tx BMC", b"EMC"]:
                check(invalid, "appearanceNesting", *(special if invalid in (b"q", b"Q") else ()))
            self.inspect(self.program(b"q /F0 0 Tf Q", modern), "appearanceFont", *special)

    def test_all_declarations_are_checked(self):
        for modern in (False,True):
            self.inspect(form(b"/FT /Tx /DA (/F0 10 Tf)",
                              defaults=FONT+b"/DA (/F0 10 Tf 8 Tr)", modern=modern), "appearanceOperand")
            self.inspect(form(b"/FT /Btn", defaults=b"/DR << /Font << >> >>", modern=modern), "fonts")
            self.inspect(form(b"/FT /Btn", defaults=b"/DR << >>", modern=modern), "fonts")
            self.inspect(form(b"/FT /Btn", defaults=b"", modern=modern))
