"""Type 4 conditional syntax, ISO 32000-1 Annex B and ISO 32000-2 7.10.5."""
import unittest

import test_pdf as core
import test_document as doc
import test_shading as shade
import test_validation as checks


def program(body, modern, used=True, upgrade=False):
    function = core.stream(b"{ " + body + b" }", b"/FunctionType 4 /Domain [0 1] " + shade.RANGE)
    resources = b"/Resources << /ColorSpace << /T [/Separation /Ink /DeviceRGB 5 0 R] >> >>"
    objects = {3: doc.page(resources if used else b"/Resources << >>"), 5: function}
    if upgrade:
        objects[1] = doc.catalog(b"/Version /2.0")
    return checks.base(b"/T cs .5 scn 0 0 120 90 re f" if used else core.RED,
                       extra=objects, v20=modern)


def nested(depth, alternate=False):
    # The outer pair belongs to program(). Neither comments nor consecutive
    # conditionals contribute to the maximum number of simultaneous pairs.
    level = depth - 1
    prefix = b"false { 0 0 1 } {" if alternate else b"true {"
    suffix = b"} ifelse " if alternate else b"} if "
    return b"pop " + prefix * level + b" % {{}} }\n1 0 0 " + suffix * level


class TestCalculatorISO(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def test_type4_maximum_depth_in_both_conditional_arms(self):
        for modern in (False, True):
            for alternate in (False, True):
                source = program(nested(255, alternate), modern)
                self.validate(source)
                self.assertEqual(self.render(source), shade.RED)
            siblings = b"true {} { } ifelse " * 300 + b"pop 1 0 0"
            self.validate(program(siblings, modern))

    def test_type4_writer_depth_applies_to_unused_pdf20_functions(self):
        for used in (False, True):
            body = nested(256, alternate=True)
            self.validate(program(body, False, used))
            data = program(body, True, used)
            issue = self.validate(data, "function.calculator.nesting")["function.calculator.nesting"]
            self.assertEqual((issue["Clause"], issue["ObjectNumber"]), ("7.10.5.3", 5))
            if used:
                self.assertEqual(self.render(data), shade.RED)
            upgraded = program(body, False, used, upgrade=True)
            self.validate(upgraded, "MissingFileId", "function.calculator.nesting")

    def test_type4_deep_invalid_or_excessive_programs(self):
        body = b"pop " + b"true {" * 1000 + b" 1 0 0 " + b"} if " * 999 + b"} ifelse"
        self.validate(program(body, False, used=False), "function.calculator")
        # No recursion through the native call stack, even on a broken prefix.
        self.render(program(b"{" * 12000, True), fail="instruction limit")
        self.assertEqual(self.render(program(nested(1024), False)), shade.RED)

    def verify_conditions(self, expressions):
        # Each expression consumes its own operands and leaves one Boolean.
        body = b"pop true " + b" ".join(s + b" and" for s in expressions) + b" {1 0 0} {0 0 1} ifelse"
        for modern in (False, True):
            data = program(body, modern)
            self.validate(data)
            self.assertEqual(self.render(data), shade.RED)

    def test_type4_arithmetic_operator_results(self):
        self.verify_conditions([
            b"-1.5 abs 1.5 eq", b"2 3 add 5 eq", b"1 0 atan 90 eq", b"-.25 ceiling 0 eq",
            b"180 cos -1 eq", b"-4.8 cvi -4 eq", b"8 cvr 8.0 eq", b"9 2 div 4.5 eq",
            b"2 10 exp 1024 eq", b"-.25 floor -1 eq", b"-9 2 idiv -4 eq", b"1 ln 0 eq",
            b"100 log 2 eq", b"-9 2 mod -1 eq", b"3 -2 mul -6 eq", b"2 neg -2 eq",
            b"-4.5 round -4 eq", b"90 sin 1 eq", b"49 sqrt 7 eq", b"3 4 sub -1 eq",
            b"-1.75 truncate -1 eq"])

    def test_type4_logical_and_relational_operator_results(self):
        self.verify_conditions([
            b"1 2 lt", b"2 2 le", b"-1 -2 gt", b"-2 -2 ge", b"true false ne",
            b"6 3 and 2 eq", b"4 3 or 7 eq", b"5 3 xor 6 eq", b"0 not -1 eq",
            b"4 -2 bitshift 1 eq", b"2 3 bitshift 16 eq", b"true false and not",
            b"false true or", b"true true xor not", b"false 0 ne", b"true true eq"])

    def test_type4_stack_and_conditional_operator_results(self):
        self.verify_conditions([
            b"3 dup mul 9 eq", b"5 4 exch sub -1 eq", b"7 4 pop 7 eq",
            b"3 5 1 index mul add 18 eq", b"2 3 2 copy mul add add 11 eq",
            b"1 2 3 3 1 roll sub sub 4 eq", b"1 2 3 3 -1 roll sub sub 0 eq",
            b"3 true {1 add} if 4 eq", b"3 false {pop} if 3 eq",
            b"true {false {false} {true} ifelse} {false} ifelse",
            b"false {false} {true {true} {false} ifelse} ifelse"])
