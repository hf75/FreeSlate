"""ISO 32000, 7.10. Exercise PDF functions through actual colour conversions."""
import json
import unittest

import test_pdf as core
import test_shading as shade


def tint(function, values=b".5", space=b"DeviceRGB", other=None):
    n = len(values.split())
    inks = (b"/Separation /Ink" if n == 1 else b"/DeviceN [" +
            b" ".join(b"/Ink%d" % i for i in range(n)) + b"]")
    page = (core.PAGE[:-2] + b"/Resources << /ColorSpace << /T [" + inks + b" /" +
            space + b" 5 0 R] >> >> >>")
    return core.pdf(b"/T cs " + values + b" scn 0 0 120 90 re f",
                    {3: page, 5: function, **(other or {})})


def calc(code):
    return tint(core.stream(code, b"/FunctionType 4 /Domain [0 1] " + shade.RANGE))


def sample(data, params=b"", domain=b"0 1", limits=b"0 1"):
    return core.stream(data, b"/FunctionType 0 /Domain [" + domain + b"] /Range [" + limits + b"] " + params)


class TestFunctionPrecision(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    close = shade.TestShading.close
    check = shade.TestShading.check

    def issues(self, data):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode, {0, 1, 3}, proc.stderr)
        return json.loads(proc.stdout)["Issues"]

    def test_packed_nontrivial_values_and_constant_axes(self):
        for bits in (1, 2, 4, 8, 12, 16, 24, 32):
            with self.subTest(bits=bits):
                maximum = (1 << bits) - 1
                values = (maximum, maximum // 3, 0, maximum // 5, maximum, maximum // 7)
                samples = shade.pack(*[(v, bits) for v in values])
                fn = sample(samples, b"/BitsPerSample %d /Size [1 2 1] /Order 3" % bits,
                            domain=b"0 1 0 1 0 1", limits=b"0 1 0 1 0 1")
                data = tint(fn, b".25 .75 .5")
                self.render(data)
                expected = tuple(round((a + 3*b) * 255 / (4*maximum)) for a, b in zip(values, values[3:]))
                self.close((60, 45), expected, 1)

    def test_mixed_cubic_and_linear_axes_and_output_clipping(self):
        # x uses 4 samples and f=.25, giving .203125 by cubic interpolation.
        # y has only three, so /Order 3 falls back to linear on that axis.
        data = bytes(v for y in [0, 255, 0] for x in [0, 0, 255, 255] for v in (x, y, x))
        fn = sample(data, b"/BitsPerSample 8 /Size [4 3] /Order 3 /Encode [2 1 0 2] "
                    b"/Decode [0 1 1 0 -1 1]", b"0 1 0 1", b"0 1 0 1 0 1")
        self.assertEqual(self.render(tint(fn, b".75 .125")), (52, 191, 0))

    def test_sample_domain_encode_decode_and_terminal_bit_padding(self):
        # Three 1-bit samples per point, three points, 7 unused low bits.
        fn = sample(bytes([0b10001000, 0b11111111]),
                    b"/Size [3] /BitsPerSample 1 /Encode [5 -3]", b".2 .8", b"0 1 0 1 0 1")
        self.assertEqual(self.render(tint(fn, b"0")), shade.BLUE)
        self.assertEqual(self.render(tint(fn, b".5")), shade.GREEN)
        data = tint(fn, b"1")
        self.assertEqual(self.render(data), shade.RED)
        self.assertFalse(self.issues(data))

    def test_sample_many_axes_visit_unique_samples(self):
        # An exact midpoint in 17 dimensions used to exceed the recursion
        # counter despite a table only 16 KiB in size.
        n = 17
        data = bytes(8192) + b"\xff" * 8192
        fn = sample(data, b"/Size [" + b"2 " * n + b"] /BitsPerSample 1", b"0 1 " * n)
        self.assertEqual(self.render(tint(fn, b".5 " * n, b"DeviceGray")), (128, 128, 128))

    def test_sample_visit_limit_is_not_a_file_violation(self):
        n = 21
        fn = sample(bytes(1 << (n - 3)), b"/Size [" + b"2 " * n + b"] /BitsPerSample 1", b"0 1 " * n)
        issues = self.issues(tint(fn, b".5 " * n, b"DeviceGray"))
        self.assertTrue(any(i["Code"] == "ProcessingLimit" and i["Severity"] == "Limitation"
                            and "interpolation" in i["Message"] for i in issues), issues)

    def test_sampled_dictionary_checks_on_unused_streams(self):
        params = b"/Size [2] /BitsPerSample 8"
        variants = [sample(b"\0\1", b"/Size [2] /BitsPerSample 8.5"),
                    sample(b"\0\1", params + b" /Order 3.9"), sample(b"\0\1", params + b" /Encode []"),
                    sample(b"\0\1", params + b" /Decode [false 1]"), sample(b"\0", params),
                    sample(b"\0\1", b"/Size [1.5] /BitsPerSample 8"), sample(b"\0\1", params, limits=b""),
                    sample(b"\0\1", params, domain=b"1 0"), sample(b"\0\1", params, domain=b"/X 1"),
                    sample(b"\0\1", params, domain=b""), sample(b"\0\1\2", params)]
        objects = dict(enumerate(variants, 5))
        issues = self.issues(core.pdf(extra=objects))
        self.assertEqual({i["ObjectNumber"] for i in issues if i["Code"].startswith("function.sampled")},
                         set(objects))
        self.assertIn("function.sampled.length", {i["Code"] for i in issues})

    def test_exponential_fractional_negative_exponents_and_range(self):
        fn = b"<< /FunctionType 2 /Domain [.25 1] /C0 [0 1 0] /C1 [.25 .5 1] /N -.5 /Range [0 1 .25 1 0 .75] >>"
        self.assertEqual(self.render(tint(fn, b"0")), (128, 64, 191))
        fn = b"<< /FunctionType 2 /Domain [-2 -1] /N -2 >>"
        self.assertEqual(self.render(tint(fn, b".75", b"DeviceGray")), shade.WHITE)

    def test_exponential_dictionary_checks(self):
        params = [b"/Domain [0 1]", b"/Domain [-1 1] /N -1", b"/Domain [-1 1] /N .5",
                  b"/Domain [0 1] /N 1 /C1 [1 1]", b"/Domain [0 1] /N false",
                  b"/Domain [0 1] /N 1 /C0 []", b"/Domain [0 1] /N 1 /Range [0 1 0 1]"]
        objects = {i: b"<< /FunctionType 2 " + p + b" >>" for i, p in enumerate(params, 5)}
        issues = self.issues(core.pdf(extra=objects))
        self.assertEqual({i["ObjectNumber"] for i in issues if i["Code"] == "function.exponential"}, set(objects))

    def test_stitching_exact_boundaries_and_last_singleton(self):
        fn = (b"<< /FunctionType 3 /Domain [0 1] /Functions [6 0 R 6 0 R 6 0 R] "
              b"/Bounds [.5 1] /Encode [0 .5 1 0 .25 1] >>")
        for t, result in [(b".25", 64), (b".5", 255), (b".75", 128), (b"1", 64)]:
            data = tint(fn, t, b"DeviceGray", {6: shade.IDENTITY})
            self.assertEqual(self.render(data), (result,)*3)
            self.assertFalse(self.issues(data))
        fn = b"<< /FunctionType 3 /Domain [.5 .5] /Functions [6 0 R] /Bounds [] /Encode [.75 0] >>"
        self.assertEqual(self.render(tint(fn, b".5", b"DeviceGray", {6: shade.IDENTITY})), (191,)*3)

    def test_stitching_checks_every_piece_and_rejects_cycles(self):
        fn = b"<< /FunctionType 3 /Domain [0 1] /Functions [6 0 R 7 0 R] /Bounds [.5] /Encode [0 1 0 1] >>"
        extra = {6: shade.IDENTITY, 7: b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [0 0] /C1 [1 1] >>"}
        self.render(tint(fn, b".1", b"DeviceGray", extra), fail="matching outputs")
        extra = {5: fn, **extra, 8: fn.replace(b"7 0 R", b"8 0 R"), 9: fn.replace(b"[.5]", b"[0]"),
                 10: fn.replace(b"7 0 R", b"6 0 R").replace(b"/Bounds [.5]", b""),
                 11: fn.replace(b"7 0 R", b"12 0 R"), 12: core.stream(b"{ pop }", b"/FunctionType 4 " +
                                                                     shade.XY + b"/Range [0 1]")}
        issues = self.issues(core.pdf(extra=extra))
        self.assertEqual({i["ObjectNumber"] for i in issues if i["Code"] == "function.stitching"}, {5, 8, 9, 10, 11})
        self.assertTrue(any("Circular" in i["Message"] for i in issues))

    def test_type4_signs_comments_conditionals_and_stack(self):
        # A comment terminates a number. No spaces are needed around braces.
        code = b"{pop 17% ignored\r\n 17 eq{.125 1. -.0}{0 0 1}ifelse}"
        self.check(calc(code))
        self.assertEqual(self.rgb.getpixel((60, 45)), (32, 255, 0))
        # A leading plus is valid PDF syntax. Poppler diagnoses '+17' as
        # an unknown operator, so check the signed variant analytically.
        self.assertEqual(self.render(calc(code.replace(b"17%", b"+17%"))), (32, 255, 0))

    def test_type4_32_bit_arithmetic_logic_and_angle_quadrants(self):
        checks = [b"2147483647 1 add 2147483648.0 eq", b"-2147483648 neg 2147483648.0 eq",
                  b"-2147483648 abs 2147483648.0 eq", b"65536 65536 mul 4294967296.0 eq",
                  b"-7 2 idiv -3 eq", b"-7 2 mod -1 eq", b"7 -2 mod 1 eq", b"1 31 bitshift -2147483648 eq",
                  b"-1 -1 bitshift 2147483647 eq", b"1 32 bitshift 0 eq", b"-1 -2147483648 bitshift 0 eq",
                  b"true 1 ne", b"false 0 eq not", b"1 1.0 eq", b"-1.5 round -1 eq",
                  b"-1 0 atan 270 eq", b"0 -1 atan 180 eq", b"180 sin 0 eq", b"90 cos 0 eq",
                  b"-2147483648 -1 mod 0 eq", b"0 7 roll true", b"true false xor"]
        code = b"{ pop true " + b" ".join(c + b" and" for c in checks) + b"{ 1 0 0 }{ 0 0 1 }ifelse }"
        self.assertEqual(self.render(calc(code)), shade.RED)

    def test_type4_syntax_all_branches_even_if_unused(self):
        programs = [b"{ 1e-2 }", b"{ 16#FF }", b"{ 1E2 }", b"{1} trailing", b"{}{}",
                    b"{ false { 1e0 pop } if }", b"{ true { 1 }{ 0 } if }", b"{ true { 1 } ifelse }",
                    b"{ /x 1 def }", b"{ [ 1 ] }", b"{ %unterminated }"]
        objects = {i: core.stream(p, b"/FunctionType 4 /Domain [0 1] /Range [0 1]") for i, p in enumerate(programs, 5)}
        issues = self.issues(core.pdf(extra=objects))
        self.assertEqual({i["ObjectNumber"] for i in issues if i["Code"] == "function.calculator"}, set(objects))

    def test_type4_execution_reports_stack_types_and_undefined_results(self):
        for code, reason in [(b"1 0 0", "expected 3 outputs, found 4"), (b"pop 1", "expected 3 outputs, found 1"),
                             (b"pop true 0 0", "expected a number"), (b"pop pop", "underflow"),
                             (b"0.0 not", "expected an integer"), (b"0 false roll", "expected an integer"),
                             (b"0 0 atan", "undefined angle"), (b"-2147483648 -1 idiv", "undefined integer quotient"),
                             (b"2147483648 cvi", "cvi out of range"), (b"false 1 and", "expected an integer"),
                             (b"0 {1} if", "expected a Boolean"), (b"-2 sqrt", "undefined arithmetic"),
                             (b"dup " * 256, "stack overflow")]:
            with self.subTest(reason=reason, expression=code[:30]):
                self.render(calc(b"{" + code + b"}"), fail=reason)
        issues = self.issues(calc(b"{1 1 1}"))
        self.assertTrue(any(i["Code"] == "function.calculator.execution" and i["Clause"] == "7.10.5"
                            for i in issues), issues)

    def test_type4_supports_minimum_stack_depth_and_unexecuted_errors(self):
        code = b"{ " + b"dup " * 99 + b"pop " * 100 + b"false { 0 0 div } if 0 1 0 }"
        self.assertEqual(self.render(calc(code)), shade.GREEN)

    def test_typed_function_objects_versions_and_nested_dictionary(self):
        objects = {5: b"<< /FunctionType 2.5 /Domain [0 1] >>",
                   6: b"<< /FunctionType 4 /Domain [0 1] /Range [0 1] >>",
                   7: b"<< /Function << /FunctionType 2 /Domain [0 1] /N false >> >>", 8: shade.IDENTITY}
        issues = self.issues(core.pdf(extra=objects).replace(b"%PDF-1.7", b"%PDF-1.2"))
        self.assertIn("function.definition", {i["Code"] for i in issues if i["ObjectNumber"] == 5})
        self.assertIn("function.calculator", {i["Code"] for i in issues if i["ObjectNumber"] == 6})
        self.assertIn("function.exponential", {i["Code"] for i in issues if i["ObjectNumber"] == 7})
        self.assertIn("function.version", {i["Code"] for i in issues if i["ObjectNumber"] == 8})


if __name__ == "__main__":
    unittest.main()
