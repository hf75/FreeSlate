"""ISO 32000-1/-2, 7.10.1 and 7.10.3. Clip the result of the entire expression."""
from fractions import Fraction
import math
import unittest

import test_function_values as support


def exponential(domain, exponent, c0=b"[0]", c1=b"[1]", limits=None):
    return (b"<< /FunctionType 2 /Domain " + domain + b" /N " + str(exponent).encode() +
            b" /C0 " + c0 + b" /C1 " + c1 + (b" /Range " + limits if limits else b"") + b" >>")


class TestFunctionClipping(unittest.TestCase):
    setUp = support.TestFunctionValues.setUp
    evaluate = support.TestFunctionValues.evaluate
    validate = support.TestFunctionValues.validate

    def test_exponential_clip_after_interpolation(self):
        for modern in (False, True):
            for lo, hi, power in ((0, 2, 1024), (-2, 0, 1025), (-2, 0, 1024), (-2, 0, 8193),
                                  (0.5, 1, -1024), (-1, -0.5, -1025), (0, 2, 1023)):
                fn = exponential(support.table([lo, hi]), power, b"[0 1 4]", b"[3 0 4]", b"[-7 7 -2 1 0 5]")
                data = support.function(fn, modern)
                self.validate(data)
                rows = [[x] for x in (lo-1, lo, hi, hi+1, 0, 1)]
                expected = []
                for [x] in rows:
                    t = Fraction(max(lo, min(hi, x))) ** power
                    expected.append([float(max(-7, min(7, 3*t))), float(max(-2, min(1, 1-t))), 4])
                self.assertEqual(self.evaluate(data, rows), expected)
            fn = exponential(b"[0 4]", 512.5, limits=b"[-3 3]")
            self.assertEqual(self.evaluate(support.function(fn, modern), [[-1], [1], [4]]), [[0], [1], [3]])
            for domain, power in ((b"[0 1]", -1), (b"[-1 1]", -0.5), (b"[-2 -1]", 0.5)):
                invalid = exponential(domain, power, limits=b"[0 0]")
                self.validate(support.function(invalid, modern), "function.exponential")

    def test_exponential_unbounded_scaled_results(self):
        for modern in (False, True):
            for x, power, end in ((2, 1024, 0.125), (-2, 1025, 0.125), (0.5, 1076, 32),
                                  (-0.5, 1075, 32), (0.5, 1070, 32)):
                fn = exponential(b"[-2 2]", power, c1=support.table([end]))
                actual = self.evaluate(support.function(fn, modern), [[x]])[0][0]
                self.assertTrue(math.isclose(actual, float(Fraction(x)**power * Fraction(end)), rel_tol=2e-15))
            constant = exponential(b"[0 2]", 1024, b"[1]", b"[1]")
            self.assertEqual(self.evaluate(support.function(constant, modern), [[2]]), [[1]])
            # At x=2 the product alone exceeds binary64 but its sum with
            # the negative starting point is exactly representable.
            large = 2**1023
            affine = exponential(b"[0 2]", 1, support.table([-large]), b"[0]")
            self.assertEqual(self.evaluate(support.function(affine, modern), [[2]]), [[large]])
            unbounded = exponential(b"[0 2]", 1024)
            self.assertIn(b"Non-finite", self.evaluate(support.function(unbounded, modern), [[2]], fail=True))
