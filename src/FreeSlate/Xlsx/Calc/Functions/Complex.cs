using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Calc;

// Complex numbers written as text: "3+4i", "-2,5j", "i". Excel reads the text, calculates in doubles and writes the
// result back in fifteen digits.
static partial class Functions
{
    static void RegisterComplex()
    {
        Set("COMPLEX", static (ref Args a) => ComplexText.Make(ref a));
        Set("IMREAL", static (ref Args a) => ComplexText.Part(ref a, imaginary: false));
        Set("IMAGINARY", static (ref Args a) => ComplexText.Part(ref a, imaginary: true));
        Set("IMABS", static (ref Args a) => ComplexText.Abs(ref a));
        Set("IMARGUMENT", static (ref Args a) => ComplexText.Argument(ref a));
        Set("IMCONJUGATE", static (ref Args a) => ComplexText.One(ref a, ComplexText.Conjugate));
        Set("IMSUM", static (ref Args a) => ComplexText.Run(ref a, product: false));
        Set("IMPRODUCT", static (ref Args a) => ComplexText.Run(ref a, product: true));
        Set("IMSUB", static (ref Args a) => ComplexText.Two(ref a, ComplexText.Subtract));
        Set("IMDIV", static (ref Args a) => ComplexText.Two(ref a, ComplexText.Divide));
        Set("IMPOWER", static (ref Args a) => ComplexText.Power(ref a));
        Set("IMSQRT", static (ref Args a) => ComplexText.One(ref a, ComplexText.Sqrt));
        Set("IMEXP", static (ref Args a) => ComplexText.One(ref a, ComplexText.Exp));
        Set("IMLN", static (ref Args a) => ComplexText.One(ref a, ComplexText.Ln));
        Set("IMLOG10", static (ref Args a) => ComplexText.One(ref a, ComplexText.Log10));
        Set("IMLOG2", static (ref Args a) => ComplexText.One(ref a, ComplexText.Log2));
        Set("IMSIN", static (ref Args a) => ComplexText.One(ref a, ComplexText.Sin));
        Set("IMCOS", static (ref Args a) => ComplexText.One(ref a, ComplexText.Cos));
        Set("IMTAN", static (ref Args a) => ComplexText.One(ref a, ComplexText.Tan));
        Set("IMCOT", static (ref Args a) => ComplexText.One(ref a, ComplexText.Cot));
        Set("IMSEC", static (ref Args a) => ComplexText.One(ref a, ComplexText.Sec));
        Set("IMCSC", static (ref Args a) => ComplexText.One(ref a, ComplexText.Csc));
        Set("IMSINH", static (ref Args a) => ComplexText.One(ref a, ComplexText.Sinh));
        Set("IMCOSH", static (ref Args a) => ComplexText.One(ref a, ComplexText.Cosh));
        Set("IMSECH", static (ref Args a) => ComplexText.One(ref a, ComplexText.Sech));
        Set("IMCSCH", static (ref Args a) => ComplexText.One(ref a, ComplexText.Csch));
    }
}

/// <summary>What a complex function makes of x + yi; false where that is no number (#NUM!).</summary>
delegate bool ComplexOperation(double x, double y, out double re, out double im);

/// <summary>
/// Complex numbers as Excel's IM functions read and write them, and the functions themselves. Measured with 9400
/// questions; where a formula is named, it is the one whose results agree with Excel's to the last digit.
/// </summary>
static class ComplexText
{
    const double Smallest = Arithmetic.Smallest;

    // ----------------------------------------------------------------------------------------------------------
    // Reading

    /// <summary>
    /// A text as a complex number. Spaces around it go; a last "i" or "j" (small letters only) makes the number before
    /// it imaginary, a sign after the first character splits the real part from the imaginary one ("3+4i", "3-4i",
    /// "1e-3+2i": not a sign after an e), and a sign alone stands for one ("i", "-i", "3-i"). Each part reads as VALUE
    /// reads a number: "1,5", "50%", "1.000,5", "3 €" and dates too, spaces around it allowed ("3 + 4i"), but not a sign
    /// standing alone ("1+ i", "- i"). A second sign is the imaginary part's own ("1--1i" is 1+i). Anything else is
    /// #NUM!, the empty text too.
    /// </summary>
    public static bool TryParse(string text, Calculator calc, out double re, out double im, out char unit)
    {
        re = im = 0;
        unit = '\0';
        var t = text.AsSpan().Trim(' ');
        if (t.IsEmpty)
            return false;
        var body = t;
        if (t[^1] is 'i' or 'j')
        {
            unit = t[^1];
            body = t[..^1];
        }
        var split = -1;
        for (var k = 1; k < body.Length; k++)
        {
            if (body[k] is '+' or '-' && body[k - 1] is not ('e' or 'E'))
            {
                split = k;
                break;
            }
        }
        if (unit == '\0')
            return split < 0 && Number(body, calc, out re);
        if (split >= 0)
        {
            if (!Number(body[..split], calc, out re))
                return false;
            var sign = body[split] == '-' ? -1.0 : 1.0;
            var coefficient = body[(split + 1)..];
            if (coefficient.IsEmpty)
            {
                im = sign;
                return true;
            }
            if (!Number(coefficient, calc, out im))
                return false;
            im *= sign;
            return true;
        }
        if (body.IsEmpty || body is "+")
        {
            im = 1;
            return true;
        }
        if (body is "-")
        {
            im = -1;
            return true;
        }
        return Number(body, calc, out im);
    }

    /// <summary>One part: VALUE's reading, a number below the smallest normal one being 0 (measured: "1E-308" is 0).</summary>
    static bool Number(ReadOnlySpan<char> text, Calculator calc, out double value) => calc.TryNumber(text.ToString(), out value);

    /// <summary>
    /// An argument as a complex number: a text read as one (#NUM! where it is none), a number as it is, an empty cell
    /// 0. A logical value is #VALUE!, an error stays.
    /// </summary>
    static bool Read(ref Args a, int index, out double x, out double y, out char unit, out Value failure)
    {
        x = y = 0;
        unit = '\0';
        failure = default;
        var value = a[index];
        if (value.Kind > Kind.Missing)
            value = a.E.One(value);
        switch (value.Kind)
        {
            case Kind.Number:
                x = value.Number;
                return true;
            case Kind.Empty:
                return true;
            case Kind.Text:
                if (TryParse(value.Text, a.E.Calc, out x, out y, out unit))
                    return true;
                failure = Value.BadNumber;
                return false;
            case Kind.Missing:
                failure = Value.NA;
                return false;
            case Kind.Error:
                failure = value;
                return false;
            default:
                failure = Value.BadValue;
                return false;
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // Writing

    /// <summary>
    /// A complex number as text: the real part where it is not zero, the imaginary part with its sign and letter where
    /// it is not zero, a coefficient of exactly 1 left out ("3+i", "-i"), each part in fifteen digits with an exponent
    /// beyond 21 characters (measured: COMPLEX(1E20,1) is "100000000000000000000+i"). A part too small to be a
    /// normal number counts as there but shows as 0, without its sign (measured: COMPLEX(EXP(-740),1) is "0+i",
    /// COMPLEX(1,-EXP(-740)) is "1+0i"), as does a part that is in fifteen digits (COMPLEX(2^-1022*(1+2^-52),0) is "0").
    /// </summary>
    public static string Write(double re, double im, char unit, Culture culture)
    {
        if (im == 0)
            return Show(re, culture);
        var text = new StringBuilder(48);
        if (re != 0)
            text.Append(Show(re, culture));
        if (im == 1)
        {
            if (re != 0)
                text.Append('+');
        }
        else if (im == -1)
            text.Append('-');
        else
        {
            var coefficient = Show(im, culture);
            if (re != 0 && coefficient[0] != '-')
                text.Append('+');
            text.Append(coefficient);
        }
        return text.Append(unit == '\0' ? 'i' : unit).ToString();
    }

    static string Show(double value, Culture culture)
    {
        if (Math.Abs(value) < 2.3E-308)
        {
            var rounded = double.Parse(value.ToString("E14", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
            if (Math.Abs(rounded) < Smallest)
                return "0";
        }
        return culture.General(value, 21);
    }

    /// <summary>A part of a result nearer to zero than the smallest normal number is zero, as Excel's products are.</summary>
    static double Flush(double value) => value is > -Smallest and < Smallest ? 0 : value;

    /// <summary>The letter of a result from two arguments: "j" if either was written with it; both letters is no result.</summary>
    static bool Unite(char first, char second, out char unit)
    {
        unit = first == '\0' ? second : first;
        return first == '\0' || second == '\0' || first == second;
    }

    // ----------------------------------------------------------------------------------------------------------
    // The functions

    /// <summary>
    /// COMPLEX: the real and imaginary part as numbers (a text that is one too), the letter "i" or "j" (left out, empty
    /// or an empty cell is "i"; anything else, "I" too, is #VALUE!).
    /// </summary>
    public static Value Make(ref Args a)
    {
        var re = a.Number(0);
        var im = a.Number(1);
        var unit = 'i';
        if (a.Has(2))
        {
            var value = a[2].Kind > Kind.Missing ? a.E.One(a[2]) : a[2];
            if (value.Kind == Kind.Text)
            {
                if (value.Text is "j")
                    unit = 'j';
                else if (value.Text is not ("i" or ""))
                    a.Fail(CellError.Value);
            }
            else if (value.Kind == Kind.Error)
                a.Fail(value);
            else if (value.Kind != Kind.Empty)
                a.Fail(CellError.Value);
        }
        if (a.Failed)
            return a.Failure;
        return Write(re, im, unit, a.E.Culture);
    }

    /// <summary>IMREAL and IMAGINARY: a number, the part exactly as read (IMREAL(0.1+0.2) is 0.30000000000000004).</summary>
    public static Value Part(ref Args a, bool imaginary)
    {
        if (!Read(ref a, 0, out var x, out var y, out _, out var failure))
            return failure;
        return imaginary ? y : x;
    }

    /// <summary>IMABS: the larger part times √(1 + q²), q the smaller over the larger, so nothing overflows on the way.</summary>
    public static Value Abs(ref Args a)
    {
        if (!Read(ref a, 0, out var x, out var y, out _, out var failure))
            return failure;
        return Modulus(x, y);
    }

    static double Modulus(double x, double y)
    {
        x = Math.Abs(x);
        y = Math.Abs(y);
        var (big, small) = x >= y ? (x, y) : (y, x);
        if (big == 0)
            return 0;
        var q = small / big;
        return big * Math.Sqrt(1 + q * q);
    }

    /// <summary>IMARGUMENT: the angle between -π and π; of 0 it is #DIV/0!.</summary>
    public static Value Argument(ref Args a)
    {
        if (!Read(ref a, 0, out var x, out var y, out _, out var failure))
            return failure;
        if (x == 0 && y == 0)
            return Value.DivisionByZero;
        return Angle(x, y);
    }

    /// <summary>The angle of x + yi from the arc tangent of y/x, π added or taken away left of the imaginary axis.</summary>
    static double Angle(double x, double y)
    {
        if (x == 0)
            return y >= 0 ? Math.PI / 2 : -Math.PI / 2;
        var t = ComplexMath.Atan(y / x);
        if (x > 0)
            return t;
        return y >= 0 ? t + Math.PI : t - Math.PI;
    }

    /// <summary>A function of one complex number.</summary>
    public static Value One(ref Args a, ComplexOperation operation)
    {
        if (!Read(ref a, 0, out var x, out var y, out var unit, out var failure))
            return failure;
        if (!operation(x, y, out var re, out var im) || !double.IsFinite(re) || !double.IsFinite(im))
            return Value.BadNumber;
        return Write(Flush(re), Flush(im), unit, a.E.Culture);
    }

    /// <summary>A function of two complex numbers; one written with "i" and one with "j" is #NUM!.</summary>
    public static Value Two(ref Args a, Func<double, double, double, double, (double, double)?> operation)
    {
        if (!Read(ref a, 0, out var x1, out var y1, out var unit1, out var failure)
            || !Read(ref a, 1, out var x2, out var y2, out var unit2, out failure))
            return failure;
        if (!Unite(unit1, unit2, out var unit))
            return Value.BadNumber;
        if (operation(x1, y1, x2, y2) is not (double re, double im) || !double.IsFinite(re) || !double.IsFinite(im))
            return Value.BadNumber;
        return Write(Flush(re), Flush(im), unit, a.E.Culture);
    }

    public static bool Conjugate(double x, double y, out double re, out double im)
    {
        (re, im) = (x, -y);
        return true;
    }

    public static (double, double)? Subtract(double x1, double y1, double x2, double y2) => (x1 - x2, y1 - y2);

    /// <summary>IMDIV: Smith's division (1962), the smaller part of the divisor over the larger; by 0 it is #NUM!.</summary>
    public static (double, double)? Divide(double p, double q, double c, double d)
    {
        if (c == 0 && d == 0)
            return null;
        if (Math.Abs(c) >= Math.Abs(d))
        {
            var r = d / c;
            var den = c + d * r;
            return ((p + q * r) / den, (q - p * r) / den);
        }
        else
        {
            var r = c / d;
            var den = c * r + d;
            return ((p * r + q) / den, (q * r - p) / den);
        }
    }

    /// <summary>The running sum or product of IMSUM and IMPRODUCT.</summary>
    struct Running
    {
        public Calculator Calc;
        public bool Product;
        public double Re, Im;
        public char Unit;
        public bool Failed;
        public Value Failure;
        public long Seen;
    }

    /// <summary>
    /// IMSUM and IMPRODUCT: their arguments may be ranges and arrays, taken in order; the first that is no good decides
    /// (a text no complex number #NUM!, a logical value #VALUE!, an error itself). Empty cells add nothing and make a
    /// product 0 (measured: IMPRODUCT(Z99) is "0"); one argument left empty after the first is passed over, the first
    /// left empty is #N/A. "i" and "j" mixed is #VALUE!, as is a range of several areas. A sum beyond what a number
    /// holds is #NUM!, a product #VALUE!.
    /// </summary>
    public static Value Run(ref Args a, bool product)
    {
        var run = new Running { Calc = a.E.Calc, Product = product, Re = product ? 1 : 0 };
        for (var i = 0; i < a.Count; i++)
        {
            var value = a[i];
            switch (value.Kind)
            {
                case Kind.Missing:
                    if (i == 0)
                        return Value.NA;
                    continue;
                case Kind.Reference:
                    var reference = value.Reference;
                    if (reference.Next != null)
                        return Value.BadValue;
                    run.Seen = 0;
                    a.E.Scan(reference, ref run, static (ref Running r, in Value v) => Take(ref r, v));
                    if (!run.Failed && product && run.Seen < a.E.CountCells(reference))
                        (run.Re, run.Im) = (0, 0);
                    break;
                case Kind.Array:
                    var array = value.Array;
                    for (long k = 0; k < array.Count && !run.Failed; k++)
                        Take(ref run, array.At(k));
                    break;
                default:
                    Take(ref run, value);
                    break;
            }
            if (run.Failed)
                return run.Failure;
        }
        return Write(Flush(run.Re), Flush(run.Im), run.Unit, a.E.Culture);
    }

    static bool Take(ref Running run, in Value value)
    {
        run.Seen++;
        double x = 0, y = 0;
        var unit = '\0';
        switch (value.Kind)
        {
            case Kind.Number:
                x = value.Number;
                break;
            case Kind.Text:
                if (!TryParse(value.Text, run.Calc, out x, out y, out unit))
                    return Stop(ref run, Value.BadNumber);
                break;
            case Kind.Error:
                return Stop(ref run, value);
            case Kind.Empty:
                if (!run.Product)
                    return true;
                break;
            default:
                return Stop(ref run, Value.BadValue);
        }
        if (unit != '\0')
        {
            if (run.Unit == '\0')
                run.Unit = unit;
            else if (run.Unit != unit)
                return Stop(ref run, Value.BadValue);
        }
        if (run.Product)
        {
            var re = run.Re * x - run.Im * y;
            var im = run.Re * y + run.Im * x;
            if (!double.IsFinite(re) || !double.IsFinite(im))
                return Stop(ref run, Value.BadValue);
            (run.Re, run.Im) = (re, im);
        }
        else
        {
            run.Re += x;
            run.Im += y;
            if (!double.IsFinite(run.Re) || !double.IsFinite(run.Im))
                return Stop(ref run, Value.BadNumber);
        }
        return true;
    }

    static bool Stop(ref Running run, in Value failure)
    {
        run.Failed = true;
        run.Failure = failure;
        return false;
    }

    // ----------------------------------------------------------------------------------------------------------
    // Powers, roots, logarithms

    /// <summary>
    /// The modulus as IMLN and IMPOWER take it: of a number on an axis its part, else √(x² + y²) with each square as an
    /// Excel product (too small is 0) and a square or sum beyond what a number holds no number (measured:
    /// IMLN("1E-154+1E-154i") and IMLN("1E154+1E154i") are #NUM!, IMLN("-1E200") is fine).
    /// </summary>
    static bool Radius(double x, double y, bool axes, out double r)
    {
        if (axes && y == 0)
            r = Math.Abs(x);
        else if (x == 0)
            r = Math.Abs(y);
        else
            r = Math.Sqrt(Flush(x * x) + Flush(y * y));
        return double.IsFinite(r);
    }

    /// <summary>IMLN: ln r + θi; of 0 it is #NUM!.</summary>
    public static bool Ln(double x, double y, out double re, out double im)
    {
        re = im = 0;
        if (!Radius(x, y, axes: true, out var r) || r == 0)
            return false;
        (re, im) = (ComplexMath.Log(r), Angle(x, y));
        return true;
    }

    /// <summary>IMLOG10: the parts of IMLN times log10 e (measured: dividing by ln 10 instead misses 5 of 141 values).</summary>
    public static bool Log10(double x, double y, out double re, out double im)
    {
        if (!Ln(x, y, out re, out im))
            return false;
        (re, im) = (re * 0.4342944819032518, im * 0.4342944819032518);
        return true;
    }

    /// <summary>
    /// IMLOG2: the parts of IMLN times log2 e, a log2 e one step above the nearest double, 1/0.6931471805599452 (measured:
    /// all 141 values asked; the nearest, 1.4426950408889634, misses 15).
    /// </summary>
    public static bool Log2(double x, double y, out double re, out double im)
    {
        if (!Ln(x, y, out re, out im))
            return false;
        (re, im) = (re * 1.4426950408889636, im * 1.4426950408889636);
        return true;
    }

    /// <summary>
    /// IMSQRT: √r (cos θ/2 + i sin θ/2), r = √(x² + y²) always from the squares: a square too small is 0, a square
    /// beyond what a number holds #NUM!, and a sum of squares beyond it 0 (measured: IMSQRT("1E-200i") and
    /// IMSQRT("1E154+1E154i") are "0", IMSQRT("1E200i") is #NUM!).
    /// </summary>
    public static bool Sqrt(double x, double y, out double re, out double im)
    {
        re = im = 0;
        var (xx, yy) = (Flush(x * x), Flush(y * y));
        if (!double.IsFinite(xx) || !double.IsFinite(yy))
            return false;
        var r = Math.Sqrt(xx + yy);
        if (r == 0 || !double.IsFinite(r))
            return true;
        var s = Math.Sqrt(r);
        var t = Angle(x, y) / 2;
        (re, im) = (s * OldCos(t), s * OldSin(t));
        return true;
    }

    /// <summary>
    /// IMPOWER: r^n (cos nθ + i sin nθ), the power as Excel's operator makes it (a whole one by squaring and
    /// multiplying, one half as the square root, else by logarithm and exponential). The modulus of a positive number
    /// is the number, of an imaginary one its part, else from the squares (measured: IMPOWER("-1E200",1) is #NUM!,
    /// IMPOWER("-1E-200",1) is "0"). 0 to a positive power is "0", to another #NUM!; a power coming to 0 is "0" before
    /// its angle is looked at (measured: IMPOWER("2+3i",-1E10)).
    /// </summary>
    public static Value Power(ref Args a)
    {
        if (!Read(ref a, 0, out var x, out var y, out var unit, out var failure))
            return failure;
        var n = a.Number(1);
        if (a.Failed)
            return a.Failure;
        double r;
        if (y == 0 && x > 0)
            r = x;
        else if (!Radius(x, y, axes: false, out r))
            return Value.BadNumber;
        if (r == 0)
            return n > 0 ? Write(0, 0, unit, a.E.Culture) : Value.BadNumber;
        var e = PowerOf(r, n);
        if (!double.IsFinite(e))
            return Value.BadNumber;
        if (e == 0)
            return Write(0, 0, unit, a.E.Culture);
        var t = n * Angle(x, y);
        var (re, im) = (e * OldCos(t), e * OldSin(t));
        if (!(Math.Abs(re) < double.MaxValue) || !(Math.Abs(im) < double.MaxValue))
            return Value.BadNumber;
        return Write(Flush(re), Flush(im), unit, a.E.Culture);
    }

    /// <summary>r^n for r above 0 as Excel's power operator: infinite where it overflows, also for a negative n whose positive power is too small.</summary>
    static double PowerOf(double r, double n)
    {
        var negative = n < 0;
        if (negative)
            n = -n;
        double result;
        if (n == Math.Floor(n) && n <= 9007199254740992.0)
        {
            result = 1;
            var factor = r;
            for (var k = (ulong)n; k != 0; k >>= 1)
            {
                if ((k & 1) != 0)
                    result = Arithmetic.Multiply(result, factor);
                if (k > 1)
                    factor = Arithmetic.Multiply(factor, factor);
            }
        }
        else if (n == 0.5)
            result = Math.Sqrt(r);
        else
            result = ComplexMath.Exp(n * ComplexMath.Log(r));
        if (!negative)
            return result;
        if (Arithmetic.TooSmall(result))
            return double.PositiveInfinity;
        return double.IsInfinity(result) ? 0 : Arithmetic.Divide(1, result);
    }

    // ----------------------------------------------------------------------------------------------------------
    // The exponential and the trigonometric functions of Excel's first add-in

    /// <summary>
    /// The sine and cosine of the older functions: beyond 134217727 they are the largest number, so a result is no
    /// number unless a small factor brings it back (measured: IMSIN("134217727,1") is #NUM!, IMEXP("-300+1E15i") is
    /// "9,25488419672672E+177+9,25488419672672E+177i", e^-300 times the largest number).
    /// </summary>
    static double OldSin(double x) => Math.Abs(x) > 134217727 ? double.MaxValue : ComplexMath.Sin(x);

    static double OldCos(double x) => Math.Abs(x) > 134217727 ? double.MaxValue : ComplexMath.Cos(x);

    /// <summary>
    /// sinh y and cosh y of the older functions: (e ∓ 1/e)/2 from e = e^y; no number where y is beyond 709.7 or e^y below
    /// the smallest normal number (measured: IMSIN("1+709,7i") is a number, "1+709,701i" and "1-708,4i" are #NUM!).
    /// </summary>
    static bool OldHyperbolic(double y, out double sinh, out double cosh)
    {
        sinh = cosh = 0;
        if (y > 709.7)
            return false;
        var e = ComplexMath.Exp(y);
        if (e < Smallest)
            return false;
        var inverse = 1 / e;
        (sinh, cosh) = ((e - inverse) / 2, (e + inverse) / 2);
        return true;
    }

    /// <summary>A result of the older functions: a part as large as the largest number or larger is no number.</summary>
    static bool Within(double re, double im) => Math.Abs(re) < double.MaxValue && Math.Abs(im) < double.MaxValue;

    /// <summary>
    /// IMEXP: e^x (cos y + i sin y); beyond x = 709.7 e^x is the largest number, from x = -709 on down the
    /// result is 0 whatever y is (measured: IMEXP("709,71+i") is the largest number times cos 1 and sin 1,
    /// IMEXP("-708,9999999+1E15i") e^x times the largest number, "-709+1E15i" "0").
    /// </summary>
    public static bool Exp(double x, double y, out double re, out double im)
    {
        re = im = 0;
        var e = x > 709.7 ? double.MaxValue : x <= -709 ? 0 : ComplexMath.Exp(x);
        if (e == 0)
            return true;
        (re, im) = (e * OldCos(y), e * OldSin(y));
        return Within(re, im);
    }

    /// <summary>IMSIN: sin x cosh y + i cos x sinh y.</summary>
    public static bool Sin(double x, double y, out double re, out double im)
    {
        re = im = 0;
        if (!OldHyperbolic(y, out var sinh, out var cosh))
            return false;
        (re, im) = (OldSin(x) * cosh, OldCos(x) * sinh);
        return Within(re, im);
    }

    /// <summary>IMCOS: cos x cosh y − i sin x sinh y.</summary>
    public static bool Cos(double x, double y, out double re, out double im)
    {
        re = im = 0;
        if (!OldHyperbolic(y, out var sinh, out var cosh))
            return false;
        (re, im) = (OldCos(x) * cosh, -OldSin(x) * sinh);
        return Within(re, im);
    }

    // ----------------------------------------------------------------------------------------------------------
    // The trigonometric and hyperbolic functions of Excel 2013

    /// <summary>The sine and cosine of the newer functions: no number from 2^27 on (measured: IMTAN("134217727,5") is a number).</summary>
    static double NewSin(double x) => Math.Abs(x) >= 134217728 ? double.NaN : ComplexMath.Sin(x);

    static double NewCos(double x) => Math.Abs(x) >= 134217728 ? double.NaN : ComplexMath.Cos(x);

    static double NewTan(double x) => Math.Abs(x) >= 134217728 ? double.NaN : ComplexMath.Tan(x);

    /// <summary>
    /// sin 2x and cos 2x for IMCOT and IMCSC: the limit is on x, not on 2x (measured: IMCOT("100000000+i") is a number,
    /// IMCOT("134217728+0,5i") #NUM!).
    /// </summary>
    static double TwiceSin(double x) => Math.Abs(x) >= 134217728 ? double.NaN : ComplexMath.Sin(2 * x);

    static double TwiceCos(double x) => Math.Abs(x) >= 134217728 ? double.NaN : ComplexMath.Cos(2 * x);

    /// <summary>
    /// Where e^v is out of reach for the newer functions: above 709 or below -708, so that sec, csc, sech and csch are
    /// 0 there without a look at the other part, and tan and cot ±i where 2y is (measured: IMSEC("1E15+709,0000001i")
    /// and "1E15-708,02i" are "0", "1E15+709i" and "1E15-708i" #NUM!; IMTAN("1E15+354,5000001i") is "i",
    /// "1E15-354,01i" "-i", "1E15+354,5i" and "1E15-354i" #NUM!).
    /// </summary>
    static bool Beyond(double v) => v > 709 || v < -708;

    /// <summary>y·sinh x the way a library takes it: below 1 the sinh itself, below 19 from e^|x|/2 and its inverse, beyond from e^|x|/2 alone.</summary>
    static double TimesSinh(double x, double y)
    {
        if (double.IsNaN(x) || double.IsNaN(y))
            return double.NaN;
        if (y == 0)
            return y;
        var a = Math.Abs(x);
        double v;
        if (a < 1)
            v = ComplexMath.Sinh(a) * y;
        else if (a < 19)
        {
            var e = ComplexMath.Exp(a) / 2;
            v = y * (e - 0.25 / e);
        }
        else
            v = ComplexMath.HalfExpTimes(a, y);
        return x < 0 ? -v : v;
    }

    /// <summary>y·cosh x the same way.</summary>
    static double TimesCosh(double x, double y)
    {
        if (double.IsNaN(x) || double.IsNaN(y))
            return double.NaN;
        if (y == 0)
            return y;
        var a = Math.Abs(x);
        if (a < 19)
        {
            var e = ComplexMath.Exp(a) / 2;
            return y * (e + 0.25 / e);
        }
        return ComplexMath.HalfExpTimes(a, y);
    }

    /// <summary>
    /// sinh and cosh in the ranges Excel's answers show, the ones C libraries have had since the 1990s: up to 22 from both
    /// powers of e, from there on from the growing one alone, and where that overflows from its root twice, so that they
    /// overflow only beyond 710.47 (measured: IMSINH("709,79+i") is a number). Near zero e^|x| − 1 stands in for the
    /// power, which would lose the digits of a small x.
    /// </summary>
    static double LibrarySinh(double x)
    {
        var size = Math.Abs(x);
        double result;
        if (size < BothPowers)
        {
            // e^x − e^−x with the gain g = e^x − 1 is g + g/(g + 1), or 2g − g²/(g + 1), which is the better below 1
            var gain = ComplexMath.ExpMinusOne(size);
            result = 0.5 * (size < 1 ? 2 * gain - gain * gain / (gain + 1) : gain + gain / (gain + 1));
        }
        else
            result = HalfPower(size);
        return x < 0 ? -result : result;
    }

    static double LibraryCosh(double x)
    {
        const double halfLn2 = 0.34657359027997264;
        var size = Math.Abs(x);
        if (size >= BothPowers)
            return HalfPower(size);
        if (size < halfLn2)
        {
            // (e^x + e^−x)/2 with the gain g = e^x − 1 is 1 + g²/(2(g + 1))
            var gain = ComplexMath.ExpMinusOne(size);
            return 1 + gain * gain / (2 * (1 + gain));
        }
        var power = ComplexMath.Exp(size);
        return 0.5 * power + 0.5 / power;
    }

    /// <summary>Beyond this e^−x adds nothing to the digits of e^x.</summary>
    const double BothPowers = 22;

    /// <summary>ln of the largest number: beyond it e^x overflows.</summary>
    const double LogLargest = 709.782712893384;

    /// <summary>e^x/2, for an e^x that is too large by the root of it.</summary>
    static double HalfPower(double x)
    {
        if (x <= LogLargest)
            return 0.5 * ComplexMath.Exp(x);
        var root = ComplexMath.Exp(0.5 * x);
        return 0.5 * root * root;
    }

    static double DkSinh(double x) => TimesSinh(x, 1);

    static double DkCosh(double x) => TimesCosh(x, 1);

    /// <summary>Smith's division of 1 + 0i by c + di, the tie going to the second branch.</summary>
    static bool Inverse(double c, double d, out double re, out double im)
    {
        re = im = double.NaN;
        if (double.IsNaN(c) || double.IsNaN(d))
            return false;
        if (Math.Abs(d) < Math.Abs(c))
        {
            var w = d / c;
            var den = c + w * d;
            if (double.IsNaN(den) || den == 0)
                return false;
            (re, im) = (1 / den, -w / den);
            return true;
        }
        if (d == 0)
            return false;
        var v = c / d;
        var denominator = d + v * c;
        if (double.IsNaN(denominator) || denominator == 0)
            return false;
        (re, im) = (v / denominator, -1 / denominator);
        return true;
    }

    /// <summary>1 over c + di by the conjugate: (c − di)/(c² + d²).</summary>
    static bool InverseByConjugate(double c, double d, out double re, out double im)
    {
        var den = c * c + d * d;
        (re, im) = (c / den, -d / den);
        return !double.IsNaN(re) && !double.IsNaN(im);
    }

    /// <summary>
    /// IMSINH: sinh x cos y + i cosh x sin y, sinh and cosh as the C library takes them; of a real number no number
    /// where e^x overflows (measured: IMSINH("709,79") is #NUM!, "709,79+i" "-4,89200773942947E+307+...").
    /// </summary>
    public static bool Sinh(double x, double y, out double re, out double im)
    {
        if (y == 0 && Math.Abs(x) > LogLargest)
        {
            re = im = double.NaN;
            return true;
        }
        (re, im) = (LibrarySinh(x) * NewCos(y), LibraryCosh(x) * NewSin(y));
        return true;
    }

    /// <summary>IMCOSH: cosh x cos y + i sinh x sin y, the same way.</summary>
    public static bool Cosh(double x, double y, out double re, out double im)
    {
        if (y == 0 && Math.Abs(x) > LogLargest)
        {
            re = im = double.NaN;
            return true;
        }
        (re, im) = (LibraryCosh(x) * NewCos(y), LibrarySinh(x) * NewSin(y));
        return true;
    }

    /// <summary>
    /// IMTAN by Kahan's algorithm (tan z = −i tanh(iz)): t = tan x, s = sinh(−y), β = s(1 + t²), d = 1 + βs; the result
    /// t/d − i √(1 + s²) β/d, and ±i where 2y is beyond reach or d overflows.
    /// </summary>
    public static bool Tan(double x, double y, out double re, out double im)
    {
        if (Beyond(2 * y))
        {
            (re, im) = (0, y > 0 ? 1 : -1);
            return true;
        }
        var t = NewTan(x);
        var s = ComplexMath.Sinh(-y);
        var beta = s * (1 + t * t);
        var d = 1 + beta * s;
        if (double.IsInfinity(d))
        {
            (re, im) = (0, y > 0 ? 1 : -1);
            return true;
        }
        (re, im) = (t / d, -(Math.Sqrt(1 + s * s) * beta / d));
        return true;
    }

    /// <summary>
    /// IMCOT: of a real number 1/tan x, 0 from 2^27 on (measured: IMCOT("134217728") is "0"); else
    /// (sin 2x − i sinh 2y)/(cosh 2y − cos 2x), whose difference loses digits near 0 as Excel's does (measured:
    /// IMCOT("1E-5i") is "-99999,9917326303i"), ∓i where 2y is beyond reach.
    /// </summary>
    public static bool Cot(double x, double y, out double re, out double im)
    {
        if (y == 0)
        {
            if (Math.Abs(x) >= 134217728)
            {
                re = im = 0;
                return true;
            }
            return Inverse(NewTan(x), 0, out re, out im);
        }
        if (Beyond(2 * y))
        {
            (re, im) = (0, y > 0 ? -1 : 1);
            return true;
        }
        var den = DkCosh(2 * y) - TwiceCos(x);
        (re, im) = (TwiceSin(x) / den, -DkSinh(2 * y) / den);
        return true;
    }

    /// <summary>cos(x + yi) as the newer functions take it.</summary>
    static (double, double) CosOf(double x, double y) => (NewCos(x) * ComplexMath.Cosh(y), -NewSin(x) * ComplexMath.Sinh(y));

    /// <summary>IMSEC: 1/cos z by Smith's division; 0 where y is beyond reach.</summary>
    public static bool Sec(double x, double y, out double re, out double im)
    {
        if (Beyond(y))
        {
            re = im = 0;
            return true;
        }
        var (c, d) = CosOf(x, y);
        return Inverse(c, d, out re, out im);
    }

    /// <summary>
    /// IMCSC: of a real number 1/sin x; else 2(sin x cosh y − i cos x sinh y)/(cosh 2y − cos 2x), the denominator taken as
    /// (cosh 2y − 1) + 2 sin² x, which keeps the digits of the cosine that IMCOT loses (measured: IMCSC("1E-5+2E-5i") is
    /// "19999,9986799542-39999,9973532416i", 64 of 74 such values asked against at most 61 for the plain difference);
    /// where 2y is beyond reach 1/sin z by Smith's division (measured: IMCSC("709i") is "-2,43356150124685E-308i"); 0
    /// where y is beyond reach.
    /// </summary>
    public static bool Csc(double x, double y, out double re, out double im)
    {
        if (Beyond(y))
        {
            re = im = 0;
            return true;
        }
        if (y == 0)
            return Inverse(NewSin(x), 0, out re, out im);
        var sin = NewSin(x);
        if (Beyond(2 * y))
            return Inverse(sin * DkCosh(y), NewCos(x) * DkSinh(y), out re, out im);
        var den = DkCosh(2 * y) - 1 + 2 * sin * sin;
        (re, im) = (2 * sin * DkCosh(y) / den, -2 * NewCos(x) * DkSinh(y) / den);
        return true;
    }

    /// <summary>IMSECH: 1/cosh z by Smith's division; 0 where x is beyond reach.</summary>
    public static bool Sech(double x, double y, out double re, out double im)
    {
        if (Beyond(x))
        {
            re = im = 0;
            return true;
        }
        return Inverse(LibraryCosh(x) * NewCos(y), LibrarySinh(x) * NewSin(y), out re, out im);
    }

    /// <summary>
    /// IMCSCH: of a real number 1/sinh x (measured: IMCSCH("1E-300") is "1E+300"), else 1/sinh z by the conjugate; 0
    /// where x is beyond reach. Where 2x is beyond reach Excel answers with the opposite sign, −1/sinh z (measured:
    /// IMCSCH("354,5+i") is "1,19199101546952E-154-1,85641601521147E-154i", "354,5000001+i"
    /// "-1,1919908962704E-154+1,85641582956984E-154i", "-354,0000001+i" and "400+3i" likewise turned, "355" not).
    /// </summary>
    public static bool Csch(double x, double y, out double re, out double im)
    {
        if (Beyond(x))
        {
            re = im = 0;
            return true;
        }
        if (y == 0)
            return Inverse(ComplexMath.Sinh(x), 0, out re, out im);
        if (Beyond(2 * x))
        {
            if (!Inverse(ComplexMath.Sinh(x) * NewCos(y), ComplexMath.Cosh(x) * NewSin(y), out re, out im))
                return false;
            (re, im) = (-re, -im);
            return true;
        }
        return InverseByConjugate(ComplexMath.Sinh(x) * NewCos(y), ComplexMath.Cosh(x) * NewSin(y), out re, out im);
    }
}
