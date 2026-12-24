using System.Globalization;
using System.Numerics;

namespace FreeSlate.Mashup;

/// <summary>The functions of numbers and of logical values.</summary>
static class NumberLibrary
{
    /// <summary>What becomes of a number in the middle between two others (<c>RoundingMode.Type</c>).</summary>
    enum Rounding { Up, Down, AwayFromZero, TowardZero, ToEven }

    public static void Add(LibraryBuilder to)
    {
        to.Choices("RoundingMode", "Up", "Down", "AwayFromZero", "TowardZero", "ToEven");
        to.Choices("Precision", "Double", "Decimal");
        to.Value("Number.PI", MNumber.Of(Math.PI));
        to.Value("Number.E", MNumber.Of(Math.E));
        to.Value("Number.Epsilon", MNumber.Of(double.Epsilon));
        to.Value("Number.NaN", MNumber.Of(double.NaN));
        to.Value("Number.PositiveInfinity", MNumber.Of(double.PositiveInfinity));
        to.Value("Number.NegativeInfinity", MNumber.Of(double.NegativeInfinity));

        // --- From other values.
        to.Function("Number.From", "(value as any, optional culture as nullable text) as nullable number", c => From(c.Engine, c[0], c.Culture(1)));
        to.Function("Number.FromText", "(text as nullable text, optional culture as nullable text) as nullable number", c => From(c.Engine, c[0], c.Culture(1)));
        to.Function("Number.ToText", "(number as nullable number, optional format as nullable text, optional culture as nullable text) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            try
            {
                return MText.Of(NumberWriter.Write((MNumber)c[0], c.TextOrNull(1) ?? "", c.CultureOrUsual(2).Numbers));
            }
            catch (FormatException wrong)
            {
                throw MException.Expression(wrong.Message, c[1]);
            }
        });
        Bounded("Int64", long.MinValue, long.MaxValue);
        Bounded("Int32", int.MinValue, int.MaxValue);
        Bounded("Int16", short.MinValue, short.MaxValue);
        Bounded("Int8", sbyte.MinValue, sbyte.MaxValue);
        Bounded("Byte", byte.MinValue, byte.MaxValue);
        to.Function("Double.From", "(value as any, optional culture as nullable text) as nullable Double.Type", c => From(c.Engine, c[0], c.Culture(1)) is MNumber number ? MNumber.Of(number.Double) : MNull.Value);
        to.Function("Single.From", "(value as any, optional culture as nullable text) as nullable Single.Type", c => From(c.Engine, c[0], c.Culture(1)) is MNumber number ? MNumber.Of((double)(float)number.Double) : MNull.Value);
        to.Function("Decimal.From", "(value as any, optional culture as nullable text) as nullable Decimal.Type", c =>
            From(c.Engine, c[0], c.Culture(1)) is not MNumber number ? MNull.Value : number.TryDecimal(out var exact) ? MNumber.Of(exact) : throw MException.Expression("The number is too large for a decimal.", number));
        to.Function("Currency.From", "(value as any, optional culture as nullable text, optional roundingMode as nullable number) as nullable Currency.Type", c =>
        {
            if (From(c.Engine, c[0], c.Culture(1)) is not MNumber number)
                return MNull.Value;
            if (!number.TryDecimal(out var exact) || (exact = Rounded(exact, 4, RoundingOf(c, 2))) is < -922337203685477.5808m or > 922337203685477.5807m)
                throw MException.Expression("The number is too large for a sum of money.", c.Self);
            // Nothing, where it came of a number below it or of half a unit, is Excel's -0 (measured with 1 / x).
            return MNumber.Of(exact == 0 && number.Double is < 0 or 0.00005 ? decimal.Negate(Math.Abs(exact)) : exact);
        });
        // Shares are decimals (measured: a third is 0.333333333333333, and 1e300 has none).
        to.Function("Percentage.From", "(value as any, optional culture as nullable text) as nullable Percentage.Type", c =>
            From(c.Engine, c[0], c.Culture(1)) is not MNumber number ? MNull.Value : number.TryDecimal(out var exact) ? MNumber.Of(exact) : throw MException.Expression("The number is too large for a decimal.", number));

        // --- Arithmetic.
        Exact("Number.Abs", Math.Abs, Math.Abs);
        to.Function("Number.Sign", "(number as nullable number) as nullable Int32.Type", c => c[0] is not MNumber number ? MNull.Value : double.IsNaN(number.Double) ? throw MException.Expression("What is no number has no sign.", number) : MNumber.Of(Math.Sign(number.Double)));
        Two("Number.Mod", "(number as nullable number, divisor as nullable number, optional precision as nullable number) as nullable number", (a, b) => a % b, decimal.Remainder);
        Two("Number.IntegerDivide", "(number1 as nullable number, number2 as nullable number, optional precision as nullable number) as nullable number", (a, b) => b == 0 || !double.IsFinite(a) ? double.NaN : Math.Truncate(a / b), (a, b) => decimal.Truncate(a / b));
        to.Function("Number.Power", "(number as nullable number, power as nullable number) as nullable number", c => Both(c, (a, b) => a == 0 && b == 0 ? double.NaN : Math.Pow(a, b)));
        One("Number.Sqrt", Math.Sqrt);
        One("Number.Exp", Math.Exp);
        One("Number.Ln", Math.Log);
        to.Function("Number.Log", "(number as nullable number, optional base as nullable number) as nullable number",
            c => c[0] is not MNumber number ? MNull.Value : MNumber.Of(c[1] is not MNumber other ? Math.Log(number.Double) : other.Double == 10 ? Math.Log10(number.Double) : Math.Log(number.Double, other.Double)));
        One("Number.Log10", Math.Log10);
        to.Function("Number.Factorial", "(number as nullable number) as nullable number", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            // From the largest on, which counts in the last digits.
            var product = 1.0;
            for (var i = Count(c[0]); i > 1 && !double.IsInfinity(product); i--)
                product *= i;
            return MNumber.Of(product);
        });
        to.Function("Number.Combinations", "(setSize as nullable number, combinationSize as nullable number) as nullable number", c =>
        {
            if (!c.Has(0) || !c.Has(1))
                return MNull.Value;
            var (n, k) = (Count(c[0]), Count(c[1]));
            if (k > n)
                return MNumber.Zero;
            k = Math.Min(k, n - k);
            var result = 1.0;
            for (var i = 1.0; i <= k && !double.IsInfinity(result); i++)
                result = result * (n - k + i) / i;
            return MNumber.Of(Math.Round(result));
        });
        to.Function("Number.Permutations", "(setSize as nullable number, permutationSize as nullable number) as nullable number", c =>
        {
            if (!c.Has(0) || !c.Has(1))
                return MNull.Value;
            var (n, k) = (Count(c[0]), Count(c[1]));
            if (k > n)
                return MNumber.Zero;
            var result = 1.0;
            for (var i = 0.0; i < k && !double.IsInfinity(result); i++)
                result *= n - i;
            return MNumber.Of(result);
        });
        // What stands behind the point does not count: 4.5 is even.
        to.Function("Number.IsEven", "(number as number) as logical", c => MLogical.Of(Math.Truncate(c.Number(0)) % 2 == 0));
        to.Function("Number.IsOdd", "(number as number) as logical", c => MLogical.Of(Math.Abs(Math.Truncate(c.Number(0)) % 2) == 1));
        to.Function("Number.IsNaN", "(number as number) as logical", c => MLogical.Of(double.IsNaN(c.Number(0))));

        // --- Angles.
        One("Number.Sin", x => Turned(x) is { } angle ? angle.Sine(0) : x);
        One("Number.Cos", x => Turned(x) is { } angle ? angle.Sine(1) : x);
        One("Number.Tan", x => Turned(x) is { } angle ? angle.Tangent : x);
        One("Number.Asin", Math.Asin);
        One("Number.Acos", Math.Acos);
        One("Number.Atan", Math.Atan);
        One("Number.Sinh", Math.Sinh);
        One("Number.Cosh", Math.Cosh);
        One("Number.Tanh", Math.Tanh);
        to.Function("Number.Atan2", "(y as nullable number, x as nullable number) as nullable number", c => Both(c, Math.Atan2));

        // --- Bits.
        Bits("Number.BitwiseAnd", (a, b) => a & b);
        Bits("Number.BitwiseOr", (a, b) => a | b);
        Bits("Number.BitwiseXor", (a, b) => a ^ b);
        Bits("Number.BitwiseShiftLeft", (a, b) => a << (int)(b & 63));
        Bits("Number.BitwiseShiftRight", (a, b) => a >> (int)(b & 63));
        to.Function("Number.BitwiseNot", "(number as any) as any", c => c.Has(0) ? MNumber.Of(~Whole(c[0])) : MNull.Value);

        // --- Rounding.
        to.Function("Number.Round", "(number as nullable number, optional digits as nullable number, optional roundingMode as nullable number) as nullable number", c => Round(c, RoundingOf(c, 2)));
        // A zero keeps the sign of what was rounded to it, but not here (measured: -0.5 becomes 0, by RoundTowardZero -0).
        Direction("Number.RoundUp", n => decimal.Ceiling(n) is var up && up == 0 ? 0 : up, Math.Ceiling);
        Direction("Number.RoundDown", decimal.Floor, Math.Floor);
        Direction("Number.RoundTowardZero", decimal.Truncate, Math.Truncate);
        Direction("Number.RoundAwayFromZero", n => n < 0 ? decimal.Floor(n) : decimal.Ceiling(n), n => n < 0 ? Math.Floor(n) : Math.Ceiling(n));

        to.Function("Number.Random", "() as number", c => MNumber.Of(c.Engine.Answers.Random.NextDouble()));
        to.Function("Number.RandomBetween", "(bottom as number, top as number) as number", c =>
            c.Number(0) <= c.Number(1) ? MNumber.Of(c.Number(0) + c.Engine.Answers.Random.NextDouble() * (c.Number(1) - c.Number(0))) : throw MException.Expression("The least number is larger than the most.", c[1]));

        // --- Logical values.
        to.Function("Logical.From", "(value as any) as nullable logical", c => c[0] switch
        {
            MNull or MLogical => c[0],
            MNumber number => MLogical.Of(number.Double != 0),
            MText text => Logical(text),
            _ => throw MException.Format("The value cannot be made a logical one.", c[0]),
        });
        to.Function("Logical.FromText", "(text as nullable text) as nullable logical", c => c[0] is MText text ? Logical(text) : MNull.Value);
        to.Function("Logical.ToText", "(logicalValue as nullable logical) as nullable text", c => c[0] is MLogical logical ? MText.Of(logical.IsTrue ? "true" : "false") : MNull.Value);

        void One(string name, Func<double, double> function) =>
            to.Function(name, "(number as nullable number) as nullable number", c => c[0] is MNumber number ? MNumber.Of(function(number.Double)) : MNull.Value);

        void Exact(string name, Func<double, double> function, Func<decimal, decimal> exact) =>
            to.Function(name, "(number as nullable number) as nullable number",
                c => c[0] is not MNumber number ? MNull.Value : !number.IsReal && number.TryDecimal(out var kept) ? MNumber.Of(exact(kept)) : MNumber.Of(function(number.Double)));

        void Two(string name, string signature, Func<double, double, double> function, Func<decimal, decimal, decimal> exact) => to.Function(name, signature, c =>
        {
            if (c[0] is not MNumber a || c[1] is not MNumber b)
                return MNull.Value;
            return ValueLibrary.IsDecimal(c[2]) && a.TryDecimal(out var x) && b.TryDecimal(out var y) && y != 0 ? MNumber.Of(exact(x, y)) : MNumber.Of(function(a.Double, b.Double));
        });

        void Bits(string name, Func<long, long, long> function) =>
            to.Function(name, "(number1 as nullable number, number2 as nullable number) as nullable number", c => c.Has(0) && c.Has(1) ? MNumber.Of(function(Whole(c[0]), Whole(c[1]))) : MNull.Value);

        void Direction(string name, Func<decimal, decimal> exact, Func<double, double> function) =>
            to.Function(name, "(number as nullable number, optional digits as nullable number) as nullable number", c =>
            {
                if (c[0] is not MNumber number)
                    return MNull.Value;
                var digits = PlacesOf(c);
                if (!number.TryDecimal(out var value))
                    return MNumber.Of(function(number.Double));
                var scale = Power(digits);
                return MNumber.Of(digits < 0 ? exact(value / scale) * scale : Math.Abs(value) > decimal.MaxValue / scale ? value : exact(value * scale) / scale);
            });

        void Bounded(string name, long least, long most) =>
            to.Function(name + ".From", $"(value as any, optional culture as nullable text, optional roundingMode as nullable number) as nullable {name}.Type", c =>
            {
                if (From(c.Engine, c[0], c.Culture(1)) is not MNumber number)
                    return MNull.Value;
                if (!number.TryDecimal(out var exact))
                    throw MException.Expression($"The number lies outside of what {name} holds.", number);
                if ((exact = Rounded(exact, 0, RoundingOf(c, 2))) < least || exact > most)
                    throw MException.Expression($"The number lies outside of what {name} holds.", MNumber.Of(exact));
                return MNumber.Of((long)exact);
            });
    }

    static MValue Both(Call call, Func<double, double, double> function) => call[0] is MNumber a && call[1] is MNumber b ? MNumber.Of(function(a.Double, b.Double)) : MNull.Value;

    static long Whole(MValue value) => (value as MNumber ?? throw MException.NotOfType(value, MType.Number)).TryWhole(out var whole) ? whole : throw MException.Expression("The number is no whole one of 64 bits.", value);

    /// <summary>A number that counts something: a whole one from 0 on.</summary>
    static double Count(MValue value) =>
        ((MNumber)value).Double is >= 0 and var number && Math.Floor(number) == number ? number : throw MException.Expression("The number is no whole one from 0 on.", value);

    static MValue Logical(MText text)
    {
        var word = text.Text.AsSpan().Trim();
        return word.IsEmpty ? MNull.Value : word.Equals("true", StringComparison.OrdinalIgnoreCase) ? MLogical.True : word.Equals("false", StringComparison.OrdinalIgnoreCase) ? MLogical.False
            : throw MException.Expression("The text is no logical value.", text);
    }

    // --- Angles ---------------------------------------------------------------------------------------------------

    /// <summary>
    /// An angle without its quarter turns, from -45 to 45 degrees, and how many of them there were. Excel's evaluator
    /// leaves this to the processor, which knows pi to 66 bits: the sine of the double next to pi is therefore
    /// 1.2246063538223773E-16 (measured), and an angle of 2 to the power of 63 and more is given back as it is (null here).
    /// </summary>
    static TurnedAngle? Turned(double angle)
    {
        if (!double.IsFinite(angle))
            return new TurnedAngle(double.NaN, 0, 0);
        if (Math.Abs(angle) >= 9.2233720368547758E18)
            return null;
        if (Math.Abs(angle) < Math.PI / 4)
            return new TurnedAngle(angle, 0, 0);
        // Whole numbers of 2 to the power of -119: a double from 0.78 on ends before them, and so does a quarter turn.
        var bits = BitConverter.DoubleToInt64Bits(angle);
        var exact = (new BigInteger(bits & 0xFFFFFFFFFFFFF | 0x10000000000000) << (int)((bits >> 52 & 0x7FF) - 1075 + Places)) * Math.Sign(angle);
        var turns = BigInteger.Divide(2 * exact + Math.Sign(angle) * QuarterTurn, 2 * QuarterTurn);
        var rest = exact - turns * QuarterTurn;
        var high = (double)rest;
        return new TurnedAngle(Math.ScaleB(high, -Places), Math.ScaleB((double)(rest - new BigInteger(high)), -Places), (int)((turns % 4 + 4) % 4));
    }

    /// <summary>
    /// An angle of at most 45 degrees, as a double and what is left of it, and quarter turns. The functions are worked out
    /// to twice the digits of a double and then rounded, as the processor's own round what they know to 64 bits: the cosine
    /// of 1 lies so near the middle between two doubles that less would give the wrong one.
    /// </summary>
    readonly record struct TurnedAngle(double High, double Low, int Quarters)
    {
        /// <summary>The sine of the angle so many quarter turns on.</summary>
        public double Sine(int further)
        {
            if (double.IsNaN(High))
                return High;
            var value = Series((Quarters + further & 1) == 0 ? 1 : 0).High;
            return (Quarters + further & 2) == 0 ? value : -value;
        }

        public double Tangent
        {
            get
            {
                if (double.IsNaN(High))
                    return High;
                var (up, down) = (Series(1), Series(0));
                return (Quarters & 1) == 0 ? up.Over(down) : -down.Over(up);
            }
        }

        /// <summary>The sums x - x³/3! + x⁵/5! … (from 1 on) and 1 - x²/2! + x⁴/4! … (from 0 on), the sine and the cosine.</summary>
        Sum Series(int from)
        {
            var angle = new Sum(High, Low);
            var square = angle.Times(angle);
            var term = from == 1 ? angle : new Sum(1, 0);
            var all = term;
            for (var n = from + 1; Math.Abs(term.High) > 1e-34 * Math.Abs(all.High); n += 2)
            {
                term = term.Times(square).Over(-(double)(n * (n + 1)));
                all = all.Plus(term);
            }
            return all;
        }
    }

    /// <summary>A number as the sum of two doubles, the second less than the last digit of the first.</summary>
    readonly record struct Sum(double High, double Low)
    {
        /// <summary>Two doubles and what their sum loses when it is rounded.</summary>
        static Sum Of(double a, double b)
        {
            var sum = a + b;
            var part = sum - a;
            return new Sum(sum, a - (sum - part) + (b - part));
        }

        public Sum Plus(Sum other)
        {
            var high = Of(High, other.High);
            return Of(high.High, high.Low + Low + other.Low);
        }

        public Sum Times(Sum other)
        {
            var high = High * other.High;
            return Of(high, Math.FusedMultiplyAdd(High, other.High, -high) + High * other.Low + Low * other.High);
        }

        public Sum Over(double divisor)
        {
            var high = High / divisor;
            return Of(high, (Math.FusedMultiplyAdd(-high, divisor, High) + Low) / divisor);
        }

        public double Over(Sum divisor)
        {
            var high = High / divisor.High;
            return high + (Math.FusedMultiplyAdd(-high, divisor.High, High) + Low - high * divisor.Low) / divisor.High;
        }
    }

    const int Places = 119;

    /// <summary>Half of pi: 66 bits of pi, C90FDAA22168C234C in base sixteen, whose last digit is the 66th place behind the point.</summary>
    static readonly BigInteger QuarterTurn = BigInteger.Parse("0C90FDAA22168C234C", NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture) << Places - 67;

    /// <summary>A value as a number: dates as days since the end of 1899, durations as days, logical values as 1 and 0.</summary>
    public static MValue From(MashupEngine engine, MValue value, MCulture culture) => value switch
    {
        MNull or MNumber => value,
        MText text => DateLibrary.IsBlank(text) ? MNull.Value : NumberReader.Read(text.Text, culture),
        MLogical logical => MNumber.Of(logical.IsTrue ? 1 : 0),
        MDate date => Days(date.Start, value),
        MDateTime moment => Days(moment.Moment, value),
        MDateTimeZone moment => Days(DateLibrary.Local(engine, moment).DateTime, value),
        MTime time => MNumber.Of(DateLibrary.Total(time.SinceMidnight, TimeSpan.TicksPerDay)),
        MDuration duration => MNumber.Of(DateLibrary.Total(duration.Length, TimeSpan.TicksPerDay)),
        _ => throw MException.Format("The value cannot be made a number.", value),
    };

    /// <summary>A moment as the days since the end of 1899; there are numbers for the years from 100 on.</summary>
    static MNumber Days(DateTime moment, MValue value) => moment.Year >= 100 ? MNumber.Of(moment.ToOADate()) : throw MException.Expression("No number stands for so early a date.", value);

    // --- Rounding -------------------------------------------------------------------------------------------------

    static Rounding RoundingOf(Call call, int parameter) =>
        !call.Has(parameter) ? Rounding.ToEven : call.Whole(parameter) is var mode and >= 0 and <= 4 ? (Rounding)mode : throw MException.Expression("The number stands for no way to round.", call[parameter]);

    /// <summary>Places behind the point; those of a fraction count as many as are whole.</summary>
    static int PlacesOf(Call call) => (int)Math.Clamp(Math.Truncate(call.Number(1, 0)), -100, 100);

    static decimal Power(int places)
    {
        var power = 1m;
        for (var i = 0; i < Math.Min(Math.Abs(places), 28); i++)
            power *= 10;
        return power;
    }

    static decimal Rounded(decimal value, int places, Rounding mode)
    {
        var way = mode switch
        {
            Rounding.AwayFromZero => MidpointRounding.AwayFromZero,
            Rounding.ToEven => MidpointRounding.ToEven,
            _ => MidpointRounding.ToEven,
        };
        if (mode is not (Rounding.Up or Rounding.Down or Rounding.TowardZero))
            return Scaled(value, places, v => decimal.Round(v, way));
        return Scaled(value, places, v =>
        {
            var below = decimal.Floor(v);
            var part = v - below;
            var up = part > 0.5m || part == 0.5m && (mode == Rounding.Up || mode == Rounding.TowardZero && v < 0);
            return up ? below + 1 : below;
        });
    }

    static decimal Scaled(decimal value, int places, Func<decimal, decimal> round)
    {
        if (places >= 28)
            return value;
        var scale = Power(places);
        if (places < 0)
            return places < -28 ? 0 : round(value / scale) * scale;
        // Digits before the point beyond what is left for those behind it: nothing to round.
        return Math.Abs(value) > decimal.MaxValue / scale ? value : round(value * scale) / scale;
    }

    static MValue Round(Call call, Rounding mode)
    {
        if (call[0] is not MNumber number)
            return MNull.Value;
        var places = PlacesOf(call);
        if (!number.TryDecimal(out var value))
            return number;
        return MNumber.Of(Rounded(value, places, mode));
    }
}
