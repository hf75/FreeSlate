using System.Globalization;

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
        to.Function("Number.From", "(value as any, optional culture as nullable text) as nullable number", c => From(c[0], c.Culture(1)));
        to.Function("Number.FromText", "(text as nullable text, optional culture as nullable text) as nullable number", c => c.Has(0) ? NumberReader.Read(c.Text(0), c.Culture(1)) : MNull.Value);
        to.Function("Number.ToText", "(number as nullable number, optional format as nullable text, optional culture as nullable text) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            try
            {
                return MText.Of(NumberWriter.Write((MNumber)c[0], c.TextOrNull(1) ?? "", c.Culture(2).Numbers));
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
        to.Function("Double.From", "(value as any, optional culture as nullable text) as nullable number", c => From(c[0], c.Culture(1)) is MNumber number ? MNumber.Of(number.Double) : MNull.Value);
        to.Function("Single.From", "(value as any, optional culture as nullable text) as nullable number", c => From(c[0], c.Culture(1)) is MNumber number ? MNumber.Of((double)(float)number.Double) : MNull.Value);
        to.Function("Decimal.From", "(value as any, optional culture as nullable text) as nullable number", c =>
            From(c[0], c.Culture(1)) is not MNumber number ? MNull.Value : number.TryDecimal(out var exact) ? MNumber.Of(exact) : throw MException.Expression("The number is too large for a decimal.", number));
        to.Function("Currency.From", "(value as any, optional culture as nullable text, optional roundingMode as nullable number) as nullable number", c =>
        {
            if (From(c[0], c.Culture(1)) is not MNumber number)
                return MNull.Value;
            if (!number.TryDecimal(out var exact) || (exact = Rounded(exact, 4, RoundingOf(c, 2))) is < -922337203685477.5808m or > 922337203685477.5807m)
                throw MException.Expression("The number is too large for a sum of money.", number);
            return MNumber.Of(exact);
        });
        to.Function("Percentage.From", "(value as any, optional culture as nullable text) as nullable number", c => From(c[0], c.Culture(1)));

        // --- Arithmetic.
        Exact("Number.Abs", Math.Abs, Math.Abs);
        to.Function("Number.Sign", "(number as nullable number) as nullable number", c => c[0] is not MNumber number ? MNull.Value : double.IsNaN(number.Double) ? number : MNumber.Of(Math.Sign(number.Double)));
        Two("Number.Mod", "(number as nullable number, divisor as nullable number, optional precision as nullable number) as nullable number", Math.IEEERemainder, (a, b) => decimal.Remainder(a, b));
        Two("Number.IntegerDivide", "(number1 as nullable number, number2 as nullable number, optional precision as nullable number) as nullable number", (a, b) => Math.Truncate(a / b), (a, b) => decimal.Truncate(a / b));
        to.Function("Number.Power", "(number as nullable number, power as nullable number) as nullable number", c => Both(c, Math.Pow));
        One("Number.Sqrt", Math.Sqrt);
        One("Number.Exp", Math.Exp);
        One("Number.Ln", Math.Log);
        to.Function("Number.Log", "(number as nullable number, optional base as nullable number) as nullable number",
            c => c[0] is not MNumber number ? MNull.Value : MNumber.Of(c[1] is MNumber other ? Math.Log(number.Double, other.Double) : Math.Log(number.Double)));
        One("Number.Log10", Math.Log10);
        One("Number.Factorial", n =>
        {
            if (n < 0)
                return double.NaN;
            var product = 1.0;
            for (var i = 2; i <= n && !double.IsInfinity(product); i++)
                product *= i;
            return product;
        });
        to.Function("Number.Combinations", "(setSize as nullable number, combinationSize as nullable number) as nullable number", c => Both(c, (n, k) =>
        {
            (n, k) = (Math.Truncate(n), Math.Truncate(k));
            if (k > n || k < 0)
                return 0;
            k = Math.Min(k, n - k);
            var result = 1.0;
            for (var i = 1; i <= k; i++)
                result = result * (n - k + i) / i;
            return Math.Round(result);
        }));
        to.Function("Number.Permutations", "(setSize as nullable number, permutationSize as nullable number) as nullable number", c => Both(c, (n, k) =>
        {
            (n, k) = (Math.Truncate(n), Math.Truncate(k));
            if (k > n || k < 0)
                return 0;
            var result = 1.0;
            for (var i = 0; i < k && !double.IsInfinity(result); i++)
                result *= n - i;
            return result;
        }));
        to.Function("Number.IsEven", "(number as number) as logical", c => MLogical.Of(Math.IEEERemainder(c.Number(0), 2) == 0));
        to.Function("Number.IsOdd", "(number as number) as logical", c => MLogical.Of(Math.Abs(Math.IEEERemainder(c.Number(0), 2)) == 1));
        to.Function("Number.IsNaN", "(number as number) as logical", c => MLogical.Of(double.IsNaN(c.Number(0))));

        // --- Angles.
        One("Number.Sin", Math.Sin);
        One("Number.Cos", Math.Cos);
        One("Number.Tan", Math.Tan);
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
        Bits("Number.BitwiseShiftLeft", (a, b) => b is < 0 or > 63 ? 0 : a << (int)b);
        Bits("Number.BitwiseShiftRight", (a, b) => b is < 0 or > 63 ? 0 : a >> (int)b);
        to.Function("Number.BitwiseNot", "(number as any) as any", c => c.Has(0) ? MNumber.Of(~Whole(c[0])) : MNull.Value);

        // --- Rounding.
        to.Function("Number.Round", "(number as nullable number, optional digits as nullable number, optional roundingMode as nullable number) as nullable number", c => Round(c, RoundingOf(c, 2)));
        Direction("Number.RoundUp", decimal.Ceiling, Math.Ceiling);
        Direction("Number.RoundDown", decimal.Floor, Math.Floor);
        Direction("Number.RoundTowardZero", decimal.Truncate, Math.Truncate);
        Direction("Number.RoundAwayFromZero", n => n < 0 ? decimal.Floor(n) : decimal.Ceiling(n), n => n < 0 ? Math.Floor(n) : Math.Ceiling(n));

        to.Function("Number.Random", "() as number", _ => MNumber.Of(Random.Shared.NextDouble()));
        to.Function("Number.RandomBetween", "(bottom as number, top as number) as number", c => MNumber.Of(c.Number(0) + Random.Shared.NextDouble() * (c.Number(1) - c.Number(0))));

        // --- Logical values.
        to.Function("Logical.From", "(value as any) as nullable logical", c => c[0] switch
        {
            MNull or MLogical => c[0],
            MNumber number => MLogical.Of(number.Double != 0),
            MText text => Logical(text),
            _ => throw MException.Expression("The value cannot be made a logical one.", c[0]),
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
                var digits = Places(c);
                if (!number.TryDecimal(out var value))
                    return MNumber.Of(function(number.Double));
                var scale = Power(digits);
                return MNumber.Of((double)(digits >= 0 ? exact(value * scale) / scale : exact(value / scale) * scale));
            });

        void Bounded(string name, long least, long most) =>
            to.Function(name + ".From", "(value as any, optional culture as nullable text, optional roundingMode as nullable number) as nullable number", c =>
            {
                if (From(c[0], c.Culture(1)) is not MNumber number)
                    return MNull.Value;
                if (!number.TryDecimal(out var exact) || (exact = Rounded(exact, 0, RoundingOf(c, 2))) < least || exact > most)
                    throw MException.Expression($"The number lies outside of what {name} holds.", number);
                return MNumber.Of((long)exact);
            });
    }

    static MNumber Both(MNumber a, MNumber b, Func<double, double, double> function) => MNumber.Of(function(a.Double, b.Double));

    static MValue Both(Call call, Func<double, double, double> function) => call[0] is MNumber a && call[1] is MNumber b ? Both(a, b, function) : MNull.Value;

    static long Whole(MValue value) => ((MNumber)value).TryWhole(out var whole) ? whole : throw MException.Expression("The number is no whole one of 64 bits.", value);

    static MValue Logical(MText text) =>
        text.Text.Equals("true", StringComparison.OrdinalIgnoreCase) ? MLogical.True : text.Text.Equals("false", StringComparison.OrdinalIgnoreCase) ? MLogical.False
            : throw MException.Format("The text is no logical value.", text);

    /// <summary>A value as a number: dates as days since the end of 1899, durations as days, logical values as 1 and 0.</summary>
    public static MValue From(MValue value, MCulture culture) => value switch
    {
        MNull or MNumber => value,
        MText text => NumberReader.Read(text.Text, culture),
        MLogical logical => MNumber.Of(logical.IsTrue ? 1 : 0),
        MDate date => MNumber.Of(date.Start.ToOADate()),
        MDateTime moment => MNumber.Of(moment.Moment.ToOADate()),
        MTime time => MNumber.Of(time.SinceMidnight.TotalDays),
        MDuration duration => MNumber.Of(duration.Length.TotalDays),
        _ => throw MException.Expression("The value cannot be made a number.", value),
    };

    // --- Rounding -------------------------------------------------------------------------------------------------

    static Rounding RoundingOf(Call call, int parameter) =>
        !call.Has(parameter) ? Rounding.ToEven : call.Whole(parameter) is var mode and >= 0 and <= 4 ? (Rounding)mode : throw MException.Expression("The number stands for no way to round.", call[parameter]);

    static int Places(Call call) => call.Whole(1, 0);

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
        var places = Places(call);
        if (!number.TryDecimal(out var value))
            return number;
        var rounded = Rounded(value, places, mode);
        return number.IsReal ? MNumber.Of((double)rounded) : MNumber.Of(rounded);
    }
}
