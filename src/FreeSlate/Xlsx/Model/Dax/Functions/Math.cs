using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.Model.Dax;

// Numbers: rounding, powers, angles, counting (measured, tests/corpus/xlsx/questions/dax/21).
static partial class DaxFunctions
{
    static void AddMath(Dictionary<string, DaxFunction> all)
    {
        // Functions that give 0 for 0 leave a blank a blank; for the others it counts as 0 (measured: COS(BLANK()) is 1, SIN(BLANK()) blank).
        foreach (var name in (ReadOnlySpan<string>)["ASIN", "ASINH", "ATAN", "ATANH", "SIN", "SINH", "TAN", "TANH", "DEGREES", "RADIANS", "SQRT", "SQRTPI"])
            OfSheet(name, true);
        foreach (var name in (ReadOnlySpan<string>)["ACOS", "ACOSH", "ACOT", "ACOTH", "COS", "COSH", "COT", "COTH", "EXP", "FACT"])
            OfSheet(name, false);
        void OfSheet(string name, bool blank) =>
            all.Plain(name, "d number", DaxType.Decimal, (a, run) => blank && a[0].IsBlank ? default : ModelValue.Of(run.Sheet(name, a[0].Number)));

        all.Plain("PI", "", DaxType.Decimal, (_, _) => ModelValue.Of(Math.PI));
        all.Plain("LN", "d number", DaxType.Decimal, (a, _) => Logarithm(a[0], Math.Log));
        all.Plain("LOG10", "d number", DaxType.Decimal, (a, _) => Logarithm(a[0], Math.Log10));
        all.Plain("LOG", "d number, [d base]", DaxType.Decimal, (a, _) =>
        {
            if (a.Length == 1)
                return Logarithm(a[0], Math.Log10);
            var radix = a[1].Number;
            if (!(radix > 0) || radix == 1)
                throw new DaxException(DaxError.Value, "LOG needs a base above zero other than one.");
            return Logarithm(a[0], x => radix == 10 ? Math.Log10(x) : radix == 2 ? Math.Log2(x) : Math.Log(x) / Math.Log(radix));
        });
        all.Plain("POWER", "n number, n power", DaxType.Decimal, (a, run) => Reckoning.Power(a[0], a[1], run));
        all.Plain("RAND", "", DaxType.Decimal, (_, run) => ModelValue.Of(run.Random.NextDouble()));
        all.Plain("RANDBETWEEN", "d bottom, d top", DaxType.Whole, (a, run) =>
        {
            var (low, high) = (Math.Ceiling(a[0].Number), Math.Floor(a[1].Number));
            if (!(low <= high) || Math.Abs(low) >= 9e18 || Math.Abs(high) >= 9e18)
                throw new DaxException(DaxError.Value, "RANDBETWEEN needs a lower number first, with a whole number between the two.");
            return ModelValue.Of(run.Random.NextInt64((long)low, (long)high + 1));
        });

        // These give a number of the type they get; a date or text a decimal one.
        all.Plain("ABS", "n number", Kept, (a, _) => a[0].Kind is ModelValue.DecimalKind or ModelValue.DateKind ? ModelValue.Of(Math.Abs(a[0].Number)) : Keep(a[0], Math.Abs(a[0].Number)));
        all.Plain("EVEN", "n number", Kept, (a, _) => Keep(a[0], Away(a[0].Number / 2) * 2));
        all.Plain("ODD", "n number", Kept, (a, _) => a[0].IsBlank ? ModelValue.Of(1L) : Keep(a[0], Odd(a[0].Number)));
        all.Plain("ROUND", "n number, i digits", Kept, (a, _) => Rounded(a, Rounding.Nearest));
        all.Plain("ROUNDUP", "n number, i digits", Kept, (a, _) => Rounded(a, Rounding.Up));
        all.Plain("ROUNDDOWN", "n number, i digits", Kept, (a, _) => Rounded(a, Rounding.Down));
        all.Plain("TRUNC", "n number, [i digits]", Kept, (a, _) => Rounded(a, Rounding.Down));
        all.Plain("INT", "n number", types => types[0] == DaxType.Currency ? DaxType.Currency : DaxType.Whole, (a, _) => a[0].Kind switch
        {
            0 or ModelValue.WholeKind => a[0],
            ModelValue.MoneyKind => Keep(a[0], Math.Floor(a[0].Number)),
            _ => Conversion.Whole(Math.Floor(Finite(a[0].Number))),
        });

        all.Plain("SIGN", "n number", DaxType.Whole, (a, _) => a[0].IsBlank ? default : ModelValue.Of((long)Math.Sign(Finite(a[0].Number))));
        all.Plain("ISEVEN", "i number", DaxType.Logical, (a, _) => ModelValue.Of((a[0].Whole & 1) == 0));
        all.Plain("ISODD", "i number", DaxType.Logical, (a, _) => ModelValue.Of((a[0].Whole & 1) != 0));
        all.Plain("GCD", "i number, i other, ...", DaxType.Whole, (a, _) => ModelValue.Of(Divisors(a, static (x, y) => Common(x, y))));
        all.Plain("LCM", "i number, i other, ...", DaxType.Whole, (a, _) => ModelValue.Of(Divisors(a, static (x, y) => x == 0 || y == 0 ? 0 : checked(x / Common(x, y) * y))));
        all.Plain("COMBIN", "i number, i chosen", DaxType.Decimal, (a, _) => ModelValue.Of(Choices("COMBIN", a[0].Whole, a[1].Whole)));
        all.Plain("COMBINA", "i number, i chosen", DaxType.Decimal, (a, _) =>
        {
            var (n, k) = (a[0].Whole, a[1].Whole);
            // Chosen again and again: as many as from n + k - 1 different ones; nothing from nothing is one way.
            return ModelValue.Of(n == 0 && k == 0 ? 1 : n is <= 0 or > int.MaxValue || k is < 0 or > int.MaxValue ? Choices("COMBINA", -1, 0) : Choices("COMBINA", n + k - 1, k));
        });
        all.Plain("PERMUT", "i number, i chosen", DaxType.Decimal, (a, run) => ModelValue.Of(run.Sheet("PERMUT", a[0].Whole, a[1].Whole)));
        all.Plain("QUOTIENT", "n numerator, n denominator", DaxType.Whole, (a, _) =>
        {
            var by = a[1].Number;
            if (by == 0)
                throw new DaxException(DaxError.Value, "QUOTIENT cannot divide by zero.");
            return a[0].IsBlank ? default : Conversion.Whole(Math.Truncate(a[0].Number / by));
        });
        all.Plain("MOD", "a number, a divisor", types => types.Contains(DaxType.Currency) ? DaxType.Currency : types.All(t => t is DaxType.Whole or DaxType.Blank) ? DaxType.Whole : DaxType.Decimal, Remainder);

        all.Plain("CEILING", "n number, n significance", Stepped, (a, _) => ToStep(a, Step.Up));
        all.Plain("FLOOR", "n number, n significance", Stepped, (a, _) => ToStep(a, Step.Down));
        all.Plain("MROUND", "n number, n multiple", Stepped, (a, _) => ToStep(a, Step.Nearest));
        all.Plain("ISO.CEILING", "n number, [n significance]", Stepped, (a, _) => ToStep(a, Step.Above));

        // Bits of whole numbers. Written from the documentation of newer engines.
        all.Plain("BITAND", "i number, i other", DaxType.Whole, (a, _) => ModelValue.Of(a[0].Whole & a[1].Whole), true);
        all.Plain("BITOR", "i number, i other", DaxType.Whole, (a, _) => ModelValue.Of(a[0].Whole | a[1].Whole), true);
        all.Plain("BITXOR", "i number, i other", DaxType.Whole, (a, _) => ModelValue.Of(a[0].Whole ^ a[1].Whole), true);
        all.Plain("BITLSHIFT", "i number, i shift", DaxType.Whole, (a, _) => ModelValue.Of(Shifted(a[0].Whole, a[1].Whole)), true);
        all.Plain("BITRSHIFT", "i number, i shift", DaxType.Whole, (a, _) => ModelValue.Of(Shifted(a[0].Whole, -a[1].Whole)), true);

        all.Plain("CURRENCY", "a value", DaxType.Currency, (a, run) => Conversion.To(a[0], DaxType.Currency, run));
        all.Special("CONVERT", "a value, a type", (b, call) =>
        {
            DaxType? to = b.Word(call.Arguments[1]) switch
            {
                "INTEGER" => DaxType.Whole,
                "DOUBLE" => DaxType.Decimal,
                "STRING" => DaxType.Text,
                "BOOLEAN" => DaxType.Logical,
                "CURRENCY" => DaxType.Currency,
                "DATETIME" => DaxType.Date,
                _ => null,
            };
            return ConvertNode.To(b.Scalar(call.Arguments[0]!), to ?? throw Binder.Wrong("CONVERT needs INTEGER, DOUBLE, STRING, BOOLEAN, CURRENCY or DATETIME here.", call.Arguments[1]!));
        }, true);
    }

    /// <summary>The type of a number that is rounded or loses its sign: that of the number; a date or text becomes a decimal number.</summary>
    static DaxType Kept(DaxType[] types) => types[0] switch { DaxType.Currency => DaxType.Currency, DaxType.Whole or DaxType.Blank => DaxType.Whole, _ => DaxType.Decimal };

    /// <summary>
    /// A result in the type of the number it comes from; of a blank a blank. It is worked out as a floating-point number: beyond the largest whole
    /// number is an error (measured: ABS(-9223372036854775807)).
    /// </summary>
    static ModelValue Keep(in ModelValue from, double result) => from.Kind switch
    {
        0 => default,
        ModelValue.WholeKind => Conversion.Whole(result),
        ModelValue.MoneyKind => Conversion.Money(result),
        _ => ModelValue.Of(Finite(result) + 0.0),
    };

    /// <summary>Refuses what is no number or beyond all of them (measured: INT(1/0) is an error).</summary>
    static double Finite(double number) => double.IsFinite(number) ? number : throw new DaxException(DaxError.Value, "The number is infinite, or none.");

    static ModelValue Logarithm(in ModelValue number, Func<double, double> of)
    {
        // Of a blank it is minus infinity, of zero an error (measured).
        if (number.IsBlank)
            return ModelValue.Of(double.NegativeInfinity);
        return number.Number > 0 ? ModelValue.Of(of(number.Number)) : throw new DaxException(DaxError.Value, "Only numbers above zero have a logarithm.");
    }

    /// <summary>The next whole number away from zero.</summary>
    static double Away(double number) => number < 0 ? Math.Floor(number) : Math.Ceiling(number);

    static double Odd(double number)
    {
        if (number == 0)
            return 1;
        var size = Math.Ceiling(Math.Abs(number));
        if (size % 2 == 0)
            size++;
        return number < 0 ? -size : size;
    }

    enum Rounding
    {
        Nearest,
        Up,
        Down,
    }

    static ModelValue Rounded(ReadOnlySpan<ModelValue> a, Rounding how) =>
        a[0].IsBlank ? default : Keep(a[0], Rounded(Finite(a[0].Number), a.Length > 1 ? a[1].Whole : 0, how));

    /// <summary>
    /// A number rounded as it is written in decimals, with fifteen digits: 1.005 to two places is 1.01 although the number kept is a little less, and
    /// 123456789.987654321 to fifteen places loses its last three (measured). Rounding up adds one unit to what rounding down gives, so that
    /// ROUNDUP(2.345,2) is 2.3499999999999996.
    /// </summary>
    static double Rounded(double number, long places, Rounding how)
    {
        if (number == 0)
            return 0;
        var size = Math.Abs(number);
        if (places < -308)
            return how == Rounding.Up ? throw new DaxException(DaxError.Value, "The number is too large.") : 0;
        if (size >= 1e28 || places < -28)
        {
            // Beyond what is kept in decimals.
            if (places >= 0)
                return number;
            var scale = Math.Pow(10, -places);
            var scaled = size / scale;
            var whole = how switch { Rounding.Nearest => Math.Round(scaled, MidpointRounding.AwayFromZero), Rounding.Up => Math.Ceiling(scaled), _ => Math.Floor(scaled) };
            return Finite(Math.CopySign(whole * scale, number));
        }
        var exact = size < 1e-28 ? 0m : (decimal)size;
        double result;
        if (places >= 0)
        {
            var digits = (int)Math.Min(places, 28);
            var down = (double)Math.Round(exact, digits, how == Rounding.Nearest ? MidpointRounding.AwayFromZero : MidpointRounding.ToZero);
            result = how == Rounding.Up && (size < 1e-28 || Math.Round(exact, digits, MidpointRounding.ToZero) != exact) ? down + (double)Power10(-digits) : down;
        }
        else
        {
            var scale = Power10((int)-places);
            var scaled = exact / scale;
            var whole = how == Rounding.Nearest ? Math.Round(scaled, MidpointRounding.AwayFromZero) : decimal.Truncate(scaled);
            if (how == Rounding.Up && whole != scaled)
                whole++;
            result = (double)whole * (double)scale;
        }
        return Math.CopySign(result, number);
    }

    static decimal Power10(int exponent)
    {
        var power = 1m;
        for (var i = Math.Abs(exponent); i > 0; i--)
            power = exponent < 0 ? power / 10 : power * 10;
        return power;
    }

    enum Step
    {
        Up,
        Down,
        Nearest,
        Above,
    }

    /// <summary>The type of a number brought to a multiple of a step: money stays money, else the type of the step.</summary>
    static DaxType Stepped(DaxType[] types) =>
        types[0] == DaxType.Currency ? DaxType.Currency : types.Length == 1 || types[1] is DaxType.Whole or DaxType.Blank ? DaxType.Whole : DaxType.Decimal;

    static ModelValue ToStep(ReadOnlySpan<ModelValue> a, Step how)
    {
        if (a[0].IsBlank)
            return default;
        var money = a[0].Kind == ModelValue.MoneyKind;
        // Money is worked on in its smallest units: MROUND of 2.55 to tenths is 2.6 for money, and 6.05 becomes 6 (measured).
        var number = money ? a[0].Whole : Finite(a[0].Number);
        var step = a.Length == 1 ? 1 : Finite(a[1].Number);
        if (money)
            step *= 10000;
        if (how == Step.Above)
            step = Math.Abs(step);
        double result;
        if (number == 0)
            result = 0;
        else if (step == 0)
            result = how == Step.Down ? throw new DaxException(DaxError.Value, "FLOOR cannot go down to a multiple of zero.") : 0;
        else if (step < 0 && number > 0 || how == Step.Nearest && number < 0 != step < 0)
            throw new DaxException(DaxError.Value, "The number and the step need the same sign.");
        else
        {
            var times = number / step;
            result = step * how switch
            {
                Step.Down => Math.Floor(times),
                Step.Nearest => Math.Round(times, MidpointRounding.AwayFromZero),
                _ => Math.Ceiling(times),
            };
        }
        if (money)
            return Conversion.Money(result / 10000);
        return a.Length == 1 || a[1].Kind is 0 or ModelValue.WholeKind ? Conversion.Whole(result) : ModelValue.Of(result + 0.0);
    }

    /// <summary>What is left of a division, with the sign of the divisor.</summary>
    static ModelValue Remainder(ReadOnlySpan<ModelValue> a, Run run)
    {
        var (x, y) = (a[0], a[1]);
        if (x.Kind is 0 or ModelValue.WholeKind or ModelValue.MoneyKind && y.Kind is 0 or ModelValue.WholeKind or ModelValue.MoneyKind)
        {
            var money = x.Kind == ModelValue.MoneyKind || y.Kind == ModelValue.MoneyKind;
            var (number, by) = (Units(x, money), Units(y, money));
            if (by == 0)
                throw new DaxException(DaxError.Value, "MOD cannot divide by zero.");
            if (x.IsBlank)
                return default;
            var rest = by == -1 ? 0 : number % by;
            if (rest != 0 && rest < 0 != by < 0)
                rest += by;
            return money ? ModelValue.OfMoney(rest) : ModelValue.Of(rest);
        }
        var (dividend, divisor) = (Conversion.Number(x, run), Conversion.Number(y, run));
        if (divisor == 0)
            throw new DaxException(DaxError.Value, "MOD cannot divide by zero.");
        var left = dividend - divisor * Math.Floor(dividend / divisor);
        return x.IsBlank ? default : x.Kind == ModelValue.MoneyKind || y.Kind == ModelValue.MoneyKind ? Conversion.Money(left) : ModelValue.Of(Finite(left));

        static long Units(in ModelValue value, bool money) => money && value.Kind != ModelValue.MoneyKind ? value.Whole * 10000 : value.Whole;
    }

    static long Divisors(ReadOnlySpan<ModelValue> numbers, Func<long, long, long> of)
    {
        var result = numbers[0].Whole;
        foreach (var number in numbers)
        {
            if (number.Whole < 0)
                throw new DaxException(DaxError.Value, "Only numbers from zero on have common divisors and multiples here.");
            try
            {
                result = of(result, number.Whole);
            }
            catch (OverflowException)
            {
                throw new DaxException(DaxError.Value, "The common multiple is too large.");
            }
        }
        return result;
    }

    static long Common(long a, long b)
    {
        while (b != 0)
            (a, b) = (b, a % b);
        return a;
    }

    /// <summary>In how many ways some can be chosen from many.</summary>
    static double Choices(string function, long number, long chosen)
    {
        if (number is < 0 or > int.MaxValue || chosen < 0 || chosen > number)
            throw new DaxException(DaxError.Value, $"{function} needs numbers from zero on, the second no greater than the first.");
        var result = 1.0;
        for (var (i, most) = (1L, Math.Min(chosen, number - chosen)); i <= most && double.IsFinite(result); i++)
            result = result * (number - most + i) / i;
        return Finite(result);
    }

    static long Shifted(long number, long places) => places switch
    {
        >= 64 or <= -64 => 0,
        >= 0 => number << (int)places,
        _ => (long)((ulong)number >> (int)-places),
    };
}
