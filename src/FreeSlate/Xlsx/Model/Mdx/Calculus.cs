using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model.Mdx;

/// <summary>
/// What the operators of MDX do with values. It is not what those of DAX do (all measured): texts are joined by +, TRUE counts as -1, an empty value
/// stays empty when it is multiplied or divided and is zero in a sum, and whole numbers of 32 bits become decimal ones where the result does not fit.
/// </summary>
static class Calculus
{
    /// <summary>A value as a number: texts are read in the language of the model, dates are days.</summary>
    public static double Number(in ModelValue value, Cube cube) => value.Kind switch
    {
        0 => 0,
        ModelValue.TextKind => Conversion.TryPlain(value.Text, cube.Culture, out var number) ? number : throw new MdxException($"The text \"{Shortened(value.Text)}\" is no number."),
        ModelValue.LogicalKind => value.Logical ? -1 : 0,
        ModelValue.BinaryKind => throw new MdxException("Bytes are no number."),
        _ => value.Number,
    };

    static string Shortened(string text) => text.Length <= 40 ? text : text[..40] + "…";

    static bool IsWhole(in ModelValue value) => value.Kind is 0 or ModelValue.WholeKind or ModelValue.LogicalKind;

    static long Whole(in ModelValue value) => value.Kind == ModelValue.LogicalKind ? -value.Whole : value.Kind == 0 ? 0 : value.Whole;

    public static ModelValue Of(Operator by, in ModelValue a, in ModelValue b, Cube cube)
    {
        switch (by)
        {
            case Operator.Add when a.Kind == ModelValue.TextKind && b.Kind is ModelValue.TextKind or 0:
                return ModelValue.Of(a.Text + b.Text);
            case Operator.Add when a.IsBlank && b.Kind == ModelValue.TextKind:
                return b;
            case Operator.Add or Operator.Subtract when a.IsBlank && b.IsBlank:
                return default;
            case Operator.Multiply or Operator.Power when a.IsBlank || b.IsBlank:
            case Operator.Divide when a.IsBlank:
                return default;
            case Operator.Divide:
                return ModelValue.Of(Number(a, cube) / Number(b, cube));
            case Operator.Power:
                return ModelValue.Of(Math.Pow(Number(a, cube), Number(b, cube)));
        }
        if (IsWhole(a) && IsWhole(b))
        {
            var (x, y) = (Whole(a), Whole(b));
            var exact = by switch { Operator.Add => (Int128)x + y, Operator.Subtract => (Int128)x - y, _ => (Int128)x * y };
            // 100000*100000 is the decimal number 10000000000, 3000000000*3 the whole number 9000000000.
            var small = x == (int)x && y == (int)y;
            return exact >= long.MinValue && exact <= long.MaxValue && (!small || exact == (int)exact) ? ModelValue.Of((long)exact) : ModelValue.Of((double)exact);
        }
        if ((a.Kind == ModelValue.MoneyKind || b.Kind == ModelValue.MoneyKind) && (a.Kind == ModelValue.MoneyKind || IsWhole(a)) && (b.Kind == ModelValue.MoneyKind || IsWhole(b)))
        {
            var (x, y) = (Amount(a), Amount(b));
            var exact = by switch { Operator.Add => x + y, Operator.Subtract => x - y, _ => a.Kind == ModelValue.MoneyKind && b.Kind == ModelValue.MoneyKind ? Shared(x * y) : a.Kind == ModelValue.MoneyKind ? x * Whole(b) : y * Whole(a) };
            if (exact >= long.MinValue && exact <= long.MaxValue)
                return ModelValue.OfMoney((long)exact);
        }
        var (left, right) = (Number(a, cube), Number(b, cube));
        var result = by switch { Operator.Add => left + right, Operator.Subtract => left - right, _ => left * right };
        // A day and a number are a day, two days have a number between them.
        return by != Operator.Multiply && (a.Kind == ModelValue.DateKind) != (b.Kind == ModelValue.DateKind) && (by == Operator.Add || a.Kind == ModelValue.DateKind) && DaxDates.IsDate(result)
            ? ModelValue.OfDate(result) : ModelValue.Of(result);

        static Int128 Amount(in ModelValue value) => value.Kind == ModelValue.MoneyKind ? value.Whole : (Int128)Whole(value) * 10000;

        // Two amounts have eight decimals; four are kept.
        static Int128 Shared(Int128 product)
        {
            var half = product >= 0 ? 5000 : -5000;
            return (product + half) / 10000;
        }
    }

    public static ModelValue Negative(in ModelValue value, Cube cube) => value.Kind switch
    {
        0 => value,
        ModelValue.WholeKind when value.Whole != long.MinValue => ModelValue.Of(-value.Whole),
        ModelValue.MoneyKind when value.Whole != long.MinValue => ModelValue.OfMoney(-value.Whole),
        ModelValue.LogicalKind => ModelValue.Of(value.Whole),
        _ => ModelValue.Of(-Number(value, cube)),
    };

    /// <summary>
    /// Compares two values. Texts are alike whatever the case; a number is no text that says it, and nothing is zero but no empty text (measured:
    /// 1="1" and NULL="" are false, NULL=0 is true).
    /// </summary>
    public static bool Compare(in ModelValue a, in ModelValue b, Operator by, Cube cube)
    {
        int order;
        if (a.Kind == ModelValue.TextKind && b.Kind == ModelValue.TextKind)
            order = by is Operator.Equal or Operator.Unequal ? cube.Store.Collation.Alike(a.Text, b.Text) ? 0 : 1 : cube.Store.Collation.Compare(a.Text, b.Text);
        else if (a.Kind == ModelValue.TextKind || b.Kind == ModelValue.TextKind)
            order = a.Kind == ModelValue.TextKind ? 1 : -1;
        else
        {
            var (x, y) = (Number(a, cube), Number(b, cube));
            if (double.IsNaN(x) || double.IsNaN(y))
                return by == Operator.Unequal;
            order = x.CompareTo(y);
        }
        return by switch
        {
            Operator.Equal => order == 0,
            Operator.Unequal => order != 0,
            Operator.Less => order < 0,
            Operator.LessOrEqual => order <= 0,
            Operator.Greater => order > 0,
            _ => order >= 0,
        };
    }

    /// <summary>The order of values a set is sorted by: empty ones are the smallest, below all negative numbers (measured), texts stand behind numbers.</summary>
    public static int Order(in ModelValue a, in ModelValue b, Cube cube)
    {
        if (a.IsBlank || b.IsBlank)
            return (a.IsBlank ? 0 : 1) - (b.IsBlank ? 0 : 1);
        return cube.Store.Collation.Compare(a, b);
    }
}
