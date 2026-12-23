namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// The operators of reckoning: which type comes of two (measured for all pairs, tests/corpus/xlsx/questions/dax/02 and 03) and how it is worked
/// out. A text counts as the decimal number it reads as, a logical value as 1 or 0, a blank as 0 or as nothing.
/// </summary>
static class Reckoning
{
    /// <summary>The type of a result by the types of what goes in.</summary>
    public static DaxType Type(Operator op, DaxType left, DaxType right)
    {
        if (left == DaxType.Binary || right == DaxType.Binary)
            throw new DaxException(DaxError.Meaning, "Bytes are nothing to reckon with.");
        if (op == Operator.Power)
            return DaxType.Decimal;
        if (left == DaxType.Variant || right == DaxType.Variant)
            return op == Operator.Divide ? DaxType.Variant : DaxType.Variant;
        var (a, b) = (Counted(left), Counted(right));
        var either = a == DaxType.Decimal || b == DaxType.Decimal || a == DaxType.Date || b == DaxType.Date;
        return op switch
        {
            // A date with days added is a date, whichever stands first; a number less a date is none.
            Operator.Add when a == DaxType.Date || b == DaxType.Date => DaxType.Date,
            Operator.Subtract when a == DaxType.Date => DaxType.Date,
            // Money times or divided by a number is money; money times money is not, nor is a number divided by money.
            Operator.Multiply when a == DaxType.Currency != (b == DaxType.Currency) => DaxType.Currency,
            Operator.Multiply when a == DaxType.Currency => DaxType.Decimal,
            Operator.Divide => a == DaxType.Currency && b != DaxType.Currency ? DaxType.Currency : DaxType.Decimal,
            _ => either ? DaxType.Decimal : a == DaxType.Currency || b == DaxType.Currency ? DaxType.Currency : DaxType.Whole,
        };
    }

    /// <summary>The type a value counts as: a text as a decimal number, a logical value and a blank as a whole one.</summary>
    static DaxType Counted(DaxType type) => type switch
    {
        DaxType.Text => DaxType.Decimal,
        DaxType.Logical or DaxType.Blank => DaxType.Whole,
        _ => type,
    };

    /// <param name="cuts">Whether money divided is cut off and not rounded (see <see cref="ReckonNode.Cut"/>).</param>
    public static ModelValue Calculate(Operator op, in ModelValue a, in ModelValue b, DaxType type, Run run, bool cuts = false)
    {
        if (type == DaxType.Variant)
            type = Type(op, DaxTypes.Of(a), DaxTypes.Of(b));
        switch (op)
        {
            case Operator.Add or Operator.Subtract when a.IsBlank && b.IsBlank:
            case Operator.Multiply when a.IsBlank || b.IsBlank:
            case Operator.Divide when a.IsBlank:
                return default;
            case Operator.Power:
                return Power(a, b, run);
        }
        switch (type)
        {
            case DaxType.Whole:
                {
                    var (x, y) = (a.Whole, b.Whole);
                    return ModelValue.Of(op switch { Operator.Add => x + y, Operator.Subtract => x - y, _ => x * y });
                }
            case DaxType.Currency when op is Operator.Add or Operator.Subtract:
                {
                    var (x, y) = (Money(a), Money(b));
                    return ModelValue.OfMoney(op == Operator.Add ? x + y : x - y);
                }
            case DaxType.Currency:
                return Money(a, b, op, run, cuts);
        }
        var (left, right) = (Conversion.Number(a, run), Conversion.Number(b, run));
        var result = op switch
        {
            Operator.Add => left + right,
            Operator.Subtract => left - right,
            Operator.Multiply => left * right,
            _ => left / right,
        };
        return type == DaxType.Date ? Conversion.Date(result) : ModelValue.Of(result);
    }

    /// <summary>A whole number or an amount in ten thousandths.</summary>
    static long Money(in ModelValue value) => value.Kind == ModelValue.MoneyKind ? value.Whole : value.IsBlank ? 0 : checked(value.Whole * 10000);

    static ModelValue Money(in ModelValue a, in ModelValue b, Operator op, Run run, bool cuts)
    {
        if (!IsBroken(a) && !IsBroken(b))
        {
            // Money times a whole number stays exact.
            if (op == Operator.Multiply)
                return ModelValue.OfMoney(a.Whole * b.Whole);
            if (cuts && b.Whole is not (0 or -1))
                return ModelValue.OfMoney(a.Whole / b.Whole);
        }
        var (left, right) = (Conversion.Number(a, run), Conversion.Number(b, run));
        return Conversion.Money(op == Operator.Multiply ? left * right : left / right);
    }

    static bool IsBroken(in ModelValue value) => value.Kind is ModelValue.DecimalKind or ModelValue.TextKind or ModelValue.DateKind;

    /// <summary>A power: a blank to any number is a blank, any number to a blank is 1, and a blank to a blank is an error (measured).</summary>
    public static ModelValue Power(in ModelValue a, in ModelValue b, Run run)
    {
        var (x, y) = (Conversion.Number(a, run), Conversion.Number(b, run));
        if (a.IsBlank && !b.IsBlank)
            return default;
        if (b.IsBlank && !a.IsBlank)
            return ModelValue.Of(1.0);
        var result = Math.Pow(x, y);
        // Of a number below zero the odd roots are taken, by logarithms (measured: (-8)^(1/3) is -1.9999999999999998).
        if (x < 0 && double.IsNaN(result) && Math.Round(1 / y) is var root && root % 2 != 0 && 1 / root == y)
            result = -Math.Exp(y * Math.Log(-x));
        if (x == 0 && y <= 0 || !double.IsFinite(result))
            throw new DaxException(DaxError.Value, "The power has no value, or one too large.");
        return ModelValue.Of(result);
    }

    public static DaxType NegativeType(DaxType type) => type switch
    {
        DaxType.Text or DaxType.Date => DaxType.Decimal,
        DaxType.Logical or DaxType.Blank => DaxType.Whole,
        DaxType.Binary => throw new DaxException(DaxError.Meaning, "Bytes are nothing to reckon with."),
        _ => type,
    };

    public static ModelValue Negative(in ModelValue value, DaxType type, Run run)
    {
        if (value.IsBlank)
            return default;
        if (type == DaxType.Variant)
            type = NegativeType(DaxTypes.Of(value));
        return type switch
        {
            DaxType.Whole => ModelValue.Of(-value.Whole),
            DaxType.Currency => ModelValue.OfMoney(-value.Whole),
            _ => ModelValue.Of(-Conversion.Number(value, run)),
        };
    }
}

/// <summary>What = and its kin say of two values.</summary>
static class Comparison
{
    /// <summary>
    /// Whether two types can stand on the sides of a comparison: numbers with numbers and dates, texts with texts, logical values with their like, a
    /// blank with all (measured: 1 = "1" is an error of the formula).
    /// </summary>
    public static bool Fits(DaxType a, DaxType b) =>
        a is DaxType.Blank or DaxType.Variant || b is DaxType.Blank or DaxType.Variant || a == b || a.IsNumber() && b.IsNumber();

    public static bool Holds(Operator op, in ModelValue a, in ModelValue b, Collation collation)
    {
        if (op == Operator.StrictEqual)
            return Identical(a, b, collation);
        var order = Order(a, b, collation, op is Operator.Equal or Operator.NotEqual);
        // Of what is no number (0/0) nothing holds but that it is another (measured: 0/0 = 0/0, 0/0 < 1 and 0/0 > 1 are FALSE).
        if (order == None)
            return op == Operator.NotEqual;
        return op switch
        {
            Operator.Equal => order == 0,
            Operator.NotEqual => order != 0,
            Operator.Less => order < 0,
            Operator.LessEqual => order <= 0,
            Operator.Greater => order > 0,
            _ => order >= 0,
        };
    }

    /// <summary>Where one of two values is no number.</summary>
    const int None = int.MinValue;

    /// <summary>Which of two values comes first; a blank counts as zero, as the empty text, as FALSE.</summary>
    static int Order(in ModelValue a, in ModelValue b, Collation collation, bool same)
    {
        if (a.IsBlank && b.IsBlank)
            return 0;
        var kind = a.IsBlank ? b.Kind : a.Kind;
        // Values of several types come together only where the type is not known before: numbers stand before texts there (measured with
        // IF(TRUE(), 1, "a") < "a").
        if (!a.IsBlank && !b.IsBlank && a.Kind != b.Kind && (a.Kind is ModelValue.TextKind or ModelValue.LogicalKind || b.Kind is ModelValue.TextKind or ModelValue.LogicalKind))
            return collation.Compare(a, b);
        if (kind == ModelValue.TextKind)
            return same ? collation.Alike(a.Text, b.Text) ? 0 : 1 : collation.Compare(a.Text, b.Text);
        if (kind == ModelValue.LogicalKind)
            return a.Logical.CompareTo(b.Logical);
        if (a.Kind == b.Kind && a.Kind is ModelValue.WholeKind or ModelValue.MoneyKind)
            return a.Whole.CompareTo(b.Whole);
        if (kind == ModelValue.BinaryKind)
            return a.Bytes.AsSpan().SequenceCompareTo(b.Bytes);
        var (x, y) = (a.Number, b.Number);
        return x < y ? -1 : x > y ? 1 : x == y ? 0 : None;
    }

    /// <summary>Whether two values are the same, a blank only with a blank; 1 and 1.0 are.</summary>
    /// <param name="strict">Whether texts are where they would be one value of a column.</param>
    public static bool Identical(in ModelValue a, in ModelValue b, Collation collation, bool strict = false) =>
        a.IsBlank || b.IsBlank ? a.IsBlank && b.IsBlank
        : strict && a.Kind == ModelValue.TextKind && b.Kind == ModelValue.TextKind ? collation.Equals(a.Text, b.Text) : Order(a, b, collation, true) == 0;

    /// <summary>A value as it is looked up among others: all numbers of one type.</summary>
    public static ModelValue Plain(in ModelValue value) =>
        value.Kind is ModelValue.WholeKind or ModelValue.MoneyKind or ModelValue.DateKind ? ModelValue.Of(value.Number) : value;
}
