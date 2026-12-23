namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// The type a formula's value has before it is calculated: those of the columns, none yet (a blank fits every type), or one that shows only
/// with the value (IF with a number and a text).
/// </summary>
enum DaxType : byte
{
    Blank,
    Text,
    Whole,
    Decimal,
    Currency,
    Date,
    Logical,
    Binary,
    Variant,
}

static class DaxTypes
{
    public static DaxType Of(ModelType type) => type switch
    {
        ModelType.Text => DaxType.Text,
        ModelType.WholeNumber => DaxType.Whole,
        ModelType.DecimalNumber => DaxType.Decimal,
        ModelType.Currency => DaxType.Currency,
        ModelType.Date => DaxType.Date,
        ModelType.TrueFalse => DaxType.Logical,
        _ => DaxType.Binary,
    };

    public static DaxType Of(in ModelValue value) => value.IsBlank ? DaxType.Blank : Of(value.Type);

    /// <summary>The type a column keeps such values in; null for values of several types.</summary>
    public static ModelType? Column(this DaxType type) => type switch
    {
        DaxType.Text => ModelType.Text,
        DaxType.Blank or DaxType.Whole => ModelType.WholeNumber,
        DaxType.Decimal => ModelType.DecimalNumber,
        DaxType.Currency => ModelType.Currency,
        DaxType.Date => ModelType.Date,
        DaxType.Logical => ModelType.TrueFalse,
        DaxType.Binary => ModelType.Binary,
        _ => null,
    };

    /// <summary>Whether values of the type are reckoned with as numbers.</summary>
    public static bool IsNumber(this DaxType type) => type is DaxType.Whole or DaxType.Decimal or DaxType.Currency or DaxType.Date;

    /// <summary>
    /// The type of a value that comes from either of two (measured with IF): numbers of different types become decimal ones, whole numbers and money
    /// money; a text, a logical value or bytes beside something else stay what they are, and the type is only known with the value.
    /// </summary>
    public static DaxType Common(DaxType a, DaxType b)
    {
        if (a == b || b == DaxType.Blank)
            return a;
        if (a == DaxType.Blank)
            return b;
        if (!a.IsNumber() || !b.IsNumber())
            return DaxType.Variant;
        return a is DaxType.Whole or DaxType.Currency && b is DaxType.Whole or DaxType.Currency ? DaxType.Currency : DaxType.Decimal;
    }

    /// <summary>
    /// The type a column has whose values come from formulas of two types (measured with { 1, "a" }): as above, but a text makes all of them texts,
    /// and a logical value counts as a number beside numbers.
    /// </summary>
    public static DaxType Together(DaxType a, DaxType b)
    {
        var common = Common(a, b);
        if (common != DaxType.Variant || a == DaxType.Variant || b == DaxType.Variant)
            return common;
        if (a == DaxType.Text || b == DaxType.Text)
            return DaxType.Text;
        return a == DaxType.Logical ? b : b == DaxType.Logical ? a : DaxType.Variant;
    }

    /// <summary>What the type is called in messages.</summary>
    public static string Called(this DaxType type) => type switch
    {
        DaxType.Blank => "blank",
        DaxType.Text => "text",
        DaxType.Whole => "whole number",
        DaxType.Decimal => "decimal number",
        DaxType.Currency => "currency",
        DaxType.Date => "date",
        DaxType.Logical => "true/false",
        DaxType.Binary => "binary",
        _ => "variant",
    };
}
