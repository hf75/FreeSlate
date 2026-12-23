using System.Globalization;

namespace FreeSlate.Xlsx.Model;

/// <summary>The types a column of the data model can have.</summary>
public enum ModelType : byte
{
    Text,

    /// <summary>Whole numbers of 64 bits.</summary>
    WholeNumber,

    /// <summary>Floating-point numbers.</summary>
    DecimalNumber,

    /// <summary>Amounts of money: numbers with four exact decimals.</summary>
    Currency,

    /// <summary>Dates and times: days since 30 December 1899 with the time of day as a fraction.</summary>
    Date,

    TrueFalse,

    /// <summary>Bytes, such as pictures.</summary>
    Binary,
}

/// <summary>A value of the data model: one of the types, or a blank.</summary>
public readonly struct ModelValue : IEquatable<ModelValue>
{
    readonly long bits;
    readonly object? reference;
    readonly byte kind; // 0 for a blank, else the type and one

    ModelValue(ModelType type, long bits, object? reference = null) => (kind, this.bits, this.reference) = ((byte)(type + 1), bits, reference);

    /// <summary>No value: what an empty cell becomes.</summary>
    public static readonly ModelValue Blank;

    public static ModelValue Of(string text) => new(ModelType.Text, 0, text ?? throw new ArgumentNullException(nameof(text)));
    public static ModelValue Of(long number) => new(ModelType.WholeNumber, number);
    public static ModelValue Of(double number) => new(ModelType.DecimalNumber, BitConverter.DoubleToInt64Bits(number));
    public static ModelValue Of(bool logical) => new(ModelType.TrueFalse, logical ? 1 : 0);
    public static ModelValue Of(byte[] bytes) => new(ModelType.Binary, 0, bytes ?? throw new ArgumentNullException(nameof(bytes)));

    /// <summary>An amount of money, given in ten thousandths.</summary>
    public static ModelValue OfMoney(long tenThousandths) => new(ModelType.Currency, tenThousandths);

    /// <summary>A date, given in days since 30 December 1899.</summary>
    public static ModelValue OfDate(double days) => new(ModelType.Date, BitConverter.DoubleToInt64Bits(days));

    public static implicit operator ModelValue(string text) => Of(text);
    public static implicit operator ModelValue(long number) => Of(number);
    public static implicit operator ModelValue(double number) => Of(number);
    public static implicit operator ModelValue(bool logical) => Of(logical);
    public static implicit operator ModelValue(DateTime date) => OfDate(Dax.DaxDates.Number(date));

    public bool IsBlank => kind == 0;

    /// <summary>What the value is as one number: 0 for a blank, else its type and one.</summary>
    internal byte Kind => kind;

    internal const byte TextKind = (byte)ModelType.Text + 1, WholeKind = (byte)ModelType.WholeNumber + 1, DecimalKind = (byte)ModelType.DecimalNumber + 1,
        MoneyKind = (byte)ModelType.Currency + 1, DateKind = (byte)ModelType.Date + 1, LogicalKind = (byte)ModelType.TrueFalse + 1, BinaryKind = (byte)ModelType.Binary + 1;

    /// <summary>The type of the value; of a blank none (<see cref="IsBlank"/> tells).</summary>
    public ModelType Type => kind == 0 ? throw new InvalidOperationException("A blank has no type.") : (ModelType)(kind - 1);

    /// <summary>The text; empty for what is none.</summary>
    public string Text => reference as string ?? "";

    /// <summary>The whole number, the ten thousandths of an amount of money, 1 or 0 for true and false.</summary>
    public long Whole => bits;

    public bool Logical => bits != 0;

    public byte[] Bytes => reference as byte[] ?? [];

    /// <summary>The value as a floating-point number: 0 for a blank, the days of a date, 1 for true.</summary>
    public double Number => kind switch
    {
        0 => 0,
        (byte)ModelType.DecimalNumber + 1 or (byte)ModelType.Date + 1 => BitConverter.Int64BitsToDouble(bits),
        (byte)ModelType.Currency + 1 => bits / 10000.0,
        _ => bits,
    };

    public bool Equals(ModelValue other) =>
        kind == other.kind && (reference is string text ? other.reference is string otherText && string.Equals(text, otherText, StringComparison.Ordinal)
            : reference is byte[] bytes ? other.reference is byte[] otherBytes && bytes.AsSpan().SequenceEqual(otherBytes) : bits == other.bits);

    public override bool Equals(object? other) => other is ModelValue value && Equals(value);
    public override int GetHashCode() => reference is string text ? string.GetHashCode(text, StringComparison.Ordinal) : HashCode.Combine(kind, bits, (reference as byte[])?.Length);
    public static bool operator ==(ModelValue a, ModelValue b) => a.Equals(b);
    public static bool operator !=(ModelValue a, ModelValue b) => !a.Equals(b);

    public override string ToString() => kind == 0 ? "" : Type switch
    {
        ModelType.Text => Text,
        ModelType.WholeNumber => bits.ToString(CultureInfo.InvariantCulture),
        ModelType.TrueFalse => bits != 0 ? "TRUE" : "FALSE",
        ModelType.Binary => $"{Bytes.Length} bytes",
        _ => Number.ToString("R", CultureInfo.InvariantCulture),
    };
}
