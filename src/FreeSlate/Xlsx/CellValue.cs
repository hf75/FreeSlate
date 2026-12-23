using System.Globalization;

namespace FreeSlate.Xlsx;

/// <summary>What a cell's value is.</summary>
public enum ValueKind : byte
{
    /// <summary>No value: an empty cell.</summary>
    Empty,
    /// <summary>A number; dates and times are numbers too, shown as dates by the cell's number format.</summary>
    Number,
    Text,
    /// <summary>TRUE or FALSE.</summary>
    Logical,
    /// <summary>An error value such as #DIV/0!.</summary>
    Error,
}

/// <summary>
/// Excel's error values. The numbers are Excel's own codes for them (those of the binary formats; automation hands them
/// out as 2000 plus the code, xlErrDiv0 = 2007).
/// </summary>
public enum CellError : byte
{
    /// <summary>#NULL!: two ranges that do not intersect.</summary>
    Null = 0x00,
    /// <summary>#DIV/0!</summary>
    DivisionByZero = 0x07,
    /// <summary>#VALUE!</summary>
    Value = 0x0F,
    /// <summary>#REF!</summary>
    Reference = 0x17,
    /// <summary>#NAME?</summary>
    Name = 0x1D,
    /// <summary>#NUM!</summary>
    Number = 0x24,
    /// <summary>#N/A</summary>
    NotAvailable = 0x2A,
    /// <summary>#GETTING_DATA</summary>
    GettingData = 0x2B,
    /// <summary>#SPILL!</summary>
    Spill = 0x2D,
    /// <summary>#CONNECT!</summary>
    Connect = 0x2E,
    /// <summary>#BLOCKED!</summary>
    Blocked = 0x2F,
    /// <summary>#UNKNOWN!</summary>
    Unknown = 0x30,
    /// <summary>#FIELD!</summary>
    Field = 0x31,
    /// <summary>#CALC!</summary>
    Calculation = 0x32,
    /// <summary>#BUSY!: a value that is still being fetched.</summary>
    Busy = 0x33,
    /// <summary>#TIMEOUT!</summary>
    Timeout = 0x38,
}

/// <summary>The texts of the error values, as formulas and files write them.</summary>
public static class CellErrors
{
    /// <summary>An error value's text, "#DIV/0!".</summary>
    public static string Text(this CellError error) => error switch
    {
        CellError.Null => "#NULL!",
        CellError.DivisionByZero => "#DIV/0!",
        CellError.Value => "#VALUE!",
        CellError.Reference => "#REF!",
        CellError.Name => "#NAME?",
        CellError.Number => "#NUM!",
        CellError.NotAvailable => "#N/A",
        CellError.GettingData => "#GETTING_DATA",
        CellError.Spill => "#SPILL!",
        CellError.Connect => "#CONNECT!",
        CellError.Blocked => "#BLOCKED!",
        CellError.Unknown => "#UNKNOWN!",
        CellError.Field => "#FIELD!",
        CellError.Calculation => "#CALC!",
        CellError.Busy or (CellError)0x34 => "#BUSY!",
        CellError.Timeout => "#TIMEOUT!",
        (CellError)0x37 => "#UNKNOWN!",
        _ => "#VALUE!",
    };

    /// <summary>
    /// What a file writes as the value of a cell with an error: the error's text for those Excel has always had (and
    /// the two for data on its way); the newer ones are written as #VALUE!, and the value's metadata names the real one.
    /// </summary>
    internal static string Stored(this CellError error) => error switch
    {
        CellError.Null or CellError.DivisionByZero or CellError.Value or CellError.Reference or CellError.Name or CellError.Number
            or CellError.NotAvailable or CellError.GettingData or CellError.Busy => error.Text(),
        _ => "#VALUE!",
    };

    /// <summary>The error value a text names (letters in either case).</summary>
    public static bool TryParse(ReadOnlySpan<char> text, out CellError error)
    {
        foreach (var candidate in All)
        {
            if (text.Equals(candidate.Text(), StringComparison.OrdinalIgnoreCase))
            {
                error = candidate;
                return true;
            }
        }
        error = CellError.Value;
        return false;
    }

    internal static readonly CellError[] All = Enum.GetValues<CellError>();
}

/// <summary>
/// A cell's value: nothing, a number, a text, a logical value or an error value. Dates and times are numbers (days since
/// the workbook's first day, see Workbook.Date1904); what makes them dates is the cell's number format. A rich value (an
/// entity with fields, a picture in the cell) is the value that stands for it, mostly #VALUE!, with all there is to
/// it in <see cref="Rich"/>.
/// </summary>
public readonly struct CellValue : IEquatable<CellValue>
{
    readonly double number;

    /// <summary>A text (string), or a RichValue of any kind of value.</summary>
    readonly object? item;

    CellValue(ValueKind kind, double number, object? item)
    {
        Kind = kind;
        this.number = number;
        this.item = item;
    }

    public ValueKind Kind { get; }

    /// <summary>The value of an empty cell.</summary>
    public static readonly CellValue Empty;

    /// <remarks>A zero has no sign in a cell.</remarks>
    public static CellValue From(double number) => new(ValueKind.Number, number == 0 ? 0 : number, null);
    public static CellValue From(string text) => new(ValueKind.Text, 0, text ?? throw new ArgumentNullException(nameof(text)));
    public static CellValue From(bool logical) => new(ValueKind.Logical, logical ? 1 : 0, null);
    public static CellValue From(CellError error) => new(ValueKind.Error, (double)error, null);

    /// <summary>A rich value, of the kind of the value that stands for it where rich values are not known.</summary>
    public static CellValue From(RichValue rich)
    {
        ArgumentNullException.ThrowIfNull(rich);
        return new CellValue(rich.Basic.Kind, rich.Basic.number, rich);
    }

    public static implicit operator CellValue(RichValue rich) => From(rich);
    public static implicit operator CellValue(double number) => From(number);
    public static implicit operator CellValue(string text) => From(text);
    public static implicit operator CellValue(bool logical) => From(logical);
    public static implicit operator CellValue(CellError error) => From(error);

    public bool IsEmpty => Kind == ValueKind.Empty;
    public bool IsNumber => Kind == ValueKind.Number;
    public bool IsText => Kind == ValueKind.Text;
    public bool IsLogical => Kind == ValueKind.Logical;
    public bool IsError => Kind == ValueKind.Error;

    /// <summary>
    /// Whether it is an error that is a rich value to Excel (measured: HasRichDataType of the cell): the newer ones from #SPILL! on
    /// always are, the older ones where they say more than their name, as the #VALUE! of a picture that could not be fetched.
    /// </summary>
    internal bool IsRichError => Kind == ValueKind.Error && (Rich is { } rich ? rich.Kind == RichKind.Error && (Error >= CellError.Spill || !rich.IsPlainError) : Error >= CellError.Spill);

    /// <summary>The number of a number value; 1 and 0 for TRUE and FALSE, 0 otherwise.</summary>
    public double Number => Kind is ValueKind.Number or ValueKind.Logical ? number : 0;

    /// <summary>The text of a text value, "" otherwise.</summary>
    public string Text => item as string ?? (Kind == ValueKind.Text && item is RichValue rich ? rich.Basic.Text : "");

    /// <summary>
    /// The rich value the value is: an entity with its fields, a picture in the cell, a link, a number with its own
    /// format; null for a plain value.
    /// </summary>
    public RichValue? Rich => item as RichValue;

    /// <summary>The value without what makes it a rich one: what stands for it where rich values are not known.</summary>
    internal CellValue Plain => item is RichValue rich ? rich.Basic : this;

    /// <summary>The logical value; a number other than zero counts as TRUE.</summary>
    public bool Logical => Kind is ValueKind.Number or ValueKind.Logical && number != 0;

    /// <summary>The error of an error value.</summary>
    public CellError Error => Kind == ValueKind.Error ? (CellError)(byte)number : CellError.Value;

    /// <summary>The rich value that makes the value another one than the plain value of its kind: an error is the same error with whatever is said about it.</summary>
    RichValue? Telling => item is RichValue { Kind: not RichKind.Error } rich ? rich : null;

    public bool Equals(CellValue other) =>
        Kind == other.Kind && (Kind == ValueKind.Text ? string.Equals(Text, other.Text, StringComparison.Ordinal) : number.Equals(other.number)) && Telling == other.Telling;

    public override bool Equals(object? other) => other is CellValue value && Equals(value);
    public override int GetHashCode() => Telling is { } rich ? rich.GetHashCode() : Kind == ValueKind.Text ? Text.GetHashCode() : HashCode.Combine(Kind, number);
    public static bool operator ==(CellValue a, CellValue b) => a.Equals(b);
    public static bool operator !=(CellValue a, CellValue b) => !a.Equals(b);

    /// <summary>
    /// The value as it is, not as a cell shows it: a number with all its digits, TRUE or FALSE, the error's text, an
    /// entity's text; see Worksheet.Text for the text a cell shows.
    /// </summary>
    public override string ToString() => Rich is { Kind: not (RichKind.FormattedNumber or RichKind.Annotated or RichKind.Error) } rich ? rich.ToString() : Kind switch
    {
        ValueKind.Number => number.ToString("R", CultureInfo.InvariantCulture),
        ValueKind.Text => Text,
        ValueKind.Logical => number != 0 ? "TRUE" : "FALSE",
        ValueKind.Error => Error.Text(),
        _ => "",
    };
}
