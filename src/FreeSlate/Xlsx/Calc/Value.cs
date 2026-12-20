using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// What a value in a calculation is: the five kinds a cell holds (numbered as <see cref="ValueKind"/> numbers them), and
/// four more that only formulas see.
/// </summary>
enum Kind : byte
{
    /// <summary>The value of an empty cell: 0 where a number is asked for, "" where a text is, FALSE where a logical value is.</summary>
    Empty = ValueKind.Empty,
    Number = ValueKind.Number,
    Text = ValueKind.Text,
    Logical = ValueKind.Logical,
    Error = ValueKind.Error,
    /// <summary>An argument left out: the place between two commas.</summary>
    Missing,
    /// <summary>Several values in rows and columns (see <see cref="ArrayValue"/>).</summary>
    Array,
    /// <summary>Cells, not yet their values (see <see cref="Reference"/>).</summary>
    Reference,
    /// <summary>A function made by LAMBDA (see <see cref="Lambda"/>).</summary>
    Lambda,
}

/// <summary>
/// A value as formulas work with it: a number, a text, a logical value, an error, nothing; or several values, a
/// reference to cells, a function. The same type serves every part of the calculation and whatever else may one day
/// calculate with the engine's values (a macro language's interpreter, an add-in).
/// </summary>
readonly struct Value
{
    /// <summary>A number; 1 or 0 for a logical value; an error's code.</summary>
    public readonly double Number;

    /// <summary>A text (string), an ArrayValue, a Reference or a Lambda.</summary>
    public readonly object? Item;

    public readonly Kind Kind;

    Value(Kind kind, double number, object? item)
    {
        Kind = kind;
        Number = number;
        Item = item;
    }

    public static readonly Value Empty;
    public static readonly Value Missing = new(Kind.Missing, 0, null);
    public static readonly Value True = new(Kind.Logical, 1, null);
    public static readonly Value False = new(Kind.Logical, 0, null);
    public static readonly Value Zero = new(Kind.Number, 0, null);
    public static readonly Value NoText = new(Kind.Text, 0, "");

    /// <summary>A number known to be one Excel keeps: neither too large nor too small.</summary>
    public static Value Raw(double number) => new(Kind.Number, number, null);

    /// <summary>The smallest number Excel keeps: results nearer to zero are zero.</summary>
    const double Smallest = 2.2250738585072014E-308;

    /// <summary>
    /// A number as a formula's result: what is no number any more (too large, undefined) is #NUM!, what is too small
    /// to be a normal number is zero.
    /// </summary>
    public static Value Of(double number)
    {
        if (!(number is > -Smallest and < Smallest))
            return double.IsFinite(number) ? new Value(Kind.Number, number, null) : Fail(CellError.Number);
        return Zero;
    }

    public static Value Of(string text) => new(Kind.Text, 0, text);
    public static Value Of(bool logical) => logical ? True : False;
    public static Value Of(ArrayValue array) => new(Kind.Array, 0, array);
    public static Value Of(Reference reference) => new(Kind.Reference, 0, reference);
    public static Value Of(Lambda lambda) => new(Kind.Lambda, 0, lambda);

    /// <summary>An error value.</summary>
    public static Value Fail(CellError error) => new(Kind.Error, (double)error, null);

    public static readonly Value NA = Fail(CellError.NotAvailable);
    public static readonly Value BadValue = Fail(CellError.Value);
    public static readonly Value BadReference = Fail(CellError.Reference);
    public static readonly Value BadNumber = Fail(CellError.Number);
    public static readonly Value BadName = Fail(CellError.Name);
    public static readonly Value DivisionByZero = Fail(CellError.DivisionByZero);
    public static readonly Value NoIntersection = Fail(CellError.Null);
    public static readonly Value BadCalculation = Fail(CellError.Calculation);

    public static implicit operator Value(double number) => Of(number);
    public static implicit operator Value(string text) => Of(text);
    public static implicit operator Value(bool logical) => Of(logical);
    public static implicit operator Value(CellError error) => Fail(error);
    public static implicit operator Value(ArrayValue array) => Of(array);
    public static implicit operator Value(Reference reference) => Of(reference);

    public bool IsEmpty => Kind == Kind.Empty;
    public bool IsNumber => Kind == Kind.Number;
    public bool IsText => Kind == Kind.Text;
    public bool IsLogical => Kind == Kind.Logical;
    public bool IsError => Kind == Kind.Error;
    public bool IsMissing => Kind == Kind.Missing;
    public bool IsArray => Kind == Kind.Array;
    public bool IsReference => Kind == Kind.Reference;
    public bool IsLambda => Kind == Kind.Lambda;

    /// <summary>One value: none of several values, a reference or a function.</summary>
    public bool IsScalar => Kind <= Kind.Missing;

    /// <summary>The text of a text value.</summary>
    public string Text => (string)Item!;

    /// <summary>The logical value of a logical value.</summary>
    public bool Logical => Number != 0;

    public CellError Error => (CellError)(byte)Number;
    public ArrayValue Array => (ArrayValue)Item!;
    public Reference Reference => (Reference)Item!;
    public Lambda Lambda => (Lambda)Item!;

    /// <summary>A cell's value as a calculation sees it.</summary>
    public static Value From(in CellValue value) => value.Kind switch
    {
        ValueKind.Number => new Value(Kind.Number, value.Number, null),
        ValueKind.Text => new Value(Kind.Text, 0, value.Text),
        ValueKind.Logical => value.Logical ? True : False,
        ValueKind.Error => Fail(value.Error),
        _ => Empty,
    };

    /// <summary>The value as a cell holds it; what a cell cannot hold (several values, a reference, a function) is #VALUE!.</summary>
    public CellValue ToCell() => Kind switch
    {
        Kind.Number => CellValue.From(Number),
        Kind.Text => CellValue.From(Text),
        Kind.Logical => CellValue.From(Number != 0),
        Kind.Error => CellValue.From(Error),
        Kind.Empty or Kind.Missing => CellValue.Empty,
        Kind.Lambda => CellValue.From(CellError.Calculation),
        _ => CellValue.From(CellError.Value),
    };

    /// <summary>Whether two values of one cell are the same value: the same kind, the same number, the same characters.</summary>
    public bool Same(in Value other) =>
        Kind == other.Kind && (Kind == Kind.Text ? string.Equals(Text, other.Text, StringComparison.Ordinal) : Kind > Kind.Missing ? ReferenceEquals(Item, other.Item) : Number.Equals(other.Number));

    public override string ToString() => Kind switch
    {
        Kind.Number => Number.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
        Kind.Text => "\"" + Text + "\"",
        Kind.Logical => Number != 0 ? "TRUE" : "FALSE",
        Kind.Error => Error.Text(),
        Kind.Empty => "(empty)",
        Kind.Missing => "(missing)",
        Kind.Array => $"{{{Array.Rows}x{Array.Columns}}}",
        Kind.Reference => Reference.ToString(),
        _ => "(lambda)",
    };
}

/// <summary>
/// Several values in rows and columns: an array constant, the values of a range, a function's result that spills.
/// Each item is one value; an item may also be a reference where a function that returns references was given
/// several values at once (OFFSET with an array of rows): functions that take references are then given each, and
/// everything else reads the cell (see <see cref="HasReferences"/>).
/// </summary>
sealed class ArrayValue
{
    public readonly int Rows, Columns;
    readonly Value[] items;

    /// <summary>Some items are references, not yet the values of their cells.</summary>
    public bool HasReferences;

    public ArrayValue(int rows, int columns)
    {
        Rows = rows;
        Columns = columns;
        items = new Value[checked(rows * columns)];
    }

    /// <summary>An array of values given row by row.</summary>
    public ArrayValue(int rows, int columns, Value[] values)
    {
        if (values.Length != rows * columns)
            throw new ArgumentException("The values do not fill the rows and columns.", nameof(values));
        Rows = rows;
        Columns = columns;
        items = values;
    }

    /// <summary>A column of values.</summary>
    public static ArrayValue Column(ReadOnlySpan<Value> values) => new(values.Length, 1, values.ToArray());

    /// <summary>A row of values.</summary>
    public static ArrayValue Row(ReadOnlySpan<Value> values) => new(1, values.Length, values.ToArray());

    public Value this[int row, int column]
    {
        get => items[row * Columns + column];
        set => items[row * Columns + column] = value;
    }

    /// <summary>The items row by row, counted through.</summary>
    public Value this[int index]
    {
        get => items[index];
        set => items[index] = value;
    }

    public int Count => items.Length;

    /// <summary>
    /// The value at a place of a larger grid the array is spread over: a single row serves every row, a single column
    /// every column, a single value every place; a place the array does not reach is #N/A.
    /// </summary>
    public Value Spread(int row, int column)
    {
        if (Rows == 1)
            row = 0;
        if (Columns == 1)
            column = 0;
        return row < Rows && column < Columns ? items[row * Columns + column] : Value.NA;
    }

    /// <summary>The most items an array made from a reference or by a function may have: beyond that the calculation gives up on it.</summary>
    public const long Largest = 1L << 25;
}

/// <summary>
/// A reference to cells: a rectangle on a sheet, on several sheets in a row (Sheet1:Sheet3!A1, a 3-D reference), or
/// several rectangles (a union, each with the next as <see cref="Next"/>).
/// </summary>
sealed class Reference(Worksheet sheet, RangeRef range, Worksheet? lastSheet = null, Reference? next = null)
{
    public readonly Worksheet Sheet = sheet;

    /// <summary>The last sheet of a 3-D reference; null for a reference to one sheet.</summary>
    public readonly Worksheet? LastSheet = lastSheet;

    public readonly RangeRef Range = range;

    /// <summary>The next rectangle of a union.</summary>
    public readonly Reference? Next = next;

    /// <summary>One rectangle on one sheet.</summary>
    public bool IsSimple => Next == null && LastSheet == null;

    public bool IsSingleCell => IsSimple && Range.IsSingleCell;

    /// <summary>The number of rectangles.</summary>
    public int Areas
    {
        get
        {
            var count = 0;
            for (var area = this; area != null; area = area.Next)
                count++;
            return count;
        }
    }

    public override string ToString() => $"{Sheet.Name}{(LastSheet != null ? ":" + LastSheet.Name : "")}!{Range}{(Next != null ? "," + Next : "")}";
}

/// <summary>A function made by LAMBDA: its parameters' names, its calculation, and the names that were known where it was made.</summary>
sealed class Lambda(string[] parameters, Node body, Scope? scope)
{
    public readonly string[] Parameters = parameters;
    public readonly Node Body = body;
    public readonly Scope? Scope = scope;
}

/// <summary>A name LET or LAMBDA gave a value, with the names known before it.</summary>
sealed class Scope(string name, Value value, Scope? parent)
{
    public readonly string Name = name;
    public Value Value = value;
    public readonly Scope? Parent = parent;

    public static Scope? Find(Scope? scope, string name)
    {
        for (; scope != null; scope = scope.Parent)
        {
            if (string.Equals(scope.Name, name, StringComparison.OrdinalIgnoreCase))
                return scope;
        }
        return null;
    }
}
