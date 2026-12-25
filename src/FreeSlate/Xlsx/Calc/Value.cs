using FreeSlate.Xlsx.Calc.Cubes;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// What a value in a calculation is: the five kinds a cell holds (numbered as <see cref="ValueKind"/> numbers them), a
/// rich value, and four more that only formulas see.
/// </summary>
enum Kind : byte
{
    /// <summary>The value of an empty cell: 0 where a number is asked for, "" where a text is, FALSE where a logical value is.</summary>
    Empty = ValueKind.Empty,
    Number = ValueKind.Number,
    Text = ValueKind.Text,
    Logical = ValueKind.Logical,
    Error = ValueKind.Error,
    /// <summary>
    /// A rich value that is no number, text, logical value or error: an entity, a picture, a link (see <see cref="RichValue"/>).
    /// It is no error, but gives #VALUE! where a number, a text or a logical value is asked for. A rich value that is one
    /// of these has the kind of what it is, with the rich value in <see cref="Value.Item"/>.
    /// </summary>
    Rich,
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

    /// <summary>
    /// A text (string), an ArrayValue, a Reference or a Lambda; a RichValue of any kind of single value; of a text or a number a cube function gave what
    /// stands behind it (CubeResult).
    /// </summary>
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

    /// <summary>
    /// A number as a formula's result: what is no number any more (too large, undefined) is #NUM!. Numbers too small
    /// to be normal ones stay what a function made them (EXP(-745) is 5E-324); products, quotients and powers that
    /// small are zero, which <see cref="Arithmetic"/> sees to.
    /// </summary>
    public static Value Of(double number) => double.IsFinite(number) ? new Value(Kind.Number, number, null) : Fail(CellError.Number);

    public static Value Of(string text) => new(Kind.Text, 0, text);

    /// <summary>A text a cube function gives, with what it stands for.</summary>
    public static Value Of(CubeResult text) => new(Kind.Text, 0, text);

    /// <summary>A number a cube function gives, with what it stands for.</summary>
    public static Value Of(double number, CubeResult? of) => new(Kind.Number, number, of);

    public static Value Of(bool logical) => logical ? True : False;
    public static Value Of(ArrayValue array) => new(Kind.Array, 0, array);
    public static Value Of(Reference reference) => new(Kind.Reference, 0, reference);
    public static Value Of(Lambda lambda) => new(Kind.Lambda, 0, lambda);

    /// <summary>
    /// A rich value: of the kind of the number, text, logical value or error it stands for, else of a kind of its own. What
    /// Excel does not know how to show is #UNKNOWN! to formulas too.
    /// </summary>
    public static Value Of(RichValue rich)
    {
        var basic = rich.Basic;
        return basic.Kind switch
        {
            ValueKind.Number => new Value(Kind.Number, basic.Number, rich),
            ValueKind.Text => new Value(Kind.Text, 0, rich),
            ValueKind.Logical => new Value(Kind.Logical, basic.Number, rich),
            _ => rich.IsUnknown ? new Value(Kind.Error, (double)CellError.Unknown, rich) : new Value(rich.Kind == RichKind.Error ? Kind.Error : Kind.Rich, (double)basic.Error, rich),
        };
    }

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
    public bool IsRich => Kind == Kind.Rich;
    public bool IsMissing => Kind == Kind.Missing;
    public bool IsArray => Kind == Kind.Array;
    public bool IsReference => Kind == Kind.Reference;
    public bool IsLambda => Kind == Kind.Lambda;

    /// <summary>One value: none of several values, a reference or a function.</summary>
    public bool IsScalar => Kind <= Kind.Missing;

    /// <summary>The text of a text value.</summary>
    public string Text => Item as string ?? (Item as CubeResult)?.Text ?? ((RichValue)Item!).Basic.Text;

    /// <summary>What a cube function gave beside the text or the number; null for every other value.</summary>
    public CubeResult? Cube => Item as CubeResult;

    /// <summary>The rich value a single value is, null for a plain one.</summary>
    public RichValue? Rich => Item as RichValue;

    /// <summary>The value as others calculate with it: a number, a text or a logical value without its fields and its format; #VALUE! for a rich value that is none of these.</summary>
    public Value Plain => Item is not RichValue rich ? this : Kind switch
    {
        Kind.Text => new Value(Kind.Text, 0, rich.Basic.Text),
        Kind.Rich => BadValue,
        _ => new Value(Kind, Number, null),
    };

    /// <summary>The logical value of a logical value.</summary>
    public bool Logical => Number != 0;

    public CellError Error => (CellError)(byte)Number;
    public ArrayValue Array => (ArrayValue)Item!;
    public Reference Reference => (Reference)Item!;
    public Lambda Lambda => (Lambda)Item!;

    /// <summary>A cell's value as a calculation sees it.</summary>
    public static Value From(in CellValue value) => value.Rich is { } rich ? Of(rich) : value.Kind switch
    {
        ValueKind.Number => new Value(Kind.Number, value.Number, null),
        ValueKind.Text => new Value(Kind.Text, 0, value.Text),
        ValueKind.Logical => value.Logical ? True : False,
        ValueKind.Error => Fail(value.Error),
        _ => Empty,
    };

    /// <summary>The value as a cell holds it; what a cell cannot hold (several values, a reference, a function) is #VALUE!.</summary>
    public CellValue ToCell() => Item is RichValue rich ? CellValue.From(rich) : Kind switch
    {
        Kind.Number => CellValue.From(Number),
        Kind.Text => CellValue.From(Text),
        Kind.Logical => CellValue.From(Number != 0),
        Kind.Error => CellValue.From(Error),
        Kind.Empty or Kind.Missing => CellValue.Empty,
        Kind.Lambda => CellValue.From(CellError.Calculation),
        _ => CellValue.From(CellError.Value),
    };

    /// <summary>Whether two values of one cell are the same value: the same kind, the same number, the same characters, the same rich value.</summary>
    public bool Same(in Value other) =>
        Kind == other.Kind && (Kind == Kind.Error || Rich == other.Rich) && (Kind == Kind.Text ? string.Equals(Text, other.Text, StringComparison.Ordinal) : Kind > Kind.Missing ? ReferenceEquals(Item, other.Item) : Number.Equals(other.Number));

    public override string ToString() => Kind switch
    {
        Kind.Number => Number.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
        Kind.Text => "\"" + Text + "\"",
        Kind.Logical => Number != 0 ? "TRUE" : "FALSE",
        Kind.Error => Error.Text(),
        Kind.Rich => Item!.ToString()!,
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
/// to everything else such an item is no value (see <see cref="HasReferences"/>).
/// An array made of whole columns or rows holds one by one only the items up to the last row and column the sheet
/// has cells in; every item beyond them is the same value (<see cref="Rest"/>), so a million empty rows cost nothing.
/// </summary>
sealed class ArrayValue
{
    public readonly int Rows, Columns;

    /// <summary>The rows and columns, from the first on, whose items are held one by one; every other item is <see cref="Rest"/>.</summary>
    public readonly int HeldRows, HeldColumns;

    readonly Value[] items;

    /// <summary>The value of every item beyond the held rows and columns.</summary>
    public readonly Value Rest;

    /// <summary>Some items are references, not yet the values of their cells.</summary>
    public bool HasReferences;

    public ArrayValue(int rows, int columns) : this(rows, columns, rows, columns, default)
    {
    }

    /// <summary>An array that holds only its first rows and columns item by item.</summary>
    public ArrayValue(int rows, int columns, int heldRows, int heldColumns, Value rest)
    {
        if (rows < 1 || columns < 1)
            throw new ArgumentOutOfRangeException(nameof(rows), "An array has at least one row and one column.");
        Rows = rows;
        Columns = columns;
        HeldRows = Math.Clamp(heldRows, 0, rows);
        HeldColumns = Math.Clamp(heldColumns, 0, columns);
        if (HeldRows == 0 || HeldColumns == 0)
            HeldRows = HeldColumns = 0;
        items = HeldRows == 0 ? [] : new Value[checked(HeldRows * HeldColumns)];
        Rest = rest;
    }

    /// <summary>An array of values given row by row.</summary>
    public ArrayValue(int rows, int columns, Value[] values)
    {
        if (rows < 1 || columns < 1 || values.Length != rows * columns)
            throw new ArgumentException("The values do not fill the rows and columns.", nameof(values));
        Rows = HeldRows = rows;
        Columns = HeldColumns = columns;
        items = values;
    }

    /// <summary>A column of values.</summary>
    public static ArrayValue Column(ReadOnlySpan<Value> values) => new(values.Length, 1, values.ToArray());

    /// <summary>A row of values.</summary>
    public static ArrayValue Row(ReadOnlySpan<Value> values) => new(1, values.Length, values.ToArray());

    /// <summary>An item; one beyond the held rows and columns can be read, not set.</summary>
    public Value this[int row, int column]
    {
        get => row < HeldRows && column < HeldColumns ? items[row * HeldColumns + column] : Rest;
        set => items[row * HeldColumns + column] = value;
    }

    /// <summary>The number of items, the ones not held one by one too.</summary>
    public long Count => (long)Rows * Columns;

    /// <summary>Whether every item is held.</summary>
    public bool IsDense => HeldRows == Rows && HeldColumns == Columns;

    /// <summary>The held items row by row, HeldColumns to a row.</summary>
    public Span<Value> Held => items;

    /// <summary>An item by its number, counted row by row.</summary>
    public Value At(long index) => this[(int)(index / Columns), (int)(index % Columns)];

    /// <summary>The first item.</summary>
    public Value First => this[0, 0];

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
        return row < Rows && column < Columns ? this[row, column] : Value.NA;
    }

    /// <summary>The most items an array may hold one by one: beyond that the calculation gives up on it.</summary>
    public const long Largest = 1L << 25;

    /// <summary>
    /// What stands for an array of more items than are held. As a formula's result it has the size it should have, and the cell shows #SPILL!, as Excel's
    /// does where its memory has no room for the array (=SEQUENCE(10000,10000)); a formula that goes on working with it gets #NUM!.
    /// </summary>
    public static Value Beyond(double rows, double columns) => Value.Of(new ArrayValue((int)rows, (int)columns, 0, 0, Value.BadNumber) { IsBeyond = true });

    /// <summary>The array only stands for one of more items than are held (see <see cref="Beyond"/>).</summary>
    public bool IsBeyond { get; private init; }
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
sealed class Lambda(string[] parameters, int required, Node body, Scope? scope, Function? named = null)
{
    public readonly string[] Parameters = parameters;

    /// <summary>How many of the parameters a call has to give: the ones after them, written in brackets, may be left out.</summary>
    public readonly int Required = required;
    public readonly Node Body = body;
    public readonly Scope? Scope = scope;

    /// <summary>The function a name written alone stands for (SUM in GROUPBY(A2:A9, B2:B9, SUM)): a call gives it as many values as the call has.</summary>
    public readonly Function? Named = named;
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
