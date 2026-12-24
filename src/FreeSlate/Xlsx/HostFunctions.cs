using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx;

/// <summary>
/// A function the host gives the formulas of a workbook: one written in a macro language, an add-in's, the host's
/// own. Formulas call it where they name a function Excel does not have; it is given the arguments as the formula
/// calculates them and gives the result. An exception it throws makes the result #VALUE!, as an error in a macro's
/// function does in Excel.
/// </summary>
public delegate FunctionResult HostFunction(FunctionCall call);

/// <summary>
/// A function of the host's whose answer takes a while, as Excel's own that ask a service do (TRANSLATE, STOCKHISTORY). Calls with the same arguments
/// are one, made for the cell that asks first; until the answer is there, the formulas are #BUSY!. <see cref="Workbook.RecalculateAsync"/> waits for it. An exception makes
/// the result #VALUE!.
/// </summary>
/// <param name="cancel">Set off when no formula wants the answer any more.</param>
public delegate ValueTask<FunctionResult> AsyncHostFunction(FunctionCall call, CancellationToken cancel);

/// <summary>A call of a host's function from a formula: the cell whose formula calls it, and the arguments.</summary>
public sealed class FunctionCall
{
    readonly FunctionArgument[] arguments;

    internal FunctionCall(Worksheet sheet, int row, int column, FunctionArgument[] arguments)
    {
        Sheet = sheet;
        Row = row;
        Column = column;
        this.arguments = arguments;
    }

    /// <summary>The sheet of the cell whose formula calls the function (what a macro knows as the caller).</summary>
    public Worksheet Sheet { get; }

    /// <summary>The row of that cell, from 0.</summary>
    public int Row { get; }

    /// <summary>The column of that cell, from 0.</summary>
    public int Column { get; }

    /// <summary>How many arguments the formula writes, those left empty between two commas too.</summary>
    public int Count => arguments.Length;

    /// <summary>An argument; one beyond those written is a missing one.</summary>
    public FunctionArgument this[int index] => index >= 0 && index < arguments.Length ? arguments[index] : default;
}

/// <summary>
/// An argument of a host's function as the formula calculates it: a value, an array of values, or cells of a sheet
/// (a reference, as a macro is given a range), whose values are there too; or nothing, where it was left out.
/// </summary>
public readonly struct FunctionArgument
{
    readonly CellValue value;
    readonly ArrayValue? values;
    readonly bool given;

    FunctionArgument(CellValue value, ArrayValue? values, Worksheet? sheet, RangeRef range)
    {
        (this.value, this.values, Sheet, Range, given) = (value, values, sheet, range, true);
    }

    /// <summary>Whether the argument was left out: not written, or nothing between two commas.</summary>
    public bool IsMissing => !given;

    /// <summary>Whether the argument names cells: <see cref="Sheet"/> and <see cref="Range"/> say which.</summary>
    public bool IsReference => Sheet != null;

    /// <summary>The sheet of the cells the argument names; null for a value or an array. Of several sheets or rectangles, the first.</summary>
    public Worksheet? Sheet { get; }

    /// <summary>The cells the argument names on <see cref="Sheet"/>.</summary>
    public RangeRef Range { get; }

    /// <summary>How many rows of values the argument has: one for a single value.</summary>
    public int Rows => values?.Rows ?? 1;

    /// <summary>How many columns of values the argument has: one for a single value.</summary>
    public int Columns => values?.Columns ?? 1;

    /// <summary>
    /// The value of the argument, of several values the first. Cells of several sheets or rectangles have none of
    /// their own: #REF! and #VALUE!, as Excel gives where they are asked for values.
    /// </summary>
    public CellValue Value => values == null ? value : this[0, 0];

    /// <summary>A value of the argument by its row and column, from 0.</summary>
    public CellValue this[int row, int column]
    {
        get
        {
            if (values == null)
                return row == 0 && column == 0 ? value : throw new ArgumentOutOfRangeException(nameof(row));
            if ((uint)row >= (uint)values.Rows || (uint)column >= (uint)values.Columns)
                throw new ArgumentOutOfRangeException(nameof(row));
            return values[row, column].ToCell();
        }
    }

    /// <summary>All values of the argument in rows and columns.</summary>
    public CellValue[,] ToArray()
    {
        var all = new CellValue[Rows, Columns];
        for (var r = 0; r < Rows; r++)
        {
            for (var c = 0; c < Columns; c++)
                all[r, c] = this[r, c];
        }
        return all;
    }

    /// <summary>Whether two calls give a function the same.</summary>
    internal static bool Same(FunctionArgument[] some, FunctionArgument[] others)
    {
        if (some.Length != others.Length)
            return false;
        for (var i = 0; i < some.Length; i++)
        {
            var (one, other) = (some[i], others[i]);
            if (one.IsMissing != other.IsMissing || one.Rows != other.Rows || one.Columns != other.Columns)
                return false;
            for (var r = 0; r < one.Rows; r++)
            {
                for (var c = 0; c < one.Columns; c++)
                {
                    if (!one[r, c].Equals(other[r, c]))
                        return false;
                }
            }
        }
        return true;
    }

    /// <summary>An argument as the calculation has it: its values read, the cells of a reference calculated where they have to be.</summary>
    internal static FunctionArgument Of(Evaluator evaluator, in Value argument)
    {
        switch (argument.Kind)
        {
            case Kind.Missing:
                return default;
            case Kind.Reference:
                {
                    var reference = argument.Reference;
                    var read = evaluator.ToArray(reference);
                    return read.IsArray
                        ? new FunctionArgument(default, evaluator.Read(read.Array), reference.Sheet, reference.Range)
                        : new FunctionArgument(read.ToCell(), null, reference.Sheet, reference.Range);
                }
            case Kind.Array:
                return new FunctionArgument(default, evaluator.Read(argument.Array), null, default);
            default:
                return new FunctionArgument(argument.ToCell(), null, null, default);
        }
    }
}

/// <summary>What a host's function gives: a value, an array of values (which spills where the formula lets it), or cells of a sheet of the workbook.</summary>
public readonly struct FunctionResult
{
    readonly CellValue value;
    readonly CellValue[,]? values;
    readonly Worksheet? sheet;
    readonly RangeRef range;

    /// <summary>One value.</summary>
    public FunctionResult(CellValue value) => this.value = value;

    /// <summary>Values in rows and columns, at least one of each.</summary>
    public FunctionResult(CellValue[,] values)
    {
        ArgumentNullException.ThrowIfNull(values);
        if (values.GetLength(0) == 0 || values.GetLength(1) == 0)
            throw new ArgumentException("An array has at least one row and one column.", nameof(values));
        this.values = values;
    }

    /// <summary>Cells of a sheet of the workbook, as functions give them that give references (OFFSET, INDEX).</summary>
    public FunctionResult(Worksheet sheet, RangeRef range)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        (this.sheet, this.range) = (sheet, range);
    }

    public static implicit operator FunctionResult(CellValue value) => new(value);
    public static implicit operator FunctionResult(double number) => new(CellValue.From(number));
    public static implicit operator FunctionResult(string text) => new(CellValue.From(text));
    public static implicit operator FunctionResult(bool logical) => new(CellValue.From(logical));
    public static implicit operator FunctionResult(CellError error) => new(CellValue.From(error));
    public static implicit operator FunctionResult(CellValue[,] values) => new(values);

    /// <summary>The result as the calculation goes on with it; cells of another workbook are #REF!.</summary>
    internal Value ToValue(Workbook book)
    {
        if (sheet != null)
            return sheet.Workbook == book && sheet.HasCells ? Value.Of(new Reference(sheet, range)) : Value.BadReference;
        if (values == null)
            return Value.From(value);
        var (rows, columns) = (values.GetLength(0), values.GetLength(1));
        if ((long)rows * columns > ArrayValue.Largest)
            return Value.BadNumber;
        var array = new ArrayValue(rows, columns);
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
                array[r, c] = Value.From(values[r, c]);
        }
        return Value.Of(array);
    }
}
