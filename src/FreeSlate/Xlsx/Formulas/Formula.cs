namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// A formula as cells hold it: its text as it reads at one cell, in the notation of the file (functions by their
/// English names, arguments separated by commas, no equals sign in front). Cells that hold the same formula moved to
/// their place (what a file calls a shared formula, what filling a formula down makes) hold one Formula: where a
/// relative reference of it points depends on the cell that asks.
/// </summary>
sealed class Formula(string text, int row, int column)
{
    /// <summary>The text as it reads at the cell (Row, Column).</summary>
    public string Text { get; } = text;

    public int Row { get; } = row;
    public int Column { get; } = column;

    /// <summary>The formula read into its parts (set by the first calculation or the first question about it).</summary>
    internal object? Parsed;

    public override string ToString() => Text;
}

/// <summary>
/// An array formula's range (what the first cell's formula fills) and how it is calculated. Of the older kind, the
/// range is what the formula was entered for and every cell of it has the formula; a dynamic array's formula belongs
/// to its first cell alone and fills as many cells as its result has (they are spilled into).
/// </summary>
sealed class ArrayFormula
{
    public RangeRef Range;

    /// <summary>Always calculate the array (aca).</summary>
    public bool Always;

    /// <summary>A dynamic array: the range follows from the result.</summary>
    public bool Dynamic;
}

/// <summary>
/// A data table (what-if analysis, t="dataTable"): the range it fills, and the cells its row and column of input
/// values are put into, as the markup names them.
/// </summary>
sealed class DataTable
{
    public RangeRef Range;
    public bool TwoDimensional, RowInput, Deleted1, Deleted2, Always;
    public string? Input1, Input2;

    /// <summary>
    /// The table as Excel shows it in each of its cells: TABLE(row input cell, column input cell), #REF! for an input
    /// cell that was deleted.
    /// </summary>
    public string Text => In(Culture.EnUS);

    /// <summary>The table as Excel shows it in a language (German: MEHRFACHOPERATION(;A1)).</summary>
    public string In(Culture culture)
    {
        var (name, comma) = (culture.FunctionName("TABLE"), culture.ListSeparator);
        var gone = culture.ErrorText(CellError.Reference);
        var (one, two) = (Deleted1 ? gone : Input1, Deleted2 ? gone : Input2);
        return TwoDimensional ? $"{name}({one}{comma}{two})" : RowInput ? $"{name}({one}{comma})" : $"{name}({comma}{one})";
    }
}

/// <summary>What few cells have: the indexes of their cell and value metadata, phonetic text shown, and markup kept as it was.</summary>
sealed class CellExtra
{
    /// <summary>The index of the cell's metadata (cm), 0 for none: a dynamic array's formula has one.</summary>
    public uint CellMetadata;

    /// <summary>The index of the value's metadata (vm), 0 for none: rich values (data types, pictures in cells) and newer error values have one.</summary>
    public uint ValueMetadata;

    /// <summary>The cell shows phonetic text (ph).</summary>
    public bool Phonetic;

    /// <summary>The formula gives its value to a name (bx, macro sheets).</summary>
    public bool AssignsName;

    /// <summary>The cell's extension list as it was read.</summary>
    public string? Extensions;

    public bool IsEmpty => CellMetadata == 0 && ValueMetadata == 0 && !Phonetic && !AssignsName && Extensions == null;
}
