namespace FreeSlate.Xlsx;

/// <summary>What a sort key orders the lines by (Excel's SortOn).</summary>
public enum SortOn
{
    /// <summary>The cells' values.</summary>
    Values,

    /// <summary>
    /// The cells' fill: the lines whose cell has the key's color come first (last where the key is descending). What
    /// conditional formats show counts before a cell's own fill, that of a table's style not at all.
    /// </summary>
    CellColor,

    /// <summary>The color of the cells' font, as <see cref="CellColor"/> does with the fill.</summary>
    FontColor,

    /// <summary>The icon a conditional format gives the cells, as <see cref="CellColor"/> does with the fill.</summary>
    Icon,
}

/// <summary>Whether the first line of a range sorted holds headers, which stay where they are (Excel's Header).</summary>
public enum SortHeader
{
    No,
    Yes,

    /// <summary>The first line holds headers where Excel would guess so (see <see cref="Worksheet.Sort(RangeRef, IReadOnlyList{SortField}, SortHeader, bool, SortOrientation)"/>).</summary>
    Guess,
}

/// <summary>Which lines a sort moves (Excel's Orientation).</summary>
public enum SortOrientation
{
    /// <summary>The rows, top to bottom, ordered by the values of columns.</summary>
    Rows,

    /// <summary>The columns, left to right, ordered by the values of rows.</summary>
    Columns,
}

/// <summary>
/// A key of a sort (one of Excel's SortFields): the column (the row, where columns are sorted) whose cells order the
/// lines, which way, and by what.
/// </summary>
public sealed class SortField
{
    /// <summary>A key: the sheet's column (row) by its number counted from zero, which lies in the range sorted.</summary>
    public SortField(int index, bool descending = false)
    {
        if (index < 0 || index >= Grid.Columns && index >= Grid.Rows)
            throw new ArgumentOutOfRangeException(nameof(index), index, "The key lies outside the sheet.");
        Index = index;
        Descending = descending;
    }

    /// <summary>A key by its column's letters ("B"), or by its row's number ("3") where columns are sorted.</summary>
    public SortField(string line, bool descending = false) : this(Line(line), descending)
    {
    }

    static int Line(string line)
    {
        ArgumentNullException.ThrowIfNull(line);
        if (line.Length > 0 && line.All(char.IsAsciiDigit) && int.TryParse(line, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var row) && row is >= 1 and <= Grid.Rows)
            return row - 1;
        if (line.Length is > 0 and <= 3 && line.All(char.IsAsciiLetter) && CellRef.TryParse(line + "1", out var cell))
            return cell.Column;
        throw new FormatException($"'{line}' is neither a column's letters nor a row's number.");
    }

    /// <summary>The sheet's column (the row, where columns are sorted) counted from zero.</summary>
    public int Index { get; }

    /// <summary>Largest first, Z to A; for a color or an icon: the lines that have it last.</summary>
    public bool Descending { get; init; }

    public SortOn On { get; init; }

    /// <summary>
    /// For <see cref="SortOn.CellColor"/> and <see cref="SortOn.FontColor"/>: the color as red, green and blue
    /// (0xRRGGBB); null for the cells without a fill, the font of the automatic color.
    /// </summary>
    public uint? Color { get; init; }

    /// <summary>
    /// For <see cref="SortOn.Icon"/>: the set of icons by the name files give it ("3Arrows", "5Rating", ...) and the
    /// icon's number in it, from 1; a set of null is the cells without an icon.
    /// </summary>
    public string? IconSet { get; init; }

    public int Icon { get; init; }

    /// <summary>
    /// The order of a custom list: values that are one of its items come in the list's order, before all others
    /// (after them where the key is descending), which keep the order of values among themselves; null for none.
    /// </summary>
    public IReadOnlyList<string>? CustomOrder { get; init; }

    /// <summary>
    /// The name of a field, for a key that sorts by a field of the entities in the cells (Excel's SubField, "Population");
    /// null for one that sorts by the cells themselves. Cells whose value has no such field come where errors do.
    /// </summary>
    public string? Field { get; init; }

    /// <summary>Texts that read as numbers are sorted as those numbers (Excel's xlSortTextAsNumbers).</summary>
    public bool TextAsNumbers { get; init; }

    /// <summary>The cells the key was given by, as the file is to keep them; the whole line of the range sorted where null.</summary>
    internal RangeRef? Cells { get; init; }
}
