using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx;

/// <summary>What a column of split texts is taken for.</summary>
public enum TextColumnKind
{
    /// <summary>What the text says, as if it was typed: a number, a date, a formula or a text.</summary>
    General,
    /// <summary>A text, whatever it says; its cells get the text format.</summary>
    Text,
    /// <summary>A date whose parts stand in this order; what is no such date is taken as <see cref="General"/> takes it.</summary>
    MonthDayYear,
    DayMonthYear,
    YearMonthDay,
    MonthYearDay,
    DayYearMonth,
    YearDayMonth,
    /// <summary>Left out.</summary>
    Skip,
}

/// <summary>How the texts of a column are split into columns, as Excel's Text to Columns wizard has it.</summary>
public sealed record TextToColumnsOptions
{
    /// <summary>The characters that separate the parts, each of them alone.</summary>
    public string Delimiters { get; init; } = "\t";

    /// <summary>Whether delimiters in a row count as one.</summary>
    public bool Consecutive { get; init; }

    /// <summary>The mark around a part that holds a delimiter; null where there is none.</summary>
    public char? Quote { get; init; } = '"';

    /// <summary>For parts of fixed width: the characters the parts begin with, counted from zero. The delimiters do not count then.</summary>
    public IReadOnlyList<int>? Starts { get; init; }

    /// <summary>What each part is taken for; those behind the last named are <see cref="TextColumnKind.General"/>.</summary>
    public IReadOnlyList<TextColumnKind> Columns { get; init; } = [];

    /// <summary>The decimal point and the separator of thousands in the texts' numbers; the culture's where null.</summary>
    public char? DecimalSeparator { get; init; }

    /// <inheritdoc cref="DecimalSeparator"/>
    public char? ThousandsSeparator { get; init; }

    /// <summary>Whether a minus sign behind a number makes it negative ("5-").</summary>
    public bool TrailingMinus { get; init; } = true;

    /// <summary>The culture in whose notation what cells hold is read before it is split; the workbook's where null, as a user sees it.</summary>
    internal Culture? Notation { get; init; }

    /// <summary>Whether the texts are those of a file or a page, where the euro before a number has a format of its own.</summary>
    internal bool Read { get; init; }
}

// What Excel does with lists in cells beside sorting and filtering them: rows alike taken out, texts split into columns,
// subtotals (measured from Excel 16: tests/corpus/xlsx/questions/dedupe, split and subtotal).
public sealed partial class Worksheet
{
    /// <summary>
    /// Takes rows out of a list that say the same as one before them, as Excel's Remove Duplicates does; the rows below
    /// move up within the range's columns, their formulas written for their new places, and no reference moves with them.
    /// Two cells say the same where they hold one number in one number format, or texts alike but for capital and small
    /// letters; a formula counts by its result.
    /// </summary>
    /// <param name="columns">The columns of the sheet compared (counted from zero), all of the range's where null.</param>
    /// <param name="headers">Whether the range's first row holds headers and stays.</param>
    /// <returns>How many rows were taken out.</returns>
    /// <exception cref="InvalidOperationException">The range holds part of an array, a data table, a pivot table or merged cells, or locked cells of a protected sheet.</exception>
    public int RemoveDuplicates(RangeRef range, IReadOnlyList<int>? columns = null, bool headers = true) => Duplicates.Remove(this, Checked(range), columns, headers);

    /// <inheritdoc cref="RemoveDuplicates(RangeRef, IReadOnlyList{int}, bool)"/>
    public int RemoveDuplicates(string range, IReadOnlyList<int>? columns = null, bool headers = true) => RemoveDuplicates(RangeRef.Parse(range), columns, headers);

    /// <summary>
    /// Splits the texts of a column's cells into columns, as Excel's Text to Columns does, and puts them into the cells
    /// from <paramref name="destination"/> on, over what those hold; the first line of a text counts. A cell with a
    /// number or a formula is split as the formula bar shows it.
    /// </summary>
    /// <exception cref="InvalidOperationException">The range has several columns, or the cells written cannot be.</exception>
    public void TextToColumns(RangeRef range, CellRef destination, TextToColumnsOptions? options = null) => TextSplitter.Split(this, Checked(range), destination, options ?? new());

    /// <inheritdoc cref="TextToColumns(RangeRef, CellRef, TextToColumnsOptions)"/>
    public void TextToColumns(string range, string? destination = null, TextToColumnsOptions? options = null)
    {
        var cells = RangeRef.Parse(range);
        TextToColumns(cells, destination == null ? cells.First : CellRef.Parse(destination), options);
    }

    /// <summary>
    /// Puts subtotals into a list whose first row holds headers, as Excel's Subtotal does: behind each run of rows that
    /// say the same in one column a row with the totals of others (<c>SUBTOTAL</c>) and its label in bold, at the end the
    /// totals over all; the rows are grouped in the outline. The label stands in the column grouped by or, where that is
    /// totalled itself, in the nearest column before it that is not; a column is put in where there is none.
    /// </summary>
    /// <param name="groupBy">The column of the sheet (counted from zero) whose changes end a run.</param>
    /// <param name="totals">The columns of the sheet totalled.</param>
    /// <param name="replace">Whether the subtotals there are go first; else these come to them.</param>
    /// <param name="pageBreaks">Whether each group begins a page.</param>
    /// <param name="above">Whether the totals stand above their rows.</param>
    /// <returns>The list with its totals.</returns>
    /// <exception cref="InvalidOperationException">The range has no rows below its headers or meets a table, or rows cannot be put in.</exception>
    public RangeRef Subtotal(RangeRef range, int groupBy, PivotFunction function, IReadOnlyList<int> totals, bool replace = true, bool pageBreaks = false, bool above = false)
    {
        ArgumentNullException.ThrowIfNull(totals);
        return Subtotals.Add(this, Checked(range), groupBy, function, totals, replace, pageBreaks, above);
    }

    /// <summary>Takes the rows with subtotals out of a list, and its outline.</summary>
    /// <returns>The list without them.</returns>
    public RangeRef RemoveSubtotals(RangeRef range) => Subtotals.Remove(this, Checked(range));
}
