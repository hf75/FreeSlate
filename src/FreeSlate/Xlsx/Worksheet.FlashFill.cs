using FreeSlate.Xlsx.Filling;

namespace FreeSlate.Xlsx;

/// <summary>A cell Flash Fill would fill, and the text it would enter.</summary>
public readonly record struct FlashFillEntry(CellRef Cell, string Text);

public sealed partial class Worksheet
{
    /// <summary>
    /// Fills the blank cells of a column by the example of those that are filled, as Excel's Flash Fill (Ctrl+E) does: from "Smith" beside
    /// "John Smith" it learns to take the last word of the columns beside it, from "J. Smith" the first letter with a point and the last
    /// word. A rule puts together parts of the texts the other columns show (between signs, words, digits, capitals, or at places
    /// counted from the ends), texts that are the same in every row, and lists of words or initials, with their letters large or small. All
    /// filled cells are examples; rows built otherwise (a heading) may have a rule of their own.
    /// <para>
    /// One cell stands for its whole column in the cells around it, several for themselves. What is filled in is taken as if typed, and looks as
    /// the first example does. Rows that are hidden or blank, and cells with formulas, are left alone.
    /// </para>
    /// </summary>
    /// <returns>False where no rule explains the examples, there are none, or nothing is left to fill: the sheet stays as it is.</returns>
    /// <exception cref="InvalidOperationException">The range has several columns, or a cell to be filled cannot be changed.</exception>
    public bool FlashFill(RangeRef range) => FlashFiller.Fill(this, Checked(range));

    /// <summary>Fills a column by example: "B2" for the column of a cell, "B1:B20" for these rows.</summary>
    public bool FlashFill(string range) => FlashFill(RangeRef.Parse(range));

    /// <summary>What <see cref="FlashFill(RangeRef)"/> would enter, from the top, to be shown before it does; empty where it finds nothing.</summary>
    public IReadOnlyList<FlashFillEntry> FlashFillPreview(RangeRef range) =>
        FlashFiller.Suggest(this, Checked(range), out _) is { } found ? [.. found.Select(f => new FlashFillEntry(f.Cell, f.Text))] : [];

    /// <summary>What <see cref="FlashFill(string)"/> would enter.</summary>
    public IReadOnlyList<FlashFillEntry> FlashFillPreview(string range) => FlashFillPreview(RangeRef.Parse(range));
}
