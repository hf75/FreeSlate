using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>
/// The ready-made looks for whole tables from the time before table styles (Excel's command AutoFormat): headers, labels, details and totals each look their own way.
/// </summary>
public enum RangeDesign
{
    /// <summary>No format at all: those the cells have go.</summary>
    None,
    Simple,
    Classic1,
    Classic2,
    Classic3,
    Accounting1,
    Accounting2,
    Accounting3,
    Accounting4,
    Color1,
    Color2,
    Color3,
    List1,
    List2,
    List3,

    /// <summary>Blocks of details that lie deeper than the table round them (Excel's 3D Effects 1).</summary>
    Raised1,

    /// <summary>Rows that lie deeper by turns (Excel's 3D Effects 2).</summary>
    Raised2,
}

// Looks for whole tables.
public sealed partial class Worksheet
{
    /// <summary>
    /// Gives a table one of the ready-made looks of the time before table styles, as Excel's AutoFormat does. Its first row is that of the headers. Where formulas sum up rows or columns
    /// beside them, as for an outline (see <see cref="AutoOutline"/>), the first column holds labels, and totals look the more important the more they sum up. The looks are formats of the
    /// cells: what is written or summed up later does not change them. For tables that keep their look, see <see cref="AddTable(RangeRef, string?, bool)"/>.
    /// </summary>
    /// <param name="range">The table; an empty range is taken for one with headers, labels and a row of totals.</param>
    /// <param name="design">The look; <see cref="RangeDesign.None"/> takes all formats away.</param>
    /// <param name="parts">The parts of the formats that change; whether cells are locked never does. Numbers get a format from the looks for accounts alone, and keep one they have.</param>
    /// <param name="fit">Whether columns and rows are made to fit what they hold.</param>
    /// <exception cref="InvalidOperationException">The sheet is protected and does not allow it.</exception>
    public void AutoFormat(RangeRef range, RangeDesign design, FormatParts parts = FormatParts.All, bool fit = true)
    {
        Checked(range);
        if (!Enum.IsDefined(design))
            throw new ArgumentOutOfRangeException(nameof(design), design, "There is no such look.");
        Formattable("formatCells");
        if (fit)
        {
            Formattable("formatColumns");
            Formattable("formatRows");
        }
        Load();
        RangeDesigner.Give(this, range, design, parts & ~FormatParts.Protection);
        if (!fit)
            return;
        if (design != RangeDesign.None)
            AutoFitColumns(range);
        AutoFitRows(range.Row, range.LastRow);
    }

    /// <inheritdoc cref="AutoFormat(RangeRef, RangeDesign, FormatParts, bool)"/>
    public void AutoFormat(string range, RangeDesign design, FormatParts parts = FormatParts.All, bool fit = true) => AutoFormat(RangeRef.Parse(range), design, parts, fit);
}
