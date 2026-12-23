using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>A format a pivot table keeps for one of its parts; <see cref="Change"/> says what it makes of the cells' own format.</summary>
public sealed record PivotFormat(PivotArea Area, FormatChange Change);

// Formats of the table's parts. They are kept by the parts' names, not by cells: laid out anew, the table gives them to
// the cells that show the parts then. Formatting cells of the table (Worksheet.Format, SetBorder, SetNamedStyle) notes
// them as well.
public sealed partial class PivotTable
{
    /// <summary>
    /// Whether formats given to the table's cells stay when it is laid out anew ("preserve cell formatting on update").
    /// Switched off, the next layout takes all of them away for good, and cells formatted meanwhile are not noted.
    /// </summary>
    public bool PreserveFormatting
    {
        get => Definition.PreserveFormatting;
        set
        {
            if (value == PreserveFormatting)
                return;
            Root.SetAttributeValue("preserveFormatting", value ? null : "0");
            Write();
            Workbook.Edited();
        }
    }

    /// <summary>The formats the table keeps for its parts, in the order they are laid over each other.</summary>
    public IReadOnlyList<PivotFormat> Formats => PivotFormats.Read(this);

    /// <summary>
    /// A part of the table by the names Excel's PivotSelect takes, one behind the other: fields ("Region"), items ("East",
    /// "Region[East]", "Region[All]"), their totals ("Region[East;Total]", "Region[All;Sum]"), data fields ("'Sum of Sales'",
    /// "Values['Sum of Sales']"), "Row Grand Total" and "Column Grand Total"; no name for all of the table. Names with
    /// spaces stand in apostrophes. The labels meant are those of the name that comes first.
    /// </summary>
    /// <param name="names">The names.</param>
    /// <param name="cells">Which cells of the part are meant.</param>
    /// <param name="firstLine">Whether only the first line of each item is meant: its heading above the items inside it.</param>
    /// <exception cref="ArgumentException">A name is none the table knows.</exception>
    /// <exception cref="InvalidOperationException">The table shows no such part.</exception>
    public PivotArea Area(string names, PivotAreaCells cells = PivotAreaCells.LabelsAndValues, bool firstLine = false)
    {
        ArgumentNullException.ThrowIfNull(names);
        return PivotNames.Area(this, names, cells, firstLine);
    }

    /// <summary>The parts of the table a range of cells is, as formats given to the cells are kept for them; none for cells beside the table.</summary>
    public IReadOnlyList<PivotArea> Areas(RangeRef range) => new PivotReport(this).Areas(range);

    /// <summary>The cells a part of the table takes now, as ranges; none where the table does not show the part.</summary>
    public IReadOnlyList<RangeRef> Ranges(PivotArea area)
    {
        ArgumentNullException.ThrowIfNull(area);
        return new PivotReport(this).Cells(area);
    }

    /// <summary>
    /// Formats a part of the table: the cells that show it now, and those that will when the table is laid out anew. A part
    /// the table does not show at the moment gets the format once it does.
    /// </summary>
    public void Format(PivotArea area, FormatChange change)
    {
        ArgumentNullException.ThrowIfNull(area);
        ArgumentNullException.ThrowIfNull(change);
        change.Check();
        Sheet.Formattable("formatCells");
        var ranges = Ranges(area);
        if (PreserveFormatting)
            PivotFormats.Add(this, [area], PivotFormats.Aligned(this, ranges, change));
        foreach (var range in ranges)
            Sheet.FormatCells(range, change);
    }

    /// <summary>Formats a part of the table named as in <see cref="Area"/>.</summary>
    public void Format(string names, FormatChange change, PivotAreaCells cells = PivotAreaCells.LabelsAndValues) => Format(Area(names, cells), change);

    /// <summary>Gives a part of the table lines: around each block of its cells, and between them.</summary>
    public void SetBorder(PivotArea area, BorderSides sides, BorderStyle style, StyleColor? color = null)
    {
        ArgumentNullException.ThrowIfNull(area);
        Sheet.Formattable("formatCells");
        foreach (var range in Ranges(area))
            Sheet.LineCells(range, sides, style, color);
        if (PreserveFormatting)
            PivotFormats.Add(this, [area], new FormatChange(), PivotFormats.Lines(sides, Worksheet.Line(style, color)));
    }
}
