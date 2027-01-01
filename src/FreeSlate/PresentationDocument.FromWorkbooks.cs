using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate;

// Cells and charts of workbooks put on slides, as users paste them from Excel (catalog: table.structure, chart.*). The clipboard was not asked what it makes of them: what is not plain from the cells is a choice, and said below.
public sealed partial class PresentationDocument
{
    /// <summary>The table style that says nothing, so that a table looks as its cells say.</summary>
    const string NoTableStyle = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}";

    /// <summary>
    /// Puts cells of a workbook on a slide as a table that looks as they do: the texts they show in their letters, with the fills, borders and alignments they are shown with (conditional formats and table styles
    /// included), merged cells, links to the web, the widths of the columns and the heights of the rows. Hidden rows and columns stay out. The colors are those the cells have in their workbook, and formulas show what they were last
    /// calculated to (<see cref="Workbook.Calculate"/>).
    /// </summary>
    /// <param name="slide">The slide's id.</param>
    /// <param name="sheet">The sheet of an open workbook.</param>
    /// <param name="range">The cells, at most 75 rows and columns of them; "A1:D5" converts to a range by <see cref="RangeRef.Parse(string)"/>.</param>
    /// <param name="left">Its place in points; without one it stands in the middle of the slide.</param>
    /// <param name="top">Its place from the top.</param>
    /// <param name="width">How wide the table is; its letters and rows grow or shrink with it. Without one it is as wide as the cells, and at most as the slide.</param>
    /// <returns>The object on the slide; <see cref="SlideShape.Table"/> is its table, which knows nothing of the workbook.</returns>
    public SlideShape AddTable(uint slide, Worksheet sheet, RangeRef range, double? left = null, double? top = null, double? width = null)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        if (width is <= 0 or > 169000 || width is { } given && !double.IsFinite(given))
            throw new ArgumentOutOfRangeException(nameof(width), width, "A table has a width.");
        var used = sheet.UsedRange is { } all ? (Row: Math.Max(range.Row, all.LastRow), Column: Math.Max(range.Column, all.LastColumn)) : (range.Row, range.Column);
        // Of whole rows and columns those that hold something.
        var pixels = sheet.ColumnsInPixels();
        var rows = Enumerable.Range(range.Row, Math.Min(range.Rows > 75 ? used.Row : range.LastRow, range.LastRow) - range.Row + 1).Where(r => !sheet.IsRowHidden(r)).Take(76).ToList();
        var columns = Enumerable.Range(range.Column, Math.Min(range.Columns > 75 ? used.Column : range.LastColumn, range.LastColumn) - range.Column + 1).Where(c => pixels[c] > 0).Take(76).ToList();
        if (rows.Count == 0 || columns.Count == 0)
            throw new ArgumentException("All of the cells are hidden.", nameof(range));
        Counted(rows.Count, columns.Count);
        var natural = columns.Sum(c => pixels[c] * 0.75);
        var (across, down) = (context.SlideWidth / Units.EmuPerPoint, context.SlideHeight / Units.EmuPerPoint);
        var wide = width ?? Math.Min(natural, across);
        var scale = wide / natural;
        var heights = rows.Select(r => Math.Max(sheet.RowHeight(r), 0.75) * scale).ToList();
        var box = Box(left ?? (across - wide) / 2, top ?? Math.Max(0, (down - heights.Sum()) / 2), wide, heights.Sum());
        return Edited(edit =>
        {
            Describe(edit, NoTableStyle);
            var made = Added(slide, "Table", (_, id, name) =>
            {
                var table = TableGrid.Made([.. columns.Select(c => pixels[c] * 0.75 * scale)], heights, NoTableStyle);
                table.Element(Ns.A + "tblPr")!.Attributes().Remove();
                var cells = table.Elements(Ns.A + "tr").Select(row => row.Elements(Ns.A + "tc").ToList()).ToList();
                for (var r = 0; r < rows.Count; r++)
                {
                    for (var c = 0; c < columns.Count; c++)
                    {
                        // A merged cell shows what its first one holds, also where that one is hidden; what the others hold nobody sees.
                        if (sheet.MergedRange(rows[r], columns[c]) is not { } merged)
                            SheetCells.Write(cells[r][c], sheet, rows[r], columns[c], scale, Language);
                        else if ((r == 0 || rows[r - 1] < merged.Row) && (c == 0 || columns[c - 1] < merged.Column))
                            SheetCells.Write(cells[r][c], sheet, merged.Row, merged.Column, scale, Language);
                    }
                }
                SheetCells.Border(cells, sheet, rows, columns, scale);
                return Frame(id, name, box, new XElement(Ns.P + "nvPr"), table);
            });
            var grid = made.Table!;
            foreach (var link in sheet.Hyperlinks.Where(l => l.Address is { Length: > 0 } && l.Range.Row <= range.LastRow && l.Range.LastRow >= range.Row && l.Range.Column <= range.LastColumn && l.Range.LastColumn >= range.Column))
            {
                var leads = SlideLink.To(link.Location is { Length: > 0 } place ? $"{link.Address}#{place}" : link.Address!, link.Tip);
                foreach (var cell in grid.Cells.Where(c => rows[c.Row] >= link.Range.Row && rows[c.Row] <= link.Range.LastRow && columns[c.Column] >= link.Range.Column && columns[c.Column] <= link.Range.LastColumn))
                    cell.Lead(leads);
            }
            // The cells to be merged, by the rows and columns that are seen.
            static (int First, int Count) Part(List<int> seen, int first, int last) => (seen.FindIndex(i => i >= first), seen.Count(i => i >= first && i <= last));
            grid.Merge([.. sheet.MergedRanges.Where(m => m.Row <= range.LastRow && m.LastRow >= range.Row && m.Column <= range.LastColumn && m.LastColumn >= range.Column)
                .Select(m => (Rows: Part(rows, m.Row, m.LastRow), Columns: Part(columns, m.Column, m.LastColumn))).Where(m => m.Rows.Count > 0 && m.Columns.Count > 0)
                .Select(m => new GridCell(m.Rows.First, m.Columns.First, m.Rows.Count, m.Columns.Count)).Where(m => m.IsMerged)]);
            grid.Settle();
            return made;
        });
    }

    /// <inheritdoc cref="AddTable(uint, Worksheet, RangeRef, double?, double?, double?)"/>
    public SlideShape AddTable(uint slide, Worksheet sheet, string range, double? left = null, double? top = null, double? width = null) => AddTable(slide, sheet, RangeRef.Parse(range), left, top, width);

    /// <summary>
    /// Puts a chart of a workbook on a slide: it keeps its looks, and its colors and fonts follow the theme of the presentation where they are those of a theme. The cells it shows come along in a workbook of its own, as
    /// values in their places, which PowerPoint opens for "Edit Data".
    /// </summary>
    /// <param name="slide">The slide's id.</param>
    /// <param name="chart">The chart of an open workbook; it stays as it is.</param>
    /// <param name="left">Its place in points; without one it stands in the middle of the slide.</param>
    /// <param name="top">Its place from the top.</param>
    /// <param name="width">Its width in points; that on the sheet without one, and at most the slide's.</param>
    /// <param name="height">Its height; without one as the width asks for.</param>
    /// <param name="wholeWorkbook">Whether the whole workbook comes along, with its formulas and all its sheets, as with Excel's "Embed Workbook": whoever has the presentation can then read all of it.</param>
    public SlideShape AddChart(uint slide, Chart chart, double? left = null, double? top = null, double? width = null, double? height = null, bool wholeWorkbook = false)
    {
        ArgumentNullException.ThrowIfNull(chart);
        var (across, down) = (context.SlideWidth / Units.EmuPerPoint, context.SlideHeight / Units.EmuPerPoint);
        var (wide, high) = (Math.Max(chart.Drawing.Width, 1), Math.Max(chart.Drawing.Height, 1));
        var ratio = high / wide;
        wide = width ?? (height is { } tall ? tall / ratio : Math.Min(wide, Math.Min(across, down / ratio)));
        high = height ?? wide * ratio;
        var box = Box(left ?? (across - wide) / 2, top ?? (down - high) / 2, wide, high);
        return Added(slide, "Chart", (edit, id, name) =>
        {
            var desk = ChartDesk.Take(chart, wholeWorkbook, HostOf(slide));
            return ChartFrame(edit, PartOf(slide), desk, desk.Store(edit, null), id, name, box, new XElement(Ns.P + "nvPr"));
        });
    }
}
