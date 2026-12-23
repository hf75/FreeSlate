using FreeSlate.Xlsx.Styles;
using Border = FreeSlate.Xlsx.Styles.CellBorder;

namespace FreeSlate.Xlsx.Pivot;

// The lines of a table that has no style. Excel gives its cells borders of their own: gray lines around the table and
// between its parts, and lines in the color of the window, which hide the sheet's grid, inside a part (measured with 31
// tables whose style was taken away: tests/corpus/xlsx/questions/make, p10; the comments name their blocks and cells).
sealed partial class PivotLayout
{
    /// <summary>A line between two cells: none, one in the color of the window, or a gray one.</summary>
    enum Edge : byte { None, Window, Gray }

    /// <summary>What the lines around a row or column of the values depend on.</summary>
    /// <param name="Total">Whether it stands for all of an item: its total, a closed item, the grand total, and in tabular form an empty line.</param>
    /// <param name="First">The level of the first item that is another one than in the line before; of a total, its item's level.</param>
    /// <param name="Before">The line in front of it, above or on the left: gray where a part begins.</param>
    readonly record struct Framed(bool Total, int First, Edge Before);

    readonly Dictionary<(int Style, Edge Left, Edge Top, bool Right, bool Bottom), int> framed = [];

    /// <summary>Whether the rows stand in tabular form throughout: then lines part the items, else only the totals from the items.</summary>
    bool Tabular => !Rows.Fields.Exists(f => f >= 0 && definition.Fields[f].Outline);

    /// <summary>Draws the lines of a table without a style; nothing for one that has one, unless nothing is in it yet.</summary>
    void Frame()
    {
        if (table.StyleName != null && (!Empty || Classic))
            return;
        // Each filter's name and item stand in a box of their own ("filters": A1:B2).
        foreach (var box in Filled.Skip(1))
        {
            for (var column = box.Column; column <= box.LastColumn; column++)
                Lines(box.Row, column, Edge.Gray, Edge.Gray, true, true);
        }
        var (rows, columns) = (Lines(Rows, Tabular), Lines(Columns, true));
        for (var row = Location.Row; row <= Location.LastRow; row++)
        {
            for (var column = Location.Column; column <= Location.LastColumn; column++)
            {
                var (before, above) = Empty && !Classic ? (Edge.Window, Edge.Window)
                    : row - top < firstDataRow ? Header(row - top, column - left, columns) : Body(row - top - firstDataRow, column - left, rows, columns);
                Lines(row, column, column == Location.Column ? Edge.Gray : before, row == Location.Row ? Edge.Gray : above, column == Location.LastColumn, row == Location.LastRow);
            }
        }
    }

    /// <summary>The lines of an axis as the frame sees them.</summary>
    /// <param name="tabular">Whether lines part the items of the axis: gray where an outer item changes, none between the innermost ones.</param>
    Framed[] Lines(Axis axis, bool tabular)
    {
        var lines = new Framed[axis.Lines.Count];
        var after = true;
        for (var i = 0; i < lines.Length; i++)
        {
            var line = axis.Lines[i];
            var total = line.Type == "blank" ? tabular : line.Type != "data" || line.Node.Collapsed;
            var first = line.Type == "grand" ? 0 : line.Repeat;
            // Below a total a new part begins ("several totals, compact": rows 8 to 10).
            lines[i] = new Framed(total, first, after || total || tabular && first < axis.Fields.Count - 1 ? Edge.Gray : tabular ? Edge.None : Edge.Window);
            after = total;
        }
        return lines;
    }

    /// <summary>The lines on the left of and above a cell of the rows: a label, or a value.</summary>
    (Edge Left, Edge Top) Body(int i, int c, Framed[] rows, Framed[] columns)
    {
        // The place for the labels of row fields to come, in the classic layout ("the classic layout without a style, nothing in it": A4:A16).
        if (c < firstDataColumn && (uint)i >= (uint)rows.Length)
            return (Edge.Window, i == 0 ? Edge.Gray : Edge.Window);
        var line = (uint)i < (uint)rows.Length ? rows[i] : default;
        if (c >= firstDataColumn)
        {
            // Without data fields the place of the values is one part ("labels alone": B5:D14).
            var j = c - firstDataColumn;
            return dataCount == 0 || (uint)j >= (uint)columns.Length ? (j == 0 ? Edge.Gray : Edge.Window, i == 0 ? Edge.Gray : Edge.Window) : (columns[j].Before, line.Before);
        }
        if (!Tabular)
            return (Edge.Window, line.Before);
        // In tabular form each label is a part; that of a total takes the columns of the fields inside it as well, and an
        // outer item goes on below its label ("tabular, three fields": A5:B5, B6:C6, A10:C10).
        return (line.Total && c > line.First ? Edge.Window : Edge.Gray, c < line.First ? Edge.Window : line.Before);
    }

    /// <summary>The lines on the left of and above a cell of the header, counted from the header's first row.</summary>
    (Edge Left, Edge Top) Header(int h, int c, Framed[] columns)
    {
        if (c < firstDataColumn)
        {
            // The captions stand in the last row; what is above them is one part.
            if (h < firstDataRow - 1 || Rows.Fields.Count == 0)
                return (Edge.Window, Edge.Window);
            return (definition.Compact ? Edge.Window : Edge.Gray, Edge.Gray);
        }
        var j = c - firstDataColumn;
        var level = h - firstHeaderRow;
        if (level < 0 || Columns.Fields.Count == 0)
            return (j == 0 ? Edge.Gray : Edge.Window, h == 0 || dataCount > 0 ? Edge.Gray : Edge.Window);
        if ((uint)j >= (uint)columns.Length)
            return (j == 0 ? Edge.Gray : Edge.Window, Edge.Gray);
        // The labels as on the rows, the other way round ("tabular": C4:I5).
        var line = columns[j];
        return (level < line.First ? Edge.Window : line.Before, line.Total && level > line.First ? Edge.Window : Edge.Gray);
    }

    /// <summary>Gives a cell the lines around it, in place of those it has.</summary>
    void Lines(int row, int column, Edge before, Edge above, bool right, bool bottom)
    {
        if ((uint)row >= Grid.Rows || (uint)column >= Grid.Columns)
            return;
        var key = (table.Sheet.PivotCellStyle(row, column), before, above, right, bottom);
        if (!framed.TryGetValue(key, out var style))
        {
            framed[key] = style = Styles.EnsureBorders(key.Item1, new Border
            {
                Left = Line(before), Top = Line(above), Right = right ? Line(Edge.Gray) : default, Bottom = bottom ? Line(Edge.Gray) : default,
            });
        }
        table.Sheet.SetPivotCellStyle(row, column, style);

        static BorderEdge Line(Edge edge) => edge switch
        {
            Edge.Gray => new BorderEdge(BorderStyle.Thin, StyleColor.FromRgb(0xABABAB)),
            Edge.Window => new BorderEdge(BorderStyle.Thin, StyleColor.FromPalette(65)),
            _ => default,
        };
    }
}
