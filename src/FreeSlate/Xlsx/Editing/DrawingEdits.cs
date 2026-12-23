using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Drawings on a sheet (pictures, shapes, charts) after an edit that moves cells, by how they are anchored (measured
/// against Excel 16): one that moves and sizes with its cells has each corner move with the line it is in, a corner in
/// lines taken out going to the first line after them; one that moves without sizing moves its first corner so and
/// keeps its size in pixels; one that neither moves nor sizes keeps its place in pixels, its corners counted anew from
/// the lines as they are now. In a band of shifted cells only drawings within the band's columns (rows) move.
/// </summary>
sealed class DrawingEdits
{
    const long PixelEmus = 9525;

    readonly LineEdit edit;
    readonly List<(string Part, System.Xml.Linq.XDocument Document)> drawings = [];
    readonly List<(XElement Anchor, long X1, long Y1, long X2, long Y2, bool Absolute)> held = [];

    DrawingEdits(LineEdit edit) => this.edit = edit;

    /// <summary>Reads the sheet's drawings and where those are in pixels that keep a size or a place, before the edit.</summary>
    public static DrawingEdits Before(LineEdit edit)
    {
        var edits = new DrawingEdits(edit);
        var sheet = edit.Sheet;
        if (sheet.Part == null)
            return edits;
        var package = sheet.Workbook.Package;
        Geometry? geometry = null;
        foreach (var relationship in package.Relationships(sheet.Part).Where(r => r.Is("drawing") && !r.External && package.Exists(r.Target)))
        {
            var document = package.ReadXml(relationship.Target);
            edits.drawings.Add((relationship.Target, document));
            foreach (var anchor in document.Root!.Elements().Where(e => e.Name.LocalName == "twoCellAnchor"))
            {
                var editAs = (string?)anchor.Attribute("editAs") ?? "twoCell";
                if (editAs is not ("oneCell" or "absolute") || Marker(anchor, "from") is not { } from || Marker(anchor, "to") is not { } to)
                    continue;
                geometry ??= new Geometry(sheet);
                var (x1, y1) = geometry.Place(from);
                var (x2, y2) = geometry.Place(to);
                edits.held.Add((anchor, x1, y1, x2, y2, editAs == "absolute"));
            }
        }
        return edits;
    }

    /// <summary>Moves the drawings for the edit, the cells having moved, and writes the parts that changed.</summary>
    public void After()
    {
        if (drawings.Count == 0)
            return;
        var sheet = edit.Sheet;
        var package = sheet.Workbook.Package;
        Geometry? geometry = null;
        foreach (var (part, document) in drawings)
        {
            var changed = false;
            foreach (var anchor in document.Root!.Elements())
            {
                var kind = anchor.Name.LocalName;
                if (kind is not ("twoCellAnchor" or "oneCellAnchor") || Marker(anchor, "from") is not { } from)
                    continue;
                var to = kind == "twoCellAnchor" ? Marker(anchor, "to") : null;
                var editAs = kind == "oneCellAnchor" ? "oneCell" : (string?)anchor.Attribute("editAs") ?? "twoCell";
                if (!InBand(from, to))
                    continue;
                if (editAs == "absolute" || editAs == "oneCell" && to != null)
                {
                    var keep = held.Find(h => h.Anchor == anchor);
                    if (keep.Anchor == null)
                        continue;
                    geometry ??= new Geometry(sheet);
                    if (keep.Absolute)
                    {
                        changed |= Set(anchor, "from", geometry.Marker(keep.X1, keep.Y1));
                        changed |= Set(anchor, "to", geometry.Marker(keep.X2, keep.Y2));
                    }
                    else
                    {
                        var moved = Move(from);
                        changed |= Set(anchor, "from", moved);
                        var (x, y) = geometry.Place(moved);
                        changed |= Set(anchor, "to", geometry.Marker(x + keep.X2 - keep.X1, y + keep.Y2 - keep.Y1));
                    }
                    continue;
                }
                changed |= Set(anchor, "from", Move(from));
                if (to is { } end)
                    changed |= Set(anchor, "to", Move(end, true));
            }
            if (changed)
                package.Replace(part, PackageParts.Bytes(document));
        }
    }

    /// <summary>Whether a drawing lies within the band of cells that shift (always, for whole lines).</summary>
    bool InBand((int Column, long ColumnOffset, int Row, long RowOffset) from, (int Column, long ColumnOffset, int Row, long RowOffset)? to)
    {
        if (edit.Whole)
            return true;
        var (first, last) = edit.Rows
            ? (from.Column, to is { } end ? end.ColumnOffset == 0 ? end.Column - 1 : end.Column : from.Column)
            : (from.Row, to is { } bottom ? bottom.RowOffset == 0 ? bottom.Row - 1 : bottom.Row : from.Row);
        return first >= edit.BandFirst && Math.Max(first, last) <= edit.BandLast;
    }

    /// <summary>
    /// A corner that moves with its line: lines put in before it move it on; in lines taken out, it goes to the first
    /// line after them. The far corner of a drawing that ends at the very top of the line where lines are put in stays
    /// (measured: a shape to row 15, offset 0, keeps its size when a row is put in at row 15).
    /// </summary>
    (int Column, long ColumnOffset, int Row, long RowOffset) Move((int Column, long ColumnOffset, int Row, long RowOffset) marker, bool end = false)
    {
        var (line, offset) = edit.Rows ? (marker.Row, marker.RowOffset) : (marker.Column, marker.ColumnOffset);
        if (edit.Insert)
        {
            if (line > edit.At || line == edit.At && (offset > 0 || !end))
                line = Math.Min(line + edit.Count, edit.Max);
        }
        else if (line > edit.Last)
            line -= edit.Count;
        else if (line >= edit.At)
            (line, offset) = (edit.At, 0);
        return edit.Rows ? marker with { Row = line, RowOffset = offset } : marker with { Column = line, ColumnOffset = offset };
    }

    internal static (int Column, long ColumnOffset, int Row, long RowOffset)? Marker(XElement anchor, string name)
    {
        var marker = anchor.Elements().FirstOrDefault(e => e.Name.LocalName == name);
        if (marker == null)
            return null;
        long Part(string local) => long.TryParse(marker.Elements().FirstOrDefault(e => e.Name.LocalName == local)?.Value.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : 0;
        return ((int)Part("col"), Part("colOff"), (int)Part("row"), Part("rowOff"));
    }

    internal static bool Set(XElement anchor, string name, (int Column, long ColumnOffset, int Row, long RowOffset) value)
    {
        var marker = anchor.Elements().FirstOrDefault(e => e.Name.LocalName == name);
        if (marker == null || Marker(anchor, name) == value)
            return false;
        foreach (var (local, text) in new[] { ("col", (long)value.Column), ("colOff", value.ColumnOffset), ("row", value.Row), ("rowOff", value.RowOffset) })
        {
            if (marker.Elements().FirstOrDefault(e => e.Name.LocalName == local) is { } part)
                part.Value = text.ToString(CultureInfo.InvariantCulture);
        }
        return true;
    }

    /// <summary>The sheet's rows and columns in pixels at 96 pixels per inch, in EMUs (9525 to a pixel), as they are when asked.</summary>
    internal sealed class Geometry
    {
        readonly long[] columnLeft = new long[Grid.Columns + 1];
        readonly List<long> rowTop = [];
        readonly int defaultRow;
        readonly Worksheet sheet;
        readonly Fitting fitting;

        /// <summary>The pixels of a row without a height of its own.</summary>
        public int DefaultRow => defaultRow;

        /// <param name="sheet">The sheet.</param>
        /// <param name="rows">How many rows to look at, where the places below them are not asked for; <see cref="Reach"/> looks at more.</param>
        public Geometry(Worksheet sheet, int rows = Grid.Rows)
        {
            this.sheet = sheet;
            sheet.MarkupChanged();
            var widths = sheet.ColumnsInPixels();
            for (var c = 0; c < Grid.Columns; c++)
                columnLeft[c + 1] = columnLeft[c] + widths[c] * PixelEmus;
            fitting = new Fitting(sheet);
            defaultRow = fitting.Unlisted;
            rowTop.Add(0);
            for (var r = 0; r < Math.Min(sheet.Cells.RowCount, rows); r++)
                rowTop.Add(rowTop[^1] + RowPixels(r) * PixelEmus);
        }

        /// <summary>Looks at so many rows more that they reach below a place.</summary>
        public void Reach(long y)
        {
            while (rowTop.Count <= sheet.Cells.RowCount && rowTop[^1] <= y)
                rowTop.Add(rowTop[^1] + RowPixels(rowTop.Count - 1) * PixelEmus);
        }

        int RowPixels(int r)
        {
            if (sheet.Cells.Row(r) is not { } row)
                return defaultRow;
            if ((row.Flags & Cells.RowFlags.Hidden) != 0)
                return 0;
            return double.IsNaN(row.Height) ? fitting.Row(r) : (int)Math.Round(row.Height * 4 / 3, MidpointRounding.AwayFromZero);
        }

        long Top(int row) => row < rowTop.Count ? rowTop[row] : rowTop[^1] + (long)(row - rowTop.Count + 1) * defaultRow * PixelEmus;

        /// <summary>A corner's place: in its cell, at the far edge of one that is smaller now than the corner is inside.</summary>
        public (long X, long Y) Place((int Column, long ColumnOffset, int Row, long RowOffset) marker)
        {
            var (column, row) = (Math.Clamp(marker.Column, 0, Grid.Columns), Math.Clamp(marker.Row, 0, Grid.Rows));
            return (columnLeft[column] + Math.Min(marker.ColumnOffset, columnLeft[Math.Min(column + 1, Grid.Columns)] - columnLeft[column]), Top(row) + Math.Min(marker.RowOffset, Top(row + 1) - Top(row)));
        }

        public (int Column, long ColumnOffset, int Row, long RowOffset) Marker(long x, long y)
        {
            // The last column whose left edge is at or before the place.
            var (low, high) = (0, Grid.Columns - 1);
            while (low < high)
            {
                var middle = (low + high + 1) / 2;
                if (columnLeft[middle] <= x)
                    low = middle;
                else
                    high = middle - 1;
            }
            var column = low;
            int row;
            if (y >= rowTop[^1])
                row = (int)Math.Min(Grid.Rows - 1, rowTop.Count - 1 + (y - rowTop[^1]) / Math.Max(1, defaultRow * PixelEmus));
            else
            {
                (low, high) = (0, rowTop.Count - 1);
                while (low < high)
                {
                    var middle = (low + high + 1) / 2;
                    if (rowTop[middle] <= y)
                        low = middle;
                    else
                        high = middle - 1;
                }
                row = low;
            }
            return (column, x - columnLeft[column], row, y - Top(row));
        }
    }
}
