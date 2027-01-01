using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Drawings on a sheet (pictures, shapes, charts) after an edit that moves cells, by how they are anchored (measured
/// against Excel 16): one that moves and sizes with its cells has each corner move with the line it is in, a corner in
/// lines taken out going to the first line after them; one that moves without sizing moves its first corner so and
/// keeps its size in pixels; one that neither moves nor sizes keeps its place in pixels, its corners counted anew from
/// the lines as they are now. One that takes its size from its cells is gone with them where all of them are taken out.
/// With a band of shifted cells go the drawings that begin in the band's columns (rows); those that take their size from
/// the cells only where they reach at most one column (row) beyond the band (measured: with C3:D3 put in, a shape from
/// C into E goes along, one from C into F stays as it is, a picture that only moves goes along as wide as it may be).
/// A diagram that has another size afterwards is laid out anew (<see cref="SizedDiagrams"/>).
/// </summary>
sealed class DrawingEdits
{
    const long PixelEmus = 9525;

    readonly LineEdit edit;
    readonly List<(string Part, System.Xml.Linq.XDocument Document)> drawings = [];
    readonly List<(XElement Anchor, long X1, long Y1, long X2, long Y2, bool Absolute)> held = [];
    readonly List<SizedDiagrams> diagrams = [];
    readonly List<(KeptObject Kept, Corner From, Corner To, DrawingPlacement Placement, (long X, long Y) First, (long X, long Y) Last)> kept = [];

    DrawingEdits(LineEdit edit) => this.edit = edit;

    /// <summary>Reads the sheet's drawings and where those are in pixels that keep a size or a place, before the edit.</summary>
    public static DrawingEdits Before(LineEdit edit)
    {
        var edits = new DrawingEdits(edit);
        var sheet = edit.Sheet;
        sheet.Settle();
        sheet.Moving = true;
        if (sheet.Part == null)
            return edits;
        var package = sheet.Workbook.Package;
        Geometry? geometry = null;
        foreach (var relationship in package.Relationships(sheet.Part).Where(r => r.Is("drawing") && !r.External && package.Exists(r.Target)))
        {
            // One that is no XML keeps nobody from changing the cells.
            if (sheet.Workbook.Parts.Find(relationship.Target) is not { } document)
                continue;
            edits.drawings.Add((relationship.Target, document));
            var sized = new List<(XElement Anchor, long Width, long Height)>();
            foreach (var anchor in DrawingAnchors.All(document.Root!).Where(e => e.Name.LocalName == "twoCellAnchor"))
            {
                var editAs = (string?)anchor.Attribute("editAs") ?? "twoCell";
                var keeps = editAs is "oneCell" or "absolute";
                if (!keeps && SizedDiagrams.Frame(anchor) == null || Marker(anchor, "from") is not { } from || Marker(anchor, "to") is not { } to || SheetObjects.Stands(anchor) > 0)
                    continue;
                geometry ??= new Geometry(sheet);
                var (x1, y1) = geometry.Place(from);
                var (x2, y2) = geometry.Place(to);
                if (keeps)
                    edits.held.Add((anchor, x1, y1, x2, y2, editAs == "absolute"));
                else
                    sized.Add((anchor, x2 - x1, y2 - y1));
            }
            if (SizedDiagrams.Of(sheet, relationship.Target, sized) is { } diagrams)
                edits.diagrams.Add(diagrams);
        }
        foreach (var each in sheet.Objects.All)
        {
            var (from, to, placement) = each.Corners()!.Value;
            geometry ??= new Geometry(sheet);
            edits.kept.Add((each, from, to, placement, geometry.Place(from.Marker), geometry.Place(to.Marker)));
        }
        return edits;
    }

    /// <summary>Moves the drawings for the edit, the cells having moved, and writes the parts that changed.</summary>
    public void After()
    {
        Kept();
        Drawn();
        edit.Sheet.Moving = false;
    }

    void Drawn()
    {
        var sheet = edit.Sheet;
        Geometry? geometry = null;
        foreach (var (part, document) in drawings)
        {
            var (changed, gone) = (false, new List<XElement>());
            foreach (var anchor in DrawingAnchors.All(document.Root!))
            {
                var kind = anchor.Name.LocalName;
                if (kind is not ("twoCellAnchor" or "oneCellAnchor") || Marker(anchor, "from") is not { } from || SheetObjects.Stands(anchor) > 0)
                    continue;
                var to = kind == "twoCellAnchor" ? Marker(anchor, "to") : null;
                var editAs = kind == "oneCellAnchor" ? "oneCell" : (string?)anchor.Attribute("editAs") ?? "twoCell";
                if (!InBand(from, editAs == "twoCell" ? to : null))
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
                if (to is { } far && Gone(from, far))
                {
                    gone.Add(DrawingAnchors.Whole(anchor));
                    continue;
                }
                changed |= Set(anchor, "from", Move(from));
                if (to is { } end)
                    changed |= Set(anchor, "to", Move(end, true));
            }
            if (changed)
                sheet.Workbook.Parts.Write(part, document);
            foreach (var each in gone.Distinct())
                sheet.RemoveDrawing(part, each);
        }
        foreach (var each in diagrams)
            each.Fit(geometry ??= new Geometry(sheet));
    }

    /// <summary>
    /// Whether all cells beneath an object that takes its size from them are taken out (measured: of rows 3 and 4 a shape
    /// that ends at the start of row 5 is gone, and a level line in one of them; one that ends a point later stays, a point
    /// high). One that reaches beyond the band they are taken out of stays, without any height or width of its own there.
    /// </summary>
    bool Gone((int Column, long ColumnOffset, int Row, long RowOffset) from, (int Column, long ColumnOffset, int Row, long RowOffset) to)
    {
        if (edit.Insert || Reach(from, to, edit.Rows).Last > edit.BandLast)
            return false;
        var (first, last) = Reach(from, to, !edit.Rows);
        return first >= edit.At && last <= edit.Last;
    }

    /// <summary>Moves controls and embedded objects by the same rules.</summary>
    void Kept()
    {
        if (kept.Count == 0)
            return;
        var sheet = edit.Sheet;
        var geometry = new Geometry(sheet);
        var (changed, gone) = (new List<KeptObject>(), new List<int>());
        foreach (var (each, from, to, placement, first, last) in kept)
        {
            if (!InBand(from.Marker, placement == DrawingPlacement.MoveAndSize ? to.Marker : null))
                continue;
            var (newFrom, newTo) = (new Corner(geometry.Marker(first.X, first.Y)), new Corner(geometry.Marker(last.X, last.Y)));
            if (placement != DrawingPlacement.Fixed)
            {
                newFrom = new Corner(Move(from.Marker));
                var (x, y) = geometry.Place(newFrom.Marker);
                newTo = placement == DrawingPlacement.Move ? new Corner(geometry.Marker(x + last.X - first.X, y + last.Y - first.Y)) : new Corner(Move(to.Marker, true));
                if (placement == DrawingPlacement.MoveAndSize && Gone(from.Marker, to.Marker))
                {
                    gone.Add(each.Id);
                    continue;
                }
            }
            if (newFrom == from && newTo == to)
                continue;
            each.Seat(newFrom, newTo, placement, geometry);
            changed.Add(each);
        }
        SheetObjects.Save(sheet, changed);
        foreach (var id in gone)
        {
            if (sheet.Objects.Find(id) is { } lost)
                sheet.RemoveKept(lost);
        }
    }

    /// <summary>
    /// Whether an object goes with the band of cells that shift (always, for whole lines): it begins in it and, its far
    /// corner given for one that takes its size from its cells, that lies at most one line beyond (measured: a shape of
    /// the columns B and C, its corner at the very start of D, stays where cells are put in at B5).
    /// </summary>
    bool InBand((int Column, long ColumnOffset, int Row, long RowOffset) from, (int Column, long ColumnOffset, int Row, long RowOffset)? to)
    {
        if (edit.Whole)
            return true;
        var (first, last) = edit.Rows ? (from.Column, (to ?? from).Column) : (from.Row, (to ?? from).Row);
        return first >= edit.BandFirst && first <= edit.BandLast && last <= edit.BandLast + 1;
    }

    /// <summary>The first and the last column, or row, an object lies in; one it only ends at is not among them.</summary>
    static (int First, int Last) Reach((int Column, long ColumnOffset, int Row, long RowOffset) from, (int Column, long ColumnOffset, int Row, long RowOffset) to, bool columns)
    {
        var (first, last) = columns ? (from.Column, to.ColumnOffset == 0 ? to.Column - 1 : to.Column) : (from.Row, to.RowOffset == 0 ? to.Row - 1 : to.Row);
        return (first, Math.Max(first, last));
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
        readonly Printing.SaidSizes? said;

        /// <summary>The pixels of a row without a height of its own.</summary>
        public int DefaultRow => defaultRow;

        /// <summary>That of a sheet as it is now: the one it keeps while many objects are put on it, whose rows and columns stay as they are meanwhile.</summary>
        public static Geometry Of(Worksheet sheet) => sheet.Measured ?? new(sheet);

        /// <param name="sheet">The sheet.</param>
        /// <param name="rows">How many rows to look at, where the places below them are not asked for; <see cref="Reach"/> looks at more.</param>
        /// <param name="said">What the file the workbook was read from says of its columns and rows, where these are to be as large as it says and not in whole pixels.</param>
        public Geometry(Worksheet sheet, int rows = Grid.Rows, Printing.SaidSizes? said = null)
        {
            (this.sheet, this.said) = (sheet, said);
            sheet.MarkupChanged();
            var widths = sheet.ColumnsInPixels();
            for (var c = 0; c < Grid.Columns; c++)
                columnLeft[c + 1] = columnLeft[c] + (said != null && widths[c] > 0 ? (long)(said.WidthOf(widths[c]) * 12700) : widths[c] * PixelEmus);
            fitting = new Fitting(sheet);
            defaultRow = fitting.Unlisted;
            rowTop.Add(0);
            for (var r = 0; r < Math.Min(sheet.Cells.RowCount, rows); r++)
                rowTop.Add(rowTop[^1] + Tall(r));
        }

        long Tall(int row) => said != null && sheet.Cells.Row(row) is { } kept && (kept.Flags & Cells.RowFlags.Hidden) == 0 && !double.IsNaN(kept.Height)
            ? (long)(said.HeightOf(kept.Height) * 12700) : Emus(RowPixels(row));

        long Emus(int pixels) => said != null && pixels > 0 ? (long)(said.HeightOf(pixels * 0.75) * 12700) : pixels * PixelEmus;

        /// <summary>Looks at so many rows more that they reach below a place.</summary>
        public void Reach(long y)
        {
            while (rowTop.Count <= sheet.Cells.RowCount && rowTop[^1] <= y)
                rowTop.Add(rowTop[^1] + Tall(rowTop.Count - 1));
        }

        int RowPixels(int r) => RowPixels(sheet, fitting, r);

        /// <summary>The height of a row in pixels; a hidden one has none.</summary>
        public static int RowPixels(Worksheet sheet, Fitting fitting, int r)
        {
            if (sheet.Cells.Row(r) is not { } row)
                return fitting.Unlisted;
            if ((row.Flags & Cells.RowFlags.Hidden) != 0)
                return 0;
            return double.IsNaN(row.Height) ? fitting.Row(r) : row.Pixels;
        }

        long Top(int row) => row < rowTop.Count ? rowTop[row] : rowTop[^1] + (row - rowTop.Count + 1) * Emus(defaultRow);

        /// <summary>Where a corner lies: as far into its cell as its offset says, or as the cell reaches where that is smaller now (measured).</summary>
        public (long X, long Y) Place((int Column, long ColumnOffset, int Row, long RowOffset) marker)
        {
            var (column, row) = (Math.Clamp(marker.Column, 0, Grid.Columns), Math.Clamp(marker.Row, 0, Grid.Rows));
            var (left, top) = (columnLeft[column], Top(row));
            return (column == Grid.Columns ? left : Math.Min(left + marker.ColumnOffset, columnLeft[column + 1]), row == Grid.Rows ? top : Math.Min(top + marker.RowOffset, Top(row + 1)));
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
                row = (int)Math.Min(Grid.Rows - 1, rowTop.Count - 1 + (y - rowTop[^1]) / Math.Max(1, Emus(defaultRow)));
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
