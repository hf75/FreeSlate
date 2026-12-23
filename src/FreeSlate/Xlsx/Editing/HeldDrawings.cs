using System.Xml.Linq;

namespace FreeSlate.Xlsx
{
    public sealed partial class Worksheet
    {
        /// <summary>The drawings that keep their size while lines of the sheet change; null where none does or nothing changes.</summary>
        internal Editing.HeldDrawings? Held { get; set; }
    }
}

namespace FreeSlate.Xlsx.Editing
{
    /// <summary>
    /// The drawings that keep their size while rows and columns beneath them get another height or width, are hidden or
    /// shown: the corners a file has for them are counted anew. One that moves with its cells stays at its first corner's
    /// cell, one that does not keeps its place on the sheet too (measured: a slicer beside its table, from row 2 to row 14,
    /// goes to row 23 where the table's filter hides nine rows it lies over). Those that are sized with their cells, and all
    /// anchored by one cell or none, need nothing done.
    /// </summary>
    sealed class HeldDrawings : IDisposable
    {
        readonly Worksheet sheet;
        readonly string part;
        readonly List<(XElement Anchor, (int Column, long ColumnOffset, int Row, long RowOffset) From, long X, long Y, long Width, long Height, bool Fixed)> held = [];

        HeldDrawings(Worksheet sheet, string part) => (this.sheet, this.part) = (sheet, part);

        /// <summary>
        /// Takes down where such drawings lie, before lines of a sheet change; disposed after the change, it gives them
        /// their corners. Null where there are none, where all of them end before the lines, and within another change.
        /// </summary>
        /// <param name="sheet">The sheet.</param>
        /// <param name="row">The first row that changes; null for none.</param>
        /// <param name="column">The first column that changes; null for none.</param>
        public static HeldDrawings? Of(Worksheet sheet, int? row, int? column)
        {
            if (sheet.Held != null || sheet.DrawingPart is not { } part || sheet.Workbook.Parts.Find(part)?.Root is not { } root)
                return null;
            List<(XElement Anchor, (int Column, long ColumnOffset, int Row, long RowOffset) From, (int Column, long ColumnOffset, int Row, long RowOffset) To, bool Fixed)>? found = null;
            foreach (var anchor in root.Elements().Where(e => e.Name.LocalName == "twoCellAnchor"))
            {
                if ((string?)anchor.Attribute("editAs") is not ("oneCell" or "absolute") || DrawingEdits.Marker(anchor, "from") is not { } from || DrawingEdits.Marker(anchor, "to") is not { } to)
                    continue;
                if (row <= to.Row || column <= to.Column)
                    (found ??= []).Add((anchor, from, to, (string?)anchor.Attribute("editAs") == "absolute"));
            }
            if (found == null)
                return null;
            var made = new HeldDrawings(sheet, part);
            var geometry = new DrawingEdits.Geometry(sheet, found.Max(f => f.To.Row) + 1);
            foreach (var (anchor, from, to, stays) in found)
            {
                var ((x, y), (right, bottom)) = (geometry.Place(from), geometry.Place(to));
                made.held.Add((anchor, from, x, y, right - x, bottom - y, stays));
            }
            return sheet.Held = made;
        }

        public void Dispose()
        {
            sheet.Held = null;
            if (sheet.DrawingPart != part)
                return;
            var document = sheet.Workbook.Parts.Read(part);
            var changed = false;
            var geometry = new DrawingEdits.Geometry(sheet, held.Max(h => h.From.Row) + 1);
            foreach (var (anchor, from, left, top, width, height, stays) in held)
            {
                if (anchor.Parent != document.Root)
                    continue;
                var (x, y) = stays ? (left, top) : geometry.Place(from);
                geometry.Reach(y + height);
                // A corner that is where it was keeps its cell, also where that is hidden now and others begin at the same place.
                if (geometry.Place(from) != (x, y))
                    changed |= DrawingEdits.Set(anchor, "from", geometry.Marker(x, y));
                if (geometry.Place(DrawingEdits.Marker(anchor, "to")!.Value) != (x + width, y + height))
                    changed |= DrawingEdits.Set(anchor, "to", geometry.Marker(x + width, y + height));
            }
            if (changed)
                sheet.Workbook.Parts.Write(part, document);
        }
    }
}
