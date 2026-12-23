using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The objects of a sheet that keep their size when the columns and rows beneath them are given another one, or their
/// place too, and the pictures of cells, which are as large as those. Measured in Excel 16 with widths, heights and lines
/// hidden and shown, there and back: a corner keeps its cell and how far into the cell it lies, as far as that reaches, and
/// lies where it did once the cell is as large again. That is all for an object that takes its size from the cells. One
/// that only moves keeps its first corner so and its size, so the other corner is another; one that does neither keeps the
/// places of both. A picture of cells as large as its range gets the range's new size, one sized by hand keeps its own.
/// The file knows an object by its corners alone, so its size is remembered before the sheet changes for the first time
/// (Worksheet.Hold), and its corners are written anew when somebody asks for the objects next (Worksheet.Settle).
/// </summary>
sealed class ObjectPlaces
{
    const long Pixel = 9525;

    /// <summary>An object with its corners and the box they made as it was read; Cells is the size of the range a picture shows.</summary>
    readonly record struct Held(Corner From, Corner To, DrawingPlacement Placement, Box Box, (long Width, long Height)? Cells);

    readonly record struct Box(long X, long Y, long Width, long Height);

    readonly Worksheet sheet;
    readonly Dictionary<(string Id, int Nth), Held> drawn = [];
    readonly Dictionary<int, Held> kept = [];
    readonly Dictionary<Worksheet, Fitting> fittings = [];

    ObjectPlaces(Worksheet sheet) => this.sheet = sheet;

    /// <summary>What was written of the workbook's parts, and what was changed at all, when the objects were read.</summary>
    public int Writes { get; private set; }

    public int Revision { get; private set; }

    /// <summary>Reads a sheet's objects, bringing in step with their cells those it knows from before.</summary>
    public static ObjectPlaces InStep(Worksheet sheet, ObjectPlaces? before)
    {
        var places = new ObjectPlaces(sheet);
        try
        {
            places.Draw(before);
            places.Keep(before);
        }
        catch (Exception e) when (e is InvalidDataException or XmlException)
        {
            // A damaged drawing keeps nobody from changing the cells.
        }
        (places.Writes, places.Revision) = (sheet.Workbook.Parts.Writes, sheet.Workbook.Revision);
        places.fittings.Clear();
        return places;
    }

    void Draw(ObjectPlaces? before)
    {
        if (sheet.DrawingPart is not { } part)
            return;
        var (document, changed) = (sheet.Workbook.Parts.Read(part), false);
        var seen = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var anchor in DrawingAnchors.Of(document.Root!))
        {
            var id = SheetDrawing.Id(anchor);
            var nth = seen.GetValueOrDefault(id);
            seen[id] = nth + 1;
            if (anchor.Name.LocalName != "twoCellAnchor" || DrawingEdits.Marker(anchor, "from") is not { } first || DrawingEdits.Marker(anchor, "to") is not { } last || SheetObjects.Stands(anchor) > 0)
                continue;
            var placement = (string?)anchor.Attribute("editAs") switch { "oneCell" => DrawingPlacement.Move, "absolute" => DrawingPlacement.Fixed, _ => DrawingPlacement.MoveAndSize };
            var cells = anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "pic") is { } picture && LivePictures.Reference(picture) is { } reference ? Range(reference) : null;
            if (placement == DrawingPlacement.MoveAndSize && cells == null)
                continue;
            var (from, to) = (new Corner(first), new Corner(last));
            if (before != null && before.drawn.TryGetValue((id, nth), out var had) && Moved(had, from, to, placement, cells) is var (newFrom, newTo))
            {
                foreach (var each in DrawingAnchors.Others(anchor).Prepend(anchor))
                {
                    DrawingEdits.Set(each, "from", newFrom.Marker);
                    DrawingEdits.Set(each, "to", newTo.Marker);
                }
                (from, to, changed) = (newFrom, newTo, true);
            }
            drawn[(id, nth)] = new Held(from, to, placement, Measure(from, to, placement), cells);
        }
        if (changed)
            sheet.Workbook.Parts.Write(part, document);
    }

    void Keep(ObjectPlaces? before)
    {
        var changed = new List<KeptObject>();
        DrawingEdits.Geometry? geometry = null;
        foreach (var each in sheet.Objects.All)
        {
            if (each.Corners() is not var (from, to, placement) || placement == DrawingPlacement.MoveAndSize)
                continue;
            if (before != null && before.kept.TryGetValue(each.Id, out var had) && Moved(had, from, to, placement, null) is var (newFrom, newTo))
            {
                (from, to) = (newFrom, newTo);
                each.Seat(from, to, placement, geometry ??= new DrawingEdits.Geometry(sheet));
                changed.Add(each);
            }
            kept[each.Id] = new Held(from, to, placement, Measure(from, to, placement), null);
        }
        if (changed.Count > 0)
            SheetObjects.Save(sheet, changed);
    }

    /// <summary>The corners an object has now that keeps its size or its place; null where they are those it has.</summary>
    (Corner From, Corner To)? Moved(Held had, Corner from, Corner to, DrawingPlacement placement, (long Width, long Height)? cells)
    {
        // Whoever gave it other corners in the meantime gave it another place.
        if (had.From != from || had.To != to || had.Placement != placement)
            return null;
        var now = Measure(from, to, placement);
        var wanted = placement switch
        {
            DrawingPlacement.Fixed => had.Box,
            DrawingPlacement.Move => now with { Width = had.Box.Width, Height = had.Box.Height },
            _ => now,
        };
        if (had.Cells is var (width, height) && cells is var (wide, high) && (wide, high) != (width, height) && wide > 0 && high > 0
            && Math.Abs(had.Box.Width - width) < Pixel && Math.Abs(had.Box.Height - height) < Pixel)
            wanted = wanted with { Width = wide, Height = high };
        if (wanted == now)
            return null;
        if (placement == DrawingPlacement.Fixed)
            from = At(0, wanted.X, 0, wanted.Y);
        var (column, row) = (Math.Min(from.ColumnOffset, Width(from.Column)), Math.Min(from.RowOffset, Height(from.Row)));
        return (from, At(from.Column, column + wanted.Width, from.Row, row + wanted.Height));
    }

    /// <summary>The box two corners make; where it begins is counted only for an object that keeps that.</summary>
    Box Measure(Corner from, Corner to, DrawingPlacement placement)
    {
        var (left, top) = (Math.Min(from.ColumnOffset, Width(from.Column)), Math.Min(from.RowOffset, Height(from.Row)));
        var (width, height) = (Math.Min(to.ColumnOffset, Width(to.Column)) - left, Math.Min(to.RowOffset, Height(to.Row)) - top);
        for (var c = from.Column; c < to.Column; c++)
            width += Width(c);
        for (var r = from.Row; r < to.Row; r++)
            height += Height(r);
        if (placement == DrawingPlacement.Fixed)
        {
            for (var c = 0; c < from.Column; c++)
                left += Width(c);
            for (var r = 0; r < from.Row; r++)
                top += Height(r);
        }
        else
            (left, top) = (0, 0);
        return new Box(left, top, Math.Max(0, width), Math.Max(0, height));
    }

    /// <summary>The corner so far from the beginning of a column and a row: in the last ones that begin there or before.</summary>
    Corner At(int column, long x, int row, long y)
    {
        for (; column < Grid.Columns - 1 && x >= Width(column); column++)
            x -= Width(column);
        for (; row < Grid.Rows - 1 && y >= Height(row); row++)
            y -= Height(row);
        return new Corner(column, x, row, y);
    }

    /// <summary>The size of the cells a reference names on a sheet, in EMU; null where it names none or more than a picture shows.</summary>
    public static (long Width, long Height)? Size(Worksheet sheet, string reference) => reference.Length == 0 ? null : new ObjectPlaces(sheet).Range(reference);

    long Width(int column) => sheet.ColumnPixels(column) * Pixel;

    long Height(int row) => Height(sheet, row);

    long Height(Worksheet of, int row)
    {
        if (!fittings.TryGetValue(of, out var fitting))
            fittings[of] = fitting = new Fitting(of);
        return DrawingEdits.Geometry.RowPixels(of, fitting, row) * Pixel;
    }

    /// <summary>The size of the cells a picture shows; null where they are too many to be shown.</summary>
    (long Width, long Height)? Range(string reference)
    {
        if (ControlCells.Find(sheet, reference) is not var (of, range) || range.Columns > LivePictures.Largest || range.Rows > LivePictures.Largest)
            return null;
        var (width, height) = (0L, 0L);
        for (var c = range.Column; c <= range.LastColumn; c++)
            width += of.ColumnPixels(c) * Pixel;
        for (var r = range.Row; r <= range.LastRow; r++)
            height += Height(of, r);
        return (width, height);
    }
}
