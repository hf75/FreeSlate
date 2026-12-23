using FreeSlate.Vba;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Vba;

// Commands that change cells: clearing, putting in and taking out, copying, moving, filling. What each gives back, which cells it means and what Target is for
// procedures of events is measured from Excel, but for the clipboard, which no measurement may use: what is pasted follows what a copy with a destination gives.
sealed partial class RangeObject
{
    static void DescribeEditing(VbaTypeBuilder<RangeObject> t)
    {
        t.Method("Clear", (o, _) => o.ClearAsync(CellClear.All, true));
        t.Method("ClearContents([RemoveControls])", async (o, a) =>
        {
            await o.ClearAsync(CellClear.Contents, true);
            if (a.Flag(0, false))
                o.EachArea(o.sheet.RemoveCheckBoxes);
            return default(VbaValue);
        });
        t.Method("_ClearContents", async (o, _) =>
        {
            await o.ClearAsync(CellClear.Contents, true);
            return default(VbaValue);
        });
        t.Method("ResetContents", async (o, _) => { await o.ClearAsync(CellClear.Contents, true); });
        t.Method("ClearFormats", (o, _) => o.ClearAsync(CellClear.Formats, true));
        t.Method("ClearNotes", o =>
        {
            o.ClearNotes();
            return true;
        });
        t.Method("ClearComments", o => o.ClearNotes());
        t.Method("ClearHyperlinks", o =>
        {
            foreach (var area in o.Areas)
                o.sheet.RemoveHyperlinks(area, keepFormats: true);
        });
        t.Method("ClearOutline", o =>
        {
            // One cell stands for the whole sheet (measured).
            foreach (var area in o.Areas is [{ IsSingleCell: true }] ? [new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1)] : o.Areas)
                o.sheet.ClearOutline(area);
            return true;
        });
        t.Method("Insert([Shift], [CopyOrigin])", (o, a) => o.InsertAsync(a));
        t.Method("Delete([Shift])", (o, a) => o.DeleteAsync(a));
        t.Method("Copy([Destination])", (o, a) => o.CopyAsync(a));
        t.Method("Cut([Destination])", (o, a) => o.CutAsync(a));
        t.Method("PasteSpecial([Paste As XlPasteType = -4104], [Operation As XlPasteSpecialOperation = -4142], [SkipBlanks], [Transpose])", (o, a) => o.PasteAsync(a));
        t.Method("_PasteSpecial([Paste As XlPasteType = -4104], [Operation As XlPasteSpecialOperation = -4142], [SkipBlanks], [Transpose])", (o, a) => o.PasteAsync(a));
        t.Method("FillDown", (o, _) => o.FillAsync(Direction.Down));
        t.Method("FillUp", (o, _) => o.FillAsync(Direction.Up));
        t.Method("FillRight", (o, _) => o.FillAsync(Direction.Right));
        t.Method("FillLeft", (o, _) => o.FillAsync(Direction.Left));
        t.Method("AutoFill(Destination As Range, [Type As XlAutoFillType = 0])", (o, a) => o.AutoFillAsync(a.Range(0), a.Whole(1, 0)));
        t.Method("DataSeries([Rowcol], [Type As XlDataSeriesType = -4132], [Date As XlDataSeriesDate = 1], [Step], [Stop], [Trend])", (o, a) => o.SeriesAsync(a));
        t.Method("AutoComplete(String As String) As String", (o, a) =>
        {
            o.Excel.Settle(o.Book);
            return o.Sheet.CompleteEntry(o.Area.Row, o.Area.Column, a[0].ToText()) ?? "";
        });
    }

    /// <summary>The areas a command works on: a cell alone, whether anybody sees it or not, several without the rows a filter hides (measured).</summary>
    IReadOnlyList<RangeRef> Reached => Areas is [{ IsSingleCell: true }] ? Areas : Visible(Areas);

    // ---- Cleared

    async ValueTask<VbaValue> ClearAsync(CellClear what, VbaValue result)
    {
        var areas = Areas;
        foreach (var area in Reached)
            sheet.ClearCells(area, what);
        await Excel.Altered(sheet, [.. areas]);
        return result;
    }

    /// <summary>Takes away the notes and the comments of the cells.</summary>
    void ClearNotes()
    {
        var areas = Areas;
        foreach (var thread in sheet.Comments.Where(c => Holds(c.Cell)).ToArray())
            thread.Delete();
        foreach (var note in sheet.Notes.Where(n => Holds(n.Cell)).ToArray())
            sheet.RemoveNote(note.Cell.Row, note.Cell.Column);

        bool Holds(CellRef cell) => areas.Any(a => a.Contains(cell.Row, cell.Column));
    }

    // ---- Put in and taken out

    /// <summary>Which way cells move where a command is not told: by the shape of the range, those of one higher than wide sideways (measured).</summary>
    static bool Sideways(RangeRef area) => area.Rows > area.Columns;

    /// <summary>
    /// The cells a Delete or an Insert without a direction means, and whether the others move sideways. Within a table they stand for its rows, or where they are higher than wide for its columns;
    /// all columns of some rows are taken out as rows whatever their shape (all measured: B3:B4 of B2:D6 for the column, B3:D6 for the rows, C3:D4 for two rows).
    /// </summary>
    (RangeRef Area, bool Sideways, Table? Table) Meant(RangeRef area, bool isPutIn)
    {
        var sideways = Sideways(area);
        if (Book.Tables.FirstOrDefault(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Contains(area)) is not { Range: var all } table)
            return (area, sideways, null);
        if (!isPutIn && area.Columns == all.Columns)
            sideways = false;
        return (sideways ? all with { Column = area.Column, LastColumn = area.LastColumn } : all with { Row = area.Row, LastRow = area.LastRow }, sideways, table);
    }

    /// <exception cref="VbaException">Error 1004: areas lie over each other.</exception>
    static void Apart(IReadOnlyList<RangeRef> areas)
    {
        for (var i = 1; i < areas.Count; i++)
        {
            for (var j = 0; j < i; j++)
            {
                if (areas[i].Intersects(areas[j]))
                    throw ExcelErrors.Failed("That command cannot be used on areas that overlap.");
            }
        }
    }

    /// <summary>
    /// Puts in as many cells as the range has. Several areas are put in where each was before (measured: B1 and B3 give new cells B1 and B4). While cells are ready to be pasted it is they that are put in.
    /// </summary>
    async ValueTask<VbaValue> InsertAsync(VbaArguments a)
    {
        var areas = Areas;
        Apart(areas);
        var (rows, columns) = (areas.All(r => r.IsWholeRows), areas.All(r => r.IsWholeColumns));
        var sideways = columns || !rows && (a.Has(0) ? a[0].ToInt32() switch { -4161 => true, -4121 => false, _ => throw ExcelErrors.MethodFailed("Insert", "Range") } : Meant(areas[0], true).Sideways);
        if (Excel.Clipping is CellsClipping taken && areas.Count == 1)
        {
            await taken.InsertAsync(this, sideways);
            return true;
        }
        var format = a.Whole(1, 0) == 1 ? InsertFormat.After : InsertFormat.Before;
        var meant = areas.Select(r => rows || columns || a.Has(0) ? (Area: r, Sideways: sideways, Table: null) : Meant(r, true));
        foreach (var (area, _, table) in sideways ? meant.OrderByDescending(r => r.Area.Column) : meant.OrderByDescending(r => r.Area.Row))
        {
            // Columns before the first one of a table are its own (measured); cells moved to the right there would take the table along.
            if (sideways && table != null && area.Column == table.Range.Column)
            {
                for (var i = 0; i < area.Columns; i++)
                    table.AddColumn(i);
            }
            else
                PutIn(sheet, area, sideways, format);
        }
        await Excel.Placed(sheet, [.. areas]);
        return true;
    }

    /// <summary>Puts in empty cells: whole rows and columns where the area is of them.</summary>
    internal static void PutIn(Worksheet sheet, RangeRef area, bool sideways, InsertFormat format)
    {
        if (area.IsWholeRows)
            sheet.InsertRows(area.Row, area.Rows, format);
        else if (area.IsWholeColumns)
            sheet.InsertColumns(area.Column, area.Columns, format);
        else
            sheet.InsertCells(area, sideways ? CellShift.Right : CellShift.Down, format);
    }

    internal static void TakeOut(Worksheet sheet, RangeRef area, bool sideways)
    {
        if (area.IsWholeRows)
            sheet.DeleteRows(area.Row, area.Rows);
        else if (area.IsWholeColumns)
            sheet.DeleteColumns(area.Column, area.Columns);
        else
            sheet.DeleteCells(area, sideways ? CellShift.Left : CellShift.Up);
    }

    /// <summary>Takes the cells out. Where a filter hides some of the rows, the others are taken out as a whole (measured).</summary>
    async ValueTask<VbaValue> DeleteAsync(VbaArguments a)
    {
        var areas = Areas;
        Apart(areas);
        var (rows, columns) = (areas.All(r => r.IsWholeRows), areas.All(r => r.IsWholeColumns));
        var sideways = columns || !rows && (a.Has(0) ? a[0].ToInt32() switch { -4159 => true, -4162 => false, _ => throw ExcelErrors.MethodFailed("Delete", "Range") } : Meant(areas[0], false).Sideways);
        var left = columns ? areas : Reached;
        if (!ReferenceEquals(left, areas) && !left.SequenceEqual(areas))
            (left, sideways) = ([.. left.Select(r => r with { Column = 0, LastColumn = Grid.Columns - 1 })], false);
        var from = sheet;
        foreach (var area in sideways ? left.OrderByDescending(r => r.Column) : left.OrderByDescending(r => r.Row))
            TakeOut(from, area, sideways);
        await Excel.Altered(from, [.. areas]);
        return true;
    }

    // ---- Copied and moved

    async ValueTask<VbaValue> CopyAsync(VbaArguments a)
    {
        if (!a.Has(0))
        {
            Excel.Clip(new CellsClipping(new RangeObject(Sheet, Areas), false));
            return true;
        }
        var to = a[0].AsObject as RangeObject ?? throw ExcelErrors.MethodFailed("Copy", "Range");
        await new CellsClipping(this, false).PutAsync(to, new PasteOptions());
        return true;
    }

    async ValueTask<VbaValue> CutAsync(VbaArguments a)
    {
        if (HasSeveral)
            throw ExcelErrors.Failed("That command cannot be used on multiple selections.");
        if (!a.Has(0))
        {
            Excel.Clip(new CellsClipping(new RangeObject(Sheet, Area), true));
            return true;
        }
        await new CellsClipping(this, true).MoveAsync(a[0].AsObject as RangeObject ?? throw ExcelErrors.MethodFailed("Cut", "Range"));
        return true;
    }

    static readonly Choices<PasteKind> PasteKinds = new((PasteKind.All, -4104), (PasteKind.All, 13), (PasteKind.All, 14), (PasteKind.AllExceptBorders, 7), (PasteKind.ColumnWidths, 8), (PasteKind.Notes, -4144),
        (PasteKind.Formats, -4122), (PasteKind.Formulas, -4123), (PasteKind.FormulasAndNumberFormats, 11), (PasteKind.Validations, 6), (PasteKind.Values, -4163), (PasteKind.ValuesAndNumberFormats, 12));

    static readonly Choices<PasteOperation> PasteOperations = new((PasteOperation.None, -4142), (PasteOperation.Add, 2), (PasteOperation.Subtract, 3), (PasteOperation.Multiply, 4), (PasteOperation.Divide, 5));

    async ValueTask<VbaValue> PasteAsync(VbaArguments a)
    {
        // What was cut can only be put in as a whole.
        if (Excel.Clipping is not CellsClipping { IsCut: false } taken || !PasteKinds.TryGet(a.Whole(0, -4104), out var kind) || !PasteOperations.TryGet(a.Whole(1, -4142), out var operation))
            throw ExcelErrors.MethodFailed("PasteSpecial", "Range");
        await taken.PasteAsync(this, new PasteOptions { Kind = kind, Operation = operation, SkipBlanks = a.Flag(2, false), Transpose = a.Flag(3, false) });
        return true;
    }

    // ---- Filled

    /// <summary>Copies the first line of each area into the others; an area of one line takes the one before it.</summary>
    async ValueTask<VbaValue> FillAsync(Direction way)
    {
        var areas = Areas;
        foreach (var area in areas)
        {
            var left = way is Direction.Down or Direction.Up && !area.IsSingleCell ? Visible([area]) : [area];
            if (left.Count > 1)
            {
                // A filter hides rows between: the first of those that show goes to the others that do.
                var line = way == Direction.Down ? left[0] with { LastRow = left[0].Row } : left[^1] with { Row = left[^1].LastRow };
                foreach (var part in left)
                {
                    var rest = !part.Contains(line) ? part : way == Direction.Down ? part with { Row = part.Row + 1 } : part with { LastRow = part.LastRow - 1 };
                    if (rest.LastRow >= rest.Row)
                        sheet.CopyCells(line, sheet, rest);
                }
            }
            else if (left.Count == 1)
            {
                switch (way)
                {
                    case Direction.Down:
                        sheet.FillDown(left[0]);
                        break;
                    case Direction.Up:
                        sheet.FillUp(left[0]);
                        break;
                    case Direction.Right:
                        sheet.FillRight(left[0]);
                        break;
                    default:
                        sheet.FillLeft(left[0]);
                        break;
                }
            }
        }
        // Those the others were filled from are told of as well (measured).
        await Excel.Altered(sheet, [.. areas]);
        return true;
    }

    /// <summary>Fills on from the range as the fill handle does. Procedures are told that the destination was selected, though it is not (measured).</summary>
    async ValueTask<VbaValue> AutoFillAsync(RangeObject to, int type)
    {
        if (HasSeveral || to.HasSeveral || to.Sheet != Sheet)
            throw ExcelErrors.MethodFailed("AutoFill", "Range");
        var (from, whole) = (Area, to.Area);
        if (type == 11)
        {
            throw ExcelErrors.NotDone("Flash Fill");
        }
        sheet.Fill(from, whole, type switch
        {
            0 => FillKind.Automatic,
            1 => FillKind.Copy,
            2 => FillKind.Series,
            3 => FillKind.Formats,
            4 => FillKind.Values,
            5 => FillKind.Days,
            6 => FillKind.Weekdays,
            7 => FillKind.Months,
            8 => FillKind.Years,
            9 => FillKind.Linear,
            10 => FillKind.Growth,
            _ => throw ExcelErrors.MethodFailed("AutoFill", "Range"),
        });
        var there = sheet;
        await Excel.FilledAsync(there, whole.LastRow > from.LastRow ? whole with { Row = from.LastRow + 1 } : whole.Row < from.Row ? whole with { LastRow = from.Row - 1 }
            : whole.LastColumn > from.LastColumn ? whole with { Column = from.LastColumn + 1 } : whole with { LastColumn = from.Column - 1 }, whole);
        return true;
    }

    /// <summary>
    /// Fills on the numbers at the beginning of each line of the range, up to a last value where one is said: a cell alone then goes on beyond the range as far as it takes.
    /// </summary>
    async ValueTask<VbaValue> SeriesAsync(VbaArguments a)
    {
        if (HasSeveral)
            throw ExcelErrors.MethodFailed("DataSeries", "Range");
        var area = Area;
        var rows = a.Has(0) ? a[0].ToInt32() switch { 1 => true, 2 => false, _ => throw ExcelErrors.MethodFailed("DataSeries", "Range") } : area.Columns > area.Rows;
        var kind = a.Whole(1, -4132) switch
        {
            -4132 => FillKind.Linear,
            2 => FillKind.Growth,
            3 => a.Whole(2, 1) switch { 1 => FillKind.Days, 2 => FillKind.Weekdays, 3 => FillKind.Months, 4 => FillKind.Years, _ => throw ExcelErrors.MethodFailed("DataSeries", "Range") },
            4 => FillKind.Automatic,
            _ => throw ExcelErrors.MethodFailed("DataSeries", "Range"),
        };
        var step = a.Number(3, 1);
        double? stop = a.Has(4) ? a[4].ToDouble() : null;
        if (area.IsSingleCell)
        {
            // Without a last value, or a step that leads there, there is nothing to fill.
            var way = kind == FillKind.Growth ? step - 1 : step;
            if (stop == null || way == 0 || !double.IsFinite(way))
                return true;
            area = rows ? area with { LastColumn = Grid.Columns - 1 } : area with { LastRow = Grid.Rows - 1 };
        }
        sheet.FillSeries(area, kind, step, stop, rows, a.Flag(5, false));
        await Excel.Altered(sheet, Beyond(area, rows, kind == FillKind.Linear && a.Flag(5, false)));
        return true;
    }

    /// <summary>What a series filled of an area: the lines without what they began with.</summary>
    static RangeRef Beyond(RangeRef area, bool rows, bool all) =>
        all ? area : rows ? area.Columns > 1 ? area with { Column = area.Column + 1 } : area : area.Rows > 1 ? area with { Row = area.Row + 1 } : area;
}
