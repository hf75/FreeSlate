using FreeSlate.Vba;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What Copy or Cut without a destination leaves ready to be put in elsewhere: cells, or something that lies on a sheet.</summary>
abstract class Clipping
{
    /// <summary>Whether it leaves its place when it is put in.</summary>
    public virtual bool IsCut => false;

    /// <summary>Whether it is still there.</summary>
    public virtual bool Stands => true;

    /// <summary>Whether it is cells, which are forgotten with the next change of others, and which CutCopyMode tells of.</summary>
    public virtual bool IsOfCells => true;

    /// <summary>The cells, where it is some.</summary>
    public virtual RangeObject? Cells => null;

    /// <summary>The objects, where it is some.</summary>
    public virtual IReadOnlyList<SheetDrawing> Drawings => [];

    /// <summary>It as a picture; null where it makes none.</summary>
    public virtual byte[]? Picture => null;

    /// <summary>What was cut goes from its place, also where it was not put in: something else is copied, or the macro ends.</summary>
    public virtual void Leave()
    {
    }

    /// <summary>Puts it on a sheet, as Worksheet.Paste does: at cells, or where the selection is when none are named.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="to">The cells; null for the selection.</param>
    /// <param name="link">Whether what is put in refers to what was copied.</param>
    public abstract ValueTask PasteAsync(Worksheet sheet, RangeObject? to, bool link);

    /// <summary>Puts it on a sheet as a picture, as Pictures.Paste does.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="link">Whether the picture goes on showing what was copied.</param>
    public virtual ValueTask<SheetDrawing> PastePictureAsync(Worksheet sheet, bool link) => throw ExcelErrors.MethodFailed("Paste", "Pictures");
}

/// <summary>Cells that were copied or cut.</summary>
sealed class CellsClipping(RangeObject source, bool cut) : Clipping
{
    public override bool IsCut => cut;

    public override RangeObject? Cells => source;

    public override async ValueTask<SheetDrawing> PastePictureAsync(Worksheet sheet, bool link)
    {
        if (!link || cut)
            return await PictureClipping.Of(source).PastePictureAsync(sheet, link);
        var (left, top) = DrawingClips.PlaceOf(sheet, null);
        var made = sheet.AddLinkedPicture(PictureClipping.Reference(source), left, top);
        await source.Excel.SelectPastedAsync(sheet, [made]);
        return made;
    }

    public override bool Stands => source.Exists;

    /// <summary>
    /// The blocks of cells to copy, each with the place it has among the copies, and the size of all together. Rows a filter hides are left out, and what is left moves together (measured), as do several
    /// areas: they have to have the same rows or the same columns, or to be all that some rows and columns have in common.
    /// </summary>
    (List<(RangeRef Cells, int Row, int Column)> Blocks, int Rows, int Columns) Blocks()
    {
        var areas = source.Areas;
        var lines = areas.Select(a => (a.Row, a.LastRow)).Distinct().Order().ToArray();
        var bands = areas.Select(a => (a.Column, a.LastColumn)).Distinct().Order().ToArray();
        if (lines.Length * bands.Length != areas.Count || !Apart(lines) || !Apart(bands))
            throw ExcelErrors.Failed("This action won't work on multiple selections.");
        if (source.Areas is not [{ IsSingleCell: true }])
            lines = [.. lines.SelectMany(l => FilteredRows.Left(source.Sheet, [new RangeRef(l.Row, 0, l.LastRow, 0)])).Select(r => (r.Row, r.LastRow))];
        var blocks = new List<(RangeRef, int, int)>();
        var row = 0;
        foreach (var (first, last) in lines)
        {
            var column = 0;
            foreach (var (left, right) in bands)
            {
                blocks.Add((new RangeRef(first, left, last, right), row, column));
                column += right - left + 1;
            }
            row += last - first + 1;
        }
        return (blocks, row, bands.Sum(b => b.LastColumn - b.Column + 1));

        static bool Apart((int First, int Last)[] intervals)
        {
            for (var i = 1; i < intervals.Length; i++)
            {
                if (intervals[i].First <= intervals[i - 1].Last)
                    return false;
            }
            return true;
        }
    }

    /// <summary>Copies the cells to a place, or to each of several, and tells procedures of it.</summary>
    /// <returns>The cells written.</returns>
    public async ValueTask<RangeRef[]> PutAsync(RangeObject to, PasteOptions options)
    {
        var (excel, sheet, target) = (source.Excel, source.Sheet, to.Sheet);
        // Values are copied as they are after the calculation, and so are the ones that formulas of blocks moved together leave.
        var (blocks, rows, columns) = Blocks();
        excel.Settle(sheet.Workbook);
        var places = to.Areas;
        // One line onto several leaves those out that a filter hides (measured); a block goes over them.
        if (blocks.Count == 1 && (options.Transpose ? columns : rows) == 1 && places is not [{ IsSingleCell: true }])
            places = FilteredRows.Left(target, places);
        var (high, wide) = options.Transpose ? (columns, rows) : (rows, columns);
        if (places.Any(p => p.Row + high > Grid.Rows || p.Column + wide > Grid.Columns))
            throw ExcelErrors.Failed("The cells would reach beyond the sheet's last row or column.");
        var written = new List<RangeRef>();
        foreach (var place in places)
            written.Add(blocks is [var only] ? sheet.CopyCells(only.Cells, target, place, options) : Put(sheet, blocks, rows, columns, target, place, options));
        RangeRef[] all = [.. written];
        await excel.Pasted(this, target, all, !all.SequenceEqual(to.Areas));
        return all;
    }

    /// <summary>Copies blocks moved together: as often as the place holds all of them, formulas by what they gave (measured).</summary>
    static RangeRef Put(Worksheet sheet, List<(RangeRef Cells, int Row, int Column)> blocks, int rows, int columns, Worksheet target, RangeRef place, PasteOptions options)
    {
        var (high, wide) = options.Transpose ? (columns, rows) : (rows, columns);
        var fits = place.Rows % high == 0 && place.Columns % wide == 0;
        var written = fits ? place : new RangeRef(place.Row, place.Column, place.Row + high - 1, place.Column + wide - 1);
        for (var row = written.Row; row <= written.LastRow; row += high)
        {
            for (var column = written.Column; column <= written.LastColumn; column += wide)
            {
                foreach (var (cells, down, right) in blocks)
                {
                    var (r, c) = options.Transpose ? (row + right, column + down) : (row + down, column + right);
                    var there = options.Transpose ? new RangeRef(r, c, r + cells.Columns - 1, c + cells.Rows - 1) : new RangeRef(r, c, r + cells.Rows - 1, c + cells.Columns - 1);
                    sheet.CopyCells(cells, target, there, options with { Kind = options.Kind switch { PasteKind.Formulas => PasteKind.Values, PasteKind.FormulasAndNumberFormats => PasteKind.ValuesAndNumberFormats, var kind => kind } });
                    if (options is { Kind: PasteKind.All or PasteKind.AllExceptBorders, Operation: PasteOperation.None } && HasFormulas(sheet, cells))
                        sheet.CopyCells(cells, target, there, options with { Kind = PasteKind.Values });
                }
            }
        }
        return written;
    }

    static bool HasFormulas(Worksheet sheet, RangeRef cells)
    {
        for (var r = cells.Row; r <= Math.Min(cells.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { } row)
                continue;
            for (var i = row.Find(cells.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= cells.LastColumn; i++)
            {
                if (row.Cells[i].Formula != null)
                    return true;
            }
        }
        return false;
    }

    /// <summary>Moves the cells: onto the first cell of the place (measured). What was cut is put in once.</summary>
    /// <returns>The cells they are in now.</returns>
    public async ValueTask<RangeRef> MoveAsync(RangeObject to)
    {
        var (excel, sheet, area, target) = (source.Excel, source.Sheet, source.Area, to.Sheet);
        if (to.HasSeveral)
            throw ExcelErrors.Failed("That command cannot be used on multiple selections.");
        // What stood there is gone afterwards, and the range that named it with it.
        var named = to.Area;
        var place = named.First;
        sheet.MoveCells(area, target, place);
        if (ReferenceEquals(excel.Clipping, this))
            excel.Clip(null);
        var there = new RangeRef(place.Row, place.Column, place.Row + area.Rows - 1, place.Column + area.Columns - 1);
        await excel.PlacedAsync([(sheet, [area]), (target, [there])], there == named ? null : [there]);
        return there;
    }

    public override async ValueTask PasteAsync(Worksheet sheet, RangeObject? to, bool link)
    {
        var at = to ?? new RangeObject(sheet, sheet.Selection);
        RangeRef[] written;
        if (link)
            written = await LinkAsync(at);
        else if (cut)
            written = [await MoveAsync(at)];
        else
            written = await PutAsync(at, new PasteOptions());
        if (to == null)
            await source.Excel.SelectAsync(sheet, written);
    }

    /// <summary>Range.PasteSpecial: puts in what is asked for of the cells, and selects where it is.</summary>
    public async ValueTask PasteAsync(RangeObject to, PasteOptions options)
    {
        var target = to.Sheet;
        await source.Excel.SelectAsync(target, await PutAsync(to, options));
    }

    /// <summary>Gives the cells of a place formulas that refer to those copied: one alone by its fixed place, several each to its own.</summary>
    async ValueTask<RangeRef[]> LinkAsync(RangeObject to)
    {
        var (excel, sheet, target) = (source.Excel, source.Sheet, to.Sheet);
        if (source.HasSeveral || to.HasSeveral || cut)
            throw ExcelErrors.MethodFailed("Paste", "Worksheet");
        var (area, place) = (source.Area, to.Area);
        var fits = place.Rows % area.Rows == 0 && place.Columns % area.Columns == 0;
        var there = fits ? place : new RangeRef(place.Row, place.Column, place.Row + area.Rows - 1, place.Column + area.Columns - 1);
        if (!there.Last.IsValid || there.Count > RangeObject.MostCells)
            throw ExcelErrors.MethodFailed("Paste", "Worksheet");
        var name = sheet == target ? "" : Culture.EnUS.SheetName(sheet.Name) + "!";
        for (var r = there.Row; r <= there.LastRow; r++)
        {
            for (var c = there.Column; c <= there.LastColumn; c++)
            {
                var from = new RangeRef(new CellRef(area.Row + (r - there.Row) % area.Rows, area.Column + (c - there.Column) % area.Columns));
                target.SetFormula(r, c, "=" + name + from.Address(area.IsSingleCell, area.IsSingleCell));
            }
        }
        await excel.Pasted(this, target, [there]);
        return [there];
    }

    /// <summary>
    /// Puts cells in where a range is and the copied ones, or those cut, into them: what Range.Insert does while there are such. As many are put in as were copied, or as the range has where that is
    /// some times as many.
    /// </summary>
    public async ValueTask InsertAsync(RangeObject to, bool sideways)
    {
        var (excel, sheet, target) = (source.Excel, source.Sheet, to.Sheet);
        var (_, rows, columns) = Blocks();
        var place = to.Area;
        var (wholeRows, wholeColumns) = (columns == Grid.Columns, rows == Grid.Rows);
        var (high, wide) = cut || place.Rows % rows != 0 || place.Columns % columns != 0 ? (rows, columns) : (place.Rows, place.Columns);
        var room = wholeRows ? new RangeRef(place.Row, 0, place.Row + high - 1, Grid.Columns - 1) : wholeColumns ? new RangeRef(0, place.Column, Grid.Rows - 1, place.Column + wide - 1)
            : new RangeRef(place.Row, place.Column, place.Row + high - 1, place.Column + wide - 1);
        if (!room.Last.IsValid || cut && sheet != target)
            throw ExcelErrors.MethodFailed("Insert", "Range");
        RangeObject.PutIn(target, room, sideways, InsertFormat.Before);
        if (!cut)
        {
            await PutAsync(new RangeObject(target, room), new PasteOptions());
            return;
        }
        // The cells moved with what was put in before them; the place they leave is closed.
        var left = source.Area;
        sheet.MoveCells(left, target, room.First);
        RangeObject.TakeOut(sheet, left, sideways);
        excel.Clip(null);
        await excel.PlacedAsync([(sheet, [left]), (target, [room])]);
    }
}
